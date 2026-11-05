# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Automação Cancelar NL (Cancelar Liquidação de Despesa Certificada)."""
import re
import time

from .. import cancelar_nl as cn
from .. import colunas
from ..constantes import (
    URL_CANCELAR_NL_SIGEF, MARCADOR_URL_CANCELAR_NL, TIMEOUT_PADRAO_SIGEF, TIMEOUT_POPUP_FECHAR,
    TIMEOUT_CLIQUE_GRADE, TENTATIVAS_CLIQUE_GRADE, ano_do_exercicio, url_do_exercicio,
)
from ..execucao import (
    eh_simulado, em_simulacao, linha_em_execucao, parar_antes_da_linha, pular_linha,
)
from ..excel import atualizar_status, obter_celula, salvar_valor_gerado
from ..log import log_aviso, log_erro, log_info, log_sucesso
from ..navegador import (
    aguardar_pagina_ociosa, clicar_e_aguardar_recarga,
    conectar_e_obter_pagina_sigef, fechar_paginas, limpar_formulario, garantir_tela_limpa,
)
from ..playwright_compat import sync_playwright, BrowserContext, Page, PlaywrightTimeoutError
from ..utils import formatar_valor_br, normalizar_numero_documento
from .ce import _aguardar_resultado_ou_erro_grade
from .nl import _valor_br_para_float

# Quanto esperar a grade de documentos aparecer depois de pesquisar a CE.
# Curto de propósito: CE sem NL (ou inexistente) responde logo e não vale
# esperar os 30s inteiros para pular de linha.
TIMEOUT_GRADE_DOCUMENTOS_CANCELAR = 10000

# Trava contra loop infinito ao percorrer as páginas da tabela de motivos.
MAX_PAGINAS_MOTIVOS = 15

_REGEX_ANO_DOCUMENTO = re.compile(r"^(\d{4})[A-Za-z]{2}")


def ler_documentos_cancelaveis(page: "Page"):
    """
    Lê de uma vez só (um único `evaluate`) as linhas da grade
    `#dtgDocumentos` da tela de cancelamento que têm caixa de seleção.

    Para cada uma devolve a posição (`indice`), o `id` da caixa (ex: "chk0"),
    o número do documento (a célula no formato "AAAA" + 2 letras + números,
    ex: "2026NL131514") e o valor líquido (a ÚLTIMA célula alinhada à
    direita - o Valor Líquido vem depois do Valor Bruto). Mesmo
    reconhecimento por padrão da automação NL, sem depender da posição das
    colunas.
    """
    return page.locator("#dtgDocumentos").evaluate(r"""
        table => {
            const padraoDocumento = /^\d{4}[A-Z]{2}\d+$/;
            return [...table.querySelectorAll("tr")]
                .map(tr => {
                    const caixa = tr.querySelector("input[type=checkbox]");
                    const tds = [...tr.querySelectorAll("td")];
                    const tdDocumento = tds.find(td => padraoDocumento.test(td.textContent.trim()));
                    if (!caixa || !tdDocumento) return null;
                    const valores = tds.filter(td => td.align === "right").map(td => td.textContent.trim());
                    return {
                        id: caixa.id,
                        documento: tdDocumento.textContent.trim(),
                        valor_liquido: valores.length ? valores[valores.length - 1] : ""
                    };
                })
                .filter(item => item !== null)
                .map((item, indice) => ({ indice: indice, ...item }));
        }
    """)


def _mesmo_documento(da_planilha: str, da_grade: str) -> bool:
    """
    A NL da planilha é a mesma da grade? Compara os NÚMEROS sem zeros à
    esquerda ("131514" == "2026NL131514"); quando os dois lados trazem o
    ano, o ano também precisa ser o mesmo (NL de anos diferentes podem ter
    o mesmo número).
    """
    if normalizar_numero_documento(da_planilha) != normalizar_numero_documento(da_grade):
        return False
    ano_planilha = _REGEX_ANO_DOCUMENTO.match(str(da_planilha).strip())
    ano_grade = _REGEX_ANO_DOCUMENTO.match(str(da_grade).strip())
    if ano_planilha and ano_grade:
        return ano_planilha.group(1) == ano_grade.group(1)
    return True


def _mesmo_valor(valor_a: str, valor_b: str) -> bool:
    try:
        return abs(_valor_br_para_float(valor_a) - _valor_br_para_float(valor_b)) < 0.005
    except ValueError:
        return False


def escolher_documento_a_cancelar(documentos, nl_planilha: str, valor_esperado: str):
    """
    Decide qual linha da grade de documentos da CE deve ser cancelada: a que
    tem a MESMA NL da planilha E o mesmo Valor Líquido. Nunca escolhe por
    aproximação (cancelar a NL errada não tem volta fácil).

    Devolve (documento, "") quando achou; (None, motivo) quando não achou -
    o motivo diz o que a grade tem, para a pessoa entender o que conferir.
    """
    da_nl = [doc for doc in documentos if _mesmo_documento(nl_planilha, doc["documento"])]
    if not da_nl:
        existentes = ", ".join(f"{d['documento']} ({d['valor_liquido']})" for d in documentos) or "nenhuma"
        return None, (
            f"a NL {nl_planilha} não está entre os documentos desta CE no SIGEF "
            f"(documentos encontrados: {existentes})."
        )
    for doc in da_nl:
        if _mesmo_valor(doc["valor_liquido"], valor_esperado):
            return doc, ""
    return None, (
        f"a NL {da_nl[0]['documento']} existe, mas o valor líquido dela no SIGEF "
        f"({da_nl[0]['valor_liquido']}) não confere com o da planilha ({valor_esperado}). "
        f"Nada foi cancelado."
    )


def _clicar_e_esperar(page: "Page", seletor: str) -> None:
    """Clica e espera o postback terminar, o mais rápido possível (ver
    `clicar_e_aguardar_recarga`). Se a tela não recarregar, cai na espera
    de sempre (página ociosa) - nunca segue com a tela ainda carregando."""
    if not clicar_e_aguardar_recarga(page, seletor):
        aguardar_pagina_ociosa(page)


def _preencher_e_conferir(campo, texto: str, tentativas: int = 3) -> bool:
    """Preenche o campo e CONFERE se o texto ficou lá (um postback atrasado
    pode apagar o que acabou de ser digitado); repete se precisar."""
    esperado = texto.replace("\r\n", "\n")
    for _ in range(tentativas):
        campo.fill(texto)
        try:
            if campo.input_value().replace("\r\n", "\n") == esperado:
                return True
        except Exception:
            pass
        time.sleep(0.2)
    return False


def _mensagem_erro_sigef(page: "Page") -> str:
    """Texto da mensagem de erro que o SIGEF mostra na tela, ou ''."""
    try:
        erros = page.locator("td.SIGEFMensagemErro")
        if erros.count() > 0 and erros.first.is_visible():
            return erros.first.inner_text().strip()
    except Exception:
        pass
    return ""


def _aguardar_documentos(page: "Page"):
    """Espera a grade de documentos trazer linhas (polling da própria
    leitura, como a NL faz); desiste antes se o SIGEF já mostrou um erro."""
    prazo = time.monotonic() + (TIMEOUT_GRADE_DOCUMENTOS_CANCELAR / 1000)
    documentos = []
    while time.monotonic() < prazo:
        documentos = ler_documentos_cancelaveis(page)
        if documentos or _mensagem_erro_sigef(page):
            break
        time.sleep(0.08)
    return documentos


def ler_motivos_da_pagina(popup: "Page"):
    """Códigos clicáveis da página ATUAL da tabela de motivos (cada página
    da tabela do SIGEF mostra só uma parte dos motivos). `indice` é a
    posição entre os `td.GridLink`, usada para clicar."""
    return popup.locator("#dtgMotivoCancelamento").evaluate(r"""
        table => [...table.querySelectorAll("td.GridLink")].map((td, indice) => ({
            indice: indice,
            codigo: (td.textContent || "").trim()
        }))
    """)


def _assinatura(linhas) -> tuple:
    return tuple(str(l["codigo"]) for l in linhas)


def _ir_para_proxima_pagina_de_motivos(popup: "Page", assinatura_atual: tuple) -> bool:
    """Clica em "próxima página" e espera a tabela mudar. False se não há
    próxima página (botão ausente) ou a tabela não mudou (era a última)."""
    botao = popup.locator("#pagFormulario_BtnProximo")
    try:
        if botao.count() == 0 or not botao.first.is_visible():
            return False
        botao.first.click()
    except Exception:
        return False

    prazo = time.monotonic() + (TIMEOUT_CLIQUE_GRADE / 1000)
    while time.monotonic() < prazo:
        try:
            if _assinatura(ler_motivos_da_pagina(popup)) != assinatura_atual:
                return True
        except Exception:
            pass  # a tabela está sendo recarregada
        time.sleep(0.15)
    return False


def _motivo_chegou_na_tela(page: "Page") -> bool:
    try:
        return bool(page.locator("#txtDeMotivoCancelLiquida").input_value().strip())
    except Exception:
        return False


def _selecionar_motivo(page: "Page", popup: "Page", motivo: str, numero_linha: int) -> bool:
    """
    No popup de motivos (já com a consulta feita): procura o código escolhido
    na página atual da tabela e, se não estiver, vai para a PRÓXIMA página
    (`#pagFormulario_BtnProximo`) até achar. Depois clica no código; o popup
    se fecha sozinho e o texto do motivo volta para a tela principal.

    O SIGEF às vezes engole o clique na grade; por isso o clique é repetido
    (até `TENTATIVAS_CLIQUE_GRADE`) enquanto o popup não fechar. Retorna True
    com o motivo selecionado.
    """
    codigos_vistos = []
    assinatura_anterior = None

    for _pagina in range(MAX_PAGINAS_MOTIVOS):
        linhas = ler_motivos_da_pagina(popup)
        codigos_vistos.extend(str(l["codigo"]) for l in linhas)
        alvo = next((l for l in linhas if cn.normalizar_motivo(l["codigo"]) == motivo), None)

        if alvo is not None:
            return _clicar_no_motivo(page, popup, alvo, motivo, numero_linha)

        assinatura = _assinatura(linhas)
        if not linhas or assinatura == assinatura_anterior:
            break
        assinatura_anterior = assinatura
        if not _ir_para_proxima_pagina_de_motivos(popup, assinatura):
            break

    log_erro(
        f"Linha {numero_linha}: o motivo {motivo} não está na tabela de motivos do SIGEF "
        f"(códigos vistos: {', '.join(dict.fromkeys(codigos_vistos)) or 'nenhum'})."
    )
    return False


def _clicar_no_motivo(page: "Page", popup: "Page", alvo: dict, motivo: str, numero_linha: int) -> bool:
    celulas = popup.locator("#dtgMotivoCancelamento td.GridLink")

    for tentativa in range(1, TENTATIVAS_CLIQUE_GRADE + 1):
        if not popup.is_closed():
            try:
                celulas.nth(alvo["indice"]).click()
            except Exception as erro:
                log_aviso(f"Linha {numero_linha}: falha ao clicar no motivo {motivo} (tentativa {tentativa}): {erro}")

        try:
            popup.wait_for_event("close", timeout=TIMEOUT_POPUP_FECHAR)
        except Exception:
            pass

        if popup.is_closed():
            return True

        page.bring_to_front()
        if _motivo_chegou_na_tela(page):
            fechar_paginas([popup])
            return True

        log_aviso(
            f"Linha {numero_linha}: o motivo {motivo} ainda não chegou à tela "
            f"(tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE}). Repetindo."
        )

    log_erro(f"Linha {numero_linha}: não foi possível selecionar o motivo {motivo}.")
    return False


def _aguardar_texto_do_motivo(page: "Page", timeout_ms: int = TIMEOUT_CLIQUE_GRADE) -> str:
    """Depois que o popup fecha, a tela principal recebe o motivo por
    postback. Espera o campo `#txtDeMotivoCancelLiquida` ficar preenchido e
    a página parar; devolve o texto ('' se não chegou)."""
    prazo = time.monotonic() + (timeout_ms / 1000)
    while time.monotonic() < prazo:
        try:
            texto = page.locator("#txtDeMotivoCancelLiquida").input_value().strip()
        except Exception:
            texto = ""
        # O texto chega por postback: só vale quando a página terminou de carregar.
        if texto:
            try:
                if page.evaluate("() => document.readyState === 'complete'"):
                    return texto
            except Exception:
                pass
        time.sleep(0.05)
    return ""


def _escolher_motivo_no_popup(context: "BrowserContext", page: "Page", janelas: list,
                              motivo: str, numero_linha: int) -> str:
    """
    Abre a pesquisa de motivos (lupa), confirma a consulta, escolhe o motivo
    e devolve o texto que o SIGEF preencheu em "Motivo do Cancelamento"
    (`#txtDeMotivoCancelLiquida`). Devolve '' se algo falhou (o erro já foi
    registrado).
    """
    with context.expect_page() as popup_info:
        page.locator('img[alt="Pesquisa"]').first.click()
    popup = popup_info.value
    janelas.append(popup)

    botao_consultar = popup.locator("#btnConfirmar")
    botao_consultar.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)
    botao_consultar.click()

    grade = popup.locator("#dtgMotivoCancelamento td.GridLink")
    if not _aguardar_resultado_ou_erro_grade(grade, popup.locator("td.SIGEFMensagemErro")):
        log_erro(f"Linha {numero_linha}: o SIGEF não listou nenhum motivo de cancelamento.")
        return ""

    if not _selecionar_motivo(page, popup, motivo, numero_linha):
        return ""

    fechar_paginas([popup])
    page.bring_to_front()
    texto = _aguardar_texto_do_motivo(page)
    if not texto:
        log_erro(f"Linha {numero_linha}: o motivo {motivo} foi clicado, mas o texto dele não chegou à tela do SIGEF.")
    return texto


def _registrar_falha(worksheet, numero_linha: int, texto: str) -> None:
    """Grava na coluna de resultado por que a linha NÃO foi cancelada. Na
    simulação quem grava é `linha_em_execucao` (com o prefixo "SIMULADO ✗")."""
    if not em_simulacao():
        atualizar_status(worksheet, numero_linha, colunas.COL_CANCELAR_NL_RESULTADO, texto)


def cancelar_nl(dados, config=None, worksheet=None):
    """
    Automação: Cancelar NL (Cancelar Liquidação de Despesa Certificada).

    Fluxo, repetido por completo a cada linha (a tela volta ao começo com o
    "Limpar"):
        1. Conecta 1 única vez à tela de cancelamento do SIGEF.
        2. Preenche a unidade gestora (160001) e a gestão e pesquisa a
           despesa certificada pelo número da CE (coluna I).
        3. CONFERE a grade de documentos: procura a linha que tem a NL da
           planilha (coluna J) E o mesmo Valor Líquido da planilha (coluna
           H). Se não houver, NADA é cancelado: o motivo vai para a coluna
           de resultado e a automação segue para a próxima linha (com outra
           CE). Se houver, marca a caixa da NL.
        4. Confirma e confirma de novo na página de atenção.
        5. Abre a pesquisa de motivos, confirma a consulta e clica no motivo
           escolhido nos Parâmetros (padrão 0014), passando para a próxima
           página da tabela quando o código não está na primeira.
        6. Preenche a Observação: o texto escrito nos Parâmetros ou, se vazio,
           o texto que o SIGEF preencheu em "Motivo do Cancelamento".
        7. Clica em Incluir (o cancelamento), grava o resultado na coluna de
           resultado e clica em Limpar para a próxima linha.

    No MODO SIMULAÇÃO tudo acontece igual, mas o programa PARA ANTES do
    clique em Incluir.
    """
    if sync_playwright is None:
        log_erro("A biblioteca 'playwright' não está instalada.")
        log_info("Instale com: pip install playwright && playwright install")
        return

    if not dados:
        log_aviso("Nenhuma linha para processar na automação Cancelar NL.")
        return

    config = config or {}
    linha_inicial = config.get("linha_inicial", 2)

    motivo = cn.motivo_ou_padrao(config.get(cn.CHAVE_MOTIVO))
    if not motivo:
        for erro in cn.validar_parametros(config):
            log_erro(erro)
        return
    observacao_usuario = cn.montar_observacao(config)
    log_info(
        f"Cancelar NL: motivo {cn.rotulo_motivo(motivo)}. Observação: "
        f"{observacao_usuario or 'o texto que o SIGEF preencher para o motivo'}."
    )

    with sync_playwright() as p:
        try:
            log_info(f"Exercício do SIGEF: {ano_do_exercicio(config)}.")
            context, page = conectar_e_obter_pagina_sigef(
                p, url_do_exercicio(URL_CANCELAR_NL_SIGEF, config), MARCADOR_URL_CANCELAR_NL
            )
        except Exception as erro:
            log_erro(f"Erro ao conectar à tela de cancelamento de liquidação do SIGEF: {erro}")
            return

        campo_unidade = page.locator("#txtCdUnidadeGestora")
        campo_gestao = page.locator("#txtCdGestao_SIGEFPesquisa")
        campo_ce = page.locator("#txtDespesaCertificadaNumero_SIGEFPesquisa")
        campo_observacao = page.locator("#txtObservacao")
        botao_incluir = page.locator("#btnIncluir")

        # Começa com o formulário limpo, mesmo que a aba reaproveitada tenha
        # ficado com dados de uma execução anterior.
        try:
            limpar_formulario(page)
        except Exception as erro:
            log_aviso(f"Não foi possível clicar em Limpar ao iniciar o Cancelar NL: {erro}")

        total_processadas = 0

        for indice, linha in enumerate(dados):
            if parar_antes_da_linha(linha_inicial + indice):
                break
            numero_linha = linha_inicial + indice
            if pular_linha(numero_linha):
                continue  # fora das linhas a refazer
            if not garantir_tela_limpa(page):
                log_erro(
                    f"Linha {linha_inicial + indice}: a tela do SIGEF não pôde ser limpa depois "
                    f"da linha anterior. Automação parada para não reaproveitar dados dela - "
                    f"confira a tela e rode de novo a partir desta linha."
                )
                break
            janelas = []

            with linha_em_execucao(
                "Cancelar NL", worksheet, numero_linha, colunas.COL_CANCELAR_NL_RESULTADO, indice + 1, len(dados)
            ) as execucao_linha:
                numero_ce = obter_celula(linha, colunas.COL_NL_CE)
                numero_nl = obter_celula(linha, colunas.COL_PP_NL)
                valor = obter_celula(linha, colunas.COL_CE_VALOR)

                if not numero_ce or not numero_nl or not valor:
                    log_aviso(f"Linha {numero_linha}: CE, NL ou valor vazio. Pulando.")
                    continue

                if eh_simulado(numero_ce) or eh_simulado(numero_nl):
                    log_aviso(
                        f"Linha {numero_linha}: a CE/NL desta linha foi só SIMULADA - o cancelamento "
                        f"precisa de uma NL de verdade. Pulando."
                    )
                    continue

                if not normalizar_numero_documento(numero_nl).isdigit():
                    log_aviso(
                        f"Linha {numero_linha}: a coluna da NL traz '{numero_nl}', que não parece "
                        f"um número de NL. Pulando."
                    )
                    _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: NL inválida na planilha ({numero_nl})")
                    continue

                execucao_linha.tentando()
                try:
                    valor_esperado = formatar_valor_br(valor)

                    campo_unidade.fill(cn.UNIDADE_GESTORA)
                    campo_gestao.fill(cn.GESTAO)
                    campo_ce.fill(normalizar_numero_documento(numero_ce))
                    _clicar_e_esperar(page, "#btnPesquisar")

                    documentos = _aguardar_documentos(page)
                    if not documentos:
                        motivo_falha = _mensagem_erro_sigef(page) or "nenhuma NL encontrada para esta CE no SIGEF"
                        log_aviso(f"Linha {numero_linha}: CE {numero_ce}: {motivo_falha}. Nada foi cancelado.")
                        _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: {motivo_falha}")
                        limpar_formulario(page)
                        continue

                    documento, motivo_falha = escolher_documento_a_cancelar(documentos, numero_nl, valor_esperado)
                    if documento is None:
                        log_aviso(f"Linha {numero_linha}: CE {numero_ce}: {motivo_falha}")
                        _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: {motivo_falha}")
                        limpar_formulario(page)
                        continue

                    log_info(
                        f"Linha {numero_linha}: NL {documento['documento']} (valor líquido "
                        f"{documento['valor_liquido']}) confere com a planilha. Marcando para cancelar."
                    )
                    page.locator(f"#{documento['id']}").check()

                    # Confirma; o SIGEF mostra uma "página de atenção" que pede
                    # outra confirmação. Espera a página parar entre as duas
                    # para o 2º clique não cair no botão da tela anterior.
                    _clicar_e_esperar(page, "#btnConfirmar")
                    erro_sigef = _mensagem_erro_sigef(page)
                    if erro_sigef:
                        raise RuntimeError(f"o SIGEF recusou a confirmação: {erro_sigef}")
                    _clicar_e_esperar(page, "#btnConfirmar")
                    page.locator('img[alt="Pesquisa"]').first.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)

                    texto_motivo = _escolher_motivo_no_popup(context, page, janelas, motivo, numero_linha)
                    if not texto_motivo:
                        _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: não foi possível escolher o motivo {motivo}")
                        fechar_paginas(janelas)
                        page.bring_to_front()
                        limpar_formulario(page)
                        continue

                    observacao = observacao_usuario or texto_motivo
                    if not _preencher_e_conferir(campo_observacao, observacao):
                        raise RuntimeError("a observação não ficou preenchida no SIGEF")

                    # MODO SIMULAÇÃO: NL conferida, motivo escolhido e
                    # observação preenchida - para ANTES do Incluir (que
                    # cancelaria a NL de verdade) e limpa o formulário.
                    if em_simulacao():
                        execucao_linha.simulado_ok(f"NL {documento['documento']}, motivo {motivo}")
                        limpar_formulario(page)
                        total_processadas += 1
                        continue

                    botao_incluir.click()
                    try:
                        page.wait_for_selector(
                            "td.SIGEFMensagemSucesso, td.SIGEFMensagemErro", timeout=TIMEOUT_PADRAO_SIGEF
                        )
                    except PlaywrightTimeoutError:
                        log_aviso(
                            f"Linha {numero_linha}: o SIGEF não mostrou mensagem depois de Incluir. "
                            f"Confira no SIGEF se a NL {documento['documento']} foi cancelada."
                        )
                        atualizar_status(
                            worksheet, numero_linha, colunas.COL_CANCELAR_NL_RESULTADO,
                            f"CONFIRA NO SIGEF: sem resposta ao cancelar a NL {documento['documento']}",
                        )
                        limpar_formulario(page)
                        continue

                    erro_sigef = _mensagem_erro_sigef(page)
                    if erro_sigef:
                        log_erro(f"Linha {numero_linha}: SIGEF recusou o cancelamento - {erro_sigef}")
                        atualizar_status(
                            worksheet, numero_linha, colunas.COL_CANCELAR_NL_RESULTADO, f"NÃO CANCELADA: {erro_sigef}"
                        )
                        limpar_formulario(page)
                        continue

                    log_sucesso(f"Linha {numero_linha}: NL '{documento['documento']}' cancelada (motivo {motivo}).")
                    salvar_valor_gerado(
                        worksheet, numero_linha, colunas.COL_CANCELAR_NL_RESULTADO,
                        f"NL {documento['documento']} cancelada (motivo {motivo})", rotulo="Cancelamento da NL",
                    )
                    execucao_linha.ok = True
                    total_processadas += 1
                    limpar_formulario(page)

                except PlaywrightTimeoutError as erro:
                    log_erro(f"Timeout ao processar a linha {numero_linha} da automação Cancelar NL: {erro}")
                    _registrar_falha(worksheet, numero_linha, "NÃO CANCELADA: o SIGEF demorou demais para responder")
                    fechar_paginas(janelas)
                    page.bring_to_front()
                    try:
                        limpar_formulario(page)
                    except Exception as erro_limpar:
                        log_aviso(f"Linha {numero_linha}: não foi possível clicar em Limpar após o timeout: {erro_limpar}")
                    continue

                except Exception as erro:
                    log_erro(f"Erro ao processar a linha {numero_linha} da automação Cancelar NL: {erro}")
                    _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: {erro}")
                    fechar_paginas(janelas)
                    page.bring_to_front()
                    try:
                        limpar_formulario(page)
                    except Exception:
                        pass
                    continue

        log_sucesso(
            f"Automação Cancelar NL concluída: {total_processadas} de {len(dados)} linha(s) processada(s)."
        )
        return total_processadas

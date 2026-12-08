# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Automação PP (Preparação de Pagamento) e Raspar PP."""
import time
from datetime import datetime

from .. import colunas
from .. import diagnostico
from ..cronometro import cronometrado, cronometrar, somar
from .. import ordem_cronologica as oc
from ..constantes import (
    URL_PP_SIGEF, MARCADOR_URL_PP, URL_RASPAR_CONTA_SIGEF, MARCADOR_URL_RASPAR_CONTA,
    TIMEOUT_PADRAO_SIGEF, TIMEOUT_POPUP_FECHAR, TIMEOUT_CLIQUE_GRADE, TENTATIVAS_CLIQUE_GRADE,
    TIMEOUT_CONFERIR_MOTIVO_QUEBRA,
    TIPO_ORDEM_BANCARIA_PP, REGEX_APENAS_DIGITOS, REGEX_PREFIXO_DOCUMENTO, REGEX_DOCUMENTO_PP,
    REGEX_NUMEROS, REGEX_VALOR_BR, ano_do_exercicio, url_do_exercicio,
)
from ..execucao import (
    eh_simulado, em_simulacao, informar_progresso, linha_em_execucao, parar_antes_da_linha, pular_linha,
)
from ..excel import obter_celula, atualizar_status, salvar_valor_gerado
from ..log import log_info, log_sucesso, log_erro, log_aviso
from ..navegador import (
    pausa_polling, conectar_e_obter_pagina_sigef, aguardar_pagina_estavel, aguardar_pagina_ociosa,
    clicar_e_aguardar_elemento, clicar_e_aguardar_recarga, limpar_formulario, aguardar_campo_com_valor_por_id,
    campo_com_valor_por_id, marcar_pagina, pagina_recarregou,
    selecionar_combo_com_conferencia, fechar_paginas, abrir_popup, garantir_tela_limpa,
)
from ..playwright_compat import sync_playwright, Page, BrowserContext, PlaywrightTimeoutError, PlaywrightError
from ..utils import (
    extrair_numero_documento, normalizar_numero_documento,
    normalizar_chave_bancaria, formatar_cpf, formatar_valor_centavos, formatar_valor_br,
)
from .ce import _aguardar_resultado_ou_erro_grade
from .nl import _valor_br_para_float

def ler_tabela_domicilio_bancario(popup: "Page"):
    """
    Lê TODA a grade `#dtgDomicilioBancario` de uma única vez, via
    JavaScript (`evaluate`) - mesmo padrão de
    `ler_tabela_despesa_certificada`: 1 round-trip em vez de 1 chamada ao
    Playwright por célula (a leitura célula a célula era o trecho mais
    lento da PP).

    Devolve apenas as linhas selecionáveis (`td.GridLink`), já sem o
    cabeçalho e sem as linhas vazias (`&nbsp;`) do rodapé da grade. O
    campo `indice` é a posição da linha entre os `td.GridLink` da grade,
    usada depois para clicar sem varrer o DOM de novo.
    """
    return popup.locator("#dtgDomicilioBancario").evaluate("""
        table => [...table.querySelectorAll("td.GridLink")].map((tdBanco, indice) => {
            const celulas = [...tdBanco.closest("tr").querySelectorAll("td")]
                .slice(0, 3)
                .map(td => td.textContent.trim());

            return {
                indice: indice,
                banco: celulas[0] || "",
                agencia: celulas[1] || "",
                conta: celulas[2] || ""
            };
        })
    """)


def ler_tabela_ordem_cronologica(popup: "Page"):
    """
    Lê a grade "Gerar Ordem Cronológica" de uma vez só, via JavaScript -
    mesmo padrão de `ler_tabela_despesa_certificada` e
    `ler_tabela_domicilio_bancario`.

    Para cada linha clicável (`td.GridLink`) devolve a posição (`indice`,
    usada depois para clicar) e o texto inteiro da linha (`texto`), que
    contém os identificadores da NL e da CE - assim a escolha não depende
    de saber a ordem exata das colunas.
    """
    return popup.locator("#divdtgGerarOrdemCronologica").evaluate(r"""
        div => [...div.querySelectorAll("td.GridLink")].map((td, indice) => ({
            indice: indice,
            texto: (td.closest("tr").innerText || "").replace(/\s+/g, " ").trim()
        }))
    """)


def _indice_registro_ordem_cronologica(popup: "Page", numero_nl: str, numero_ce: str,
                                       numero_linha: int):
    """
    Descobre QUAL linha da grade deve ser clicada: aquela que contém, ao
    mesmo tempo, o número da Nota de Lançamento e o da Despesa
    Certificada da planilha.

    Antes a automação clicava sempre na primeira linha (`.first`), o que
    erra sempre que a grade traz mais de um registro (ou quando ainda
    mostra o resultado da pesquisa anterior).

    A comparação ignora prefixo, pontuação e zeros à esquerda (ex:
    "2026NL065995", "065995" e "65995" são o mesmo número).

    Retorna o índice da linha ou None quando nenhuma linha corresponde
    (nesse caso, registra no log o conteúdo do que o SIGEF mostrou).
    """
    nl_alvo = normalizar_numero_documento(numero_nl)
    ce_alvo = normalizar_numero_documento(numero_ce)

    linhas = ler_tabela_ordem_cronologica(popup)

    if not linhas:
        log_aviso(f"Linha {numero_linha}: a grade da ordem cronológica veio vazia.")
        return None

    # Todos os números de cada linha, já sem zeros à esquerda, para comparar
    # com os identificadores da planilha no mesmo formato.
    numeros_por_linha = [
        (
            registro,
            {str(int(numero)) for numero in REGEX_NUMEROS.findall(registro["texto"])},
        )
        for registro in linhas
    ]

    # 1ª escolha: a linha que traz a NL e a CE juntas (identificação exata).
    for registro, numeros in numeros_por_linha:
        if nl_alvo and ce_alvo and nl_alvo in numeros and ce_alvo in numeros:
            return registro["indice"]

    # 2ª escolha: a linha que traz pelo menos um dos dois identificadores.
    for alvo, rotulo in ((nl_alvo, "NL"), (ce_alvo, "CE")):
        if not alvo:
            continue
        for registro, numeros in numeros_por_linha:
            if alvo in numeros:
                log_info(f"Linha {numero_linha}: registro localizado na grade pela {rotulo} {alvo}.")
                return registro["indice"]

    # Nada reconhecido: com uma única linha, ela é a candidata óbvia; com
    # várias, é melhor pular do que gerar a PP do documento errado.
    if len(linhas) == 1:
        log_aviso(
            f"Linha {numero_linha}: não foi possível reconhecer a NL {nl_alvo} / CE {ce_alvo} "
            f"no texto da grade. Como há um único registro, ele será usado."
        )
        return linhas[0]["indice"]

    log_aviso(
        f"Linha {numero_linha}: a grade trouxe {len(linhas)} registros e nenhum bate com a "
        f"NL {nl_alvo} / CE {ce_alvo}. Pulando para não gerar a PP do documento errado."
    )
    for registro in linhas:
        log_aviso(f"   [{registro['indice']}] {registro['texto']}")

    return None


def _tela_principal_recebeu_nl(page: "Page", numero_linha: int, tentativa: int) -> bool:
    """True quando a tela principal recebeu a NL e terminou de carregar."""
    # O campo da NL em si: o padrão genérico "NotaLancamento" casava também com
    # `txtNotaLancamentoPrefixo` ("2026NL", sempre preenchido) e dava falso positivo.
    if not _aguardar_nl_preenchida(page, TIMEOUT_CLIQUE_GRADE):
        return False

    # A tela principal só está pronta para a etapa seguinte quando o
    # postback termina E os campos dela aparecem.
    # Não basta o DOM estar pronto: o SIGEF encadeia postbacks aqui, e
    # agir na janela entre eles fazia a automação perder a seleção do
    # Tipo de Ordem Bancária.
    aguardar_pagina_ociosa(page, timeout=TIMEOUT_CLIQUE_GRADE)

    try:
        page.locator("#cboTipoOrdemBancaria").wait_for(state="visible", timeout=TIMEOUT_CLIQUE_GRADE)
        return True
    except Exception:
        log_aviso(
            f"Linha {numero_linha}: a tela de preparação não terminou de carregar "
            f"após a seleção (tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE})."
        )
        return False


@cronometrado("PP: selecionar registro da NL")
def _selecionar_registro_ordem_cronologica(page: "Page", popup: "Page", registro_grade,
                                           numero_nl: str, numero_ce: str,
                                           numero_linha: int) -> bool:
    """
    Clica no registro da grade "Gerar Ordem Cronológica" e só devolve o
    controle quando a tela principal confirma que recebeu a Nota de
    Lançamento.

    O SIGEF ocasionalmente ignora o primeiro clique (a janela continua
    aberta e a tela principal segue vazia). Antes, a automação seguia
    assim mesmo e o erro só aparecia lá na frente, na comparação do
    domicílio bancário - que então rodava com os dados da linha anterior.
    Agora o clique é repetido até `TENTATIVAS_CLIQUE_GRADE` vezes e a
    linha só prossegue com a confirmação em mãos.

    Retorna True se o registro foi selecionado; False se a linha deve ser
    pulada.
    """
    for tentativa in range(1, TENTATIVAS_CLIQUE_GRADE + 1):
        try:
            # A linha precisa estar VISÍVEL, e não apenas presente no DOM: a
            # grade do SIGEF já existe (com linhas vazias) antes de os dados
            # chegarem.
            registro_grade.first.wait_for(state="visible", timeout=TIMEOUT_CLIQUE_GRADE)

            indice = _indice_registro_ordem_cronologica(popup, numero_nl, numero_ce, numero_linha)
            if indice is None:
                return False

            registro_grade.nth(indice).click(timeout=TIMEOUT_CLIQUE_GRADE)
        except Exception as erro:
            log_aviso(f"Linha {numero_linha}: falha ao clicar no registro (tentativa {tentativa}): {erro}")

        page.bring_to_front()

        if _tela_principal_recebeu_nl(page, numero_linha, tentativa):
            return True

        log_aviso(
            f"Linha {numero_linha}: o clique no registro não chegou à tela principal "
            f"(tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE}). Repetindo."
        )

        if popup.is_closed():
            break
        popup.bring_to_front()

    log_erro(
        f"Linha {numero_linha}: não foi possível selecionar o registro da ordem "
        f"cronológica. Pulando para a próxima linha."
    )
    return False


# ---- PP Ordem Cronológica: seleção do registro COM justificativa da quebra ----
# Resultado de cada tentativa de selecionar o registro da grade.
RESULTADO_SELECIONADO = "selecionado"   # a tela principal recebeu a NL; segue o fluxo
RESULTADO_SIMULADO = "simulado"         # simulação: parou antes de confirmar a justificativa
RESULTADO_FALHOU = "falhou"             # a linha deve ser pulada


def ler_tabela_motivos_quebra(popup: "Page"):
    """
    Lê a grade `#dtgDados` do popup "Motivo Quebra Ordem Cronológica" de uma
    vez só, via JavaScript (mesmo padrão das outras grades).

    Para cada linha clicável (`td.GridLink`, a célula do código) devolve a
    posição (`indice`, usada depois para clicar), o código (ex: "0003") e o
    texto da linha (`descricao`, usada só nas mensagens).
    """
    return popup.locator("#dtgDados").evaluate(r"""
        table => [...table.querySelectorAll("td.GridLink")].map((td, indice) => ({
            indice: indice,
            codigo: (td.textContent || "").trim(),
            descricao: (td.closest("tr").innerText || "").replace(/\s+/g, " ").trim()
        }))
    """)


@cronometrado("PP OC: NL chegar na tela principal")
def _aguardar_nl_na_tela_principal(page: "Page") -> bool:
    """
    Depois de a seleção terminar, espera a tela principal receber a Nota de
    Lançamento e ficar pronta para a etapa seguinte (postbacks encerrados e
    combo do Tipo de Ordem Bancária visível) - os mesmos sinais usados por
    `_selecionar_registro_ordem_cronologica`.
    """
    page.bring_to_front()

    # O campo da NL em si: o padrão genérico "NotaLancamento" casava também com
    # `txtNotaLancamentoPrefixo` ("2026NL", sempre preenchido) e dava falso positivo.
    if not _aguardar_nl_preenchida(page, TIMEOUT_CLIQUE_GRADE):
        return False

    aguardar_pagina_ociosa(page, timeout=TIMEOUT_CLIQUE_GRADE)

    try:
        page.locator("#cboTipoOrdemBancaria").wait_for(state="visible", timeout=TIMEOUT_CLIQUE_GRADE)
        return True
    except Exception:
        return False


@cronometrado("PP OC: motivo da quebra")
def _escolher_motivo_quebra(context: "BrowserContext", popup_justificativa: "Page",
                            janelas: list, motivo: str, numero_linha: int) -> bool:
    """
    Na tela "Justificar Quebra da Ordem Cronológica": abre a pesquisa do
    motivo (lupa), confirma a consulta e clica na linha cujo código é o
    escolhido nos Parâmetros da PP Ordem Cronológica. O popup do motivo se
    fecha sozinho e o código volta para a tela da justificativa.

    O SIGEF às vezes engole o clique na grade; por isso o clique é repetido
    (até `TENTATIVAS_CLIQUE_GRADE`) enquanto o código não aparecer na tela
    da justificativa. Retorna True com o motivo selecionado.
    """
    with context.expect_page() as popup_info:
        popup_justificativa.locator("#txtCdMotivoQuebraOC_BtnPesquisa").click()

    popup_motivo = popup_info.value
    janelas.append(popup_motivo)

    botao_consultar = popup_motivo.locator("#btnConfirmar")
    botao_consultar.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)

    mensagem_erro = popup_motivo.locator("td.SIGEFMensagemErro")
    resultado_grade = popup_motivo.locator("#dtgDados td.GridLink")

    botao_consultar.click()

    if not _aguardar_resultado_ou_erro_grade(resultado_grade, mensagem_erro):
        log_erro(f"Linha {numero_linha}: o SIGEF não listou nenhum motivo de quebra da ordem cronológica.")
        return False

    linhas = ler_tabela_motivos_quebra(popup_motivo)
    alvo = next((l for l in linhas if oc.normalizar_motivo(l["codigo"]) == motivo), None)

    if alvo is None:
        codigos = ", ".join(str(l["codigo"]) for l in linhas) or "(grade vazia)"
        log_erro(
            f"Linha {numero_linha}: o motivo {motivo} não está na lista do SIGEF "
            f"(códigos listados: {codigos})."
        )
        return False

    for tentativa in range(1, TENTATIVAS_CLIQUE_GRADE + 1):
        # Se o popup já se fechou, o clique anterior funcionou - só falta conferir.
        if not popup_motivo.is_closed():
            try:
                resultado_grade.nth(alvo["indice"]).click(timeout=TIMEOUT_CLIQUE_GRADE)
            except Exception as erro:
                # Clicar no motivo fecha o popup no meio do clique: isso gera erro e é normal.
                if not (popup_motivo.is_closed() or "has been closed" in str(erro)):
                    log_aviso(f"Linha {numero_linha}: falha ao clicar no motivo {motivo} (tentativa {tentativa}): {erro}")

        # Deu certo se o popup se fechou (o SIGEF só o fecha ao receber o
        # clique) ou se o código já aparece na tela da justificativa.
        if _motivo_chegou(popup_motivo, popup_justificativa,
                          TIMEOUT_POPUP_FECHAR + TIMEOUT_CONFERIR_MOTIVO_QUEBRA):
            fechar_paginas([popup_motivo])
            popup_justificativa.bring_to_front()
            return True

        log_aviso(
            f"Linha {numero_linha}: o motivo {motivo} não chegou à tela da justificativa "
            f"(tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE}). Repetindo."
        )

    log_erro(f"Linha {numero_linha}: não foi possível selecionar o motivo {motivo} da quebra.")
    return False


def _motivo_chegou(popup_motivo: "Page", popup_justificativa: "Page", timeout_ms: int) -> bool:
    """
    Espera, numa consulta só, um dos dois sinais de que o clique no motivo valeu:
    o popup do motivo se fechou OU o código já está na tela da justificativa.

    Antes eram duas esperas em série: até 0,8s pelo sinal `close` (que chega
    atrasado em computadores lentos, mesmo com o código já devolvido) e só
    depois a conferência do campo. O prazo total é o mesmo das duas somadas.
    """
    inicio = time.monotonic()
    prazo = inicio + (timeout_ms / 1000)
    while True:
        if popup_motivo.is_closed():
            return True
        if campo_com_valor_por_id(popup_justificativa, "txtCdMotivoQuebraOC"):
            return True
        if time.monotonic() >= prazo:
            return False
        pausa_polling(inicio)


MOTIVO_SEM_RESPOSTA = "o SIGEF não confirmou a justificativa dentro do prazo."
TENTATIVAS_CONFIRMAR_JUSTIFICATIVA = 3
PRAZO_RECARGA_CONFIRMAR = 12000  # ms que o Confirmar tem para recarregar a tela antes de ser repetido


def _sigef_devolveu_valores(popup: "Page") -> bool:
    """
    Em muitos casos o SIGEF NÃO mostra mensagem de sucesso nesta tela: ao aceitar a
    justificativa ele só devolve a página com `<script>RetornarValores();</script>`,
    que atualiza a tela principal (com a NL) e fecha a janela de pesquisa. A janela
    da justificativa continua aberta, esperando o "Fechar". Essa chamada é, portanto,
    o sinal de que a justificativa foi registrada (a tela nova só a traz depois do envio).
    """
    try:
        return bool(popup.evaluate(
            "() => [...document.scripts].some(s => s.text.trim() === 'RetornarValores();')"
        ))
    except Exception:
        return False


@cronometrado("PP OC: SIGEF responder a justificativa")
def _aguardar_fim_da_justificativa(popup_justificativa: "Page") -> str:
    """
    Depois do clique em Confirmar da tela de justificativa, espera o
    desfecho: o popup se fechar, o SIGEF mostrar a mensagem de sucesso ou devolver
    a chamada `RetornarValores();` (ver `_sigef_devolveu_valores`) significa que
    deu certo e devolve "". Mensagem de erro do SIGEF ou
    estouro do prazo devolvem o motivo, para a linha ser pulada.
    """
    inicio = time.monotonic()
    prazo = inicio + (TIMEOUT_PADRAO_SIGEF / 1000)

    while time.monotonic() < prazo:
        if popup_justificativa.is_closed():
            return ""
        try:
            erros = popup_justificativa.locator("td.SIGEFMensagemErro")
            if erros.count() > 0 and erros.first.is_visible():
                texto = erros.first.inner_text().strip()
                if texto:
                    return texto
            sucessos = popup_justificativa.locator("td.SIGEFMensagemSucesso")
            if sucessos.count() > 0 and sucessos.first.is_visible():
                return ""
            if _sigef_devolveu_valores(popup_justificativa):
                return ""
        except Exception:
            # A aba pode ter sido fechada pelo SIGEF no meio da leitura.
            if popup_justificativa.is_closed():
                return ""
        pausa_polling(inicio)

    return MOTIVO_SEM_RESPOSTA


# ":visible" porque a tela pode ter mais de uma imagem Fechar (uma escondida).
SELETOR_FECHAR_JUSTIFICATIVA = "img[src*='Fechar.GIF' i]:visible"


PRAZO_FECHAR_JANELA = 2.5  # segundos de espera depois de cada tentativa de fechar


def _aguardar_janela_fechar(janela: "Page", segundos: float) -> bool:
    """Espera (consultando a cada 0,1s) a janela constar como fechada. O sinal
    `close` do Playwright chega atrasado em computadores lentos, por isso não
    basta um único `wait_for_event` curto."""
    inicio = time.monotonic()
    prazo = inicio + segundos
    while True:
        if janela.is_closed():
            return True
        if time.monotonic() >= prazo:
            return False
        pausa_polling(inicio)


def _clicar_fechar_sem_esperar(popup_justificativa: "Page") -> bool:
    """
    Clica no "Fechar" da justificativa SEM esperar a janela sumir, para a espera da
    tela principal correr enquanto ela se fecha. Só clica se o botão já está
    visível (sem o prazo de 4s de `_fechar_janela_justificativa`). True se clicou.
    """
    try:
        botao = popup_justificativa.locator(SELETOR_FECHAR_JUSTIFICATIVA)
        if botao.count() == 0:
            return False
        botao.first.click(timeout=2000, no_wait_after=True)
        return True
    except Exception:
        # Fechar a janela no meio do clique também gera erro: aí o clique valeu.
        return popup_justificativa.is_closed()


@cronometrado("PP OC: fechar janela da justificativa")
def _fechar_janela_justificativa(popup_justificativa: "Page", numero_linha: int,
                                 fechar_ja_clicado: bool = False) -> bool:
    """
    Fecha a tela "Justificar Quebra da Ordem Cronológica" depois de confirmada.
    Tenta, nesta ordem, conferindo a cada passo se a janela realmente sumiu
    (e dizendo no log qual passo falhou, para achar o problema em computadores
    onde ela não fecha):

        1. clicar no botão "Fechar" da própria tela;
        2. executar `window.close()` nela;
        3. fechar a aba pelo navegador (`page.close()`).

    Devolve True se a janela fechou; False se nada conseguiu fechá-la (quem
    chamou deve parar a linha em vez de seguir com um popup aberto).

    `fechar_ja_clicado=True`: o "Fechar" já foi clicado (`_clicar_fechar_sem_esperar`);
    o passo 1 só espera o efeito dele, sem clicar de novo.
    """
    if _aguardar_janela_fechar(popup_justificativa, 0):
        return True

    clicar_fechar = (lambda: None) if fechar_ja_clicado else (lambda: popup_justificativa.locator(
        SELETOR_FECHAR_JUSTIFICATIVA).first.click(timeout=4000, no_wait_after=True))
    passos = (
        ("clique no botão Fechar", clicar_fechar),
        ("window.close()", lambda: popup_justificativa.evaluate("window.close()")),
        ("fechamento direto da aba", lambda: popup_justificativa.close()),
    )
    for nome, executar in passos:
        try:
            executar()
        except Exception as erro:
            # Fechar a janela no meio da ação também gera erro: só vale se ela continua aberta.
            if not popup_justificativa.is_closed():
                log_aviso(f"Linha {numero_linha}: justificativa - {nome} falhou: {erro}")
        if _aguardar_janela_fechar(popup_justificativa, PRAZO_FECHAR_JANELA):
            if nome != "clique no botão Fechar":
                log_aviso(f"Linha {numero_linha}: a janela da justificativa só fechou por {nome}.")
            return True
        log_aviso(f"Linha {numero_linha}: a janela da justificativa continua aberta depois de: {nome}.")

    try:
        endereco = popup_justificativa.url
    except Exception:
        endereco = "(desconhecido)"
    log_erro(f"Linha {numero_linha}: não foi possível fechar a janela da justificativa ({endereco}).")
    return False


def _campos_da_justificativa_ok(popup: "Page", data_publicacao: str, justificativa: str) -> bool:
    """Data e texto ainda estão como foram preenchidos? (um postback tardio do
    SIGEF apaga os campos). A data é comparada só pelos números, por causa da máscara."""
    data_na_tela = REGEX_APENAS_DIGITOS.sub("", popup.locator("#txtDataPublicacao_SIGEFData").input_value())
    texto_na_tela = popup.locator("#txtJustificativa").input_value().replace("\r\n", "\n").strip()
    return data_na_tela == data_publicacao and texto_na_tela == justificativa


def _confirmacao_em_andamento(popup: "Page") -> bool:
    """O SIGEF já mostra o "aguarde" (`gifAguarde`)? Então o Confirmar valeu e a
    resposta só está demorando: NÃO se deve clicar de novo."""
    try:
        return bool(popup.evaluate(
            "() => { const g = document.getElementById('gifAguarde'); return !!(g && g.offsetParent !== null); }"
        ))
    except Exception:
        return False


@cronometrado("PP OC: confirmar justificativa")
def _confirmar_justificativa(popup: "Page", numero_linha: int, data_publicacao: str, justificativa: str) -> None:
    """
    Clica em Confirmar na tela da justificativa garantindo que o clique VALEU.

    Em alguns computadores o clique se perdia (a tela ainda estava recarregando) ou
    o recarregamento apagava a data/o texto, e nada acontecia até o prazo acabar.
    Por isso, antes de cada clique os campos são conferidos (e refeitos se
    preciso) e depois dele espera-se a tela recarregar. Sem recarga e sem o
    "aguarde" do SIGEF, o clique foi perdido e é repetido.
    """
    for tentativa in range(1, TENTATIVAS_CONFIRMAR_JUSTIFICATIVA + 1):
        try:
            if not _campos_da_justificativa_ok(popup, data_publicacao, justificativa):
                log_aviso(f"Linha {numero_linha}: data/texto da justificativa foram apagados pelo SIGEF. Preenchendo de novo.")
                popup.locator("#txtDataPublicacao_SIGEFData").fill(data_publicacao)
                popup.locator("#txtJustificativa").fill(justificativa)
            if clicar_e_aguardar_recarga(popup, "#btnConfirmar", timeout=PRAZO_RECARGA_CONFIRMAR):
                return
        except Exception as erro:
            if popup.is_closed() or "has been closed" in str(erro):
                return  # o próprio SIGEF fechou a tela ao confirmar
            log_aviso(f"Linha {numero_linha}: falha ao confirmar a justificativa (tentativa {tentativa}): {erro}")
            continue

        if popup.is_closed() or _confirmacao_em_andamento(popup):
            return  # valeu: só falta o SIGEF responder (quem chamou espera)
        log_aviso(
            f"Linha {numero_linha}: o clique em Confirmar da justificativa não teve efeito "
            f"(tentativa {tentativa} de {TENTATIVAS_CONFIRMAR_JUSTIFICATIVA}). Repetindo."
        )


DESFECHO_NL_NA_TELA = "nl_na_tela"

# Campo da NL na tela principal da PP. É ELE que precisa estar preenchido antes
# do Tipo de Ordem Bancária (o SIGEF preenche e logo recarrega a tela; escolher
# o combo nesse intervalo faz a recarga apagar tudo).
_JS_NL_PREENCHIDA = """() => {
    const campo = document.getElementById('txtNotaLancamento_SIGEFPesquisa');
    return !!(campo && campo.value.trim() !== '');
}"""


def _nl_preenchida(page: "Page") -> bool:
    """O campo `txtNotaLancamento_SIGEFPesquisa` está preenchido? (consulta única;
    False no meio de uma recarga)."""
    try:
        return bool(page.evaluate(_JS_NL_PREENCHIDA))
    except Exception:
        return False


def _aguardar_nl_preenchida(page: "Page", timeout_ms: int) -> bool:
    """Espera o campo da NL da tela principal ficar preenchido."""
    inicio = time.monotonic()
    prazo = inicio + (timeout_ms / 1000)
    while True:
        if _nl_preenchida(page):
            return True
        if time.monotonic() >= prazo:
            return False
        pausa_polling(inicio)


@cronometrado("PP OC: clique no registro (justificativa ou NL)")
def _clicar_registro_e_aguardar_desfecho(page: "Page", context: "BrowserContext", registro, timeout_ms: int):
    """
    Clica no registro da grade "Gerar Ordem Cronológica" e espera O PRIMEIRO dos
    dois desfechos possíveis, sem prazo fixo:

      - abriu uma janela nova (a tela "Justificar Quebra") -> devolve essa página;
      - a tela principal recebeu a NL (a justificativa não era necessária)
        -> devolve DESFECHO_NL_NA_TELA;
      - nenhum dos dois em `timeout_ms` -> devolve None.

    Antes era `expect_page(timeout=8s)`: quando a justificativa não aparecia, a
    linha ficava 8s parada esperando uma janela que nunca abriria.

    Segurança - a NL só vale como sinal com as DUAS provas juntas:
      1. o campo `txtNotaLancamento_SIGEFPesquisa` preenchido (e vazio antes do
         clique - a tela é limpa no começo de cada linha); e
      2. a tela principal RECARREGADA depois do clique (marca em `window`).
    O SIGEF preenche o campo por JavaScript e SÓ DEPOIS recarrega a tela; seguir
    só com o campo preenchido escolhia o Tipo de Ordem Bancária no meio dessa
    recarga, que então apagava tudo. Sem as duas provas, o tempo esgotado devolve
    None, que leva quem chamou à mesma conferência de antes (nunca é pior que o
    código antigo). Se a janela e a NL aparecerem juntas, vence a janela: o
    caminho da justificativa confere tudo antes de confirmar.
    """
    nl_antes = _nl_preenchida(page)
    try:
        marcar_pagina(page)
    except Exception:
        nl_antes = True  # sem a marca não há como provar a recarga: só a janela conta
    paginas_novas = []

    # Função Python comum (NÃO `paginas_novas.append` direto): o Playwright grava
    # um atributo no ouvinte, o que falha em métodos embutidos como `list.append`
    # - o erro acontecia ANTES do clique e o registro nunca era clicado.
    def ouvinte(pagina):
        paginas_novas.append(pagina)

    context.on("page", ouvinte)
    try:
        registro.click(timeout=timeout_ms)
        inicio = time.monotonic()
        prazo = inicio + (timeout_ms / 1000)
        while True:
            # Esta consulta também faz o Playwright entregar o aviso "page"
            # (o ouvinte acima) - não pode ser pulada mesmo com `nl_antes`.
            nl_agora = _nl_preenchida(page)
            if paginas_novas:
                return paginas_novas[0]
            if nl_agora and not nl_antes and pagina_recarregou(page):
                return DESFECHO_NL_NA_TELA
            if time.monotonic() >= prazo:
                return None
            pausa_polling(inicio)
    finally:
        try:
            context.remove_listener("page", ouvinte)
        except Exception:
            pass


@cronometrado("PP OC: justificativa completa")
def _selecionar_registro_com_quebra_justificada(
        page: "Page", context: "BrowserContext", popup: "Page", registro_grade, janelas: list,
        numero_nl: str, numero_ce: str, numero_linha: int, motivo: str, justificativa: str,
        data_publicacao: str, confirmar: bool = True) -> str:
    """
    Caminho "Obedece Ordem Cronológica" da PP: clicar no registro da grade
    NÃO devolve a NL direto - abre a tela "Justificar Quebra da Ordem
    Cronológica". Esta função faz todo esse trecho:

        1. clica no registro (o certo, pela NL/CE) e espera a tela abrir;
        2. escolhe o motivo da quebra (lupa -> Confirmar -> linha do código);
        3. preenche a Data de Publicação e o texto da Justificativa;
        4. clica em Confirmar e espera a tela principal receber a NL.

    `confirmar=False` (modo simulação) para no passo 3, ANTES de confirmar a
    justificativa, para que nada seja registrado no SIGEF.

    Devolve RESULTADO_SELECIONADO, RESULTADO_SIMULADO ou RESULTADO_FALHOU
    (a linha deve ser pulada). As janelas abertas entram em `janelas`, para
    quem chamou fechá-las.
    """
    popup_justificativa = None

    for tentativa in range(1, TENTATIVAS_CLIQUE_GRADE + 1):
        try:
            registro_grade.first.wait_for(state="visible", timeout=TIMEOUT_CLIQUE_GRADE)

            indice = _indice_registro_ordem_cronologica(popup, numero_nl, numero_ce, numero_linha)
            if indice is None:
                return RESULTADO_FALHOU

            desfecho = _clicar_registro_e_aguardar_desfecho(
                page, context, registro_grade.nth(indice), TIMEOUT_CLIQUE_GRADE
            )
            if desfecho == DESFECHO_NL_NA_TELA:
                # A justificativa NÃO era necessária: o SIGEF devolveu a NL direto.
                # Antes, isso só era percebido depois de esperar 8s pela janela.
                if _tela_principal_recebeu_nl(page, numero_linha, tentativa):
                    log_info(f"Linha {numero_linha}: a justificativa da quebra não apareceu. Seguindo o fluxo normal.")
                    return RESULTADO_SELECIONADO
                raise PlaywrightTimeoutError("a NL chegou, mas a tela principal não terminou de carregar")
            if desfecho is None:
                raise PlaywrightTimeoutError(
                    f"nem a tela de justificativa abriu nem a NL chegou em {TIMEOUT_CLIQUE_GRADE} ms"
                )

            popup_justificativa = desfecho
            break
        except Exception as erro:
            # A justificativa só aparece às vezes. Se ela não abriu mas a tela
            # principal já recebeu a NL, o fluxo segue normalmente (sem repetir o clique).
            page.bring_to_front()
            if _tela_principal_recebeu_nl(page, numero_linha, tentativa):
                log_info(f"Linha {numero_linha}: a justificativa da quebra não apareceu. Seguindo o fluxo normal.")
                return RESULTADO_SELECIONADO

            log_aviso(
                f"Linha {numero_linha}: o clique no registro não abriu a tela de justificativa "
                f"(tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE}): {erro}"
            )
            if popup.is_closed():
                break
            popup.bring_to_front()

    if popup_justificativa is None:
        log_erro(
            f"Linha {numero_linha}: não foi possível abrir a tela de justificativa da quebra "
            f"da ordem cronológica. Pulando para a próxima linha."
        )
        return RESULTADO_FALHOU

    janelas.append(popup_justificativa)
    observador = diagnostico.observar(popup_justificativa)  # anota diálogos/erros para o diagnóstico

    # Só o DOM pronto e o campo da data visível. O `networkidle` que havia aqui
    # custava >= 0,5s por linha (janela recém-aberta) sem proteger nada: o passo
    # seguinte abre outra janela, que tem a própria espera.
    campo_data = popup_justificativa.locator("#txtDataPublicacao_SIGEFData")
    with cronometrar("PP OC: abrir tela da justificativa"):
        popup_justificativa.wait_for_load_state("domcontentloaded")
        campo_data.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)

    if not _escolher_motivo_quebra(context, popup_justificativa, janelas, motivo, numero_linha):
        return RESULTADO_FALHOU

    # Escolher o motivo faz postback na tela da justificativa: só preenche
    # data e texto quando ela parar, senão o recarregamento apagaria os campos.
    aguardar_pagina_ociosa(popup_justificativa, timeout=TIMEOUT_CLIQUE_GRADE)

    campo_data.fill(data_publicacao)
    popup_justificativa.locator("#txtJustificativa").fill(justificativa)

    if not confirmar:
        return RESULTADO_SIMULADO

    _confirmar_justificativa(popup_justificativa, numero_linha, data_publicacao, justificativa)

    recusa = _aguardar_fim_da_justificativa(popup_justificativa)
    if recusa:
        log_erro(f"Linha {numero_linha}: o SIGEF não aceitou a justificativa - {recusa}")
        if recusa == MOTIVO_SEM_RESPOSTA:
            diagnostico.salvar(popup_justificativa, "justificativa_sem_resposta", observador, context, recusa)
        return RESULTADO_FALHOU

    # Justificativa aceita: fecha a janela dela (botão "Fechar") e volta para a
    # tela principal (ela continua aberta, só mostrando a mensagem de sucesso).
    # O "Fechar" é clicado já e, ENQUANTO a janela se fecha, a tela principal é
    # aguardada; só depois se confere que a janela fechou. Mesmas garantias de
    # antes (janela fechada E NL na tela), sem somar as duas esperas.
    fechar_clicado = _clicar_fechar_sem_esperar(popup_justificativa)
    nl_chegou = _aguardar_nl_na_tela_principal(page)

    if not _fechar_janela_justificativa(popup_justificativa, numero_linha, fechar_ja_clicado=fechar_clicado):
        diagnostico.salvar(popup_justificativa, "justificativa_nao_fecha", observador, context)
        return RESULTADO_FALHOU
    page.bring_to_front()

    # Se a NL só chega depois que a janela some (fechada por outro caminho),
    # confere mais uma vez agora que ela fechou.
    if not nl_chegou and not _aguardar_nl_na_tela_principal(page):
        diagnostico.salvar(page, "nl_nao_chegou_na_tela_principal", observador, context)
        log_erro(
            f"Linha {numero_linha}: a justificativa foi confirmada, mas a tela de preparação "
            f"não recebeu a Nota de Lançamento. Pulando para a próxima linha."
        )
        return RESULTADO_FALHOU

    return RESULTADO_SELECIONADO


def ler_tabela_naturezas_rendimento(popup: "Page"):
    """
    Lê a grade `#dtgNatRendimento` do popup "Natureza de Rendimento REINF" de
    uma vez só, via JavaScript: posição (`indice`, usada para clicar), código
    (ex: "17099") e texto da linha (`descricao`, usada nas mensagens).
    """
    return popup.locator("#dtgNatRendimento").evaluate(r"""
        table => [...table.querySelectorAll("td.GridLink")].map((td, indice) => ({
            indice: indice,
            codigo: (td.textContent || "").trim(),
            descricao: (td.closest("tr").innerText || "").replace(/\s+/g, " ").trim()
        }))
    """)


@cronometrado("PP OC: natureza do rendimento")
def _escolher_natureza_rendimento(page: "Page", context: "BrowserContext", janelas: list,
                                  natureza: str, numero_linha: int) -> bool:
    """
    Na aba REINF: abre a pesquisa da natureza do rendimento (lupa), confirma a
    consulta e clica na linha cujo código é o escolhido nos Parâmetros. O
    popup se fecha sozinho e o código volta para a tela principal.

    Como no motivo da quebra, o clique é repetido (até `TENTATIVAS_CLIQUE_GRADE`)
    enquanto o código não chegar à tela. Retorna True com a natureza selecionada.
    """
    with context.expect_page() as popup_info:
        page.locator("#txtNaturezaRendimento_BtnPesquisa").click()

    popup_natureza = popup_info.value
    janelas.append(popup_natureza)

    botao_consultar = popup_natureza.locator("#btnConfirmar")
    botao_consultar.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)

    mensagem_erro = popup_natureza.locator("td.SIGEFMensagemErro")
    resultado_grade = popup_natureza.locator("#dtgNatRendimento td.GridLink")

    botao_consultar.click()

    if not _aguardar_resultado_ou_erro_grade(resultado_grade, mensagem_erro):
        log_erro(f"Linha {numero_linha}: o SIGEF não listou nenhuma natureza de rendimento REINF.")
        return False

    linhas = ler_tabela_naturezas_rendimento(popup_natureza)
    alvo = next((l for l in linhas if oc.normalizar_natureza(l["codigo"]) == natureza), None)

    if alvo is None:
        codigos = ", ".join(str(l["codigo"]) for l in linhas) or "(grade vazia)"
        log_erro(
            f"Linha {numero_linha}: a natureza de rendimento {natureza} não está na lista do "
            f"SIGEF (códigos listados: {codigos})."
        )
        return False

    for tentativa in range(1, TENTATIVAS_CLIQUE_GRADE + 1):
        if not popup_natureza.is_closed():
            try:
                resultado_grade.nth(alvo["indice"]).click(timeout=TIMEOUT_CLIQUE_GRADE)
            except Exception as erro:
                if not (popup_natureza.is_closed() or "has been closed" in str(erro)):
                    log_aviso(
                        f"Linha {numero_linha}: falha ao clicar na natureza {natureza} "
                        f"(tentativa {tentativa}): {erro}"
                    )

        try:
            popup_natureza.wait_for_event("close", timeout=TIMEOUT_POPUP_FECHAR)
        except Exception:
            pass

        if popup_natureza.is_closed() or aguardar_campo_com_valor_por_id(
            page, "NaturezaRendimento", TIMEOUT_CONFERIR_MOTIVO_QUEBRA
        ):
            fechar_paginas([popup_natureza])
            page.bring_to_front()
            return True

        log_aviso(
            f"Linha {numero_linha}: a natureza {natureza} não chegou à tela "
            f"(tentativa {tentativa} de {TENTATIVAS_CLIQUE_GRADE}). Repetindo."
        )

    log_erro(f"Linha {numero_linha}: não foi possível selecionar a natureza de rendimento {natureza}.")
    return False


@cronometrado("PP OC: aba REINF completa")
def _preencher_aba_reinf(page: "Page", context: "BrowserContext", janelas: list,
                         natureza: str, numero_linha: int) -> bool:
    """
    Aba REINF da PP Ordem Cronológica (entre as Retenções e a Confirmação):

        1. abre a aba REINF;
        2. escolhe a natureza do rendimento (lupa -> Confirmar -> linha do código);
        3. seleciona "Motivo de não retenção do IRRF" = 9 (Outros), conferindo
           que a opção ficou marcada.

    Retorna False (a linha deve ser pulada) se algum passo falhar.
    """
    clicar_e_aguardar_elemento(page, "img[src*='Aba_REINF' i]", "#txtNaturezaRendimento_BtnPesquisa")

    if not _escolher_natureza_rendimento(page, context, janelas, natureza, numero_linha):
        return False

    # Escolher a natureza faz postback; `selecionar_combo_com_conferencia` já
    # espera a tela parar antes de mexer no combo (e confere depois).
    combo_motivo = page.locator("#cboMotivoNaoRetencaoIRRF")
    if not selecionar_combo_com_conferencia(page, combo_motivo, oc.MOTIVO_NAO_RETENCAO_IRRF):
        log_erro(
            f"Linha {numero_linha}: não foi possível selecionar o motivo de não retenção do "
            f"IRRF ({oc.MOTIVO_NAO_RETENCAO_IRRF} - Outros)."
        )
        return False

    return True


@cronometrado("PP: domicílio bancário")
def _selecionar_domicilio_bancario(page: "Page", context: "BrowserContext",
                                   banco: str, agencia: str, conta: str) -> bool:
    """
    Abre o popup "Pesquisar Domicílio Bancário", pesquisa pelo banco da
    planilha (coluna E) e seleciona a linha em que os TRÊS dados conferem:
    banco (coluna E), agência (coluna F) e conta (coluna G) - todos
    comparados por `normalizar_chave_bancaria`, nunca como texto bruto
    (a planilha traz "1 / 1178-9 / 74.508-1" e o SIGEF mostra
    "001 / 01178-9 / 0000745081").

    Mesmo padrão de `_selecionar_credor_por_cpf` e
    `_selecionar_empenho_por_numero` (popup -> preencher -> confirmar ->
    selecionar item), inclusive no retorno:

        (True, "")       -> domicílio encontrado e selecionado.
        (False, sigef)   -> nenhuma linha atende aos três critérios; a linha
                            deve ser pulada. `sigef` traz as chaves
                            normalizadas que o SIGEF listou (ex:
                            "1/41580/52825"), para irem à coluna da PP.
    """
    banco_alvo = normalizar_chave_bancaria(banco)
    agencia_alvo = normalizar_chave_bancaria(agencia)
    conta_alvo = normalizar_chave_bancaria(conta)

    # Sub-etapas cronometradas: mostram no "Tempo por etapa" onde vai o
    # 1,6s médio desta etapa antes de otimizar qualquer espera dela.
    with cronometrar("PP domicílio: abrir popup"):
        with context.expect_page() as popup_info:
            page.locator("#txtConta_BtnPesquisa").click()

        popup = popup_info.value

        campo_banco = popup.locator("#txtCdBanco")
        campo_banco.wait_for(state="visible")
    campo_banco.fill(banco_alvo.zfill(3))

    mensagem_erro = popup.locator("td.SIGEFMensagemErro")
    resultado_grade = popup.locator("#dtgDomicilioBancario td.GridLink")

    with cronometrar("PP domicílio: pesquisar e ler grade"):
        popup.locator("#btnConfirmar").click()
        achou_grade = _aguardar_resultado_ou_erro_grade(resultado_grade, mensagem_erro)
        linhas_grade = ler_tabela_domicilio_bancario(popup) if achou_grade else []

    if not achou_grade:
        log_aviso(
            f"Banco {banco_alvo}: nenhum domicílio bancário listado pelo SIGEF. "
            f"Pulando para a próxima linha."
        )
        fechar_paginas([popup])
        page.bring_to_front()
        return False, "(grade vazia)"

    encontrado = next(
        (
            linha for linha in linhas_grade
            if normalizar_chave_bancaria(linha["banco"]) == banco_alvo
            and normalizar_chave_bancaria(linha["agencia"]) == agencia_alvo
            and normalizar_chave_bancaria(linha["conta"]) == conta_alvo
        ),
        None,
    )

    if encontrado is None:
        # Loga a chave JÁ NORMALIZADA dos dois lados. Comparar os valores
        # brutos no log engana: caracteres diferentes podem ser idênticos na
        # tela (ver `latinizar_homoglifos`). Com as chaves normalizadas dá
        # para ver na hora QUAL dos três campos não bateu.
        disponiveis = " ; ".join(
            f'{normalizar_chave_bancaria(l["banco"])}/'
            f'{normalizar_chave_bancaria(l["agencia"])}/'
            f'{normalizar_chave_bancaria(l["conta"])}'
            for l in linhas_grade
        ) or "(grade vazia)"

        log_aviso(
            f"Domicílio bancário não encontrado (Banco: {banco} | Agência: {agencia} | "
            f"Conta: {conta}). Pulando para a próxima linha."
        )
        log_info(
            f"    planilha (normalizado): {banco_alvo}/{agencia_alvo}/{conta_alvo}\n"
            f"    SIGEF    (normalizado): {disponiveis}"
        )
        # Guarda o popup (HTML + foto) para descobrir a causa: formato da
        # conta, grade paginada ou conta que o favorecido não tem no SIGEF.
        diagnostico.salvar(
            popup, "pp_domicilio_nao_encontrado", contexto=context, silencioso=True,
            detalhe=f"planilha {banco_alvo}/{agencia_alvo}/{conta_alvo} | SIGEF {disponiveis}",
        )
        fechar_paginas([popup])
        page.bring_to_front()
        return False, disponiveis

    # O clique fecha o popup. NÃO esperar carregamento nele: a aba está
    # sendo destruída e qualquer `wait_for_load_state` fica pendurado até
    # estourar o timeout - espera-se apenas o evento de fechamento.
    try:
        with cronometrar("PP domicílio: clicar na conta"):
            resultado_grade.nth(encontrado["indice"]).click()
    except Exception as erro:
        # Clicar na conta fecha o popup no meio do clique: o Playwright acusa
        # "Target page ... has been closed", mas a conta já foi devolvida à tela
        # principal (mesmo caso do motivo/natureza). Só é erro se o popup
        # continua aberto. (Achado pelo diagnóstico automático, linha 9 da PP OC.)
        if not (popup.is_closed() or "has been closed" in str(erro)):
            raise

    try:
        with cronometrar("PP domicílio: esperar popup fechar"):
            popup.wait_for_event("close", timeout=TIMEOUT_POPUP_FECHAR)
    except Exception:
        # Não fechou sozinho (`fechar_paginas` resolve). Só conta as vezes que
        # bateu no teto: se for quase sempre, esse teto pode encolher.
        somar("PP domicílio: popup não fechou sozinho (bateu no teto)", 0)

    fechar_paginas([popup])
    page.bring_to_front()
    return True, ""


def _ano_do_documento(codigo_completo: str, ano_padrao=None) -> str:
    """
    Devolve o ano (prefixo "AAAA") de um identificador do SIGEF gravado na
    planilha (ex: "2027NL065995" -> "2027"). Quando a célula traz só o
    número, sem prefixo, usa `ano_padrao` (o ano do exercício da
    automação - ver `constantes.ano_do_exercicio`) ou, sem ele, o ano atual.
    Assim, em janeiro, uma NL "065995" sem prefixo continua sendo procurada
    no exercício certo.
    """
    texto = str(codigo_completo).strip()
    if REGEX_PREFIXO_DOCUMENTO.match(texto):
        return texto[:4]
    return str(ano_padrao or datetime.now().year)


def _executar_pp(dados, config=None, worksheet=None, ordem_cronologica=False):
    """
    Automação: PP (Preparação de Pagamento de Despesa Empenhada).

    `ordem_cronologica=False` é a PP de sempre (caminho "Não obedece ordem
    cronológica"). `ordem_cronologica=True` é a "PP Ordem Cronológica": o
    mesmo fluxo, mas pelo link "Obedece Ordem Cronológica" e, ao escolher o
    registro, com a tela de justificativa da quebra no meio (ver
    `_selecionar_registro_com_quebra_justificada`). Todo o resto é
    idêntico nas duas.

    Fluxo (repetido por completo a cada linha, já que a confirmação e o
    Limpar resetam a tela a cada iteração):
        1. Conecta 1 única vez à aba do SIGEF na tela de preparação de
           pagamento (a única etapa que ocorre 1 única vez).
        2. Para cada linha da planilha: preenche a gestão e a data de
           referência (Data configurada no sistema) e abre a pesquisa de
           Nota de Lançamento.
        3. Na janela de pesquisa, entra em "Não obedece ordem
           cronológica" (ou "Obedece", na PP Ordem Cronológica) e informa a NL (coluna J) e a Despesa Certificada
           (coluna I), ambas sem o prefixo "AAAA+sigla", e seleciona o
           registro.
        4. Seleciona o tipo de ordem bancária e escolhe o domicílio
           bancário cujo banco (coluna E), agência (coluna F) e conta
           (coluna G) conferem com a planilha.
        5. Confirma as retenções e o lançamento. Se o SIGEF devolver
           sucesso, grava o número da PP (com prefixo, ex: "2026PP039772")
           na coluna K; se devolver erro (ex: "Saldo insuficiente..."),
           grava a própria mensagem do SIGEF nessa mesma coluna.
        6. Limpa o formulário (`img[src*='Limpar.GIF']`) e segue para a
           próxima linha.
    """
    if sync_playwright is None:
        log_erro("A biblioteca 'playwright' não está instalada.")
        log_info("Instale com: pip install playwright && playwright install")
        return

    if not dados:
        log_aviso("Nenhuma linha para processar na automação PP.")
        return

    config = config or {}
    linha_inicial = config.get("linha_inicial", 2)
    data_referencia = config.get("data", "")

    motivo_quebra = justificativa = data_publicacao = natureza_rendimento = None
    if ordem_cronologica:
        # Confere TUDO antes de abrir o SIGEF: sem motivo, texto e data não
        # adianta começar (cada linha falharia na tela de justificativa).
        erros_parametros = oc.validar_parametros(config)
        if erros_parametros:
            for erro in erros_parametros:
                log_erro(f"PP Ordem Cronológica: {erro}")
            log_erro("PP Ordem Cronológica não iniciada: corrija os itens acima e rode de novo.")
            return
        motivo_quebra = oc.normalizar_motivo(config.get(oc.CHAVE_MOTIVO))
        justificativa = oc.montar_justificativa(config)
        data_publicacao = oc.data_publicacao(config)
        natureza_rendimento = oc.normalizar_natureza(config.get(oc.CHAVE_NATUREZA))

    with sync_playwright() as p:
        try:
            log_info(f"Exercício do SIGEF: {ano_do_exercicio(config)}.")
            if ordem_cronologica:
                log_info(f"PP Ordem Cronológica - motivo da quebra: {oc.rotulo_motivo(motivo_quebra, 110)}")
                log_info(f"PP Ordem Cronológica - natureza do rendimento REINF: {oc.rotulo_natureza(natureza_rendimento, 110)}")
            context, page = conectar_e_obter_pagina_sigef(p, url_do_exercicio(URL_PP_SIGEF, config), MARCADOR_URL_PP)
        except Exception as erro:
            log_erro(f"Erro ao conectar à tela de preparação de pagamento do SIGEF: {erro}")
            return

        # Locators reaproveitados em TODAS as linhas - buscados uma única
        # vez fora do loop (reduz consultas ao DOM e chamadas ao Playwright).
        campo_gestao = page.locator("#txtGestao_SIGEFPesquisa")
        campo_data_referencia = page.locator("#txtDataReferencia_SIGEFData")
        botao_pesquisar_nl = page.locator("#txtNotaLancamento_BtnPesquisa")
        combo_tipo_ordem = page.locator("#cboTipoOrdemBancaria")

        # Clica em "Limpar" assim que a página carrega, antes de começar o
        # loop - garante que o formulário comece limpo, mesmo que a aba
        # reaproveitada tenha ficado com dados de uma execução anterior.
        try:
            limpar_formulario(page)
        except Exception as erro:
            log_aviso(f"Não foi possível clicar em Limpar ao iniciar a PP: {erro}")

        total_processadas = 0

        # ---- Parte em loop até a última linha da planilha ------------------
        for indice, linha in enumerate(dados):
            if parar_antes_da_linha(linha_inicial + indice):
                break
            if pular_linha(linha_inicial + indice, obter_celula(linha, colunas.COL_PP_GERADA - 1), "PP"):
                continue  # já feita (ou fora das linhas a refazer): nem abre o SIGEF
            if not garantir_tela_limpa(page):
                log_erro(
                    f"Linha {linha_inicial + indice}: a tela do SIGEF não pôde ser limpa depois "
                    f"da linha anterior. Automação parada para não reaproveitar dados dela - "
                    f"confira a tela e rode de novo a partir desta linha."
                )
                break
            with linha_em_execucao("PP", worksheet, linha_inicial + indice, colunas.COL_PP_GERADA, indice + 1, len(dados)) as execucao_linha:
                numero_linha = linha_inicial + indice
                janelas = []

                numero_nl = obter_celula(linha, colunas.COL_PP_NL)
                numero_ce = obter_celula(linha, colunas.COL_PP_CE)
                banco = obter_celula(linha, colunas.COL_PP_BANCO)
                agencia = obter_celula(linha, colunas.COL_PP_AGENCIA)
                conta = obter_celula(linha, colunas.COL_PP_CONTA)

                if not numero_nl or not numero_ce:
                    log_aviso(f"Linha {numero_linha}: NL ou CE vazia. Pulando.")
                    continue

                if not banco or not agencia or not conta:
                    log_aviso(f"Linha {numero_linha}: banco, agência ou conta vazio. Pulando.")
                    continue

                if eh_simulado(numero_nl) or eh_simulado(numero_ce):
                    log_aviso(
                        f"Linha {numero_linha}: a CE ou a NL desta linha foi só SIMULADA - a PP "
                        f"precisa de CE e NL de verdade. Pulando."
                    )
                    continue

                execucao_linha.tentando()
                try:
                    campo_gestao.fill("00001")
                    campo_data_referencia.fill(data_referencia)

                    with context.expect_page() as pagina_pesquisa_info:
                        botao_pesquisar_nl.click()

                    pagina_pesquisa = pagina_pesquisa_info.value
                    janelas.append(pagina_pesquisa)

                    # Espera o link que será usado, em vez de esperar a rede parar.
                    link_fora_ordem = pagina_pesquisa.locator(
                        "#lnkObedeceOrdemCronologica" if ordem_cronologica
                        else "#lnkNaoObedeceOrdemCronologica"
                    )
                    link_fora_ordem.wait_for(state="visible")

                    with context.expect_page() as pagina_lancamento_info:
                        link_fora_ordem.click()

                    pagina_lancamento = pagina_lancamento_info.value
                    janelas.append(pagina_lancamento)

                    campo_sigla_nl = pagina_lancamento.locator("#txtNotaLancamentoSigla")
                    campo_sigla_nl.wait_for(state="visible")

                    ano_exercicio = ano_do_exercicio(config)
                    campo_sigla_nl.fill(_ano_do_documento(numero_nl, ano_exercicio))
                    pagina_lancamento.locator("#txtDespesaCertificadaSigla").fill(_ano_do_documento(numero_ce, ano_exercicio))
                    pagina_lancamento.locator("#txtNotaLancamento_SIGEFPesquisa").fill(
                        extrair_numero_documento(numero_nl).zfill(6)
                    )
                    pagina_lancamento.locator("#txtDespesaCertificada_SIGEFPesquisa").fill(
                        extrair_numero_documento(numero_ce).zfill(6)
                    )
                    pagina_lancamento.locator("#btnConfirmar").click()

                    # Espera o postback da pesquisa terminar e a GRADE existir na
                    # tela antes de qualquer leitura ou clique - sem isso, a
                    # comparação rodava com a tabela ainda vazia.
                    aguardar_pagina_estavel(pagina_lancamento)
                    pagina_lancamento.wait_for_selector(
                        "#divdtgGerarOrdemCronologica", timeout=TIMEOUT_PADRAO_SIGEF
                    )

                    registro_grade = pagina_lancamento.locator("#divdtgGerarOrdemCronologica td.GridLink")
                    mensagem_erro_grade = pagina_lancamento.locator("td.SIGEFMensagemErro")

                    if not _aguardar_resultado_ou_erro_grade(registro_grade, mensagem_erro_grade):
                        log_aviso(
                            f"Linha {numero_linha}: nenhuma preparação encontrada para a NL "
                            f"{numero_nl} / CE {numero_ce}. Pulando para a próxima linha."
                        )
                        fechar_paginas(janelas)
                        page.bring_to_front()
                        continue

                    if ordem_cronologica:
                        resultado_selecao = _selecionar_registro_com_quebra_justificada(
                            page, context, pagina_lancamento, registro_grade, janelas,
                            numero_nl, numero_ce, numero_linha,
                            motivo_quebra, justificativa, data_publicacao,
                            confirmar=not em_simulacao(),
                        )
                    elif _selecionar_registro_ordem_cronologica(
                        page, pagina_lancamento, registro_grade,
                        numero_nl, numero_ce, numero_linha
                    ):
                        resultado_selecao = RESULTADO_SELECIONADO
                    else:
                        resultado_selecao = RESULTADO_FALHOU

                    if resultado_selecao == RESULTADO_SIMULADO:
                        # MODO SIMULAÇÃO da PP Ordem Cronológica: NL/CE localizadas,
                        # motivo escolhido e justificativa preenchida - para ANTES de
                        # confirmar a justificativa (nada é registrado no SIGEF).
                        execucao_linha.simulado_ok(
                            f"NL {numero_nl}, motivo {motivo_quebra} e justificativa preenchidos, "
                            f"sem confirmar"
                        )
                        fechar_paginas(janelas)
                        page.bring_to_front()
                        limpar_formulario(page)
                        total_processadas += 1
                        continue

                    if resultado_selecao != RESULTADO_SELECIONADO:
                        fechar_paginas(janelas)
                        limpar_formulario(page)
                        continue

                    with cronometrar("PP: fechar janelas da seleção"):
                        fechar_paginas(janelas)
                        page.bring_to_front()

                    # O Tipo de Ordem Bancária só depois que a NL está NA TELA: escolhido
                    # antes, a recarga do SIGEF que traz a NL apagaria tudo.
                    if not _aguardar_nl_preenchida(page, TIMEOUT_CLIQUE_GRADE):
                        log_erro(
                            f"Linha {numero_linha}: a Nota de Lançamento não ficou na tela de "
                            f"preparação. Pulando para a próxima linha."
                        )
                        limpar_formulario(page)
                        continue

                    with cronometrar("PP: tipo de ordem bancária"):
                        tipo_ok = selecionar_combo_com_conferencia(page, combo_tipo_ordem, TIPO_ORDEM_BANCARIA_PP)
                    if not tipo_ok:
                        log_erro(
                            f"Linha {numero_linha}: não foi possível selecionar o Tipo de Ordem "
                            f"Bancária. Pulando para a próxima linha."
                        )
                        limpar_formulario(page)
                        continue

                    # Última conferência antes de abrir a pesquisa da conta: se um
                    # postback tardio limpou o combo, a seleção é refeita.
                    if combo_tipo_ordem.input_value() != TIPO_ORDEM_BANCARIA_PP:
                        log_aviso(
                            f"Linha {numero_linha}: o Tipo de Ordem Bancária foi limpo por um "
                            f"recarregamento da tela. Selecionando novamente."
                        )
                        if not selecionar_combo_com_conferencia(page, combo_tipo_ordem, TIPO_ORDEM_BANCARIA_PP):
                            log_erro(
                                f"Linha {numero_linha}: não foi possível manter o Tipo de Ordem "
                                f"Bancária selecionado. Pulando para a próxima linha."
                            )
                            limpar_formulario(page)
                            continue

                    # A seleção do tipo não pode ter coincidido com uma recarga que
                    # apagou a NL: sem ela, a linha para aqui (nada é gravado).
                    if not _nl_preenchida(page):
                        log_erro(
                            f"Linha {numero_linha}: a tela de preparação foi recarregada e perdeu a "
                            f"Nota de Lançamento ao escolher o Tipo de Ordem Bancária. Pulando para a próxima linha."
                        )
                        limpar_formulario(page)
                        continue

                    domicilio_ok, domicilio_sigef = _selecionar_domicilio_bancario(
                        page, context, banco, agencia, conta
                    )
                    if not domicilio_ok:
                        # Só o banco/agência/conta do SIGEF vai para a coluna da PP,
                        # para comparar direto com a planilha e ver qual campo errou.
                        atualizar_status(worksheet, numero_linha, colunas.COL_PP_GERADA, domicilio_sigef)
                        fechar_paginas(janelas)
                        limpar_formulario(page)
                        continue

                    # MODO SIMULAÇÃO: NL/CE localizadas, tipo de OB e domicílio
                    # bancário conferidos - para ANTES das retenções/confirmação
                    # (que gerariam a PP) e limpa o formulário.
                    if em_simulacao():
                        execucao_linha.simulado_ok(f"NL {numero_nl}, conta {banco}/{agencia}/{conta}")
                        limpar_formulario(page)
                        total_processadas += 1
                        continue

                    # Cada clique espera apenas o elemento SEGUINTE aparecer.
                    clicar_e_aguardar_elemento(page, "#btnRetencoes", "img[src*='aba_confirmacao.gif']")

                    if ordem_cronologica and not _preencher_aba_reinf(
                        page, context, janelas, natureza_rendimento, numero_linha
                    ):
                        # Nada foi confirmado: abandona a linha sem registrar a PP.
                        fechar_paginas(janelas)
                        page.bring_to_front()
                        limpar_formulario(page)
                        continue

                    clicar_e_aguardar_elemento(page, "img[src*='aba_confirmacao.gif']", "#btnConfirmar")

                    # Depois deste clique, quem manda é o `wait_for_selector` abaixo.
                    clicar_e_aguardar_elemento(page, "#btnConfirmar")

                    page.wait_for_selector(
                        "td.SIGEFMensagemSucesso, td.SIGEFMensagemErro",
                        timeout=TIMEOUT_PADRAO_SIGEF,
                    )

                    if page.locator("td.SIGEFMensagemErro").count() > 0:
                        # O SIGEF recusou o lançamento (ex: saldo insuficiente ou
                        # data de referência anterior à da NE/NL). O motivo vai
                        # para a coluna K, para aparecer na planilha.
                        mensagem_erro = page.locator("td.SIGEFMensagemErro").first.inner_text().strip()
                        log_erro(f"Linha {numero_linha}: SIGEF recusou a PP - {mensagem_erro}")
                        atualizar_status(worksheet, numero_linha, colunas.COL_PP_GERADA, mensagem_erro)
                        limpar_formulario(page)
                        continue

                    mensagem_sucesso = page.locator("td.SIGEFMensagemSucesso").first.inner_text().strip()
                    busca_pp = REGEX_DOCUMENTO_PP.search(mensagem_sucesso)

                    if busca_pp is None:
                        log_erro(
                            f"Linha {numero_linha}: não foi possível extrair o número da PP "
                            f"da mensagem do SIGEF ({mensagem_sucesso})."
                        )
                        limpar_formulario(page)
                        continue

                    numero_pp = busca_pp.group(0).upper()
                    log_sucesso(f"Linha {numero_linha}: PP '{numero_pp}' gerada.")
                    salvar_valor_gerado(worksheet, numero_linha, colunas.COL_PP_GERADA, numero_pp, rotulo="PP")
                    total_processadas += 1

                    # Limpa o formulário antes de reiniciar o loop na próxima linha.
                    limpar_formulario(page)

                except PlaywrightTimeoutError as erro:
                    log_erro(f"Timeout ao processar a linha {numero_linha} da automação PP: {erro}")
                    fechar_paginas(janelas)
                    page.bring_to_front()
                    try:
                        limpar_formulario(page)
                    except Exception as erro_limpar:
                        log_aviso(f"Linha {numero_linha}: não foi possível clicar em Limpar após o timeout: {erro_limpar}")
                    continue

                except Exception as erro:
                    log_erro(f"Erro ao processar a linha {numero_linha} da automação PP: {erro}")
                    fechar_paginas(janelas)
                    page.bring_to_front()
                    try:
                        limpar_formulario(page)
                    except Exception:
                        pass
                    continue

        log_sucesso(
            f"Automação PP concluída: {total_processadas} de {len(dados)} linha(s) processada(s)."
        )
        return total_processadas


def pp(dados, config=None, worksheet=None):
    """Automação PP (caminho "Não obedece ordem cronológica"). Ver `_executar_pp`."""
    return _executar_pp(dados, config, worksheet, ordem_cronologica=False)


def pp_ordem_cronologica(dados, config=None, worksheet=None):
    """
    Automação PP Ordem Cronológica: a PP pelo caminho "Obedece Ordem
    Cronológica", justificando a quebra (motivo + data + texto, definidos
    nos Parâmetros - ver `amigo.ordem_cronologica`). Ver `_executar_pp`.
    """
    return _executar_pp(dados, config, worksheet, ordem_cronologica=True)


def ler_tabela_pp_geral(page: "Page"):
    """
    Lê de uma vez só a grade `#dtgPP` da tela "Listar Preparação Pagamento
    Geral" - mesmo padrão de `ler_tabela_despesa_certificada` e
    `ler_tabela_domicilio_bancario`: 1 round-trip em vez de 1 chamada ao
    Playwright por célula.

    Devolve, para cada linha clicável (`td.GridLink`):

        indice  - posição na grade, usada depois para clicar sem varrer o
                  DOM de novo.
        texto   - texto da célula clicável, que traz o identificador da PP
                  no formato "AAAAPPnnnnnn" (usado pela Raspar contas).
        celulas - texto de TODAS as células VISÍVEIS da linha (usado pela
                  Raspar PP, que procura o valor da coluna H sem depender
                  da posição fixa da coluna na grade). O filtro
                  `offsetParent !== null` descarta as células ocultas que
                  o SIGEF mantém no HTML.
    """
    # Linha com OB já gerada tem 2 links (PP e OB): só o da PP interessa -
    # escolher o da OB abria o detalhe da Ordem Bancária, que não tem os
    # campos de CE/NL/PP. `indice` continua sendo a posição entre TODOS os
    # `td.GridLink`, para o `.nth()` de quem chama acertar a célula.
    return page.locator("#dtgPP").evaluate("""
        table => [...table.querySelectorAll("td.GridLink")].map((td, indice) =>
            (td.getAttribute("onclick") || "").includes("OrdemBancaria") ? null : {
                indice: indice,
                texto: (td.textContent || "").trim(),
                celulas: [...td.closest("tr").cells]
                    .filter(celula => celula.offsetParent !== null)
                    .map(celula => celula.innerText.trim())
            }).filter(Boolean)
    """)


def _selecionar_favorecido_por_cpf(page: "Page", context: "BrowserContext",
                                   cpf: str) -> bool:
    """
    Seleciona o favorecido pelo CPF na tela "Listar Preparação Pagamento
    Geral".

    NÃO reaproveita `_selecionar_credor_por_cpf` porque esta tela tem um
    passo a mais: o primeiro popup (`#txtFavorecido_BtnPesquisa`) abre uma
    lista genérica, e é o link `#lnkPesquisaCNPJCPFIG` que abre o popup de
    pesquisa por CPF - fechando o primeiro no processo. Por isso o clique
    no link é protegido: o Playwright pode acusar "target closed" quando a
    própria aba que recebeu o clique é destruída, e isso é o comportamento
    esperado, não um erro.

    Retorna:
        True  -> favorecido encontrado e selecionado.
        False -> a pesquisa não retornou nenhuma linha; a linha da
                 planilha deve ser pulada.
    """
    # O campo do SIGEF nesta tela aceita o CPF apenas com dígitos.
    cpf_digitos = REGEX_APENAS_DIGITOS.sub("", str(cpf))

    popup = abrir_popup(context, lambda: page.locator("#txtFavorecido_BtnPesquisa").click())

    with context.expect_page() as popup_cpf_info:
        try:
            popup.locator("#lnkPesquisaCNPJCPFIG").click()
        except PlaywrightError as erro:
            # "closed"/"target closed" aqui é normal: o clique destrói a
            # própria aba. Qualquer outro erro é problema de verdade.
            if "closed" not in str(erro).lower():
                raise

    popup_cpf = popup_cpf_info.value
    aguardar_pagina_estavel(popup_cpf)

    popup_cpf.locator("#btnCPF").click()
    popup_cpf.locator("#txtNuCpf").fill(cpf_digitos)

    mensagem_erro = popup_cpf.locator("td.SIGEFMensagemErro")
    resultado_grade = popup_cpf.locator(
        "#dtgCredor tbody tr:not(.GridCabecalho) td.GridLink"
    )

    popup_cpf.locator("#btnConfirmar").click()

    if not _aguardar_resultado_ou_erro_grade(resultado_grade, mensagem_erro):
        log_aviso(
            f"CPF {cpf_digitos}: nenhum favorecido encontrado no SIGEF. "
            f"Pulando para a próxima linha."
        )
        fechar_paginas([popup_cpf, popup])
        page.bring_to_front()
        return False

    resultado_grade.first.click()
    fechar_paginas([popup_cpf, popup])
    page.bring_to_front()
    return True


def _valor_planilha_para_float(valor) -> float:
    """
    Converte o valor da planilha (coluna H) para float em reais.

    A planilha guarda "840" querendo dizer R$ 840,00, enquanto a grade do
    SIGEF exibe "840,00" - sem essa conversão a comparação nunca bateria.
    Reaproveita `formatar_valor_centavos`, que já é a regra oficial do
    sistema para ler esse formato (e também aceita "1.400,00" e "1400,00").
    """
    return int(formatar_valor_centavos(valor)) / 100


def _linha_grade_tem_valor(celulas, valor_esperado: float) -> bool:
    """
    Diz se alguma célula VISÍVEL da linha da grade é o valor esperado.

    Procura em TODAS as células em vez de olhar uma posição fixa: assim a
    automação não quebra se o SIGEF mudar a ordem das colunas da grade.
    Só tenta converter as células que têm cara de valor monetário BR
    (`REGEX_VALOR_BR`), e a comparação usa tolerância de meio centavo,
    porque float não é exato.
    """
    for celula in celulas:
        texto = str(celula).replace("R$", "").strip()
        if REGEX_VALOR_BR.match(texto):
            if abs(_valor_br_para_float(texto) - valor_esperado) < 0.005:
                return True
    return False


def raspar_pp(dados, config=None, worksheet=None):
    """
    Automação: Raspar PP (Listar Preparação Pagamento Geral).

    Recupera a PP que já foi gerada no SIGEF para cada linha da planilha -
    útil quando a automação PP rodou mas o número não chegou a ser gravado
    (queda de conexão, execução manual etc.).

    Fluxo:
        1. Conecta 1 única vez à tela "Listar Preparação Pagamento Geral".
        2. Para cada linha da planilha:
           a. Preenche a parte fixa (unidade gestora 160001 / gestão 00001).
           b. Pesquisa e seleciona o favorecido pelo CPF (coluna B) e
              confirma - o SIGEF lista TODAS as PPs daquele favorecido.
           c. Procura na grade a(s) linha(s) cujo valor bate com a coluna H.
              Havendo mais de uma, usa a ÚLTIMA (a mais recente).
           d. Abre o detalhe e captura CE, NL e PP.
           e. Se CE e NL conferem com as colunas I e J, grava a PP na
              coluna K e a mensagem de conferência na coluna M. Se NÃO
              conferem, NÃO grava a PP - apenas registra a divergência.
        3. Erro em uma linha nunca interrompe a automação - registra e
           segue para a próxima.

    Toda comparação é feita sobre valores normalizados, nunca texto bruto:
    números de documento por `normalizar_numero_documento` (que resolve o
    "18487" da planilha contra o "2026CE018487" do SIGEF) e valores por
    `_valor_planilha_para_float` (que resolve o "840" contra "840,00").
    """
    if sync_playwright is None:
        log_erro("A biblioteca 'playwright' não está instalada.")
        log_info("Instale com: pip install playwright && playwright install")
        return

    if not dados:
        log_aviso("Nenhuma linha para processar na automação Raspar PP.")
        return

    config = config or {}
    linha_inicial = config.get("linha_inicial", 2)

    with sync_playwright() as p:
        try:
            context, page = conectar_e_obter_pagina_sigef(
                p, url_do_exercicio(URL_RASPAR_CONTA_SIGEF, config), MARCADOR_URL_RASPAR_CONTA
            )
        except Exception as erro:
            log_erro(f"Erro ao conectar à tela de listagem de PP do SIGEF: {erro}")
            return

        campo_unidade_gestora = page.locator("#txtUnidadeGestora")
        campo_gestao = page.locator("#txtGestao_SIGEFPesquisa")
        botao_confirmar = page.locator("#btnConfirmar")
        linhas_grid_link = page.locator("#dtgPP td.GridLink")

        total_processadas = 0
        total_correspondentes = 0
        total_divergentes = 0

        for indice, linha in enumerate(dados):
            if parar_antes_da_linha(linha_inicial + indice):
                break
            informar_progresso(indice + 1, len(dados))
            numero_linha = linha_inicial + indice

            cpf = obter_celula(linha, colunas.COL_RASPAR_PP_CPF)
            valor_bruto = obter_celula(linha, colunas.COL_RASPAR_PP_VALOR)
            ce_esperada = obter_celula(linha, colunas.COL_RASPAR_PP_CE)
            nl_esperada = obter_celula(linha, colunas.COL_RASPAR_PP_NL)

            if not cpf or not valor_bruto:
                log_aviso(f"Linha {numero_linha}: CPF ou valor (coluna H) vazio. Pulando.")
                continue

            if eh_simulado(ce_esperada) or eh_simulado(nl_esperada):
                log_aviso(f"Linha {numero_linha}: CE ou NL só simulada - nada para buscar. Pulando.")
                continue

            if not ce_esperada or not nl_esperada:
                log_aviso(
                    f"Linha {numero_linha}: CE (coluna I) ou NL (coluna J) vazia - "
                    f"sem elas não há como conferir a PP. Pulando."
                )
                continue

            try:
                valor_esperado = _valor_planilha_para_float(valor_bruto)
            except (ValueError, TypeError):
                log_aviso(
                    f"Linha {numero_linha}: valor '{valor_bruto}' (coluna H) não é "
                    f"numérico. Pulando."
                )
                continue

            log_info(
                f"Linha {numero_linha}: procurando PP de {formatar_valor_br(valor_bruto)} "
                f"para o CPF {formatar_cpf(cpf)}..."
            )

            paginas_antes = list(context.pages)
            try:
                # Parte fixa refeita A CADA linha: a tela faz postback ao
                # confirmar e ao selecionar o favorecido, e os campos podem
                # voltar em branco.
                campo_unidade_gestora.fill("160001")
                campo_gestao.fill("00001")

                if not _selecionar_favorecido_por_cpf(page, context, cpf):
                    continue

                botao_confirmar.click()
                aguardar_pagina_estavel(page)

                registros = ler_tabela_pp_geral(page)
                if not registros:
                    log_aviso(
                        f"Linha {numero_linha}: nenhuma PP listada para este favorecido. "
                        f"Pulando para a próxima linha."
                    )
                    continue

                candidatos = [
                    registro for registro in registros
                    if len(registro["celulas"]) > 1
                    and _linha_grade_tem_valor(registro["celulas"], valor_esperado)
                ]

                if not candidatos:
                    log_aviso(
                        f"Linha {numero_linha}: nenhuma PP na grade com o valor "
                        f"{formatar_valor_br(valor_bruto)}. Pulando para a próxima linha."
                    )
                    continue

                # Havendo mais de uma PP com o mesmo valor, a ÚLTIMA da grade
                # é a mais recente - é ela que interessa.
                escolhido = candidatos[-1]
                if len(candidatos) > 1:
                    log_aviso(
                        f"Linha {numero_linha}: {len(candidatos)} PPs com o valor "
                        f"{formatar_valor_br(valor_bruto)}. Usando a última (mais recente)."
                    )

                detalhe = abrir_popup(context, lambda: linhas_grid_link.nth(escolhido["indice"]).click())

                ce_sigef = detalhe.locator("#txtNuDespesaCertificada").input_value()
                nl_sigef = detalhe.locator("#txtNotaLancamento").input_value()
                pp_sigef = detalhe.locator("#txtNuPreparacaoPagamento").input_value()

                try:
                    detalhe.locator("#SIGEFBotoesImpressao_BtnFechar").click()
                except Exception:
                    # O botão pode não estar presente/visível; `fechar_paginas`
                    # encerra a aba de qualquer forma.
                    pass
                fechar_paginas([detalhe])
                page.bring_to_front()

                ce_confere = (
                    normalizar_numero_documento(ce_sigef)
                    == normalizar_numero_documento(ce_esperada)
                )
                nl_confere = (
                    normalizar_numero_documento(nl_sigef)
                    == normalizar_numero_documento(nl_esperada)
                )

                if ce_confere and nl_confere:
                    log_sucesso(
                        f"Linha {numero_linha}: {pp_sigef} corresponde à CE e NL da planilha."
                    )
                    salvar_valor_gerado(
                        worksheet, numero_linha, colunas.COL_PP_GERADA, pp_sigef, rotulo="Raspar PP"
                    )
                    atualizar_status(
                        worksheet, numero_linha, colunas.COL_RASPAR_PP_OBSERVACAO,
                        f"PP {pp_sigef} correspondente à CE {ce_sigef} e NL {nl_sigef}"
                    )
                    total_correspondentes += 1
                else:
                    # PP divergente NÃO vai para a coluna K - gravar um número
                    # errado ali contaminaria as automações seguintes, que
                    # leem essa coluna.
                    divergencias = []
                    if not ce_confere:
                        divergencias.append(f"CE {ce_sigef} != {ce_esperada}")
                    if not nl_confere:
                        divergencias.append(f"NL {nl_sigef} != {nl_esperada}")

                    log_aviso(
                        f"Linha {numero_linha}: {pp_sigef} NÃO corresponde à CE e NL da "
                        f"planilha ({'; '.join(divergencias)}). PP não gravada na coluna K."
                    )
                    atualizar_status(
                        worksheet, numero_linha, colunas.COL_RASPAR_PP_OBSERVACAO,
                        f"PP {pp_sigef} NÃO corresponde: {'; '.join(divergencias)}"
                    )
                    total_divergentes += 1

                total_processadas += 1

            except PlaywrightTimeoutError as erro:
                log_erro(f"Timeout ao processar a linha {numero_linha} da Raspar PP: {erro}")
                continue
            except Exception as erro:
                log_erro(f"Erro ao processar a linha {numero_linha} da Raspar PP: {erro}")
                continue
            finally:
                # Popup que ficou aberto quando a linha falhou é reaproveitado
                # pelo SIGEF (mesmo nome de janela), e o `expect_page` das
                # linhas seguintes espera 30s em vão - erro em cascata.
                try:
                    fechar_paginas([aba for aba in context.pages if aba not in paginas_antes])
                    page.bring_to_front()
                except Exception:
                    pass

        log_sucesso(
            f"Automação Raspar PP concluída: {total_processadas} de {len(dados)} "
            f"linha(s) processada(s) - {total_correspondentes} correspondente(s) e "
            f"{total_divergentes} divergente(s)."
        )
        return total_processadas



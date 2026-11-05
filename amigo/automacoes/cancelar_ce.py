# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Automação Cancelar CE (Cancelar Saldo de Despesa Certificada = apagar a CE)."""
import time

from .. import cancelar_nl as cn
from .. import colunas
from ..constantes import (
    URL_CANCELAR_CE_SIGEF, MARCADOR_URL_CANCELAR_CE, TIMEOUT_PADRAO_SIGEF, ano_do_exercicio, url_do_exercicio,
)
from ..execucao import eh_simulado, em_simulacao, linha_em_execucao, parar_antes_da_linha, pular_linha
from ..excel import atualizar_status, obter_celula, salvar_valor_gerado
from ..log import log_aviso, log_erro, log_info, log_sucesso
from ..navegador import conectar_e_obter_pagina_sigef
from ..playwright_compat import sync_playwright, Page, PlaywrightTimeoutError
from ..utils import normalizar_numero_documento
from .cancelar_nl import _clicar_e_esperar, _mensagem_erro_sigef

# Quanto esperar a caixa "Inativo" aparecer depois de pesquisar a CE. Curto de
# propósito: CE que não existe (ou já cancelada) responde logo.
TIMEOUT_CAIXA_INATIVO = 10000


def _aguardar_caixa_inativo(page: "Page") -> bool:
    """
    Espera a pesquisa TRAZER a CE: campo "Situação" preenchido e a caixa
    `#chkFlInativo` (a que apaga a CE) visível. Desiste antes se o SIGEF já
    mostrou uma mensagem de erro.

    A caixa sozinha não prova nada: no SIGEF ela fica visível sempre, mesmo
    quando a pesquisa não trouxe a CE (ex: CE com NL ainda ativa) - e aí o
    Confirmar só devolvia "Não é possível confirmar a operação sem pesquisar
    previamente", escondendo o motivo real.
    """
    caixa = page.locator("#chkFlInativo").first
    situacao = page.locator("#txtSituacao").first
    prazo = time.monotonic() + (TIMEOUT_CAIXA_INATIVO / 1000)
    while time.monotonic() < prazo:
        try:
            caixa.wait_for(state="visible", timeout=250)
            if situacao.input_value().strip():
                return True
        except PlaywrightTimeoutError:
            pass
        if _mensagem_erro_sigef(page):
            return False
        time.sleep(0.05)
    return False


def _voltar_ao_comeco(page: "Page", url: str) -> None:
    """Prepara a tela para a próxima linha abrindo-a de novo (assim a linha
    seguinte nunca começa suja).

    Vai direto para a reabertura: o "Limpar" desta tela não é encontrado por
    `limpar_formulario` (aqui ele é <input type="image">), então antes cada
    linha esperava 5s pelo Limpar + 5s pelo Voltar e gravava um diagnóstico
    de erro - para, no fim, reabrir a tela do mesmo jeito."""
    try:
        page.goto(url)
        page.wait_for_load_state("domcontentloaded")
    except Exception as erro:
        log_aviso(f"Não foi possível reabrir a tela de cancelamento da CE: {erro}")


# Começos do texto que o Cancelar NL grava quando a NL NÃO foi cancelada.
_NL_NAO_CANCELADA = ("NÃO CANCELADA", "CONFIRA NO SIGEF", "SIMULADO")


def _nl_nao_cancelada(worksheet, numero_linha: int) -> str:
    """
    O texto da coluna do Cancelar NL quando ele diz que a NL desta linha NÃO
    foi cancelada; '' se a coluna está vazia ou diz que cancelou.

    O SIGEF não apaga CE com NL ativa (e, nesse caso, nem mostra o motivo: o
    Confirmar só diz "Não é possível confirmar a operação sem pesquisar
    previamente"). Coluna vazia NÃO bloqueia: pode ser CE sem NL, ou NL
    cancelada fora do Amigo.
    """
    try:
        texto = str(worksheet.Cells(numero_linha, colunas.COL_CANCELAR_NL_RESULTADO).Value or "").strip()
    except Exception:
        return ""
    return texto if texto.upper().startswith(_NL_NAO_CANCELADA) else ""


def _registrar_falha(worksheet, numero_linha: int, texto: str) -> None:
    """Grava por que a CE NÃO foi apagada. Na simulação quem grava é
    `linha_em_execucao` (com o prefixo "SIMULADO ✗")."""
    if not em_simulacao():
        atualizar_status(worksheet, numero_linha, colunas.COL_CANCELAR_CE_RESULTADO, texto)


def cancelar_ce(dados, config=None, worksheet=None):
    """
    Automação: Cancelar CE (apagar a CE - tela "Cancelar Saldo de Despesa
    Certificada").

    Fluxo, repetido por completo a cada linha:
        1. Conecta 1 única vez à tela de cancelamento do SIGEF.
        2. Preenche a unidade gestora (160001) e a gestão, e pesquisa a
           despesa certificada pelo número da CE lida da planilha (coluna I).
        3. Se a caixa "Inativo" não aparecer (CE inexistente, já apagada ou
           recusada pelo SIGEF), NADA é apagado: o motivo vai para a coluna
           de resultado e a automação segue para a próxima linha.
        4. Marca "Inativo", CONFERE que ficou marcada e confirma.
        5. Grava o resultado ("CE ... cancelada" ou a recusa do SIGEF) na
           coluna de resultado e volta ao começo para a próxima linha.

    A CE da planilha NÃO é apagada da célula: ela continua lá, só o
    resultado é anotado ao lado. No MODO SIMULAÇÃO tudo acontece igual, mas
    o programa PARA ANTES de confirmar.
    """
    if sync_playwright is None:
        log_erro("A biblioteca 'playwright' não está instalada.")
        log_info("Instale com: pip install playwright && playwright install")
        return

    if not dados:
        log_aviso("Nenhuma linha para processar na automação Cancelar CE.")
        return

    config = config or {}
    linha_inicial = config.get("linha_inicial", 2)
    url_tela = url_do_exercicio(URL_CANCELAR_CE_SIGEF, config)

    with sync_playwright() as p:
        try:
            log_info(f"Exercício do SIGEF: {ano_do_exercicio(config)}.")
            _context, page = conectar_e_obter_pagina_sigef(p, url_tela, MARCADOR_URL_CANCELAR_CE)
        except Exception as erro:
            log_erro(f"Erro ao conectar à tela de cancelamento de CE do SIGEF: {erro}")
            return

        campo_unidade = page.locator("#txtCdUnidadeGestora")
        campo_gestao = page.locator("#txtCdGestao_SIGEFPesquisa")
        campo_ce = page.locator("#txtDespesaCertificadaNumero_SIGEFPesquisa")
        caixa_inativo = page.locator("#chkFlInativo")
        botao_confirmar = page.locator("#btnConfirmar")

        _voltar_ao_comeco(page, url_tela)  # começa com a tela limpa

        total_processadas = 0

        for indice, linha in enumerate(dados):
            if parar_antes_da_linha(linha_inicial + indice):
                break
            numero_linha = linha_inicial + indice
            if pular_linha(numero_linha):
                continue  # fora das linhas a refazer

            with linha_em_execucao(
                "Cancelar CE", worksheet, numero_linha, colunas.COL_CANCELAR_CE_RESULTADO, indice + 1, len(dados)
            ) as execucao_linha:
                numero_ce = obter_celula(linha, colunas.COL_NL_CE)

                if not numero_ce:
                    log_aviso(f"Linha {numero_linha}: CE vazia. Pulando.")
                    continue

                if eh_simulado(numero_ce):
                    log_aviso(
                        f"Linha {numero_linha}: a CE desta linha foi só SIMULADA - não existe CE de "
                        f"verdade para apagar. Pulando."
                    )
                    continue

                if not normalizar_numero_documento(numero_ce).isdigit():
                    log_aviso(
                        f"Linha {numero_linha}: a coluna da CE traz '{numero_ce}', que não parece "
                        f"um número de CE. Pulando."
                    )
                    _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: CE inválida na planilha ({numero_ce})")
                    continue

                nl_pendente = _nl_nao_cancelada(worksheet, numero_linha)
                if nl_pendente:
                    log_aviso(
                        f"Linha {numero_linha}: a NL desta linha não foi cancelada (coluna do Cancelar NL: "
                        f"'{nl_pendente}'). O SIGEF não apaga CE com NL ativa - rode o Cancelar NL antes. Pulando."
                    )
                    _registrar_falha(
                        worksheet, numero_linha,
                        "NÃO CANCELADA: a NL desta linha ainda não foi cancelada - rode o Cancelar NL antes",
                    )
                    continue

                execucao_linha.tentando()
                try:
                    campo_unidade.fill(cn.UNIDADE_GESTORA)
                    campo_gestao.fill(cn.GESTAO)
                    campo_ce.fill(normalizar_numero_documento(numero_ce))
                    _clicar_e_esperar(page, "#btnPesquisar")

                    if not _aguardar_caixa_inativo(page):
                        motivo = _mensagem_erro_sigef(page) or "o SIGEF não permitiu apagar esta CE (não encontrada ou já cancelada)"
                        log_aviso(f"Linha {numero_linha}: CE {numero_ce}: {motivo}. Nada foi apagado.")
                        _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: {motivo}")
                        _voltar_ao_comeco(page, url_tela)
                        continue

                    caixa_inativo.check()
                    if not caixa_inativo.is_checked():
                        raise RuntimeError("a caixa 'Inativo' não ficou marcada")

                    # MODO SIMULAÇÃO: CE encontrada e caixa marcada - para
                    # ANTES de confirmar (que apagaria a CE de verdade).
                    if em_simulacao():
                        execucao_linha.simulado_ok(f"CE {numero_ce}")
                        _voltar_ao_comeco(page, url_tela)
                        total_processadas += 1
                        continue

                    botao_confirmar.click()
                    try:
                        page.wait_for_selector(
                            "td.SIGEFMensagemSucesso, td.SIGEFMensagemErro", timeout=TIMEOUT_PADRAO_SIGEF
                        )
                    except PlaywrightTimeoutError:
                        log_aviso(
                            f"Linha {numero_linha}: o SIGEF não mostrou mensagem depois de confirmar. "
                            f"Confira no SIGEF se a CE {numero_ce} foi apagada."
                        )
                        atualizar_status(
                            worksheet, numero_linha, colunas.COL_CANCELAR_CE_RESULTADO,
                            f"CONFIRA NO SIGEF: sem resposta ao apagar a CE {numero_ce}",
                        )
                        _voltar_ao_comeco(page, url_tela)
                        continue

                    erro_sigef = _mensagem_erro_sigef(page)
                    if erro_sigef:
                        log_erro(f"Linha {numero_linha}: SIGEF recusou apagar a CE - {erro_sigef}")
                        atualizar_status(
                            worksheet, numero_linha, colunas.COL_CANCELAR_CE_RESULTADO, f"NÃO CANCELADA: {erro_sigef}"
                        )
                        _voltar_ao_comeco(page, url_tela)
                        continue

                    log_sucesso(f"Linha {numero_linha}: CE '{numero_ce}' apagada (cancelada no SIGEF).")
                    salvar_valor_gerado(
                        worksheet, numero_linha, colunas.COL_CANCELAR_CE_RESULTADO,
                        f"CE {numero_ce} cancelada", rotulo="Cancelamento da CE",
                    )
                    execucao_linha.ok = True
                    total_processadas += 1
                    _voltar_ao_comeco(page, url_tela)

                except PlaywrightTimeoutError as erro:
                    log_erro(f"Timeout ao processar a linha {numero_linha} da automação Cancelar CE: {erro}")
                    _registrar_falha(worksheet, numero_linha, "NÃO CANCELADA: o SIGEF demorou demais para responder")
                    _voltar_ao_comeco(page, url_tela)
                    continue

                except Exception as erro:
                    log_erro(f"Erro ao processar a linha {numero_linha} da automação Cancelar CE: {erro}")
                    _registrar_falha(worksheet, numero_linha, f"NÃO CANCELADA: {erro}")
                    _voltar_ao_comeco(page, url_tela)
                    continue

        log_sucesso(
            f"Automação Cancelar CE concluída: {total_processadas} de {len(dados)} linha(s) processada(s)."
        )
        return total_processadas

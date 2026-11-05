# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Cancelar CE (apagar a CE): o fluxo no SIGEF de mentira, a integração com as
Colunas Retráteis, com a planilha (vários registros) e com o modo Sem planilha.

    CE pesquisada -> caixa "Inativo" aparece? -> marca a caixa -> Confirmar ->
    resultado na coluna de resultado -> Limpar.
"""
import importlib
from unittest import mock

from amigo import colunas, execucao
from amigo import lancamento_manual as lm
from amigo.automacoes import PROGRAMAS, cancelar_ce
from amigo.relatorio import CATEGORIA_POR_PROGRAMA

from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso, sync_playwright_falso
from tests.test_automacoes_sigef_falso import CONFIG

modulo = importlib.import_module("amigo.automacoes.cancelar_ce")

SELETOR_CE = "#txtDespesaCertificadaNumero_SIGEFPesquisa"


def linha_com_ce(ce):
    linha = [""] * colunas.COL_ULTIMA_LEITURA
    linha[colunas.COL_NL_CE] = ce
    return linha


def preenchimentos(sigef, seletor):
    return [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == seletor]


class _Base(TesteIsolado):
    def setUp(self):
        super().setUp()
        # CE sem a caixa "Inativo" e sem mensagem desiste logo nos testes.
        patcher = mock.patch.object(modulo, "TIMEOUT_CAIXA_INATIVO", 300)
        patcher.start()
        self.addCleanup(patcher.stop)
        # A página falsa já nasce parada: pula a espera de "página ociosa".
        modulo_nl = importlib.import_module("amigo.automacoes.cancelar_nl")
        patcher = mock.patch.object(modulo_nl, "aguardar_pagina_ociosa", lambda *_a, **_k: True)
        patcher.start()
        self.addCleanup(patcher.stop)

    def rodar(self, ces, simulacao=False, sigef=None, config=None):
        """Roda a automação com uma linha por CE. Devolve (retorno, planilha, sigef, dados)."""
        sigef = sigef or SigefFalso()
        planilha = lm.PlanilhaVirtual()
        dados = [linha_com_ce(ce) for ce in ces]
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao(simulacao=simulacao)
            try:
                retorno = modulo.cancelar_ce(dados, dict(config or CONFIG), planilha)
            finally:
                execucao.finalizar_execucao()
        return retorno, planilha, sigef, dados

    @staticmethod
    def resultado(planilha, linha=1):
        return planilha.valor(linha, colunas.COL_CANCELAR_CE_RESULTADO)


class TesteAutomacao(_Base):
    def test_fluxo_completo_apaga_a_ce(self):
        retorno, planilha, sigef, _dados = self.rodar(["2027CE000111"])
        self.assertEqual(retorno, 1)
        self.assertEqual(self.resultado(planilha), "CE 2027CE000111 cancelada")
        self.assertEqual(sigef.ces_apagadas, ["111"])
        self.assertEqual(preenchimentos(sigef, "#txtCdUnidadeGestora"), ["160001"])
        self.assertEqual(preenchimentos(sigef, "#txtCdGestao_SIGEFPesquisa"), ["1"])
        # a CE vai só com os números (sem o ano/sigla e sem zeros à esquerda)
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), ["111"])
        self.assertTrue(any("/SIGEF2027/" in u and "FINCancelarSaldoDespesaCertificada" in u
                            for u in sigef.urls_abertas))

    def test_ordem_dos_passos(self):
        _r, _p, sigef, _d = self.rodar(["2027CE000111"])
        passos = [(a[0], a[1]) for a in sigef.acoes if a[0] in ("click", "check", "fill")]
        ordem = [("fill", SELETOR_CE), ("click", "#btnPesquisar"), ("check", "#chkFlInativo"),
                 ("click", "#btnConfirmar")]
        inicio, posicoes = 0, []
        for passo in ordem:
            posicao = passos.index(passo, inicio)
            posicoes.append(posicao)
            inicio = posicao + 1
        self.assertEqual(posicoes, sorted(posicoes))
        # e no fim volta ao começo para a próxima linha: reabre a tela (sem
        # gastar 10s procurando o Limpar, que esta tela não tem como <img>)
        self.assertEqual(sigef.acoes[-1][0], "goto")
        self.assertNotIn("img[src*='Limpar.GIF']", sigef.cliques())

    def test_a_ce_da_planilha_nao_e_apagada_da_celula(self):
        _r, planilha, _s, dados = self.rodar(["2027CE000111"])
        self.assertEqual(dados[0][colunas.COL_NL_CE], "2027CE000111")
        self.assertFalse(planilha.valor(1, colunas.COL_NL_CE + 1))   # nada gravado na coluna da CE

    def test_simulacao_marca_a_caixa_mas_nao_confirma(self):
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111"], simulacao=True)
        self.assertEqual(retorno, 1)
        self.assertTrue(self.resultado(planilha).startswith("SIMULADO ✓"), self.resultado(planilha))
        self.assertIn(("check", "#chkFlInativo"), sigef.acoes)
        self.assertNotIn("#btnConfirmar", sigef.cliques())
        self.assertEqual(sigef.ces_apagadas, [])

    def test_simulacao_mostra_o_motivo_quando_daria_errado(self):
        _r, planilha, sigef, _d = self.rodar(["2027CE000111"], simulacao=True, sigef=SigefFalso(ces_existentes=["999"]))
        self.assertTrue(self.resultado(planilha).startswith("SIMULADO ✗"), self.resultado(planilha))
        self.assertIn("não encontrada", self.resultado(planilha))
        self.assertNotIn("#btnConfirmar", sigef.cliques())

    def test_ce_que_nao_existe_nao_apaga_nada(self):
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111"], sigef=SigefFalso(ces_existentes=["999"]))
        self.assertEqual(retorno, 0)
        self.assertEqual(self.resultado(planilha), "NÃO CANCELADA: Despesa certificada não encontrada.")
        self.assertNotIn("#btnConfirmar", sigef.cliques())
        self.assertNotIn(("check", "#chkFlInativo"), sigef.acoes)

    def test_ce_sem_caixa_e_sem_mensagem_tambem_nao_apaga(self):
        sigef = SigefFalso(ces_existentes=["999"], erro_ce_inexistente="")
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111"], sigef=sigef)
        self.assertEqual(retorno, 0)
        self.assertTrue(self.resultado(planilha).startswith("NÃO CANCELADA: "), self.resultado(planilha))
        self.assertNotIn("#btnConfirmar", sigef.cliques())

    def test_caixa_visivel_sem_a_pesquisa_trazer_a_ce_nao_confirma(self):
        # Como no SIGEF de verdade: a caixa "Inativo" aparece mesmo quando a
        # pesquisa não trouxe a CE (ex: CE com NL ainda ativa).
        sigef = SigefFalso(ces_existentes=["999"], erro_ce_inexistente="")
        with mock.patch("tests.sigef_falso.LocalizadorFalso.wait_for", lambda *_a, **_k: None):
            retorno, planilha, sigef, _d = self.rodar(["2027CE000111"], sigef=sigef)
        self.assertEqual(retorno, 0)
        self.assertNotIn("#btnConfirmar", sigef.cliques())
        self.assertNotIn(("check", "#chkFlInativo"), sigef.acoes)
        self.assertTrue(self.resultado(planilha).startswith("NÃO CANCELADA: "), self.resultado(planilha))

    def rodar_com_coluna_nl(self, texto_nl):
        sigef = SigefFalso()
        planilha = lm.PlanilhaVirtual()
        planilha.Cells(1, colunas.COL_CANCELAR_NL_RESULTADO).Value = texto_nl
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao(simulacao=False)
            try:
                retorno = modulo.cancelar_ce([linha_com_ce("2027CE000111")], dict(CONFIG), planilha)
            finally:
                execucao.finalizar_execucao()
        return retorno, planilha, sigef

    def test_nl_nao_cancelada_pula_sem_tocar_no_sigef(self):
        retorno, planilha, sigef = self.rodar_com_coluna_nl("NÃO CANCELADA: NL com OB emitida.")
        self.assertFalse(retorno)
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), [])
        self.assertIn("rode o Cancelar NL antes", self.resultado(planilha))

    def test_nl_cancelada_ou_coluna_vazia_segue(self):
        for texto in ("NL 2027NL000222 cancelada (motivo 0013)", ""):
            retorno, planilha, sigef = self.rodar_com_coluna_nl(texto)
            self.assertEqual(retorno, 1, texto)
            self.assertEqual(sigef.ces_apagadas, ["111"])

    def test_sigef_que_recusa_o_confirmar(self):
        sigef = SigefFalso(recusa_cancelar_ce="CE possui NL vinculada.")
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111"], sigef=sigef)
        self.assertEqual(retorno, 0)
        self.assertEqual(self.resultado(planilha), "NÃO CANCELADA: CE possui NL vinculada.")
        self.assertEqual(sigef.ces_apagadas, [])

    def test_ce_vazia_e_pulada_sem_tocar_no_sigef(self):
        retorno, planilha, sigef, _d = self.rodar([""])
        self.assertFalse(retorno)
        self.assertFalse(self.resultado(planilha))
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), [])

    def test_ce_so_simulada_nao_e_apagada(self):
        retorno, planilha, sigef, _d = self.rodar(["SIMULADO ✓ (CE 2027CE000111)"])
        self.assertFalse(retorno)
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), [])
        self.assertEqual(sigef.ces_apagadas, [])

    def test_ce_com_lixo_na_celula_e_recusada_com_motivo(self):
        retorno, planilha, sigef, _d = self.rodar(["Erro: pessoa sem CPF"])
        self.assertFalse(retorno)
        self.assertTrue(self.resultado(planilha).startswith("NÃO CANCELADA: CE inválida"), self.resultado(planilha))
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), [])

    def test_varias_linhas_uma_falha_nao_derruba_as_outras(self):
        sigef = SigefFalso(ces_existentes=["111", "333"])
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111", "2027CE000222", "2027CE000333"], sigef=sigef)
        self.assertEqual(retorno, 2)
        self.assertEqual(self.resultado(planilha, 1), "CE 2027CE000111 cancelada")
        self.assertTrue(self.resultado(planilha, 2).startswith("NÃO CANCELADA"))
        self.assertEqual(self.resultado(planilha, 3), "CE 2027CE000333 cancelada")
        self.assertEqual(sigef.ces_apagadas, ["111", "333"])

    def test_cada_linha_comeca_do_zero(self):
        _r, _p, sigef, _d = self.rodar(["2027CE000111", "2027CE000222"])
        reaberturas = [a for a in sigef.acoes if a[0] == "goto" and "FINCancelarSaldoDespesaCertificada" in a[1]]
        self.assertGreaterEqual(len(reaberturas), 3)   # início + 1 por linha
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), ["111", "222"])

    def test_sem_dados_nao_faz_nada(self):
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(SigefFalso())):
            self.assertIsNone(modulo.cancelar_ce([], dict(CONFIG), lm.PlanilhaVirtual()))


class TesteRegistro(TesteIsolado):
    def test_registrada_como_13_e_na_categoria_ce(self):
        self.assertEqual(PROGRAMAS[13], ("Cancelar CE", cancelar_ce))
        self.assertEqual(CATEGORIA_POR_PROGRAMA["Cancelar CE"], "CE")

    def test_numeracao_continua_contigua(self):
        self.assertEqual(sorted(PROGRAMAS), list(range(1, 14)))


class TesteColunasRetrateis(_Base):
    def test_coluna_de_resultado_padrao_e_P(self):
        self.assertEqual(colunas.COLUNAS_PADRAO["cancelar_ce_resultado"], "P")
        self.assertEqual(colunas.COL_CANCELAR_CE_RESULTADO, 16)
        self.assertEqual(colunas._detectar_colisoes(dict(colunas.COLUNAS_PADRAO)), {})

    def test_config_antigo_sem_a_chave_usa_o_padrao(self):
        antigo = {k: v for k, v in colunas.COLUNAS_PADRAO.items() if k != "cancelar_ce_resultado"}
        colunas.aplicar_colunas(antigo)
        self.assertEqual(colunas.COL_CANCELAR_CE_RESULTADO, 16)

    def test_resultado_e_um_campo_avancado_com_nome_curto(self):
        self.assertIn("cancelar_ce_resultado", [c for c, _r, _p in colunas.CAMPOS_COLUNAS_AVANCADAS])
        self.assertIn("cancelar_ce_resultado", colunas.NOMES_CURTOS_COLUNAS)

    def test_a_automacao_le_e_grava_nas_colunas_configuradas(self):
        colunas.aplicar_colunas(dict(colunas.COLUNAS_PADRAO, ce="D", nl="E", cancelar_ce_resultado="R"))
        self.assertEqual(colunas.COL_CANCELAR_CE_RESULTADO, 18)
        retorno, planilha, sigef, _d = self.rodar(["2027CE000111"])
        self.assertEqual(retorno, 1)
        self.assertEqual(planilha.valor(1, 18), "CE 2027CE000111 cancelada")
        self.assertEqual(preenchimentos(sigef, SELETOR_CE), ["111"])

    def test_config_example_traz_a_coluna(self):
        import json, os
        caminho = os.path.join(os.path.dirname(os.path.dirname(__file__)), "config.example.json")
        with open(caminho, encoding="utf-8") as arquivo:
            self.assertEqual(json.load(arquivo)["colunas"]["cancelar_ce_resultado"], "P")


class TesteSemPlanilha(_Base):
    def test_montar_item_confere_a_ce(self):
        item, erros = lm.montar_item_cancelamento_ce({"ce": ""})
        self.assertIsNone(item)
        self.assertEqual(sorted(erros), ["ce"])
        item, erros = lm.montar_item_cancelamento_ce({"ce": "2027 CE 111"})
        self.assertEqual(erros, {})
        self.assertEqual((item["ce"], item["exibicao"]["ce"]), ("2027CE000111", "2027CE000111"))

    def test_ce_nao_aceita_numero_de_nl(self):
        _item, erros = lm.montar_item_cancelamento_ce({"ce": "2027NL000111"})
        self.assertIn("ce", erros)

    def test_linha_montada_so_leva_a_ce_na_coluna_configurada(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        linha = lm._montar_linha(item)
        self.assertEqual(linha[colunas.COL_NL_CE], "2027CE000111")
        self.assertEqual(linha[colunas.COL_CE_CPF], "")
        self.assertEqual(linha[colunas.COL_PP_NL], "")

    def test_executar_com_a_automacao_de_verdade(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        sigef = SigefFalso()
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            lm.executar_cancelamento_ce(item, 3, dict(CONFIG))
        self.assertEqual(item["situacao"], "cancelada")
        self.assertEqual(item["resultado"], "CE 2027CE000111 cancelada")
        self.assertEqual(sigef.ces_apagadas, ["111"])

    def test_ce_que_nao_existe_para(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        sigef = SigefFalso(ces_existentes=["999"])
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            lm.executar_cancelamento_ce(item, 1, dict(CONFIG))
        self.assertEqual(item["situacao"], "parou")
        self.assertIn("não encontrada", item["motivo"])
        self.assertNotIn("#btnConfirmar", sigef.cliques())

    def test_sigef_que_recusa_para_com_o_motivo(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        sigef = SigefFalso(recusa_cancelar_ce="CE possui NL vinculada.")
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            lm.executar_cancelamento_ce(item, 1, dict(CONFIG))
        self.assertEqual(item["situacao"], "parou")
        self.assertIn("CE possui NL vinculada.", item["motivo"])

    def test_simulacao_sem_planilha(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        sigef = SigefFalso()
        execucao.iniciar_execucao(simulacao=True)
        try:
            with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
                lm.executar_cancelamento_ce(item, 1, dict(CONFIG))
        finally:
            execucao.finalizar_execucao()
        self.assertEqual(item["situacao"], "simulado")
        self.assertNotIn("#btnConfirmar", sigef.cliques())
        self.assertEqual(sigef.ces_apagadas, [])

    def test_funcao_que_nao_grava_nada_e_falha(self):
        item, _ = lm.montar_item_cancelamento_ce({"ce": "2027CE000111"})
        lm.executar_cancelamento_ce(item, 1, dict(CONFIG), funcao=lambda dados, config, ws: 0)
        self.assertEqual(item["situacao"], "parou")
        self.assertTrue(item["motivo"])

    def test_cadeia_normal_nao_foi_afetada(self):
        self.assertEqual(lm.ETAPAS, ["CE", "NL", "PP", "OB"])

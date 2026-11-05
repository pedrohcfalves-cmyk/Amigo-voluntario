"""
"Pular o que já está feito" (a coluna de resultado já tem o documento desta
etapa: nem abre o SIGEF para a linha), "Refazer as linhas com erro" (só as
linhas pedidas são feitas) e registro da causa de cada linha que falhou.
Roda o código REAL das automações contra o SIGEF de mentira.
"""
from unittest import mock

from amigo import colunas, execucao, navegador
from amigo.lancamento_manual import PlanilhaVirtual, _montar_linha

from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso, sync_playwright_falso
from tests.test_automacoes_sigef_falso import CONFIG, modulo_ce, modulo_nl, modulo_ob, modulo_pp, novo_item


def _linha_com(item, coluna_base1, valor):
    linha = _montar_linha(item)
    linha[coluna_base1 - 1] = valor  # o documento desta etapa já está na planilha
    return linha


class _Rodar(TesteIsolado):
    def rodar(self, modulo, funcao, dados, sigef=None, linhas_alvo=None):
        sigef = sigef or SigefFalso()
        planilha = PlanilhaVirtual()
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao(linhas_alvo=linhas_alvo)
            try:
                retorno = getattr(modulo, funcao)(dados, dict(CONFIG), planilha)
                falhas = execucao.falhas()
            finally:
                execucao.finalizar_execucao()
        return retorno, planilha, sigef, falhas


class TesteDocumentoJaFeito(TesteIsolado):
    def test_so_numero_da_propria_etapa_conta(self):
        self.assertTrue(execucao.documento_ja_feito("2026NL001234", "NL"))
        self.assertTrue(execucao.documento_ja_feito(" 2027ce000111 ", "CE"))
        for valor in ("", None, "SIMULADO ✓ NL conferida", "2026PP001234", "SIGEF recusou 2026NL1", "NL001234"):
            self.assertFalse(execucao.documento_ja_feito(valor, "NL"), valor)

    def test_pular_linha_fora_do_alvo_e_ja_feita(self):
        execucao.iniciar_execucao(linhas_alvo={5})
        self.assertTrue(execucao.pular_linha(4))                      # fora das linhas a refazer
        self.assertFalse(execucao.pular_linha(5, "", "CE"))           # alvo e sem documento: faz
        self.assertTrue(execucao.pular_linha(5, "2027CE000001", "CE"))  # alvo, mas já feita
        execucao.finalizar_execucao()
        self.assertFalse(execucao.pular_linha(4))                     # o alvo acaba com a execução


class TestePularJaFeito(_Rodar):
    def test_ce_ja_lancada_nao_vai_ao_sigef(self):
        dados = [_linha_com(novo_item(), colunas.COL_CE_GERADA, "2027CE000999")]
        retorno, planilha, sigef, falhas = self.rodar(modulo_ce, "ce", dados)
        self.assertEqual(retorno, 0)
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())
        self.assertFalse([a for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtNuCpf"])
        self.assertEqual(falhas, {})

    def test_nl_ja_lancada_nem_pesquisa_a_ce(self):
        dados = [_linha_com(novo_item(ce="2027CE000111"), colunas.COL_NL_GERADA, "2027NL000555")]
        _r, _p, sigef, _f = self.rodar(modulo_nl, "nl", dados)
        self.assertNotIn("#btnPesquisar", sigef.cliques())

    def test_pp_ja_gerada_e_pulada(self):
        dados = [_linha_com(novo_item(ce="2027CE000111", nl="2027NL000222"), colunas.COL_PP_GERADA, "2027PP000777")]
        _r, _p, sigef, _f = self.rodar(modulo_pp, "pp", dados)
        self.assertNotIn("#btnRetencoes", sigef.cliques())

    def test_ob_ja_gerada_nao_entra_no_lote(self):
        dados = [_linha_com(novo_item(pp="2027PP000333"), colunas.COL_OB_GERADA, "2027OB000001")]
        retorno, _p, sigef, _f = self.rodar(modulo_ob, "gerar_ob", dados)
        self.assertEqual(retorno[1], 0)  # nenhuma OB gerada
        self.assertNotIn("#SIGEFBotoesManutencao_BtnIncluir", sigef.cliques())

    def test_texto_de_erro_na_coluna_nao_conta_como_feito(self):
        dados = [_linha_com(novo_item(ce="2027CE000111", nl="2027NL000222"), colunas.COL_PP_GERADA,
                            "Domicílio bancário não encontrado")]
        _r, planilha, _s, _f = self.rodar(modulo_pp, "pp", dados)
        self.assertEqual(planilha.valor(1, colunas.COL_PP_GERADA), "2027PP000333")


class TesteFalhasERefazer(_Rodar):
    def test_linha_que_falha_fica_registrada_com_a_causa(self):
        _r, _p, _s, falhas = self.rodar(modulo_ce, "ce", [_montar_linha(novo_item())],
                                        sigef=SigefFalso(credor_existe=False))
        self.assertEqual(list(falhas), [1])
        self.assertIn("529.982.247-25", falhas[1])
        self.assertIn("credor", execucao.causa_para_usuario(falhas[1]))  # com o "o que fazer"

    def test_linha_que_deu_certo_nao_e_falha(self):
        _r, _p, _s, falhas = self.rodar(modulo_ce, "ce", [_montar_linha(novo_item())])
        self.assertEqual(falhas, {})

    def test_linha_sem_dados_e_pulada_e_nao_conta_como_erro(self):
        linha = _montar_linha(novo_item())
        linha[colunas.COL_CE_CPF] = ""
        _r, _p, _s, falhas = self.rodar(modulo_ce, "ce", [linha])
        self.assertEqual(falhas, {})

    def test_refazer_so_faz_as_linhas_pedidas(self):
        dados = [_montar_linha(novo_item()) for _ in range(3)]
        retorno, planilha, sigef, _f = self.rodar(modulo_ce, "ce", dados, linhas_alvo={2})
        self.assertEqual(retorno, 1)
        self.assertEqual(sigef.cliques().count("#btnManutencao_BtnIncluir"), 1)
        self.assertEqual(planilha.valor(1, colunas.COL_CE_GERADA), "")
        self.assertEqual(planilha.valor(2, colunas.COL_CE_GERADA), "2027CE000111")
        self.assertEqual(planilha.valor(3, colunas.COL_CE_GERADA), "")

    def test_refazer_no_ob_so_monta_lote_com_as_linhas_pedidas(self):
        dados = [_montar_linha(novo_item(pp="2027PP000333")) for _ in range(2)]
        retorno, planilha, _s, _f = self.rodar(modulo_ob, "gerar_ob", dados, linhas_alvo={2})
        self.assertEqual(planilha.valor(1, colunas.COL_OB_GERADA), "")
        self.assertEqual(planilha.valor(2, colunas.COL_OB_GERADA), "2027OB000444")


class TesteFlagsChrome(TesteIsolado):
    def test_chrome_abre_sem_atrasar_janelas_em_segundo_plano(self):
        with mock.patch.object(navegador, "chrome_depuracao_ativo", side_effect=[False, True]), \
                mock.patch.object(navegador, "localizar_chrome", return_value="chrome.exe"), \
                mock.patch.object(navegador.os, "makedirs"), \
                mock.patch.object(navegador.subprocess, "Popen") as popen:
            ok, _msg = navegador.abrir_chrome_depuracao()
        self.assertTrue(ok)
        argumentos = popen.call_args[0][0]
        for flag in ("--disable-background-timer-throttling", "--disable-renderer-backgrounding",
                     "--disable-backgrounding-occluded-windows"):
            self.assertIn(flag, argumentos)


class TesteDomicilioFechaPopupNoClique(_Rodar):
    """Erro real achado pelo diagnóstico automático: o clique na conta fecha o
    popup no meio da ação e o Playwright acusa 'Target page ... has been
    closed'. A conta já foi escolhida: a PP tem de seguir, não falhar a linha."""

    def test_pp_segue_quando_o_clique_fecha_o_popup(self):
        from tests import sigef_falso
        clique_original = sigef_falso.LocalizadorFalso.click

        def clique(localizador, **kw):
            clique_original(localizador, **kw)
            if "dtgDomicilioBancario" in localizador.seletor:
                localizador.pagina.fechada = True
                raise Exception("Locator.click: Target page, context or browser has been closed")

        dados = [_montar_linha(novo_item(ce="2027CE000111", nl="2027NL000222"))]
        with mock.patch.object(sigef_falso.LocalizadorFalso, "click", clique):
            _r, planilha, _s, falhas = self.rodar(modulo_pp, "pp", dados)
        self.assertEqual(planilha.valor(1, colunas.COL_PP_GERADA), "2027PP000333")
        self.assertEqual(falhas, {})

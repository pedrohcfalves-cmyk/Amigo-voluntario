# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Roda o código REAL das automações CE, NL, PP e OB contra o "SIGEF de
mentira" (tests/sigef_falso.py) e confere:

  - modo normal: o clique final acontece e o número (2027CE..., 2027NL...)
    é gravado; a tela aberta é a do exercício certo (/SIGEF2027/);
  - modo simulação: o clique final NUNCA acontece e fica "SIMULADO ✓/✗";
  - botão Parar e progresso "linha X de Y";
  - textos de observação (padrão e personalizado).
"""
import importlib
from unittest import mock

from amigo import colunas, execucao

# importlib: `amigo.automacoes.ce` como atributo do pacote é a FUNÇÃO ce (o
# __init__ do pacote reexporta as funções com o mesmo nome dos módulos).
modulo_ce = importlib.import_module("amigo.automacoes.ce")
modulo_nl = importlib.import_module("amigo.automacoes.nl")
modulo_pp = importlib.import_module("amigo.automacoes.pp")
modulo_ob = importlib.import_module("amigo.automacoes.ob")
from amigo.lancamento_manual import PlanilhaVirtual, _montar_linha, executar_cadeia, montar_item

from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso, sync_playwright_falso

CONFIG = {"data": "15012027", "mes_referencia": "12/2026", "processo": "0029.000001/2027-10", "linha_inicial": 1}
DADOS = dict(cpf="529.982.247-25", ne="2027NE001234", valor="1.400,50", banco="1", agencia="1178-9", conta="74.508-1")


def novo_item(**documentos):
    item, erros = montar_item(DADOS)
    assert not erros, erros
    item.update(documentos)
    return item


class _Base(TesteIsolado):
    modulo = None
    funcao = None
    coluna = None

    def rodar(self, item, simulacao=False, sigef=None, config=None, linhas=1):
        sigef = sigef or SigefFalso()
        planilha = PlanilhaVirtual()
        dados = [_montar_linha(item) for _ in range(linhas)]
        with mock.patch.object(self.modulo, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao(simulacao=simulacao)
            try:
                retorno = getattr(self.modulo, self.funcao)(dados, dict(config or CONFIG), planilha)
            finally:
                execucao.finalizar_execucao()
        return retorno, planilha.valor(1, getattr(colunas, self.coluna)), sigef


class TesteCE(_Base):
    modulo, funcao, coluna = modulo_ce, "ce", "COL_CE_GERADA"

    def test_modo_normal_gera_e_usa_exercicio_2027(self):
        retorno, valor, sigef = self.rodar(novo_item())
        self.assertEqual(retorno, 1)
        self.assertEqual(valor, "2027CE000111")
        self.assertIn("#btnManutencao_BtnIncluir", sigef.cliques())
        self.assertTrue(any("/SIGEF2027/" in url and "FINManterDespesaCertificada" in url for url in sigef.urls_abertas))

    def test_simulacao_nao_clica_em_incluir(self):
        retorno, valor, sigef = self.rodar(novo_item(), simulacao=True)
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)
        self.assertEqual(retorno, 1)

    def test_simulacao_mostra_o_motivo_quando_daria_errado(self):
        _retorno, valor, sigef = self.rodar(novo_item(), simulacao=True, sigef=SigefFalso(credor_existe=False))
        self.assertTrue(valor.startswith("SIMULADO ✗"), valor)
        self.assertIn("529.982.247-25", valor)
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())

    def test_cpf_divergente_nao_clica_e_avisa_na_planilha(self):
        # O CPF da planilha não é credor: o SIGEF lista o CPF seguinte.
        retorno, valor, sigef = self.rodar(novo_item(), sigef=SigefFalso(cpf_primeira_linha_credor="421.740.312-72"))
        self.assertFalse(retorno)
        self.assertTrue(valor.startswith("CPF DIVERGENTE"), valor)
        self.assertIn("529.982.247-25", valor)
        self.assertIn("421.740.312-72", valor)
        self.assertFalse(any("GridLink" in c for c in sigef.cliques()))
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())

    def test_cpf_divergente_na_simulacao_mostra_o_motivo(self):
        _r, valor, sigef = self.rodar(novo_item(), simulacao=True,
                                      sigef=SigefFalso(cpf_primeira_linha_credor="421.740.312-72"))
        self.assertTrue(valor.startswith("SIMULADO ✗"), valor)
        self.assertIn("CPF DIVERGENTE", valor)

    def test_cpf_igual_com_mascara_diferente_segue(self):
        # Mesmo CPF, sem máscara na grade: padronizado antes de comparar.
        retorno, valor, _sigef = self.rodar(novo_item(), sigef=SigefFalso(cpf_primeira_linha_credor="52998224725"))
        self.assertEqual(retorno, 1)
        self.assertEqual(valor, "2027CE000111")

    def test_incluir_sem_numero_nao_conta_como_feita(self):
        # SIGEF demorou: o campo da CE continua vazio depois do Incluir.
        with mock.patch.object(modulo_ce, "TIMEOUT_PADRAO_SIGEF", 200), \
                mock.patch("tests.sigef_falso.PaginaFalsa.valor_inicial", lambda *_a: ""), \
                mock.patch("tests.sigef_falso.PaginaFalsa.ao_clicar", lambda *_a, **_k: None):
            retorno, valor, _sigef = self.rodar(novo_item())
        self.assertFalse(retorno)
        self.assertTrue(valor.startswith("CONFIRA NO SIGEF"), valor)

    def test_observacao_padrao_e_personalizada(self):
        _r, _v, sigef = self.rodar(novo_item())
        observacoes = [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtDeObservacao"]
        self.assertEqual(observacoes, ["Gratificação amigo voluntario 12/2026 Processo: 0029.000001/2027-10"])

        config = dict(CONFIG, observacao_ce="Pagamento {mes} - proc. {processo} {x}")
        _r, _v, sigef = self.rodar(novo_item(), config=config)
        observacoes = [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtDeObservacao"]
        self.assertEqual(observacoes, ["Pagamento 12/2026 - proc. 0029.000001/2027-10 {x}"])

    def test_botao_parar_antes_de_comecar(self):
        sigef = SigefFalso()
        with mock.patch.object(modulo_ce, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao()
            execucao.pedir_parada()
            try:
                retorno = modulo_ce.ce([_montar_linha(novo_item())] * 3, dict(CONFIG), PlanilhaVirtual())
            finally:
                execucao.finalizar_execucao()
        self.assertEqual(retorno, 0)
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())

    def test_progresso_linha_x_de_y(self):
        recebidos = []
        ouvinte = lambda atual, total: recebidos.append((atual, total))
        execucao.adicionar_ouvinte_progresso(ouvinte)
        try:
            self.rodar(novo_item(), linhas=2)
        finally:
            execucao.remover_ouvinte_progresso(ouvinte)
        self.assertEqual(recebidos, [(1, 2), (2, 2)])


class TesteNL(_Base):
    modulo, funcao, coluna = modulo_nl, "nl", "COL_NL_GERADA"

    def test_modo_normal_gera(self):
        _r, valor, sigef = self.rodar(novo_item(ce="2027CE000111"))
        self.assertEqual(valor, "2027NL000222")
        self.assertIn("#btnRetencoesId", sigef.cliques())

    def test_simulacao_para_antes_das_retencoes_e_confirmacao(self):
        _r, valor, sigef = self.rodar(novo_item(ce="2027CE000111"), simulacao=True)
        self.assertNotIn("#btnRetencoesId", sigef.cliques())
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)

    def test_ce_simulada_nao_e_pesquisada(self):
        _r, valor, sigef = self.rodar(novo_item(ce="SIMULADO ✓ CE conferida - nada foi gerado"))
        self.assertEqual(valor, "")
        self.assertNotIn("#btnPesquisar", sigef.cliques())


class TestePP(_Base):
    modulo, funcao, coluna = modulo_pp, "pp", "COL_PP_GERADA"

    def test_modo_normal_gera_com_sigla_do_exercicio(self):
        _r, valor, sigef = self.rodar(novo_item(ce="000111", nl="000222"))
        self.assertEqual(valor, "2027PP000333")
        self.assertIn("#btnRetencoes", sigef.cliques())
        siglas = [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtNotaLancamentoSigla"]
        self.assertEqual(siglas, ["2027"])  # NL sem prefixo: usa o ano do exercício

    def test_simulacao_para_antes_das_retencoes(self):
        _r, valor, sigef = self.rodar(novo_item(ce="2027CE000111", nl="2027NL000222"), simulacao=True)
        self.assertNotIn("#btnRetencoes", sigef.cliques())
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)

    def test_domicilio_nao_encontrado_guarda_diagnostico_e_cronometra(self):
        item = novo_item(ce="000111", nl="000222")
        item["conta"] = "99.999-9"  # não está na grade do SIGEF falso
        real = modulo_pp.cronometrar
        with mock.patch.object(modulo_pp.diagnostico, "salvar") as salvar, \
                mock.patch.object(modulo_pp, "cronometrar", side_effect=real) as cronometrar:
            _r, valor, sigef = self.rodar(item)
        self.assertNotIn("#btnRetencoes", sigef.cliques())
        etapas = [chamada.args[1] for chamada in salvar.call_args_list]
        self.assertIn("pp_domicilio_nao_encontrado", etapas)
        medidas = [chamada.args[0] for chamada in cronometrar.call_args_list]
        self.assertIn("PP domicílio: pesquisar e ler grade", medidas)


class TesteOB(_Base):
    modulo, funcao, coluna = modulo_ob, "gerar_ob", "COL_OB_GERADA"

    def test_modo_normal_gera(self):
        retorno, valor, sigef = self.rodar(novo_item(pp="2027PP000333"))
        self.assertEqual(valor, "2027OB000444")
        self.assertEqual(retorno, (1, 1))
        self.assertIn("#SIGEFBotoesManutencao_BtnIncluir", sigef.cliques())
        observacoes = [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtDeObservacao"]
        self.assertEqual(observacoes, ["Ressarcimento de amigos voluntario Referente ao 12/2026 Processo: 0029.000001/2027-10"])

    def test_simulacao_nao_confirma_lote_nem_inclui(self):
        _r, valor, sigef = self.rodar(novo_item(pp="2027PP000333"), simulacao=True)
        self.assertNotIn("#btnConfirmar", sigef.cliques())
        self.assertNotIn("#SIGEFBotoesManutencao_BtnIncluir", sigef.cliques())
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)


class TesteCadeiaSemPlanilhaComSigefFalso(TesteIsolado):
    """O modo Sem planilha rodando as 4 automações reais em sequência."""

    def _rodar_cadeia(self, simulacao):
        sigef = SigefFalso()
        fabrica = sync_playwright_falso(sigef)
        item = novo_item()
        with mock.patch.object(modulo_ce, "sync_playwright", fabrica), \
                mock.patch.object(modulo_nl, "sync_playwright", fabrica), \
                mock.patch.object(modulo_pp, "sync_playwright", fabrica), \
                mock.patch.object(modulo_ob, "sync_playwright", fabrica):
            execucao.iniciar_execucao(simulacao=simulacao)
            try:
                executar_cadeia(item, 1, dict(CONFIG))
            finally:
                execucao.finalizar_execucao()
        return item, sigef

    def test_cadeia_de_verdade_gera_os_4_numeros_de_2027(self):
        item, _sigef = self._rodar_cadeia(simulacao=False)
        self.assertEqual(item["situacao"], "concluido", item.get("motivo"))
        self.assertEqual(
            (item["ce"], item["nl"], item["pp"], item["ob"]),
            ("2027CE000111", "2027NL000222", "2027PP000333", "2027OB000444"),
        )

    def test_cadeia_simulada_para_na_ce_sem_gerar_nada(self):
        item, sigef = self._rodar_cadeia(simulacao=True)
        self.assertEqual(item["situacao"], "simulado")
        self.assertTrue(item["ce"].startswith("SIMULADO ✓"))
        self.assertEqual((item["nl"], item["pp"], item["ob"]), ("", "", ""))
        self.assertNotIn("#btnManutencao_BtnIncluir", sigef.cliques())


class TesteNumeroDocumentoCE(_Base):
    """O campo "Número Documento" da CE usa o parâmetro próprio; vazio, volta ao
    mês referência (como era). O mês referência segue no Mês de competência."""
    modulo, funcao, coluna = modulo_ce, "ce", "COL_CE_GERADA"

    def _preenchido(self, sigef, seletor):
        return [a[2] for a in sigef.acoes if a[0] in ("fill", "select") and a[1] == seletor]

    def test_usa_o_numero_documento_dos_parametros(self):
        _r, valor, sigef = self.rodar(novo_item(), config=dict(CONFIG, numero_documento="DOC-2026/77"))
        self.assertEqual(valor, "2027CE000111")
        self.assertEqual(self._preenchido(sigef, "#txtNuDocumento"), ["DOC-2026/77"])
        self.assertEqual(self._preenchido(sigef, "#cboMesComp"), ["12"])  # mês referência 12/2026

    def test_vazio_continua_usando_o_mes_referencia(self):
        for vazio in ("", "   "):
            _r, _v, sigef = self.rodar(novo_item(), config=dict(CONFIG, numero_documento=vazio))
            self.assertEqual(self._preenchido(sigef, "#txtNuDocumento"), ["12/2026"])


class TesteOBUnitaria(_Base):
    """1 OB para cada PP, com as mesmas conferências da OB em lote."""
    modulo, funcao, coluna = modulo_ob, "gerar_ob_unitaria", "COL_OB_GERADA"

    def test_gera_uma_ob_por_pp(self):
        retorno, valor, sigef = self.rodar(novo_item(pp="2027PP000333"), linhas=3)
        self.assertEqual(retorno, (3, 3))  # 3 PPs -> 3 OBs (a em lote faria 1)
        self.assertEqual(valor, "2027OB000444")
        self.assertEqual(sigef.cliques().count("#SIGEFBotoesManutencao_BtnIncluir"), 3)

    def test_em_lote_junta_as_mesmas_3_numa_ob(self):
        self.funcao = "gerar_ob"
        retorno, _valor, sigef = self.rodar(novo_item(pp="2027PP000333"), linhas=3)
        self.assertEqual(retorno, (3, 1))
        self.assertEqual(sigef.cliques().count("#SIGEFBotoesManutencao_BtnIncluir"), 1)

    def test_simulacao_nao_confirma(self):
        _r, valor, sigef = self.rodar(novo_item(pp="2027PP000333"), simulacao=True)
        self.assertNotIn("#SIGEFBotoesManutencao_BtnIncluir", sigef.cliques())
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)

    def test_sem_planilha_escolhe_a_ob(self):
        from amigo import lancamento_manual as lm
        from amigo.automacoes import gerar_ob, gerar_ob_unitaria
        self.assertIs(lm._funcoes_das_etapas({})["OB"], gerar_ob)
        self.assertIs(lm._funcoes_das_etapas({lm.CHAVE_OB_UNITARIA_MANUAL: "sim"})["OB"], gerar_ob_unitaria)
        parametros, _ = lm.montar_parametros_manuais(
            {"data": "08122026", "processo": "0029.065877/2026-75", "mes_referencia": "11/2026",
             lm.CHAVE_OB_UNITARIA_MANUAL: "sim"})
        self.assertEqual(lm.parametros_manuais_salvos({lm.CHAVE_CONFIG_PARAMETROS_MANUAL: parametros})
                         [lm.CHAVE_OB_UNITARIA_MANUAL], "sim")

    def test_historico_antigo_gerar_ob_vira_em_lote(self):
        from amigo import relatorio
        from datetime import datetime
        relatorio.registrar_execucao("Gerar OB", datetime(2026, 12, 8, 10), datetime(2026, 12, 8, 10, 1), 3, 3, True)
        nomes = [d["programa"] for d in relatorio.resumo_mes("12/2026")["detalhamento"]]
        self.assertEqual(nomes, ["Ordem Bancária em lote"])

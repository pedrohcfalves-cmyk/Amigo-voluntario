# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
PP Ordem Cronológica: parâmetros próprios (motivo da quebra + texto da
justificativa) e o fluxo no SIGEF de mentira:

    link "Obedece Ordem Cronológica" -> registro da grade -> tela de
    justificativa -> lupa do motivo -> Confirmar -> linha do motivo ->
    data de publicação + texto -> Confirmar -> segue como a PP normal.

Também confere que a PP de sempre continua pelo link "Não obedece" e que
nada da justificativa é tocado nela.
"""
import importlib
import os
import tempfile
from unittest import mock

from amigo import diagnostico, navegador
from amigo import ordem_cronologica as oc
from amigo.automacoes import PROGRAMAS, pp_ordem_cronologica
from amigo.relatorio import CATEGORIA_POR_PROGRAMA

from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso
from tests.test_automacoes_sigef_falso import CONFIG, _Base, novo_item

modulo_pp = importlib.import_module("amigo.automacoes.pp")

CONFIG_OC = dict(
    CONFIG,
    pp_oc_motivo="0003",
    pp_oc_justificativa="Quebra {mes} - proc. {processo} d'agua",
    pp_oc_natureza_rendimento="17099",
)
FECHAR = modulo_pp.SELETOR_FECHAR_JUSTIFICATIVA
ITEM = dict(ce="2027CE000111", nl="2027NL000222")


def preenchimentos(sigef, seletor):
    return [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == seletor]


class TesteParametros(TesteIsolado):
    def test_motivo_aceita_codigo_com_ou_sem_zeros_e_rotulo(self):
        for entrada in ("0003", "3", " 0003 ", "0003 - III - pagamento de serviços..."):
            self.assertEqual(oc.normalizar_motivo(entrada), "0003", entrada)
        for invalido in ("", None, "0007", "abc", "0"):
            self.assertEqual(oc.normalizar_motivo(invalido), "", invalido)

    def test_justificativa_troca_marcacoes_e_tira_apostrofo(self):
        self.assertEqual(
            oc.montar_justificativa(CONFIG_OC),
            "Quebra 12/2026 - proc. 0029.000001/2027-10 dagua",
        )

    def test_data_de_publicacao_e_a_data_dos_parametros(self):
        self.assertEqual(oc.data_publicacao({"data": "15012027"}), "15012027")
        self.assertEqual(oc.data_publicacao({"data": "15/01/2027"}), "15012027")
        self.assertEqual(oc.data_publicacao({"data": "1501"}), "")
        self.assertEqual(oc.data_publicacao({}), "")

    def test_validacao_aponta_o_que_falta(self):
        self.assertEqual(oc.validar_parametros(CONFIG_OC), [])
        self.assertEqual(len(oc.validar_parametros({})), 4)
        self.assertEqual(len(oc.validar_parametros(dict(CONFIG_OC, pp_oc_motivo=""))), 1)
        self.assertEqual(len(oc.validar_parametros(dict(CONFIG_OC, pp_oc_justificativa="   "))), 1)
        self.assertEqual(len(oc.validar_parametros(dict(CONFIG_OC, data=""))), 1)
        self.assertEqual(len(oc.validar_parametros(dict(CONFIG_OC, pp_oc_natureza_rendimento=""))), 1)

    def test_natureza_aceita_codigo_de_5_numeros_com_ou_sem_nome(self):
        for entrada in ("17099", " 17099 ", "17099 - Demais serviços", "14002"):
            self.assertEqual(oc.normalizar_natureza(entrada), entrada.strip()[:5], entrada)
        for invalida in ("", None, "abc", "1709", "170999", "x17099"):
            self.assertEqual(oc.normalizar_natureza(invalida), "", invalida)
        self.assertEqual(oc.rotulo_natureza("17099"), "17099 - Demais serviços")
        self.assertEqual(oc.rotulo_natureza("99999"), "99999")

    def test_limite_de_400_letras_vale_para_o_texto_final(self):
        no_limite = dict(CONFIG_OC, pp_oc_justificativa="x" * oc.LIMITE_JUSTIFICATIVA)
        estourou = dict(CONFIG_OC, pp_oc_justificativa="x" * (oc.LIMITE_JUSTIFICATIVA + 1))
        self.assertEqual(oc.validar_parametros(no_limite), [])
        self.assertEqual(len(oc.validar_parametros(estourou)), 1)
        # {processo} cresce na troca: o limite é conferido DEPOIS dela.
        com_marcacao = dict(CONFIG_OC, pp_oc_justificativa="x" * 390 + "{processo}")
        self.assertEqual(len(oc.validar_parametros(com_marcacao)), 1)

    def test_todos_os_motivos_tem_codigo_de_4_digitos(self):
        self.assertEqual(sorted(oc.MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA), [f"000{n}" for n in range(1, 7)])

    def test_programa_registrado_e_conta_como_pp_no_relatorio(self):
        self.assertEqual(PROGRAMAS[11], ("PP Ordem Cronológica", pp_ordem_cronologica))
        self.assertEqual(PROGRAMAS[5][0], "PP")  # a PP de sempre continua no mesmo lugar
        self.assertEqual(CATEGORIA_POR_PROGRAMA["PP Ordem Cronológica"], "PP")


class _SemEsperaDePagina:
    """A página falsa já nasce parada: pular a espera de "página ociosa" (0,6s por
    chamada) deixa os testes rápidos sem mudar o que é conferido."""

    def setUp(self):
        super().setUp()
        self.pasta_diagnostico = tempfile.mkdtemp(prefix="amigo_diag_")
        patcher = mock.patch.object(diagnostico, "PASTA", self.pasta_diagnostico)
        patcher.start()
        self.addCleanup(patcher.stop)
        patcher = mock.patch.object(modulo_pp, "PRAZO_RECARGA_CONFIRMAR", 50)
        patcher.start()
        self.addCleanup(patcher.stop)
        patcher = mock.patch.object(modulo_pp, "PRAZO_FECHAR_JANELA", 0.05)
        patcher.start()
        self.addCleanup(patcher.stop)
        for alvo in (modulo_pp, navegador):
            patcher = mock.patch.object(alvo, "aguardar_pagina_ociosa", lambda *_a, **_k: True)
            patcher.start()
            self.addCleanup(patcher.stop)


class TestePPOrdemCronologica(_SemEsperaDePagina, _Base):
    modulo, funcao, coluna = modulo_pp, "pp_ordem_cronologica", "COL_PP_GERADA"

    def test_modo_normal_justifica_a_quebra_e_gera_a_pp(self):
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertEqual(retorno, 1)
        self.assertEqual(valor, "2027PP000333")

        cliques = sigef.cliques()
        self.assertIn("#lnkObedeceOrdemCronologica", cliques)
        self.assertNotIn("#lnkNaoObedeceOrdemCronologica", cliques)

        # Motivo escolhido pelo CÓDIGO dos Parâmetros (0003 = 3ª linha da grade).
        self.assertEqual(cliques.count("#dtgDados td.GridLink"), 1)
        # Data de publicação = Data dos Parâmetros; texto = justificativa pronta.
        self.assertEqual(preenchimentos(sigef, "#txtDataPublicacao_SIGEFData"), ["15012027"])
        self.assertEqual(
            preenchimentos(sigef, "#txtJustificativa"),
            ["Quebra 12/2026 - proc. 0029.000001/2027-10 dagua"],
        )

        # A ordem do fluxo, passo a passo, e depois o fluxo normal da PP.
        passos = [
            "#lnkObedeceOrdemCronologica",
            "#divdtgGerarOrdemCronologica td.GridLink",
            "#txtCdMotivoQuebraOC_BtnPesquisa",
            "#dtgDados td.GridLink",
            "#btnRetencoes",
        ]
        posicoes = [cliques.index(passo) for passo in passos]
        self.assertEqual(posicoes, sorted(posicoes), cliques)

        # Confirmar: pesquisa da NL, consulta dos motivos, justificativa,
        # pesquisa do domicílio bancário, consulta das naturezas e a PP final.
        self.assertEqual(cliques.count("#btnConfirmar"), 6)

    def test_fecha_a_janela_da_justificativa_mesmo_que_ela_nao_feche_sozinha(self):
        sigef = SigefFalso(justificativa_nao_fecha=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        justificativas = [p for p in sigef.paginas_abertas if p.eh_popup_justificativa]
        self.assertEqual(len(justificativas), 1)
        self.assertTrue(justificativas[0].fechada)
        # fechou pelo botão "Fechar" da própria tela, depois de confirmar
        cliques = sigef.cliques()
        self.assertIn(FECHAR, cliques)
        self.assertLess(cliques.index(FECHAR), cliques.index("#btnRetencoes"))
        # e o fluxo seguiu para a aba REINF depois de fechar
        self.assertIn("#btnRetencoes", sigef.cliques())

    def test_sucesso_sinalizado_so_pelo_script_retornar_valores(self):
        # Caso real (diagnóstico): sem mensagem de sucesso e com a janela aberta.
        sigef = SigefFalso(sucesso_so_por_script=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        self.assertIn(FECHAR, sigef.cliques())  # e depois fecha a janela pelo botão
        self.assertEqual(os.listdir(self.pasta_diagnostico), [])

    def test_clique_perdido_no_confirmar_e_repetido(self):
        sigef = SigefFalso(cliques_perdidos=1)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        # justificativa: 1 clique engolido + 1 que valeu (os outros #btnConfirmar são de outras telas)
        self.assertEqual(sigef.cliques().count("#btnConfirmar"), 7)

    def test_campos_apagados_pelo_sigef_sao_preenchidos_de_novo_antes_de_repetir(self):
        sigef = SigefFalso(cliques_perdidos=1, apaga_campos_ao_perder=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        self.assertEqual(len(preenchimentos(sigef, "#txtJustificativa")), 2)
        self.assertEqual(preenchimentos(sigef, "#txtDataPublicacao_SIGEFData"), ["15012027", "15012027"])

    def test_clique_que_sempre_se_perde_para_a_linha_e_gera_diagnostico(self):
        sigef = SigefFalso(cliques_perdidos=99)
        with mock.patch.object(modulo_pp, "TIMEOUT_PADRAO_SIGEF", 300):
            retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertFalse(retorno)
        self.assertEqual(valor, "")
        self.assertNotIn("#btnRetencoes", sigef.cliques())
        # no máximo as tentativas previstas (nada de cliques infinitos)
        self.assertEqual(sigef.cliques().count("#btnConfirmar"), 2 + modulo_pp.TENTATIVAS_CONFIRMAR_JUSTIFICATIVA)
        self.assertTrue([f for f in os.listdir(self.pasta_diagnostico) if f.endswith("justificativa_sem_resposta.txt")])

    def test_sigef_que_nao_responde_gera_diagnostico_com_evidencia(self):
        sigef = SigefFalso(sem_resposta=True)
        with mock.patch.object(modulo_pp, "TIMEOUT_PADRAO_SIGEF", 300):
            retorno, _valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertFalse(retorno)
        arquivos = [f for f in os.listdir(self.pasta_diagnostico) if f.endswith(".txt")]
        self.assertEqual(len(arquivos), 1)
        with open(os.path.join(self.pasta_diagnostico, arquivos[0]), encoding="utf-8") as relatorio:
            texto = relatorio.read()
        self.assertIn("ETAPA: justificativa_sem_resposta", texto)
        self.assertIn("dentro do prazo", texto)

    def test_recusa_do_sigef_nao_gera_diagnostico(self):
        sigef = SigefFalso(recusa_justificativa="Data inválida.")
        self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual(os.listdir(self.pasta_diagnostico), [])

    def test_botao_fechar_que_nao_fecha_cai_no_window_close(self):
        sigef = SigefFalso(justificativa_nao_fecha=True, fechar_nao_fecha=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        self.assertIn(FECHAR, sigef.cliques())
        self.assertTrue([p for p in sigef.paginas_abertas if p.eh_popup_justificativa][0].fechada)

    def test_so_a_aba_fechando_direto_tambem_resolve(self):
        sigef = SigefFalso(justificativa_nao_fecha=True, fechar_nao_fecha=True, sem_window_close=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))

    def test_janela_que_nada_fecha_para_a_linha_sem_gerar_a_pp(self):
        sigef = SigefFalso(justificativa_nao_fecha=True, janela_teimosa=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertFalse(retorno)
        self.assertEqual(valor, "")
        self.assertNotIn("#btnRetencoes", sigef.cliques())
        self.assertNotIn("#txtNaturezaRendimento_BtnPesquisa", sigef.cliques())

    def test_sem_botao_fechar_o_programa_fecha_a_janela_e_segue(self):
        sigef = SigefFalso(justificativa_nao_fecha=True, sem_botao_fechar=True)
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, sigef=sigef)
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        self.assertNotIn(FECHAR, sigef.cliques())
        justificativas = [p for p in sigef.paginas_abertas if p.eh_popup_justificativa]
        self.assertTrue(justificativas[0].fechada)

    def test_fechar_so_acontece_depois_de_confirmar_a_justificativa(self):
        _r, _v, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(justificativa_nao_fecha=True)
        )
        cliques = sigef.cliques()
        # Confirmar da justificativa = 3º #btnConfirmar (NL, motivos, justificativa)
        confirmar_just = [i for i, c in enumerate(cliques) if c == "#btnConfirmar"][2]
        self.assertEqual(cliques[confirmar_just + 1], FECHAR)

    def test_simulacao_nao_clica_em_fechar(self):
        _r, _v, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, simulacao=True)
        self.assertNotIn(FECHAR, sigef.cliques())

    def test_aba_reinf_no_lugar_do_clique_direto_na_confirmacao(self):
        _r, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertEqual(valor, "2027PP000333")
        passos = [(a[0], a[1]) for a in sigef.acoes if a[0] in ("click", "select")]
        ordem = [
            ("click", "#btnRetencoes"),
            ("click", "img[src*='Aba_REINF' i]"),
            ("click", "#txtNaturezaRendimento_BtnPesquisa"),
            ("click", "#dtgNatRendimento td.GridLink"),
            ("select", "#cboMotivoNaoRetencaoIRRF"),
            ("click", "img[src*='aba_confirmacao.gif']"),
            ("click", "#btnConfirmar"),
        ]
        inicio, posicoes = 0, []
        for passo in ordem:
            posicao = passos.index(passo, inicio)
            posicoes.append(posicao)
            inicio = posicao + 1
        self.assertEqual(posicoes, sorted(posicoes))
        # a aba Confirmação só é clicada UMA vez, e depois da REINF
        self.assertEqual(sigef.cliques().count("img[src*='aba_confirmacao.gif']"), 1)

    def test_natureza_escolhida_pelo_codigo_dos_parametros(self):
        _r, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertEqual(sigef.natureza_escolhida, "17099")
        escolhidos = [a[2] for a in sigef.acoes if a[0] == "nth" and a[1] == "#dtgNatRendimento td.GridLink"]
        self.assertEqual(escolhidos, [1])  # 17099 é a 2ª linha da grade
        _r, _v, outro = self.rodar(
            novo_item(**ITEM), config=dict(CONFIG_OC, pp_oc_natureza_rendimento="14002 - Prêmios...")
        )
        self.assertEqual(outro.natureza_escolhida, "14002")

    def test_motivo_de_nao_retencao_do_irrf_e_o_9(self):
        _r, _v, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertIn(("select", "#cboMotivoNaoRetencaoIRRF", "9"), sigef.acoes)

    def test_natureza_que_o_sigef_nao_lista_pula_a_linha_sem_gerar_a_pp(self):
        retorno, valor, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(naturezas=["14002"])
        )
        self.assertEqual(valor, "")
        self.assertFalse(retorno)
        self.assertEqual(sigef.natureza_escolhida, "")
        self.assertNotIn("img[src*='aba_confirmacao.gif']", sigef.cliques())
        self.assertNotIn(("select", "#cboMotivoNaoRetencaoIRRF", "9"), sigef.acoes)
        # nenhuma janela aberta pelo programa ficou para trás
        self.assertTrue(all(p.fechada for p in sigef.paginas_abertas if p.eh_popup_natureza))

    def test_natureza_nao_e_obrigatoria_para_a_pp_comum_mas_e_para_a_ordem_cronologica(self):
        sem_natureza = dict(CONFIG_OC, pp_oc_natureza_rendimento="")
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=sem_natureza)
        self.assertIsNone(retorno)
        self.assertEqual(sigef.acoes, [])

    def test_escolhe_o_motivo_pelo_codigo_e_nao_pela_posicao(self):
        # Se o SIGEF listar os motivos em outra ordem, o clique segue o código.
        _r, valor, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(motivos=["0006", "0003", "0001"])
        )
        self.assertEqual(valor, "2027PP000333")
        escolhidos = [a[2] for a in sigef.acoes if a[0] == "nth" and a[1] == "#dtgDados td.GridLink"]
        self.assertEqual(escolhidos, [1])  # o 0003 é a 2ª linha desta lista

    def test_simulacao_para_antes_de_confirmar_a_justificativa(self):
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC, simulacao=True)
        self.assertEqual(retorno, 1)
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)
        self.assertIn("0003", valor)
        # Só a pesquisa da NL e a consulta dos motivos foram confirmadas.
        self.assertEqual(sigef.cliques().count("#btnConfirmar"), 2)
        self.assertNotIn("#btnRetencoes", sigef.cliques())
        self.assertNotIn("#txtNaturezaRendimento_BtnPesquisa", sigef.cliques())  # REINF não é tocada
        # Mas o formulário foi preenchido de verdade, para conferir.
        self.assertEqual(preenchimentos(sigef, "#txtDataPublicacao_SIGEFData"), ["15012027"])

    def test_sem_parametros_nao_abre_o_sigef(self):
        retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG)
        self.assertIsNone(retorno)
        self.assertEqual(valor, "")
        self.assertEqual(sigef.acoes, [])

    def test_motivo_que_o_sigef_nao_lista_pula_a_linha(self):
        _r, valor, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(motivos=["0001", "0002"])
        )
        self.assertEqual(valor, "")
        self.assertEqual(preenchimentos(sigef, "#txtJustificativa"), [])
        self.assertNotIn("#btnRetencoes", sigef.cliques())

    def test_justificativa_recusada_pelo_sigef_pula_a_linha(self):
        _r, valor, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(recusa_justificativa="Data inválida.")
        )
        self.assertEqual(valor, "")
        self.assertNotIn("#btnRetencoes", sigef.cliques())

    def test_nl_ou_ce_simulada_nao_e_pesquisada(self):
        _r, valor, sigef = self.rodar(
            novo_item(ce="SIMULADO ✓ CE conferida - nada foi gerado", nl="2027NL000222"), config=CONFIG_OC
        )
        self.assertEqual(valor, "")
        self.assertNotIn("#lnkObedeceOrdemCronologica", sigef.cliques())


class TestePPComumNaoMudou(_SemEsperaDePagina, _Base):
    modulo, funcao, coluna = modulo_pp, "pp", "COL_PP_GERADA"

    def test_continua_pelo_nao_obedece_e_sem_justificativa(self):
        _r, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertEqual(valor, "2027PP000333")
        cliques = sigef.cliques()
        self.assertIn("#lnkNaoObedeceOrdemCronologica", cliques)
        self.assertNotIn("#lnkObedeceOrdemCronologica", cliques)
        self.assertNotIn("#txtCdMotivoQuebraOC_BtnPesquisa", cliques)
        self.assertEqual(preenchimentos(sigef, "#txtJustificativa"), [])
        # a aba REINF é só da Ordem Cronológica
        self.assertNotIn("#txtNaturezaRendimento_BtnPesquisa", cliques)
        self.assertNotIn("select", [a[0] for a in sigef.acoes if a[1:2] == ("#cboMotivoNaoRetencaoIRRF",)])
        self.assertIn("img[src*='aba_confirmacao.gif']", cliques)
        # pesquisa da NL + pesquisa do domicílio bancário + PP final
        self.assertEqual(cliques.count("#btnConfirmar"), 3)


class _JanelaSimples:
    """Janela mínima para as esperas da justificativa: fecha (ou não) sozinha
    depois de N consultas e conta os cliques no "Fechar"."""

    def __init__(self, fecha_apos=None, campo_preenchido=False):
        self.consultas = 0
        self.fecha_apos = fecha_apos
        self.campo_preenchido = campo_preenchido
        self.cliques_fechar = 0

    def is_closed(self):
        self.consultas += 1
        return self.fecha_apos is not None and self.consultas > self.fecha_apos

    def evaluate(self, *_a, **_k):
        return self.campo_preenchido

    def locator(self, _seletor):
        janela = self

        class _Botao:
            first = property(lambda self: self)

            def count(self):
                return 1

            def click(self, **_k):
                janela.cliques_fechar += 1
        return _Botao()


class TesteEsperasRapidasDaJustificativa(TesteIsolado):
    def test_motivo_vale_pelo_campo_mesmo_sem_o_sinal_de_fechar(self):
        # O sinal `close` atrasado não segura mais a linha: o código na tela basta.
        motivo, justificativa = _JanelaSimples(), _JanelaSimples(campo_preenchido=True)
        self.assertTrue(modulo_pp._motivo_chegou(motivo, justificativa, 5000))

    def test_motivo_que_nao_chega_respeita_o_prazo(self):
        motivo, justificativa = _JanelaSimples(), _JanelaSimples()
        self.assertFalse(modulo_pp._motivo_chegou(motivo, justificativa, 50))

    def test_fechar_ja_clicado_nao_e_clicado_de_novo(self):
        janela = _JanelaSimples(fecha_apos=3)  # fecha um pouco depois do clique
        with mock.patch.object(modulo_pp, "PRAZO_FECHAR_JANELA", 1):
            self.assertTrue(modulo_pp._fechar_janela_justificativa(janela, 1, fechar_ja_clicado=True))
        self.assertEqual(janela.cliques_fechar, 0)

    def test_sem_clique_previo_o_fechar_continua_sendo_clicado(self):
        janela = _JanelaSimples(fecha_apos=3)
        with mock.patch.object(modulo_pp, "PRAZO_FECHAR_JANELA", 1):
            self.assertTrue(modulo_pp._fechar_janela_justificativa(janela, 1))
        self.assertEqual(janela.cliques_fechar, 1)


class TesteJustificativaQueNaoAparece(_SemEsperaDePagina, _Base):
    modulo, funcao, coluna = modulo_pp, "pp_ordem_cronologica", "COL_PP_GERADA"

    def test_segue_na_hora_sem_esperar_a_janela_que_nao_vem(self):
        import time as _time
        inicio = _time.monotonic()
        retorno, valor, sigef = self.rodar(
            novo_item(**ITEM), config=CONFIG_OC, sigef=SigefFalso(justificativa_nao_aparece=True)
        )
        gasto = _time.monotonic() - inicio
        self.assertEqual((retorno, valor), (1, "2027PP000333"))
        # nada da justificativa foi tocado
        self.assertNotIn("#txtCdMotivoQuebraOC_BtnPesquisa", sigef.cliques())
        self.assertEqual(preenchimentos(sigef, "#txtJustificativa"), [])
        self.assertFalse([p for p in sigef.paginas_abertas if p.eh_popup_justificativa])
        # antes: >= 8s (TIMEOUT_CLIQUE_GRADE) só esperando a janela
        self.assertLess(gasto, modulo_pp.TIMEOUT_CLIQUE_GRADE / 1000 / 2)

    def test_ouvinte_de_janela_nova_e_removido(self):
        _r, _v, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertEqual(sigef.contexto.ouvintes, [])


class _ContextoDesfecho:
    def __init__(self, abre_janela=False):
        self.ouvintes, self.abre_janela = [], abre_janela

    def on(self, _evento, funcao):
        setattr(funcao, "_amigo_ouvinte_playwright", True)  # como o Playwright
        self.ouvintes.append(funcao)

    def remove_listener(self, _evento, funcao):
        self.ouvintes.remove(funcao)


class _Registro:
    def __init__(self, ao_clicar):
        self.ao_clicar = ao_clicar

    def click(self, **_k):
        self.ao_clicar()


class _TelaPrincipal:
    """Tela principal mínima: campo da NL e se já recarregou desde a marca."""

    def __init__(self, nl, recarregou=True):
        self.nl, self.recarregou = nl, recarregou

    def evaluate(self, script, *_a, **_k):
        if "__amigoMarca = true" in script:
            return None
        if "!window.__amigoMarca" in script:
            return self.recarregou
        return self.nl


class TesteDesfechoDoClique(TesteIsolado):
    def test_janela_nova_vence(self):
        contexto, tela = _ContextoDesfecho(), _TelaPrincipal(nl=False)
        janela = object()
        registro = _Registro(lambda: [f(janela) for f in list(contexto.ouvintes)])
        self.assertIs(modulo_pp._clicar_registro_e_aguardar_desfecho(tela, contexto, registro, 1000), janela)
        self.assertEqual(contexto.ouvintes, [])

    def test_nl_que_chega_depois_do_clique_conta(self):
        contexto, tela = _ContextoDesfecho(), _TelaPrincipal(nl=False)
        registro = _Registro(lambda: setattr(tela, "nl", True))
        self.assertEqual(modulo_pp._clicar_registro_e_aguardar_desfecho(tela, contexto, registro, 1000),
                         modulo_pp.DESFECHO_NL_NA_TELA)

    def test_nl_que_ja_estava_na_tela_nao_conta(self):
        # Campo já preenchido antes do clique: não prova nada -> espera o prazo (comportamento antigo).
        contexto, tela = _ContextoDesfecho(), _TelaPrincipal(nl=True)
        registro = _Registro(lambda: None)
        self.assertIsNone(modulo_pp._clicar_registro_e_aguardar_desfecho(tela, contexto, registro, 50))
        self.assertEqual(contexto.ouvintes, [])

    def test_nl_preenchida_sem_a_recarga_da_tela_nao_conta(self):
        # O SIGEF preenche a NL e SÓ DEPOIS recarrega: seguir aí faria o Tipo de
        # Ordem Bancária ser apagado pela recarga. Sem a recarga, não é desfecho.
        contexto, tela = _ContextoDesfecho(), _TelaPrincipal(nl=False, recarregou=False)
        registro = _Registro(lambda: setattr(tela, "nl", True))
        self.assertIsNone(modulo_pp._clicar_registro_e_aguardar_desfecho(tela, contexto, registro, 50))

    def test_nl_preenchida_e_tela_recarregada_conta(self):
        contexto, tela = _ContextoDesfecho(), _TelaPrincipal(nl=False, recarregou=False)

        def sigef_responde():
            tela.nl, tela.recarregou = True, True
        self.assertEqual(
            modulo_pp._clicar_registro_e_aguardar_desfecho(tela, contexto, _Registro(sigef_responde), 1000),
            modulo_pp.DESFECHO_NL_NA_TELA,
        )


class TesteTipoOrdemSoComNLNaTela(_SemEsperaDePagina, _Base):
    modulo, funcao, coluna = modulo_pp, "pp_ordem_cronologica", "COL_PP_GERADA"

    def test_sem_nl_na_tela_o_tipo_de_ob_nao_e_escolhido(self):
        with mock.patch.object(modulo_pp, "_nl_preenchida", lambda _p: False), \
                mock.patch.object(modulo_pp, "TIMEOUT_CLIQUE_GRADE", 50):
            retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertFalse(retorno)
        self.assertEqual(valor, "")
        self.assertNotIn("#cboTipoOrdemBancaria", [a[1] for a in sigef.acoes if a[0] == "select"])
        self.assertNotIn("#btnRetencoes", sigef.cliques())

    def test_nl_apagada_ao_escolher_o_tipo_para_a_linha(self):
        # NL na tela antes do combo; uma recarga a apaga junto com a escolha do tipo.
        with mock.patch.object(modulo_pp, "_aguardar_nl_preenchida", lambda _p, _t: True), \
                mock.patch.object(modulo_pp, "_nl_preenchida", lambda _p: False):
            retorno, valor, sigef = self.rodar(novo_item(**ITEM), config=CONFIG_OC)
        self.assertIn("#cboTipoOrdemBancaria", [a[1] for a in sigef.acoes if a[0] == "select"])
        self.assertFalse(retorno)
        self.assertEqual(valor, "")
        self.assertNotIn("#btnRetencoes", sigef.cliques())


class TestePrefixoDaNLNaoEnganaAConferencia(TesteIsolado):
    def test_so_o_prefixo_preenchido_nao_conta_como_nl_na_tela(self):
        # Tela real: txtNotaLancamentoPrefixo = "2026NL" e o campo da NL vazio.
        class _Tela:
            def evaluate(self, script, *_a, **_k):
                return False if "txtNotaLancamento_SIGEFPesquisa" in script else True

            def locator(self, _s):
                raise AssertionError("não deveria chegar ao combo")
        with mock.patch.object(modulo_pp, "TIMEOUT_CLIQUE_GRADE", 50):
            self.assertFalse(modulo_pp._tela_principal_recebeu_nl(_Tela(), 1, 1))
            self.assertFalse(modulo_pp._aguardar_nl_na_tela_principal(_TelaComFrente()))


class _TelaComFrente:
    def bring_to_front(self):
        pass

    def evaluate(self, script, *_a, **_k):
        return False if "txtNotaLancamento_SIGEFPesquisa" in script else True

# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Cancelar NL: parâmetros próprios (motivo + observação), o fluxo no SIGEF de
mentira, a integração com as Colunas Retráteis, com a planilha (vários
registros) e com o modo Sem planilha.

    CE pesquisada -> grade de documentos conferida (NL E valor líquido) ->
    caixa marcada -> Confirmar -> página de atenção -> Confirmar -> lupa do
    motivo -> Confirmar a consulta -> (próxima página) -> motivo -> texto do
    motivo -> observação -> Incluir -> Limpar.
"""
import importlib
from unittest import mock

from amigo import cancelar_nl as cn
from amigo import colunas, config, execucao
from amigo import lancamento_manual as lm
from amigo.automacoes import PROGRAMAS, cancelar_nl
from amigo.relatorio import CATEGORIA_POR_PROGRAMA

from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso, sync_playwright_falso
from tests.test_automacoes_sigef_falso import CONFIG, _Base

modulo = importlib.import_module("amigo.automacoes.cancelar_nl")

ITEM_TEXTOS = dict(ce="2027CE000111", nl="2027NL131514", valor="5000")


def novo_item(**textos):
    item, erros = lm.montar_item_cancelamento(dict(ITEM_TEXTOS, **textos))
    assert not erros, erros
    return item


class _SemEsperaDePagina:
    """Nos testes a página falsa já nasce parada: pular a espera de "página ociosa"
    (0,6s por chamada) deixa o conjunto rápido sem mudar o que é conferido."""

    def setUp(self):
        super().setUp()
        patcher = mock.patch.object(modulo, "aguardar_pagina_ociosa", lambda *_a, **_k: True)
        patcher.start()
        self.addCleanup(patcher.stop)


def preenchimentos(sigef, seletor):
    return [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == seletor]


class TesteParametros(TesteIsolado):
    def test_motivo_aceita_codigo_com_ou_sem_zeros_e_rotulo(self):
        for entrada in ("0014", "14", " 14 ", "0014 - CANCELAMENTO PARA CORREÇÃO DE EMPENHO."):
            self.assertEqual(cn.normalizar_motivo(entrada), "0014", entrada)
        for invalido in ("", None, "abc", "0", "00000", "12345"):
            self.assertEqual(cn.normalizar_motivo(invalido), "", invalido)

    def test_motivo_vazio_usa_o_padrao_0014_mas_texto_estranho_nao(self):
        self.assertEqual(cn.MOTIVO_PADRAO, "0014")
        self.assertEqual(cn.motivo_ou_padrao(""), "0014")
        self.assertEqual(cn.motivo_ou_padrao(None), "0014")
        self.assertEqual(cn.motivo_ou_padrao("0018"), "0018")
        self.assertEqual(cn.motivo_ou_padrao("abc"), "")

    def test_codigo_fora_da_lista_e_aceito(self):
        self.assertEqual(cn.normalizar_motivo("0099"), "0099")
        self.assertEqual(cn.rotulo_motivo("0099"), "0099")
        self.assertIn("0014 - CANCELAMENTO PARA CORREÇÃO DE EMPENHO.", cn.rotulos_motivos())

    def test_lista_tem_os_motivos_das_duas_paginas_do_sigef(self):
        codigos = set(cn.MOTIVOS_CANCELAMENTO_NL)
        self.assertTrue({"0001", "0014", "0015"} <= codigos)       # 1ª página
        self.assertTrue({"0016", "0018", "0024"} <= codigos)       # 2ª página
        self.assertNotIn("0003", codigos)                          # o SIGEF não lista este
        self.assertNotIn("0017", codigos)

    def test_observacao_troca_marcacoes_e_vazia_fica_vazia(self):
        self.assertEqual(cn.montar_observacao({}), "")
        self.assertEqual(cn.montar_observacao({cn.CHAVE_OBSERVACAO: "   "}), "")
        self.assertEqual(
            cn.montar_observacao(dict(CONFIG, cancelar_nl_observacao=" Cancelada {mes} - {processo} {x} ")),
            "Cancelada 12/2026 - 0029.000001/2027-10 {x}",
        )

    def test_validacao(self):
        self.assertEqual(cn.validar_parametros({}), [])                      # vazio = padrão 0014
        self.assertEqual(cn.validar_parametros({"cancelar_nl_motivo": "0018"}), [])
        self.assertEqual(len(cn.validar_parametros({"cancelar_nl_motivo": "xyz"})), 1)

    def test_config_padrao_traz_motivo_0014_e_observacao_vazia(self):
        self.assertEqual(config.CONFIG_PADRAO["cancelar_nl_motivo"], "0014")
        self.assertEqual(config.CONFIG_PADRAO["cancelar_nl_observacao"], "")

    def test_programa_registrado_como_12_e_conta_como_nl(self):
        self.assertEqual(PROGRAMAS[12], ("Cancelar NL", cancelar_nl))
        self.assertEqual(PROGRAMAS[3][0], "NL")   # as demais continuam nos mesmos lugares
        self.assertEqual(PROGRAMAS[11][0], "PP Ordem Cronológica")
        self.assertEqual(CATEGORIA_POR_PROGRAMA["Cancelar NL"], "NL")


class TesteEscolhaDoDocumento(TesteIsolado):
    DOCS = [
        {"indice": 0, "id": "chk0", "documento": "2026NL131514", "valor_liquido": "5.000,00"},
        {"indice": 1, "id": "chk1", "documento": "2026NL131515", "valor_liquido": "1.260,50"},
    ]

    def test_acha_pela_nl_e_pelo_valor(self):
        doc, motivo = modulo.escolher_documento_a_cancelar(self.DOCS, "2026NL131515", "1.260,50")
        self.assertEqual(doc["id"], "chk1")
        self.assertEqual(motivo, "")

    def test_nl_so_com_numero_ou_com_zeros_tambem_confere(self):
        for nl in ("131514", "000131514", "2026NL131514"):
            doc, _ = modulo.escolher_documento_a_cancelar(self.DOCS, nl, "5.000,00")
            self.assertEqual(doc["id"], "chk0", nl)

    def test_ano_diferente_nao_confere(self):
        doc, motivo = modulo.escolher_documento_a_cancelar(self.DOCS, "2027NL131514", "5.000,00")
        self.assertIsNone(doc)
        self.assertIn("não está entre os documentos", motivo)

    def test_valor_diferente_nao_confere_e_diz_os_dois_valores(self):
        doc, motivo = modulo.escolher_documento_a_cancelar(self.DOCS, "2026NL131514", "4.999,00")
        self.assertIsNone(doc)
        self.assertIn("5.000,00", motivo)
        self.assertIn("4.999,00", motivo)

    def test_valor_igual_mas_nl_de_outra_linha_nao_serve(self):
        # A linha 1 tem o valor 1.260,50, mas a NL pedida é a da linha 0.
        doc, _ = modulo.escolher_documento_a_cancelar(self.DOCS, "2026NL131514", "1.260,50")
        self.assertIsNone(doc)

    def test_grade_vazia(self):
        doc, motivo = modulo.escolher_documento_a_cancelar([], "2026NL131514", "5.000,00")
        self.assertIsNone(doc)
        self.assertIn("nenhuma", motivo)


class TesteAutomacao(_SemEsperaDePagina, _Base):
    modulo, funcao, coluna = modulo, "cancelar_nl", "COL_CANCELAR_NL_RESULTADO"

    def rodar(self, item=None, **kw):
        # CE sem NL responde logo; não vale esperar o prazo inteiro nos testes.
        with mock.patch.object(modulo, "TIMEOUT_GRADE_DOCUMENTOS_CANCELAR", 300):
            return super().rodar(item or novo_item(), **kw)

    def test_fluxo_completo_com_o_motivo_padrao_0014(self):
        retorno, valor, sigef = self.rodar()
        self.assertEqual(retorno, 1)
        self.assertEqual(valor, "NL 2027NL131514 cancelada (motivo 0014)")
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0014")
        self.assertEqual(preenchimentos(sigef, "#txtCdUnidadeGestora"), ["160001"])
        self.assertEqual(preenchimentos(sigef, "#txtCdGestao_SIGEFPesquisa"), ["1"])
        # a CE vai só com os números (sem o ano/sigla e sem zeros à esquerda)
        self.assertEqual(preenchimentos(sigef, "#txtDespesaCertificadaNumero_SIGEFPesquisa"), ["111"])
        self.assertTrue(any("/SIGEF2027/" in u and "FINCancelarLiquidacaoDespesaCertificada" in u
                            for u in sigef.urls_abertas))

    def test_ordem_dos_passos(self):
        _r, _v, sigef = self.rodar()
        passos = [(a[0], a[1]) for a in sigef.acoes if a[0] in ("click", "check", "fill")]
        ordem = [
            ("click", "#btnPesquisar"), ("check", "#chk0"), ("click", "#btnConfirmar"),
            ("click", "#btnConfirmar"), ("click", 'img[alt="Pesquisa"]'), ("fill", "#txtObservacao"),
            ("click", "#btnIncluir"),
        ]
        posicoes = []
        inicio = 0
        for passo in ordem:
            posicao = passos.index(passo, inicio)
            posicoes.append(posicao)
            inicio = posicao + 1
        self.assertEqual(posicoes, sorted(posicoes))
        # e no fim volta ao começo para a próxima linha
        self.assertEqual(passos[-1], ("click", "img[src*='Limpar.GIF']"))

    def test_observacao_padrao_e_o_texto_que_o_sigef_preenche(self):
        _r, _v, sigef = self.rodar()
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["TEXTO SIGEF 0014"])

    def test_observacao_do_usuario_com_marcacoes_vale_no_lugar_do_texto_do_sigef(self):
        config = dict(CONFIG, cancelar_nl_observacao="Cancelar {mes} proc. {processo}")
        _r, _v, sigef = self.rodar(config=config)
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["Cancelar 12/2026 proc. 0029.000001/2027-10"])

    def test_motivo_da_primeira_pagina_nao_muda_de_pagina(self):
        _r, _v, sigef = self.rodar(config=dict(CONFIG, cancelar_nl_motivo="0015"))
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0015")
        self.assertNotIn("#pagFormulario_BtnProximo", sigef.cliques())
        self.assertIn(("nth", "#dtgMotivoCancelamento td.GridLink", 4), sigef.acoes)

    def test_motivo_da_segunda_pagina_clica_em_proxima_pagina_antes(self):
        retorno, valor, sigef = self.rodar(config=dict(CONFIG, cancelar_nl_motivo="0018"))
        self.assertEqual(retorno, 1)
        self.assertEqual(valor, "NL 2027NL131514 cancelada (motivo 0018)")
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0018")
        self.assertEqual(sigef.cliques().count("#pagFormulario_BtnProximo"), 1)
        self.assertIn(("nth", "#dtgMotivoCancelamento td.GridLink", 1), sigef.acoes)
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["TEXTO SIGEF 0018"])

    def test_motivo_escrito_sem_zeros_funciona(self):
        _r, valor, sigef = self.rodar(config=dict(CONFIG, cancelar_nl_motivo="18"))
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0018")
        self.assertIn("motivo 0018", valor)

    def test_motivo_que_nao_existe_em_nenhuma_pagina_nao_cancela(self):
        retorno, valor, sigef = self.rodar(config=dict(CONFIG, cancelar_nl_motivo="0099"))
        self.assertEqual(retorno, 0)
        self.assertTrue(valor.startswith("NÃO CANCELADA"), valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "")

    def test_motivo_invalido_nem_abre_o_sigef(self):
        retorno, valor, sigef = self.rodar(config=dict(CONFIG, cancelar_nl_motivo="xyz"))
        self.assertIsNone(retorno)
        self.assertEqual(valor, "")
        self.assertEqual(sigef.acoes, [])

    def test_nl_diferente_da_grade_nao_cancela_nada(self):
        retorno, valor, sigef = self.rodar(novo_item(nl="2027NL999999"))
        self.assertEqual(retorno, 0)
        self.assertTrue(valor.startswith("NÃO CANCELADA"), valor)
        self.assertIn("2027NL999999", valor)
        for clique in ("#btnConfirmar", "#btnIncluir"):
            self.assertNotIn(clique, sigef.cliques())
        self.assertFalse([a for a in sigef.acoes if a[0] == "check"])

    def test_valor_liquido_diferente_nao_cancela_nada(self):
        retorno, valor, sigef = self.rodar(novo_item(valor="4999"))
        self.assertEqual(retorno, 0)
        self.assertIn("5.000,00", valor)
        self.assertIn("4.999,00", valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())
        self.assertFalse([a for a in sigef.acoes if a[0] == "check"])

    def test_valor_com_centavos_confere_com_o_formato_do_sigef(self):
        sigef = SigefFalso(cancelar_documentos=[
            {"indice": 0, "id": "chk0", "documento": "2027NL131514", "valor_liquido": "1.400,50"},
        ])
        retorno, valor, _ = self.rodar(novo_item(valor="1400,50"), sigef=sigef)
        self.assertEqual(retorno, 1)
        self.assertIn("cancelada", valor)

    def test_marca_a_caixa_da_nl_certa_quando_a_ce_tem_varias(self):
        sigef = SigefFalso(cancelar_documentos=[
            {"indice": 0, "id": "chk0", "documento": "2027NL000001", "valor_liquido": "5.000,00"},
            {"indice": 1, "id": "chk1", "documento": "2027NL131514", "valor_liquido": "5.000,00"},
        ])
        retorno, _valor, sigef = self.rodar(sigef=sigef)
        self.assertEqual(retorno, 1)
        self.assertEqual([a[1] for a in sigef.acoes if a[0] == "check"], ["#chk1"])

    def test_ce_sem_nl_no_sigef(self):
        retorno, valor, sigef = self.rodar(sigef=SigefFalso(cancelar_documentos=[]))
        self.assertEqual(retorno, 0)
        self.assertTrue(valor.startswith("NÃO CANCELADA"), valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_sigef_recusa_o_cancelamento_e_a_mensagem_vai_para_a_planilha(self):
        retorno, valor, sigef = self.rodar(sigef=SigefFalso(recusa_cancelamento="Liquidação já possui PP."))
        self.assertEqual(retorno, 0)
        self.assertEqual(valor, "NÃO CANCELADA: Liquidação já possui PP.")
        self.assertIn("#btnIncluir", sigef.cliques())

    def test_simulacao_confere_tudo_mas_nao_clica_em_incluir(self):
        retorno, valor, sigef = self.rodar(simulacao=True)
        self.assertEqual(retorno, 1)
        self.assertTrue(valor.startswith("SIMULADO ✓"), valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0014")       # o motivo foi escolhido
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["TEXTO SIGEF 0014"])
        self.assertTrue([a for a in sigef.acoes if a[0] == "check"])        # a NL foi marcada

    def test_simulacao_mostra_o_motivo_quando_daria_errado(self):
        retorno, valor, sigef = self.rodar(novo_item(valor="4999"), simulacao=True)
        self.assertEqual(retorno, 0)
        self.assertTrue(valor.startswith("SIMULADO ✗"), valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_ce_ou_nl_simulada_e_pulada(self):
        item = novo_item()
        item["ce"] = "SIMULADO ✓ CE conferida - nada foi gerado"
        retorno, valor, sigef = self.rodar(item)
        self.assertEqual(valor, "")
        self.assertNotIn("#btnPesquisar", sigef.cliques())

    def test_nl_que_e_mensagem_de_erro_da_planilha_nao_e_pesquisada(self):
        item = novo_item()
        item["nl"] = "Saldo insuficiente."
        retorno, valor, sigef = self.rodar(item)
        self.assertTrue(valor.startswith("NÃO CANCELADA"), valor)
        self.assertNotIn("#btnPesquisar", sigef.cliques())
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_botao_parar_e_progresso(self):
        recebidos = []
        ouvinte = lambda atual, total: recebidos.append((atual, total))
        execucao.adicionar_ouvinte_progresso(ouvinte)
        try:
            self.rodar(linhas=2)
        finally:
            execucao.remover_ouvinte_progresso(ouvinte)
        self.assertEqual(recebidos, [(1, 2), (2, 2)])

        sigef = SigefFalso()
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao()
            execucao.pedir_parada()
            try:
                retorno = modulo.cancelar_nl([lm._montar_linha(novo_item())] * 3, dict(CONFIG), lm.PlanilhaVirtual())
            finally:
                execucao.finalizar_execucao()
        self.assertEqual(retorno, 0)
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_varias_linhas_uma_falha_nao_impede_as_outras(self):
        sigef = SigefFalso()
        planilha = lm.PlanilhaVirtual()
        dados = [
            lm._montar_linha(novo_item(nl="2027NL999999")),   # NL que não está na grade
            lm._montar_linha(novo_item()),                    # esta confere
        ]
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)), \
                mock.patch.object(modulo, "TIMEOUT_GRADE_DOCUMENTOS_CANCELAR", 300):
            retorno = modulo.cancelar_nl(dados, dict(CONFIG), planilha)
        self.assertEqual(retorno, 1)
        coluna = colunas.COL_CANCELAR_NL_RESULTADO
        self.assertTrue(planilha.valor(1, coluna).startswith("NÃO CANCELADA"))
        self.assertEqual(planilha.valor(2, coluna), "NL 2027NL131514 cancelada (motivo 0014)")
        self.assertEqual(sigef.cliques().count("#btnIncluir"), 1)

    def test_a_nl_da_planilha_continua_la_depois_de_cancelar(self):
        planilha = lm.PlanilhaVirtual()
        sigef = SigefFalso()
        linha = lm._montar_linha(novo_item())
        planilha.Cells(1, colunas.COL_NL_GERADA).Value = "2027NL131514"
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            modulo.cancelar_nl([linha], dict(CONFIG), planilha)
        self.assertEqual(planilha.valor(1, colunas.COL_NL_GERADA), "2027NL131514")


class TesteVelocidade(_Base):
    """A espera entre os passos é pela própria recarga da página (e não por
    pausas fixas) - sem perder as conferências."""
    modulo, funcao, coluna = modulo, "cancelar_nl", "COL_CANCELAR_NL_RESULTADO"

    def rodar_contando(self, **kw):
        esperas = []
        with mock.patch.object(modulo, "aguardar_pagina_ociosa", lambda *a, **k: esperas.append(1) or True), \
                mock.patch.object(modulo, "TIMEOUT_GRADE_DOCUMENTOS_CANCELAR", 300):
            resultado = super().rodar(novo_item(), **kw)
        return resultado, len(esperas)

    def test_caminho_normal_nao_usa_nenhuma_pausa_de_pagina_ociosa(self):
        (retorno, valor, _sigef), esperas = self.rodar_contando()
        self.assertEqual(retorno, 1)
        self.assertIn("cancelada", valor)
        self.assertEqual(esperas, 0)

    def test_se_a_tela_nao_recarrega_volta_para_a_espera_de_sempre(self):
        with mock.patch.object(modulo, "clicar_e_aguardar_recarga", lambda *a, **k: False):
            (retorno, valor, _sigef), esperas = self.rodar_contando()
        self.assertEqual(retorno, 1)
        self.assertGreaterEqual(esperas, 3)     # pesquisar + 2 confirmações

    def test_observacao_apagada_por_postback_atrasado_e_preenchida_de_novo(self):
        class CampoQueApagaUmaVez:
            def __init__(self, campo):
                self.campo, self.apagou = campo, False
            def fill(self, texto):
                self.campo.fill(texto)
                if not self.apagou:
                    self.apagou = True
                    self.campo.pagina.valores[self.campo.seletor] = ""
            def input_value(self):
                return self.campo.input_value()

        original = modulo._preencher_e_conferir

        def conferir(campo_real, texto, tentativas=3):
            return original(CampoQueApagaUmaVez(campo_real), texto, tentativas)

        with mock.patch.object(modulo, "_preencher_e_conferir", conferir):
            (retorno, _valor, sigef), _ = self.rodar_contando()
        self.assertEqual(retorno, 1)
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["TEXTO SIGEF 0014", "TEXTO SIGEF 0014"])
        self.assertIn("#btnIncluir", sigef.cliques())

    def test_observacao_que_nunca_fica_no_campo_nao_cancela(self):
        with mock.patch.object(modulo, "_preencher_e_conferir", lambda *a, **k: False):
            (retorno, valor, sigef), _ = self.rodar_contando()
        self.assertEqual(retorno, 0)
        self.assertTrue(valor.startswith("NÃO CANCELADA"), valor)
        self.assertNotIn("#btnIncluir", sigef.cliques())


class TesteEsperaPelaRecarga(TesteIsolado):
    """`navegador.clicar_e_aguardar_recarga` com uma página de mentira."""

    class Pagina:
        def __init__(self, recarrega=True, falhas_antes=0):
            self.marca = False
            self.recarrega = recarrega
            self.clicou = False
            self.falhas_antes = falhas_antes

        def is_closed(self):
            return False

        def locator(self, _seletor):
            pagina = self

            class Alvo:
                first = None
                def wait_for(self, **_k): pass
                def click(self, **_k):
                    pagina.clicou = True
                    if pagina.recarrega:
                        pagina.marca = "some_no_proximo_evaluate"
            alvo = Alvo()
            alvo.first = alvo
            return alvo

        def evaluate(self, script, *_a):
            if "__amigoMarca = true" in script:
                self.marca = True
                return None
            if self.marca == "some_no_proximo_evaluate":
                if self.falhas_antes:
                    self.falhas_antes -= 1
                    raise RuntimeError("Execution context was destroyed")
                self.marca = False
            return not self.marca

    def test_termina_assim_que_a_pagina_recarrega(self):
        from amigo.navegador import clicar_e_aguardar_recarga
        pagina = self.Pagina()
        self.assertTrue(clicar_e_aguardar_recarga(pagina, "#btnConfirmar", timeout=1000))
        self.assertTrue(pagina.clicou)

    def test_tolera_erro_de_navegacao_no_meio(self):
        from amigo.navegador import clicar_e_aguardar_recarga
        self.assertTrue(clicar_e_aguardar_recarga(self.Pagina(falhas_antes=3), "#x", timeout=1000))

    def test_devolve_false_quando_a_pagina_nao_recarrega(self):
        from amigo.navegador import clicar_e_aguardar_recarga
        self.assertFalse(clicar_e_aguardar_recarga(self.Pagina(recarrega=False), "#x", timeout=200))


class TesteColunasRetrateis(_SemEsperaDePagina, TesteIsolado):
    def test_coluna_de_resultado_padrao_e_O(self):
        self.assertEqual(colunas.COLUNAS_PADRAO["cancelar_nl_resultado"], "O")
        self.assertEqual(colunas.COL_CANCELAR_NL_RESULTADO, 15)
        self.assertEqual(colunas._detectar_colisoes(dict(colunas.COLUNAS_PADRAO)), {})

    def test_config_antigo_sem_a_chave_usa_o_padrao(self):
        antigo = {k: v for k, v in colunas.COLUNAS_PADRAO.items() if k != "cancelar_nl_resultado"}
        colunas.aplicar_colunas(antigo)
        self.assertEqual(colunas.COL_CANCELAR_NL_RESULTADO, 15)

    def test_resultado_e_um_campo_avancado_com_nome_curto(self):
        chaves = [c for c, _r, _p in colunas.CAMPOS_COLUNAS_AVANCADAS]
        self.assertIn("cancelar_nl_resultado", chaves)
        self.assertIn("cancelar_nl_resultado", colunas.NOMES_CURTOS_COLUNAS)

    def test_a_automacao_le_e_grava_nas_colunas_configuradas(self):
        personalizado = dict(colunas.COLUNAS_PADRAO, nota_empenho="B", valor="C", ce="D", nl="E",
                             pp="F", ob="G", cpf="H", banco="I", agencia="J", conta="K",
                             raspar_pp_observacao="L", raspar_conta_resultado="L",
                             raspar_conta_conferencia="M", cancelar_nl_resultado="Q")
        colunas.aplicar_colunas(personalizado)
        self.assertEqual(colunas.COL_CANCELAR_NL_RESULTADO, 17)
        planilha = lm.PlanilhaVirtual()
        sigef = SigefFalso()
        linha = lm._montar_linha(novo_item())
        self.assertEqual(linha[colunas.COL_NL_CE], "2027CE000111")      # coluna D
        self.assertEqual(linha[colunas.COL_PP_NL], "2027NL131514")      # coluna E
        self.assertEqual(linha[colunas.COL_CE_VALOR], "5000,00")        # coluna C
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            retorno = modulo.cancelar_nl([linha], dict(CONFIG), planilha)
        self.assertEqual(retorno, 1)
        self.assertEqual(planilha.valor(1, 17), "NL 2027NL131514 cancelada (motivo 0014)")
        self.assertEqual(preenchimentos(sigef, "#txtDespesaCertificadaNumero_SIGEFPesquisa"), ["111"])

    def test_intervalo_de_leitura_cobre_as_colunas_que_o_cancelamento_le(self):
        colunas.aplicar_colunas(dict(colunas.COLUNAS_PADRAO, nl="P"))
        self.assertGreaterEqual(colunas.COL_ULTIMA_LEITURA, colunas.COL_PP_NL + 1)


class TesteSemPlanilha(_SemEsperaDePagina, TesteIsolado):
    def test_padroniza_ce_e_nl(self):
        self.assertEqual(lm.padronizar_ce("2027 CE 111"), ("2027CE000111", "2027CE000111"))
        self.assertEqual(lm.padronizar_ce("111"), ("000111", "000111"))
        self.assertEqual(lm.padronizar_nl("nl131514"), ("131514", "131514"))
        self.assertEqual(lm.padronizar_nl("2026NL131514"), ("2026NL131514", "2026NL131514"))

    def test_erros_em_portugues_simples(self):
        for funcao, texto in ((lm.padronizar_ce, ""), (lm.padronizar_ce, "abc"), (lm.padronizar_nl, "0"),
                              (lm.padronizar_nl, "1234567"), (lm.padronizar_ce, "2027NL000111")):
            with self.assertRaises(ValueError, msg=texto):
                funcao(texto)

    def test_ce_nao_aceita_numero_de_nl_e_vice_versa(self):
        with self.assertRaises(ValueError):
            lm.padronizar_nl("2027CE000111")

    def test_montar_item_confere_os_tres_campos(self):
        item, erros = lm.montar_item_cancelamento({"ce": "", "nl": "x", "valor": "0"})
        self.assertIsNone(item)
        self.assertEqual(sorted(erros), ["ce", "nl", "valor"])
        item, erros = lm.montar_item_cancelamento(ITEM_TEXTOS)
        self.assertEqual(erros, {})
        self.assertEqual((item["ce"], item["nl"], item["valor"]), ("2027CE000111", "2027NL131514", "5000,00"))
        self.assertEqual(item["exibicao"]["valor"], "R$ 5.000,00")

    def test_linha_montada_usa_as_colunas_configuradas(self):
        linha = lm._montar_linha(novo_item())     # despacha para o cancelamento
        self.assertEqual(linha[colunas.COL_NL_CE], "2027CE000111")
        self.assertEqual(linha[colunas.COL_PP_NL], "2027NL131514")
        self.assertEqual(linha[colunas.COL_CE_VALOR], "5000,00")
        self.assertEqual(linha[colunas.COL_CE_CPF], "")     # nada de CPF/banco no cancelamento

    def test_cadeia_normal_nao_foi_afetada(self):
        item, _ = lm.montar_item(dict(cpf="529.982.247-25", ne="2027NE1234", banco="001",
                                      agencia="1178-9", conta="74.508-1", valor="1.400,50"))
        linha = lm._montar_linha(item)
        self.assertEqual(linha[colunas.COL_CE_CPF], "52998224725")
        self.assertEqual(lm.ETAPAS, ["CE", "NL", "PP", "OB"])

    def test_config_do_cancelamento_nao_altera_a_original(self):
        original = dict(CONFIG, cancelar_nl_motivo="0014")
        copia = lm.config_para_cancelamento(
            original, {"mes_referencia": "06/2026", "processo": "0029.1/2026-1"}, "0018", "Obs {mes}",
        )
        self.assertEqual(copia["cancelar_nl_motivo"], "0018")
        self.assertEqual(copia["cancelar_nl_observacao"], "Obs {mes}")
        self.assertEqual(copia["mes_referencia"], "06/2026")
        self.assertEqual(original["cancelar_nl_motivo"], "0014")
        self.assertEqual(original["mes_referencia"], "12/2026")

    def test_executar_cancelamento_com_a_automacao_de_verdade(self):
        sigef = SigefFalso()
        config = lm.config_para_cancelamento(
            dict(CONFIG), {"mes_referencia": "06/2027", "processo": "0029.1/2027-1"}, "0018", "Obs {mes}",
        )
        item = novo_item()
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            lm.executar_cancelamento(item, 3, config)
        self.assertEqual(item["situacao"], "cancelada")
        self.assertEqual(item["resultado"], "NL 2027NL131514 cancelada (motivo 0018)")
        self.assertEqual(sigef.motivo_cancelamento_escolhido, "0018")
        self.assertEqual(preenchimentos(sigef, "#txtObservacao"), ["Obs 06/2027"])

    def test_executar_cancelamento_que_o_sigef_nao_aceita(self):
        sigef = SigefFalso(recusa_cancelamento="Liquidação já possui PP.")
        item = novo_item()
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
            lm.executar_cancelamento(item, 1, dict(CONFIG))
        self.assertEqual(item["situacao"], "parou")
        self.assertIn("Liquidação já possui PP.", item["motivo"])

    def test_executar_cancelamento_com_nl_errada_nao_cancela(self):
        sigef = SigefFalso()
        item = novo_item(nl="2027NL999999")
        with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)), \
                mock.patch.object(modulo, "TIMEOUT_GRADE_DOCUMENTOS_CANCELAR", 300):
            lm.executar_cancelamento(item, 1, dict(CONFIG))
        self.assertEqual(item["situacao"], "parou")
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_simulacao_sem_planilha(self):
        sigef = SigefFalso()
        item = novo_item()
        execucao.iniciar_execucao(simulacao=True)
        try:
            with mock.patch.object(modulo, "sync_playwright", sync_playwright_falso(sigef)):
                lm.executar_cancelamento(item, 1, dict(CONFIG))
        finally:
            execucao.finalizar_execucao()
        self.assertEqual(item["situacao"], "simulado")
        self.assertNotIn("#btnIncluir", sigef.cliques())

    def test_executar_cancelamento_com_funcao_de_mentira(self):
        chamadas = []

        def falsa(dados, config, ws):
            chamadas.append((dados[0][colunas.COL_NL_CE], dados[0][colunas.COL_PP_NL], config["linha_inicial"]))
            ws.Cells(config["linha_inicial"], colunas.COL_CANCELAR_NL_RESULTADO).Value = "NL 2027NL131514 cancelada (motivo 0014)"
            return 1

        item = novo_item()
        lm.executar_cancelamento(item, 5, dict(CONFIG), funcao=falsa)
        self.assertEqual(chamadas, [("2027CE000111", "2027NL131514", 5)])
        self.assertEqual(item["situacao"], "cancelada")

    def test_funcao_que_nao_grava_nada_e_falha(self):
        item = novo_item()
        lm.executar_cancelamento(item, 1, dict(CONFIG), funcao=lambda dados, config, ws: 0)
        self.assertEqual(item["situacao"], "parou")
        self.assertTrue(item["motivo"])

# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
"""Testes da conferência antes de rodar (amigo/confirmacao.py) e das
preferências de acessibilidade (amigo/acessibilidade.py). Sem Tkinter."""
import unittest

from amigo import acessibilidade as ac
from amigo import confirmacao as cf
from amigo.automacoes import PROGRAMAS

CONFIG = {
    "data": "24112026",
    "processo": "0029.054126202623",
    "mes_referencia": "10/2026",
    "observacao_ce": "Gratificação PROAR Processo: {processo}",
    "observacao_ob": "Pagamento {mes} Processo: {processo}",
    "pp_oc_motivo": "0004",
    "pp_oc_justificativa": "Autorizado conforme o {processo}",
    "pp_oc_natureza_rendimento": "14002",
    "cancelar_nl_motivo": "0016",
    "cancelar_nl_observacao": "Correção {mes}",
    "numero_documento": "PROAR FUNDAMENTAL",
    "caminho_planilha": "C:\\Pasta\\planilha.xlsx",
    "aba_planilha": "VILHENA",
    "linha_inicial": 112,
}


def _rotulos(lista):
    return [rotulo.split("  ", 1)[-1] for rotulo, _valor in lista]


class TestDadosDaAutomacao(unittest.TestCase):
    def test_ce_mostra_parametros_e_observacao_final(self):
        campos, textos = cf.dados_da_automacao(cf.CE, CONFIG)
        self.assertEqual(_rotulos(campos), ["Data", "Processo", "Mês referência", "Número Documento", "Ano do SIGEF"])
        self.assertIn(("📅  Data", "24/11/2026"), campos)
        self.assertEqual(textos, [("📝  Observação da CE", "Gratificação PROAR Processo: 0029.054126202623")])

    def test_pp_ordem_cronologica_mostra_motivo_natureza_e_justificativa(self):
        campos, textos = cf.dados_da_automacao(cf.PP_ORDEM_CRONOLOGICA, CONFIG)
        nomes = _rotulos(campos)
        for esperado in ("Data", "Processo", "Mês referência", "Motivo da quebra", "Natureza do rendimento"):
            self.assertIn(esperado, nomes)
        valores = dict(campos)
        self.assertTrue(valores["⚖  Motivo da quebra"].startswith("0004 - "))
        self.assertTrue(valores["🏷  Natureza do rendimento"].startswith("14002 - "))
        self.assertEqual(textos, [("📝  Justificativa", "Autorizado conforme o 0029.054126202623")])

    def test_ob_e_cancelar_nl(self):
        _c, textos = cf.dados_da_automacao(cf.GERAR_OB, CONFIG)
        self.assertEqual(textos[0][1], "Pagamento 10/2026 Processo: 0029.054126202623")
        campos, textos = cf.dados_da_automacao(cf.CANCELAR_NL, CONFIG)
        self.assertTrue(dict(campos)["🚫  Motivo do cancelamento"].startswith("0016"))
        self.assertEqual(textos[0][1], "Correção 10/2026")

    def test_automacoes_sem_parametros_so_perguntam_continuar(self):
        for numero in (cf.RASPAR_CE, cf.RASPAR_NL, cf.RASPAR_PP, cf.RASPAR_CONTAS,
                       cf.RASPAR_OB, cf.CONFIRMAR_OB, cf.CANCELAR_CE):
            self.assertEqual(cf.dados_da_automacao(numero, CONFIG), ([], []), numero)

    def test_toda_automacao_tem_conferencia(self):
        for numero in PROGRAMAS:
            campos, textos = cf.dados_da_automacao(numero, CONFIG)  # nunca dá erro
            self.assertIsInstance(campos, list)
            self.assertIsInstance(textos, list)

    def test_campo_vazio_aparece_como_nao_preenchido(self):
        campos, textos = cf.dados_da_automacao(cf.PP_ORDEM_CRONOLOGICA, {"data": "24112026"})
        vazios = cf.campos_vazios(campos, textos)
        self.assertIn("Motivo da quebra", vazios)
        self.assertIn("Justificativa", vazios)

    def test_resumo_da_planilha(self):
        texto = cf.resumo_planilha(CONFIG, 30)
        self.assertIn("planilha.xlsx", texto)
        self.assertIn("30 linha(s) a partir da linha 112", texto)
        self.assertIn("só 2 linha(s)", cf.resumo_planilha(CONFIG, 30, linhas_alvo={5, 6}))

    def test_modo_sem_planilha(self):
        campos, textos = cf.dados_lancamento_manual(CONFIG)
        self.assertEqual(len(textos), 2)
        campos, textos = cf.dados_cancelar_nl_manual(CONFIG, {"ce": "2026CE1", "nl": "2026NL2", "valor": "R$ 1,00"})
        self.assertIn(("🧾  NL a cancelar", "2026NL2"), campos)


class TestTerminal(unittest.TestCase):
    def _rodar(self, numero, respostas):
        fila = list(respostas)
        perguntas = []

        def entrada(pergunta):
            perguntas.append(pergunta)
            return fila.pop(0)
        ok = cf.conferir_no_terminal(numero, "X", CONFIG, 3, entrada=entrada, saida=lambda *_a: None)
        return ok, perguntas

    def test_duas_perguntas_quando_tem_dados(self):
        ok, perguntas = self._rodar(cf.CE, ["s", "s"])
        self.assertTrue(ok)
        self.assertEqual(len(perguntas), 2)

    def test_corrigir_para_tudo(self):
        self.assertFalse(self._rodar(cf.CE, ["n"])[0])
        self.assertFalse(self._rodar(cf.CE, ["s", "n"])[0])

    def test_sem_dados_so_pergunta_continuar(self):
        ok, perguntas = self._rodar(cf.RASPAR_CE, ["s"])
        self.assertTrue(ok)
        self.assertEqual(len(perguntas), 1)


class TestAcessibilidade(unittest.TestCase):
    def test_preferencias_padrao_e_invalidas(self):
        self.assertEqual(ac.preferencias({}), ac.PADRAO)
        prefs = ac.preferencias({"acessibilidade": {"tamanho_texto": "999", "alto_contraste": 1}})
        self.assertEqual(prefs["tamanho_texto"], 100)
        self.assertTrue(prefs["alto_contraste"])

    def test_escala_de_fonte(self):
        self.assertEqual(ac.escalar_fonte(("Segoe UI", 12, "bold"), 1.3), ("Segoe UI", 16, "bold"))
        self.assertEqual(ac.escalar_fonte(("Segoe UI", 12), 1.0), ("Segoe UI", 12))

    def test_contraste_minimo_dos_textos(self):
        alto = ac.PALETA_ALTO_CONTRASTE
        for cor in ("COR_TEXTO", "COR_TEXTO_SECUNDARIO", "COR_TEXTO_APAGADO", "COR_AZUL_CLARO",
                    "COR_VERDE", "COR_VERMELHO", "COR_AMARELO"):
            self.assertGreaterEqual(ac.contraste(alto[cor], alto["COR_CARTAO"]), 7.0, cor)
        normal = ac.AJUSTES_CONTRASTE_TEMA_NORMAL["COR_TEXTO_APAGADO"]
        self.assertGreaterEqual(ac.contraste(normal, "#161d26"), 4.5)


if __name__ == "__main__":
    unittest.main()

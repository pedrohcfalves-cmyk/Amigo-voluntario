"""
`selecionar_combo_com_conferencia`: a espera DEPOIS da seleção depende do
`onchange` do combo (nenhuma / recarga real / espera completa), o prazo é
total entre as tentativas e o cronômetro registra as etapas.
"""
import time
import unittest
from unittest import mock

from amigo import cronometro, navegador


class PaginaFalsa:
    def __init__(self):
        self.marca = False
        self.recarregar = False  # a próxima seleção recarrega a página
        self.perde_valor = 0     # quantas recargas apagam o valor do combo

    def evaluate(self, script, *_a):
        if "__amigoMarca = true" in script:
            self.marca = True
            return None
        if "__amigoMarca" in script:
            return not self.marca
        return True

    def wait_for_load_state(self, *_a, **_k):
        return None

    def is_closed(self):
        return False


class ComboFalso:
    def __init__(self, pagina, onchange=""):
        self.pagina = pagina
        self.onchange = onchange
        self.valor = ""
        self.selecoes = 0

    @property
    def first(self):
        return self

    def locator(self, _seletor):
        return self

    def wait_for(self, **_k):
        return None

    def evaluate(self, script, *_a, **_k):
        assert "onchange" in script
        if "temOpcao" in script:
            return {"visivel": True, "temOpcao": True, "valor": self.valor, "onchange": self.onchange}
        return self.onchange

    def input_value(self):
        return self.valor

    def select_option(self, value=None, **_k):
        self.selecoes += 1
        self.valor = value
        if "__doPostBack" in self.onchange:
            self.pagina.marca = False  # página nova: nasce sem a marca
            if self.pagina.perde_valor:
                self.pagina.perde_valor -= 1
                self.valor = ""


class TesteSelecionarCombo(unittest.TestCase):
    def setUp(self):
        cronometro.zerar()
        self.ociosas = []
        self.calmas = []
        for nome, lista in (("aguardar_pagina_ociosa", self.ociosas), ("_aguardar_calma", self.calmas)):
            patcher = mock.patch.object(navegador, nome, lambda *_a, _l=lista, **_k: _l.append(1) or True)
            patcher.start()
            self.addCleanup(patcher.stop)
        self.pagina = PaginaFalsa()

    def test_sem_onchange_nao_espera_depois_de_selecionar(self):
        combo = ComboFalso(self.pagina)
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(len(self.calmas), 1)  # só a espera ANTES (sem networkidle)
        self.assertEqual(self.ociosas, [])

    def test_com_postback_espera_a_recarga_real(self):
        combo = ComboFalso(self.pagina, "javascript:setTimeout('__doPostBack(\\'cbo\\',\\'\\')', 0)")
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(len(self.calmas), 2)  # antes E parada depois da recarga
        self.assertEqual(self.ociosas, [])

    def test_onchange_desconhecido_mantem_a_espera_completa(self):
        combo = ComboFalso(self.pagina, "ValidarTipo(this);")
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(len(self.calmas), 1)   # antes
        self.assertEqual(len(self.ociosas), 1)  # depois: a espera completa, como era

    def test_recarga_que_apaga_o_valor_faz_selecionar_de_novo(self):
        self.pagina.perde_valor = 1
        combo = ComboFalso(self.pagina, "__doPostBack('cbo','')")
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(combo.selecoes, 2)

    def test_ja_selecionado_nao_seleciona_de_novo(self):
        combo = ComboFalso(self.pagina)
        combo.valor = "2"
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(combo.selecoes, 0)

    def test_prazo_e_total_entre_as_tentativas(self):
        self.pagina.perde_valor = 99
        combo = ComboFalso(self.pagina, "__doPostBack('cbo','')")
        inicio = time.monotonic()
        with mock.patch.object(navegador, "_aguardar_recarga", lambda *_a: time.sleep(0.3) or True):
            ok = navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2", tentativas=10, timeout=500)
        self.assertFalse(ok)
        self.assertLess(time.monotonic() - inicio, 2.0)  # 10 tentativas x 0,5s seriam 5s+
        self.assertLess(combo.selecoes, 10)

    def test_le_o_estado_do_combo_numa_ida_so(self):
        combo = ComboFalso(self.pagina)
        scripts = []
        original = combo.evaluate
        combo.evaluate = lambda script, *a, **k: scripts.append(script) or original(script, *a, **k)
        self.assertTrue(navegador.selecionar_combo_com_conferencia(self.pagina, combo, "2"))
        self.assertEqual(len(scripts), 1)

    def test_cronometro_registra_a_selecao(self):
        navegador.selecionar_combo_com_conferencia(self.pagina, ComboFalso(self.pagina), "2")
        self.assertTrue(any(l.startswith("combo: selecionar e conferir: ") for l in cronometro.resumo()))


class TesteNetworkidle(unittest.TestCase):
    def test_separa_rede_parada_de_teto_esgotado(self):
        cronometro.zerar()

        class Pagina:
            def __init__(self, ociosa):
                self.ociosa = ociosa
            def wait_for_load_state(self, estado, timeout=None):
                if estado == "networkidle":
                    self.timeout_usado = timeout
                    if not self.ociosa:
                        raise TimeoutError("rede nunca parou")

        lenta = Pagina(False)
        navegador.aguardar_pagina_estavel(Pagina(True))
        navegador.aguardar_pagina_estavel(lenta)
        etapas = " | ".join(cronometro.resumo())
        self.assertIn("networkidle (rede parou)", etapas)
        self.assertIn("networkidle (esgotou o teto)", etapas)
        self.assertIn("networkidle em test_navegador_combo.py:", etapas)  # e o ponto do código
        self.assertEqual(lenta.timeout_usado, 2000)


if __name__ == "__main__":
    unittest.main()

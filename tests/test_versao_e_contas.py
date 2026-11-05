"""Versão do programa x README e normalização de banco/agência/conta."""
import os
import re
import unittest
import unittest.mock

from amigo import __version__
from amigo.utils import normalizar_chave_bancaria

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class TesteVersao(unittest.TestCase):
    def test_readme_mostra_a_mesma_versao_do_programa(self):
        with open(os.path.join(RAIZ, "README.md"), encoding="utf-8") as arquivo:
            titulo = arquivo.readline()
        versao = re.search(r"versão\s+([\d.]+)", titulo)
        self.assertIsNotNone(versao, f"README sem versão no título: {titulo!r}")
        self.assertEqual(versao.group(1), __version__)


class TesteChaveBancaria(unittest.TestCase):
    def test_conta_com_mascara_de_milhar_nao_perde_os_zeros(self):
        self.assertEqual(normalizar_chave_bancaria("12.000"), "12000")
        self.assertEqual(normalizar_chave_bancaria("1.000-0"), "10000")

    def test_float_do_excel_perde_so_o_ponto_zero(self):
        self.assertEqual(normalizar_chave_bancaria(74508.0), "74508")
        self.assertEqual(normalizar_chave_bancaria("74508.0"), "74508")

    def test_formatos_de_sempre(self):
        self.assertEqual(normalizar_chave_bancaria("0000745081"), "745081")
        self.assertEqual(normalizar_chave_bancaria("74.508-1"), "745081")
        self.assertEqual(normalizar_chave_bancaria("01401-x"), "1401X")
        self.assertEqual(normalizar_chave_bancaria(None), "")


if __name__ == "__main__":
    unittest.main()


class TesteTelaLimpa(unittest.TestCase):
    def setUp(self):
        from amigo import navegador
        self.nav = navegador
        self.resultados = []
        self.chamadas = 0

        def limpar_falso(_page, _timeout=None):
            self.chamadas += 1
            return self.resultados.pop(0)
        patcher = unittest.mock.patch.object(navegador, "_limpar_formulario", limpar_falso)
        patcher.start()
        self.addCleanup(patcher.stop)
        navegador.marcar_tela_limpa()
        self.addCleanup(navegador.marcar_tela_limpa)

    def test_sem_falha_pendente_nao_limpa_de_novo(self):
        self.resultados = [True]
        self.assertTrue(self.nav.limpar_formulario(None))
        self.assertTrue(self.nav.garantir_tela_limpa(None))
        self.assertEqual(self.chamadas, 1)

    def test_falha_e_refeita_no_comeco_da_linha(self):
        self.resultados = [False, True]
        self.assertFalse(self.nav.limpar_formulario(None))
        self.assertTrue(self.nav.garantir_tela_limpa(None))
        self.assertTrue(self.nav.garantir_tela_limpa(None))  # já limpa: não tenta de novo
        self.assertEqual(self.chamadas, 2)

    def test_falha_repetida_manda_parar(self):
        self.resultados = [False, False]
        self.nav.limpar_formulario(None)
        self.assertFalse(self.nav.garantir_tela_limpa(None))

    def test_tela_reaberta_conta_como_limpa(self):
        self.resultados = [False]
        self.nav.limpar_formulario(None)
        self.nav.marcar_tela_limpa()
        self.assertTrue(self.nav.garantir_tela_limpa(None))



class TesteAbrirUrlComRedeInstavel(unittest.TestCase):
    def pagina(self, falhas, erro="net::ERR_NAME_NOT_RESOLVED at http://sigef"):
        class Pagina:
            def __init__(self):
                self.tentativas = 0
            def goto(self, _url):
                self.tentativas += 1
                if self.tentativas <= falhas:
                    raise Exception(erro)
        return Pagina()

    def test_falha_de_rede_passageira_tenta_de_novo(self):
        from amigo.navegador import _abrir_url
        pagina = self.pagina(falhas=2)
        _abrir_url(pagina, "http://sigef", pausa=0)
        self.assertEqual(pagina.tentativas, 3)

    def test_rede_fora_de_vez_desiste_na_3a(self):
        from amigo.navegador import _abrir_url
        pagina = self.pagina(falhas=9)
        with self.assertRaises(Exception):
            _abrir_url(pagina, "http://sigef", pausa=0)
        self.assertEqual(pagina.tentativas, 3)

    def test_outro_erro_nao_repete(self):
        from amigo.navegador import _abrir_url
        pagina = self.pagina(falhas=1, erro="Timeout 30000ms exceeded")
        with self.assertRaises(Exception):
            _abrir_url(pagina, "http://sigef", pausa=0)
        self.assertEqual(pagina.tentativas, 1)


class TesteExcelEmOutraThread(unittest.TestCase):
    def test_inicia_o_com_antes_de_procurar_o_excel(self):
        from amigo import excel
        ordem = []
        com = unittest.mock.Mock(CoInitialize=lambda: ordem.append("CoInitialize"))
        win = unittest.mock.Mock(GetActiveObject=lambda _n: ordem.append("GetActiveObject") or "excel")
        with unittest.mock.patch.object(excel, "pythoncom", com), unittest.mock.patch.object(excel, "win32", win):
            self.assertEqual(excel._obter_excel_em_execucao(), "excel")
        self.assertEqual(ordem, ["CoInitialize", "GetActiveObject"])


class TesteDicas(unittest.TestCase):
    def test_mensagens_de_hoje_ganham_o_que_fazer(self):
        from amigo.execucao import causa_para_usuario
        casos = {
            "NÃO CANCELADA: Não é possível confirmar a operação sem pesquisar previamente.": "Cancelar NL",
            "CONFIRA NO SIGEF: sem número da CE após Incluir (CPF 1)": "CE em dobro",
            "net::ERR_NAME_NOT_RESOLVED at http://sigef": "rede ou VPN",
        }
        for motivo, trecho in casos.items():
            self.assertIn(trecho, causa_para_usuario(motivo), motivo)

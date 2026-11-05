# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Versão 7.1:
  - a planilha é RELIDA do Excel a cada automação (a NL enxerga a CE que a
    etapa anterior acabou de gravar, sem "Conectar planilha" de novo) e
    reconecta sozinha se a conexão caiu ou a escolha mudou;
  - lista de planilhas abertas no Excel e das abas de cada uma (Parâmetros);
  - botão "Abrir Chrome (SIGEF)": Chrome em modo debug no portal do SIGEF.

O Excel e o Chrome são imitados por objetos de mentira.
"""
import re
from types import SimpleNamespace
from unittest import mock

from amigo import colunas, excel, navegador
from amigo.constantes import PORTA_DEPURACAO_CHROME, URL_PORTAL_SIGEF

from tests.apoio import TesteIsolado

ARQUIVO = "C:\\Planilhas\\SETEMBRO.xlsx"


# ---- Excel de mentira -------------------------------------------------------
class _Fim:
    def __init__(self, linha):
        self.Row = linha


class _Celula:
    def __init__(self, aba, linha, coluna):
        self.aba, self.linha, self.coluna = aba, linha, coluna

    @property
    def Value(self):
        try:
            valor = self.aba.linhas[self.linha - 1][self.coluna - 1]
        except IndexError:
            return None
        return valor if valor != "" else None

    def End(self, _direcao):
        # Última linha preenchida da coluna A.
        ultima = max((i + 1 for i, linha in enumerate(self.aba.linhas) if linha and linha[0] != ""), default=1)
        return _Fim(ultima)


class _Pasta:
    def __init__(self, caminho, abas=()):
        self.FullName = caminho
        self.Name = caminho.split("\\")[-1]
        self.Path = caminho.rsplit("\\", 1)[0]
        self.Worksheets = list(abas)
        self.Windows = lambda _i: SimpleNamespace(Visible=True)

    def __call__(self, *_a):  # pasta.Worksheets(1) é método no COM real
        raise AssertionError("não deve ser chamado")


class AbaFalsa:
    """Imita o pedaço do COM do Excel que `amigo.excel` usa para LER."""

    def __init__(self, linhas, nome="Planilha4", caminho=ARQUIVO):
        self.linhas = linhas
        self.Name = nome
        self.Visible = -1
        self.Rows = SimpleNamespace(Count=1048576)
        self.Parent = SimpleNamespace(FullName=caminho, Name=caminho.split("\\")[-1])
        self.Parent.Worksheets = lambda indice: self  # Worksheets(1)

    def Cells(self, linha, coluna):
        return _Celula(self, linha, coluna)

    def Range(self, endereco):
        _, linha_a, coluna_b, linha_b = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", endereco).groups()
        total_colunas = colunas.COL_ULTIMA_LEITURA
        faixa = self.linhas[int(linha_a) - 1:int(linha_b)]
        valores = tuple(
            tuple((linha[c] if c < len(linha) and linha[c] != "" else None) for c in range(total_colunas))
            for linha in faixa
        )
        return SimpleNamespace(Value=valores)


def nova_planilha():
    #       A    B   C   D   E   F   G   H   I   J  K
    return [
        ["cab"] + [""] * 10,
        ["x", "52998224725", "", "2027NE1", "1", "1178", "745", "100", "", "", ""],
        ["y", "52998224726", "", "2027NE2", "1", "1178", "746", "200", "", "", ""],
    ]


CONFIG = {"caminho_planilha": ARQUIVO, "aba_planilha": "Planilha4", "linha_inicial": 2}
COL_CE = 8  # coluna I (índice base 0)


class TesteRecarregarDados(TesteIsolado):
    def test_le_o_que_esta_agora_no_excel(self):
        aba = AbaFalsa(nova_planilha())
        _ws, dados = excel.recarregar_dados(aba, CONFIG)
        self.assertEqual(len(dados), 2)
        self.assertEqual(dados[0][COL_CE], "")

        # A automação anterior gravou as CEs no Excel...
        aba.linhas[1][COL_CE] = "2027CE000111"
        aba.linhas[2][COL_CE] = "2027CE000222"

        # ...e a próxima já enxerga, sem "Conectar planilha" de novo.
        ws, dados = excel.recarregar_dados(aba, CONFIG)
        self.assertIs(ws, aba)
        self.assertEqual([linha[COL_CE] for linha in dados], ["2027CE000111", "2027CE000222"])

    def test_linhas_novas_e_linha_inicial_atual(self):
        aba = AbaFalsa(nova_planilha())
        aba.linhas.append(["z", "529", "", "2027NE3", "1", "1178", "747", "300", "", "", ""])
        _ws, dados = excel.recarregar_dados(aba, dict(CONFIG, linha_inicial=3))
        self.assertEqual(len(dados), 2)  # linhas 3 e 4

    def test_reconecta_quando_a_conexao_caiu(self):
        morta = AbaFalsa(nova_planilha())
        del morta.Name  # o objeto COM morreu (Excel fechado): acessar o nome falha
        viva = AbaFalsa(nova_planilha())
        with mock.patch.object(excel, "conectar_planilha", return_value=viva) as conectar:
            ws, dados = excel.recarregar_dados(morta, CONFIG)
        conectar.assert_called_once()
        self.assertIs(ws, viva)
        self.assertEqual(len(dados), 2)

    def test_reconecta_quando_a_planilha_ou_a_aba_escolhida_mudou(self):
        aba = AbaFalsa(nova_planilha())
        outra = AbaFalsa(nova_planilha()[:2], nome="Meupc", caminho="C:\\Planilhas\\OUTUBRO.xlsx")
        with mock.patch.object(excel, "conectar_planilha", return_value=outra) as conectar:
            ws, dados = excel.recarregar_dados(aba, dict(CONFIG, caminho_planilha="C:\\Planilhas\\OUTUBRO.xlsx"))
            self.assertIs(ws, outra)
            self.assertEqual(len(dados), 1)
            excel.recarregar_dados(aba, dict(CONFIG, aba_planilha="Meupc"))
        self.assertEqual(conectar.call_count, 2)

    def test_sem_aba_nos_parametros_vale_a_primeira_aba(self):
        aba = AbaFalsa(nova_planilha())
        self.assertTrue(excel.planilha_conectada_confere(aba, dict(CONFIG, aba_planilha="")))
        self.assertTrue(excel.planilha_conectada_confere(aba, dict(CONFIG, aba_planilha="planilha4")))  # sem maiúsculas
        self.assertFalse(excel.planilha_conectada_confere(None, CONFIG))

    def test_sem_conexao_possivel_devolve_none(self):
        with mock.patch.object(excel, "conectar_planilha", return_value=None):
            self.assertEqual(excel.recarregar_dados(None, CONFIG), (None, []))


class TesteListarPlanilhas(TesteIsolado):
    def _excel(self, *pastas):
        return SimpleNamespace(Workbooks=list(pastas), Visible=True)

    def test_lista_so_planilhas_salvas_e_visiveis(self):
        aberta = _Pasta(ARQUIVO)
        sem_arquivo = _Pasta("Pasta1")
        sem_arquivo.Path = ""
        oculta = _Pasta("C:\\x\\PERSONAL.XLSB")
        oculta.Windows = lambda _i: SimpleNamespace(Visible=False)
        with mock.patch.object(excel, "_obter_excel_em_execucao", return_value=self._excel(aberta, sem_arquivo, oculta)):
            self.assertEqual(
                excel.listar_planilhas_abertas(), [{"nome": "SETEMBRO.xlsx", "caminho": ARQUIVO}]
            )

    def test_sem_excel_aberto_lista_vazia(self):
        with mock.patch.object(excel, "_obter_excel_em_execucao", return_value=None):
            self.assertEqual(excel.listar_planilhas_abertas(), [])

    def test_abas_visiveis_da_planilha_aberta(self):
        abas = [AbaFalsa([], nome="Table 1"), AbaFalsa([], nome="Meupc"), AbaFalsa([], nome="Escondida")]
        abas[2].Visible = 0
        pasta = _Pasta(ARQUIVO, abas)
        with mock.patch.object(excel, "win32", object()), \
                mock.patch.object(excel, "_obter_excel_em_execucao", return_value=self._excel(pasta)):
            self.assertEqual(excel.listar_abas(ARQUIVO), ["Table 1", "Meupc"])
            self.assertEqual(excel.listar_abas("C:\\Planilhas\\OUTRA.xlsx"), [])  # fechada: só abre se pedido


# ---- Chrome de mentira ------------------------------------------------------
class TesteChromeDepuracao(TesteIsolado):
    def test_abre_o_chrome_em_modo_debug_no_portal_do_sigef(self):
        ativo = iter([False, False, True])  # não estava aberto; responde depois de abrir
        with mock.patch.object(navegador, "localizar_chrome", return_value="C:\\chrome.exe"), \
                mock.patch.object(navegador, "pasta_perfil_chrome_depuracao", return_value="C:\\perfil"), \
                mock.patch.object(navegador.os, "makedirs"), \
                mock.patch.object(navegador, "chrome_depuracao_ativo", side_effect=lambda *a, **k: next(ativo)), \
                mock.patch.object(navegador.time, "sleep"), \
                mock.patch.object(navegador.subprocess, "Popen") as popen:
            deu_certo, mensagem = navegador.abrir_chrome_depuracao()

        self.assertTrue(deu_certo, mensagem)
        argumentos = popen.call_args[0][0]
        self.assertEqual(argumentos[0], "C:\\chrome.exe")
        self.assertIn(f"--remote-debugging-port={PORTA_DEPURACAO_CHROME}", argumentos)
        self.assertIn("--user-data-dir=C:\\perfil", argumentos)
        self.assertEqual(argumentos[-1], URL_PORTAL_SIGEF)
        self.assertEqual(URL_PORTAL_SIGEF, "http://sigef.sefin.ro.gov.br/sigef/SIGEFPortal.html?p=1")

    def test_chrome_debug_ja_aberto_so_abre_aba_nova(self):
        with mock.patch.object(navegador, "chrome_depuracao_ativo", return_value=True), \
                mock.patch.object(navegador, "_abrir_aba_no_chrome_ativo", return_value=True) as aba, \
                mock.patch.object(navegador.subprocess, "Popen") as popen:
            deu_certo, mensagem = navegador.abrir_chrome_depuracao()
        self.assertTrue(deu_certo)
        self.assertIn("já estava aberto", mensagem)
        aba.assert_called_once_with(URL_PORTAL_SIGEF, PORTA_DEPURACAO_CHROME)
        popen.assert_not_called()  # nunca um segundo Chrome disputando a porta

    def test_sem_chrome_instalado(self):
        with mock.patch.object(navegador, "chrome_depuracao_ativo", return_value=False), \
                mock.patch.object(navegador, "localizar_chrome", return_value=None), \
                mock.patch.object(navegador.subprocess, "Popen") as popen:
            deu_certo, mensagem = navegador.abrir_chrome_depuracao()
        self.assertFalse(deu_certo)
        self.assertIn("Chrome", mensagem)
        popen.assert_not_called()

    def test_chrome_que_nao_responde_em_modo_debug(self):
        with mock.patch.object(navegador, "chrome_depuracao_ativo", return_value=False), \
                mock.patch.object(navegador, "localizar_chrome", return_value="C:\\chrome.exe"), \
                mock.patch.object(navegador.os, "makedirs"), \
                mock.patch.object(navegador.time, "sleep"), \
                mock.patch.object(navegador.subprocess, "Popen"):
            deu_certo, mensagem = navegador.abrir_chrome_depuracao(espera_maxima=0)
        self.assertFalse(deu_certo)
        self.assertIn("não respondeu", mensagem)

    def test_erro_ao_iniciar_o_chrome_vira_mensagem(self):
        with mock.patch.object(navegador, "chrome_depuracao_ativo", return_value=False), \
                mock.patch.object(navegador, "localizar_chrome", return_value="C:\\chrome.exe"), \
                mock.patch.object(navegador.os, "makedirs"), \
                mock.patch.object(navegador.subprocess, "Popen", side_effect=OSError("acesso negado")):
            deu_certo, mensagem = navegador.abrir_chrome_depuracao()
        self.assertFalse(deu_certo)
        self.assertIn("acesso negado", mensagem)

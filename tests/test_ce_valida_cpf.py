# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""CE: a conta do CPF é conferida ANTES de abrir o SIGEF. Linha com CPF que
não confere fica anotada na coluna da CE e é pulada; as outras seguem."""
import importlib
from unittest import mock

from amigo import colunas, execucao
from amigo.lancamento_manual import PlanilhaVirtual, _montar_linha
from amigo.utils import cpf_valido
from tests.apoio import TesteIsolado
from tests.sigef_falso import SigefFalso, sync_playwright_falso
from tests.test_automacoes_sigef_falso import CONFIG, novo_item

modulo_ce = importlib.import_module("amigo.automacoes.ce")
CPF_ERRADO = "529.982.247-24"  # último dígito trocado


def linha(cpf=None, **documentos):
    item = novo_item(**documentos)
    if cpf is not None:
        item["cpf"] = cpf
    return _montar_linha(item)


class TesteContaDoCpf(TesteIsolado):
    def test_conta_do_cpf(self):
        self.assertTrue(cpf_valido("529.982.247-25"))
        self.assertTrue(cpf_valido("52998224725"))
        self.assertTrue(cpf_valido(52998224725.0))          # número vindo do Excel
        self.assertTrue(cpf_valido("01234567890"))
        self.assertTrue(cpf_valido("1234567890"))         # o Excel comeu o zero da frente
        self.assertFalse(cpf_valido(CPF_ERRADO))
        self.assertFalse(cpf_valido("111.111.111-11"))
        self.assertFalse(cpf_valido(""))


class TesteCEValidaCpf(TesteIsolado):
    def rodar(self, dados, simulacao=False):
        sigef, planilha = SigefFalso(), PlanilhaVirtual()
        with mock.patch.object(modulo_ce, "sync_playwright", sync_playwright_falso(sigef)):
            execucao.iniciar_execucao(simulacao=simulacao)
            try:
                retorno = modulo_ce.ce(dados, dict(CONFIG), planilha)
                falhas = dict(execucao.falhas())
            finally:
                execucao.finalizar_execucao()
        valores = [planilha.valor(1 + i, colunas.COL_CE_GERADA) for i in range(len(dados))]
        return retorno, valores, falhas, sigef

    def test_so_cpf_invalido_nem_abre_o_sigef(self):
        retorno, valores, falhas, sigef = self.rodar([linha(CPF_ERRADO)])
        self.assertEqual(retorno, 0)
        self.assertTrue(valores[0].startswith("CPF INVÁLIDO: 529.982.247-24"), valores[0])
        self.assertIn(1, falhas)
        self.assertEqual(sigef.urls_abertas, [])
        self.assertEqual(sigef.cliques(), [])

    def test_linha_invalida_e_pulada_e_as_outras_seguem(self):
        retorno, valores, falhas, sigef = self.rodar([linha(CPF_ERRADO), linha()])
        self.assertEqual(retorno, 1)
        self.assertTrue(valores[0].startswith("CPF INVÁLIDO"), valores[0])
        self.assertEqual(valores[1], "2027CE000111")
        self.assertEqual(list(falhas), [1])
        pesquisados = [a[2] for a in sigef.acoes if a[0] == "fill" and a[1] == "#txtNuCpf"]
        self.assertEqual(pesquisados, ["529.982.247-25"])  # o inválido nem foi pesquisado

    def test_simulacao_mostra_o_motivo(self):
        _r, valores, _f, _s = self.rodar([linha(CPF_ERRADO)], simulacao=True)
        self.assertTrue(valores[0].startswith("SIMULADO ✗ CPF INVÁLIDO"), valores[0])

    def test_linha_ja_feita_nao_e_mexida(self):
        dados = [linha(CPF_ERRADO)]
        dados[0][colunas.COL_CE_GERADA - 1] = "2027CE000999"
        retorno, valores, falhas, _s = self.rodar(dados)
        self.assertEqual(valores[0], "")  # nada gravado por cima
        self.assertEqual(falhas, {})

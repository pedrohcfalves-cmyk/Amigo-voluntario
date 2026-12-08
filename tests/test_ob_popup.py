# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Gerar OB: popup do "Adicionar" que o SIGEF carrega numa janela que já existia
(antes a automação ficava parada esperando uma "página nova") e popup que
fecha no próprio clique de Confirmar."""
import unittest
from contextlib import contextmanager

from amigo.automacoes import ob
from tests.apoio import TesteIsolado

URL = "http://sigef.sefin.ro.gov.br/SIGEF2026/FIN/"


class _Campo:
    def __init__(self, aba, seletor):
        self.aba, self.seletor = aba, seletor

    def wait_for(self, **_kw):
        pass

    def fill(self, valor):
        self.aba.acoes.append(("fill", self.seletor, valor))

    def click(self):
        self.aba.acoes.append(("click", self.seletor))
        if self.aba.ao_clicar:
            self.aba.ao_clicar(self.seletor)

    def count(self):
        return 0


class _Aba:
    def __init__(self, url):
        self.url, self.fechada, self.acoes, self.ao_clicar = url, False, [], None

    def locator(self, seletor):
        return _Campo(self, seletor)

    def is_closed(self):
        return self.fechada

    def close(self):
        self.fechada = True

    def wait_for_load_state(self, *_a, **_kw):
        pass

    def wait_for_event(self, *_a, **_kw):
        raise AssertionError("não devia esperar o 'close' de um popup já fechado")


class _ContextoSemPopupNovo:
    """O clique não gera página nova: o SIGEF reaproveita `janela`."""

    def __init__(self, principal, janela):
        self.pages = [principal, janela]
        self.janela = janela

    @contextmanager
    def expect_page(self, **_kw):
        yield None
        # A sobra foi fechada pela automação; o SIGEF "reabre" a pesquisa
        # nela (no navegador de verdade, a janela com nome fixo).
        self.janela.fechada = False
        raise ob.PlaywrightTimeoutError("Timeout esperando página nova")


class TesteOBPopup(TesteIsolado):
    def test_pesquisa_carregada_em_janela_ja_aberta_e_usada(self):
        principal, sobra = _Aba(URL + "FINManterOrdemBancaria.aspx"), _Aba(URL + "Pesquisa.aspx")
        popup = ob._abrir_popup_pesquisa_ob(principal, _ContextoSemPopupNovo(principal, sobra))
        self.assertIs(popup, sobra)
        self.assertIn(("fill", "#txtUnidadeGestora", "160001"), sobra.acoes)
        self.assertIn(("click", "#btnPesquisar"), sobra.acoes)

    def test_sem_janela_nenhuma_da_erro_claro(self):
        principal = _Aba(URL + "FINManterOrdemBancaria.aspx")

        class _Contexto:
            pages = [principal]

            @contextmanager
            def expect_page(self, **_kw):
                yield None
                raise ob.PlaywrightTimeoutError("Timeout")

        with self.assertRaisesRegex(RuntimeError, "não abriu a janela de pesquisa"):
            ob._abrir_popup_pesquisa_ob(principal, _Contexto())

    def test_popup_que_fecha_no_clique_de_confirmar_nao_espera(self):
        popup = _Aba(URL + "Pesquisa.aspx")
        popup.ao_clicar = lambda seletor: popup.close() if seletor == "#btnConfirmar" else None
        ob._confirmar_lote_no_popup_ob(popup)  # wait_for_event faria o teste falhar
        self.assertTrue(popup.is_closed())


if __name__ == "__main__":
    unittest.main()

# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Escolha da aba do SIGEF ao iniciar uma automação: um popup esquecido por uma
execução interrompida (ex: "Justificar Quebra da Ordem Cronológica", cuja URL
cita a tela da PP na consulta) nunca pode ser tomado pela tela principal.
"""
import unittest

from amigo.constantes import MARCADOR_URL_PP, URL_PP_SIGEF
from amigo.navegador import _aba_esta_na_tela, localizar_ou_abrir_pagina_sigef

URL_PP = URL_PP_SIGEF.format(ano="2026")
PRINCIPAL = "http://sigef.sefin.ro.gov.br/SIGEF2026/FIN/FINPreparacaoPagamentoDespesaEmpenhada.aspx?CdTransacao=250"
JUSTIFICATIVA = (
    "http://sigef.sefin.ro.gov.br/SIGEF2026/FIN/FINJustificarQuebraOrdemCronologica.aspx?Chave=abc"
    "&TituloTransacao=PP%20Despesa%20Empenhada"
    "&NomePagina=FIN/FINPreparacaoPagamentoDespesaEmpenhada.aspx?CdTransacao=250"
)


class AbaFalsa:
    def __init__(self, url):
        self.url, self.fechada = url, False

    def bring_to_front(self): pass
    def goto(self, url, **_kw): self.url = url
    def wait_for_load_state(self, *_a, **_kw): pass
    def close(self): self.fechada = True


class ContextoComAbas:
    def __init__(self, *abas):
        self.pages = list(abas)

    def new_page(self):
        aba = AbaFalsa("about:blank")
        self.pages.append(aba)
        return aba


class TesteAbaDoSigef(unittest.TestCase):
    def test_popup_da_justificativa_nao_e_a_tela_da_pp(self):
        self.assertTrue(_aba_esta_na_tela(PRINCIPAL, URL_PP, MARCADOR_URL_PP))
        self.assertFalse(_aba_esta_na_tela(JUSTIFICATIVA, URL_PP, MARCADOR_URL_PP))

    def test_popup_esquecido_antes_da_principal_nao_e_escolhido(self):
        popup, principal = AbaFalsa(JUSTIFICATIVA), AbaFalsa(PRINCIPAL)
        escolhida = localizar_ou_abrir_pagina_sigef(ContextoComAbas(popup, principal), URL_PP, MARCADOR_URL_PP)
        self.assertIs(escolhida, principal)
        self.assertTrue(popup.fechada)
        self.assertFalse(principal.fechada)

    def test_so_o_popup_esquecido_aberto_e_reaproveitado_so_como_aba_qualquer(self):
        popup = AbaFalsa(JUSTIFICATIVA)
        escolhida = localizar_ou_abrir_pagina_sigef(ContextoComAbas(popup), URL_PP, MARCADOR_URL_PP)
        self.assertIs(escolhida, popup)
        self.assertIn("FINPreparacaoPagamentoDespesaEmpenhada.aspx", popup.url.split("?")[0])  # foi levada à tela da PP


if __name__ == "__main__":
    unittest.main()

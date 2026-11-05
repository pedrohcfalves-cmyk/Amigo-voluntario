"""
Esperas mais curtas (calma adaptativa, polling curto) e DIAGNÓSTICO GERAL em
segundo plano: captura erros de qualquer automação e apaga o que passa de 1 dia.
"""
import os
import tempfile
import time
import unittest
from unittest import mock

from amigo import cronometro, diagnostico, navegador
from amigo.log import log_aviso, log_erro


class _PaginaCalma:
    """Responde `ms` desde a carga a cada consulta da calma."""
    def __init__(self, respostas):
        self.respostas = list(respostas)
        self.consultas = 0

    def evaluate(self, script, *_a):
        self.consultas += 1
        return self.respostas.pop(0) if len(self.respostas) > 1 else self.respostas[0]


class TesteCalmaAdaptativa(unittest.TestCase):
    # `_aguardar_calma` verdadeira (a base de testes a troca por uma instantânea)
    def _real(self):
        return navegador._aguardar_calma.__wrapped__

    def test_pagina_carregada_ha_tempo_nao_espera_de_novo(self):
        pagina = _PaginaCalma([5000])
        inicio = time.monotonic()
        self.assertTrue(self._real()(pagina, 0.6, 5000))
        self.assertLess(time.monotonic() - inicio, 0.2)
        self.assertEqual(pagina.consultas, 1)

    def test_pagina_recem_carregada_espera_so_o_que_falta(self):
        pagina = _PaginaCalma([450])  # faltam ~150ms dos 600
        inicio = time.monotonic()
        self.assertTrue(self._real()(pagina, 0.6, 5000))
        gasto = time.monotonic() - inicio
        self.assertGreaterEqual(gasto, 0.12)
        self.assertLess(gasto, 0.5)

    def test_recarga_no_meio_zera_a_contagem(self):
        pagina = _PaginaCalma([100, -1, 0, 700])  # recarregou: recomeça
        self.assertTrue(self._real()(pagina, 0.6, 5000))
        self.assertGreaterEqual(pagina.consultas, 4)

    def test_pagina_que_nunca_para_estoura_o_prazo(self):
        pagina = _PaginaCalma([-1])
        self.assertFalse(self._real()(pagina, 0.6, 300))


class TestePausaPolling(unittest.TestCase):
    def test_pausa_curta_no_comeco_e_maior_depois(self):
        pausas = []
        with mock.patch.object(navegador.time, "sleep", pausas.append):
            navegador.pausa_polling(time.monotonic())
            navegador.pausa_polling(time.monotonic() - 3)
        self.assertEqual(pausas, [0.03, 0.1])


class _Dialogo:
    type, message = "confirm", "Tem certeza?"
    def __init__(self):
        self.aceito = self.cancelado = False
    def accept(self): self.aceito = True
    def dismiss(self): self.cancelado = True


class _Aba:
    def __init__(self, url="http://sigef.sefin.ro.gov.br/SIGEF2026/x.aspx"):
        self.url = url
        self.ouvintes = {}
        self.fechada = False
    def on(self, evento, funcao): self.ouvintes[evento] = funcao
    def is_closed(self): return self.fechada
    def evaluate(self, *_a): return {"url": self.url, "titulo": "t", "texto": "texto da tela"}
    def screenshot(self, path=None, **_k): open(path, "wb").write(b"png")
    def content(self): return "<html></html>"
    main_frame = object()


class _Contexto:
    def __init__(self, *abas): self.pages = list(abas)


class TesteDiagnosticoGeral(unittest.TestCase):
    def setUp(self):
        self.pasta = tempfile.mkdtemp(prefix="amigo_diag_geral_")
        for patcher in (mock.patch.object(diagnostico, "PASTA", self.pasta),
                        mock.patch.object(diagnostico, "_recentes", diagnostico._recentes.__class__(maxlen=60))):
            patcher.start()
            self.addCleanup(patcher.stop)
        diagnostico._estado.update(contexto=None, pagina=None, thread=None, observador=None)
        diagnostico.nova_execucao()
        cronometro.zerar()

    def _arquivos(self, sufixo=""):
        return sorted(n for n in os.listdir(self.pasta) if n.endswith(sufixo))

    def test_erro_gera_relatorio_com_foto_html_causa_e_log(self):
        aba = _Aba()
        diagnostico.registrar_contexto(_Contexto(aba), aba)
        diagnostico._ao_logar("aviso", "Linha 7: clique sem efeito")
        diagnostico._ao_logar("erro", "Linha 7: Timeout 30000ms exceeded.")
        txt = self._arquivos(".txt")
        self.assertEqual(len(txt), 1)
        self.assertEqual(len(self._arquivos(".png")), 1)
        self.assertEqual(len(self._arquivos(".html")), 1)
        relatorio = open(os.path.join(self.pasta, txt[0]), encoding="utf-8").read()
        self.assertIn("DIAGNÓSTICO AUTOMÁTICO", relatorio)
        self.assertIn("POSSÍVEL CAUSA", relatorio)
        self.assertIn("SIGEF demorou", relatorio)
        self.assertIn("clique sem efeito", relatorio)  # últimas mensagens do log

    def test_erro_sem_tela_gera_relatorio_so_de_texto(self):
        diagnostico._ao_logar("erro", "Excel ocupado após 6 tentativa(s).")
        self.assertEqual(len(self._arquivos(".txt")), 1)
        self.assertEqual(self._arquivos(".png"), [])
        relatorio = open(os.path.join(self.pasta, self._arquivos(".txt")[0]), encoding="utf-8").read()
        self.assertIn("Excel estava ocupado", relatorio)

    def test_so_o_nivel_erro_captura(self):
        diagnostico._ao_logar("aviso", "só um aviso")
        diagnostico._ao_logar("info", "só uma informação")
        self.assertEqual(os.listdir(self.pasta), [])

    def test_erros_colados_entram_no_mesmo_relatorio_e_limite_por_execucao(self):
        diagnostico._ao_logar("erro", "Erro inesperado ao conectar:")
        diagnostico._ao_logar("erro", '  File "x.py", line 1, in y')
        self.assertEqual(len(self._arquivos(".txt")), 1)
        relatorio = open(os.path.join(self.pasta, self._arquivos(".txt")[0]), encoding="utf-8").read()
        self.assertIn('+   File "x.py"', relatorio)
        with mock.patch.object(diagnostico, "INTERVALO_MIN_CAPTURAS", 0), \
                mock.patch.object(diagnostico, "MAX_CAPTURAS_POR_EXECUCAO", 2):
            diagnostico.nova_execucao()
            for i in range(6):
                diagnostico._ao_logar("erro", f"falha {i}")
                time.sleep(0.01)  # nomes de arquivo por segundo: o limite é o que importa
        self.assertLessEqual(diagnostico._estado["capturas"], 2)

    def test_registrar_contexto_cancela_dialogo_como_o_padrao(self):
        aba = _Aba()
        diagnostico.registrar_contexto(_Contexto(aba), aba)
        dialogo = _Dialogo()
        aba.ouvintes["dialog"](dialogo)
        self.assertTrue(dialogo.cancelado)
        self.assertFalse(dialogo.aceito)  # NÃO muda o comportamento das automações

    def test_apaga_o_que_passa_de_um_dia_e_guarda_o_recente(self):
        velho = os.path.join(self.pasta, "velho.txt")
        novo = os.path.join(self.pasta, "novo.txt")
        for caminho in (velho, novo):
            open(caminho, "w").write("x")
        passado = time.time() - 25 * 3600
        os.utime(velho, (passado, passado))
        self.assertEqual(diagnostico.limpar_antigos(), 1)
        self.assertEqual(os.listdir(self.pasta), ["novo.txt"])

    def test_pasta_inexistente_nao_levanta_erro(self):
        with mock.patch.object(diagnostico, "PASTA", os.path.join(self.pasta, "nao_existe")):
            self.assertEqual(diagnostico.limpar_antigos(), 0)

    def test_monitor_liga_uma_vez_e_captura_log_erro_de_verdade(self):
        from amigo import log
        antes = list(log._ouvintes)
        self.addCleanup(lambda: log._ouvintes[:] and log._ouvintes.__setitem__(slice(None), antes))
        self.addCleanup(lambda: diagnostico._estado.update(monitor=False))
        diagnostico._estado["monitor"] = False
        with mock.patch.object(diagnostico, "threading") as fio:
            diagnostico.iniciar_monitor()
            diagnostico.iniciar_monitor()  # a 2ª chamada não faz nada
            self.assertEqual(fio.Thread.call_count, 1)
        with mock.patch.object(log, "_imprimir", lambda _t: None):
            log_erro("Domicílio bancário não encontrado (Banco: 1)")
        relatorio = open(os.path.join(self.pasta, self._arquivos(".txt")[0]), encoding="utf-8").read()
        self.assertIn("Banco/agência/conta", relatorio)
        self.assertEqual(len(self._arquivos(".txt")), 1)  # sem captura da própria captura


if __name__ == "__main__":
    unittest.main()

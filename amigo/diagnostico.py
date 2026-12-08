# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
DIAGNÓSTICO DE TELAS DO SIGEF
=============================
Quando um passo trava só em alguns computadores, o log sozinho não diz o porquê.
Este módulo guarda a EVIDÊNCIA do momento da falha numa pasta `diagnostico/` ao
lado do programa: um relatório de texto, uma foto da tela (PNG) e o HTML da página.

    1. `observar(pagina)` - logo que o popup abre, registra o que acontece nele
       (diálogos do navegador, erros de JavaScript, navegações, fechamento).
    2. `salvar(pagina, etapa, ...)` - no momento da falha, grava o relatório.

Nada aqui pode derrubar a automação: toda leitura é protegida e, se algo falhar,
o relatório simplesmente traz menos informação.

Diálogos (alert/confirm) do SIGEF são ACEITOS e anotados: sem ouvinte, o
Playwright os cancela em silêncio, e um "confirm" cancelado faz o botão parecer
não funcionar.

DIAGNÓSTICO GERAL (todas as automações, em segundo plano)
---------------------------------------------------------
Além do uso pontual acima (PP Ordem Cronológica), `iniciar_monitor()` liga um
vigia que vale para TODAS as automações, sem ninguém precisar fazer nada:

    - cada mensagem de ERRO do programa grava, sozinha, um relatório em
      `diagnostico/` (erro, onde no código aconteceu, últimas mensagens do
      log, tempos por etapa, "possível causa e o que fazer") mais foto e HTML
      da tela do SIGEF naquele instante;
    - os diálogos do SIGEF na aba principal são anotados, mas tratados do
      mesmo jeito de sempre (cancelados) - o comportamento não muda;
    - tudo que tem mais de 1 dia (`HORAS_GUARDAR`) é APAGADO sozinho, ao
      abrir o programa e a cada hora.

Para não pesar: no máximo `MAX_CAPTURAS_POR_EXECUCAO` capturas por execução e
uma a cada `INTERVALO_MIN_CAPTURAS` segundos (erros logo em seguida, como as
linhas de um traceback, são anexados ao último relatório).
"""
import collections
import os
import re
import threading
import time
import traceback
import weakref
from datetime import datetime

from . import cronometro
from .config_io import BASE_DIR
from .log import adicionar_ouvinte, log_aviso, log_erro, log_info

PASTA = os.path.join(BASE_DIR, "diagnostico")

# O que o relatório lê da página (uma única ida ao navegador).
_JS_ESTADO = r"""
() => ({
  url: location.href, titulo: document.title, readyState: document.readyState,
  janela: [window.innerWidth, window.innerHeight, window.devicePixelRatio],
  agente: navigator.userAgent,
  campos: [...document.querySelectorAll("input,textarea,select")]
      .filter(e => e.type !== "hidden")
      .map(e => ({id: e.id, tipo: e.type, valor: (e.value || "").slice(0, 120), visivel: !!e.offsetParent})),
  mensagens: [...document.querySelectorAll("td[class*='SIGEFMensagem']")]
      .map(td => ({classe: td.className, visivel: !!td.offsetParent, texto: (td.innerText || "").trim().slice(0, 300)})),
  aguarde: (() => { const g = document.getElementById("gifAguarde");
      return g ? {existe: true, visivel: !!g.offsetParent} : {existe: false}; })(),
  imagens: [...document.querySelectorAll("img")].map(i => (i.getAttribute("src") || "").split("/").pop()).slice(0, 40),
  texto: document.body ? document.body.innerText.slice(0, 2500) : ""
})
"""


class Observador:
    """Anotações (hora, tipo, texto) do que aconteceu numa aba desde que ela abriu."""

    def __init__(self):
        self.eventos = []

    def anotar(self, tipo: str, texto) -> None:
        self.eventos.append((datetime.now().strftime("%H:%M:%S.%f")[:-3], tipo, str(texto)[:400]))


def observar(pagina, aceitar_dialogos: bool = True) -> Observador:
    """Começa a anotar diálogos, erros de JavaScript, navegações e o fechamento de `pagina`.

    `aceitar_dialogos=False` mantém o padrão do Playwright (diálogo cancelado):
    é o que o diagnóstico geral usa nas abas das automações, para não mudar o
    comportamento delas."""
    obs = Observador()

    def _dialogo(dialogo):
        obs.anotar(f"dialogo.{dialogo.type}", dialogo.message)
        if aceitar_dialogos:
            log_aviso(f"O SIGEF abriu um diálogo ({dialogo.type}): {dialogo.message} - aceito pelo programa.")
        try:
            dialogo.accept() if aceitar_dialogos else dialogo.dismiss()
        except Exception:
            pass

    try:
        pagina.on("dialog", _dialogo)
        pagina.on("pageerror", lambda erro: obs.anotar("erro_js", erro))
        pagina.on("console", lambda m: obs.anotar(f"console.{m.type}", m.text) if m.type in ("error", "warning") else None)
        pagina.on("framenavigated", lambda f: obs.anotar("navegou", f.url) if f == pagina.main_frame else None)
        pagina.on("close", lambda *_a: obs.anotar("fechou", "a aba foi fechada"))
    except Exception:
        pass  # aba de teste/sem suporte: segue sem observar
    return obs


def salvar(pagina, etapa: str, observador: Observador = None, contexto=None, detalhe: str = "",
           silencioso: bool = False) -> str:
    """Grava relatório (.txt), foto (.png) e HTML da página em `diagnostico/`.
    Devolve o caminho do relatório ('' se nem isso foi possível). Nunca levanta erro."""
    try:
        os.makedirs(PASTA, exist_ok=True)
        base = os.path.join(PASTA, f"{datetime.now():%Y%m%d_%H%M%S}_{etapa}")
        linhas = [f"ETAPA: {etapa}", f"QUANDO: {datetime.now():%d/%m/%Y %H:%M:%S}", f"DETALHE: {detalhe}"]

        try:
            linhas.append(f"CHROME: {contexto.browser.version}")
        except Exception:
            pass
        try:
            fechada = pagina.is_closed()
        except Exception:
            fechada = "?"
        linhas.append(f"ABA FECHADA: {fechada}")

        estado = None
        if fechada is not True:
            try:
                estado = pagina.evaluate(_JS_ESTADO)
            except Exception as erro:
                linhas.append(f"(não foi possível ler a página: {erro})")
        estado = estado if isinstance(estado, dict) else None
        for chave, valor in (estado or {}).items():
            if chave == "texto":
                continue
            if isinstance(valor, list) and valor and isinstance(valor[0], dict):
                linhas.append(f"{chave.upper()}:")
                linhas.extend(f"  {item}" for item in valor)
            else:
                linhas.append(f"{chave.upper()}: {valor}")

        try:
            linhas.append("ABAS DO NAVEGADOR:")
            linhas.extend(f"  fechada={aba.is_closed()}  {aba.url}" for aba in contexto.pages)
        except Exception:
            pass

        linhas.append("EVENTOS DA ABA (hora, tipo, texto):")
        linhas.extend(f"  {h}  {tipo}  {texto}" for h, tipo, texto in (observador.eventos if observador else []))
        linhas.append("TEXTO VISÍVEL DA PÁGINA:")
        linhas.append((estado or {}).get("texto", ""))

        with open(base + ".txt", "w", encoding="utf-8") as arquivo:
            arquivo.write("\n".join(linhas))

        if fechada is not True:
            try:
                pagina.screenshot(path=base + ".png", timeout=5000)
            except Exception:
                pass
            try:
                with open(base + ".html", "w", encoding="utf-8") as arquivo:
                    arquivo.write(pagina.content())
            except Exception:
                pass
        if not silencioso:
            log_erro(f"Diagnóstico salvo em: {base}.txt (mais .png e .html) - envie esses arquivos para análise.")
        return base + ".txt"
    except Exception as erro:
        log_aviso(f"Não foi possível salvar o diagnóstico ({erro}).")
        return ""


# ==============================================================================
# DIAGNÓSTICO GERAL (todas as automações, em segundo plano)
# ==============================================================================
HORAS_GUARDAR = 24
MAX_CAPTURAS_POR_EXECUCAO = 25
INTERVALO_MIN_CAPTURAS = 3.0   # segundos entre uma captura e a próxima
JANELA_ANEXAR = 5.0            # erros até 5s depois da captura entram no mesmo relatório

_estado = {
    "contexto": None, "pagina": None, "thread": None, "observador": None,
    "capturas": 0, "ultima": 0.0, "ultimo_relatorio": "", "capturando": False,
    "etapa": "", "linha": "", "monitor": False,
}
_recentes = collections.deque(maxlen=60)       # (hora, nivel, mensagem) do log
_paginas_observadas = weakref.WeakSet()

# (expressão, possível causa e o que fazer) - mostrado no relatório.
_DICAS = (
    # Específicas primeiro: `causa_para_usuario` mostra só a 1ª que bater.
    (r"sem pesquisar previamente",
     "A pesquisa não trouxe o documento antes do Confirmar. No Cancelar CE isso acontece com CE cuja NL ainda "
     "está ativa: rode o Cancelar NL nesta linha antes."),
    (r"NL desta linha ainda não foi cancelada", "Rode o Cancelar NL nesta linha e depois o Cancelar CE de novo."),
    (r"sem número da CE", "Abra a CE no SIGEF pelo CPF da linha: se ela foi gerada, copie o número para a coluna "
     "da CE; se não, apague o texto da célula e rode a linha de novo. Rodar sem conferir pode gerar CE em dobro."),
    (r"ERR_NAME_NOT_RESOLVED|ERR_INTERNET_DISCONNECTED|ERR_NETWORK_CHANGED|ERR_CONNECTION",
     "O computador perdeu a conexão com o SIGEF (rede ou VPN). Confira se o SIGEF abre no Chrome e rode de novo."),
    (r"CoInitialize", "O Excel não respondeu na primeira tentativa. Clique em \"Conectar planilha\" de novo."),
    (r"Chrome em modo de depura", "O Chrome do SIGEF não está aberto em modo debug. Na tela Início, clique em "
     "\"Abrir Chrome (SIGEF)\", entre com a conta e tente de novo."),
    (r"Call was rejected|RPC_E_CALL_REJECTED|Excel ocupado|2147418111",
     "O Excel estava ocupado (menu aberto, célula em edição ou outra janela de diálogo). Deixe o Excel "
     "parado, sem editar, enquanto a automação roda."),
    (r"has been closed|Target page|Target closed|janela .* fechou",
     "Uma janela do SIGEF fechou no meio do passo (popup que se fechou cedo ou fechada à mão). Não mexa nas "
     "janelas do SIGEF enquanto a automação roda."),
    (r"Timeout|timeout|exceeded|não respondeu|dentro do prazo",
     "O SIGEF demorou mais que o prazo ou um botão/campo mudou de lugar. Olhe o .png: tela normal = SIGEF "
     "lento (rode de novo só as linhas que faltam); tela diferente da esperada = o SIGEF mudou o layout."),
    (r"Tipo de Ordem Banc", "O SIGEF recarregou a tela e apagou o Tipo de Ordem Bancária. Rode a linha de novo; "
     "se repetir, envie este relatório."),
    (r"[Dd]omicílio banc|Banco: ", "Banco/agência/conta da planilha não batem com os do SIGEF. Compare as chaves "
     "normalizadas mostradas no log e corrija a planilha."),
    (r"não confere|não conferem|valor l[ií]quido",
     "O valor da planilha é diferente do que está no SIGEF. Confira a coluna de valor e o documento no SIGEF."),
    (r"CPF|credor|Credor", "O credor não foi achado/selecionado. Confira o CPF da linha e se o credor existe no SIGEF."),
    (r"pywin32|win32com", "O pywin32 (Excel) não está instalado ou não carregou. Reabra o Seduc pag para refazer a checagem."),
    (r"Nenhum dado|linha inicial", "Nenhuma linha para processar. Confira a \"Linha inicial\" e a aba escolhida."),
)


def nova_execucao() -> None:
    """Zera os limites de captura (chamada a cada início de automação)."""
    _estado.update(capturas=0, ultima=0.0, ultimo_relatorio="", etapa="", linha="")


def marcar_linha(etapa: str, numero_linha) -> None:
    """Anota em qual automação/linha a execução está (vai para o relatório)."""
    _estado["etapa"], _estado["linha"] = str(etapa), str(numero_linha)


def registrar_contexto(contexto, pagina) -> None:
    """Chamada por `navegador.conectar_e_obter_pagina_sigef` (todas as automações
    passam por ela): guarda a aba principal para o relatório e começa a anotar o
    que acontece nela. Nunca levanta erro."""
    try:
        _estado.update(contexto=contexto, pagina=pagina, thread=threading.get_ident())
        if pagina in _paginas_observadas:
            return
        _paginas_observadas.add(pagina)
        _estado["observador"] = observar(pagina, aceitar_dialogos=False)
    except Exception:
        pass


def limpar_antigos(horas: float = None) -> int:
    """Apaga de `diagnostico/` o que tem mais de `horas` (padrão: 1 dia).
    Devolve quantos arquivos apagou. Nunca levanta erro."""
    limite = time.time() - (HORAS_GUARDAR if horas is None else horas) * 3600
    apagados = 0
    try:
        for nome in os.listdir(PASTA):
            caminho = os.path.join(PASTA, nome)
            try:
                if os.path.isfile(caminho) and os.path.getmtime(caminho) < limite:
                    os.remove(caminho)
                    apagados += 1
            except OSError:
                continue
    except OSError:
        pass
    return apagados


def dica_para(texto: str) -> list:
    return [dica for padrao, dica in _DICAS if re.search(padrao, texto)]


def _onde_no_codigo() -> list:
    """Os últimos pontos do código das automações que estavam em execução."""
    quadros = [q for q in traceback.extract_stack() if f"{os.sep}automacoes{os.sep}" in q.filename]
    return [f"{os.path.basename(q.filename)}:{q.lineno} em {q.name}()" for q in quadros[-4:]]


def _extras_do_relatorio(mensagem: str) -> list:
    linhas = ["", "=" * 60, "DIAGNÓSTICO AUTOMÁTICO", f"ERRO: {mensagem}"]
    if _estado["etapa"]:
        linhas.append(f"AUTOMAÇÃO/LINHA: {_estado['etapa']} - linha {_estado['linha']}")
    onde = _onde_no_codigo()
    if onde:
        linhas.append("ONDE NO CÓDIGO (do mais antigo ao mais recente):")
        linhas.extend(f"  {item}" for item in onde)
    dicas = dica_para(mensagem + " " + " ".join(m for _h, _n, m in list(_recentes)[-8:]))
    linhas.append("POSSÍVEL CAUSA E O QUE FAZER:")
    linhas.extend(f"  - {dica}" for dica in dicas) if dicas else linhas.append(
        "  (sem causa conhecida - envie este relatório e as fotos para análise)")
    linhas.append("ÚLTIMAS MENSAGENS DO LOG:")
    linhas.extend(f"  {h} [{nivel}] {texto}" for h, nivel, texto in _recentes)
    resumo = cronometro.resumo()
    if resumo:
        linhas.append("TEMPO POR ETAPA ATÉ AGORA:")
        linhas.extend(f"  {item}" for item in resumo[:12])
    return linhas


def _pagina_para_foto():
    """A aba do SIGEF mais à frente que ainda está aberta (um popup, se houver)."""
    contexto, principal = _estado["contexto"], _estado["pagina"]
    if contexto is None or _estado["thread"] != threading.get_ident():
        return None  # o Playwright só pode ser usado pela thread que o abriu
    try:
        abertas = [a for a in contexto.pages if not a.is_closed()]
    except Exception:
        abertas = []
    sigef = [a for a in abertas if "sigef" in (a.url or "").lower()]
    if sigef:
        return sigef[-1]
    try:
        return principal if principal is not None and not principal.is_closed() else None
    except Exception:
        return None


def _capturar(mensagem: str) -> None:
    agora = time.monotonic()
    if agora - _estado["ultima"] < INTERVALO_MIN_CAPTURAS or _estado["capturas"] >= MAX_CAPTURAS_POR_EXECUCAO:
        # Erro colado no anterior (ex: linhas de um traceback): anexa ao relatório dele.
        if _estado["ultimo_relatorio"] and agora - _estado["ultima"] < JANELA_ANEXAR:
            try:
                with open(_estado["ultimo_relatorio"], "a", encoding="utf-8") as arquivo:
                    arquivo.write(f"\n  + {mensagem}")
            except OSError:
                pass
        return

    _estado["ultima"] = agora
    _estado["capturas"] += 1
    limpar_antigos()
    caminho = ""
    pagina = _pagina_para_foto()
    if pagina is not None:
        caminho = salvar(pagina, "erro_auto", _estado["observador"], _estado["contexto"], mensagem, silencioso=True)
    try:
        if not caminho:  # sem tela (ex: erro do Excel): relatório só de texto
            os.makedirs(PASTA, exist_ok=True)
            caminho = os.path.join(PASTA, f"{datetime.now():%Y%m%d_%H%M%S}_erro_auto.txt")
            with open(caminho, "w", encoding="utf-8") as arquivo:
                arquivo.write(f"QUANDO: {datetime.now():%d/%m/%Y %H:%M:%S}\n(sem tela do SIGEF disponível neste erro)")
        with open(caminho, "a", encoding="utf-8") as arquivo:
            arquivo.write("\n".join(_extras_do_relatorio(mensagem)))
        _estado["ultimo_relatorio"] = caminho
        log_info(f"🩺 Diagnóstico automático guardado em diagnostico/{os.path.basename(caminho)} "
                 f"(apaga sozinho em {HORAS_GUARDAR}h).")
    except Exception:
        pass


def _ao_logar(nivel: str, mensagem: str) -> None:
    _recentes.append((datetime.now().strftime("%H:%M:%S"), nivel, str(mensagem)[:300]))
    if nivel != "erro" or _estado["capturando"]:
        return
    _estado["capturando"] = True  # o próprio salvar() pode logar: não capturar a captura
    try:
        _capturar(str(mensagem))
    except Exception:
        pass
    finally:
        _estado["capturando"] = False


def _loop_limpeza() -> None:
    while True:
        time.sleep(3600)
        limpar_antigos()


def iniciar_monitor() -> None:
    """Liga o diagnóstico geral (uma vez só por execução do programa): vigia os
    erros de todas as automações e apaga, sozinho, o que tem mais de 1 dia."""
    if _estado["monitor"]:
        return
    _estado["monitor"] = True
    limpar_antigos()
    adicionar_ouvinte(_ao_logar)
    threading.Thread(target=_loop_limpeza, daemon=True, name="limpeza-diagnostico").start()

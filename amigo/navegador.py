# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
PLAYWRIGHT - UTILIDADES GENÉRICAS (conexão via CDP)
=====================================================
Funções reaproveitadas por qualquer automação do SIGEF: abrir/conectar o
navegador, esperar a página ficar estável, clicar e aguardar navegação,
preencher e conferir campos, etc. Independentes da automação específica.
"""
import os
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Optional, Tuple

from .constantes import (
    DOMINIO_SIGEF, TIMEOUT_PADRAO_SIGEF, TIMEOUT_BOTAO_LIMPAR, REGEX_APENAS_DIGITOS,
    REGEX_SEGMENTO_EXERCICIO, URL_PORTAL_SIGEF, PORTA_DEPURACAO_CHROME,
    TIMEOUT_NETWORKIDLE, TIMEOUT_CLIQUE_GRADE,
)
from . import diagnostico
from .cronometro import cronometrado, cronometrar, somar
from .log import log_info, log_sucesso, log_erro, log_aviso
from .playwright_compat import sync_playwright, Page, BrowserContext, PlaywrightTimeoutError

def iniciar_navegador():
    """
    Inicia um navegador novo via Playwright (não depende de um Chrome já
    aberto). Retorna (playwright, browser, page) para que o chamador possa
    controlar o ciclo de vida (e fechar corretamente ao final).

    Uso típico:
        pw, browser, page = iniciar_navegador()
        try:
            page.goto("https://sigef.exemplo.gov.br")
            ...
        finally:
            fechar_navegador(pw, browser)
    """
    if sync_playwright is None:
        log_erro("A biblioteca 'playwright' não está instalada.")
        log_info("Instale com: pip install playwright && playwright install")
        return None, None, None

    try:
        pw = sync_playwright().start()
        browser = pw.chromium.launch(headless=False)
        page = browser.new_page()
        log_sucesso("Navegador iniciado com sucesso.")
        return pw, browser, page
    except Exception as erro:
        log_erro(f"Erro ao iniciar o navegador: {erro}")
        return None, None, None


def pausa_polling(desde: float) -> None:
    """
    Pausa entre uma consulta e outra de um laço de espera. Curta no começo
    (0,03s): a maioria das esperas do SIGEF termina em poucos décimos de
    segundo, e a pausa de 0,1~0,15s de antes somava, em média, metade dela
    como atraso a cada espera. Depois de 1,5s sem resposta volta aos 0,1s,
    para não sobrecarregar o navegador numa tela lenta.

    `desde` é o `time.monotonic()` de quando a espera começou.

    shortcut: pausa fixa em vez de `page.wait_for_function` - esta depende de
    `requestAnimationFrame`/timers, que o Chrome adia em abas em segundo plano
    (justamente as janelas do SIGEF); consultar de fora não sofre isso.
    """
    time.sleep(0.03 if time.monotonic() - desde < 1.5 else 0.1)


def fechar_navegador(pw, browser):
    """Fecha o navegador e encerra a instância do Playwright com segurança."""
    try:
        if browser is not None:
            browser.close()
        if pw is not None:
            pw.stop()
        log_info("Navegador encerrado.")
    except Exception as erro:
        log_erro(f"Erro ao fechar o navegador: {erro}")


# ==============================================================================
# CHROME EM MODO DEPURAÇÃO (botão "Abrir Chrome" da tela Início)
# ==============================================================================

def localizar_chrome() -> Optional[str]:
    """Caminho do chrome.exe instalado neste computador (None se não achar)."""
    candidatos = []
    for variavel in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(variavel)
        if base:
            candidatos.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))

    try:  # registro do Windows ("App Paths"), quando o Chrome está em outra pasta
        import winreg
        for raiz in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(
                    raiz, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"
                ) as chave:
                    candidatos.append(winreg.QueryValue(chave, None))
            except OSError:
                continue
    except ImportError:
        pass

    candidatos.append(shutil.which("chrome") or "")
    return next((c for c in candidatos if c and os.path.isfile(c)), None)


def pasta_perfil_chrome_depuracao() -> str:
    """
    Pasta do perfil DEDICADO do Chrome em modo depuração. O Chrome (a partir
    da versão 136) ignora a porta de depuração no perfil normal do usuário -
    por isso o Amigo usa um perfil só dele, que guarda o login do SIGEF
    entre uma abertura e outra.
    """
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    # "Amigo" = nome antigo do app; mantido para não perder o login salvo do SIGEF.
    return os.path.join(base, "Amigo", "chrome-depuracao")


def chrome_depuracao_ativo(porta: int = PORTA_DEPURACAO_CHROME, timeout: float = 1.0) -> bool:
    """Há um Chrome aceitando conexões de depuração nesta porta?"""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{porta}/json/version", timeout=timeout) as resposta:
            return resposta.status == 200
    except Exception:
        return False


def _abrir_aba_no_chrome_ativo(url: str, porta: int) -> bool:
    """Abre `url` numa aba nova do Chrome de depuração que já está aberto."""
    try:
        pedido = urllib.request.Request(
            f"http://127.0.0.1:{porta}/json/new?{urllib.parse.quote(url, safe=':/?=&')}", method="PUT",
        )
        with urllib.request.urlopen(pedido, timeout=3):
            return True
    except Exception:
        return False


def abrir_chrome_depuracao(url: str = URL_PORTAL_SIGEF, porta: int = PORTA_DEPURACAO_CHROME,
                           espera_maxima: float = 15.0) -> Tuple[bool, str]:
    """
    Abre o Chrome em modo depuração (o que as automações precisam) já no
    portal do SIGEF, para o usuário digitar a conta e a senha.

    Se um Chrome em modo depuração JÁ estiver aberto, não abre outro (dois
    Chromes disputariam a mesma porta): só abre o SIGEF numa aba nova nele.

    Devolve (deu_certo, mensagem para mostrar ao usuário). Nunca levanta erro.
    """
    if chrome_depuracao_ativo(porta):
        if _abrir_aba_no_chrome_ativo(url, porta):
            return True, "O Chrome em modo debug já estava aberto - abri o SIGEF numa aba nova nele."
        return True, "O Chrome em modo debug já está aberto. Use a janela dele para entrar no SIGEF."

    chrome = localizar_chrome()
    if chrome is None:
        return False, (
            "Não encontrei o Google Chrome neste computador. Instale o Chrome e tente de novo."
        )

    perfil = pasta_perfil_chrome_depuracao()
    try:
        os.makedirs(perfil, exist_ok=True)
        subprocess.Popen(
            [
                chrome,
                f"--remote-debugging-port={porta}",
                f"--user-data-dir={perfil}",
                "--no-first-run",
                "--no-default-browser-check",
                # Os popups do SIGEF ficam atrás da janela principal: sem isto o
                # Chrome adia os timers/scripts deles e cada espera demora mais.
                "--disable-background-timer-throttling",
                "--disable-renderer-backgrounding",
                "--disable-backgrounding-occluded-windows",
                url,
            ],
            close_fds=True,
            # O Chrome continua aberto mesmo se o Amigo for fechado.
            creationflags=getattr(subprocess, "DETACHED_PROCESS", 0)
            | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
        )
    except Exception as erro:
        return False, f"Não foi possível abrir o Chrome: {erro}"

    prazo = time.monotonic() + espera_maxima
    while time.monotonic() < prazo:
        if chrome_depuracao_ativo(porta):
            return True, "Chrome aberto em modo debug no SIGEF. Entre com sua conta e senha."
        time.sleep(0.4)

    return False, (
        "O Chrome abriu, mas não respondeu em modo debug. Feche TODAS as janelas desse Chrome e "
        "clique no botão de novo."
    )


def conectar_navegador_sigef(playwright):
    """
    Conecta ao Chrome já aberto em modo de depuração (porta 9222). Todas as
    automações do SIGEF usam esta MESMA conexão, pois dependem do usuário
    já estar autenticado no SIGEF nesse Chrome. Deve ser chamada 1 única
    vez por execução.
    """
    try:
        browser = playwright.chromium.connect_over_cdp("http://127.0.0.1:9222")
    except Exception:
        raise Exception(
            "Chrome em modo de depuração não encontrado.\n"
            "Na tela Início do Seduc pag, clique em \"Abrir Chrome (SIGEF)\", entre com sua conta "
            "e tente de novo."
        )
    return browser


def _aba_esta_na_tela(url_da_aba: str, url_desejada: str, url_marker: str) -> bool:
    """
    A aba já está na tela certa? Precisa ter o marcador da tela (ex:
    "FINManterDespesaCertificada") E estar no MESMO exercício da URL pedida
    (ex: "/SIGEF2027/"). Sem a conferência do ano, em janeiro uma aba
    esquecida aberta no SIGEF2026 seria reaproveitada e os documentos
    sairiam no exercício errado.
    """
    # Só o caminho da URL conta, nunca o que vem depois do "?": o popup "Justificar
    # Quebra da Ordem Cronológica" traz "NomePagina=FIN/FINPreparacaoPagamento..." na
    # consulta e, sendo um popup esquecido de uma execução interrompida, era
    # confundido com a tela principal da PP.
    url_da_aba = url_da_aba.split("?", 1)[0]
    if url_marker not in url_da_aba:
        return False
    exercicio_desejado = REGEX_SEGMENTO_EXERCICIO.search(url_desejada)
    if exercicio_desejado is None:
        return True
    exercicio_da_aba = REGEX_SEGMENTO_EXERCICIO.search(url_da_aba)
    return exercicio_da_aba is not None and exercicio_da_aba.group(1) == exercicio_desejado.group(1)


def localizar_ou_abrir_pagina_sigef(context: "BrowserContext", url: str, url_marker: str) -> "Page":
    """
    Implementação genérica, reaproveitada por TODAS as automações do
    SIGEF: reaproveita a aba já aberta no domínio do SIGEF (evita abrir
    uma nova aba/contexto a cada automação - reduz chamadas ao
    navegador), navegando para `url` somente se a aba encontrada não for
    a tela esperada (`url_marker` ausente da URL atual). Se nenhuma aba
    do SIGEF estiver aberta, cria uma nova.

    Cada automação mantém sua própria função `localizar_ou_abrir_pagina_*`
    (fina, delegando para esta) para preservar nomes descritivos nos
    pontos de chamada e permitir evolução independente, se necessário.

    Comportamento (qualquer aba do domínio SIGEF é "tomada"):
        - Se já existir uma aba EXATAMENTE na tela esperada (`url_marker`
          bate), reaproveita ela direto, sem navegar de novo.
        - Caso contrário, toma controle de QUALQUER outra aba do domínio
          SIGEF que esteja aberta (ex: o portal `SIGEFPortal.html`, ou a
          tela de outra automação que rodou antes) e a substitui pela URL
          pedida agora - e vice-versa: ao trocar de automação, a aba que
          antes estava na tela da CE, por exemplo, é redirecionada para a
          tela da nova automação.
        - Se não houver NENHUMA aba do SIGEF aberta, cria uma nova.

    Também fecha, ao final, qualquer OUTRA aba/popup do domínio do SIGEF
    que não seja a aba escolhida acima - evita que a automação confunda a
    aba principal com um popup órfão de uma execução anterior (ex:
    "Pesquisar Credor" que ficou aberto), o que travava o
    `context.expect_page()` das automações esperando um evento de "nova
    página" que nunca chegava.
    """
    page = None
    candidata_generica = None

    for aba in context.pages:
        if DOMINIO_SIGEF not in aba.url.lower():
            continue
        if _aba_esta_na_tela(aba.url, url, url_marker):
            page = aba
            break
        if candidata_generica is None:
            candidata_generica = aba

    if page is None:
        page = candidata_generica

    if page is None:
        page = context.new_page()
        _abrir_url(page, url)
    else:
        page.bring_to_front()
        if not _aba_esta_na_tela(page.url, url, url_marker):
            _abrir_url(page, url)

    for aba in list(context.pages):
        if aba is not page and DOMINIO_SIGEF in aba.url.lower():
            try:
                aba.close()
            except Exception:
                pass

    # `aguardar_pagina_estavel` no lugar do `networkidle` puro: sem teto, ele
    # trava até o timeout em telas do SIGEF que mantêm requisições em segundo
    # plano (otimização trazida da automação PP).
    aguardar_pagina_estavel(page)
    return page


# Falhas de rede passageiras: o endereço do SIGEF não resolveu ou a conexão
# caiu por um instante (visto em 05/11: ERR_NAME_NOT_RESOLVED às 15:27 e
# 16:55, e a mesma automação abriu normalmente segundos depois).
_ERROS_REDE_PASSAGEIROS = (
    "ERR_NAME_NOT_RESOLVED", "ERR_INTERNET_DISCONNECTED", "ERR_NETWORK_CHANGED",
    "ERR_CONNECTION_RESET", "ERR_CONNECTION_CLOSED", "ERR_CONNECTION_TIMED_OUT",
    "ERR_ADDRESS_UNREACHABLE", "ERR_NAME_RESOLUTION_FAILED",
)


def _abrir_url(page: "Page", url: str, tentativas: int = 3, pausa: float = 2.0) -> None:
    """`page.goto`, repetido só quando o erro é de rede passageiro. Abrir a
    tela é só navegar (nada é gravado no SIGEF), então repetir é seguro."""
    for tentativa in range(1, tentativas + 1):
        try:
            page.goto(url)
            return
        except Exception as erro:
            if tentativa == tentativas or not any(c in str(erro) for c in _ERROS_REDE_PASSAGEIROS):
                raise
            log_aviso(
                f"O SIGEF não respondeu (falha de rede, tentativa {tentativa} de {tentativas}). "
                f"Tentando de novo em {pausa:.0f}s..."
            )
            time.sleep(pausa)


def conectar_e_obter_pagina_sigef(playwright, url: str, url_marker: str):
    """
    Conecta ao Chrome em modo debug, garante que existe ao menos um
    BrowserContext e localiza/abre a aba do SIGEF na URL informada.
    Concentra em 1 único lugar a sequência repetida em toda automação:
    conectar -> validar contexto -> obter página.

    Chamada dentro de um `with sync_playwright() as p:` já aberto pela
    automação (o navegador/contexto permanecem sob controle dela).
    """
    with cronometrar("execução: conectar ao Chrome e abrir a tela"):
        browser = conectar_navegador_sigef(playwright)
        if not browser.contexts:
            raise Exception("Nenhum contexto de navegador encontrado no Chrome conectado.")
        context = browser.contexts[0]
        page = localizar_ou_abrir_pagina_sigef(context, url, url_marker)
    diagnostico.registrar_contexto(context, page)  # diagnóstico geral: vale p/ todas as automações
    return context, page


def aguardar_pagina_estavel(page: "Page", timeout_networkidle: int = TIMEOUT_NETWORKIDLE) -> None:
    """
    Aguarda o DOM carregar (`domcontentloaded`, bloqueante) e, na
    sequência, tenta aguardar a rede ficar ociosa (`networkidle`) por até
    `timeout_networkidle` ms - sem falhar caso a página tenha pollers/
    requisições contínuas que nunca ficam totalmente ociosas (comum em
    telas do SIGEF).
    """
    page.wait_for_load_state("domcontentloaded")
    inicio = time.monotonic()
    try:
        page.wait_for_load_state("networkidle", timeout=timeout_networkidle)
        desfecho = "rede parou"
    except Exception:
        desfecho = "esgotou o teto"
    gasto = time.monotonic() - inicio
    somar(f"espera: networkidle ({desfecho})", gasto)
    # Também por ponto do código: diz QUAIS das ~20 esperas custam mais e
    # merecem ser trocadas por uma espera de elemento (melhoria 3).
    somar(f"networkidle em {_quem_chamou()} ({desfecho})", gasto)


def _quem_chamou() -> str:
    """'pp.py:1053' - a 1ª linha fora deste arquivo na pilha de chamadas."""
    quadro = sys._getframe(1)
    # Pelo nome do arquivo, não pelo caminho: no .exe (PyInstaller) o caminho
    # gravado no código não bate com `__file__`.
    while quadro is not None and os.path.basename(quadro.f_code.co_filename) == "navegador.py":
        quadro = quadro.f_back
    if quadro is None:
        return "?"
    return f"{os.path.basename(quadro.f_code.co_filename)}:{quadro.f_lineno}"


@cronometrado("espera: abrir popup")
def abrir_popup(context: "BrowserContext", acao_de_clique) -> "Page":
    """
    Executa `acao_de_clique()` (um clique que abre uma página/popup nova do
    SIGEF) dentro de `context.expect_page()`, aguarda a nova página
    estabilizar (`aguardar_pagina_estavel`) e a devolve.

    Reaproveitado por todas as automações que abrem um popup e já esperam
    a rede ficar ociosa antes do próximo passo - padrão idêntico repetido
    em CE, NL, PP, Raspar contas e Gerar OB. Automações que, em vez disso,
    esperam por um ELEMENTO específico do popup (mais rápido e mais
    confiável em telas mais lentas) continuam abrindo o popup manualmente
    com `context.expect_page()`, sem usar este helper.
    """
    with context.expect_page() as popup_info:
        acao_de_clique()
    popup = popup_info.value
    aguardar_pagina_estavel(popup)
    return popup


@cronometrado("espera: página ociosa (rede + parada)")
def aguardar_pagina_ociosa(page: "Page", periodo_calmo: float = 0.6,
                           timeout: int = TIMEOUT_PADRAO_SIGEF) -> bool:
    """
    Espera a página parar DE VERDADE: `document.readyState == "complete"`
    mantido por `periodo_calmo` segundos seguidos.

    `aguardar_pagina_estavel()` sozinho não basta quando o SIGEF encadeia
    postbacks: o DOM fica "pronto" por um instante e volta a recarregar
    logo em seguida. Uma ação disparada nessa janela (selecionar o combo,
    por exemplo) é desfeita pelo recarregamento seguinte.

    Retorna True se a página ficou parada dentro do prazo.
    """
    aguardar_pagina_estavel(page)
    return _aguardar_calma(page, periodo_calmo, timeout)


# Quantos ms se passaram desde que a página terminou de carregar (-1 = ainda
# carregando). Uma página que carregou há mais de `periodo_calmo` já esteve
# "parada" durante todo esse tempo: não há por que esperar a calma de novo.
_JS_MS_DESDE_CARGA = """() => {
    if (document.readyState !== 'complete') return -1;
    const nav = performance.getEntriesByType('navigation')[0];
    return nav && nav.loadEventEnd ? performance.now() - nav.loadEventEnd : 0;
}"""


@cronometrado("espera: página parada (readyState)")
def _aguardar_calma(page: "Page", periodo_calmo: float, timeout: int) -> bool:
    """A parte de `aguardar_pagina_ociosa` sem a espera da rede: o
    `readyState == "complete"` mantido por `periodo_calmo` segundos.

    O tempo de calma conta desde que a página terminou de carregar (e não
    desde a 1ª consulta): se ela já está carregada há mais que o período,
    retorna na hora; se acabou de carregar, espera só o que falta. A garantia
    é a mesma de antes (nenhuma recarga nos últimos `periodo_calmo`s) - só
    some a espera repetida sobre uma página que já estava parada."""
    inicio = time.monotonic()
    prazo = inicio + (timeout / 1000)
    calmo_desde = None

    while time.monotonic() < prazo:
        try:
            ms = page.evaluate(_JS_MS_DESDE_CARGA)
        except Exception:
            # navegação em curso: o contexto de execução foi destruído
            ms = -1
        if ms is True:  # resposta antiga/simulada: pronta agora
            ms = 0

        if isinstance(ms, (int, float)) and not isinstance(ms, bool) and ms >= 0:
            if calmo_desde is None:
                calmo_desde = time.monotonic() - ms / 1000
            if time.monotonic() - calmo_desde >= periodo_calmo:
                return True
        else:
            calmo_desde = None

        pausa_polling(inicio)

    return False


@cronometrado("espera: clicar e aguardar recarga")
def clicar_e_aguardar_recarga(page: "Page", seletor: str, timeout: int = 8000) -> bool:
    """
    Clica em `seletor` e espera a página RECARREGAR (postback do SIGEF),
    parando assim que ela termina - sem as pausas fixas de
    `aguardar_pagina_ociosa` (0,6s de "calma" por chamada) nem o
    `networkidle` (que pode custar até 5s em telas com requisições de
    fundo).

    Como funciona: antes do clique, a página recebe uma marca em
    `window`; uma página recarregada nasce sem ela. Terminou quando o
    `readyState` é "complete" E a marca sumiu. Se a navegação destruir o
    contexto no meio da leitura, só tenta de novo.

    Retorna False se a marca não sumiu dentro de `timeout` (a tela não
    recarregou - ex: atualização parcial): quem chamou deve usar a espera
    de sempre (`aguardar_pagina_ociosa`) nesse caso, então nada é perdido.
    """
    alvo = page.locator(seletor).first
    alvo.wait_for(state="visible", timeout=TIMEOUT_PADRAO_SIGEF)
    _marcar_pagina(page)
    alvo.click(timeout=TIMEOUT_PADRAO_SIGEF)
    return _aguardar_recarga(page, timeout)


def _marcar_pagina(page: "Page") -> None:
    """Põe a marca em `window`; uma página recarregada nasce sem ela."""
    page.evaluate("() => { window.__amigoMarca = true; }")


def marcar_pagina(page: "Page") -> None:
    """Versão pública de `_marcar_pagina`: depois, `pagina_recarregou(page)` diz
    se a página foi recarregada (postback concluído) desde a marca."""
    _marcar_pagina(page)


def pagina_recarregou(page: "Page") -> bool:
    """Uma consulta só: a página recarregou desde `marcar_pagina` e já terminou
    de carregar? False também no meio da recarga."""
    try:
        return bool(page.evaluate("() => document.readyState === 'complete' && !window.__amigoMarca"))
    except Exception:
        return False


@cronometrado("espera: recarga da página (postback)")
def _aguardar_recarga(page: "Page", timeout: int) -> bool:
    """Espera a marca de `_marcar_pagina` sumir com a página já carregada
    ("complete"). Retorna False se a página não recarregou no prazo."""
    prazo = time.monotonic() + (timeout / 1000)
    while time.monotonic() < prazo:
        if page.is_closed():
            return True  # o clique fechou a janela: nada mais a esperar
        try:
            if page.evaluate("() => document.readyState === 'complete' && !window.__amigoMarca"):
                return True
        except Exception:
            pass  # navegação em curso: o contexto de execução foi destruído
        time.sleep(0.05)
    return False


def clicar_e_aguardar_elemento(page: "Page", seletor: str, seletor_esperado: str = None,
                               timeout: int = TIMEOUT_PADRAO_SIGEF) -> None:
    """
    Clica em `seletor` e, em vez de esperar a rede ficar ociosa
    (`networkidle` - que em telas do SIGEF com requisições em segundo
    plano fica pendurado até estourar o timeout), espera apenas o
    ELEMENTO SEGUINTE do fluxo aparecer: é ele que prova que o postback
    terminou.

    Passe `seletor_esperado=None` quando o passo seguinte já tiver a sua
    própria espera (ex: o `wait_for_selector` da mensagem de retorno do
    SIGEF) - assim nenhuma espera é feita em duplicidade.
    """
    alvo = page.locator(seletor).first
    alvo.wait_for(state="visible", timeout=timeout)
    alvo.click(timeout=timeout)

    if seletor_esperado:
        page.locator(seletor_esperado).first.wait_for(state="visible", timeout=timeout)


# Resultado da última limpeza - quem chama `limpar_formulario` costuma ignorar
# o retorno; `garantir_tela_limpa` confere no começo da linha seguinte.
_limpeza = {"falhou": False}


def marcar_tela_limpa() -> None:
    """A tela foi recolocada no estado inicial por outro caminho (ex: reaberta)."""
    _limpeza["falhou"] = False


def garantir_tela_limpa(page: "Page") -> bool:
    """
    Chamada no começo de cada linha. Se a última limpeza falhou, tenta de
    novo; False = a tela continua suja e a automação deve PARAR (a linha
    nova herdaria combo, domicílio etc. da anterior - e todas as seguintes
    cairiam no mesmo problema). Sem falha pendente, não custa nada.
    """
    if not _limpeza["falhou"]:
        return True
    log_aviso("A última limpeza da tela falhou. Tentando limpar de novo antes da próxima linha.")
    return limpar_formulario(page)


def limpar_formulario(page: "Page", timeout: int = TIMEOUT_BOTAO_LIMPAR) -> bool:
    ok = _limpar_formulario(page, timeout)
    _limpeza["falhou"] = not ok
    return ok


def _limpar_formulario(page: "Page", timeout: int = TIMEOUT_BOTAO_LIMPAR) -> bool:
    """
    Devolve o formulário ao estado inicial clicando em "Limpar", com um
    plano B para o caso de o botão não estar na tela.

    Em algumas telas do SIGEF (e depois de certos erros), a automação
    fica numa etapa em que o "Limpar" simplesmente não existe - só o
    "Voltar". Antes, isso estourava um timeout e a linha seguinte
    começava com a tela suja. Agora, SE E SOMENTE SE der timeout
    esperando o "Limpar", clica em `#btnVoltar` e tenta o "Limpar"
    novamente.

    Compartilhada por todas as automações que limpam o formulário entre
    uma linha e outra (NL, PP, ...).

    Retorna True se conseguiu limpar; False se nem pelo Voltar deu.
    """
    seletor_limpar = "img[src*='Limpar.GIF']"

    try:
        botao_limpar = page.locator(seletor_limpar).first
        botao_limpar.wait_for(state="visible", timeout=timeout)
        botao_limpar.click(timeout=timeout)
        return True
    except PlaywrightTimeoutError:
        log_aviso("Botão 'Limpar' não encontrado na tela. Tentando pelo 'Voltar'.")
    except Exception as erro:
        log_aviso(f"Não foi possível clicar em 'Limpar': {erro}")
        return False

    try:
        botao_voltar = page.locator("#btnVoltar").first
        botao_voltar.wait_for(state="visible", timeout=timeout)
        botao_voltar.click(timeout=timeout)

        botao_limpar = page.locator(seletor_limpar).first
        botao_limpar.wait_for(state="visible", timeout=timeout)
        botao_limpar.click(timeout=timeout)
        log_info("Formulário limpo após voltar para a tela anterior.")
        return True
    except Exception as erro:
        log_erro(f"Não foi possível limpar o formulário nem pelo 'Voltar': {erro}")
        return False


def aguardar_campo_com_valor_por_id(page: "Page", padrao_id: str,
                                    timeout: int = TIMEOUT_PADRAO_SIGEF) -> bool:
    """
    Espera até que exista, na tela, um campo de texto cujo `id` case com
    `padrao_id` (sem diferenciar maiúsculas) e que esteja PREENCHIDO.

    É o sinal de que um popup de pesquisa do SIGEF terminou de devolver o
    registro escolhido para a tela principal - o clique na grade dispara
    um postback, e a tela principal só fica utilizável quando ele acaba.
    A checagem é feita por JavaScript, sem depender do `id` exato (o
    SIGEF varia o sufixo do campo entre telas).

    Exemplos de uso: "NotaLancamento" (PP) e "NotaEmpenho" (NL).
    """
    inicio = time.monotonic()
    prazo = inicio + (timeout / 1000)

    while time.monotonic() < prazo:
        if campo_com_valor_por_id(page, padrao_id):
            return True
        pausa_polling(inicio)

    return False


def campo_com_valor_por_id(page: "Page", padrao_id: str) -> bool:
    """Uma consulta só (sem esperar) do critério de `aguardar_campo_com_valor_por_id`:
    há campo de texto cujo `id` casa com `padrao_id` e que está preenchido?
    False também quando a página está no meio de uma recarga."""
    try:
        return bool(page.evaluate("""
            padrao => [...document.querySelectorAll("input[type=text]")]
                .some(campo => new RegExp(padrao, "i").test(campo.id)
                               && campo.value.trim() !== "")
        """, padrao_id))
    except Exception:
        return False


def aguardar_campo_preenchido(campo, valor_esperado: str,
                              timeout: int = TIMEOUT_PADRAO_SIGEF) -> bool:
    """
    Confere se um campo terminou de receber TODO o valor digitado, antes
    de a automação seguir em frente.

    Necessário para os campos preenchidos com `press_sequentially()`: a
    digitação é tecla a tecla e as máscaras/JS do SIGEF podem atrasar (ou
    engolir) os últimos dígitos - o clique seguinte então acontecia com o
    campo pela metade.

    A comparação é feita só pelos dígitos, já que a máscara do SIGEF
    reformata o que foi digitado (ex: digitado "140000", exibido
    "1.400,00" - os dois viram "140000").
    """
    digitos_esperados = REGEX_APENAS_DIGITOS.sub("", str(valor_esperado)).lstrip("0")
    inicio = time.monotonic()
    prazo = inicio + (timeout / 1000)

    while time.monotonic() < prazo:
        try:
            digitos_na_tela = REGEX_APENAS_DIGITOS.sub("", campo.input_value()).lstrip("0")
            if digitos_na_tela == digitos_esperados:
                return True
        except Exception:
            pass
        pausa_polling(inicio)

    return False


def _combo_faz_postback(combo) -> str:
    """
    O que mudar este <select> provoca, lido do `onchange` dele:

        "nao"         -> sem `onchange`: nada recarrega, não há o que esperar;
        "recarrega"   -> AutoPostBack do ASP.NET (`__doPostBack`) ou `submit`:
                         a página inteira recarrega;
        "desconhecido"-> outro script: pode ou não recarregar (espera completa).
    """
    try:
        onchange = (combo.evaluate("el => el.getAttribute('onchange') || ''") or "").strip()
    except Exception:
        return "desconhecido"
    return _efeito_do_onchange(onchange)


def _efeito_do_onchange(onchange: str) -> str:
    """Classifica o texto do `onchange` (ver `_combo_faz_postback`)."""
    onchange = (onchange or "").strip()
    if not onchange:
        return "nao"
    if "__doPostBack" in onchange or "submit" in onchange:
        return "recarrega"
    return "desconhecido"


# Uma ida só ao navegador para tudo que a seleção precisa saber antes de
# agir (antes eram 4: visível, opção existe, valor atual, onchange).
_JS_ESTADO_COMBO = """(el, valor) => ({
    visivel: !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length),
    temOpcao: Array.from(el.options).some(o => o.value === valor),
    valor: el.value,
    onchange: el.getAttribute('onchange') || ''
})"""


def _ler_estado_combo(combo, valor: str, timeout: int):
    """`_JS_ESTADO_COMBO` num dict, ou None se a leitura falhar."""
    try:
        estado = combo.evaluate(_JS_ESTADO_COMBO, valor, timeout=timeout)
    except Exception:
        return None
    return estado if isinstance(estado, dict) else None


@cronometrado("combo: selecionar e conferir")
def selecionar_combo_com_conferencia(page: "Page", combo, valor: str, tentativas: int = 3,
                                     timeout: int = TIMEOUT_PADRAO_SIGEF) -> bool:
    """
    Seleciona uma opção de <select> pelo VALUE e CONFERE se ela ficou
    mesmo selecionada DEPOIS de a página parar de recarregar, repetindo
    enquanto necessário.

    Combos do SIGEF são montados e revalidados por postback. Havia duas
    formas de perder a seleção:
      - selecionar antes de a lista terminar de montar; e
      - selecionar no meio de um postback ainda em curso, que logo em
        seguida recarrega a tela e desfaz a escolha (era o caso do Tipo
        de Ordem Bancária, que "sumia" e a automação seguia para a
        pesquisa da conta sem tipo nenhum).

    Por isso a página é aguardada parada ANTES de selecionar - só pelo
    `readyState` (`_aguardar_calma`), sem o `networkidle`: em telas com
    requisições de fundo ele sempre ia até o teto e era a maior parte da
    demora de cada seleção; e se algo ainda mudar o combo depois, a
    conferência do valor (e a nova tentativa) cobre. DEPOIS de selecionar, a
    espera depende do combo (ver
    `_combo_faz_postback`) - antes era sempre a espera completa (rede +
    0,6s parada), o que deixava a seleção lenta mesmo em combos que não
    recarregam nada:
      - sem `onchange`: confere o valor na hora;
      - com postback: espera a página RECARREGAR de fato (marca em
        `window`) e ficar parada, e só então confere;
      - qualquer outro `onchange`: a espera completa de antes.

    `timeout` é o prazo TOTAL, somando as tentativas (antes cada tentativa
    podia gastar o prazo inteiro em cada espera - minutos num combo que
    não respondia). Só retorna True com o combo de fato no valor pedido.
    """
    prazo = time.monotonic() + (timeout / 1000)

    def restante() -> int:
        return max(1, int((prazo - time.monotonic()) * 1000))

    for _ in range(tentativas):
        if time.monotonic() >= prazo:
            break
        try:
            _aguardar_calma(page, 0.6, restante())

            estado = _ler_estado_combo(combo, valor, restante())
            if estado and estado.get("visivel") and estado.get("temOpcao"):
                atual, efeito = estado.get("valor"), _efeito_do_onchange(estado.get("onchange"))
            else:
                # Lista ainda montando (ou leitura falhou): as esperas de sempre.
                combo.wait_for(state="visible", timeout=restante())
                combo.locator(f"option[value='{valor}']").first.wait_for(state="attached", timeout=restante())
                atual, efeito = combo.input_value(), None
            if atual == valor:
                return True  # já estava selecionado, com a página parada

            if efeito is None:
                efeito = _combo_faz_postback(combo)
            if efeito == "recarrega":
                _marcar_pagina(page)
            combo.select_option(value=valor, timeout=restante())

            if efeito == "recarrega":
                if _aguardar_recarga(page, min(restante(), TIMEOUT_CLIQUE_GRADE)):
                    # A página nova ainda pode encadear outro postback.
                    _aguardar_calma(page, 0.6, restante())
                else:
                    aguardar_pagina_ociosa(page, timeout=restante())
                combo.wait_for(state="visible", timeout=restante())
            elif efeito == "desconhecido":
                aguardar_pagina_ociosa(page, timeout=restante())

            if combo.input_value() == valor:
                return True
        except Exception:
            pass

        time.sleep(0.2)

    return False


def fechar_paginas(paginas) -> None:
    """
    Fecha somente as janelas/popups que a automação abriu (ignora as
    demais abas do usuário e as que o próprio SIGEF já fechou). Evita que
    um popup órfão trave o `context.expect_page()` da linha seguinte.
    """
    for pagina in paginas:
        try:
            if pagina is not None and not pagina.is_closed():
                pagina.close()
        except Exception:
            pass




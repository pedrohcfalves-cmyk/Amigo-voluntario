# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
"SIGEF DE MENTIRA" PARA OS TESTES
=================================
Imita o pedaço do Playwright que as automações usam (navegador, abas,
campos, botões, popups), respondendo como o SIGEF responderia - sem
navegador e sem internet. Assim os testes rodam o código REAL das
automações CE, NL, PP e OB e conferem, por exemplo, que no modo simulação
o clique final de confirmar NUNCA acontece.

Tudo que a automação faz fica registrado em `SigefFalso.acoes`
(("click", seletor), ("fill", seletor, valor), ("goto", url)...).
"""
from contextlib import contextmanager

from amigo.playwright_compat import PlaywrightTimeoutError

DOMINIO = "sigef.sefin.ro.gov.br"


class SigefFalso:
    """Estado compartilhado de todas as abas/popups de 1 teste."""

    def __init__(self, ano="2027", credor_existe=True, motivos=None, recusa_justificativa="",
                 cancelar_documentos=None, motivos_cancelamento=None, recusa_cancelamento="",
                 ces_existentes=None, recusa_cancelar_ce="", erro_ce_inexistente="Despesa certificada não encontrada.",
                 naturezas=None, justificativa_nao_fecha=False, sem_botao_fechar=False,
                 fechar_nao_fecha=False, janela_teimosa=False, sem_window_close=False,
                 cliques_perdidos=0, apaga_campos_ao_perder=False, sem_resposta=False,
                 sucesso_so_por_script=False, justificativa_nao_aparece=False,
                 cpf_primeira_linha_credor=None):
        self.ano = ano
        # Pesquisa de credor: CPF da 1ª linha da grade. None = o próprio CPF
        # digitado em #txtNuCpf; outro valor simula o SIGEF listando o CPF
        # "vizinho" quando o pesquisado não é credor.
        self.cpf_primeira_linha_credor = cpf_primeira_linha_credor
        # PP Ordem Cronológica: o clique no registro devolve a NL direto para a
        # tela principal, sem abrir a tela de justificativa. Liga também o campo
        # da NL na tela principal (vazio até a NL chegar).
        self.justificativa_nao_aparece = justificativa_nao_aparece
        self.nl_na_tela_principal = False
        self.contexto = None
        self.credor_existe = credor_existe
        # PP Ordem Cronológica: códigos que o popup de motivos lista, e (se
        # preenchida) a mensagem de erro que a tela de justificativa devolve.
        self.motivos = list(motivos) if motivos is not None else ["0001", "0002", "0003", "0004", "0005", "0006"]
        self.recusa_justificativa = recusa_justificativa
        # Cancelar NL: documentos da grade da CE pesquisada (lista de dicts
        # {"indice","id","documento","valor_liquido"}), páginas da tabela de
        # motivos (lista de listas de códigos) e a mensagem de erro que o
        # "Incluir" devolve (se preenchida).
        self.cancelar_documentos = (
            cancelar_documentos if cancelar_documentos is not None
            else [{"indice": 0, "id": "chk0", "documento": f"{ano}NL131514", "valor_liquido": "5.000,00"}]
        )
        self.motivos_cancelamento = (
            motivos_cancelamento if motivos_cancelamento is not None
            else [["0001", "0002", "0004", "0014", "0015"], ["0016", "0018", "0024"]]
        )
        self.recusa_cancelamento = recusa_cancelamento
        self.motivo_cancelamento_escolhido = ""
        # Cancelar CE (apagar a CE): números (como digitados na pesquisa, ex.
        # "111") que existem no SIGEF - None = todos existem; a mensagem que a
        # pesquisa devolve para CE inexistente ("" = fica sem mensagem, só sem
        # a caixa "Inativo"); a mensagem de erro do "Confirmar" (se preenchida);
        # e os números das CE apagadas.
        self.ces_existentes = None if ces_existentes is None else {str(n) for n in ces_existentes}
        self.recusa_cancelar_ce = recusa_cancelar_ce
        self.erro_ce_inexistente = erro_ce_inexistente
        self.ces_apagadas = []
        # PP Ordem Cronológica, aba REINF: códigos que o popup de naturezas de
        # rendimento lista, a natureza clicada, e se a janela da justificativa
        # NÃO se fecha sozinha ao confirmar (só mostra a mensagem de sucesso).
        self.naturezas = list(naturezas) if naturezas is not None else ["14002", "17099"]
        self.natureza_escolhida = ""
        self.justificativa_nao_fecha = justificativa_nao_fecha
        # O botão Fechar não fecha (window.close() bloqueado) / nada fecha a janela.
        self.fechar_nao_fecha = fechar_nao_fecha
        self.janela_teimosa = janela_teimosa
        self.sem_window_close = sem_window_close
        # Confirmar da justificativa: quantos cliques o SIGEF "engole" (tela ainda
        # recarregando), se o recarregamento apaga data/texto, e se ele nunca responde.
        self.cliques_perdidos = cliques_perdidos
        self.apaga_campos_ao_perder = apaga_campos_ao_perder
        self.sem_resposta = sem_resposta
        # O SIGEF real só sinaliza o sucesso com <script>RetornarValores();</script>: sem
        # mensagem e sem fechar a janela (visto no diagnóstico de um computador real).
        self.sucesso_so_por_script = sucesso_so_por_script
        self.sem_botao_fechar = sem_botao_fechar  # a tela da justificativa não mostra o botão "Fechar"
        self.paginas_abertas = []  # todos os popups abertos (para conferir o que foi fechado)
        self.acoes = []
        self.urls_abertas = []

    def cliques(self):
        return [acao[1] for acao in self.acoes if acao[0] == "click"]

    # Respostas das telas (o que o JavaScript das automações "leria").
    def texto_motivo_cancelamento(self):
        """O que o SIGEF preenche em "Motivo do Cancelamento" depois da escolha."""
        return f"TEXTO SIGEF {self.motivo_cancelamento_escolhido}" if self.motivo_cancelamento_escolhido else ""

    def documentos_nl(self, pagina):
        if "FINCancelarLiquidacao" in pagina.url:
            return self.cancelar_documentos
        if pagina.confirmado:
            return [{"documento": f"{self.ano}NL000222", "valor_liquido": "1.400,50"}]
        return []

    def ordem_cronologica(self):
        return [{"indice": 0, "texto": f"{self.ano}NL000222 {self.ano}CE000111 1.400,50"}]

    def motivos_quebra(self):
        return [{"indice": i, "codigo": codigo, "descricao": f"{codigo} motivo de teste"}
                for i, codigo in enumerate(self.motivos)]

    def domicilios(self):
        return [{"indice": 0, "banco": "001", "agencia": "01178-9", "conta": "0000745081"}]

    def grade_ob(self):
        return [{"indice": 0, "pp": f"{self.ano}PP000333", "cpf": "529.982.247-25", "valor": "1.400,50"}]


class LocalizadorFalso:
    def __init__(self, pagina, seletor):
        self.pagina = pagina
        self.seletor = seletor
        self.indice = None

    @property
    def first(self):
        return self

    def nth(self, indice):
        # Registra qual posição da grade foi escolhida (("nth", seletor, indice)).
        self.pagina.sigef.acoes.append(("nth", self.seletor, indice))
        escolhido = LocalizadorFalso(self.pagina, self.seletor)
        escolhido.indice = indice
        return escolhido

    def locator(self, sub):
        return LocalizadorFalso(self.pagina, f"{self.seletor} {sub}")

    # ---- ações ----
    def fill(self, valor, **_kw):
        self.pagina.sigef.acoes.append(("fill", self.seletor, valor))
        self.pagina.valores[self.seletor] = valor

    def press_sequentially(self, valor, **_kw):
        self.pagina.sigef.acoes.append(("digitar", self.seletor, valor))
        self.pagina.valores[self.seletor] = valor

    def click(self, **_kw):
        if "Fechar.GIF" in self.seletor and self.pagina.sigef.sem_botao_fechar:
            raise PlaywrightTimeoutError("botão Fechar não apareceu")
        self.pagina.sigef.acoes.append(("click", self.seletor))
        self.pagina.ao_clicar(self.seletor, self.indice)

    def check(self, **_kw):
        self.pagina.sigef.acoes.append(("check", self.seletor))
        self.pagina.marcados[self.seletor] = True

    def select_option(self, value=None, *_a, **_kw):
        self.pagina.sigef.acoes.append(("select", self.seletor, value))
        self.pagina.valores[self.seletor] = value

    def wait_for(self, **_kw):
        # Cancelar CE: a caixa "Inativo" só aparece quando a pesquisa achou a CE.
        if self.seletor == "#chkFlInativo" and not self.pagina.ce_encontrada:
            raise PlaywrightTimeoutError("caixa Inativo não apareceu")
        if "Fechar.GIF" in self.seletor and self.pagina.sigef.sem_botao_fechar:
            raise PlaywrightTimeoutError("botão Fechar não apareceu")
        return None

    # ---- leituras ----
    def input_value(self, **_kw):
        if self.seletor in self.pagina.valores:
            return self.pagina.valores[self.seletor]
        return self.pagina.valor_inicial(self.seletor)

    def count(self):
        if "pagFormulario_BtnProximo" in self.seletor:
            return 1 if self.pagina.pagina_motivos < len(self.pagina.sigef.motivos_cancelamento) - 1 else 0
        if "MensagemErro" in self.seletor:
            return 1 if self.pagina.mensagem_erro else 0
        if "MensagemSucesso" in self.seletor and self.pagina.eh_popup_justificativa:
            return 1 if self.pagina.mensagem_sucesso else 0
        if "GridLink" in self.seletor and self.pagina.eh_popup_credor and not self.pagina.sigef.credor_existe:
            return 0
        return 1

    def is_visible(self):
        if "pagFormulario_BtnProximo" in self.seletor:
            return self.count() > 0
        if "MensagemErro" in self.seletor and self.pagina.mensagem_erro:
            return True
        if "MensagemSucesso" in self.seletor and self.pagina.eh_popup_justificativa:
            return bool(self.pagina.mensagem_sucesso)
        # "Não há registros a serem listados." na pesquisa de credor.
        return ("MensagemErro" in self.seletor and self.pagina.eh_popup_credor
                and not self.pagina.sigef.credor_existe)

    def is_checked(self):
        return self.pagina.marcados.get(self.seletor, False)

    def inner_text(self):
        if "MensagemErro" in self.seletor:
            return self.pagina.mensagem_erro
        if "MensagemSucesso" in self.seletor:
            return self.pagina.mensagem_sucesso
        if "GridLink" in self.seletor and self.pagina.eh_popup_credor:
            cpf = self.pagina.sigef.cpf_primeira_linha_credor
            return cpf if cpf is not None else self.pagina.valores.get("#txtNuCpf", "")
        return ""

    def evaluate(self, script, *_args):
        # O JavaScript das automações não traz o nome da tabela - ele vem do
        # seletor do locator (ex: "#dtgDocumentos").
        return self.pagina.avaliar(f"{self.seletor} {script}")


class PaginaFalsa:
    def __init__(self, sigef, url="", eh_popup_credor=False):
        self.sigef = sigef
        self.url = url
        self.valores = {}
        self.marcados = {}
        self.confirmado = False
        self.mensagem_sucesso = ""
        self.eh_popup_credor = eh_popup_credor
        self.fechada = False
        self.eh_popup_justificativa = False  # tela "Justificar Quebra da Ordem Cronológica"
        self.mensagem_erro = ""
        self.eh_popup_motivo_cancelamento = False  # tabela de motivos do Cancelar NL
        self.pagina_motivos = 0
        self.ce_encontrada = False  # Cancelar CE: a pesquisa achou a CE
        self.eh_popup_natureza = False  # popup de natureza de rendimento REINF
        self.retornar_valores = False  # a página traz o script RetornarValores();
        self.marca_viva = False  # a marca de `clicar_e_aguardar_recarga` ainda existe (a tela não recarregou)

    def locator(self, seletor):
        return LocalizadorFalso(self, seletor)

    def valor_inicial(self, seletor):
        if seletor == "#txtDeMotivoCancelLiquida":
            return self.sigef.texto_motivo_cancelamento()
        if seletor == "#txtSituacao":  # Cancelar CE: só a pesquisa que achou a CE preenche
            return "Não Liquidada" if self.ce_encontrada else ""
        if seletor == "#txtNuSeq":  # número da CE depois do "Incluir"
            return f"{self.sigef.ano}CE000111" if ("click", "#btnManutencao_BtnIncluir") in self.sigef.acoes else ""
        return ""

    def ao_clicar(self, seletor, indice=None):
        contexto = self.sigef.contexto
        if "divdtgGerarOrdemCronologica" in seletor and contexto is not None and contexto.ouvintes:
            # Clique no registro vigiado por `context.on("page")` (PP Ordem Cronológica).
            if self.sigef.justificativa_nao_aparece:
                self.sigef.nl_na_tela_principal = True
            else:
                contexto.abrir_popup_justificativa()
            return
        if self.eh_popup_natureza:
            if "dtgNatRendimento td.GridLink" in seletor and indice is not None:
                self.sigef.natureza_escolhida = self.sigef.naturezas[indice]
                self.fechada = True  # o SIGEF fecha o popup ao receber o clique
            return
        if "FINCancelarSaldoDespesaCertificada" in self.url:
            self._ao_clicar_cancelar_ce(seletor)
            return
        if self.eh_popup_motivo_cancelamento:
            if "dtgMotivoCancelamento td.GridLink" in seletor and indice is not None:
                self.sigef.motivo_cancelamento_escolhido = self.sigef.motivos_cancelamento[self.pagina_motivos][indice]
                self.fechada = True  # o SIGEF fecha o popup ao receber o clique
            elif seletor == "#pagFormulario_BtnProximo":
                self.pagina_motivos += 1
            return
        if seletor == "#btnIncluir":
            if self.sigef.recusa_cancelamento:
                self.mensagem_erro = self.sigef.recusa_cancelamento
            else:
                self.mensagem_sucesso = "Cancelamento realizado com sucesso."
            return
        if self.eh_popup_justificativa and "Fechar.GIF" in seletor:
            if not (self.sigef.fechar_nao_fecha or self.sigef.janela_teimosa):
                self.fechada = True  # o botão Fechar da tela da justificativa fecha a janela
            return
        if self.eh_popup_justificativa and seletor == "#btnConfirmar" and self.sigef.cliques_perdidos > 0:
            self.sigef.cliques_perdidos -= 1  # clique engolido: nada acontece
            if self.sigef.apaga_campos_ao_perder:
                self.valores.pop("#txtDataPublicacao_SIGEFData", None)
                self.valores.pop("#txtJustificativa", None)
            return
        if self.eh_popup_justificativa and seletor == "#btnConfirmar" and self.sigef.sem_resposta:
            self.marca_viva = False  # recarregou, mas sem mensagem nem fechamento
            return
        if self.eh_popup_justificativa and seletor == "#btnConfirmar":
            self.marca_viva = False  # a tela recarrega
            # Confirmar a justificativa: o SIGEF fecha a tela (ou recusa).
            if self.sigef.recusa_justificativa:
                self.mensagem_erro = self.sigef.recusa_justificativa
            elif self.sigef.sucesso_so_por_script:
                self.retornar_valores = True
            elif self.sigef.justificativa_nao_fecha:
                self.mensagem_sucesso = "Justificativa registrada com sucesso."
            else:
                self.fechada = True
            return
        if seletor == "#btnConfirmar":
            self.confirmado = True
        if seletor.startswith("#chk"):
            self.marcados[seletor] = True
        if seletor == "#btnConfirmar" or seletor == "#btnManutencao_BtnIncluir":
            self.mensagem_sucesso = f"Operação realizada. O número gerado foi {self.sigef.ano}PP000333."
        if seletor == "#btnManutencao_BtnIncluir":  # CE: a recarga traz o número novo no campo
            self.valores["#txtNuSeq"] = f"{self.sigef.ano}CE000111"
        if seletor == "#SIGEFBotoesManutencao_BtnIncluir":
            self.mensagem_sucesso = f"Operação realizada. O número gerado foi {self.sigef.ano}OB000444."

    def _ao_clicar_cancelar_ce(self, seletor):
        """Tela "Cancelar Saldo de Despesa Certificada" (apagar a CE)."""
        if seletor == "#btnPesquisar":
            numero = self.valores.get("#txtDespesaCertificadaNumero_SIGEFPesquisa", "")
            existe = self.sigef.ces_existentes is None or numero in self.sigef.ces_existentes
            self.ce_encontrada = existe
            self.mensagem_erro = "" if existe else self.sigef.erro_ce_inexistente
        elif seletor == "#btnConfirmar":
            if self.sigef.recusa_cancelar_ce:
                self.mensagem_erro = self.sigef.recusa_cancelar_ce
            else:
                self.mensagem_sucesso = "Operação realizada com sucesso."
                self.sigef.ces_apagadas.append(self.valores.get("#txtDespesaCertificadaNumero_SIGEFPesquisa", ""))
        elif "Limpar.GIF" in seletor:
            self._reiniciar_cancelar_ce()

    def _reiniciar_cancelar_ce(self):
        self.valores.clear()
        self.marcados.clear()
        self.ce_encontrada = False
        self.mensagem_erro = ""
        self.mensagem_sucesso = ""

    def avaliar(self, script):
        if "RetornarValores" in script:
            return self.retornar_valores
        if "__amigoMarca = true" in script:
            self.marca_viva = True
            return None
        if "__amigoMarca" in script and self.eh_popup_justificativa:
            return not self.marca_viva
        if "dtgDocumentos" in script:
            return self.sigef.documentos_nl(self)
        if "readyState" in script:
            return True
        if "input[type=text]" in script:
            return True
        if "divdtgGerarOrdemCronologica" in script:
            return self.sigef.ordem_cronologica()
        if "dtgNatRendimento" in script:
            return [{"indice": i, "codigo": c} for i, c in enumerate(self.sigef.naturezas)]
        if "dtgMotivoCancelamento" in script:
            paginas = self.sigef.motivos_cancelamento
            return [{"indice": i, "codigo": c} for i, c in enumerate(paginas[self.pagina_motivos])]
        if "dtgDados" in script:
            return self.sigef.motivos_quebra()
        if "dtgDomicilioBancario" in script:
            return self.sigef.domicilios()
        if "GridLinhaPar" in script:
            return self.sigef.grade_ob()
        if "dtgDespesaCertificada" in script or "dtgPP" in script:
            return []
        return None

    def evaluate(self, script, *args):
        if "txtNotaLancamento_SIGEFPesquisa" in script:
            # campo da NL na tela principal: modelado só quando a justificativa não aparece
            return self.sigef.nl_na_tela_principal if self.sigef.justificativa_nao_aparece else True
        if (self.sigef.justificativa_nao_aparece and "input[type=text]" in script
                and args and args[0] == "NotaLancamento"):
            return self.sigef.nl_na_tela_principal
        if script == "window.close()" and self.eh_popup_justificativa:
            if not (self.sigef.janela_teimosa or self.sigef.sem_window_close):
                self.fechada = True
            return None
        return self.avaliar(script)

    # ---- navegação/espera ----
    def goto(self, url, **_kw):
        self.sigef.acoes.append(("goto", url))
        self.sigef.urls_abertas.append(url)
        self.url = url
        if "FINCancelarSaldoDespesaCertificada" in url:
            self._reiniciar_cancelar_ce()

    def wait_for_load_state(self, *_a, **_kw):
        return None

    def wait_for_selector(self, *_a, **_kw):
        return None

    def wait_for_event(self, *_a, **_kw):
        return None

    def wait_for_timeout(self, *_a, **_kw):
        return None

    def bring_to_front(self):
        return None

    def is_closed(self):
        return self.fechada

    def close(self):
        if self.eh_popup_justificativa and self.sigef.janela_teimosa:
            return  # navegador que não consegue fechar a aba
        self.fechada = True


class _InfoPopup:
    def __init__(self, pagina):
        self.value = pagina


class ContextoFalso:
    def __init__(self, sigef):
        self.sigef = sigef
        # Uma aba do SIGEF já aberta no PORTAL do ano anterior: a automação
        # precisa navegar para a tela certa, no exercício certo.
        self.pages = [PaginaFalsa(sigef, url=f"http://{DOMINIO}/SIGEF2026/SIGEFPortal.html")]
        self.ouvintes = []
        sigef.contexto = self

    def on(self, evento, funcao):
        # Como o Playwright de verdade: grava um atributo no ouvinte (falha em
        # métodos embutidos, ex. `lista.append`).
        setattr(funcao, "_amigo_ouvinte_playwright", True)
        if evento == "page":
            self.ouvintes.append(funcao)

    def remove_listener(self, evento, funcao):
        if evento == "page" and funcao in self.ouvintes:
            self.ouvintes.remove(funcao)

    def abrir_popup_justificativa(self):
        popup = PaginaFalsa(self.sigef, url=f"http://{DOMINIO}/popup")
        popup.eh_popup_justificativa = True
        self.sigef.paginas_abertas.append(popup)
        for funcao in list(self.ouvintes):
            funcao(popup)

    def new_page(self):
        pagina = PaginaFalsa(self.sigef)
        self.pages.append(pagina)
        return pagina

    @contextmanager
    def expect_page(self, **_kw):
        # O popup que abrir agora é o de pesquisa de credor? (para simular
        # "CPF não encontrado").
        ultimo_clique = self.sigef.cliques()[-1] if self.sigef.cliques() else ""
        popup = PaginaFalsa(self.sigef, url=f"http://{DOMINIO}/popup",
                            eh_popup_credor=False)
        info = _InfoPopup(popup)
        yield info
        clique = self.sigef.cliques()[-1] if self.sigef.cliques() else ultimo_clique
        popup.eh_popup_credor = "Credor" in clique
        # Clicar no registro da grade da ordem cronológica (só no caminho
        # "Obedece") abre a tela de justificativa da quebra.
        popup.eh_popup_justificativa = "divdtgGerarOrdemCronologica" in clique
        popup.eh_popup_motivo_cancelamento = clique == 'img[alt="Pesquisa"]'
        popup.eh_popup_natureza = clique == "#txtNaturezaRendimento_BtnPesquisa"
        self.sigef.paginas_abertas.append(popup)


class NavegadorFalso:
    def __init__(self, sigef):
        self.contexts = [ContextoFalso(sigef)]


class _Chromium:
    def __init__(self, sigef):
        self.sigef = sigef

    def connect_over_cdp(self, _endereco):
        return NavegadorFalso(self.sigef)


class _PlaywrightFalso:
    def __init__(self, sigef):
        self.chromium = _Chromium(sigef)


def sync_playwright_falso(sigef):
    """Substituto de `playwright.sync_api.sync_playwright` para 1 teste."""
    @contextmanager
    def _fabrica():
        yield _PlaywrightFalso(sigef)
    return _fabrica

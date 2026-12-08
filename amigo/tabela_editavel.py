# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Tabela com cara de planilha para o modo Sem planilha: cada célula se edita
no lugar (duplo clique, Enter, F2 ou começar a digitar), Tab passa para a
próxima célula, Ctrl+V cola um bloco copiado do Excel e a última coluna
("Conferência") mostra, a cada mudança, se a linha está ✅ pronta ou o que
❗ corrigir. Só a tela: ler texto colado/.xlsx e conferir os dados fica em
`amigo.lancamento_manual`.
"""
import tkinter as tk
from tkinter import ttk

from .lancamento_manual import ajustar_celula_colada, linhas_de_texto_colado, separar_cabecalho


class TabelaEditavel(ttk.Frame):
    """`colunas` = [(chave, título, largura em px)]; `conferir(textos)` recebe
    {chave: texto} de 1 linha e devolve o texto da coluna Conferência ("" para
    linha vazia; começando com "❗" = linha com erro)."""

    LINHAS_INICIAIS = 5

    def __init__(self, pai, colunas, conferir, altura: int = 8,
                 cor_grade: str = "#3a4656", cor_celula: str = "#ffcc66"):
        super().__init__(pai)
        # O Treeview não desenha bordas de célula nem destaca 1 célula só:
        # linhas finas (grade) e uma moldura grossa (célula atual) são
        # quadros de 1-3px posicionados por cima dele.
        self._cor_grade, self._cor_celula = cor_grade, cor_celula
        self._linhas_grade = []
        self._moldura = []
        self._grade_agendada = False
        self.chaves = [chave for chave, _t, _l in colunas]
        self.titulos = {chave: titulo for chave, titulo, _l in colunas}
        self._conferir_linha = conferir
        self._todas = ["numero"] + self.chaves + ["conferencia"]
        self._contador = 0
        self._coluna = 0          # coluna atual (índice em self.chaves)
        self._editor = None       # (Entry, iid, coluna) enquanto edita

        quadro = ttk.Frame(self)
        quadro.pack(fill="both", expand=True)
        self.arvore = ttk.Treeview(quadro, columns=self._todas, show="headings",
                                   height=altura, selectmode="extended")
        self.arvore.heading("numero", text="Nº", anchor="w")
        self.arvore.column("numero", width=50, minwidth=50, stretch=False, anchor="w")
        for chave, titulo, largura in colunas:
            self.arvore.heading(chave, text=titulo, anchor="w")
            self.arvore.column(chave, width=largura, minwidth=60, anchor="w")
        self.arvore.heading("conferencia", text="Conferência", anchor="w")
        self.arvore.column("conferencia", width=320, minwidth=120, anchor="w")
        rolagem = ttk.Scrollbar(quadro, orient="vertical", command=self._rolar)
        self.arvore.configure(yscrollcommand=lambda *a: (rolagem.set(*a), self._agendar_grade()))
        self.arvore.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")

        self.rotulo_celula = ttk.Label(self, text="")
        self.rotulo_celula.pack(anchor="w", pady=(6, 0))

        self.arvore.bind("<ButtonRelease-1>", self._ao_clicar)
        self.arvore.bind("<Double-1>", self._ao_duplo_clique)
        self.arvore.bind("<<TreeviewSelect>>", lambda _e: self._mostrar_celula())
        self.arvore.bind("<Return>", lambda _e: self.editar())
        self.arvore.bind("<F2>", lambda _e: self.editar())
        self.arvore.bind("<Left>", lambda _e: self._mover_coluna(-1))
        self.arvore.bind("<Right>", lambda _e: self._mover_coluna(1))
        self.arvore.bind("<Delete>", lambda _e: self.limpar_celulas())
        self.arvore.bind("<Control-v>", lambda _e: self.colar())
        self.arvore.bind("<Control-V>", lambda _e: self.colar())
        self.arvore.bind("<Key>", self._ao_digitar)
        self.arvore.bind("<MouseWheel>", lambda _e: self.fechar_editor())
        self.arvore.bind("<Configure>", lambda _e: self._agendar_grade(), add="+")
        self.arvore.bind("<ButtonRelease-1>", lambda _e: self._agendar_grade(), add="+")  # largura de coluna
        self.arvore.bind("<<TreeviewSelect>>", lambda _e: self._agendar_grade(), add="+")
        self._moldura = [self._quadro_por_cima(self._cor_celula) for _ in range(4)]

        for _ in range(self.LINHAS_INICIAIS):
            self.adicionar_linha()
        self._mostrar_celula()

    # ---- dados ----
    def _valores(self, iid) -> dict:
        valores = self.arvore.item(iid, "values")
        return {chave: str(valores[i + 1]) if i + 1 < len(valores) else ""
                for i, chave in enumerate(self.chaves)}

    def _vazia(self, iid) -> bool:
        return not any(v.strip() for v in self._valores(iid).values())

    def linhas(self):
        """[(iid, {chave: texto})] das linhas com algum texto, na ordem da tela."""
        self.fechar_editor()
        return [(iid, self._valores(iid)) for iid in self.arvore.get_children() if not self._vazia(iid)]

    def contar(self):
        """(linhas com texto, linhas com ❗) pela coluna Conferência - sem
        fechar a célula que está sendo editada."""
        conferencias = [str(self.arvore.set(iid, "conferencia")) for iid in self.arvore.get_children()]
        return sum(1 for c in conferencias if c), sum(1 for c in conferencias if c.startswith("❗"))

    def tem_texto(self) -> bool:
        return bool(self.linhas())

    def adicionar_linha(self, valores: dict = None, conferir: bool = True) -> str:
        self._contador += 1
        iid = f"l{self._contador}"
        self.arvore.insert("", "end", iid=iid, values=[""] * len(self._todas))
        if valores:
            for chave, texto in valores.items():
                if chave in self.chaves:
                    self.arvore.set(iid, chave, texto)
        self._renumerar()
        if conferir:
            self._conferir(iid)
        return iid

    def remover(self, iids) -> None:
        self.fechar_editor()
        for iid in iids:
            if self.arvore.exists(iid):
                self.arvore.delete(iid)
        self._garantir_linha_vazia()
        self._renumerar()

    def remover_selecionadas(self) -> int:
        selecao = list(self.arvore.selection())
        self.remover(selecao)
        return len(selecao)

    def limpar(self) -> None:
        self.remover(self.arvore.get_children())
        for _ in range(self.LINHAS_INICIAIS - 1):
            self.adicionar_linha()

    def _renumerar(self) -> None:
        for numero, iid in enumerate(self.arvore.get_children(), start=1):
            self.arvore.set(iid, "numero", numero)

    def _garantir_linha_vazia(self) -> None:
        """Sempre sobra 1 linha vazia no fim, para continuar digitando."""
        filhos = self.arvore.get_children()
        if not filhos or not self._vazia(filhos[-1]):
            self.adicionar_linha()

    def _conferir(self, iid) -> None:
        texto = self._conferir_linha(self._valores(iid))
        self.arvore.set(iid, "conferencia", texto)
        tag = "erro" if texto.startswith("❗") else ("ok" if texto else "")
        self.arvore.item(iid, tags=(tag,) if tag else ())

    def _gravar(self, iid, chave, texto) -> None:
        self.arvore.set(iid, chave, texto)
        self._conferir(iid)
        self._garantir_linha_vazia()

    def primeira_com_erro(self):
        return next((iid for iid in self.arvore.get_children()
                     if str(self.arvore.set(iid, "conferencia")).startswith("❗")), None)

    def selecionar(self, iid, coluna: int = None) -> None:
        if coluna is not None:
            self._coluna = coluna
        self.arvore.selection_set(iid)
        self.arvore.focus(iid)
        self.arvore.see(iid)
        self.arvore.focus_set()
        self._mostrar_celula()

    # ---- célula atual ----
    def _linha_atual(self):
        iid = self.arvore.focus()
        if not iid:
            filhos = self.arvore.get_children()
            iid = filhos[0] if filhos else self.adicionar_linha()
        return iid

    def _mostrar_celula(self) -> None:
        iid = self.arvore.focus()
        if not iid:
            self.rotulo_celula.config(
                text="Clique numa célula para começar. Ctrl+V cola um bloco copiado do Excel.")
            return
        numero = self.arvore.index(iid) + 1
        self.rotulo_celula.config(
            text=f"Célula: linha {numero} › {self.titulos[self.chaves[self._coluna]]}    "
                 "(Enter ou F2 edita • setas mudam de célula • Tab passa para a próxima ao editar • "
                 "Delete apaga • Ctrl+V cola do Excel)")

    def _mover_coluna(self, passo: int):
        self._coluna = max(0, min(len(self.chaves) - 1, self._coluna + passo))
        self._mostrar_celula()
        self._agendar_grade()
        return "break"

    # ---- grade e moldura da célula atual ----
    def _agendar_grade(self) -> None:
        if not self._grade_agendada:
            self._grade_agendada = True
            self.after_idle(self._desenhar_grade)

    def _quadro_por_cima(self, cor: str) -> tk.Frame:
        """Linha da grade/moldura: o clique nela vai para a tabela embaixo."""
        quadro = tk.Frame(self.arvore, background=cor)
        for sequencia in ("<Button-1>", "<ButtonRelease-1>", "<Double-1>"):
            quadro.bind(sequencia, lambda e, q=quadro, s=sequencia: self.arvore.event_generate(
                s, x=e.x + q.winfo_x(), y=e.y + q.winfo_y()))
        return quadro

    def _linha_grade(self, indice: int) -> tk.Frame:
        while indice >= len(self._linhas_grade):
            self._linhas_grade.append(self._quadro_por_cima(self._cor_grade))
        return self._linhas_grade[indice]

    def _desenhar_grade(self) -> None:
        self._grade_agendada = False
        if not self.arvore.winfo_exists():
            return
        usadas = 0
        visiveis = [caixa for caixa in (self.arvore.bbox(iid) for iid in self.arvore.get_children()) if caixa]
        if visiveis:
            topo = visiveis[0][1]
            fundo = visiveis[-1][1] + visiveis[-1][3]
            x = 0
            for coluna in self._todas[:-1]:  # entre as colunas
                x += int(self.arvore.column(coluna, "width"))
                self._linha_grade(usadas).place(x=x - 1, y=topo, width=1, height=fundo - topo)
                usadas += 1
            for _x, y, _l, altura in visiveis:  # embaixo de cada linha
                self._linha_grade(usadas).place(x=0, y=y + altura - 1, relwidth=1, height=1)
                usadas += 1
        for linha in self._linhas_grade[usadas:]:
            linha.place_forget()

        iid = self.arvore.focus()
        caixa = self.arvore.bbox(iid, self.chaves[self._coluna]) if iid else ""
        if not caixa:
            for lado in self._moldura:
                lado.place_forget()
            return
        x, y, largura, altura = caixa
        g = 3  # espessura da moldura
        posicoes = [
            dict(x=x - 1, y=y - 1, width=largura + 2, height=g),               # em cima
            dict(x=x - 1, y=y + altura - g + 1, width=largura + 2, height=g),  # embaixo
            dict(x=x - 1, y=y - 1, width=g, height=altura + 2),                # esquerda
            dict(x=x + largura - g + 1, y=y - 1, width=g, height=altura + 2),  # direita
        ]
        for lado, posicao in zip(self._moldura, posicoes):
            lado.place(**posicao)
            lado.lift()  # por cima da caixa de edição também

    def _coluna_do_x(self, x):
        identificador = self.arvore.identify_column(x)  # "#1" = Nº
        try:
            nome = self._todas[int(identificador.lstrip("#")) - 1]
        except (ValueError, IndexError):
            return None
        return self.chaves.index(nome) if nome in self.chaves else None

    def _ao_clicar(self, evento):
        coluna = self._coluna_do_x(evento.x)
        if coluna is not None:
            self._coluna = coluna
        self._mostrar_celula()
        self._agendar_grade()

    def _ao_duplo_clique(self, evento):
        iid, coluna = self.arvore.identify_row(evento.y), self._coluna_do_x(evento.x)
        if iid and coluna is not None:
            self._coluna = coluna
            self.editar(iid)
        return "break"

    def _ao_digitar(self, evento):
        controle = evento.state & 0x4
        if evento.char and evento.char.isprintable() and not controle:
            self.editar(texto_inicial=evento.char)
            return "break"
        return None

    # ---- edição no lugar ----
    def editar(self, iid=None, texto_inicial: str = None):
        self.fechar_editor()
        iid = iid or self._linha_atual()
        chave = self.chaves[self._coluna]
        self.arvore.see(iid)
        self.arvore.update_idletasks()
        caixa = self.arvore.bbox(iid, chave)
        if not caixa:
            return "break"
        x, y, largura, altura = caixa
        entrada = ttk.Entry(self.arvore)  # sem StringVar: uma variável local seria coletada e a caixa esvaziaria
        entrada.insert(0, self.arvore.set(iid, chave) if texto_inicial is None else texto_inicial)
        entrada.place(x=x, y=y, width=largura, height=altura)
        entrada.focus_set()
        entrada.icursor("end")
        if texto_inicial is None:
            entrada.select_range(0, "end")
        self._editor = (entrada, iid, self._coluna)
        self._agendar_grade()
        self.arvore.selection_set(iid)
        self.arvore.focus(iid)
        self._mostrar_celula()
        entrada.bind("<Return>", lambda _e: self._fechar_e_ir(1, 0))
        entrada.bind("<KP_Enter>", lambda _e: self._fechar_e_ir(1, 0))
        entrada.bind("<Down>", lambda _e: self._fechar_e_ir(1, 0))
        entrada.bind("<Up>", lambda _e: self._fechar_e_ir(-1, 0))
        entrada.bind("<Tab>", lambda _e: self._fechar_e_ir(0, 1, editar=True))
        entrada.bind("<Shift-Tab>", lambda _e: self._fechar_e_ir(0, -1, editar=True))
        entrada.bind("<ISO_Left_Tab>", lambda _e: self._fechar_e_ir(0, -1, editar=True))
        entrada.bind("<Escape>", lambda _e: self._cancelar_edicao())
        entrada.bind("<FocusOut>", lambda _e: self.fechar_editor())
        entrada.bind("<Control-v>", self._colar_no_editor)
        entrada.bind("<Control-V>", self._colar_no_editor)
        return "break"

    def fechar_editor(self, salvar: bool = True) -> None:
        if self._editor is None:
            return
        entrada, iid, coluna = self._editor
        self._editor = None
        texto = entrada.get()
        entrada.destroy()
        if salvar and self.arvore.exists(iid):
            self._gravar(iid, self.chaves[coluna], texto.strip())

    def _cancelar_edicao(self):
        self.fechar_editor(salvar=False)
        self.arvore.focus_set()
        return "break"

    def _fechar_e_ir(self, linhas: int, colunas: int, editar: bool = False):
        if self._editor is None:
            return "break"
        iid, coluna = self._editor[1], self._editor[2]
        self.fechar_editor()
        filhos = list(self.arvore.get_children())
        indice = filhos.index(iid) if iid in filhos else 0
        coluna += colunas
        if coluna >= len(self.chaves):      # Tab na última coluna: próxima linha
            coluna, linhas = 0, 1
        elif coluna < 0:
            coluna, linhas = len(self.chaves) - 1, -1
        indice = max(0, indice + linhas)
        while indice >= len(filhos):
            filhos.append(self.adicionar_linha())
        self.selecionar(filhos[indice], coluna)
        if editar:
            self.editar(filhos[indice])
        return "break"

    def _rolar(self, *argumentos):
        self.fechar_editor()  # a caixa de edição não acompanha a rolagem
        self.arvore.yview(*argumentos)

    # ---- apagar e colar ----
    def limpar_celulas(self):
        """Delete: apaga a célula atual nas linhas selecionadas."""
        chave = self.chaves[self._coluna]
        for iid in self.arvore.selection():
            self.arvore.set(iid, chave, "")
            self._conferir(iid)
        return "break"

    def _colar_no_editor(self, _evento):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return "break"
        if "\t" in texto or "\n" in texto.strip("\r\n"):
            self.fechar_editor(salvar=False)  # bloco de várias células: cola na tabela
            self.colar(texto)
            return "break"
        return None  # 1 valor só: colagem normal dentro da caixa

    def colar(self, texto: str = None):
        if texto is None:
            try:
                texto = self.clipboard_get()
            except tk.TclError:
                return "break"
        self.inserir_linhas(linhas_de_texto_colado(texto))
        return "break"

    def inserir_linhas(self, linhas, a_partir_da_celula: bool = True) -> int:
        """Põe as linhas na tabela e devolve quantas entraram. Com títulos
        reconhecidos na 1ª linha (CPF, Empenho, Valor...), cada coluna vai para o
        lugar certo e as linhas entram depois da última preenchida. Sem títulos,
        cola pela posição a partir da célula atual, como no Excel."""
        self.fechar_editor()
        mapa, dados = separar_cabecalho(linhas)
        if not dados:
            return 0
        filhos = list(self.arvore.get_children())
        if mapa is None and a_partir_da_celula:
            inicio, coluna0 = (filhos.index(self._linha_atual()), self._coluna)
            mapa_linha = lambda linha: {self.chaves[coluna0 + i]: v for i, v in enumerate(linha)
                                        if coluna0 + i < len(self.chaves)}
        else:
            preenchidas = [i for i, iid in enumerate(filhos) if not self._vazia(iid)]
            inicio = preenchidas[-1] + 1 if preenchidas else 0
            if mapa is None:
                mapa = {i: chave for i, chave in enumerate(self.chaves)}
            mapa_linha = lambda linha: {campo: linha[i] for i, campo in mapa.items() if i < len(linha)}
        for deslocamento, linha in enumerate(dados):
            indice = inicio + deslocamento
            while indice >= len(filhos):
                filhos.append(self.adicionar_linha(conferir=False))
            iid = filhos[indice]
            for chave, texto in mapa_linha(linha).items():
                self.arvore.set(iid, chave, ajustar_celula_colada(chave, texto))
            self._conferir(iid)
        self._garantir_linha_vazia()
        self.selecionar(filhos[inicio])
        return len(dados)

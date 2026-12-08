# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
INTERFACE GRÁFICA (Tkinter)
=============================
Aplicativo com janela, para quem prefere não usar o terminal. Reaproveita
TODA a lógica já existente (amigo.automacoes, amigo.excel, amigo.colunas,
amigo.config) sem alterar nenhuma delas - a GUI só chama essas mesmas
funções a partir de botões e formulários, em vez de input() no terminal.

Tema visual: preto + azul escuro, com fontes maiores que o padrão do
Windows e instruções em português simples em cada aba - pensado para
quem não está acostumado a usar computador (ex: pessoas idosas).

Ponto de entrada: `main_gui.py`, na raiz do projeto, chama `iniciar()`.
"""
import ctypes
import os
import queue
import sys
import threading
import tkinter as tk
import traceback
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from . import NOME_APP, __version__
from . import acessibilidade, diagnostico, execucao
from . import confirmacao as conferencia
from .automacoes import PROGRAMAS
from .colunas import (
    CAMPOS_COLUNAS_AVANCADAS,
    CAMPOS_COLUNAS_BASICAS,
    CAMPOS_COLUNAS_ENCADEADAS,
    COLUNAS_PADRAO,
    NOMES_CURTOS_COLUNAS,
    _detectar_colisoes,
    aplicar_colunas,
)
from .config import LIMITE_NUMERO_DOCUMENTO, carregar_configuracoes
from .constantes import ano_do_exercicio
from .config_io import salvar_configuracoes
from . import cancelar_nl as cancelar_nl_cfg
from . import ordem_cronologica as ordem_cron
from .estatisticas import (
    CATEGORIAS_ESTATISTICAS,
    calcular_estatisticas,
    obter_tempos_manuais,
    salvar_tempos_manuais,
)
from .excel import conectar_planilha, ler_dados, listar_abas, listar_planilhas_abertas, recarregar_dados
from .lancamento_manual import (
    ETAPAS,
    NOMES_ETAPAS,
    PADRONIZADORES_CANCELAMENTO,
    config_para_cancelamento,
    executar_cadeia,
    executar_cancelamento,
    executar_cancelamento_ce,
    linhas_de_xlsx,
    montar_item,
    montar_item_cancelamento,
    montar_item_cancelamento_ce,
    CHAVE_CONFIG_PARAMETROS_MANUAL,
    CHAVE_PP_ORDEM_CRONOLOGICA_MANUAL,
    CHAVE_OB_UNITARIA_MANUAL,
    aviso_mes_referencia,
    config_para_lancamento_manual,
    montar_parametros_manuais,
    padronizar_parametro_manual,
    parametros_manuais_salvos,
    texto_resultados,
)
from .log import adicionar_ouvinte, log_aviso, log_erro, log_info, log_sucesso, remover_ouvinte
from .navegador import abrir_chrome_depuracao
from .tabela_editavel import TabelaEditavel
from .observacoes import (
    CHAVES_CONFIG_OBSERVACAO,
    LIMITE_AVISO_CARACTERES,
    NOMES_OBSERVACAO,
    TEXTO_PADRAO_OBSERVACAO,
    TIPOS_OBSERVACAO,
    aplicar_marcacoes,
)
from .relatorio import (
    CATEGORIAS_PRINCIPAIS,
    formatar_duracao,
    meses_disponiveis,
    registrar_execucao,
    resumo_mes,
)
from .setup_dependencias import instalar_dependencias, verificar_pendencias

# Agrupamento dos botões de automação na aba "Automações" - mesma ordem e
# nomes de amigo.automacoes.PROGRAMAS, só organizados por etapa da cadeia
# CE -> NL -> PP -> Raspar contas -> OB.
GRUPOS_AUTOMACOES = [
    ("CE - Despesa Certificada", [1, 2, 13]),
    ("NL - Nota de Lançamento", [3, 4, 12]),
    ("PP - Preparação de Pagamento", [5, 6, 11]),
    ("Conferir contas (Raspar contas)", [7]),
    ("OB - Ordem Bancária", [8, 14, 9, 10]),
]

# Frase curta embaixo do título de cada etapa (o que ela faz, em
# português simples) - na mesma ordem de GRUPOS_AUTOMACOES.
DESCRICOES_GRUPOS_AUTOMACOES = {
    "CE - Despesa Certificada": "Lança a despesa de cada pessoa no SIGEF e anota o número da CE na planilha. O \"Apagar CE\" cancela a CE já anotada na planilha (a célula da CE não é apagada: o resultado vai para a coluna de resultado do Apagar CE).",
    "NL - Nota de Lançamento": "Liquida a despesa (usa a CE já anotada) e anota o número da NL. O \"Cancelar NL\" cancela a NL já anotada (motivo e observação nos Parâmetros).",
    "PP - Preparação de Pagamento": "Prepara o pagamento (usa a CE e a NL) conferindo banco, agência e conta. A versão \"Ordem Cronológica\" justifica a quebra da ordem (motivo e texto nos Parâmetros).",
    "Conferir contas (Raspar contas)": "Confere se o banco, a agência e a conta do SIGEF são os mesmos da planilha.",
    "OB - Ordem Bancária": "Gera a Ordem Bancária: \"em lote\" junta até 30 PPs em cada OB; \"unitária\" faz 1 OB para cada PP. As duas conferem PP, CPF e valor antes de incluir.",
}

# Texto do botão (com ícone) e a explicação que aparece ao passar o mouse,
# por número de automação (mesmos números de amigo.automacoes.PROGRAMAS -
# o NOME da automação, usado no Relatório, continua o mesmo).
BOTOES_AUTOMACOES = {
    1: ("▶  Fazer CE", "Lança uma CE nova no SIGEF para cada linha da planilha e anota o número dela."),
    2: ("🔎  Buscar CE já feita", "Use quando a CE JÁ foi lançada antes: o programa só procura o número dela no SIGEF e anota na planilha. Não lança nada novo."),
    3: ("▶  Fazer NL", "Liquida cada despesa usando a CE anotada na planilha, e anota o número da NL."),
    4: ("🔎  Buscar NL já feita", "Use quando a NL JÁ foi gerada: só procura o número dela no SIGEF e anota na planilha."),
    5: ("▶  Fazer PP", "Prepara o pagamento usando a CE e a NL da planilha. Se o SIGEF recusar, o motivo é anotado no lugar do número."),
    13: ("🗑  Apagar CE", "Apaga a CE anotada em cada linha da planilha (cancela o saldo da despesa certificada). Se o SIGEF não achar a CE ou recusar, nada é apagado e o motivo vai para a coluna de resultado do Apagar CE."),
    12: ("🚫  Cancelar NL", "Cancela a NL de cada linha usando a CE, a NL e o valor da planilha. Só cancela se a NL e o valor líquido no SIGEF conferirem; o resultado vai para a coluna de resultado do Cancelar NL. Motivo e observação: Parâmetros > Cancelar NL."),
    11: ("▶  Fazer PP (Ordem Cronológica)", "Igual à Fazer PP, mas pelo caminho \"Obedece Ordem Cronológica\": justifica a quebra da ordem com o motivo, a Data e o texto definidos em Parâmetros > PP Ordem Cronológica e, antes de confirmar, preenche a aba REINF (natureza do rendimento dos Parâmetros e motivo de não retenção do IRRF 9)."),
    6: ("🔎  Buscar PP já feita", "Use quando a PP JÁ foi gerada: só procura o número dela e confere CE, NL e valor."),
    7: ("🔎  Conferir contas", "Confere banco, agência e conta gravados no SIGEF e escreve 'Igual' ou 'Diferente' na planilha."),
    8: ("▶  Ordem Bancária em lote", "Gera as Ordens Bancárias em lotes de até 30 PPs (1 OB para cada 30) e anota o número da OB de cada linha."),
    14: ("▶  Ordem Bancária unitária", "Igual à em lote, mas gera 1 OB para cada PP (1 linha da planilha = 1 OB), com as mesmas conferências de PP, CPF e valor."),
    9: ("⏳  Buscar OB (em breve)", "Ainda não está pronta - clicar não faz nada no SIGEF."),
    10: ("⏳  Confirmar OB (em breve)", "Ainda não está pronta - clicar não faz nada no SIGEF."),
}

# Colunas da tabela "② Dados das pessoas" da aba Sem planilha: (campo,
# título, largura). A ordem é a ordem na tela e a de colar sem títulos.
COLUNAS_TABELA_MANUAL = [
    ("cpf", "CPF", 160),
    ("ne", "Nota de Empenho", 175),
    ("valor", "Valor", 130),
    ("banco", "Banco", 95),
    ("agencia", "Agência", 115),
    ("conta", "Conta", 130),
]
TITULOS_CAMPOS_MANUAL = {campo: titulo for campo, titulo, _largura in COLUNAS_TABELA_MANUAL}

# Os 5 passos da trilha no topo da aba Sem planilha (1 por cartão ① a ⑤).
PASSOS_MANUAL = [("⚙", "Preparar"), ("👥", "Pessoas"), ("📋", "Lista"), ("▶", "Lançar"), ("📊", "Resultados")]

# As 2 OBs do Sem planilha: (valor guardado, nome, explicação).
OPCOES_OB_MANUAL = [
    ("", "Ordem Bancária em lote", "Junta até 30 PPs numa OB"),
    ("sim", "Ordem Bancária unitária", "1 OB para cada PP"),
]

# As 2 PPs que o Sem planilha sabe fazer: (valor guardado, nome, explicação).
OPCOES_PP_MANUAL = [
    ("", "PP normal", "A de sempre (\"Não obedece ordem cronológica\")"),
    ("sim", "PP Ordem Cronológica", "Obedece a ordem e justifica a quebra"),
]

# Campos do cancelamento de NL (Sem planilha): (campo, título, exemplo).
CAMPOS_TELA_CANCELAMENTO = [
    ("ce", "📄  CE da NL", "Ex: 2026CE000111 - ou só o número: 111"),
    ("nl", "🧾  NL a cancelar", "Ex: 2026NL131514 - ou só o número: 131514"),
    ("valor", "💰  Valor líquido da NL", "Ex: 5000 = R$ 5.000,00  •  1400,50 = R$ 1.400,50"),
]
TITULOS_CAMPOS_CANCELAMENTO = {campo: titulo for campo, titulo, _dica in CAMPOS_TELA_CANCELAMENTO}

# Parâmetros próprios da aba "Lançamento Manual" - os mesmos 3 da aba
# "Parâmetros" (mesmos exemplos), mas guardados separados.
CAMPOS_PARAMETROS_MANUAL = [
    ("data", "📅  Data", "Ex: 30062026 ou 30/06/2026"),
    ("processo", "📁  Processo", "Processo do Amigo Voluntário. Ex: 0029.037004/2026-72"),
    ("mes_referencia", "🗓  Mês referência", "Ex: 06/2026 - sempre o mês anterior"),
]
TITULOS_PARAMETROS_MANUAL = {chave: titulo for chave, titulo, _dica in CAMPOS_PARAMETROS_MANUAL}

# ----------------------------------------------------------------------
# TEMA VISUAL (interface nova): escuro, calmo e com bastante respiro.
#
# Camadas de cor, da mais funda para a mais clara:
#   menu lateral (COR_LATERAL) -> fundo das telas (COR_FUNDO) -> cartões
#   (COR_CARTAO) -> caixas de digitar (COR_CAMPO, mais escuras que o
#   cartão, para "afundar" e mostrar onde se escreve).
# Um único azul forte (COR_AZUL_CLARO) marca a ação principal de cada tela;
# o resto dos botões é discreto (COR_BOTAO) para não disputar atenção.
#
# "clam" é o único tema ttk que aceita customização completa de cores no
# Windows - os temas nativos ("vista"/"xpnative") ignoram a maior parte
# das cores configuradas abaixo.
# ----------------------------------------------------------------------
# Escala da tela (1.0 = 100% no Windows; 1.25 = 125%; 1.5 = 150%...).
# Calculada em `_aplicar_tema_escuro`, quando a janela já existe. Tudo que é
# medido em PIXELS (margens, largura do menu, altura das linhas das
# tabelas) passa por `px()`, para crescer junto com as letras - senão, com
# o Windows em 125%/150%, as letras cresceriam e os espaços não, e a tela
# ficaria apertada.
ESCALA = 1.0


def px(valor):
    """Converte pixels "de 100%" para a escala real da tela. Aceita um
    número ou uma tupla de números (ex: padding)."""
    if isinstance(valor, (tuple, list)):
        return tuple(px(v) for v in valor)
    return int(round(valor * ESCALA))


COR_LATERAL = "#0a0e13"            # menu lateral (o mais escuro)
COR_FUNDO = "#0f141a"              # fundo das telas
COR_CARTAO = "#161d26"             # cartões (blocos de conteúdo)
COR_CAMPO = "#0c1117"              # caixas de digitar e tabelas
COR_BORDA = "#27313d"              # bordas sutis
COR_PAINEL_CLARO = "#1d2631"       # destaque suave (fundo da trilha da barra, botão desligado)
COR_BOTAO = "#233041"              # botão comum
COR_BOTAO_HOVER = "#2e3e53"        # botão comum com o mouse em cima
COR_MENU_ATIVO = "#1a2940"         # item do menu lateral selecionado
COR_AZUL = "#1f4e8c"               # azul escuro (seleção em tabelas/listas)
COR_AZUL_CLARO = "#4c9aff"         # azul vivo: ação principal, títulos de destaque, foco
COR_AZUL_HOVER = "#6aabff"         # azul principal com o mouse em cima
COR_TEXTO = "#eef2f7"              # texto principal
COR_TEXTO_SECUNDARIO = "#9aa9ba"   # texto de apoio (explicações, dicas)
COR_TEXTO_APAGADO = "#66768a"      # títulos de grupo do menu, textos bem secundários
COR_VERDE = "#3ddc84"              # deu certo
COR_VERMELHO = "#ff6b6b"           # erro / corrigir
COR_AMARELO = "#ffcc66"            # atenção
COR_SIMULACAO = "#3a2e05"          # fundo da faixa "modo simulação ligado"

FAMILIA_FONTE = "Segoe UI"
FONTE_TITULO = (FAMILIA_FONTE, 22, "bold")
FONTE_SECAO = (FAMILIA_FONTE, 15, "bold")
FONTE_SUBTITULO = (FAMILIA_FONTE, 13, "bold")
FONTE_TEXTO = (FAMILIA_FONTE, 12)
FONTE_TEXTO_NEGRITO = (FAMILIA_FONTE, 12, "bold")
FONTE_BOTAO = (FAMILIA_FONTE, 12, "bold")
FONTE_BOTAO_PRINCIPAL = (FAMILIA_FONTE, 13, "bold")
FONTE_MENU = (FAMILIA_FONTE, 13)
FONTE_MENU_ATIVO = (FAMILIA_FONTE, 13, "bold")
FONTE_GRUPO_MENU = (FAMILIA_FONTE, 10, "bold")
FONTE_NUMERO_GRANDE = (FAMILIA_FONTE, 24, "bold")
FONTE_LOG = ("Consolas", 11)
FONTE_DICA = (FAMILIA_FONTE, 11)
FONTE_DICA_NEGRITO = (FAMILIA_FONTE, 11, "bold")
FONTE_MARCA = (FAMILIA_FONTE, 20, "bold")
FONTE_DIREITOS = (FAMILIA_FONTE, 9)

ESTILO_ENTRADA_NORMAL = "TEntry"
ESTILO_ENTRADA_CONFLITO = "Conflito.TEntry"

# Cor/texto usados para colorir cada linha do painel de mensagens (log) de
# acordo com o nível (o mesmo "nivel" que amigo/log.py passa para os
# ouvintes).
PREFIXOS_NIVEL_LOG = {
    "sucesso": "✅",
    "erro": "❗",
    "aviso": "⚠",
    "info": "•",
}
CORES_NIVEL_LOG = {
    "sucesso": COR_VERDE,
    "erro": COR_VERMELHO,
    "aviso": COR_AMARELO,
    "info": COR_TEXTO,
}

# Estilos de rótulo/quadro que ganham uma "cópia" com fundo de cartão
# ("Cartao.<estilo>") - usada automaticamente para tudo que estiver dentro
# de um `Cartao` (ver `_ajustar_cartoes` e `_estilo`).
ESTILOS_COM_VERSAO_CARTAO = [
    "TLabel", "TFrame", "Titulo.TLabel", "Subtitulo.TLabel", "Instrucao.TLabel",
    "Sucesso.TLabel", "Erro.TLabel", "Aviso.TLabel", "Dica.TLabel", "DicaOk.TLabel",
    "DicaAviso.TLabel", "DicaErro.TLabel", "Campo.TLabel", "Secao.TLabel",
    "NumeroGrande.TLabel", "NumeroGrandeOk.TLabel", "Link.TButton",
    "TRadiobutton", "TCheckbutton",
]


# Contorno de foco do teclado bem visível (ver amigo/acessibilidade.py).
FOCO_VISIVEL = True
# Tamanho das letras escolhido em Acessibilidade (1.0 = 100%): o menu
# lateral, que tem largura fixa, cresce junto para os textos não cortarem.
FATOR_TEXTO = 1.0

# Mensagens do painel: acima disso, as mais antigas saem (a janela não
# fica lenta depois de horas de automação).
LIMITE_LINHAS_LOG = 4000
# Quantos itens da fila de mensagens são tratados por vez (o resto fica
# para a próxima volta, para a janela continuar respondendo).
ITENS_FILA_POR_VOLTA = 400


def _aplicar_acessibilidade(prefs: dict) -> None:
    """
    Aplica as preferências de acessibilidade nas cores e letras do tema.
    Precisa rodar ANTES de `_aplicar_tema_escuro` e de montar as telas:
    todas as telas leem estas constantes na hora de se desenhar.
    """
    global FOCO_VISIVEL, CORES_NIVEL_LOG, FATOR_TEXTO
    modulo = globals()
    for nome, cor in acessibilidade.paleta(prefs).items():
        if nome in modulo:
            modulo[nome] = cor
    fator = acessibilidade.fator_texto(prefs)
    FATOR_TEXTO = fator
    if fator != 1.0:
        for nome in list(modulo):
            if nome.startswith("FONTE_") and isinstance(modulo[nome], tuple):
                modulo[nome] = acessibilidade.escalar_fonte(modulo[nome], fator)
    FOCO_VISIVEL = bool(acessibilidade.preferencias({acessibilidade.CHAVE_CONFIG: prefs})["foco_visivel"])
    CORES_NIVEL_LOG = {
        "sucesso": COR_VERDE,
        "erro": COR_VERMELHO,
        "aviso": COR_AMARELO,
        "info": COR_TEXTO,
    }


def _foco(cor_fundo: str) -> str:
    """Cor do contorno de foco: visível (destaque) ou "escondida" (igual ao fundo)."""
    return COR_AZUL_CLARO if FOCO_VISIVEL else cor_fundo


def _aplicar_tema_escuro(root: tk.Tk) -> None:
    """
    Configura o tema (cores, fontes e espaçamentos) usado em todo o
    aplicativo. Chamada uma única vez, em `iniciar()`, antes de montar
    qualquer tela.
    """
    global ESCALA
    try:
        ESCALA = max(1.0, min(3.0, root.winfo_fpixels("1i") / 96.0))
    except tk.TclError:
        ESCALA = 1.0

    root.configure(bg=COR_FUNDO)
    root.option_add("*Font", FONTE_TEXTO)
    # O "*Font" acima vale para caixas de texto/listas, mas também entrava
    # no rótulo (ttk.Label) e ESCONDIA a fonte dos estilos: títulos e
    # negritos saíam todos iguais. Fonte vazia = usa a fonte do estilo.
    root.option_add("*TLabel.Font", "")

    estilo = ttk.Style(root)
    estilo.theme_use("clam")

    estilo.configure(".", background=COR_FUNDO, foreground=COR_TEXTO, font=FONTE_TEXTO)
    if FOCO_VISIVEL:
        estilo.configure(".", focusthickness=max(1, px(2)))
    estilo.configure("TFrame", background=COR_FUNDO)
    estilo.configure("TLabel", background=COR_FUNDO, foreground=COR_TEXTO, font=FONTE_TEXTO)
    estilo.configure("Titulo.TLabel", foreground=COR_TEXTO, font=FONTE_TITULO)
    estilo.configure("Secao.TLabel", foreground=COR_TEXTO, font=FONTE_SECAO)
    estilo.configure("Subtitulo.TLabel", foreground=COR_TEXTO, font=FONTE_SUBTITULO)
    estilo.configure("Instrucao.TLabel", foreground=COR_TEXTO_SECUNDARIO, font=FONTE_TEXTO)
    estilo.configure("Sucesso.TLabel", foreground=COR_VERDE, font=FONTE_TEXTO_NEGRITO)
    estilo.configure("Erro.TLabel", foreground=COR_VERMELHO, font=FONTE_TEXTO_NEGRITO)
    estilo.configure("Aviso.TLabel", foreground=COR_AMARELO, font=FONTE_TEXTO_NEGRITO)
    estilo.configure("Dica.TLabel", foreground=COR_TEXTO_SECUNDARIO, font=FONTE_DICA)
    estilo.configure("DicaOk.TLabel", foreground=COR_VERDE, font=FONTE_DICA_NEGRITO)
    estilo.configure("DicaAviso.TLabel", foreground=COR_AMARELO, font=FONTE_DICA_NEGRITO)
    estilo.configure("DicaErro.TLabel", foreground=COR_VERMELHO, font=FONTE_DICA_NEGRITO)
    estilo.configure("Campo.TLabel", foreground=COR_TEXTO, font=FONTE_TEXTO_NEGRITO)
    estilo.configure("NumeroGrande.TLabel", foreground=COR_TEXTO, font=FONTE_NUMERO_GRANDE)
    estilo.configure("NumeroGrandeOk.TLabel", foreground=COR_VERDE, font=FONTE_NUMERO_GRANDE)

    # ---- Opções (bolinha / caixinha de marcar) ----
    for nome_opcao in ("TRadiobutton", "TCheckbutton"):
        estilo.configure(
            nome_opcao, background=COR_FUNDO, foreground=COR_TEXTO, font=FONTE_TEXTO,
            indicatorbackground=COR_CAMPO, indicatorforeground=COR_AZUL_CLARO,
            upperbordercolor=COR_BORDA, lowerbordercolor=COR_BORDA, focuscolor=_foco(COR_FUNDO),
            padding=px((2, 6)), indicatormargin=px((0, 0, 10, 0)),
        )
        estilo.map(
            nome_opcao,
            background=[("active", COR_FUNDO)],
            indicatorbackground=[("selected", COR_AZUL_CLARO), ("pressed", COR_BOTAO)],
            foreground=[("disabled", COR_TEXTO_APAGADO)],
        )
    estilo.configure(
        "Lateral.TCheckbutton", background=COR_LATERAL, foreground=COR_TEXTO, font=FONTE_TEXTO_NEGRITO,
        indicatorbackground=COR_CAMPO, indicatorforeground="#051226", focuscolor=_foco(COR_LATERAL),
        upperbordercolor=COR_BORDA, lowerbordercolor=COR_BORDA, padding=px((2, 6)),
        indicatormargin=px((0, 0, 10, 0)),
    )
    estilo.map(
        "Lateral.TCheckbutton", background=[("active", COR_LATERAL)],
        indicatorbackground=[("selected", COR_AMARELO)],
        foreground=[("disabled", COR_TEXTO_APAGADO)],
    )

    # ---- Faixa do modo simulação (topo da área principal) ----
    estilo.configure("Simulacao.TFrame", background=COR_SIMULACAO)
    estilo.configure("Simulacao.TLabel", background=COR_SIMULACAO, foreground=COR_AMARELO, font=FONTE_TEXTO_NEGRITO)
    estilo.configure(
        "Simulacao.TButton", background="#6b5200", foreground=COR_TEXTO, font=FONTE_BOTAO,
        padding=px((14, 6)), borderwidth=0,
    )
    estilo.map("Simulacao.TButton", background=[("active", "#826400")])

    # ---- Cartões ----
    estilo.configure(
        "Cartao.TFrame", background=COR_CARTAO, bordercolor=COR_BORDA,
        lightcolor=COR_CARTAO, darkcolor=COR_CARTAO, borderwidth=1, relief="solid",
    )
    estilo.configure("CartaoTitulo.TLabel", background=COR_CARTAO, foreground=COR_TEXTO, font=FONTE_SECAO)
    for nome in ESTILOS_COM_VERSAO_CARTAO:
        if nome == "TFrame":
            estilo.configure("Cartao.Interno.TFrame", background=COR_CARTAO)
        else:
            estilo.configure(f"Cartao.{nome}", background=COR_CARTAO)

    # ---- Painel "Como usar" ----
    estilo.configure("Ajuda.TFrame", background=COR_CARTAO)
    estilo.configure("Ajuda.TLabel", background=COR_CARTAO, foreground=COR_TEXTO, font=FONTE_TEXTO)
    estilo.configure("AjudaNumero.TLabel", background=COR_CARTAO, foreground=COR_AZUL_CLARO, font=FONTE_SECAO)

    # ---- Menu lateral ----
    estilo.configure("Lateral.TFrame", background=COR_LATERAL)
    estilo.configure("LateralMarca.TLabel", background=COR_LATERAL, foreground=COR_TEXTO, font=FONTE_MARCA)
    estilo.configure("LateralSub.TLabel", background=COR_LATERAL, foreground=COR_TEXTO_SECUNDARIO, font=FONTE_DICA)
    estilo.configure("LateralGrupo.TLabel", background=COR_LATERAL, foreground=COR_TEXTO_APAGADO, font=FONTE_GRUPO_MENU)
    estilo.configure("LateralDireitos.TLabel", background=COR_LATERAL, foreground=COR_TEXTO_APAGADO, font=FONTE_DIREITOS)
    estilo.configure("LateralStatus.TLabel", background=COR_LATERAL, foreground=COR_TEXTO_SECUNDARIO, font=FONTE_DICA)
    estilo.configure("LateralStatusOk.TLabel", background=COR_LATERAL, foreground=COR_VERDE, font=FONTE_DICA_NEGRITO)
    estilo.configure("LateralStatusAviso.TLabel", background=COR_LATERAL, foreground=COR_AMARELO, font=FONTE_DICA_NEGRITO)
    estilo.configure(
        "Menu.TButton", background=COR_LATERAL, foreground=COR_TEXTO_SECUNDARIO, font=FONTE_MENU,
        anchor="w", padding=px((18, 12)), borderwidth=0, focuscolor=_foco(COR_LATERAL),
    )
    estilo.map("Menu.TButton", background=[("active", COR_BOTAO)], foreground=[("active", COR_TEXTO)])
    estilo.configure(
        "MenuAtivo.TButton", background=COR_MENU_ATIVO, foreground=COR_TEXTO, font=FONTE_MENU_ATIVO,
        anchor="w", padding=px((18, 12)), borderwidth=0, focuscolor=_foco(COR_MENU_ATIVO),
    )
    estilo.map("MenuAtivo.TButton", background=[("active", COR_MENU_ATIVO)])
    estilo.configure("MenuMarca.TFrame", background=COR_LATERAL)
    estilo.configure("MenuMarcaAtiva.TFrame", background=COR_AZUL_CLARO)

    # ---- Gaveta de mensagens ----
    estilo.configure("Gaveta.TFrame", background=COR_LATERAL)
    estilo.configure("Gaveta.TLabel", background=COR_LATERAL, foreground=COR_TEXTO_SECUNDARIO, font=FONTE_DICA)
    for nivel, cor in CORES_NIVEL_LOG.items():
        estilo.configure(f"Gaveta{nivel.capitalize()}.TLabel", background=COR_LATERAL, foreground=cor, font=FONTE_DICA)
    estilo.configure(
        "Gaveta.TButton", background=COR_LATERAL, foreground=COR_AZUL_CLARO, font=FONTE_DICA_NEGRITO,
        padding=px((10, 6)), borderwidth=0, focuscolor=_foco(COR_LATERAL),
    )
    estilo.map("Gaveta.TButton", background=[("active", COR_BOTAO)])

    # ---- Botões ----
    estilo.configure(
        "TButton", background=COR_BOTAO, foreground=COR_TEXTO, font=FONTE_BOTAO,
        padding=px((16, 10)), borderwidth=0, focuscolor=COR_AZUL_CLARO,
    )
    estilo.map(
        "TButton",
        background=[("disabled", COR_PAINEL_CLARO), ("active", COR_BOTAO_HOVER)],
        foreground=[("disabled", COR_TEXTO_APAGADO)],
    )
    # Ação principal de cada tela - a única em azul forte.
    estilo.configure(
        "Principal.TButton", background=COR_AZUL_CLARO, foreground="#051226",
        font=FONTE_BOTAO_PRINCIPAL, padding=px((22, 12)), borderwidth=0,
        focuscolor="#051226" if FOCO_VISIVEL else COR_AZUL_CLARO,
    )
    estilo.map(
        "Principal.TButton",
        background=[("disabled", COR_PAINEL_CLARO), ("active", COR_AZUL_HOVER)],
        foreground=[("disabled", COR_TEXTO_APAGADO)],
    )
    # Botão com cara de link (abre/fecha o "Como usar").
    estilo.configure(
        "Link.TButton", background=COR_FUNDO, foreground=COR_AZUL_CLARO, font=FONTE_TEXTO_NEGRITO,
        padding=px((10, 6)), borderwidth=0, focuscolor=_foco(COR_FUNDO),
    )
    estilo.map("Link.TButton", background=[("active", COR_BOTAO)], foreground=[("active", COR_TEXTO)])

    # Sem planilha: trilha de passos e cartões de escolha - botões grandes,
    # com o andamento escrito embaixo do nome (bom de ler e de clicar).
    for nome, fundo, frente, fundo_mouse in (
        ("Passo.TButton", COR_BOTAO, COR_TEXTO_SECUNDARIO, COR_BOTAO_HOVER),
        ("PassoFeito.TButton", COR_BOTAO, COR_VERDE, COR_BOTAO_HOVER),
        ("PassoAgora.TButton", COR_AZUL_CLARO, "#051226", COR_AZUL_HOVER),
        ("Opcao.TButton", COR_BOTAO, COR_TEXTO, COR_BOTAO_HOVER),
        ("OpcaoMarcada.TButton", COR_AZUL, COR_TEXTO, COR_AZUL),
    ):
        passo = nome.startswith("Passo")
        estilo.configure(nome, background=fundo, foreground=frente, font=FONTE_BOTAO if passo else FONTE_SUBTITULO,
                         padding=px((10, 12) if passo else (18, 14)), borderwidth=0,
                         focuscolor=COR_TEXTO if FOCO_VISIVEL else fundo)
        estilo.map(nome, background=[("active", fundo_mouse)])
    estilo.configure("Cartao.ProximoPasso.TLabel", background=COR_CARTAO, foreground=COR_AZUL_CLARO,
                     font=FONTE_SECAO)

    # ---- Caixas de digitar ----
    estilo.configure(
        "TEntry", fieldbackground=COR_CAMPO, foreground=COR_TEXTO,
        insertcolor=COR_TEXTO, bordercolor=COR_BORDA, lightcolor=COR_BORDA, darkcolor=COR_BORDA,
        borderwidth=1, padding=px(10), font=FONTE_TEXTO,
    )
    estilo.map(
        "TEntry",
        fieldbackground=[("disabled", COR_PAINEL_CLARO)],
        bordercolor=[("focus", COR_AZUL_CLARO)],
        lightcolor=[("focus", COR_AZUL_CLARO)],
    )
    # Coluna em conflito (duas linhas usando a mesma letra).
    estilo.configure(ESTILO_ENTRADA_CONFLITO, fieldbackground="#4a1f24", foreground="#ffd9d9")

    # Combobox (seletor de mês) - a lista suspensa é uma Listbox "crua" do
    # Tk, sem tema próprio, por isso as cores dela vão via `option_add`.
    estilo.configure(
        "TCombobox", fieldbackground=COR_CAMPO, background=COR_BOTAO,
        foreground=COR_TEXTO, arrowcolor=COR_TEXTO, bordercolor=COR_BORDA,
        lightcolor=COR_BORDA, darkcolor=COR_BORDA, padding=px(8), font=FONTE_TEXTO,
    )
    estilo.map(
        "TCombobox",
        fieldbackground=[("readonly", COR_CAMPO), ("disabled", COR_PAINEL_CLARO)],
        foreground=[("disabled", COR_TEXTO_SECUNDARIO)],
    )
    root.option_add("*TCombobox*Listbox.background", COR_CAMPO)
    root.option_add("*TCombobox*Listbox.foreground", COR_TEXTO)
    root.option_add("*TCombobox*Listbox.selectBackground", COR_AZUL)
    root.option_add("*TCombobox*Listbox.selectForeground", COR_TEXTO)
    root.option_add("*TCombobox*Listbox.font", FONTE_TEXTO)

    for nome_estilo_barra in ("TProgressbar", "Horizontal.TProgressbar"):
        estilo.configure(
            nome_estilo_barra, background=COR_AZUL_CLARO, troughcolor=COR_PAINEL_CLARO,
            bordercolor=COR_PAINEL_CLARO, lightcolor=COR_AZUL_CLARO, darkcolor=COR_AZUL_CLARO,
            thickness=px(10),
        )

    # Tabelas (Treeview) - linhas altas, sem bordas pesadas.
    estilo.configure(
        "Treeview", background=COR_CAMPO, fieldbackground=COR_CAMPO, foreground=COR_TEXTO,
        font=FONTE_TEXTO, rowheight=px(36), bordercolor=COR_BORDA, lightcolor=COR_BORDA,
        darkcolor=COR_BORDA, borderwidth=1,
    )
    estilo.map("Treeview", background=[("selected", COR_AZUL)], foreground=[("selected", COR_TEXTO)])
    estilo.configure(
        "Treeview.Heading", background=COR_CARTAO, foreground=COR_TEXTO_SECUNDARIO,
        font=FONTE_DICA_NEGRITO, relief="flat", padding=px((8, 8)), borderwidth=0,
    )
    estilo.map("Treeview.Heading", background=[("active", COR_BOTAO)])

    for nome_estilo_scroll in ("TScrollbar", "Vertical.TScrollbar"):
        estilo.configure(
            nome_estilo_scroll, background=COR_BOTAO, troughcolor=COR_FUNDO,
            bordercolor=COR_FUNDO, arrowcolor=COR_TEXTO_SECUNDARIO, lightcolor=COR_BOTAO,
            darkcolor=COR_BOTAO, gripcount=0,
        )
        estilo.map(nome_estilo_scroll, background=[("active", COR_BOTAO_HOVER)])


def _estilizar_caixa_texto(caixa: tk.Text) -> None:
    """Aplica o tema a um `tk.Text` (widget "cru" do Tk, que não segue o
    `ttk.Style` automaticamente - precisa ser configurado à mão)."""
    caixa.configure(
        background=COR_CAMPO, foreground=COR_TEXTO, insertbackground=COR_TEXTO,
        selectbackground=COR_AZUL, selectforeground=COR_TEXTO,
        font=FONTE_LOG, relief="flat", padx=px(14), pady=px(10),
        highlightthickness=px(2) if FOCO_VISIVEL else 0, highlightcolor=COR_AZUL_CLARO,
        highlightbackground=COR_CAMPO, borderwidth=0,
    )


def _estilizar_lista(lista: tk.Listbox) -> None:
    """Aplica o tema a um `tk.Listbox` (widget "cru" do Tk, como o `tk.Text`)."""
    lista.configure(
        background=COR_CAMPO, foreground=COR_TEXTO, selectbackground=COR_AZUL,
        selectforeground=COR_TEXTO, font=FONTE_TEXTO, relief="flat", borderwidth=0,
        highlightthickness=1, highlightbackground=COR_BORDA, highlightcolor=COR_AZUL_CLARO,
    )


def _mesmo_caminho(caminho_a: str, caminho_b: str) -> bool:
    return os.path.normcase(os.path.abspath(str(caminho_a))) == os.path.normcase(os.path.abspath(str(caminho_b)))


def _criar_area_rolavel(aba_pai, fundo: str = None, margens=(40, 28, 40, 32), estilo_conteudo: str = "TFrame"):
    """
    Cria, dentro de `aba_pai`, uma área com rolagem vertical e devolve o
    quadro interno onde o conteúdo deve ser montado - o MESMO esquema em
    todas as telas (e no menu lateral), para nada ficar cortado numa janela
    menor.

    - A roda do mouse funciona em QUALQUER ponto da área (em cima de
      cartões, textos, botões...), não só no fundo: quem trata a roda é um
      único "ouvinte" do programa (`AplicativoAmigo._rolar_com_mouse`), que
      descobre qual área está embaixo do mouse. Antes a roda só era ligada
      quando o mouse estava sobre o fundo vazio - e, como os cartões cobrem
      quase tudo, a rolagem parecia não funcionar.
    - A barra de rolagem só aparece quando o conteúdo não cabe na janela.
    """
    fundo = fundo or COR_FUNDO
    canvas = tk.Canvas(aba_pai, highlightthickness=0, background=fundo, borderwidth=0,
                       yscrollincrement=px(60))
    canvas._area_rolavel = True
    rolagem = ttk.Scrollbar(aba_pai, orient="vertical", command=canvas.yview)
    conteudo = ttk.Frame(canvas, padding=px(margens), style=estilo_conteudo)
    janela = canvas.create_window((0, 0), window=conteudo, anchor="nw")
    canvas.configure(yscrollcommand=rolagem.set)
    canvas.pack(side="left", fill="both", expand=True)

    def ajustar(_evento=None):
        canvas.configure(scrollregion=canvas.bbox("all"))
        cabe = conteudo.winfo_reqheight() <= canvas.winfo_height()
        if cabe:
            rolagem.pack_forget()
            canvas.yview_moveto(0)
        elif not rolagem.winfo_ismapped():
            rolagem.pack(side="right", fill="y", before=canvas)

    def ao_redimensionar(evento):
        canvas.itemconfigure(janela, width=evento.width)
        ajustar()

    conteudo.bind("<Configure>", ajustar, add="+")
    canvas.bind("<Configure>", ao_redimensionar, add="+")
    return conteudo


# ----------------------------------------------------------------------
# COMPONENTES DE INTERFACE REAPROVEITADOS EM TODAS AS TELAS
#
# Ideia geral (UI/UX para quem não tem prática com computador):
#   - cada tela mostra SEMPRE só o essencial: título, 1 frase do que ela
#     faz e os cartões com o conteúdo;
#   - o passo a passo completo fica no botão "❓ Como usar", que abre e
#     fecha;
#   - explicações longas aparecem ao parar o mouse em cima de um botão
#     (`Dica`);
#   - cada bloco de conteúdo é um `Cartao`, com bastante espaço interno.
# ----------------------------------------------------------------------
NUMEROS_CIRCULADOS = "①②③④⑤⑥⑦⑧⑨⑩"


class Cartao(ttk.Frame):
    """
    Bloco de conteúdo com fundo próprio, borda sutil e título dentro -
    substitui as antigas caixas com borda (LabelFrame), que deixavam a tela
    com cara de "apertada". Aceita os mesmos `text=` e `padding=` que o
    LabelFrame aceitava, e os filhos podem usar pack OU grid normalmente:
    o título é posicionado com `place`, que não disputa espaço com eles.
    """

    MARGEM = 24
    ALTURA_TITULO = 44

    def __init__(self, master, text: str = "", padding=None, **kwargs):
        margem = px(self.MARGEM)
        topo = margem + (px(self.ALTURA_TITULO) if text else 0)
        super().__init__(
            master, style="Cartao.TFrame",
            padding=(margem, topo, margem, margem), **kwargs,
        )
        self.rotulo_titulo = None
        if text:
            self.rotulo_titulo = ttk.Label(self, text=text, style="CartaoTitulo.TLabel")
            self.rotulo_titulo.place(x=margem, y=margem - px(4), bordermode="ignore")


def _dentro_de_cartao(widget) -> bool:
    atual = widget
    while atual is not None:
        if isinstance(atual, Cartao):
            return True
        atual = getattr(atual, "master", None)
    return False


def _configurar(widget, style=None, **opcoes) -> None:
    """`widget.config(**opcoes)` + troca de estilo pelo `_estilo` (que
    respeita o fundo do cartão)."""
    if opcoes:
        widget.config(**opcoes)
    if style:
        _estilo(widget, style)


def _estilo(widget, estilo: str) -> None:
    """
    Troca o estilo de um rótulo levando em conta ONDE ele está: dentro de
    um cartão usa a versão "Cartao.<estilo>" (mesma cor de letra, fundo do
    cartão). Use sempre isto em vez de `widget.config(style=...)` para
    rótulos que mudam de cor (ok/erro/aviso) depois de criados.
    """
    if _dentro_de_cartao(widget) and not estilo.startswith("Cartao"):
        estilo = "Cartao.Interno.TFrame" if estilo == "TFrame" else f"Cartao.{estilo}"
    widget.configure(style=estilo)


def _ajustar_cartoes(raiz) -> None:
    """
    Percorre a tela a partir de `raiz` e deixa tudo que está dentro de um
    `Cartao` com o fundo do cartão (rótulos, quadros e botões-link), além
    de ligar a "quebra de linha automática" nos textos longos - eles
    passam a quebrar na largura real da janela, em vez de num número fixo
    de pixels (que cortava o texto em janelas menores). Chamada depois de
    montar as telas e depois de redesenhar partes dinâmicas.
    """
    pilha = [raiz]
    while pilha:
        widget = pilha.pop()
        pilha.extend(widget.winfo_children())
        classe = widget.winfo_class()
        if classe in ("TLabel", "TFrame", "TButton", "TRadiobutton", "TCheckbutton") and not isinstance(widget, Cartao):
            estilo_atual = str(widget.cget("style")) or classe
            if _dentro_de_cartao(widget) and not estilo_atual.startswith("Cartao"):
                if classe == "TFrame" and estilo_atual == "TFrame":
                    widget.configure(style="Cartao.Interno.TFrame")
                elif estilo_atual in ESTILOS_COM_VERSAO_CARTAO:
                    widget.configure(style=f"Cartao.{estilo_atual}")
        if classe == "TLabel" and not getattr(widget, "_quebra_automatica", False):
            try:
                largura = int(float(str(widget.cget("wraplength")) or 0))
            except ValueError:
                largura = 0
            estilo_rotulo = str(widget.cget("style"))
            if (largura == 0 and len(str(widget.cget("text"))) > 45
                    and not estilo_rotulo.startswith("Gaveta") and not str(widget.cget("width"))):
                largura = 600  # texto longo sem quebra definida: quebra também
                widget.configure(justify="left")
            if largura > 0:
                # Todo texto com quebra de linha passa a quebrar na largura
                # REAL do espaço onde está (cartão, coluna...), e não num
                # número fixo de pixels - que cortava o texto em janelas
                # menores ou com o Windows em 125%/150%.
                widget._quebra_automatica = True
                widget.configure(wraplength=px(largura))
                widget.master.bind(
                    "<Configure>", lambda _evento, rotulo=widget: _requebrar(rotulo), add="+",
                )


def _requebrar(rotulo) -> None:
    """Ajusta a quebra de linha de `rotulo` ao espaço livre no quadro dele:
    largura do quadro, menos as margens internas e o que estiver ao lado
    (ex: o número ① do passo a passo)."""
    if not rotulo.winfo_exists():
        return
    quadro = rotulo.master
    largura = quadro.winfo_width()
    if largura <= 1:
        return
    try:
        bruto = quadro.cget("padding")
        partes = bruto if isinstance(bruto, (tuple, list)) else str(bruto).split()
        margens = [int(float(str(parte))) for parte in partes]
    except (tk.TclError, ValueError):
        margens = []
    if len(margens) == 1:
        margens = margens * 4
    elif len(margens) == 2:
        margens = margens * 2
    elif len(margens) == 3:
        margens = margens + [margens[1]]
    horizontal = (margens[0] + margens[2]) if len(margens) == 4 else 0
    ao_lado = 0
    for irmao in quadro.pack_slaves():
        if irmao is not rotulo:
            try:
                if irmao.pack_info().get("side") in ("left", "right"):
                    ao_lado += irmao.winfo_reqwidth() + px(16)
            except tk.TclError:
                pass
    nova = max(px(120), largura - horizontal - ao_lado - px(12))
    if abs(nova - int(float(str(rotulo.cget("wraplength")) or 0))) > 2:
        rotulo.configure(wraplength=nova)


class Dica:
    """Balãozinho de explicação que aparece ao deixar o mouse parado por
    um instante em cima de um botão/campo, e some ao tirar o mouse."""

    ATRASO_MS = 450

    def __init__(self, widget, texto: str):
        self.widget = widget
        self.texto = texto
        self._agendado = None
        self._janela = None
        widget.bind("<Enter>", self._agendar, add="+")
        widget.bind("<Leave>", self._esconder, add="+")
        widget.bind("<ButtonPress>", self._ao_clicar, add="+")
        # Teclado (Tab): a explicação aparece também quando o botão/campo
        # recebe o foco - antes ela só existia para quem usa o mouse. Foco
        # que veio de um clique não mostra (quem usa o mouse já tem o <Enter>).
        self._clicou = False
        widget.bind("<FocusIn>", self._ao_receber_foco, add="+")
        widget.bind("<FocusOut>", self._esconder, add="+")
        widget.bind("<Leave>", self._esquecer_clique, add="+")

    def _esquecer_clique(self, _evento=None):
        self._clicou = False

    def _ao_clicar(self, _evento=None):
        self._clicou = True
        self._esconder()

    def _ao_receber_foco(self, _evento=None):
        if self._clicou:
            self._clicou = False
            return
        self._agendar()

    def _agendar(self, _evento=None):
        self._cancelar()
        self._agendado = self.widget.after(self.ATRASO_MS, self._mostrar)

    def _cancelar(self):
        if self._agendado is not None:
            self.widget.after_cancel(self._agendado)
            self._agendado = None

    def _mostrar(self):
        self._agendado = None
        if self._janela is not None or not self.widget.winfo_exists():
            return
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 8
        self._janela = tk.Toplevel(self.widget)
        self._janela.wm_overrideredirect(True)
        self._janela.wm_geometry(f"+{x}+{y}")
        tk.Label(
            self._janela, text=f"💡  {self.texto}", justify="left", wraplength=px(400),
            background=COR_BOTAO, foreground=COR_TEXTO, font=FONTE_DICA,
            padx=px(14), pady=px(10), highlightthickness=1, highlightbackground=COR_AZUL_CLARO,
        ).pack()

    def _esconder(self, _evento=None):
        self._cancelar()
        if self._janela is not None:
            self._janela.destroy()
            self._janela = None


def _criar_cabecalho_aba(pai, titulo: str, subtitulo: str, passos=None, ajuda_aberta: bool = False):
    """
    Topo padrão de TODAS as telas: título grande + 1 frase curta do que a
    tela faz e, à direita, o botão "❓ Como usar", que abre/fecha um
    cartão com o passo a passo numerado (①, ②, ...).
    """
    topo = ttk.Frame(pai)
    topo.pack(fill="x", pady=(0, 22))

    linha = ttk.Frame(topo)
    linha.pack(fill="x")
    textos = ttk.Frame(linha)
    textos.pack(side="left", fill="x", expand=True)
    ttk.Label(textos, text=titulo, style="Titulo.TLabel").pack(anchor="w")
    ttk.Label(textos, text=subtitulo, style="Instrucao.TLabel", wraplength=820, justify="left").pack(
        anchor="w", pady=(6, 0)
    )
    if not passos:
        return topo

    painel = Cartao(topo, text="Passo a passo")
    for indice, passo in enumerate(passos):
        item = ttk.Frame(painel)
        item.pack(fill="x", pady=5)
        ttk.Label(item, text=NUMEROS_CIRCULADOS[indice], style="AjudaNumero.TLabel").pack(side="left", anchor="n")
        ttk.Label(item, text=passo, style="Ajuda.TLabel", wraplength=860, justify="left").pack(
            side="left", anchor="w", padx=(14, 0)
        )

    estado = {"aberta": ajuda_aberta}
    botao = ttk.Button(linha, style="Link.TButton")
    botao.pack(side="right", anchor="ne", padx=(16, 0))

    def atualizar():
        if estado["aberta"]:
            botao.config(text="✕  Fechar ajuda")
            painel.pack(fill="x", pady=(18, 0))
        else:
            botao.config(text="❓  Como usar")
            painel.pack_forget()

    def alternar():
        estado["aberta"] = not estado["aberta"]
        atualizar()

    botao.config(command=alternar)
    Dica(botao, "Mostra (ou esconde) o passo a passo desta tela.")
    atualizar()
    return topo


def _secao_recolhivel(pai, titulo: str, aberta: bool = False, pady=(0, 22)) -> ttk.Frame:
    """Botão "▸ título" que mostra/esconde o quadro devolvido - para o que só
    se usa de vez em quando não ocupar a tela de todo mundo."""
    caixa = ttk.Frame(pai)
    caixa.pack(fill="x", pady=pady)
    botao = ttk.Button(caixa, style="Link.TButton")
    botao.pack(anchor="w")
    conteudo = ttk.Frame(caixa)
    estado = {"aberta": aberta}

    def atualizar():
        botao.config(text=("▾  " if estado["aberta"] else "▸  ") + titulo)
        if estado["aberta"]:
            conteudo.pack(fill="x", pady=(10, 0))
        else:
            conteudo.pack_forget()

    def alternar():
        estado["aberta"] = not estado["aberta"]
        atualizar()

    botao.config(command=alternar)
    atualizar()
    return conteudo


def _texto_ajuda_campo(pai, texto: str) -> ttk.Label:
    """Texto pequeno de ajuda, logo ABAIXO de um campo (exemplo, dica ou
    a conferência do que foi digitado)."""
    return ttk.Label(pai, text=texto, style="Dica.TLabel", wraplength=560, justify="left")


def _mostrar_retorno_campo(rotulo, tipo: str, texto: str) -> None:
    """Pinta o texto de ajuda de um campo conforme a situação:
    'dica' (cinza), 'ok' (verde), 'aviso' (amarelo) ou 'erro' (vermelho) -
    sempre com o mesmo ícone na frente, para ficar fácil de reconhecer."""
    icones = {"dica": "💡", "ok": "✅", "aviso": "⚠", "erro": "❗"}
    estilos = {"dica": "Dica.TLabel", "ok": "DicaOk.TLabel", "aviso": "DicaAviso.TLabel", "erro": "DicaErro.TLabel"}
    rotulo.config(text=f"{icones[tipo]}  {texto}")
    _estilo(rotulo, estilos[tipo])


class DialogoConfirmacao:
    """
    Conferência obrigatória ANTES de qualquer automação (ver
    amigo/confirmacao.py), em até 2 etapas na mesma janela:

      1. "Os dados estão corretos?"  - mostra SÓ os dados que aquela
         automação usa (Data, Processo, Observação, Motivo...), com os
         textos longos inteiros, numa caixa que dá para ler e copiar.
      2. "Deseja realmente continuar?" - modo (simulação / de verdade), onde
         vai rodar e o aviso do que vai acontecer.

    Sem dados próprios, abre direto na etapa 2. "Corrigir", Esc ou fechar
    a janela = não roda nada.

    Acessível pelo teclado: Tab/Shift+Tab passa pelos botões, Enter aperta
    o botão em foco, Esc corrige. O título da janela é a própria pergunta
    (o Narrador do Windows lê o título ao abrir). Para ninguém confirmar
    sem querer (Enter "segurado" da tela anterior), os botões só aceitam
    clique/tecla depois de um instante.
    """

    ATRASO_SEGURANCA_MS = 450

    def __init__(self, pai, titulo: str, campos, textos, aviso: str = "", contexto: str = "",
                 simulacao: bool = False, avisos_extras=None):
        self.pai = pai
        self.titulo = titulo
        self.campos = list(campos or [])
        self.textos = list(textos or [])
        self.aviso = aviso
        self.contexto = contexto
        self.simulacao = simulacao
        self.avisos_extras = [a for a in (avisos_extras or []) if a]
        self.resultado = False
        self._pronto = False
        self._etapas = 2 if (self.campos or self.textos) else 1

        self.janela = tk.Toplevel(pai)
        self.janela.withdraw()
        self.janela.configure(bg=COR_FUNDO, highlightthickness=1, highlightbackground=COR_BORDA)
        self.janela.transient(pai.winfo_toplevel())
        self.janela.resizable(True, True)
        self.janela.protocol("WM_DELETE_WINDOW", self._corrigir)
        self.janela.bind("<Escape>", lambda _e: self._corrigir())
        self.janela.bind("<Return>", self._apertar_foco)
        self.janela.bind("<KP_Enter>", self._apertar_foco)

        self.corpo = ttk.Frame(self.janela, padding=px((32, 26, 32, 24)))
        self.corpo.pack(fill="both", expand=True)

        if self._etapas == 2:
            self._montar_etapa_dados()
        else:
            self._montar_etapa_continuar()

    # ---- execução ----
    def _ajustar_tamanho(self):
        """Tamanho certo para o conteúdo da etapa atual, centralizada no programa."""
        self.janela.geometry("")  # deixa o Tk medir de novo
        self.janela.update_idletasks()
        largura = max(px(760), min(self.janela.winfo_reqwidth(), px(1000)))
        altura = min(self.janela.winfo_reqheight(), int(self.janela.winfo_screenheight() * 0.88))
        raiz = self.pai.winfo_toplevel()
        x = raiz.winfo_rootx() + max(0, (raiz.winfo_width() - largura) // 2)
        y = raiz.winfo_rooty() + max(0, (raiz.winfo_height() - altura) // 3)
        self.janela.geometry(f"{largura}x{altura}+{x}+{y}")

    def mostrar(self) -> bool:
        self._ajustar_tamanho()
        self.janela.deiconify()
        self.janela.lift()
        try:
            self.janela.grab_set()
        except tk.TclError:
            pass
        self._focar_principal()
        self.janela.wait_window()
        return self.resultado

    def _armar(self):
        self._pronto = False
        self.janela.after(self.ATRASO_SEGURANCA_MS, lambda: setattr(self, "_pronto", True))

    def _limpar(self):
        for filho in self.corpo.winfo_children():
            filho.destroy()

    def _apertar_foco(self, _evento=None):
        widget = self.janela.focus_get()
        if isinstance(widget, ttk.Button):
            widget.invoke()
            return "break"
        return None

    def _focar_principal(self):
        try:
            self.botao_principal.focus_set()
        except (AttributeError, tk.TclError):
            pass

    # ---- partes comuns ----
    def _cabecalho(self, etapa: int, pergunta: str):
        self.janela.title(f"{NOME_APP} - {pergunta}")
        if self._etapas == 2:
            ttk.Label(self.corpo, text=f"ETAPA {etapa} DE 2", style="Dica.TLabel").pack(anchor="w")
        ttk.Label(self.corpo, text=pergunta, style="Titulo.TLabel", wraplength=px(880),
                  justify="left").pack(anchor="w", pady=(4, 6))
        ttk.Label(self.corpo, text=f"🤖  {self.titulo}", style="Subtitulo.TLabel", wraplength=px(880),
                  justify="left").pack(anchor="w")
        modo = ("🧪  SIMULAÇÃO - confere tudo, mas para antes de confirmar (nada é gerado)."
                if self.simulacao else
                "⚠  DE VERDADE - ambiente de produção do SIGEF.")
        ttk.Label(self.corpo, text=modo, style="Aviso.TLabel" if not self.simulacao else "DicaOk.TLabel",
                  wraplength=px(880), justify="left").pack(anchor="w", pady=(6, 16))

    def _botoes(self, texto_principal: str, comando_principal, texto_corrigir: str = "✏  Corrigir"):
        ttk.Label(self.corpo, text="Enter = botão destacado   •   Esc = corrigir   •   Tab = trocar de botão",
                  style="Dica.TLabel").pack(side="bottom", anchor="e", pady=(10, 0))
        barra = ttk.Frame(self.corpo)
        barra.pack(side="bottom", fill="x", pady=(18, 0))
        self.botao_principal = ttk.Button(barra, text=texto_principal, style="Principal.TButton",
                                          command=lambda: self._se_pronto(comando_principal))
        self.botao_principal.pack(side="right")
        botao_corrigir = ttk.Button(barra, text=texto_corrigir, command=self._corrigir)
        botao_corrigir.pack(side="right", padx=(0, 12))
        self._armar()

    def _se_pronto(self, comando):
        if self._pronto:
            comando()

    # ---- etapa 1: os dados ----
    def _montar_etapa_dados(self):
        self._limpar()
        self._cabecalho(1, "Os dados estão corretos?")
        self._botoes("✔  Sim, estão corretos", self._montar_etapa_continuar)

        cartao = Cartao(self.corpo, text="Dados que esta automação vai usar")
        cartao.pack(fill="both", expand=True)
        if self.campos:
            grade = ttk.Frame(cartao)
            grade.pack(fill="x")
            for linha, (rotulo, valor) in enumerate(self.campos):
                ttk.Label(grade, text=rotulo, style="Campo.TLabel").grid(
                    row=linha, column=0, sticky="nw", padx=(0, 18), pady=4)
                rotulo_valor = ttk.Label(grade, text=valor, wraplength=px(540), justify="left",
                                         style="Aviso.TLabel" if valor == conferencia.VAZIO else "TLabel")
                rotulo_valor._quebra_automatica = True  # quebra fixa: cabe na coluna da direita
                rotulo_valor.grid(row=linha, column=1, sticky="w", pady=4)
            grade.columnconfigure(1, weight=1)
        for rotulo, texto in self.textos:
            ttk.Label(cartao, text=rotulo, style="Campo.TLabel").pack(anchor="w", pady=(14, 6))
            linhas = max(2, min(7, len(texto) // 80 + texto.count("\n") + 1))
            caixa = tk.Text(cartao, height=linhas, wrap="word", takefocus=True)
            _estilizar_caixa_texto(caixa)
            caixa.configure(font=FONTE_TEXTO)
            caixa.insert("1.0", texto)
            caixa.configure(state="disabled")  # só leitura (dá para selecionar e copiar)
            caixa.pack(fill="x")
        vazios = conferencia.campos_vazios(self.campos, self.textos)
        for aviso in self.avisos_extras + ([f"Sem preenchimento: {', '.join(vazios)}. Confira nos Parâmetros."]
                                           if vazios else []):
            ttk.Label(cartao, text=f"⚠  {aviso}", style="Aviso.TLabel", wraplength=820,
                      justify="left").pack(anchor="w", pady=(12, 0))
        _ajustar_cartoes(cartao)
        self._focar_principal()

    # ---- etapa 2: continuar? ----
    def _montar_etapa_continuar(self):
        self._limpar()
        self._cabecalho(self._etapas, "Deseja realmente continuar?")
        self._botoes("▶  Continuar", self._continuar)
        cartao = Cartao(self.corpo, text="O que vai acontecer")
        cartao.pack(fill="both", expand=True)
        if self.contexto:
            ttk.Label(cartao, text=f"📍  {self.contexto}", style="Instrucao.TLabel", wraplength=820,
                      justify="left").pack(anchor="w", pady=(0, 10))
        if self.aviso:
            ttk.Label(cartao, text=self.aviso, wraplength=820, justify="left").pack(anchor="w")
        if self._etapas == 1:
            for aviso in self.avisos_extras:
                ttk.Label(cartao, text=f"⚠  {aviso}", style="Aviso.TLabel", wraplength=820,
                          justify="left").pack(anchor="w", pady=(12, 0))
        _ajustar_cartoes(cartao)
        if self.janela.winfo_viewable():
            self._ajustar_tamanho()
        self._focar_principal()

    def _continuar(self):
        self.resultado = True
        self._fechar()

    def _corrigir(self):
        self.resultado = False
        self._fechar()

    def _fechar(self):
        try:
            self.janela.grab_release()
        except tk.TclError:
            pass
        self.janela.destroy()


class AplicativoAmigo:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(f"{NOME_APP} {__version__} - Automações SIGEF")
        self.root.geometry("1360x880")
        self.root.minsize(1100, 700)

        self.config = None
        self.worksheet = None
        self.dados = None

        self.fila_log = queue.Queue()
        self.vars_parametros = {}
        self.retornos_parametros = {}
        self.vars_colunas = {}
        self.entradas_colunas = {}
        self.botoes_automacao = {}
        self.cartoes_relatorio = {}
        self.vars_tempos_manuais = {}
        self.cartoes_estatisticas = {}

        # Aba "Lançamento Manual" (sem planilha).
        self.vars_parametros_manual = {}
        self.entradas_parametros_manual = {}
        self.retornos_parametros_manual = {}
        self.itens_manual_pendentes = []    # [(número da pessoa, item)] - ainda não lançados
        self.itens_manual_resultados = {}   # {número da pessoa: item} - já passaram pela cadeia
        self.contador_manual = 0
        self.vars_cancelamento = {}          # Cancelar NL sem planilha: CE, NL, valor
        self.entradas_cancelamento = {}
        self.retornos_cancelamento = {}
        self.contador_cancelamento_manual = 0
        self.vars_apagar_ce = {}             # Apagar CE sem planilha: só a CE
        self.entradas_apagar_ce = {}
        self.retornos_apagar_ce = {}
        self.contador_apagar_ce_manual = 0
        self.parar_manual = threading.Event()
        self._manual_rodando = False

        # Só 1 automação por vez mexe no navegador do SIGEF - seja a da
        # planilha (aba Automações), seja a do Lançamento Manual.
        self.automacao_em_andamento = False
        self.var_simulacao = tk.BooleanVar(value=False)   # modo simulação (sempre começa desligado)
        self._nome_automacao_atual = ""

        # Navegação (menu lateral) e gaveta de mensagens.
        self.paginas = {}
        self.itens_menu = {}
        self.pagina_atual = None
        self.gaveta_aberta = False
        self.mensagens_nao_vistas = 0

        self._montar_tela_preparo()
        self.root.after(100, self._drenar_fila_log)

    # ------------------------------------------------------------------
    # TELA DE PREPARO (checagem/instalação de dependências)
    #
    # Roda automaticamente assim que o aplicativo abre, ANTES de mostrar a
    # janela principal - o usuário não precisa clicar em nada nem rodar
    # nenhum comando: se faltar algo (pacotes Python, navegador do
    # Playwright), o próprio programa baixa e instala sozinho aqui.
    # ------------------------------------------------------------------
    def _montar_tela_preparo(self):
        self.frame_preparo = ttk.Frame(self.root, padding=48)
        self.frame_preparo.pack(fill="both", expand=True)

        cartao = Cartao(self.frame_preparo)
        cartao.place(relx=0.5, rely=0.45, anchor="center", relwidth=0.62)
        ttk.Label(cartao, text=f"🤝  {NOME_APP}", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(
            cartao, text="Preparando tudo para você...", style="Secao.TLabel",
        ).pack(anchor="w", pady=(10, 4))
        ttk.Label(
            cartao,
            text="Isso só demora na primeira vez que o programa é aberto neste computador. "
                 "Não precisa fazer nada - é só esperar.",
            style="Instrucao.TLabel", wraplength=640, justify="left",
        ).pack(anchor="w", pady=(0, 20))

        self.barra_preparo = ttk.Progressbar(cartao, mode="indeterminate")
        self.barra_preparo.pack(fill="x")
        self.barra_preparo.start(12)

        self.texto_preparo = tk.Text(cartao, height=10, wrap="word", state="disabled")
        _estilizar_caixa_texto(self.texto_preparo)
        self.texto_preparo.pack(fill="both", expand=True, pady=(20, 0))
        _ajustar_cartoes(cartao)

        threading.Thread(target=self._preparar_em_segundo_plano, daemon=True).start()

    def _log_preparo(self, mensagem: str):
        if not mensagem.strip():
            return
        self.fila_log.put(("preparo", mensagem))

    def _preparar_em_segundo_plano(self):
        try:
            pendencias = verificar_pendencias()
            if not pendencias:
                self._log_preparo("Tudo certo - nada precisa ser baixado desta vez.")
                ok = True
            else:
                self._log_preparo("Primeira vez usando o Seduc pag neste computador - preparando:")
                for item in pendencias:
                    self._log_preparo(f"  - {item}")
                ok = instalar_dependencias(self._log_preparo)
        except Exception as erro:
            ok = False
            self._log_preparo(f"Erro inesperado ao preparar o sistema: {erro}")
        self.fila_log.put(("preparo_fim", ok))

    def _finalizar_preparo(self, ok: bool):
        self.barra_preparo.stop()
        if not ok:
            messagebox.showwarning(
                NOME_APP,
                "Não foi possível preparar automaticamente tudo que o sistema precisa "
                "(veja o log). Você pode continuar, mas alguma automação pode falhar até "
                "isso ser resolvido - reabrir o aplicativo tenta de novo.",
            )
        self.frame_preparo.destroy()
        self._montar_janela_principal()

    # ------------------------------------------------------------------
    # JANELA PRINCIPAL
    # ------------------------------------------------------------------
    # Itens do menu lateral: (grupo, chave da tela, ícone + nome, dica).
    MENU_LATERAL = [
        ("", "inicio", "🏠   Início", "Tela inicial: escolha o que você quer fazer."),
        ("TRABALHAR", "automacoes", "🤖   Com planilha", "Rodar as automações lendo a planilha do Excel."),
        ("TRABALHAR", "manual", "✍   Sem planilha", "Digitar os dados de cada pessoa e lançar CE → NL → PP → OB."),
        ("CONFIGURAR", "parametros", "⚙   Parâmetros", "Data, processo, mês e textos usados nas automações."),
        ("CONFIGURAR", "colunas", "🧱   Colunas", "Em qual coluna do Excel está cada informação."),
        ("CONFIGURAR", "acessibilidade", "♿   Acessibilidade", "Tamanho das letras, alto contraste e atalhos de teclado."),
        ("ACOMPANHAR", "estatisticas", "📊   Estatísticas", "Quanto tempo a automação já economizou."),
        ("ACOMPANHAR", "relatorio", "📅   Relatório", "Quantos documentos foram feitos em cada mês."),
    ]

    def _montar_janela_principal(self):
        self.config = carregar_configuracoes()

        # ---- Menu lateral (esquerda) ----
        barra_lateral = ttk.Frame(self.root, style="Lateral.TFrame", width=px(250 * FATOR_TEXTO))
        barra_lateral.pack(side="left", fill="y")
        barra_lateral.pack_propagate(False)

        # Situação atual, sempre à vista no rodapé do menu (fora da rolagem).
        situacao = ttk.Frame(barra_lateral, style="Lateral.TFrame", padding=px((24, 16, 20, 24)))
        situacao.pack(side="bottom", fill="x")
        # Modo simulação: fica no menu (vale para TODAS as telas) e à vista.
        self.caixa_simulacao = ttk.Checkbutton(
            situacao, text="🧪  Modo simulação", variable=self.var_simulacao,
            style="Lateral.TCheckbutton", command=self._ao_mudar_simulacao,
        )
        self.caixa_simulacao.pack(anchor="w", pady=(0, 14))
        Dica(self.caixa_simulacao,
             "Ligado: as automações fazem tudo no SIGEF de verdade (pesquisam credor, empenho, "
             "conta, conferem valores), mas PARAM ANTES de confirmar - nada é gerado. No lugar do "
             "número aparece \"SIMULADO ✓\" (daria certo) ou \"SIMULADO ✗\" com o motivo. "
             "Ótimo para conferir uma planilha ou treinar alguém.")
        ttk.Label(situacao, text="SITUAÇÃO", style="LateralGrupo.TLabel").pack(anchor="w", pady=(0, 8))
        self.rotulo_lateral_planilha = ttk.Label(situacao, text="", style="LateralStatus.TLabel", wraplength=int(200 * FATOR_TEXTO), justify="left")
        self.rotulo_lateral_planilha.pack(anchor="w", pady=2)
        self.rotulo_lateral_robo = ttk.Label(situacao, text="", style="LateralStatus.TLabel", wraplength=int(200 * FATOR_TEXTO), justify="left")
        self.rotulo_lateral_robo.pack(anchor="w", pady=2)
        ttk.Label(
            situacao, text="© 2026 Pedro Henrique Carpina Farias Alves\nTodos os direitos reservados",
            style="LateralDireitos.TLabel", justify="left",
        ).pack(anchor="w", pady=(14, 0))

        # Itens do menu numa área com rolagem própria (em telas baixas ou
        # com o Windows em 150%, nem todos cabiam - e não havia como descer).
        lateral = _criar_area_rolavel(barra_lateral, fundo=COR_LATERAL, margens=(0, 0, 0, 0),
                                      estilo_conteudo="Lateral.TFrame")
        marca = ttk.Frame(lateral, style="Lateral.TFrame", padding=px((24, 28, 24, 22)))
        marca.pack(fill="x")
        ttk.Label(marca, text=f"🤝  {NOME_APP}", style="LateralMarca.TLabel").pack(anchor="w")
        ttk.Label(marca, text=f"Automações do SIGEF\nVersão {__version__}", style="LateralSub.TLabel").pack(anchor="w", pady=(2, 0))

        grupo_atual = None
        for grupo, chave, texto, dica in self.MENU_LATERAL:
            if grupo and grupo != grupo_atual:
                ttk.Label(lateral, text=grupo, style="LateralGrupo.TLabel").pack(anchor="w", padx=26, pady=(20, 6))
                grupo_atual = grupo
            linha = ttk.Frame(lateral, style="Lateral.TFrame")
            linha.pack(fill="x", padx=(0, 12), pady=1)
            marca_ativa = ttk.Frame(linha, style="MenuMarca.TFrame", width=px(4))
            marca_ativa.pack(side="left", fill="y")
            botao = ttk.Button(linha, text=texto, style="Menu.TButton", command=lambda c=chave: self._mostrar_pagina(c))
            botao.pack(side="left", fill="x", expand=True)
            Dica(botao, dica)
            self.itens_menu[chave] = (botao, marca_ativa)

        ttk.Frame(lateral, style="Lateral.TFrame", height=px(16)).pack(fill="x")

        # ---- Área principal (direita): telas + gaveta de mensagens ----
        principal = ttk.Frame(self.root)
        principal.pack(side="left", fill="both", expand=True)

        self._montar_gaveta_mensagens(principal)

        area_paginas = ttk.Frame(principal)
        area_paginas.pack(side="top", fill="both", expand=True)

        # Faixa amarela no topo enquanto o modo simulação estiver ligado.
        self.faixa_simulacao = ttk.Frame(principal, style="Simulacao.TFrame", padding=px((28, 10, 20, 10)))
        self._area_paginas = area_paginas
        ttk.Label(
            self.faixa_simulacao,
            text="🧪  MODO SIMULAÇÃO LIGADO - tudo é conferido no SIGEF, mas as automações param "
                 "antes de confirmar. Nada é gerado.",
            style="Simulacao.TLabel", wraplength=900, justify="left",
        ).pack(side="left", fill="x", expand=True)
        ttk.Button(self.faixa_simulacao, text="Desligar", style="Simulacao.TButton",
                   command=self._desligar_simulacao).pack(side="right", padx=(12, 0))
        for _grupo, chave, _texto, _dica in self.MENU_LATERAL:
            self.paginas[chave] = ttk.Frame(area_paginas)

        # Os nomes antigos ("aba_...") continuam valendo: cada tela é
        # montada exatamente como antes, só que dentro de uma página.
        self.aba_inicio = self.paginas["inicio"]
        self.aba_automacoes = self.paginas["automacoes"]
        self.aba_manual = self.paginas["manual"]
        self.aba_parametros = self.paginas["parametros"]
        self.aba_colunas = self.paginas["colunas"]
        self.aba_estatisticas = self.paginas["estatisticas"]
        self.aba_relatorio = self.paginas["relatorio"]
        self.aba_acessibilidade = self.paginas["acessibilidade"]

        self._montar_aba_inicio()
        self._montar_aba_automacoes()
        self._montar_aba_manual()
        self._montar_aba_parametros()
        self._montar_aba_colunas()
        self._montar_aba_estatisticas()
        self._montar_aba_relatorio()
        self._montar_aba_acessibilidade()
        _ajustar_cartoes(self.root)

        adicionar_ouvinte(self._receber_log)
        diagnostico.iniciar_monitor()  # diagnóstico geral em segundo plano (apaga o que passa de 1 dia)
        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)
        # Roda do mouse: 1 ouvinte para o programa inteiro (ver `_rolar_com_mouse`).
        self.root.bind_all("<MouseWheel>", self._rolar_com_mouse)
        self.root.bind_all("<Button-4>", self._rolar_com_mouse)   # Linux
        self.root.bind_all("<Button-5>", self._rolar_com_mouse)   # Linux
        self._ligar_atalhos_teclado()
        # Em cima de uma caixa de seleção (Combobox), a roda trocava a opção sem
        # querer: agora ela rola a tela, como no resto do programa. Para trocar
        # a opção, é clicar e escolher na lista (que continua rolando normal).
        for sequencia in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.root.bind_class("TCombobox", sequencia, self._rolar_sem_trocar_opcao)
        # Progresso "linha X de Y" das automações (vem da thread da automação).
        execucao.adicionar_ouvinte_progresso(lambda atual, total: self.fila_log.put(("progresso", atual, total)))
        self._atualizar_status_lateral()
        self._mostrar_pagina("inicio")
        try:
            self.root.state("zoomed")  # Windows: abre maximizado (mais espaço, letras não apertadas)
        except tk.TclError:
            pass

        log_info("Interface gráfica pronta.")

    def _rolar_sem_trocar_opcao(self, evento):
        self._rolar_com_mouse(evento)
        return "break"  # não deixa o Combobox trocar a opção (nem rolar 2x pelo bind_all)

    def _rolar_com_mouse(self, evento):
        """
        Rola a área que está EMBAIXO do mouse (tela principal ou menu
        lateral), esteja o mouse sobre o fundo, um cartão, um texto ou um
        botão. Tabelas e a caixa de mensagens rolam o próprio conteúdo
        quando têm o que rolar; quando não têm, a roda rola a tela.
        """
        try:
            widget = self.root.winfo_containing(evento.x_root, evento.y_root)
        except (KeyError, tk.TclError):
            return
        if evento.num == 4:
            passos = -1
        elif evento.num == 5:
            passos = 1
        elif evento.delta:
            passos = -1 if evento.delta > 0 else 1
            passos *= max(1, abs(int(evento.delta)) // 120)
        else:
            return

        while widget is not None:
            classe = widget.winfo_class()
            if classe in ("Treeview", "Text", "Listbox"):
                try:
                    inicio, fim = widget.yview()
                except tk.TclError:
                    inicio, fim = 0.0, 1.0
                if inicio > 0.0 or fim < 1.0:
                    return  # ela mesma rola (comportamento padrão do Tk)
            if getattr(widget, "_area_rolavel", False):
                inicio, fim = widget.yview()
                if inicio <= 0.0 and fim >= 1.0:
                    return  # tudo cabe na tela - nada a rolar
                widget.yview_scroll(passos, "units")
                return
            widget = getattr(widget, "master", None)

    def _mostrar_pagina(self, chave: str):
        """Troca a tela mostrada à direita e destaca o item no menu."""
        if self.pagina_atual == chave:
            return
        if self.pagina_atual is not None:
            self.paginas[self.pagina_atual].pack_forget()
        self.paginas[chave].pack(fill="both", expand=True)
        self.pagina_atual = chave
        if chave == "manual" and hasattr(self, "botoes_pp_manual"):
            self._escolher_pp_manual(self.var_pp_ordem_manual.get())
        for outra, (botao, marca_ativa) in self.itens_menu.items():
            ativa = outra == chave
            botao.configure(style="MenuAtivo.TButton" if ativa else "Menu.TButton")
            marca_ativa.configure(style="MenuMarcaAtiva.TFrame" if ativa else "MenuMarca.TFrame")
        # Telas que mostram números sempre abrem atualizadas.
        if chave == "inicio":
            self._atualizar_inicio()
        elif chave == "estatisticas":
            self._atualizar_estatisticas()
        elif chave == "relatorio":
            self._atualizar_relatorio()
        elif chave == "automacoes":
            self._atualizar_lista_planilhas()  # detecta as planilhas abertas no Excel

    def _ao_mudar_simulacao(self):
        """Mostra/esconde a faixa amarela e avisa no painel."""
        if self.var_simulacao.get():
            self.faixa_simulacao.pack(side="top", fill="x", before=self._area_paginas)
            log_aviso("Modo simulação LIGADO: as automações vão parar antes de confirmar - nada será gerado.")
        else:
            self.faixa_simulacao.pack_forget()
            log_info("Modo simulação desligado: as automações voltam a confirmar de verdade no SIGEF.")

    def _desligar_simulacao(self):
        if self.automacao_em_andamento:
            messagebox.showinfo(NOME_APP, "Espere a automação terminar para desligar a simulação.")
            return
        self.var_simulacao.set(False)
        self._ao_mudar_simulacao()

    def _atualizar_status_lateral(self):
        """Rodapé do menu: planilha conectada? automação rodando?"""
        if not hasattr(self, "rotulo_lateral_planilha"):
            return
        if self.dados is not None and self.worksheet is not None:
            self.rotulo_lateral_planilha.config(text=f"📄  Planilha conectada\n      {len(self.dados)} linha(s)")
            _estilo(self.rotulo_lateral_planilha, "LateralStatusOk.TLabel")
        else:
            self.rotulo_lateral_planilha.config(text="📄  Planilha não conectada")
            _estilo(self.rotulo_lateral_planilha, "LateralStatus.TLabel")
        # Não dá para ligar/desligar a simulação no meio de uma automação.
        self.caixa_simulacao.config(state="disabled" if self.automacao_em_andamento else "normal")
        if self.automacao_em_andamento:
            self.rotulo_lateral_robo.config(text="⏳  Trabalhando no SIGEF...\n      não mexa no navegador")
            _estilo(self.rotulo_lateral_robo, "LateralStatusAviso.TLabel")
        else:
            self.rotulo_lateral_robo.config(text="💤  Nenhuma automação rodando")
            _estilo(self.rotulo_lateral_robo, "LateralStatus.TLabel")

    # ---- Gaveta de mensagens (rodapé, recolhível) ----
    def _montar_gaveta_mensagens(self, pai):
        """
        As mensagens do sistema ficam numa "gaveta" no rodapé: fechada, ela
        ocupa 1 linha só e mostra a ÚLTIMA mensagem (colorida); aberta,
        mostra o histórico completo. Antes o quadro de mensagens ficava
        sempre aberto e tomava boa parte da altura da janela.
        """
        gaveta = ttk.Frame(pai, style="Gaveta.TFrame")
        gaveta.pack(side="bottom", fill="x")
        barra = ttk.Frame(gaveta, style="Gaveta.TFrame", padding=px((28, 8, 20, 8)))
        barra.pack(fill="x")
        ttk.Label(barra, text="💬", style="Gaveta.TLabel").pack(side="left")
        self.rotulo_ultima_mensagem = ttk.Label(
            barra, text="As mensagens do programa aparecem aqui.", style="Gaveta.TLabel",
        )
        self.rotulo_ultima_mensagem.pack(side="left", padx=(10, 0), fill="x", expand=True)
        self.botao_gaveta = ttk.Button(barra, text="▴  Ver todas as mensagens", style="Gaveta.TButton",
                                       command=self._alternar_gaveta)
        self.botao_gaveta.pack(side="right")
        Dica(self.botao_gaveta, "Abre (ou fecha) o histórico completo do que o programa fez: "
                                "✅ deu certo, ⚠ atenção, ❗ deu erro.")

        self.corpo_gaveta = ttk.Frame(gaveta, style="Gaveta.TFrame", padding=px((28, 0, 20, 14)))
        barra_rolagem = ttk.Scrollbar(self.corpo_gaveta)
        barra_rolagem.pack(side="right", fill="y")
        self.texto_log = tk.Text(
            self.corpo_gaveta, height=11, wrap="word", state="disabled",
            yscrollcommand=barra_rolagem.set,
        )
        _estilizar_caixa_texto(self.texto_log)
        for nivel, cor in CORES_NIVEL_LOG.items():
            self.texto_log.tag_config(nivel, foreground=cor)
        self.texto_log.pack(fill="both", expand=True)
        barra_rolagem.config(command=self.texto_log.yview)

    def _alternar_gaveta(self):
        self.gaveta_aberta = not self.gaveta_aberta
        if self.gaveta_aberta:
            self.corpo_gaveta.pack(fill="x")
            self.botao_gaveta.config(text="▾  Esconder mensagens")
            self.texto_log.see("end")
            self.mensagens_nao_vistas = 0
        else:
            self.corpo_gaveta.pack_forget()
            self.botao_gaveta.config(text="▴  Ver todas as mensagens")

    def _ao_fechar(self):
        if self.automacao_em_andamento:
            if not messagebox.askyesno(
                NOME_APP,
                "Uma automação ainda está trabalhando no SIGEF.\n\n"
                "Se fechar agora, um lançamento pode ficar pela metade.\n\n"
                "Fechar o programa mesmo assim?",
                icon="warning",
            ):
                return
        elif self.itens_manual_resultados:
            if not messagebox.askyesno(
                NOME_APP,
                "Os resultados da tela \"✍ Sem planilha\" NÃO ficam salvos em lugar nenhum.\n\n"
                "Se você ainda não anotou ou copiou os números (CE, NL, PP e OB), "
                "clique em \"Não\" e use o botão \"Copiar resultados\".\n\n"
                "Fechar o programa mesmo assim?",
                icon="warning",
            ):
                return
        remover_ouvinte(self._receber_log)
        self.root.destroy()

    # ---- log: thread-safe (automações rodam em background thread) ----
    def _receber_log(self, nivel: str, mensagem: str):
        self.fila_log.put(("log", nivel, mensagem))

    def _drenar_fila_log(self):
        """
        Esvazia a fila de mensagens que as automações (em outra thread)
        mandam para a tela. As mensagens de log são escritas EM LOTE - 1
        só atualização da caixa de texto por volta, em vez de 1 por
        mensagem - e do progresso só vale o último valor da volta. Isso
        deixa a janela leve mesmo quando a automação escreve muito rápido.
        """
        lote_log = []
        progresso = None
        tratados = 0
        try:
            while tratados < ITENS_FILA_POR_VOLTA:
                item = self.fila_log.get_nowait()
                tratados += 1
                if item[0] == "log":
                    lote_log.append((item[1], item[2]))
                    continue
                if item[0] == "progresso":
                    progresso = (item[1], item[2])
                    continue
                # Itens de outro tipo mudam a tela: antes, escreve o que já veio.
                if lote_log:
                    self._escrever_logs_em_lote(lote_log)
                    lote_log = []
                if item[0] == "preparo":
                    self._escrever_preparo(item[1])
                elif item[0] == "preparo_fim":
                    self._finalizar_preparo(item[1])
        except queue.Empty:
            pass
        if lote_log:
            self._escrever_logs_em_lote(lote_log)
        if progresso is not None:
            self._mostrar_progresso_automacao(*progresso)
        # Com mensagens chegando, volta logo; parado, confere com menos frequência.
        self.root.after(60 if tratados else 150, self._drenar_fila_log)

    def _escrever_preparo(self, mensagem: str):
        if not hasattr(self, "texto_preparo") or not self.texto_preparo.winfo_exists():
            return
        self.texto_preparo.config(state="normal")
        self.texto_preparo.insert("end", mensagem + "\n")
        self.texto_preparo.see("end")
        self.texto_preparo.config(state="disabled")

    def _escrever_log(self, nivel: str, mensagem: str):
        self._escrever_logs_em_lote([(nivel, mensagem)])

    def _escrever_logs_em_lote(self, mensagens):
        if not mensagens or not hasattr(self, "texto_log") or not self.texto_log.winfo_exists():
            return
        hora = datetime.now().strftime("%H:%M")
        caixa = self.texto_log
        caixa.config(state="normal")
        texto = nivel = ""
        for nivel, mensagem in mensagens:
            prefixo = PREFIXOS_NIVEL_LOG.get(nivel, "")
            texto = f"{prefixo} {mensagem}" if prefixo else mensagem
            caixa.insert("end", f"{hora}  {texto}\n", nivel)
        # Guarda só as últimas LIMITE_LINHAS_LOG linhas (as antigas saem).
        excesso = int(caixa.index("end-1c").split(".")[0]) - LIMITE_LINHAS_LOG
        if excesso > 0:
            caixa.delete("1.0", f"{excesso + 1}.0")
        if self.gaveta_aberta:
            caixa.see("end")
        caixa.config(state="disabled")

        # Gaveta fechada: mostra a última mensagem (cortada, numa linha só).
        resumo = texto if len(texto) <= 150 else texto[:147] + "..."
        if not self.gaveta_aberta:
            self.mensagens_nao_vistas += len(mensagens)
        self.rotulo_ultima_mensagem.config(text=f"{hora}   {resumo}")
        _estilo(self.rotulo_ultima_mensagem, f"Gaveta{nivel.capitalize()}.TLabel"
                if nivel in CORES_NIVEL_LOG else "Gaveta.TLabel")

    # ------------------------------------------------------------------
    # TELA: INÍCIO
    #
    # Primeira tela ao abrir: em vez de despejar todas as opções de uma vez,
    # pergunta o que a pessoa quer fazer e oferece os 2 caminhos principais
    # em cartões grandes (com planilha / sem planilha), mais um resumo
    # rápido da situação.
    # ------------------------------------------------------------------
    def _montar_aba_inicio(self):
        conteudo = _criar_area_rolavel(self.aba_inicio)
        _criar_cabecalho_aba(
            conteudo,
            "👋  Olá! O que você quer fazer hoje?",
            "Escolha um dos caminhos abaixo. Você pode voltar para cá quando quiser, pelo "
            "🏠 Início no menu da esquerda.",
        )

        caminhos = ttk.Frame(conteudo)
        caminhos.pack(fill="x", pady=(0, 22))
        opcoes = [
            ("📄", "Lançar usando a planilha",
             "O programa lê as pessoas da planilha do Excel e faz as etapas no SIGEF, anotando "
             "os números de volta na planilha.",
             "Melhor para muitas pessoas de uma vez.", "Ir para  🤖 Com planilha  →", "automacoes"),
            ("✍", "Digitar os dados de cada pessoa",
             "Você digita CPF, empenho, banco, agência, conta e valor, e o programa faz sozinho "
             "CE → NL → PP → OB.",
             "Melhor para poucas pessoas. Não usa a planilha.", "Ir para  ✍ Sem planilha  →", "manual"),
        ]
        for coluna, (icone, titulo, texto, melhor, botao_texto, destino) in enumerate(opcoes):
            cartao = Cartao(caminhos)
            cartao.grid(row=0, column=coluna, sticky="nsew", padx=(0 if coluna == 0 else 20, 0))
            caminhos.columnconfigure(coluna, weight=1, uniform="caminhos")
            ttk.Label(cartao, text=icone, style="NumeroGrande.TLabel").pack(anchor="w")
            ttk.Label(cartao, text=titulo, style="Secao.TLabel", wraplength=420, justify="left").pack(anchor="w", pady=(10, 6))
            ttk.Label(cartao, text=texto, style="Instrucao.TLabel", wraplength=420, justify="left").pack(anchor="w")
            ttk.Label(cartao, text=f"👍  {melhor}", style="Dica.TLabel").pack(anchor="w", pady=(12, 18))
            ttk.Button(
                cartao, text=botao_texto, style="Principal.TButton",
                command=lambda d=destino: self._mostrar_pagina(d),
            ).pack(anchor="w")

        # ---- Navegador do SIGEF (Chrome em modo debug) ----
        cartao_chrome = Cartao(conteudo, text="🌐  Navegador do SIGEF")
        cartao_chrome.pack(fill="x", pady=(0, 22))
        ttk.Label(
            cartao_chrome,
            text="Antes de lançar, abra o Chrome do Seduc pag e entre no SIGEF com a sua conta e senha. "
                 "O programa usa esse mesmo Chrome para fazer as etapas - deixe-o aberto.",
            style="Instrucao.TLabel", wraplength=900, justify="left",
        ).pack(anchor="w")
        linha_chrome = ttk.Frame(cartao_chrome)
        linha_chrome.pack(fill="x", pady=(14, 0))
        self.botao_chrome = ttk.Button(
            linha_chrome, text="🌐  Abrir Chrome (SIGEF)", style="Principal.TButton",
            command=self._abrir_chrome_debug,
        )
        self.botao_chrome.pack(side="left")
        Dica(self.botao_chrome,
             "Abre o Google Chrome em modo debug (o que o programa precisa) já na página de login do "
             "SIGEF. Se ele já estiver aberto, só abre o SIGEF numa aba nova.")
        self.rotulo_chrome = ttk.Label(linha_chrome, text="", style="Dica.TLabel", wraplength=640, justify="left")
        self.rotulo_chrome.pack(side="left", padx=(18, 0))

        resumo = ttk.Frame(conteudo)
        resumo.pack(fill="x", pady=(0, 22))
        self.rotulos_inicio = {}
        blocos = [
            ("parametros", "⚙  Parâmetros", "Conferir parâmetros", "parametros"),
            ("economia", "🎉  Economia", "Ver estatísticas", "estatisticas"),
            ("mes", "📅  Este mês", "Ver relatório", "relatorio"),
        ]
        for coluna, (chave, titulo, botao_texto, destino) in enumerate(blocos):
            cartao = Cartao(resumo, text=titulo)
            cartao.grid(row=0, column=coluna, sticky="nsew", padx=(0 if coluna == 0 else 20, 0))
            resumo.columnconfigure(coluna, weight=1, uniform="resumo")
            valor = ttk.Label(cartao, text="-", style="Subtitulo.TLabel", wraplength=280, justify="left")
            valor.pack(anchor="w")
            detalhe = ttk.Label(cartao, text="", style="Dica.TLabel", wraplength=280, justify="left")
            detalhe.pack(anchor="w", pady=(6, 16))
            ttk.Button(cartao, text=botao_texto, command=lambda d=destino: self._mostrar_pagina(d)).pack(anchor="w")
            self.rotulos_inicio[chave] = (valor, detalhe)

        dica = Cartao(conteudo)
        dica.pack(fill="x")
        ttk.Label(
            dica,
            text="💡  Dica: pare o mouse em cima de qualquer botão para ver o que ele faz. Em cada "
                 "tela, o botão \"❓ Como usar\" (no canto de cima) mostra o passo a passo.",
            style="Instrucao.TLabel", wraplength=900, justify="left",
        ).pack(anchor="w")

    def _abrir_chrome_debug(self):
        """Botão da tela Início: abre o Chrome em modo debug no portal do SIGEF."""
        self.botao_chrome.config(state="disabled")
        _mostrar_retorno_campo(self.rotulo_chrome, "dica", "Abrindo o Chrome...")

        def tarefa():
            try:
                deu_certo, mensagem = abrir_chrome_depuracao()
            except Exception as erro:
                deu_certo, mensagem = False, f"Não foi possível abrir o Chrome: {erro}"

            def concluir():
                self.botao_chrome.config(state="normal")
                _mostrar_retorno_campo(self.rotulo_chrome, "ok" if deu_certo else "erro", mensagem)
                (log_sucesso if deu_certo else log_erro)(mensagem)
            self.root.after(0, concluir)

        threading.Thread(target=tarefa, daemon=True).start()

    def _atualizar_inicio(self):
        if not getattr(self, "rotulos_inicio", None):
            return
        valor, detalhe = self.rotulos_inicio["parametros"]
        faltando = [nome for chave, nome in (("data", "data"), ("processo", "processo"),
                                             ("mes_referencia", "mês"), ("caminho_planilha", "planilha"))
                    if not str(self.config.get(chave) or "").strip()]
        if faltando:
            valor.config(text=f"Falta preencher: {', '.join(faltando)}")
            _estilo(valor, "Aviso.TLabel")
        else:
            valor.config(text="Tudo preenchido ✅")
            _estilo(valor, "Sucesso.TLabel")
        detalhe.config(
            text=f"Data {self.config.get('data') or '-'}  •  Mês {self.config.get('mes_referencia') or '-'}\n"
                 f"Processo {self.config.get('processo') or '-'}"
        )

        valor, detalhe = self.rotulos_inicio["economia"]
        try:
            totais = calcular_estatisticas("Todo o período", self.config)["totais"]
            valor.config(text=formatar_duracao(max(0, totais["tempo_economizado_segundos"])))
            detalhe.config(text=f"desde o começo, em {totais['processados']} item(ns) feitos pela automação")
        except Exception:
            valor.config(text="-")
        _estilo(valor, "Sucesso.TLabel")

        valor, detalhe = self.rotulos_inicio["mes"]
        try:
            mes = resumo_mes(datetime.now().strftime("%m/%Y"))
            partes = [f"{categoria} {mes['categorias'][categoria]['processados']}" for categoria in CATEGORIAS_PRINCIPAIS]
            valor.config(text="   •   ".join(partes))
            detalhe.config(text=f"{mes['total_execucoes']} automação(ões) rodada(s) em {mes['mes_ano']}")
        except Exception:
            valor.config(text="-")

    # ------------------------------------------------------------------
    # ABA: AUTOMAÇÕES
    # ------------------------------------------------------------------
    def _montar_aba_automacoes(self):
        # A aba fica dentro de uma área com rolagem (ver `_criar_area_rolavel`)
        # - com fontes maiores e o painel de andamento, o conteúdo desta aba
        # passou a ser mais alto do que cabe de uma vez em telas menores;
        # assim, nada fica escondido/cortado embaixo - basta rolar para ver
        # o resto.
        conteudo = _criar_area_rolavel(self.aba_automacoes)

        _criar_cabecalho_aba(
            conteudo,
            "🤖  Lançar com a planilha",
            "Escolha a planilha do Excel, conecte e clique nas etapas na ordem, de cima para baixo. "
            "Os números gerados vão direto para a planilha.",
            passos=[
                "Confira na tela ⚙ Parâmetros a data, o processo e o mês.",
                "Em \"Planilha do Excel\", clique na planilha das pessoas (ela aparece na lista se "
                "estiver aberta no Excel; senão use \"Procurar arquivo\"), na aba onde estão os dados, "
                "e diga em qual linha está a primeira pessoa (\"Linha inicial\").",
                "Na tela 🏠 Início, clique em \"🌐 Abrir Chrome (SIGEF)\", entre com sua conta e senha "
                "e deixe esse Chrome aberto.",
                "Clique em \"🔌 Conectar planilha\" e espere aparecer ✅ em verde. (Só na primeira vez: "
                "depois, o programa relê a planilha sozinho antes de cada etapa.)",
                "Clique nas etapas uma de cada vez, nesta ordem: CE → NL → PP → Conferir contas → OB. "
                "Espere cada uma terminar antes de clicar na próxima.",
                "Acompanhe o quadro \"Andamento\" e as mensagens lá embaixo. Passe o mouse em cima "
                "de um botão para ver o que ele faz.",
            ],
            ajuda_aberta=False,
        )

        # ---- Escolha da planilha (planilha, aba e linha inicial) ----
        self._montar_cartao_planilha(conteudo)

        # ---- Planilha ----
        # Planilha e Andamento lado a lado: as 2 coisas que a pessoa olha o
        # tempo todo ficam no topo, sem empurrar as etapas para baixo.
        linha_topo = ttk.Frame(conteudo)
        linha_topo.pack(fill="x", pady=(0, 22))
        linha_topo.columnconfigure(0, weight=1, uniform="topo")
        linha_topo.columnconfigure(1, weight=1, uniform="topo")
        frame_planilha = Cartao(linha_topo, text="📄  Planilha")
        frame_planilha.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self.rotulo_status_planilha = ttk.Label(
            frame_planilha, text="⚪  Nenhuma planilha conectada ainda.", style="Instrucao.TLabel",
            wraplength=420, justify="left",
        )
        self.rotulo_status_planilha.pack(anchor="w", pady=(0, 14))
        botao_conectar = ttk.Button(
            frame_planilha, text="🔌  Conectar planilha", style="Principal.TButton",
            command=self._conectar_e_ler,
        )
        botao_conectar.pack(anchor="w")
        Dica(botao_conectar, "Grava a escolha de planilha, aba e linha inicial do quadro acima, abre (ou "
                             "reaproveita, se já estiver aberta) a planilha e lê as linhas a partir da "
                             "\"Linha inicial\".")
        self.botao_conectar = botao_conectar

        # ---- Painel de andamento (barra de progresso das automações) ----
        # A barra fica "indeterminada" (vai e volta) em vez de mostrar uma
        # porcentagem exata, porque as automações não informam quantas
        # etapas internas faltam - ainda assim, deixa bem claro quando algo
        # está rodando e quando terminou (com sucesso ou erro).
        frame_progresso = Cartao(linha_topo, text="⏱  Andamento")
        frame_progresso.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        self.rotulo_progresso = ttk.Label(
            frame_progresso, text="💤  Nenhuma automação rodando agora.",
            style="Instrucao.TLabel", wraplength=420, justify="left",
        )
        self.rotulo_progresso.pack(anchor="w", pady=(0, 14))
        # Parada, a barra fica vazia (modo "determinado", valor 0); rodando,
        # vira a barra que vai e volta (ver `_iniciar_progresso_automacao`).
        self.barra_progresso_automacao = ttk.Progressbar(frame_progresso, mode="determinate", value=0)
        self.barra_progresso_automacao.pack(fill="x", pady=(8, 0))
        self.botao_parar_automacao = ttk.Button(
            frame_progresso, text="⏹  Parar depois da linha atual", state="disabled",
            command=self._parar_automacao_planilha,
        )
        self.botao_parar_automacao.pack(anchor="w", pady=(14, 0))
        Dica(self.botao_parar_automacao,
             "A linha que está sendo feita agora termina normalmente (nada fica pela metade) e a "
             "automação para antes da próxima. Na OB, para entre um lote e outro.")
        self._ultimas_falhas = (None, "", {})  # (nº da automação, nome, {linha: motivo})
        self.botao_refazer_erros = ttk.Button(
            frame_progresso, text="🔁  Refazer as linhas com erro", state="disabled",
            command=self._refazer_linhas_com_erro,
        )
        self.botao_refazer_erros.pack(anchor="w", pady=(8, 0))
        Dica(self.botao_refazer_erros,
             "Roda de novo a última automação SÓ nas linhas que deram erro nela. As outras nem abrem "
             "o SIGEF. O resultado vai para a planilha como sempre; se der erro de novo, o programa "
             "mostra a causa de cada linha.")

        for indice, (titulo, numeros) in enumerate(GRUPOS_AUTOMACOES):
            grupo = Cartao(conteudo, text=f"{NUMEROS_CIRCULADOS[indice]}  {titulo}", padding=12)
            grupo.pack(fill="x", pady=(0, 18))
            ttk.Label(grupo, text=DESCRICOES_GRUPOS_AUTOMACOES[titulo], style="Dica.TLabel").pack(
                anchor="w", pady=(0, 8)
            )
            linha_botoes = ttk.Frame(grupo)
            linha_botoes.pack(fill="x")
            for posicao, numero in enumerate(numeros):
                texto_botao, explicacao = BOTOES_AUTOMACOES[numero]
                botao = ttk.Button(
                    linha_botoes, text=texto_botao, state="disabled",
                    command=lambda n=numero: self._executar_automacao(n),
                )
                # Até 3 por linha: com 4 botões (OB) o último não fica cortado.
                botao.grid(row=posicao // 3, column=posicao % 3, sticky="w", padx=(0, 10), pady=2)
                Dica(botao, explicacao)
                self.botoes_automacao[numero] = botao

    def _definir_botoes_automacao(self, habilitado: bool):
        estado = "normal" if habilitado else "disabled"
        for botao in self.botoes_automacao.values():
            botao.config(state=estado)

    def _parar_automacao_planilha(self):
        execucao.pedir_parada()
        self.botao_parar_automacao.config(state="disabled", text="⏳  Vai parar depois da linha atual...")
        log_aviso("Parada pedida: a automação vai terminar a linha atual e parar.")

    def _mostrar_progresso_automacao(self, atual: int, total: int):
        """Recebe o "linha X de Y" das automações da planilha (o modo Sem
        planilha tem o próprio andamento, por pessoa)."""
        if not self.automacao_em_andamento or self._manual_rodando or total <= 0:
            return
        barra = self.barra_progresso_automacao
        if str(barra.cget("mode")) != "determinate":
            barra.stop()
            barra.config(mode="determinate")
        barra.config(maximum=total, value=max(0, atual - 1))
        prefixo = "🧪  Simulando" if execucao.em_simulacao() else "⏳  Fazendo"
        texto = f"{prefixo} \"{self._nome_automacao_atual}\": linha {min(atual, total)} de {total}."
        if atual >= total:
            texto = f"{prefixo} \"{self._nome_automacao_atual}\": terminando..."
        _configurar(self.rotulo_progresso, text=texto + " Não mexa no navegador.", style="Subtitulo.TLabel")

    def _iniciar_progresso_automacao(self, nome: str):
        _configurar(self.rotulo_progresso, 
            text=f"⏳  Fazendo \"{nome}\"... isso pode levar alguns minutos. Aguarde e não mexa no navegador.",
            style="Subtitulo.TLabel",
        )
        self.barra_progresso_automacao.config(mode="indeterminate")
        self.barra_progresso_automacao.start(12)

    def _parar_progresso_automacao(self, sucesso: bool, parou: bool = False, simulacao: bool = False):
        self.barra_progresso_automacao.stop()
        self.barra_progresso_automacao.config(mode="determinate", value=0)
        self.botao_parar_automacao.config(state="disabled", text="⏹  Parar depois da linha atual")
        if sucesso and parou:
            _configurar(self.rotulo_progresso,
                        text="⏹  Parado a seu pedido. As linhas que faltaram não foram feitas.",
                        style="Aviso.TLabel")
            return
        if sucesso and simulacao:
            _configurar(self.rotulo_progresso,
                        text="🧪  Simulação terminada - nada foi gerado. Veja na planilha o que daria certo (✓) e errado (✗).",
                        style="Aviso.TLabel")
            return
        if sucesso:
            _configurar(self.rotulo_progresso, 
                text="✅  Pronto! A automação terminou. Pode clicar na próxima etapa.",
                style="Sucesso.TLabel",
            )
        else:
            _configurar(self.rotulo_progresso, 
                text="❗  A automação terminou com erro - veja nas mensagens lá embaixo o que aconteceu.",
                style="Erro.TLabel",
            )

    def _salvar_planilha_escolhida(self) -> bool:
        """Grava no config a planilha, a aba e a linha inicial do quadro
        "Planilha do Excel". False (com aviso na tela) se algo está errado."""
        linha = self.vars_parametros["linha_inicial"].get().strip()
        if linha and not (linha.isdigit() and int(linha) >= 1):
            messagebox.showerror(NOME_APP, "A \"Linha inicial\" precisa ser só um número (ex: 37).")
            return False
        caminho = self.vars_parametros["caminho_planilha"].get().strip().strip('"')
        if not caminho:
            messagebox.showinfo(NOME_APP, "Escolha a planilha na lista (ou use \"Procurar arquivo\") antes de conectar.")
            return False
        self.config["caminho_planilha"] = caminho
        self.config["aba_planilha"] = self.vars_parametros["aba_planilha"].get().strip()
        if linha:
            self.config["linha_inicial"] = int(linha)
        salvar_configuracoes(self.config)
        self._atualizar_inicio()
        return True

    def _conectar_e_ler(self):
        if not self._salvar_planilha_escolhida():
            return
        self.botao_conectar.config(state="disabled")
        self._definir_botoes_automacao(False)
        threading.Thread(target=self._conectar_e_ler_em_segundo_plano, daemon=True).start()

    def _conectar_e_ler_em_segundo_plano(self):
        try:
            worksheet = conectar_planilha(self.config)
            if worksheet is None:
                self.root.after(0, lambda: self.botao_conectar.config(state="normal"))
                return

            linha_inicial = self.config.get("linha_inicial", 2)
            dados = ler_dados(worksheet, linha_inicial)

            self.worksheet = worksheet
            self.dados = dados

            if not dados:
                log_erro("Nenhum dado encontrado para processar (verifique a linha inicial).")
                self.root.after(0, lambda: self.botao_conectar.config(state="normal"))
                return

            def atualizar():
                _configurar(self.rotulo_status_planilha, 
                    text=f"✅  Planilha conectada: {len(dados)} linha(s) lida(s), a partir da linha {linha_inicial}.",
                    style="Sucesso.TLabel",
                )
                self.botao_conectar.config(state="normal")
                # Se o Lançamento Manual estiver rodando, os botões só
                # voltam quando ele terminar (1 automação por vez no SIGEF).
                self._definir_botoes_automacao(not self.automacao_em_andamento)
                self._atualizar_status_lateral()

            self.root.after(0, atualizar)
        except Exception:
            log_erro("Erro inesperado ao conectar/ler a planilha:")
            for linha in traceback.format_exc().splitlines():
                log_erro(linha)
            self.root.after(0, lambda: self.botao_conectar.config(state="normal"))

    def _refazer_linhas_com_erro(self):
        numero, _nome, falhas = self._ultimas_falhas
        if numero is None or not falhas:
            return
        self._executar_automacao(numero, linhas_alvo=set(falhas))

    def _mostrar_falhas(self, numero: int, nome: str, falhas: dict, refazendo: bool):
        """Depois de cada automação: lista no painel as linhas com erro e a causa
        de cada uma, e libera o botão "Refazer" para elas. Se era um "Refazer" e
        ainda sobrou erro, avisa numa janela com as causas."""
        self._ultimas_falhas = (numero, nome, falhas)
        if not falhas:
            self.botao_refazer_erros.config(state="disabled", text="🔁  Refazer as linhas com erro")
            if refazendo:
                log_sucesso(f"🔁 Refazer '{nome}': todas as linhas que tinham dado erro agora deram certo.")
            return
        causas = [f"Linha {linha}: {execucao.causa_para_usuario(motivo)}" for linha, motivo in sorted(falhas.items())]
        log_aviso(f"{len(falhas)} linha(s) com erro em '{nome}' (dá para refazer só elas no botão 🔁):")
        for causa in causas:
            log_aviso(f"    {causa}")
        self.botao_refazer_erros.config(
            state="normal", text=f"🔁  Refazer as {len(falhas)} linha(s) com erro ({nome})",
        )
        if refazendo:
            mostradas = "\n\n".join(causas[:12])
            resto = f"\n\n... e mais {len(causas) - 12} (veja as mensagens do painel)." if len(causas) > 12 else ""
            messagebox.showwarning(
                NOME_APP,
                f"Refazendo '{nome}', {len(falhas)} linha(s) deram erro de novo. "
                f"O que deu certo já está na planilha. Causa de cada uma:\n\n{mostradas}{resto}",
            )

    def _executar_automacao(self, numero: int, linhas_alvo=None):
        nome, funcao = PROGRAMAS[numero]
        if self.dados is None or self.worksheet is None:
            messagebox.showinfo(NOME_APP, "Conecte a planilha e leia os dados primeiro.")
            return
        if self.automacao_em_andamento:
            messagebox.showinfo(NOME_APP, "Espere a automação que já está rodando terminar.")
            return
        if numero == 11:
            # PP Ordem Cronológica: sem motivo, texto e data não adianta começar.
            erros_ordem_cron = ordem_cron.validar_parametros(self.config)
            if erros_ordem_cron:
                messagebox.showwarning(
                    NOME_APP,
                    "Antes de usar a PP Ordem Cronológica, ajuste:\n\n"
                    + "\n".join(f"- {erro}" for erro in erros_ordem_cron),
                )
                return

        if numero == 12:
            # Cancelar NL: o motivo precisa ser um código válido.
            erros_cancelar_nl = cancelar_nl_cfg.validar_parametros(self.config)
            if erros_cancelar_nl:
                messagebox.showwarning(
                    NOME_APP,
                    "Antes de usar o Cancelar NL, ajuste:\n\n"
                    + "\n".join(f"- {erro}" for erro in erros_cancelar_nl),
                )
                return

        simulacao = self.var_simulacao.get()
        if simulacao:
            pergunta = (
                f"🧪 SIMULAR a automação '{nome}' agora?\n\n"
                "Ela vai preencher e conferir tudo no SIGEF de verdade, mas vai PARAR ANTES de "
                "confirmar - nada será gerado.\n\nNa planilha, no lugar do número, vai aparecer "
                "\"SIMULADO ✓\" (daria certo) ou \"SIMULADO ✗\" com o motivo."
            )
        else:
            pergunta = (
                f"Executar a automação '{nome}' agora?\n\nIsso vai interagir com o navegador e "
                "com a planilha em tempo real, "
                + ("CANCELANDO as NL da planilha DE VERDADE no SIGEF." if numero == 12
                   else "APAGANDO as CE da planilha DE VERDADE no SIGEF." if numero == 13
                   else "gerando documentos DE VERDADE no SIGEF.")
            )
        if linhas_alvo:
            lista = ", ".join(str(l) for l in sorted(linhas_alvo)[:15]) + (" ..." if len(linhas_alvo) > 15 else "")
            pergunta = (f"🔁 Refazer só as {len(linhas_alvo)} linha(s) que deram erro "
                        f"(linhas {lista}). As outras linhas nem abrem o SIGEF.\n\n" + pergunta)
        campos, textos = conferencia.dados_da_automacao(numero, self.config)
        if not self._conferir_antes_de_rodar(
            nome, campos, textos, aviso=pergunta, simulacao=simulacao,
            contexto=conferencia.resumo_planilha(self.config, len(self.dados or []), linhas_alvo),
        ):
            log_info(f"Automação '{nome}' não iniciada: você escolheu corrigir.")
            if campos or textos:
                self._mostrar_pagina("parametros")
            return

        execucao.iniciar_execucao(simulacao=simulacao, linhas_alvo=linhas_alvo)
        self.botao_refazer_erros.config(state="disabled")
        self._nome_automacao_atual = nome
        self.automacao_em_andamento = True
        self._atualizar_botoes_manual()
        self._atualizar_status_lateral()
        self._definir_botoes_automacao(False)
        self.botao_conectar.config(state="disabled")
        log_info(f"Iniciando {'SIMULAÇÃO da ' if simulacao else ''}automação: {nome}...")
        self._iniciar_progresso_automacao(nome)
        self.botao_parar_automacao.config(state="normal", text="⏹  Parar depois da linha atual")

        def rodar():
            sucesso = False
            processados = 0
            detalhe = None
            inicio = datetime.now()
            atualizada = False
            try:
                # A planilha é relida A CADA automação: assim a etapa seguinte já
                # enxerga o que a anterior acabou de gravar (CE, NL, PP...), sem
                # precisar clicar em "Conectar planilha" de novo. Se a conexão
                # caiu ou a planilha escolhida mudou, reconecta sozinho.
                worksheet_atual, dados_atuais = recarregar_dados(self.worksheet, self.config)
                if worksheet_atual is None or not dados_atuais:
                    log_erro(
                        "Não consegui atualizar os dados da planilha, por isso a automação NÃO foi "
                        "executada (para não usar dados antigos). Confira se o Excel está aberto, sem "
                        "nenhuma célula em edição, e clique em \"Conectar planilha\"."
                    )
                    return
                self.worksheet, self.dados = worksheet_atual, dados_atuais
                atualizada = True
                log_info(
                    f"Planilha atualizada: {len(dados_atuais)} linha(s) lida(s), a partir da linha "
                    f"{self.config.get('linha_inicial', 2)}."
                )
                resultado = funcao(self.dados, self.config, self.worksheet)
                # A maioria das automações devolve só a quantidade
                # processada (int); "Gerar OB" devolve uma tupla
                # (itens confirmados, nº de OB's geradas), já que 1 OB
                # agrupa várias linhas da planilha - ver amigo/automacoes/ob.py.
                if isinstance(resultado, tuple):
                    processados, total_obs = resultado
                    detalhe = f"{total_obs} OB(s) gerada(s)"
                else:
                    processados = resultado or 0
                log_sucesso(f"Automação '{nome}' finalizada.")
                sucesso = True
            except Exception:
                log_erro(f"Erro inesperado durante a automação '{nome}':")
                for linha in traceback.format_exc().splitlines():
                    log_erro(linha)
            finally:
                fim = datetime.now()
                parou = execucao.parada_pedida()
                falhas = execucao.falhas()
                execucao.finalizar_execucao()
                # O registro do histórico NUNCA pode derrubar a automação
                # que acabou de rodar (ela já terminou nesse ponto, mas o
                # padrão do resto do sistema é sempre blindar contra
                # imprevisto de E/S - disco cheio, permissão etc.).
                # Simulação não gera nada, então não entra no Relatório nem
                # nas Estatísticas (senão distorceria o tempo economizado).
                if simulacao:
                    log_info("Simulação não entra no Relatório nem nas Estatísticas.")
                elif not atualizada:
                    pass  # a automação nem começou (planilha sem dados): nada a registrar
                else:
                    try:
                        registrar_execucao(
                            programa=nome, inicio=inicio, fim=fim,
                            processados=processados, total_linhas=len(self.dados or []),
                            sucesso=sucesso, detalhe=detalhe,
                        )
                    except Exception:
                        log_erro("Não foi possível salvar esta execução no histórico do Relatório.")

                def reabilitar():
                    self.automacao_em_andamento = False
                    self._atualizar_botoes_manual()
                    self._atualizar_status_lateral()
                    if self.dados is not None:
                        _configurar(
                            self.rotulo_status_planilha,
                            text=f"✅  Planilha conectada: {len(self.dados)} linha(s) lida(s), a partir da "
                                 f"linha {self.config.get('linha_inicial', 2)}. Ela é relida sozinha antes "
                                 f"de cada etapa.",
                            style="Sucesso.TLabel",
                        )
                    self._definir_botoes_automacao(True)
                    self.botao_conectar.config(state="normal")
                    self._parar_progresso_automacao(sucesso, parou=parou, simulacao=simulacao)
                    self._mostrar_falhas(numero, nome, falhas, refazendo=bool(linhas_alvo))
                    self._atualizar_relatorio()
                    self._atualizar_estatisticas()
                self.root.after(0, reabilitar)

        threading.Thread(target=rodar, daemon=True).start()

    def _conferir_antes_de_rodar(self, titulo, campos, textos, aviso="", contexto="",
                                 simulacao=False, avisos_extras=None) -> bool:
        """Conferência obrigatória antes de QUALQUER automação (2 etapas:
        dados corretos? -> continuar?). Ver `DialogoConfirmacao`."""
        return DialogoConfirmacao(
            self.root, titulo, campos, textos, aviso=aviso, contexto=contexto,
            simulacao=simulacao, avisos_extras=avisos_extras,
        ).mostrar()

    # ------------------------------------------------------------------
    # ABA: LANÇAMENTO MANUAL (sem planilha)
    #
    # Alternativa à planilha: o usuário digita os dados de cada pessoa e
    # o programa faz CE -> NL -> PP -> OB, uma pessoa de cada vez (a CE
    # gerada vai para a NL, a NL para a PP e a PP para a OB). Toda a lógica
    # está em `amigo.lancamento_manual`, que roda as MESMAS automações da
    # planilha usando uma "planilha" só em memória - nada é gravado no
    # Excel, em arquivo ou no histórico. Esta aba não usa nem altera
    # `self.dados`/`self.worksheet` (os da planilha conectada).
    # ------------------------------------------------------------------
    def _montar_campo(self, pai, linha: int, coluna: int, titulo: str, dica: str, var, largura: int = 22):
        """
        1 campo de formulário no padrão de todas as telas: rótulo EM CIMA,
        caixa de digitar no meio e, embaixo, o texto de ajuda (exemplo, ou
        a conferência do que foi digitado). Devolve (caixa, texto_de_ajuda).
        """
        bloco = ttk.Frame(pai)
        bloco.grid(row=linha, column=coluna, sticky="nwe", padx=(0 if coluna == 0 else 28, 0), pady=8)
        # Colunas do formulário dividem a largura por igual: caixas mais
        # largas e alinhadas, sem sobra vazia à direita.
        pai.columnconfigure(coluna, weight=1, uniform="campos")
        ttk.Label(bloco, text=titulo, style="Campo.TLabel").pack(anchor="w")
        entrada = ttk.Entry(bloco, textvariable=var, width=largura)
        entrada.pack(fill="x", pady=(6, 4))
        retorno = _texto_ajuda_campo(bloco, "")
        retorno.config(wraplength=300)
        retorno.pack(anchor="w")
        _mostrar_retorno_campo(retorno, "dica", dica)
        return entrada, retorno

    def _montar_observacoes(self, pai, valores_salvos: dict, obter_mes_processo) -> dict:
        """
        Bloco "Textos de observação" (CE e OB), usado nos Parâmetros e no
        modo Sem planilha: para cada texto, a pessoa escolhe entre o texto
        padrão (o de sempre) e um texto próprio, e vê embaixo exatamente
        como ele vai ficar no SIGEF. `obter_mes_processo()` devolve
        (mês referência, processo) digitados na mesma tela, para a prévia.
        """
        controles = {}
        ttk.Label(
            pai,
            text="Escreva {mes} onde deve ir o mês referência e {processo} onde deve ir o número "
                 "do processo - o programa troca sozinho, todo mês.",
            style="Dica.TLabel", wraplength=900, justify="left",
        ).pack(anchor="w", pady=(0, 8))

        for tipo in TIPOS_OBSERVACAO:
            bloco = ttk.Frame(pai)
            bloco.pack(fill="x", pady=(8, 6))
            ttk.Label(bloco, text=f"📝  {NOMES_OBSERVACAO[tipo]}", style="Campo.TLabel").pack(anchor="w")
            personalizado = str(valores_salvos.get(CHAVES_CONFIG_OBSERVACAO[tipo]) or "").strip()
            modo = tk.StringVar(value="proprio" if personalizado else "padrao")
            texto = tk.StringVar(value=personalizado or TEXTO_PADRAO_OBSERVACAO[tipo])

            opcoes = ttk.Frame(bloco)
            opcoes.pack(anchor="w", pady=(4, 2))
            entrada = ttk.Entry(bloco, textvariable=texto)
            previa = _texto_ajuda_campo(bloco, "")
            previa.config(wraplength=900)

            def atualizar(*_args, tipo=tipo):
                self._atualizar_observacao(controles[tipo], tipo, obter_mes_processo)

            ttk.Radiobutton(opcoes, text="Usar o texto padrão (recomendado)", value="padrao",
                            variable=modo, command=atualizar).pack(side="left")
            ttk.Radiobutton(opcoes, text="Escrever um texto próprio", value="proprio",
                            variable=modo, command=atualizar).pack(side="left", padx=(28, 0))
            entrada.pack(fill="x", pady=(6, 4))
            previa.pack(anchor="w")
            texto.trace_add("write", atualizar)
            controles[tipo] = {"modo": modo, "texto": texto, "entrada": entrada, "previa": previa}
            atualizar()
        return controles

    def _atualizar_observacao(self, controle: dict, tipo: str, obter_mes_processo) -> None:
        """Liga/desliga a caixa de texto e mostra a prévia (✅/⚠/❗)."""
        padrao = controle["modo"].get() == "padrao"
        if padrao:
            if controle["texto"].get() != TEXTO_PADRAO_OBSERVACAO[tipo]:
                controle["texto"].set(TEXTO_PADRAO_OBSERVACAO[tipo])  # (dispara de novo esta função)
                return
            controle["entrada"].config(state="disabled")
        else:
            controle["entrada"].config(state="normal")
        modelo = controle["texto"].get().strip()
        if not modelo:
            _mostrar_retorno_campo(controle["previa"], "erro", "Escreva o texto, ou marque \"Usar o texto padrão\".")
            return
        mes, processo = obter_mes_processo()
        final = aplicar_marcacoes(modelo, mes or "{mes}", processo or "{processo}")
        if len(final) > LIMITE_AVISO_CARACTERES:
            _mostrar_retorno_campo(
                controle["previa"], "aviso",
                f"Texto longo ({len(final)} letras) - o SIGEF pode cortar. Vai ficar assim: {final}",
            )
        else:
            _mostrar_retorno_campo(controle["previa"], "ok", f"Vai ficar assim no SIGEF: {final}")

    @staticmethod
    def _valores_observacoes(controles: dict):
        """Devolve ({chave_config: texto}, [erros]). Texto padrão = ""
        (vazio), que é como a configuração guarda "usar o padrão"."""
        valores, erros = {}, []
        for tipo, controle in controles.items():
            chave = CHAVES_CONFIG_OBSERVACAO[tipo]
            if controle["modo"].get() == "padrao":
                valores[chave] = ""
                continue
            texto = controle["texto"].get().strip()
            if not texto:
                erros.append(f"- {NOMES_OBSERVACAO[tipo]}: escreva o texto ou marque \"Usar o texto padrão\".")
            valores[chave] = "" if texto == TEXTO_PADRAO_OBSERVACAO[tipo] else texto
        return valores, erros

    def _montar_aba_manual(self):
        conteudo = _criar_area_rolavel(self.aba_manual)

        topo = _criar_cabecalho_aba(
            conteudo,
            "✍  Lançar sem planilha",
            "Siga os passos de ① a ⑤. O programa faz sozinho CE → NL → PP → OB para cada pessoa, "
            "sem usar nem mexer na planilha do Excel.",
            passos=[
                "Preencha os parâmetros deste lançamento (data, processo e mês). Eles valem só "
                "para esta aba.",
                "Deixe o navegador do SIGEF aberto e com o login feito.",
                "Digite os dados das pessoas na tabela (ou copie do Excel e cole com Ctrl+V) e "
                "clique em \"➕ Adicionar à lista\".",
                "Clique em \"▶ Começar lançamentos\". O programa faz uma pessoa de cada vez: "
                "CE, depois NL, depois PP e por último OB.",
                "Os números aparecem em \"Resultados\". Eles NÃO ficam salvos: clique em "
                "\"📋 Copiar resultados\" ou anote antes de fechar o programa.",
            ],
            ajuda_aberta=False,
        )
        botao_letras = ttk.Button(
            topo, text="🔎  Letras pequenas? Aumente aqui", style="Link.TButton",
            command=lambda: self._ir_para_pagina("acessibilidade"),
        )
        botao_letras.pack(anchor="w", pady=(8, 0))
        Dica(botao_letras, "Abre a tela ♿ Acessibilidade, onde dá para aumentar o tamanho das letras "
                           "e ligar o alto contraste em todo o programa.")

        self._montar_trilha_manual(conteudo)

        # ---- ① Parâmetros próprios deste lançamento ----
        # Os mesmos 3 campos da aba "Parâmetros", no mesmo formato - mas
        # guardados à parte (config.json, chave
        # `CHAVE_CONFIG_PARAMETROS_MANUAL`), sem tocar nos da planilha.
        frame_parametros = Cartao(conteudo, text="①  Preparar o lançamento", padding=14)
        frame_parametros.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_parametros,
            text="Valem para todas as pessoas da lista e ficam guardados para a próxima vez. "
                 "São separados dos da tela ⚙ Parâmetros.",
            style="Dica.TLabel", wraplength=980, justify="left",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))

        salvos = parametros_manuais_salvos(self.config)
        for indice, (chave, titulo, dica) in enumerate(CAMPOS_PARAMETROS_MANUAL):
            var = tk.StringVar(value=salvos.get(chave, ""))
            entrada, retorno = self._montar_campo(
                frame_parametros, 1, indice, titulo, dica, var, largura=26 if chave == "processo" else 18,
            )
            var.trace_add("write", lambda *_args: self._conferir_parametros_manual())
            self.vars_parametros_manual[chave] = var
            self.entradas_parametros_manual[chave] = entrada
            self.retornos_parametros_manual[chave] = (retorno, dica)

        # Qual PP fazer: normal ou Ordem Cronológica (2 cartões grandes).
        area_pp = ttk.Frame(frame_parametros)
        area_pp.grid(row=2, column=0, columnspan=3, sticky="we", pady=(16, 0))
        ttk.Label(area_pp, text="🧾  Qual PP o programa vai fazer?", style="Campo.TLabel").pack(anchor="w")
        opcoes_pp = ttk.Frame(area_pp)
        opcoes_pp.pack(fill="x", pady=(8, 6))
        self.var_pp_ordem_manual = tk.StringVar(value=salvos.get(CHAVE_PP_ORDEM_CRONOLOGICA_MANUAL, ""))
        self.botoes_pp_manual = {}
        for coluna, (valor, _nome, _explica) in enumerate(OPCOES_PP_MANUAL):
            botao_pp = ttk.Button(opcoes_pp, command=lambda v=valor: self._escolher_pp_manual(v))
            botao_pp.grid(row=0, column=coluna, sticky="nsew", padx=(0 if coluna == 0 else 12, 0))
            opcoes_pp.columnconfigure(coluna, weight=1, uniform="pp")
            self.botoes_pp_manual[valor] = botao_pp
        self.rotulo_pp_manual = _texto_ajuda_campo(area_pp, "")
        self.rotulo_pp_manual.config(wraplength=980)
        self.rotulo_pp_manual.pack(anchor="w")
        self.botao_ajustar_oc_manual = ttk.Button(
            area_pp, text="⚙  Ajustar motivo, natureza e justificativa (tela Parâmetros)",
            style="Link.TButton", command=lambda: self._ir_para_pagina("parametros"),
        )
        self._escolher_pp_manual(self.var_pp_ordem_manual.get())

        # Qual OB fazer: em lote ou unitária (mesmo formato da escolha da PP).
        area_ob = ttk.Frame(frame_parametros)
        area_ob.grid(row=3, column=0, columnspan=3, sticky="we", pady=(16, 0))
        ttk.Label(area_ob, text="🏦  Qual Ordem Bancária o programa vai fazer?", style="Campo.TLabel").pack(anchor="w")
        opcoes_ob = ttk.Frame(area_ob)
        opcoes_ob.pack(fill="x", pady=(8, 6))
        self.var_ob_unitaria_manual = tk.StringVar(value=salvos.get(CHAVE_OB_UNITARIA_MANUAL, ""))
        self.botoes_ob_manual = {}
        for coluna, (valor, _nome, _explica) in enumerate(OPCOES_OB_MANUAL):
            botao_ob = ttk.Button(opcoes_ob, command=lambda v=valor: self._escolher_ob_manual(v))
            botao_ob.grid(row=0, column=coluna, sticky="nsew", padx=(0 if coluna == 0 else 12, 0))
            opcoes_ob.columnconfigure(coluna, weight=1, uniform="ob")
            self.botoes_ob_manual[valor] = botao_ob
        self._escolher_ob_manual(self.var_ob_unitaria_manual.get())

        # Textos de observação (padrão ou próprio) - só deste lançamento.
        area_observacoes = ttk.Frame(frame_parametros)
        area_observacoes.grid(row=4, column=0, columnspan=3, sticky="we", pady=(12, 0))
        observacoes_recolhidas = _secao_recolhivel(
            area_observacoes, "📝  Textos de observação da CE e da OB (opcional - já vem o texto padrão)",
            pady=(0, 0),
        )
        self.observacoes_manual = self._montar_observacoes(
            observacoes_recolhidas, salvos,
            lambda: (self.vars_parametros_manual["mes_referencia"].get().strip(),
                     self.vars_parametros_manual["processo"].get().strip()),
        )

        botoes_parametros = ttk.Frame(frame_parametros)
        botoes_parametros.grid(row=5, column=0, columnspan=3, sticky="w", pady=(10, 0))
        botao_salvar = ttk.Button(
            botoes_parametros, text="💾  Salvar parâmetros", command=self._salvar_parametros_manual,
        )
        botao_salvar.pack(side="left")
        Dica(botao_salvar, "Guarda a data, o processo e o mês neste computador, para já aparecerem "
                           "preenchidos da próxima vez. (Ao começar os lançamentos eles também são guardados.)")
        botao_copiar = ttk.Button(
            botoes_parametros, text="📥  Usar os mesmos da tela Parâmetros",
            command=self._copiar_parametros_da_planilha_manual,
        )
        botao_copiar.pack(side="left", padx=(10, 0))
        Dica(botao_copiar, "Preenche estes 3 campos com os mesmos valores que estão na tela ⚙ Parâmetros "
                           "(os da planilha). Útil quando são iguais.")
        self._conferir_parametros_manual()

        # ---- ② Tabela: dados das pessoas (digitar ou colar do Excel) ----
        frame_formulario = Cartao(conteudo, text="②  Dados das pessoas", padding=14)
        frame_formulario.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_formulario,
            text="Funciona como uma planilha: clique numa célula e digite (Tab passa para a próxima, "
                 "Enter desce). Para trazer do Excel, selecione as células lá, copie (Ctrl+C), clique "
                 "aqui na célula onde começa e cole (Ctrl+V). Se você copiar junto a linha de títulos "
                 "(CPF, Empenho, Valor, Banco, Agência, Conta), cada coluna vai para o lugar certo "
                 "sozinha. A coluna Conferência mostra ✅ ou ❗ o que corrigir em cada linha.\n"
                 "Exemplos: CPF 529.982.247-25 (ou só números) • Empenho 2026NE001234 ou 1234 • "
                 "Valor 1400 = R$ 1.400,00 • Banco 1 • Agência 1178-9 • Conta 74.508-1",
            style="Dica.TLabel", wraplength=980, justify="left",
        ).pack(anchor="w", pady=(0, 8))
        self.tabela_entrada_manual = TabelaEditavel(
            frame_formulario, [(campo, titulo, px(largura)) for campo, titulo, largura in COLUNAS_TABELA_MANUAL],
            self._conferir_linha_manual, cor_grade="#3a4656", cor_celula=COR_AMARELO,
        )
        self.tabela_entrada_manual.pack(fill="x")
        self.tabela_entrada_manual.arvore.tag_configure("ok", foreground=COR_VERDE)
        self.tabela_entrada_manual.arvore.tag_configure("erro", foreground=COR_VERMELHO)

        botoes_formulario = ttk.Frame(frame_formulario)
        botoes_formulario.pack(fill="x", pady=(12, 0))
        botao_adicionar = ttk.Button(
            botoes_formulario, text="➕  Adicionar à lista", style="Principal.TButton",
            command=self._adicionar_item_manual,
        )
        botao_adicionar.pack(side="left")
        Dica(botao_adicionar, "Confere todas as linhas da tabela: as ✅ vão para a lista abaixo e as ❗ "
                              "ficam aqui para corrigir. Nada é lançado no SIGEF ainda - isso só "
                              "acontece em \"▶ Começar lançamentos\".")
        botao_abrir_xlsx = ttk.Button(
            botoes_formulario, text="📂  Abrir arquivo .xlsx", command=self._importar_xlsx_manual,
        )
        botao_abrir_xlsx.pack(side="left", padx=(10, 0))
        Dica(botao_abrir_xlsx, "Traz as linhas da 1ª aba de um arquivo do Excel. Com a linha de títulos "
                               "(CPF, Empenho, Valor...), as colunas vão para o lugar certo sozinhas.")
        botao_tirar_linhas = ttk.Button(
            botoes_formulario, text="🗑  Apagar linhas marcadas", command=self._apagar_linhas_tabela_manual,
        )
        botao_tirar_linhas.pack(side="left", padx=(10, 0))
        Dica(botao_tirar_linhas, "Apaga da tabela as linhas marcadas (Ctrl ou Shift + clique marca várias).")
        ttk.Button(
            botoes_formulario, text="🧹  Limpar tabela", command=self._limpar_formulario_manual,
        ).pack(side="left", padx=(10, 0))

        # ---- ③ Lista de pessoas para lançar ----
        frame_lista = Cartao(conteudo, text="③  Lista pronta para lançar", padding=14)
        frame_lista.pack(fill="x", pady=(0, 22))
        self.rotulo_lista_manual = ttk.Label(frame_lista, text="", style="Dica.TLabel")
        self.rotulo_lista_manual.pack(anchor="w", pady=(0, 8))

        self.tabela_pendentes_manual = self._criar_tabela_manual(frame_lista, [
            ("numero", "Nº", 45), ("cpf", "CPF", 150), ("ne", "Nota de Empenho", 195),
            ("banco", "Banco", 80), ("agencia", "Agência", 100), ("conta", "Conta", 120),
            ("valor", "Valor", 140), ("observacao", "Observação", 240),
        ])

        botoes_lista = ttk.Frame(frame_lista)
        botoes_lista.pack(fill="x", pady=(10, 0))
        self.botao_corrigir_manual = ttk.Button(
            botoes_lista, text="✏  Corrigir", command=self._corrigir_item_manual,
        )
        self.botao_corrigir_manual.pack(side="left")
        Dica(self.botao_corrigir_manual, "Clique primeiro na pessoa da tabela. Os dados dela voltam para os "
                                         "campos acima para você corrigir e adicionar de novo.")
        self.botao_remover_manual = ttk.Button(
            botoes_lista, text="🗑  Tirar da lista", command=self._remover_item_manual,
        )
        self.botao_remover_manual.pack(side="left", padx=(10, 0))
        Dica(self.botao_remover_manual, "Clique primeiro na pessoa da tabela. Ela sai da lista e não é lançada.")
        self.botao_esvaziar_manual = ttk.Button(
            botoes_lista, text="🧺  Esvaziar a lista", command=self._esvaziar_lista_manual,
        )
        self.botao_esvaziar_manual.pack(side="left", padx=(10, 0))
        Dica(self.botao_esvaziar_manual, "Tira TODAS as pessoas da lista (pede confirmação antes).")

        # ---- ④ Execução ----
        frame_execucao = Cartao(conteudo, text="④  Lançar no SIGEF", padding=14)
        frame_execucao.pack(fill="x", pady=(0, 22))
        botoes_execucao = ttk.Frame(frame_execucao)
        botoes_execucao.pack(fill="x", pady=(0, 10))
        self.botao_comecar_manual = ttk.Button(
            botoes_execucao, text="▶  Começar lançamentos", style="Principal.TButton",
            command=self._comecar_lancamentos_manual,
        )
        self.botao_comecar_manual.pack(side="left")
        Dica(self.botao_comecar_manual, "Lança DE VERDADE no SIGEF todas as pessoas da lista, uma de cada vez "
                                        "(CE → NL → PP → OB). Antes de começar, o programa mostra um resumo e "
                                        "pede confirmação.")
        self.botao_parar_manual = ttk.Button(
            botoes_execucao, text="⏸  Parar depois da pessoa atual", state="disabled",
            command=self._pedir_parada_manual,
        )
        self.botao_parar_manual.pack(side="left", padx=(10, 0))
        Dica(self.botao_parar_manual, "A pessoa que está sendo feita agora termina normalmente. As que ainda "
                                      "não começaram voltam para a lista.")
        self.rotulo_andamento_manual = ttk.Label(
            frame_execucao, text="💤  Nenhum lançamento rodando agora.", style="Instrucao.TLabel",
            wraplength=980, justify="left",
        )
        self.rotulo_andamento_manual.pack(anchor="w", pady=(0, 8))
        self.barra_manual = ttk.Progressbar(frame_execucao, mode="determinate")
        self.barra_manual.pack(fill="x")

        # ---- ⑤ Resultados ----
        frame_resultados = Cartao(conteudo, text="⑤  Resultados", padding=14)
        frame_resultados.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_resultados,
            text="⚠  Estes números NÃO ficam salvos - copie ou anote antes de fechar o programa.   "
                 "Clique numa linha para ver os detalhes.",
            style="DicaAviso.TLabel", wraplength=980, justify="left",
        ).pack(anchor="w", pady=(0, 8))
        self.tabela_resultados_manual = self._criar_tabela_manual(frame_resultados, [
            ("numero", "Nº", 50), ("cpf", "CPF", 150), ("valor", "Valor", 130),
            ("ce", "CE", 140), ("nl", "NL", 140), ("pp", "PP", 140), ("ob", "OB", 140),
            ("situacao", "Situação", 170),
        ])
        self.tabela_resultados_manual.bind(
            "<<TreeviewSelect>>", lambda _evento: self._mostrar_detalhe_resultado_manual()
        )
        self.rotulo_detalhe_manual = ttk.Label(
            frame_resultados, text="", style="Instrucao.TLabel", wraplength=980, justify="left",
        )
        self.rotulo_detalhe_manual.pack(anchor="w", pady=(8, 0))

        botoes_resultados = ttk.Frame(frame_resultados)
        botoes_resultados.pack(fill="x", pady=(10, 0))
        self.botao_copiar_manual = ttk.Button(
            botoes_resultados, text="📋  Copiar resultados", style="Principal.TButton",
            command=self._copiar_resultados_manual,
        )
        self.botao_copiar_manual.pack(side="left")
        Dica(self.botao_copiar_manual, "Copia a tabela inteira. Depois é só colar (Ctrl + V) no Excel, no "
                                       "Word ou no bloco de notas.")
        self.botao_repetir_manual = ttk.Button(
            botoes_resultados, text="🔁  Tentar de novo as que pararam",
            command=self._repetir_itens_parados_manual,
        )
        self.botao_repetir_manual.pack(side="left", padx=(10, 0))
        Dica(self.botao_repetir_manual, "As pessoas com ❗ voltam para a lista e continuam da etapa em que "
                                        "pararam - o que já deu certo não é feito de novo (nada em dobro no SIGEF).")
        self.botao_limpar_resultados_manual = ttk.Button(
            botoes_resultados, text="🧽  Apagar da tela",
            command=self._limpar_resultados_manual,
        )
        self.botao_limpar_resultados_manual.pack(side="left", padx=(10, 0))
        Dica(self.botao_limpar_resultados_manual, "Tira os resultados da tela. Como eles não ficam salvos, "
                                                  "copie antes!")

        # ---- ⑥ e ⑦: ferramentas de vez em quando, recolhidas ----
        ferramentas = _secao_recolhivel(
            conteudo, "🧰  Outras ferramentas: cancelar uma NL ou apagar uma CE que já existe no SIGEF",
        )

        # ---- ⑥ Cancelar uma NL ----
        frame_cancelar = Cartao(ferramentas, text="⑥  Cancelar uma NL", padding=14)
        frame_cancelar.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_cancelar,
            text="Cancela UMA NL que já existe no SIGEF (não faz parte do CE → NL → PP → OB). "
                 "O programa só cancela se a NL e o valor líquido no SIGEF forem iguais aos que você "
                 "digitar aqui. O Mês referência e o Processo usados na observação são os do quadro ① "
                 "desta tela.",
            style="Dica.TLabel", wraplength=980, justify="left",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
        for indice, (campo, titulo, dica) in enumerate(CAMPOS_TELA_CANCELAMENTO):
            var = tk.StringVar()
            entrada, retorno = self._montar_campo(frame_cancelar, 1, indice, titulo, dica, var)
            var.trace_add("write", lambda *_args, c=campo: self._conferir_campo_cancelamento(c))
            self.vars_cancelamento[campo] = var
            self.entradas_cancelamento[campo] = entrada
            self.retornos_cancelamento[campo] = (retorno, dica)

        area_motivo = ttk.Frame(frame_cancelar)
        area_motivo.grid(row=2, column=0, columnspan=3, sticky="we", pady=(12, 0))
        self.bloco_cancelar_nl_manual = self._montar_bloco_cancelar_nl(
            area_motivo,
            self.config.get(cancelar_nl_cfg.CHAVE_MOTIVO),
            self.config.get(cancelar_nl_cfg.CHAVE_OBSERVACAO),
            lambda: self._conferir_bloco_cancelamento_manual(),
        )
        self._conferir_bloco_cancelamento_manual()

        botoes_cancelar = ttk.Frame(frame_cancelar)
        botoes_cancelar.grid(row=3, column=0, columnspan=3, sticky="w", pady=(12, 0))
        self.botao_cancelar_manual = ttk.Button(
            botoes_cancelar, text="🚫  Cancelar esta NL", style="Principal.TButton",
            command=self._cancelar_nl_manual,
        )
        self.botao_cancelar_manual.pack(side="left")
        Dica(self.botao_cancelar_manual, "Cancela DE VERDADE a NL no SIGEF (com o modo simulação ligado, só "
                                         "confere e para antes de cancelar).")
        self.botao_usar_pessoa_cancelamento = ttk.Button(
            botoes_cancelar, text="📥  Usar a pessoa selecionada em Resultados",
            command=self._usar_pessoa_no_cancelamento,
        )
        self.botao_usar_pessoa_cancelamento.pack(side="left", padx=(10, 0))
        Dica(self.botao_usar_pessoa_cancelamento, "Clique antes numa pessoa da tabela ⑤ Resultados: a CE, a NL "
                                                  "e o valor dela são copiados para os campos acima.")
        ttk.Button(
            botoes_cancelar, text="🧹  Limpar campos", command=self._limpar_formulario_cancelamento,
        ).pack(side="left", padx=(10, 0))

        self.rotulo_andamento_cancelamento = ttk.Label(
            frame_cancelar, text="", style="Instrucao.TLabel", wraplength=980, justify="left",
        )
        self.rotulo_andamento_cancelamento.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))
        quadro_tabela = ttk.Frame(frame_cancelar)
        quadro_tabela.grid(row=5, column=0, columnspan=3, sticky="we", pady=(8, 0))
        self.tabela_cancelamentos_manual = self._criar_tabela_manual(quadro_tabela, [
            ("numero", "Nº", 50), ("ce", "CE", 150), ("nl", "NL", 150), ("valor", "Valor", 130),
            ("situacao", "Situação", 330),
        ])

        # ---- ⑦ Apagar uma CE ----
        frame_apagar_ce = Cartao(ferramentas, text="⑦  Apagar uma CE", padding=14)
        frame_apagar_ce.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_apagar_ce,
            text="Apaga UMA CE que já existe no SIGEF (cancela o saldo da despesa certificada). Se o SIGEF não achar a CE ou "
                 "recusar, nada é apagado e o motivo aparece aqui.",
            style="Dica.TLabel", wraplength=980, justify="left",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
        var_ce_apagar = tk.StringVar()
        entrada_ce, retorno_ce = self._montar_campo(
            frame_apagar_ce, 1, 0, "📄  CE a apagar", "Ex: 2026CE000111 - ou só o número: 111", var_ce_apagar,
        )
        var_ce_apagar.trace_add("write", lambda *_args: self._conferir_campo_apagar_ce())
        self.vars_apagar_ce["ce"] = var_ce_apagar
        self.entradas_apagar_ce["ce"] = entrada_ce
        self.retornos_apagar_ce["ce"] = (retorno_ce, "Ex: 2026CE000111 - ou só o número: 111")

        botoes_apagar_ce = ttk.Frame(frame_apagar_ce)
        botoes_apagar_ce.grid(row=2, column=0, columnspan=3, sticky="w", pady=(12, 0))
        self.botao_apagar_ce_manual = ttk.Button(
            botoes_apagar_ce, text="🗑  Apagar esta CE", style="Principal.TButton",
            command=self._apagar_ce_manual,
        )
        self.botao_apagar_ce_manual.pack(side="left")
        Dica(self.botao_apagar_ce_manual, "Apaga DE VERDADE a CE no SIGEF (com o modo simulação ligado, só "
                                          "confere e para antes de confirmar).")
        self.botao_usar_pessoa_apagar_ce = ttk.Button(
            botoes_apagar_ce, text="📥  Usar a pessoa selecionada em Resultados",
            command=self._usar_pessoa_no_apagar_ce,
        )
        self.botao_usar_pessoa_apagar_ce.pack(side="left", padx=(10, 0))
        Dica(self.botao_usar_pessoa_apagar_ce, "Clique antes numa pessoa da tabela ⑤ Resultados: a CE dela "
                                               "é copiada para o campo acima.")
        ttk.Button(
            botoes_apagar_ce, text="🧹  Limpar campo", command=self._limpar_formulario_apagar_ce,
        ).pack(side="left", padx=(10, 0))

        self.rotulo_andamento_apagar_ce = ttk.Label(
            frame_apagar_ce, text="", style="Instrucao.TLabel", wraplength=980, justify="left",
        )
        self.rotulo_andamento_apagar_ce.grid(row=3, column=0, columnspan=3, sticky="w", pady=(10, 0))
        quadro_tabela_ce = ttk.Frame(frame_apagar_ce)
        quadro_tabela_ce.grid(row=4, column=0, columnspan=3, sticky="we", pady=(8, 0))
        self.tabela_apagar_ce_manual = self._criar_tabela_manual(quadro_tabela_ce, [
            ("numero", "Nº", 50), ("ce", "CE", 200), ("situacao", "Situação", 560),
        ])

        # Clicar num passo da trilha leva ao cartão dele (e o teclado vai junto).
        self.cartoes_passos_manual = [
            (frame_parametros, self.entradas_parametros_manual["data"]),
            (frame_formulario, self.tabela_entrada_manual.arvore),
            (frame_lista, self.tabela_pendentes_manual),
            (frame_execucao, self.botao_comecar_manual),
            (frame_resultados, self.tabela_resultados_manual),
        ]
        self._atualizar_lista_manual()

    def _criar_tabela_manual(self, pai, colunas_tabela) -> ttk.Treeview:
        """Tabela (Treeview) com barra de rolagem, no tema escuro. Cores por
        situação: verde (concluído), vermelho (parou), amarelo (andamento)."""
        frame = ttk.Frame(pai)
        frame.pack(fill="x")
        tabela = ttk.Treeview(
            frame, columns=[chave for chave, _t, _l in colunas_tabela],
            show="headings", height=5, selectmode="browse",
        )
        for chave, titulo, largura in colunas_tabela:
            tabela.heading(chave, text=titulo, anchor="w")
            # Colunas curtas (Nº, banco, agência) ficam fixas; as outras
            # dividem o espaço que sobrar.
            fixa = chave in ("numero", "banco", "agencia")
            tabela.column(chave, width=px(largura), minwidth=px(largura if fixa else 60), anchor="w", stretch=not fixa)
        rolagem = ttk.Scrollbar(frame, orient="vertical", command=tabela.yview)
        tabela.configure(yscrollcommand=rolagem.set)
        tabela.pack(side="left", fill="x", expand=True)
        rolagem.pack(side="right", fill="y")
        tabela.tag_configure("concluido", foreground=COR_VERDE)
        tabela.tag_configure("parou", foreground=COR_VERMELHO)
        tabela.tag_configure("andamento", foreground=COR_AMARELO)
        return tabela

    # ---- cancelar uma NL (sem planilha) ----
    def _conferir_campo_cancelamento(self, campo: str):
        """Retorno visual de CE, NL e valor do cancelamento (como nos outros campos)."""
        rotulo, dica = self.retornos_cancelamento[campo]
        texto = self.vars_cancelamento[campo].get()
        if not texto.strip():
            _mostrar_retorno_campo(rotulo, "dica", dica)
            return
        try:
            _valor, exibicao = PADRONIZADORES_CANCELAMENTO[campo](texto)
            _mostrar_retorno_campo(rotulo, "ok", f"Certo: {exibicao}")
        except ValueError as erro:
            _mostrar_retorno_campo(rotulo, "erro", str(erro))

    def _conferir_bloco_cancelamento_manual(self):
        bloco = getattr(self, "bloco_cancelar_nl_manual", None)
        if bloco is None:
            return
        self._conferir_bloco_cancelar_nl(
            bloco,
            self.vars_parametros_manual["mes_referencia"].get(),
            self.vars_parametros_manual["processo"].get(),
        )

    def _limpar_formulario_cancelamento(self):
        for var in self.vars_cancelamento.values():
            var.set("")
        self.entradas_cancelamento["ce"].focus_set()

    def _usar_pessoa_no_cancelamento(self):
        selecao = self.tabela_resultados_manual.selection()
        item = self.itens_manual_resultados.get(int(selecao[0])) if selecao else None
        if item is None:
            messagebox.showinfo(NOME_APP, "Clique primeiro numa pessoa da tabela \"⑤ Resultados\".")
            return
        if not item.get("ce") or not item.get("nl") or execucao.eh_simulado(item["ce"]) or execucao.eh_simulado(item["nl"]):
            messagebox.showinfo(
                NOME_APP, "Esta pessoa ainda não tem uma CE e uma NL de verdade - não há NL para cancelar."
            )
            return
        self.vars_cancelamento["ce"].set(item["ce"])
        self.vars_cancelamento["nl"].set(item["nl"])
        self.vars_cancelamento["valor"].set(item["valor"])

    def _cancelar_nl_manual(self):
        if self.automacao_em_andamento:
            messagebox.showinfo(NOME_APP, "Espere a automação que já está rodando terminar.")
            return
        textos = {campo: var.get() for campo, var in self.vars_cancelamento.items()}
        item, erros = montar_item_cancelamento(textos)
        if erros:
            linhas = [
                f"- {TITULOS_CAMPOS_CANCELAMENTO[campo]}: {erros[campo]}"
                for campo, _t, _d in CAMPOS_TELA_CANCELAMENTO if campo in erros
            ]
            messagebox.showwarning(
                NOME_APP, "Ainda tem campo para corrigir (aparece com ❗ embaixo dele):\n\n" + "\n".join(linhas),
            )
            primeiro = next(campo for campo, _t, _d in CAMPOS_TELA_CANCELAMENTO if campo in erros)
            self.entradas_cancelamento[primeiro].focus_set()
            return
        motivo, observacao, erros_motivo = self._valores_bloco_cancelar_nl(self.bloco_cancelar_nl_manual)
        if erros_motivo:
            messagebox.showwarning(NOME_APP, "Corrija antes de cancelar:\n\n" + "\n".join(erros_motivo))
            return

        simulacao = self.var_simulacao.get()
        if simulacao:
            abertura = (
                "🧪 SIMULAR o cancelamento da NL no SIGEF.\n\nO programa confere a NL e o valor, escolhe "
                "o motivo e preenche a observação, mas PARA ANTES de cancelar - nada é cancelado.\n\n"
            )
        else:
            abertura = "Vai CANCELAR DE VERDADE a NL abaixo no SIGEF (ambiente de produção).\n\n"
        parametros = {
            "mes_referencia": self.vars_parametros_manual["mes_referencia"].get().strip(),
            "processo": self.vars_parametros_manual["processo"].get().strip(),
        }
        config_cancelamento = config_para_cancelamento(self.config, parametros, motivo, observacao)
        campos, textos = conferencia.dados_cancelar_nl_manual(config_cancelamento, item["exibicao"])
        if not self._conferir_antes_de_rodar(
            "Cancelar NL (sem planilha)", campos, textos, simulacao=simulacao,
            aviso=abertura + "O navegador do SIGEF precisa estar aberto e com o login feito. Não mexa "
                             "nele enquanto o programa trabalha.",
        ):
            log_info("Cancelar NL (sem planilha) não iniciado: você escolheu corrigir.")
            return

        self.contador_cancelamento_manual += 1
        numero = self.contador_cancelamento_manual
        item["situacao"] = "andamento"
        self._desenhar_cancelamento_manual(numero, item)

        execucao.iniciar_execucao(simulacao=simulacao)
        self.automacao_em_andamento = True
        self._manual_rodando = True
        self._atualizar_status_lateral()
        self._definir_botoes_automacao(False)
        self._atualizar_botoes_manual()
        _configurar(
            self.rotulo_andamento_cancelamento,
            text=f"⏳  Cancelando a NL {item['exibicao']['nl']}... Aguarde e não mexa no navegador.",
            style="Subtitulo.TLabel",
        )
        threading.Thread(
            target=self._rodar_cancelamento_manual, args=(numero, item, config_cancelamento), daemon=True
        ).start()

    def _rodar_cancelamento_manual(self, numero, item, config):
        try:
            executar_cancelamento(item, numero, config)
        except Exception as erro:  # rede de segurança: nunca deixa a tela travada
            item.update({"situacao": "parou", "motivo": f"Erro inesperado: {erro}"})
            log_erro(f"Cancelamento {numero}: erro inesperado: {erro}")
        self.root.after(0, lambda: self._finalizar_cancelamento_manual(numero, item))

    def _finalizar_cancelamento_manual(self, numero, item):
        simulacao = execucao.em_simulacao()
        execucao.finalizar_execucao()
        self.automacao_em_andamento = False
        self._manual_rodando = False
        self._atualizar_status_lateral()
        if self.dados is not None and self.worksheet is not None:
            self._definir_botoes_automacao(True)
        self._desenhar_cancelamento_manual(numero, item)
        self._atualizar_botoes_manual()

        if item["situacao"] == "cancelada":
            texto, estilo = f"🎉  {item['resultado']}.", "Sucesso.TLabel"
        elif item["situacao"] == "simulado":
            texto, estilo = f"🧪  {item['motivo']}", "Aviso.TLabel"
        else:
            texto, estilo = f"❗  A NL NÃO foi cancelada. Motivo: {item['motivo']}", "Erro.TLabel"
        _configurar(self.rotulo_andamento_cancelamento, text=texto, style=estilo)
        messagebox.showinfo(NOME_APP, texto + ("" if simulacao else "\n\nAnote: este resultado não fica salvo."))

    def _desenhar_cancelamento_manual(self, numero, item):
        situacao = item.get("situacao")
        if situacao == "cancelada":
            texto, marca = f"✅ {item['resultado']}", "concluido"
        elif situacao == "simulado":
            texto, marca = "🧪 Simulado: conferido, nada foi cancelado", "andamento"
        elif situacao == "parou":
            texto, marca = f"❗ Não cancelada: {item['motivo']}", "parou"
        else:
            texto, marca = "⏳ Cancelando...", "andamento"
        exibicao = item["exibicao"]
        valores = (numero, exibicao["ce"], exibicao["nl"], exibicao["valor"], texto)
        tabela = self.tabela_cancelamentos_manual
        iid = str(numero)
        if tabela.exists(iid):
            tabela.item(iid, values=valores, tags=(marca,))
        else:
            tabela.insert("", "end", iid=iid, values=valores, tags=(marca,))
        tabela.see(iid)

    # ---- apagar uma CE (sem planilha) ----
    def _conferir_campo_apagar_ce(self):
        """Retorno visual do campo da CE a apagar (como nos outros campos)."""
        rotulo, dica = self.retornos_apagar_ce["ce"]
        texto = self.vars_apagar_ce["ce"].get()
        if not texto.strip():
            _mostrar_retorno_campo(rotulo, "dica", dica)
            return
        try:
            _valor, exibicao = PADRONIZADORES_CANCELAMENTO["ce"](texto)
            _mostrar_retorno_campo(rotulo, "ok", f"Certo: {exibicao}")
        except ValueError as erro:
            _mostrar_retorno_campo(rotulo, "erro", str(erro))

    def _limpar_formulario_apagar_ce(self):
        self.vars_apagar_ce["ce"].set("")
        self.entradas_apagar_ce["ce"].focus_set()

    def _usar_pessoa_no_apagar_ce(self):
        selecao = self.tabela_resultados_manual.selection()
        item = self.itens_manual_resultados.get(int(selecao[0])) if selecao else None
        if item is None:
            messagebox.showinfo(NOME_APP, "Clique primeiro numa pessoa da tabela \"⑤ Resultados\".")
            return
        if not item.get("ce") or execucao.eh_simulado(item["ce"]):
            messagebox.showinfo(NOME_APP, "Esta pessoa ainda não tem uma CE de verdade - não há CE para apagar.")
            return
        self.vars_apagar_ce["ce"].set(item["ce"])

    def _apagar_ce_manual(self):
        if self.automacao_em_andamento:
            messagebox.showinfo(NOME_APP, "Espere a automação que já está rodando terminar.")
            return
        textos = {"ce": self.vars_apagar_ce["ce"].get()}
        item, erros = montar_item_cancelamento_ce(textos)
        if erros:
            messagebox.showwarning(
                NOME_APP, "Corrija antes de apagar (aparece com ❗ embaixo do campo):\n\n- 📄  CE a apagar: " + erros["ce"],
            )
            self.entradas_apagar_ce["ce"].focus_set()
            return

        simulacao = self.var_simulacao.get()
        if simulacao:
            abertura = (
                "🧪 SIMULAR a exclusão da CE no SIGEF.\n\nO programa pesquisa a CE e marca a caixa "
                "\"Inativo\", mas PARA ANTES de confirmar - nada é apagado.\n\n"
            )
        else:
            abertura = "Vai APAGAR DE VERDADE a CE abaixo no SIGEF (ambiente de produção).\n\n"
        if not self._conferir_antes_de_rodar(
            "Apagar CE (sem planilha)", [("📄  CE a apagar", item["exibicao"]["ce"])], [],
            simulacao=simulacao,
            aviso=abertura + "O navegador do SIGEF precisa estar aberto e com o login feito. Não mexa "
                             "nele enquanto o programa trabalha.",
        ):
            log_info("Apagar CE (sem planilha) não iniciado: você escolheu corrigir.")
            self.entradas_apagar_ce["ce"].focus_set()
            return

        self.contador_apagar_ce_manual += 1
        numero = self.contador_apagar_ce_manual
        item["situacao"] = "andamento"
        self._desenhar_apagar_ce_manual(numero, item)

        parametros = {
            "mes_referencia": self.vars_parametros_manual["mes_referencia"].get().strip(),
            "processo": self.vars_parametros_manual["processo"].get().strip(),
        }
        config_apagar = config_para_lancamento_manual(self.config, parametros)

        execucao.iniciar_execucao(simulacao=simulacao)
        self.automacao_em_andamento = True
        self._manual_rodando = True
        self._atualizar_status_lateral()
        self._definir_botoes_automacao(False)
        self._atualizar_botoes_manual()
        _configurar(
            self.rotulo_andamento_apagar_ce,
            text=f"⏳  Apagando a CE {item['exibicao']['ce']}... Aguarde e não mexa no navegador.",
            style="Subtitulo.TLabel",
        )
        threading.Thread(
            target=self._rodar_apagar_ce_manual, args=(numero, item, config_apagar), daemon=True
        ).start()

    def _rodar_apagar_ce_manual(self, numero, item, config):
        try:
            executar_cancelamento_ce(item, numero, config)
        except Exception as erro:  # rede de segurança: nunca deixa a tela travada
            item.update({"situacao": "parou", "motivo": f"Erro inesperado: {erro}"})
            log_erro(f"Apagar CE {numero}: erro inesperado: {erro}")
        self.root.after(0, lambda: self._finalizar_apagar_ce_manual(numero, item))

    def _finalizar_apagar_ce_manual(self, numero, item):
        simulacao = execucao.em_simulacao()
        execucao.finalizar_execucao()
        self.automacao_em_andamento = False
        self._manual_rodando = False
        self._atualizar_status_lateral()
        if self.dados is not None and self.worksheet is not None:
            self._definir_botoes_automacao(True)
        self._desenhar_apagar_ce_manual(numero, item)
        self._atualizar_botoes_manual()

        if item["situacao"] == "cancelada":
            texto, estilo = f"🎉  {item['resultado']}.", "Sucesso.TLabel"
        elif item["situacao"] == "simulado":
            texto, estilo = f"🧪  {item['motivo']}", "Aviso.TLabel"
        else:
            texto, estilo = f"❗  A CE NÃO foi apagada. Motivo: {item['motivo']}", "Erro.TLabel"
        _configurar(self.rotulo_andamento_apagar_ce, text=texto, style=estilo)
        messagebox.showinfo(NOME_APP, texto + ("" if simulacao else "\n\nAnote: este resultado não fica salvo."))

    def _desenhar_apagar_ce_manual(self, numero, item):
        situacao = item.get("situacao")
        if situacao == "cancelada":
            texto, marca = f"✅ {item['resultado']}", "concluido"
        elif situacao == "simulado":
            texto, marca = "🧪 Simulado: CE encontrada, nada foi apagado", "andamento"
        elif situacao == "parou":
            texto, marca = f"❗ Não apagada: {item['motivo']}", "parou"
        else:
            texto, marca = "⏳ Apagando...", "andamento"
        valores = (numero, item["exibicao"]["ce"], texto)
        tabela = self.tabela_apagar_ce_manual
        iid = str(numero)
        if tabela.exists(iid):
            tabela.item(iid, values=valores, tags=(marca,))
        else:
            tabela.insert("", "end", iid=iid, values=valores, tags=(marca,))
        tabela.see(iid)

    # ---- parâmetros deste lançamento ----
    def _conferir_parametros_manual(self):
        """Mesmo retorno visual dos campos da pessoa: exemplo (vazio),
        verde (como vai ser usado) ou vermelho (o que corrigir). O mês
        referência ainda ganha um lembrete amarelo quando não é o mês
        anterior ao da Data (a mesma regra da aba "Parâmetros")."""
        textos = {chave: var.get() for chave, var in self.vars_parametros_manual.items()}
        self._conferir_bloco_cancelamento_manual()
        for tipo, controle in getattr(self, "observacoes_manual", {}).items():
            self._atualizar_observacao(
                controle, tipo,
                lambda: (textos["mes_referencia"].strip(), textos["processo"].strip()),
            )
        for chave, texto in textos.items():
            rotulo, dica = self.retornos_parametros_manual[chave]
            if not texto.strip():
                _mostrar_retorno_campo(rotulo, "dica", dica)
                continue
            try:
                _valor, exibicao = padronizar_parametro_manual(chave, texto)
            except ValueError as erro:
                _mostrar_retorno_campo(rotulo, "erro", str(erro))
                continue
            aviso = aviso_mes_referencia(textos["data"], texto) if chave == "mes_referencia" else ""
            if aviso:
                _mostrar_retorno_campo(rotulo, "aviso", f"{exibicao}. {aviso}")
            else:
                _mostrar_retorno_campo(rotulo, "ok", f"Certo: {exibicao}")
        if hasattr(self, "botoes_pp_manual"):
            self._escolher_pp_manual(self.var_pp_ordem_manual.get())  # o processo entra na justificativa

    def _parametros_manuais_da_tela(self, mostrar_erros: bool = True):
        """Padroniza os 3 parâmetros digitados. Devolve o dicionário pronto
        ou None (mostrando o que corrigir)."""
        textos = {chave: var.get() for chave, var in self.vars_parametros_manual.items()}
        textos[CHAVE_PP_ORDEM_CRONOLOGICA_MANUAL] = self.var_pp_ordem_manual.get()
        textos[CHAVE_OB_UNITARIA_MANUAL] = self.var_ob_unitaria_manual.get()
        valores_observacoes, erros_observacoes = self._valores_observacoes(self.observacoes_manual)
        textos.update(valores_observacoes)
        parametros, erros = montar_parametros_manuais(textos)
        if erros_observacoes and mostrar_erros:
            messagebox.showwarning(
                NOME_APP, "Confira os textos de observação:\n\n" + "\n".join(erros_observacoes),
            )
            return None
        if erros and mostrar_erros:
            linhas = [
                f"- {TITULOS_PARAMETROS_MANUAL[chave]}: {erros[chave]}"
                for chave, _t, _d in CAMPOS_PARAMETROS_MANUAL if chave in erros
            ]
            messagebox.showwarning(
                NOME_APP,
                "Confira os \"Parâmetros deste lançamento\" (o que está com ❗):\n\n" + "\n".join(linhas),
            )
            primeiro = next(chave for chave, _t, _d in CAMPOS_PARAMETROS_MANUAL if chave in erros)
            self.entradas_parametros_manual[primeiro].focus_set()
        return parametros

    def _guardar_parametros_manual(self, parametros: dict):
        """Grava em config.json, na chave própria desta aba - os parâmetros
        da planilha ("data", "processo", "mes_referencia") ficam intactos."""
        self.config[CHAVE_CONFIG_PARAMETROS_MANUAL] = dict(parametros)
        salvar_configuracoes(self.config)

    def _salvar_parametros_manual(self):
        parametros = self._parametros_manuais_da_tela()
        if parametros is None:
            return
        self._guardar_parametros_manual(parametros)
        for chave, var in self.vars_parametros_manual.items():
            var.set(parametros[chave])
        log_sucesso("Parâmetros do Lançamento Manual salvos (os da planilha não mudaram).")

    def _copiar_parametros_da_planilha_manual(self):
        if not messagebox.askyesno(
            NOME_APP,
            "Trocar a Data, o Processo, o Mês referência e os textos de observação deste quadro "
            "pelos que estão na tela \"⚙ Parâmetros\"?\n\n(Depois, se quiser guardar, clique em \"💾 Salvar parâmetros\".)",
        ):
            return
        for chave, var in self.vars_parametros_manual.items():
            var.set(str(self.config.get(chave) or ""))
        # Textos de observação: os mesmos da tela Parâmetros.
        for tipo, controle in self.observacoes_manual.items():
            personalizado = str(self.config.get(CHAVES_CONFIG_OBSERVACAO[tipo]) or "").strip()
            controle["modo"].set("proprio" if personalizado else "padrao")
            controle["texto"].set(personalizado or TEXTO_PADRAO_OBSERVACAO[tipo])

    # ---- trilha de passos (topo da aba) ----
    def _montar_trilha_manual(self, pai):
        """Os 5 passos lado a lado, cada um com o andamento escrito embaixo, e
        a frase "Próximo passo" dizendo o que fazer agora."""
        cartao = Cartao(pai, text="🧭  Onde você está", padding=14)
        cartao.pack(fill="x", pady=(0, 22))
        self.rotulo_proximo_passo_manual = ttk.Label(
            cartao, text="", style="Cartao.ProximoPasso.TLabel", wraplength=980, justify="left",
        )
        self.rotulo_proximo_passo_manual.pack(anchor="w", pady=(0, 14))
        linha = ttk.Frame(cartao)
        linha.pack(fill="x")
        self.botoes_passos_manual = []
        for indice in range(len(PASSOS_MANUAL)):
            botao = ttk.Button(linha, style="Passo.TButton", command=lambda i=indice: self._ir_para_passo_manual(i))
            botao.grid(row=0, column=indice, sticky="nsew", padx=(0 if indice == 0 else 10, 0))
            linha.columnconfigure(indice, weight=1, uniform="passos")
            self.botoes_passos_manual.append(botao)
            Dica(botao, "Clique para ir até este passo.")

    def _ir_para_passo_manual(self, indice: int):
        cartao, alvo = self.cartoes_passos_manual[indice]
        conteudo = cartao.master
        canvas = conteudo.master  # a área com rolagem (ver _criar_area_rolavel)
        self.root.update_idletasks()
        canvas.yview_moveto(max(0, cartao.winfo_y() - px(12)) / max(1, conteudo.winfo_height()))
        try:
            alvo.focus_set()
        except tk.TclError:
            pass

    def _agendar_passos_manual(self):
        """Atualiza a trilha quando a tela ficar livre (1 vez, mesmo se muita
        coisa mudar junto - ex: colar 200 linhas)."""
        if getattr(self, "_passos_manual_agendado", False) or not hasattr(self, "botoes_passos_manual"):
            return
        self._passos_manual_agendado = True
        self.root.after_idle(self._atualizar_passos_manual)

    def _atualizar_passos_manual(self):
        self._passos_manual_agendado = False
        if not hasattr(self, "cartoes_passos_manual"):
            return
        textos = {chave: var.get() for chave, var in self.vars_parametros_manual.items()}
        _parametros, erros = montar_parametros_manuais(textos)
        faltam = [TITULOS_PARAMETROS_MANUAL[c].split("  ", 1)[-1] for c, _t, _d in CAMPOS_PARAMETROS_MANUAL if c in erros]
        erros_oc = self._erros_pp_ordem_manual()
        linhas_tabela, linhas_erro = self.tabela_entrada_manual.contar()
        prontas = len(self.itens_manual_pendentes)
        resultados = list(self.itens_manual_resultados.values())
        concluidas = sum(1 for item in resultados if item.get("situacao") == "concluido")
        pararam = sum(1 for item in resultados if item.get("situacao") == "parou")
        rodando = self._manual_rodando

        if faltam:
            passo1 = (False, f"Falta: {faltam[0]}" if len(faltam) == 1 else f"Faltam {len(faltam)} campos")
        elif erros_oc:
            passo1 = (False, "❗ Ajustar a PP Ordem Cron.")
        else:
            passo1 = (True, "✅ Pronto")
        if linhas_tabela:
            passo2 = (False, f"{linhas_tabela} linha(s)" + (f" • {linhas_erro} com ❗" if linhas_erro else " ✅"))
        else:
            passo2 = (bool(prontas or resultados), "✅ Tudo na lista" if prontas or resultados else "Digite ou cole")
        passo3 = (bool(prontas or resultados), f"{prontas} pessoa(s)" if prontas else ("✅ Enviada" if resultados else "Vazia"))
        if rodando:
            passo4 = (False, "⏳ Lançando...")
        else:
            passo4 = (bool(resultados), "Pode começar" if prontas else ("✅ Feito" if resultados else "Aguardando"))
        if resultados:
            passo5 = (not pararam and not rodando, f"✅ {concluidas}" + (f"   ❗ {pararam}" if pararam else ""))
        else:
            passo5 = (False, "Nada ainda")
        passos = [passo1, passo2, passo3, passo4, passo5]

        if rodando:
            agora, frase = 3, "⏳  Lançando no SIGEF... aguarde e não mexa no navegador. Acompanhe no quadro ⑤."
        elif faltam:
            agora, frase = 0, f"👉  Próximo passo: preencha {', '.join(faltam)} no quadro ① Preparar."
        elif erros_oc:
            agora, frase = 0, ("👉  Próximo passo: a PP Ordem Cronológica precisa do motivo e da justificativa - "
                               "clique em \"⚙ Ajustar\" no quadro ①.")
        elif linhas_tabela:
            agora = 1
            frase = ("👉  Próximo passo: corrija as linhas com ❗ na tabela do quadro ②."
                     if linhas_erro == linhas_tabela else
                     "👉  Próximo passo: clique em \"➕ Adicionar à lista\" no quadro ②.")
        elif prontas:
            agora, frase = 3, "👉  Tudo pronto! Clique em \"▶ Começar lançamentos\" no quadro ④."
        elif resultados:
            agora = 4
            frase = ("❗  Algumas pessoas pararam: veja o motivo no quadro ⑤ e use \"🔁 Tentar de novo\"."
                     if pararam else
                     "✅  Lançamentos terminados! Copie os resultados no quadro ⑤ antes de fechar o programa.")
        else:
            agora, frase = 1, "👉  Próximo passo: digite os dados das pessoas no quadro ② (ou copie do Excel e cole com Ctrl+V)."

        self.rotulo_proximo_passo_manual.config(text=frase)
        for indice, (botao, (feito, situacao)) in enumerate(zip(self.botoes_passos_manual, passos)):
            icone, nome = PASSOS_MANUAL[indice]
            botao.config(text=f"{NUMEROS_CIRCULADOS[indice]} {icone} {nome}\n{situacao}")
            botao.configure(style="PassoAgora.TButton" if indice == agora
                            else "PassoFeito.TButton" if feito else "Passo.TButton")

    # ---- escolha da PP ----
    def _erros_pp_ordem_manual(self) -> list:
        """O que falta na tela Parâmetros para a PP Ordem Cronológica ([] = nada,
        ou a PP escolhida é a normal)."""
        if self.var_pp_ordem_manual.get() != "sim":
            return []
        return ordem_cron.validar_parametros(self._config_previa_manual())

    def _config_previa_manual(self) -> dict:
        """A configuração como ela vai ficar no lançamento (com o processo e a
        data desta tela) - para a prévia da justificativa bater com o SIGEF."""
        textos = {chave: var.get().strip() for chave, var in self.vars_parametros_manual.items()}
        return config_para_lancamento_manual(self.config, {c: t for c, t in textos.items() if t})

    def _escolher_pp_manual(self, valor: str):
        self.var_pp_ordem_manual.set(valor)
        for opcao, nome, explica in OPCOES_PP_MANUAL:
            marcada = opcao == valor
            self.botoes_pp_manual[opcao].config(
                text=f"{'◉' if marcada else '○'}  {nome}\n{explica}",
                style="OpcaoMarcada.TButton" if marcada else "Opcao.TButton",
            )
        if valor != "sim":
            _mostrar_retorno_campo(self.rotulo_pp_manual, "dica",
                                   "O programa faz a PP como sempre, pelo caminho \"Não obedece ordem cronológica\".")
            self.botao_ajustar_oc_manual.pack_forget()
        else:
            erros = self._erros_pp_ordem_manual()
            if erros:
                _mostrar_retorno_campo(self.rotulo_pp_manual, "erro",
                                       "Falta na tela ⚙ Parâmetros: " + " • ".join(erros))
            else:
                config = self._config_previa_manual()
                motivo = ordem_cron.rotulo_motivo(ordem_cron.normalizar_motivo(config.get(ordem_cron.CHAVE_MOTIVO)), 70)
                _mostrar_retorno_campo(self.rotulo_pp_manual, "ok",
                                       f"Motivo: {motivo}  •  Justificativa: {ordem_cron.montar_justificativa(config)}")
            self.botao_ajustar_oc_manual.pack(anchor="w", pady=(4, 0))
        self._agendar_passos_manual()

    def _escolher_ob_manual(self, valor: str):
        self.var_ob_unitaria_manual.set(valor)
        for opcao, nome, explica in OPCOES_OB_MANUAL:
            marcada = opcao == valor
            self.botoes_ob_manual[opcao].config(
                text=f"{'◉' if marcada else '○'}  {nome}\n{explica}",
                style="OpcaoMarcada.TButton" if marcada else "Opcao.TButton",
            )

    def _conferir_linha_manual(self, textos: dict) -> str:
        """Coluna Conferência da tabela ②: "" (linha vazia), ✅ ou ❗ o 1º erro."""
        self._agendar_passos_manual()
        if not any(texto.strip() for texto in textos.values()):
            return ""
        item, erros = montar_item(textos)
        if erros:
            campo = next(c for c, _t, _l in COLUNAS_TABELA_MANUAL if c in erros)
            outros = f"  (+{len(erros) - 1} campo(s))" if len(erros) > 1 else ""
            return f"❗ {TITULOS_CAMPOS_MANUAL[campo]}: {erros[campo]}{outros}"
        return f"✅ Pronta - {item['exibicao']['valor']}"

    def _importar_xlsx_manual(self):
        caminho = filedialog.askopenfilename(
            title="Escolha o arquivo do Excel",
            filetypes=[("Planilha do Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if not caminho:
            return
        try:
            linhas = linhas_de_xlsx(caminho)
        except ValueError as erro:
            messagebox.showerror(NOME_APP, f"{erro}\n\nSe o arquivo for .xls (antigo), abra no Excel e "
                                          "salve como .xlsx - ou copie as células e cole na tabela.")
            return
        quantidade = self.tabela_entrada_manual.inserir_linhas(linhas, a_partir_da_celula=False)
        log_info(f"Sem planilha: {quantidade} linha(s) trazidas de {os.path.basename(caminho)}.")
        if not quantidade:
            messagebox.showinfo(NOME_APP, "O arquivo não tem linhas com dados na 1ª aba.")

    def _apagar_linhas_tabela_manual(self):
        if not self.tabela_entrada_manual.remover_selecionadas():
            messagebox.showinfo(NOME_APP, "Primeiro clique na linha da tabela que quer apagar.")

    def _limpar_formulario_manual(self):
        if self._formulario_manual_tem_texto() and not messagebox.askyesno(
            NOME_APP, "Apagar tudo o que está na tabela ② (o que ainda não foi para a lista)?"
        ):
            return
        self.tabela_entrada_manual.limpar()

    def _formulario_manual_tem_texto(self) -> bool:
        return self.tabela_entrada_manual.tem_texto()

    # ---- lista de pessoas ----
    @staticmethod
    def _observacao_item_manual(item: dict) -> str:
        """Para quem está voltando de uma tentativa anterior: de qual
        etapa o programa vai continuar (as já feitas não são refeitas)."""
        feitas = [etapa for etapa in ETAPAS if item.get(etapa.lower())]
        if not feitas:
            return ""
        proxima = next((etapa for etapa in ETAPAS if not item.get(etapa.lower())), "")
        return f"Já tem {', '.join(feitas)} - continua da {proxima}"

    def _todos_itens_manual(self):
        return list(self.itens_manual_pendentes) + list(self.itens_manual_resultados.items())

    def _adicionar_item_manual(self):
        """Linhas ✅ da tabela ② vão para a lista ③; as ❗ ficam na tabela."""
        tabela = self.tabela_entrada_manual
        linhas = tabela.linhas()
        if not linhas:
            messagebox.showinfo(NOME_APP, "A tabela está vazia. Digite ou cole (Ctrl+V) os dados das pessoas.")
            return
        prontos, com_erro = [], 0
        for iid, textos in linhas:
            item, erros = montar_item(textos)
            if erros:
                com_erro += 1
            else:
                prontos.append((iid, item))

        # Repetido = mesmo CPF, NE e valor de alguém da lista ou de outra linha.
        chave = lambda item: (item["cpf"], item["ne"], item["valor"])
        vistos = {
            chave(outro) for _numero, outro in self._todos_itens_manual()
            if outro.get("situacao") != "simulado"  # simulação não gerou nada: não conta como repetido
        }
        repetidos = 0
        for _iid, item in prontos:
            repetidos += chave(item) in vistos
            vistos.add(chave(item))
        if repetidos and not messagebox.askyesno(
            NOME_APP,
            f"{repetidos} linha(s) têm o mesmo CPF, Nota de Empenho e valor de alguém que já está na "
            "lista (ou de outra linha da tabela).\n\n"
            "Adicionar mesmo assim? (isso vai gerar documentos em dobro no SIGEF)",
            icon="warning",
        ):
            return

        for _iid, item in prontos:
            self.contador_manual += 1
            self.itens_manual_pendentes.append((self.contador_manual, item))
        tabela.remover([iid for iid, _item in prontos])
        if prontos:
            log_info(f"Sem planilha: {len(prontos)} pessoa(s) adicionada(s) à lista.")
        self._atualizar_lista_manual()

        if com_erro:
            messagebox.showwarning(
                NOME_APP,
                (f"{len(prontos)} pessoa(s) foram para a lista.\n\n" if prontos else "")
                + f"{com_erro} linha(s) ficaram na tabela com ❗ na coluna Conferência. "
                  "Corrija e clique em \"➕ Adicionar à lista\" de novo.",
            )
            primeira = tabela.primeira_com_erro()
            if primeira:
                tabela.selecionar(primeira)

    def _atualizar_lista_manual(self):
        tabela = self.tabela_pendentes_manual
        tabela.delete(*tabela.get_children())
        for numero, item in self.itens_manual_pendentes:
            exibicao = item["exibicao"]
            tabela.insert("", "end", iid=str(numero), values=(
                numero, exibicao["cpf"], exibicao["ne"], exibicao["banco"], exibicao["agencia"],
                exibicao["conta"], exibicao["valor"], self._observacao_item_manual(item),
            ))
        quantidade = len(self.itens_manual_pendentes)
        if quantidade:
            self.rotulo_lista_manual.config(
                text=f"👥  {quantidade} pessoa(s) esperando para serem lançadas. Para mudar alguém, "
                     "clique na linha dela e use os botões abaixo da tabela."
            )
        else:
            self.rotulo_lista_manual.config(
                text="📭  A lista está vazia. Preencha os dados acima e clique em \"➕ Adicionar à lista\"."
            )
        self._atualizar_botoes_manual()

    def _pendente_marcado_manual(self):
        selecao = self.tabela_pendentes_manual.selection()
        if not selecao:
            messagebox.showinfo(NOME_APP, "Primeiro clique na linha da pessoa, na tabela da lista.")
            return None
        numero = int(selecao[0])
        return next(((n, item) for n, item in self.itens_manual_pendentes if n == numero), None)

    def _corrigir_item_manual(self):
        marcado = self._pendente_marcado_manual()
        if marcado is None:
            return
        numero, item = marcado
        if self._observacao_item_manual(item):
            messagebox.showinfo(
                NOME_APP,
                f"A pessoa nº {numero} já tem documento gerado no SIGEF "
                f"({self._observacao_item_manual(item)}).\n\n"
                "Para não gerar documentos errados ou em dobro, os dados dela não podem ser "
                "mudados aqui - só dá para tirar a pessoa da lista.",
            )
            return
        self.itens_manual_pendentes = [(n, i) for n, i in self.itens_manual_pendentes if n != numero]
        tabela = self.tabela_entrada_manual
        tabela.selecionar(tabela.adicionar_linha(item["exibicao"]), 0)
        self._atualizar_lista_manual()
        log_info(f"Pessoa {numero} voltou para a tabela ② para ser corrigida.")

    def _remover_item_manual(self):
        marcado = self._pendente_marcado_manual()
        if marcado is None:
            return
        numero, item = marcado
        if not messagebox.askyesno(
            NOME_APP, f"Tirar da lista a pessoa nº {numero} (CPF {item['exibicao']['cpf']})?"
        ):
            return
        self.itens_manual_pendentes = [(n, i) for n, i in self.itens_manual_pendentes if n != numero]
        self._atualizar_lista_manual()

    def _esvaziar_lista_manual(self):
        if not self.itens_manual_pendentes:
            return
        if not messagebox.askyesno(NOME_APP, "Tirar TODAS as pessoas da lista?"):
            return
        self.itens_manual_pendentes = []
        self._atualizar_lista_manual()

    def _atualizar_botoes_manual(self):
        """Liga/desliga os botões da aba conforme o momento: nada que mexa
        na lista de resultados enquanto os lançamentos estão rodando, e
        "Começar" desligado se QUALQUER automação (desta aba ou da
        planilha) estiver usando o navegador do SIGEF."""
        if not hasattr(self, "botao_comecar_manual"):
            return
        rodando = self.automacao_em_andamento
        tem_pendentes = bool(self.itens_manual_pendentes)
        tem_resultados = bool(self.itens_manual_resultados)
        rodando_aqui = self._manual_rodando

        def estado(ligado):
            return "normal" if ligado else "disabled"

        self.botao_comecar_manual.config(state=estado(not rodando and tem_pendentes))
        for botao in (self.botao_corrigir_manual, self.botao_remover_manual, self.botao_esvaziar_manual):
            botao.config(state=estado(tem_pendentes))
        self.botao_copiar_manual.config(state=estado(tem_resultados))
        if hasattr(self, "botao_cancelar_manual"):
            self.botao_cancelar_manual.config(state=estado(not rodando))
            self.botao_usar_pessoa_cancelamento.config(state=estado(tem_resultados and not rodando_aqui))
        if hasattr(self, "botao_apagar_ce_manual"):
            self.botao_apagar_ce_manual.config(state=estado(not rodando))
            self.botao_usar_pessoa_apagar_ce.config(state=estado(tem_resultados and not rodando_aqui))
        self.botao_repetir_manual.config(state=estado(tem_resultados and not rodando_aqui))
        self.botao_limpar_resultados_manual.config(state=estado(tem_resultados and not rodando_aqui))
        self._agendar_passos_manual()

    # ---- execução ----
    def _comecar_lancamentos_manual(self):
        if self.automacao_em_andamento:
            messagebox.showinfo(NOME_APP, "Espere a automação que já está rodando terminar.")
            return
        if not self.itens_manual_pendentes:
            messagebox.showinfo(
                NOME_APP, "A lista está vazia. Preencha os dados e clique em \"Adicionar à lista\" primeiro."
            )
            return
        parametros = self._parametros_manuais_da_tela()
        if parametros is None:
            return
        erros_oc = self._erros_pp_ordem_manual()
        if erros_oc:
            if messagebox.askyesno(
                NOME_APP,
                "Você escolheu a PP Ordem Cronológica, mas falta na tela ⚙ Parâmetros:\n\n"
                + "\n".join(f"- {erro}" for erro in erros_oc)
                + "\n\nAbrir a tela Parâmetros agora?",
            ):
                self._ir_para_pagina("parametros")
            return
        if self._formulario_manual_tem_texto() and not messagebox.askyesno(
            NOME_APP,
            "Tem dados na tabela ② que NÃO foram adicionados à lista - eles NÃO "
            "vão ser lançados.\n\nComeçar mesmo assim, só com quem já está na lista?",
        ):
            return

        quantidade = len(self.itens_manual_pendentes)
        simulacao = self.var_simulacao.get()
        if simulacao:
            abertura = (
                f"🧪 SIMULAR {quantidade} pessoa(s) no SIGEF.\n\n"
                "Para cada pessoa, a CE é preenchida e conferida (credor e valor), mas o programa "
                "PARA ANTES de confirmar - nada é gerado. Como a NL precisa de uma CE de verdade, "
                "a simulação de cada pessoa termina na CE.\n\n"
            )
        else:
            abertura = (
                f"Vai lançar {quantidade} pessoa(s) no SIGEF DE VERDADE (ambiente de produção).\n\n"
                "Para cada pessoa, nesta ordem: CE, depois NL, depois PP e por último OB - "
                "uma pessoa de cada vez.\n\n"
            )
        config_conferencia = config_para_lancamento_manual(self.config, parametros)
        campos, textos = conferencia.dados_lancamento_manual(config_conferencia)
        campos = [("👥  Pessoas na lista", str(quantidade))] + campos
        if not self._conferir_antes_de_rodar(
            "Lançamentos sem planilha (CE → NL → PP → OB)", campos, textos, simulacao=simulacao,
            aviso=abertura + "O navegador do SIGEF precisa estar aberto e com o login feito. Não mexa "
                             "nele enquanto o programa trabalha.",
            avisos_extras=[aviso_mes_referencia(parametros["data"], parametros["mes_referencia"])],
        ):
            log_info("Lançamentos sem planilha não iniciados: você escolheu corrigir.")
            return

        fila = list(self.itens_manual_pendentes)
        self.itens_manual_pendentes = []
        for numero, item in fila:
            self.itens_manual_resultados[numero] = item
            item["situacao"] = "fila"
            self._desenhar_resultado_manual(numero, item)

        self.parar_manual.clear()
        execucao.iniciar_execucao(simulacao=simulacao)
        self.automacao_em_andamento = True
        self._manual_rodando = True
        self._atualizar_status_lateral()
        self._definir_botoes_automacao(False)  # a planilha espera o SIGEF ficar livre
        self.botao_parar_manual.config(state="normal", text="⏸  Parar depois da pessoa atual")
        self.barra_manual.config(maximum=len(fila) * len(ETAPAS), value=0)
        self._atualizar_lista_manual()
        log_info(
            f"Lançamento Manual: começando {'a SIMULAÇÃO de ' if simulacao else ''}{len(fila)} "
            f"pessoa(s), uma de cada vez."
        )

        # Os parâmetros usados ficam guardados para a próxima vez (na chave
        # própria desta aba) - e as automações recebem uma CÓPIA da
        # configuração com eles, sem alterar a da planilha.
        self._guardar_parametros_manual(parametros)
        config_lancamento = config_para_lancamento_manual(self.config, parametros)
        log_info(
            f"Parâmetros do Lançamento Manual: Data {parametros['data']} | Processo "
            f"{parametros['processo']} | Mês referência {parametros['mes_referencia']} | "
            f"{'PP Ordem Cronológica' if parametros.get(CHAVE_PP_ORDEM_CRONOLOGICA_MANUAL) == 'sim' else 'PP normal'} | "
            f"{'OB unitária' if parametros.get(CHAVE_OB_UNITARIA_MANUAL) == 'sim' else 'OB em lote'}."
        )
        threading.Thread(
            target=self._rodar_lancamentos_manual, args=(fila, config_lancamento), daemon=True
        ).start()

    def _rodar_lancamentos_manual(self, fila, config):
        """Roda em segundo plano (a janela continua respondendo). Toda
        mudança na tela volta para a thread da janela via `root.after`."""
        total = len(fila)
        nao_iniciados = []
        for posicao, (numero, item) in enumerate(fila, start=1):
            if self.parar_manual.is_set():
                nao_iniciados = fila[posicao - 1:]
                break

            def ao_iniciar(etapa, posicao=posicao, numero=numero, item=item):
                self.root.after(0, lambda: self._etapa_manual_iniciou(posicao, total, numero, item, etapa))

            def ao_terminar(etapa, ok, texto, numero=numero, item=item):
                self.root.after(0, lambda: self._etapa_manual_terminou(numero, item, etapa, ok))

            try:
                executar_cadeia(item, numero, config, ao_iniciar, ao_terminar)
            except Exception as erro:  # rede de segurança: nunca deixa a fila travada
                item.update({"situacao": "parou", "motivo": f"Erro inesperado: {erro}"})
                item["etapa_parada"] = item.get("etapa_parada") or next(
                    (etapa for etapa in ETAPAS if not item.get(etapa.lower())), ""
                )
                log_erro(f"Pessoa {numero}: erro inesperado no Lançamento Manual: {erro}")

            self.root.after(0, lambda p=posicao, n=numero, i=item: self._pessoa_manual_terminou(p, n, i))

        self.root.after(0, lambda: self._finalizar_lancamentos_manual(fila, nao_iniciados))

    def _etapa_manual_iniciou(self, posicao, total, numero, item, etapa):
        item["etapa_atual"] = etapa
        _configurar(self.rotulo_andamento_manual, 
            text=f"⏳  Pessoa {posicao} de {total} (nº {numero}, CPF {item['exibicao']['cpf']}): "
                 f"fazendo a {NOMES_ETAPAS[etapa]} - etapa {ETAPAS.index(etapa) + 1} de 4.\n"
                 "Aguarde e não mexa no navegador.",
            style="Subtitulo.TLabel",
        )
        self._desenhar_resultado_manual(numero, item)

    def _etapa_manual_terminou(self, numero, item, etapa, ok):
        item["etapa_atual"] = ""
        if ok:
            self.barra_manual.step(1)
        self._desenhar_resultado_manual(numero, item)

    def _pessoa_manual_terminou(self, posicao, numero, item):
        item["etapa_atual"] = ""
        self.barra_manual.config(value=posicao * len(ETAPAS))
        self._desenhar_resultado_manual(numero, item)

    def _pedir_parada_manual(self):
        self.parar_manual.set()
        self.botao_parar_manual.config(state="disabled", text="⏳  Vai parar depois da pessoa atual...")
        log_info("Lançamento Manual: vai parar assim que a pessoa atual terminar.")

    def _finalizar_lancamentos_manual(self, fila, nao_iniciados):
        # Quem não chegou a começar (botão "Parar") volta para a lista.
        for numero, item in nao_iniciados:
            self.itens_manual_resultados.pop(numero, None)
            if self.tabela_resultados_manual.exists(str(numero)):
                self.tabela_resultados_manual.delete(str(numero))
            item["situacao"] = "pendente"
            self.itens_manual_pendentes.append((numero, item))

        simulacao = execucao.em_simulacao()
        execucao.finalizar_execucao()
        self.automacao_em_andamento = False
        self._manual_rodando = False
        self._atualizar_status_lateral()
        self.botao_parar_manual.config(state="disabled", text="⏸  Parar depois da pessoa atual")
        if self.dados is not None and self.worksheet is not None:
            self._definir_botoes_automacao(True)

        numeros_nao_iniciados = {numero for numero, _item in nao_iniciados}
        feitos = [item for numero, item in fila if numero not in numeros_nao_iniciados]
        concluidos = sum(1 for item in feitos if item["situacao"] == "concluido")
        simulados = sum(1 for item in feitos if item["situacao"] == "simulado")
        parados = len(feitos) - concluidos - simulados

        if simulacao:
            resumo = f"Simulação terminada! {simulados} pessoa(s) conferida(s) sem problema - nada foi gerado"
        else:
            resumo = f"Terminou! {concluidos} pessoa(s) concluída(s)"
        if parados:
            resumo += f", {parados} parou(aram) em alguma etapa"
        if nao_iniciados:
            resumo += f", {len(nao_iniciados)} voltou(aram) para a lista sem começar"
        resumo += "."
        _configurar(self.rotulo_andamento_manual, 
            text=("🎉  " if not parados else "⚠  ") + resumo + " Os números estão em \"⑤ Resultados\", logo abaixo.",
            style="Sucesso.TLabel" if not parados else "Aviso.TLabel",
        )
        self._atualizar_lista_manual()
        log_sucesso(f"Lançamento Manual: {resumo}")

        mensagem = resumo + "\n\n"
        if parados:
            mensagem += (
                "Para ver por que alguém parou, clique na linha vermelha da tabela "
                "\"Resultados\". O botão \"Tentar de novo as que pararam\" continua da etapa "
                "em que a pessoa parou, sem refazer as que já deram certo.\n\n"
            )
        mensagem += (
            "LEMBRE: os números NÃO ficam salvos. Anote ou clique em \"Copiar resultados\" "
            "e cole (Ctrl+V) no Excel, no Word ou no bloco de notas."
        )
        messagebox.showinfo(NOME_APP, mensagem)

    # ---- resultados ----
    def _desenhar_resultado_manual(self, numero, item):
        """Cria/atualiza a linha da pessoa na tabela "Resultados"."""
        etapa_atual = item.get("etapa_atual", "")

        def celula(etapa):
            valor = item.get(etapa.lower())
            if valor and execucao.eh_simulado(valor):
                return "🧪 simulado ✓"
            if valor:
                return valor
            if etapa == etapa_atual:
                return "⏳ fazendo..."
            return "-"

        situacao = item.get("situacao")
        if situacao == "concluido":
            texto_situacao, marca = "✅ Concluído", "concluido"
        elif situacao == "simulado":
            texto_situacao, marca = "🧪 Simulado", "andamento"
        elif situacao == "parou":
            texto_situacao, marca = f"❗ Parou na {item.get('etapa_parada')}", "parou"
        elif situacao == "andamento":
            texto_situacao, marca = "⏳ Em andamento", "andamento"
        else:
            texto_situacao, marca = "🕒 Na fila", ""

        valores = (
            numero, item["exibicao"]["cpf"], item["exibicao"]["valor"],
            celula("CE"), celula("NL"), celula("PP"), celula("OB"), texto_situacao,
        )
        tabela = self.tabela_resultados_manual
        iid = str(numero)
        if tabela.exists(iid):
            tabela.item(iid, values=valores, tags=(marca,))
        else:
            tabela.insert("", "end", iid=iid, values=valores, tags=(marca,))
        tabela.see(iid)
        if tabela.selection() == (iid,):
            self._mostrar_detalhe_resultado_manual()
        self._atualizar_botoes_manual()

    def _mostrar_detalhe_resultado_manual(self):
        selecao = self.tabela_resultados_manual.selection()
        if not selecao:
            _configurar(self.rotulo_detalhe_manual, text="", style="Instrucao.TLabel")
            return
        numero = int(selecao[0])
        item = self.itens_manual_resultados.get(numero)
        if item is None:
            return
        exibicao = item["exibicao"]
        texto = (
            f"👤  Pessoa nº {numero}  •  CPF {exibicao['cpf']}  •  NE {exibicao['ne']}  •  {exibicao['valor']}\n"
            f"🏦  Banco {exibicao['banco']}  •  Agência {exibicao['agencia']}  •  Conta {exibicao['conta']}\n"
            f"📄  CE {item['ce'] or '-'}   →   NL {item['nl'] or '-'}   →   PP {item['pp'] or '-'}   →   OB {item['ob'] or '-'}"
        )
        estilo = "Instrucao.TLabel"
        if item["situacao"] == "parou":
            texto += (
                f"\n❗  Parou na etapa {NOMES_ETAPAS.get(item['etapa_parada'], item['etapa_parada'])}. "
                f"Motivo: {item['motivo']}\n"
                "💡  Resolva o problema (no SIGEF ou nos dados) e clique em \"🔁 Tentar de novo as que "
                "pararam\" - o programa continua desta etapa, sem refazer as anteriores."
            )
            estilo = "Erro.TLabel"
        elif item["situacao"] == "simulado":
            texto += (
                f"\n🧪  {item['motivo']}\n"
                "💡  Para lançar de verdade, desligue o modo simulação (menu da esquerda) e "
                "adicione a pessoa de novo à lista."
            )
            estilo = "Aviso.TLabel"
        _configurar(self.rotulo_detalhe_manual, text=texto, style=estilo)

    def _copiar_resultados_manual(self):
        if not self.itens_manual_resultados:
            return
        texto = texto_resultados(sorted(self.itens_manual_resultados.items()))
        self.root.clipboard_clear()
        self.root.clipboard_append(texto)
        messagebox.showinfo(
            NOME_APP,
            "Resultados copiados!\n\nAgora é só abrir o Excel, o Word ou o bloco de notas e "
            "colar (aperte Ctrl e V juntos).",
        )

    def _repetir_itens_parados_manual(self):
        parados = [(n, i) for n, i in sorted(self.itens_manual_resultados.items()) if i["situacao"] == "parou"]
        if not parados:
            messagebox.showinfo(NOME_APP, "Nenhuma pessoa parou - não há o que tentar de novo.")
            return
        if not messagebox.askyesno(
            NOME_APP,
            f"{len(parados)} pessoa(s) vão voltar para a lista. Cada uma continua da etapa em que "
            "parou (o que já foi gerado não é feito de novo).\n\nDepois é só clicar em "
            "\"Começar lançamentos\". Continuar?",
        ):
            return
        for numero, item in parados:
            del self.itens_manual_resultados[numero]
            self.tabela_resultados_manual.delete(str(numero))
            item.update({"situacao": "pendente", "etapa_parada": "", "motivo": ""})
            self.itens_manual_pendentes.append((numero, item))
        self.itens_manual_pendentes.sort(key=lambda par: par[0])
        _configurar(self.rotulo_detalhe_manual, text="", style="Instrucao.TLabel")
        self._atualizar_lista_manual()

    def _limpar_resultados_manual(self):
        if not self.itens_manual_resultados:
            return
        if not messagebox.askyesno(
            NOME_APP,
            "Os números vão sumir da tela e NÃO dá para recuperar (eles não ficam salvos).\n\n"
            "Você já anotou ou copiou os resultados?",
            icon="warning",
        ):
            return
        self.itens_manual_resultados = {}
        self.tabela_resultados_manual.delete(*self.tabela_resultados_manual.get_children())
        _configurar(self.rotulo_detalhe_manual, text="", style="Instrucao.TLabel")
        self._atualizar_botoes_manual()

    # ------------------------------------------------------------------
    # ABA: PARÂMETROS
    # ------------------------------------------------------------------
    def _montar_aba_parametros(self):
        conteudo = _criar_area_rolavel(self.aba_parametros)

        _criar_cabecalho_aba(
            conteudo,
            "⚙  Parâmetros da planilha",
            "Informações usadas quando você lança 🤖 com a planilha. Preencha e clique em "
            "\"💾 Salvar parâmetros\". (A escolha da planilha fica na tela 🤖 Com planilha; "
            "o ✍ Sem planilha tem parâmetros próprios.)",
            passos=[
                "Preencha a data, o processo e o mês referência do pagamento.",
                "Clique em \"💾 Salvar parâmetros\". Pronto: volte para 🤖 Com planilha e escolha a planilha.",
            ],
        )

        def campo(pai, linha, coluna, chave, titulo, dica, largura=22):
            var = tk.StringVar(value=str(self.config.get(chave, "") or ""))
            _entrada, retorno = self._montar_campo(pai, linha, coluna, titulo, dica, var, largura=largura)
            var.trace_add("write", lambda *_args: self._conferir_parametros())
            self.vars_parametros[chave] = var
            self.retornos_parametros[chave] = (retorno, dica)

        # ---- Dados do pagamento ----
        frame_pagamento = Cartao(conteudo, text="📝  Dados do pagamento", padding=14)
        frame_pagamento.pack(fill="x", pady=(0, 22))
        campo(frame_pagamento, 0, 0, "data", "📅  Data", "Ex: 30062026 ou 30/06/2026", 18)
        campo(frame_pagamento, 0, 1, "processo", "📁  Processo", "Processo do Amigo Voluntário. Ex: 0029.037004/2026-72", 26)
        campo(frame_pagamento, 0, 2, "mes_referencia", "🗓  Mês referência", "Ex: 06/2026 - sempre o mês anterior", 18)
        campo(frame_pagamento, 1, 0, "ano_sigef", "🏛  Ano do SIGEF (exercício)",
              "Vazio = automático, pelo ano da Data", 10)
        campo(frame_pagamento, 1, 1, "numero_documento", "🔖  Número Documento",
              "Vai no campo \"Número Documento\" da CE. Até 20 letras. Vazio = usa o mês referência", 22)

        # ---- Textos de observação (padrão ou próprio) ----
        frame_observacoes = Cartao(conteudo, text="📝  Textos de observação")
        frame_observacoes.pack(fill="x", pady=(0, 22))
        self.observacoes_planilha = self._montar_observacoes(
            frame_observacoes, self.config,
            lambda: (self.vars_parametros["mes_referencia"].get().strip(),
                     self.vars_parametros["processo"].get().strip()),
        )

        # ---- PP Ordem Cronológica (parâmetros só desta automação) ----
        frame_ordem_cron = Cartao(conteudo, text="⏱  PP Ordem Cronológica", padding=14)
        frame_ordem_cron.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_ordem_cron,
            text="Usado só pelo botão \"Fazer PP (Ordem Cronológica)\" (a PP de sempre não usa). "
                 "A data de publicação da justificativa é a mesma \"Data\" de cima. No texto, "
                 "escreva {mes} e {processo} onde devem ir o mês referência e o processo - o "
                 "programa troca sozinho. Depois da justificativa o programa passa pela aba REINF: "
                 "escolhe a natureza do rendimento daqui e marca o motivo de não retenção do IRRF "
                 "como \"9 - Outros\" (fixo).",
            style="Dica.TLabel", wraplength=900, justify="left",
        ).pack(anchor="w", pady=(0, 8))

        ttk.Label(frame_ordem_cron, text="📌  Motivo da quebra da ordem cronológica",
                  style="Campo.TLabel").pack(anchor="w")
        motivo_salvo = ordem_cron.normalizar_motivo(self.config.get(ordem_cron.CHAVE_MOTIVO))
        self.var_ordem_cron_motivo = tk.StringVar(
            value=ordem_cron.rotulo_motivo(motivo_salvo, 110) if motivo_salvo else ""
        )
        self.combo_ordem_cron_motivo = ttk.Combobox(
            frame_ordem_cron, textvariable=self.var_ordem_cron_motivo, state="readonly",
            values=[ordem_cron.rotulo_motivo(codigo, 110) for codigo in ordem_cron.MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA],
        )
        self.combo_ordem_cron_motivo.pack(fill="x", pady=(6, 4))
        self.combo_ordem_cron_motivo.bind("<<ComboboxSelected>>", lambda _evento: self._conferir_parametros())
        self.retorno_ordem_cron_motivo = _texto_ajuda_campo(frame_ordem_cron, "")
        self.retorno_ordem_cron_motivo.config(wraplength=900)
        self.retorno_ordem_cron_motivo.pack(anchor="w")

        ttk.Label(frame_ordem_cron, text="🧾  Natureza do rendimento (aba REINF)",
                  style="Campo.TLabel").pack(anchor="w", pady=(14, 0))
        natureza_salva = ordem_cron.normalizar_natureza(self.config.get(ordem_cron.CHAVE_NATUREZA))
        self.var_ordem_cron_natureza = tk.StringVar(
            value=ordem_cron.rotulo_natureza(natureza_salva, 110) if natureza_salva else ""
        )
        # Editável: além das naturezas da lista, vale qualquer código de 5 números
        # (a automação confere na grade do SIGEF se ele existe).
        self.combo_ordem_cron_natureza = ttk.Combobox(
            frame_ordem_cron, textvariable=self.var_ordem_cron_natureza,
            values=[ordem_cron.rotulo_natureza(codigo, 110) for codigo in ordem_cron.NATUREZAS_RENDIMENTO],
        )
        self.combo_ordem_cron_natureza.pack(fill="x", pady=(6, 4))
        self.combo_ordem_cron_natureza.bind("<<ComboboxSelected>>", lambda _evento: self._conferir_parametros())
        self.combo_ordem_cron_natureza.bind("<KeyRelease>", lambda _evento: self._conferir_parametros())
        self.retorno_ordem_cron_natureza = _texto_ajuda_campo(frame_ordem_cron, "")
        self.retorno_ordem_cron_natureza.config(wraplength=900)
        self.retorno_ordem_cron_natureza.pack(anchor="w")

        ttk.Label(frame_ordem_cron, text="📝  Texto da justificativa",
                  style="Campo.TLabel").pack(anchor="w", pady=(14, 0))
        self.texto_ordem_cron_justificativa = tk.Text(frame_ordem_cron, height=5, wrap="word")
        _estilizar_caixa_texto(self.texto_ordem_cron_justificativa)
        self.texto_ordem_cron_justificativa.insert(
            "1.0", str(self.config.get(ordem_cron.CHAVE_JUSTIFICATIVA) or "")
        )
        self.texto_ordem_cron_justificativa.pack(fill="x", pady=(6, 4))
        self.texto_ordem_cron_justificativa.bind("<KeyRelease>", lambda _evento: self._conferir_parametros())
        self.retorno_ordem_cron_justificativa = _texto_ajuda_campo(frame_ordem_cron, "")
        self.retorno_ordem_cron_justificativa.config(wraplength=900)
        self.retorno_ordem_cron_justificativa.pack(anchor="w")

        # ---- Cancelar NL (parâmetros só desta automação) ----
        frame_cancelar_nl = Cartao(conteudo, text="🚫  Cancelar NL", padding=14)
        frame_cancelar_nl.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_cancelar_nl,
            text="Usado só pelo botão \"Cancelar NL\" (e pelo cancelamento da tela Sem planilha). "
                 "O padrão é o motivo 0014. Se a observação ficar vazia, o programa usa o texto que "
                 "o próprio SIGEF preenche ao escolher o motivo.",
            style="Dica.TLabel", wraplength=900, justify="left",
        ).pack(anchor="w", pady=(0, 8))
        self.bloco_cancelar_nl_planilha = self._montar_bloco_cancelar_nl(
            frame_cancelar_nl,
            self.config.get(cancelar_nl_cfg.CHAVE_MOTIVO),
            self.config.get(cancelar_nl_cfg.CHAVE_OBSERVACAO),
            lambda: self._conferir_parametros(),
        )

        botao_salvar = ttk.Button(
            conteudo, text="💾  Salvar parâmetros", style="Principal.TButton",
            command=self._salvar_parametros,
        )
        botao_salvar.pack(anchor="w", padx=2, pady=(4, 12))
        self._conferir_parametros()

    def _montar_cartao_planilha(self, pai):
        """Cartão "Planilha do Excel" (planilha, aba e linha inicial), na tela
        🤖 Com planilha. Fica gravado ao clicar em "Conectar planilha"
        (ver `_salvar_planilha_escolhida`)."""
        # ---- Planilha ----
        # Escolha em 2 passos: 1) a planilha, entre as que estão abertas no
        # Excel (ou "Procurar arquivo"); 2) a aba (folha) dela.
        frame_excel = Cartao(pai, text="📊  Planilha do Excel", padding=14)
        frame_excel.pack(fill="x", pady=(0, 22))

        var_planilha = tk.StringVar(value=str(self.config.get("caminho_planilha", "") or ""))
        var_planilha.trace_add("write", lambda *_args: self._conferir_parametros())
        self.vars_parametros["caminho_planilha"] = var_planilha
        var_aba = tk.StringVar(value=str(self.config.get("aba_planilha", "") or ""))
        var_aba.trace_add("write", lambda *_args: self._conferir_parametros())
        self.vars_parametros["aba_planilha"] = var_aba
        self._planilhas_abertas = []
        self._caminho_abas_pedido = ""
        self._listando_planilhas = False

        self.guia_planilha = _texto_ajuda_campo(frame_excel, "")
        self.guia_planilha.config(wraplength=900)
        self.guia_planilha.pack(anchor="w", pady=(0, 10))

        listas = ttk.Frame(frame_excel)
        listas.pack(fill="x")
        listas.columnconfigure(0, weight=1, uniform="listas")
        listas.columnconfigure(1, weight=1, uniform="listas")

        coluna_planilhas = ttk.Frame(listas)
        coluna_planilhas.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        ttk.Label(coluna_planilhas, text="Planilhas abertas no Excel", style="Campo.TLabel").pack(anchor="w")
        self.lista_planilhas = tk.Listbox(coluna_planilhas, height=6, exportselection=False, activestyle="none")
        _estilizar_lista(self.lista_planilhas)
        self.lista_planilhas.pack(fill="x", pady=(6, 10))
        self.lista_planilhas.bind("<<ListboxSelect>>", lambda _evento: self._ao_escolher_planilha())
        botoes_planilha = ttk.Frame(coluna_planilhas)
        botoes_planilha.pack(anchor="w")
        botao_procurar = ttk.Button(botoes_planilha, text="📂  Procurar arquivo...", command=self._procurar_planilha)
        botao_procurar.pack(side="left")
        Dica(botao_procurar, "Abre uma janela para você escolher o arquivo do Excel no computador "
                             "(use quando a planilha não está aberta no Excel).")
        botao_atualizar = ttk.Button(
            botoes_planilha, text="🔄  Atualizar a lista", style="Link.TButton",
            command=self._atualizar_lista_planilhas,
        )
        botao_atualizar.pack(side="left", padx=(16, 0))
        Dica(botao_atualizar, "Procura de novo as planilhas abertas no Excel (use depois de abrir uma).")

        coluna_abas = ttk.Frame(listas)
        coluna_abas.grid(row=0, column=1, sticky="nsew", padx=(14, 0))
        ttk.Label(coluna_abas, text="Aba (folha) da planilha", style="Campo.TLabel").pack(anchor="w")
        self.lista_abas = tk.Listbox(coluna_abas, height=6, exportselection=False, activestyle="none")
        _estilizar_lista(self.lista_abas)
        self.lista_abas.pack(fill="x", pady=(6, 10))
        self.lista_abas.bind("<<ListboxSelect>>", lambda _evento: self._ao_escolher_aba())

        retorno_arquivo = _texto_ajuda_campo(frame_excel, "")
        retorno_arquivo.config(wraplength=900)
        retorno_arquivo.pack(anchor="w", pady=(10, 0))
        self.retornos_parametros["caminho_planilha"] = (retorno_arquivo, "Clique na planilha na lista acima")

        linha_planilha = ttk.Frame(frame_excel)
        linha_planilha.pack(fill="x", pady=(6, 0))
        linha_planilha.columnconfigure(1, weight=1, uniform="campos")
        linha_planilha.columnconfigure(2, weight=1, uniform="campos")
        dica_linha = "Linha do Excel onde está a 1ª pessoa. Ex: 37"
        var_linha = tk.StringVar(value=str(self.config.get("linha_inicial", "") or ""))
        _entrada, retorno_linha = self._montar_campo(
            linha_planilha, 0, 0, "🔢  Linha inicial", dica_linha, var_linha, largura=10
        )
        var_linha.trace_add("write", lambda *_args: self._conferir_parametros())
        self.vars_parametros["linha_inicial"] = var_linha
        self.retornos_parametros["linha_inicial"] = (retorno_linha, dica_linha)
        self._atualizar_guia_planilha()

    def _conferir_parametros(self):
        """Mesmo retorno visual do Lançamento Manual (💡 dica, ✅ certo, ⚠
        atenção, ❗ corrigir), a cada tecla digitada - só mostra, não muda
        nada; a gravação continua sendo no botão \"Salvar parâmetros\"."""
        if not getattr(self, "retornos_parametros", None):
            return
        textos = {chave: var.get() for chave, var in self.vars_parametros.items()}
        for tipo, controle in getattr(self, "observacoes_planilha", {}).items():
            self._atualizar_observacao(
                controle, tipo,
                lambda: (textos.get("mes_referencia", "").strip(), textos.get("processo", "").strip()),
            )
        self._conferir_parametros_ordem_cronologica(textos)
        if hasattr(self, "bloco_cancelar_nl_planilha"):
            self._conferir_bloco_cancelar_nl(
                self.bloco_cancelar_nl_planilha, textos.get("mes_referencia", ""), textos.get("processo", ""),
            )
        for chave, (rotulo, dica) in self.retornos_parametros.items():
            texto = textos.get(chave, "").strip()
            if not texto:
                if chave == "ano_sigef":
                    ano = ano_do_exercicio({"data": textos.get("data", "")})
                    dica = f"Vazio = automático: vai usar o SIGEF{ano} (ano da Data)"
                _mostrar_retorno_campo(rotulo, "dica", dica)
                continue
            if chave in ("data", "processo", "mes_referencia"):
                try:
                    _valor, exibicao = padronizar_parametro_manual(chave, texto)
                except ValueError as erro:
                    _mostrar_retorno_campo(rotulo, "erro", str(erro))
                    continue
                aviso = aviso_mes_referencia(textos.get("data", ""), texto) if chave == "mes_referencia" else ""
                if aviso:
                    _mostrar_retorno_campo(rotulo, "aviso", f"{exibicao}. {aviso}")
                else:
                    _mostrar_retorno_campo(rotulo, "ok", f"Certo: {exibicao}")
            elif chave == "ano_sigef":
                ano_da_data = ano_do_exercicio({"data": textos.get("data", "")})
                if texto.isdigit() and len(texto) == 4 and 2000 <= int(texto) <= 2100:
                    if int(texto) != ano_da_data:
                        _mostrar_retorno_campo(
                            rotulo, "aviso",
                            f"Vai usar o SIGEF{texto}, diferente do ano da Data ({ano_da_data}). "
                            f"Confira se é isso mesmo.",
                        )
                    else:
                        _mostrar_retorno_campo(rotulo, "ok", f"Vai usar o SIGEF{texto}")
                else:
                    _mostrar_retorno_campo(rotulo, "erro", "Use o ano com 4 números (ex: 2027), ou deixe vazio")
            elif chave == "numero_documento":
                if len(texto) > LIMITE_NUMERO_DOCUMENTO:
                    _mostrar_retorno_campo(
                        rotulo, "erro",
                        f"Tem {len(texto)} letras; o SIGEF aceita até {LIMITE_NUMERO_DOCUMENTO}",
                    )
                else:
                    _mostrar_retorno_campo(rotulo, "ok", f"Vai na CE como Número Documento: {texto}")
            elif chave == "linha_inicial":
                if texto.isdigit() and int(texto) >= 1:
                    _mostrar_retorno_campo(rotulo, "ok", f"A leitura começa na linha {int(texto)} do Excel")
                else:
                    _mostrar_retorno_campo(rotulo, "erro", "Use só o número da linha (ex: 37)")
            elif chave == "aba_planilha":
                _mostrar_retorno_campo(rotulo, "ok", f"Vai usar a aba \"{texto}\"")
            elif chave == "caminho_planilha":
                caminho = texto.strip('"')
                aba = textos.get("aba_planilha", "").strip()
                destino = f"aba \"{aba}\"" if aba else "a 1ª aba (nenhuma aba escolhida)"
                if os.path.isfile(caminho):
                    _mostrar_retorno_campo(
                        rotulo, "ok", f"Planilha escolhida: {os.path.basename(caminho)} › {destino}"
                    )
                elif caminho.lower().startswith(("http://", "https://")):
                    _mostrar_retorno_campo(
                        rotulo, "aviso",
                        f"Planilha na nuvem: {caminho} › {destino}. Ela precisa estar aberta no Excel.",
                    )
                else:
                    _mostrar_retorno_campo(
                        rotulo, "erro",
                        "Não achei esse arquivo. Escolha outra planilha na lista ou use 📂 Procurar arquivo.",
                    )

    # ------------------------------------------------------------------
    # Cancelar NL: motivo + observação (Parâmetros e Sem planilha)
    # ------------------------------------------------------------------
    def _montar_bloco_cancelar_nl(self, pai, motivo_salvo: str, observacao_salva: str, ao_mudar) -> dict:
        """
        Os 2 parâmetros do Cancelar NL, no mesmo desenho nas duas telas:
        o MOTIVO (lista dos motivos do SIGEF; também dá para digitar o
        código) e a OBSERVAÇÃO (vazia = o texto que o próprio SIGEF
        preenche ao escolher o motivo). `ao_mudar()` é chamado a cada
        alteração, para a tela atualizar o retorno visual.
        """
        ttk.Label(pai, text="📌  Motivo do cancelamento", style="Campo.TLabel").pack(anchor="w")
        codigo = cancelar_nl_cfg.motivo_ou_padrao(motivo_salvo) or cancelar_nl_cfg.MOTIVO_PADRAO
        var_motivo = tk.StringVar(value=cancelar_nl_cfg.rotulo_motivo(codigo, 110))
        combo = ttk.Combobox(
            pai, textvariable=var_motivo, values=cancelar_nl_cfg.rotulos_motivos(110),
        )
        combo.pack(fill="x", pady=(6, 4))
        combo.bind("<<ComboboxSelected>>", lambda _evento: ao_mudar())
        combo.bind("<KeyRelease>", lambda _evento: ao_mudar())
        retorno_motivo = _texto_ajuda_campo(pai, "")
        retorno_motivo.config(wraplength=900)
        retorno_motivo.pack(anchor="w")

        ttk.Label(pai, text="📝  Observação do cancelamento", style="Campo.TLabel").pack(anchor="w", pady=(14, 0))
        texto_observacao = tk.Text(pai, height=3, wrap="word")
        _estilizar_caixa_texto(texto_observacao)
        texto_observacao.insert("1.0", str(observacao_salva or ""))
        texto_observacao.pack(fill="x", pady=(6, 4))
        texto_observacao.bind("<KeyRelease>", lambda _evento: ao_mudar())
        retorno_observacao = _texto_ajuda_campo(pai, "")
        retorno_observacao.config(wraplength=900)
        retorno_observacao.pack(anchor="w")
        return {
            "var_motivo": var_motivo, "combo": combo, "retorno_motivo": retorno_motivo,
            "texto_observacao": texto_observacao, "retorno_observacao": retorno_observacao,
        }

    @staticmethod
    def _valores_bloco_cancelar_nl(bloco: dict) -> tuple:
        """(código do motivo, texto da observação, lista de erros). Motivo
        vazio = padrão (0014); um texto que não é código é erro."""
        digitado = bloco["var_motivo"].get().strip()
        codigo = cancelar_nl_cfg.motivo_ou_padrao(digitado)
        erros = []
        if not codigo:
            erros.append(
                "- Cancelar NL: o motivo precisa ser um código (ex: 0014) - escolha um da lista."
            )
        observacao = bloco["texto_observacao"].get("1.0", "end").strip()
        return codigo, observacao, erros

    def _conferir_bloco_cancelar_nl(self, bloco: dict, mes_referencia: str, processo: str) -> None:
        """Retorno visual (💡/✅/❗) do motivo e da observação do Cancelar NL."""
        codigo, observacao, erros = self._valores_bloco_cancelar_nl(bloco)
        if erros:
            _mostrar_retorno_campo(
                bloco["retorno_motivo"], "erro",
                "Não entendi o motivo. Escolha um da lista ou digite o código (ex: 0014).",
            )
        elif codigo in cancelar_nl_cfg.MOTIVOS_CANCELAMENTO_NL:
            _mostrar_retorno_campo(
                bloco["retorno_motivo"], "ok",
                f"Motivo {codigo}: {cancelar_nl_cfg.MOTIVOS_CANCELAMENTO_NL[codigo]}",
            )
        else:
            _mostrar_retorno_campo(
                bloco["retorno_motivo"], "aviso",
                f"Motivo {codigo}: não está na lista conhecida. A automação procura esse código nas "
                f"páginas da tabela de motivos do SIGEF.",
            )

        if not observacao:
            _mostrar_retorno_campo(
                bloco["retorno_observacao"], "dica",
                "Vazio = o programa usa o texto que o próprio SIGEF preenche ao escolher o motivo. "
                "Para usar um texto seu, escreva aqui ({mes} e {processo} são trocados sozinhos).",
            )
            return
        final = cancelar_nl_cfg.montar_observacao({
            cancelar_nl_cfg.CHAVE_OBSERVACAO: observacao,
            "mes_referencia": mes_referencia.strip() or "{mes}",
            "processo": processo.strip() or "{processo}",
        })
        _mostrar_retorno_campo(bloco["retorno_observacao"], "ok", f"Vai ficar assim no SIGEF: {final}")

    def _conferir_parametros_ordem_cronologica(self, textos: dict) -> None:
        """Retorno visual (💡/✅/❗) do motivo e do texto da PP Ordem Cronológica,
        com a prévia do texto final que irá para o SIGEF."""
        if not hasattr(self, "retorno_ordem_cron_justificativa"):
            return  # a aba ainda está sendo montada

        codigo = ordem_cron.normalizar_motivo(self.var_ordem_cron_motivo.get())
        if codigo:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_motivo, "ok",
                f"Motivo {codigo}: {ordem_cron.MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA[codigo]}",
            )
        else:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_motivo, "dica",
                "Escolha o motivo - é obrigatório para usar a PP Ordem Cronológica.",
            )

        texto_natureza = self.var_ordem_cron_natureza.get().strip()
        codigo_natureza = ordem_cron.normalizar_natureza(texto_natureza)
        if codigo_natureza:
            nome = ordem_cron.NATUREZAS_RENDIMENTO.get(codigo_natureza)
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_natureza, "ok",
                f"Natureza {codigo_natureza}" + (f": {nome}" if nome else " (confira se existe no SIGEF)")
                + ". O motivo de não retenção do IRRF será 9 - Outros.",
            )
        elif texto_natureza:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_natureza, "erro",
                "Use o código com 5 números (ex: 17099) ou escolha um da lista.",
            )
        else:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_natureza, "dica",
                "Escolha a natureza - é obrigatória para usar a PP Ordem Cronológica.",
            )

        modelo = self.texto_ordem_cron_justificativa.get("1.0", "end").strip()
        if not modelo:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_justificativa, "dica",
                f"Escreva a justificativa (até {ordem_cron.LIMITE_JUSTIFICATIVA} letras) - "
                f"é obrigatória para usar a PP Ordem Cronológica.",
            )
            return
        final = ordem_cron.montar_justificativa({
            ordem_cron.CHAVE_JUSTIFICATIVA: modelo,
            "mes_referencia": textos.get("mes_referencia", "").strip() or "{mes}",
            "processo": textos.get("processo", "").strip() or "{processo}",
        })
        if len(final) > ordem_cron.LIMITE_JUSTIFICATIVA:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_justificativa, "erro",
                f"Texto grande demais: {len(final)} letras (o SIGEF aceita até "
                f"{ordem_cron.LIMITE_JUSTIFICATIVA}). Encurte o texto.",
            )
        else:
            _mostrar_retorno_campo(
                self.retorno_ordem_cron_justificativa, "ok",
                f"Vai ficar assim no SIGEF ({len(final)} de {ordem_cron.LIMITE_JUSTIFICATIVA} letras): {final}",
            )

    # ------------------------------------------------------------------
    # Escolha da planilha (Com planilha): planilhas abertas no Excel -> aba
    # ------------------------------------------------------------------
    def _atualizar_lista_planilhas(self, selecionar_caminho: str = ""):
        """Procura as planilhas abertas no Excel (em segundo plano - o Excel
        pode demorar para responder) e mostra na lista."""
        if not hasattr(self, "lista_planilhas") or self._listando_planilhas:
            return
        self._listando_planilhas = True
        _mostrar_retorno_campo(self.guia_planilha, "dica", "Procurando as planilhas abertas no Excel...")

        def tarefa():
            try:
                abertas = listar_planilhas_abertas()
            except Exception:
                abertas = []
            self.root.after(0, lambda: self._mostrar_planilhas_abertas(abertas, selecionar_caminho))

        threading.Thread(target=tarefa, daemon=True).start()

    def _mostrar_planilhas_abertas(self, abertas: list, selecionar_caminho: str = ""):
        self._listando_planilhas = False
        self._planilhas_abertas = abertas
        nomes = [item["nome"] for item in abertas]
        self.lista_planilhas.delete(0, "end")
        for item in abertas:
            texto = item["nome"]
            if nomes.count(item["nome"]) > 1:  # mesmo nome em pastas diferentes
                texto += f"   ({os.path.dirname(item['caminho'])})"
            self.lista_planilhas.insert("end", texto)

        alvo = (selecionar_caminho or self.vars_parametros["caminho_planilha"].get()).strip().strip('"')
        indice = next(
            (i for i, item in enumerate(abertas) if alvo and _mesmo_caminho(item["caminho"], alvo)), None
        )
        if indice is not None:
            self.lista_planilhas.selection_set(indice)
            self.lista_planilhas.see(indice)
            self._carregar_abas(abertas[indice]["caminho"], self.vars_parametros["aba_planilha"].get().strip())
        else:
            self._caminho_abas_pedido = ""
            self.lista_abas.delete(0, "end")
            self._atualizar_guia_planilha()

    def _ao_escolher_planilha(self):
        selecao = self.lista_planilhas.curselection()
        if not selecao or selecao[0] >= len(self._planilhas_abertas):
            return
        caminho = self._planilhas_abertas[selecao[0]]["caminho"]
        anterior = self.vars_parametros["caminho_planilha"].get().strip().strip('"')
        if not (anterior and _mesmo_caminho(anterior, caminho)):
            self.vars_parametros["aba_planilha"].set("")  # outra planilha: a aba antiga não vale
        self.vars_parametros["caminho_planilha"].set(caminho)
        self._carregar_abas(caminho, self.vars_parametros["aba_planilha"].get().strip())

    def _carregar_abas(self, caminho: str, aba_preferida: str = "", abrir_se_preciso: bool = False):
        """Lista as abas da planilha (em segundo plano) na lista da direita."""
        self._caminho_abas_pedido = caminho
        self.lista_abas.delete(0, "end")
        _mostrar_retorno_campo(self.guia_planilha, "dica", "Lendo as abas da planilha...")

        def tarefa():
            try:
                abas = listar_abas(caminho, abrir_se_preciso)
            except Exception:
                abas = []
            self.root.after(0, lambda: self._mostrar_abas(caminho, abas, aba_preferida, abrir_se_preciso))

        threading.Thread(target=tarefa, daemon=True).start()

    def _mostrar_abas(self, caminho: str, abas: list, aba_preferida: str, planilha_foi_aberta: bool):
        if caminho != self._caminho_abas_pedido:
            return  # o usuário já escolheu outra planilha: resultado antigo
        self.lista_abas.delete(0, "end")
        for nome in abas:
            self.lista_abas.insert("end", nome)

        escolhida = next((i for i, nome in enumerate(abas) if aba_preferida and nome.lower() == aba_preferida.lower()), None)
        if escolhida is None and len(abas) == 1:
            escolhida = 0  # só existe uma aba: não há o que escolher
        if escolhida is not None:
            self.lista_abas.selection_set(escolhida)
            self.lista_abas.see(escolhida)
            self.vars_parametros["aba_planilha"].set(abas[escolhida])
        elif aba_preferida:
            self.vars_parametros["aba_planilha"].set("")  # a aba salva não existe mais nessa planilha
        self._atualizar_guia_planilha()

        if planilha_foi_aberta and abas:
            # O arquivo escolhido em "Procurar" acabou de ser aberto no Excel:
            # ele passa a aparecer (selecionado) na lista de abertas.
            self._atualizar_lista_planilhas(selecionar_caminho=caminho)

    def _ao_escolher_aba(self):
        selecao = self.lista_abas.curselection()
        if not selecao:
            return
        self.vars_parametros["aba_planilha"].set(self.lista_abas.get(selecao[0]))
        self._atualizar_guia_planilha()

    def _atualizar_guia_planilha(self):
        """A frase de cima do quadro: diz qual é o próximo passo."""
        caminho = self.vars_parametros["caminho_planilha"].get().strip()
        aba = self.vars_parametros["aba_planilha"].get().strip()
        if not caminho:
            if self._planilhas_abertas:
                _mostrar_retorno_campo(
                    self.guia_planilha, "dica",
                    "Clique na planilha com os dados das pessoas. Se ela não estiver na lista, clique "
                    "em Procurar arquivo.",
                )
            else:
                _mostrar_retorno_campo(
                    self.guia_planilha, "dica",
                    "Nenhuma planilha aberta no Excel. Abra a planilha e clique em Atualizar a lista, "
                    "ou clique em Procurar arquivo.",
                )
        elif not aba and self.lista_abas.size() > 1:
            _mostrar_retorno_campo(self.guia_planilha, "dica", "Agora clique na aba (folha) onde estão os dados.")
        else:
            _mostrar_retorno_campo(
                self.guia_planilha, "ok",
                "Planilha escolhida. Falta só clicar em \"🔌 Conectar planilha\" mais abaixo.",
            )

    def _procurar_planilha(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if not caminho:
            return
        caminho = os.path.normpath(caminho)
        anterior = self.vars_parametros["caminho_planilha"].get().strip().strip('"')
        if not (anterior and _mesmo_caminho(anterior, caminho)):
            self.vars_parametros["aba_planilha"].set("")
        self.vars_parametros["caminho_planilha"].set(caminho)
        # Abre a planilha no Excel (se ainda não estiver) só para ler as abas.
        self._carregar_abas(caminho, self.vars_parametros["aba_planilha"].get().strip(), abrir_se_preciso=True)

    def _salvar_parametros(self):
        # Data, processo e mês: se preenchidos, precisam estar num formato
        # que o SIGEF aceite - e são gravados JÁ padronizados (ex:
        # "30/06/2026" vira "30062026", "6/2026" vira "06/2026"), o mesmo
        # formato de sempre das automações. Vazio continua permitido.
        padronizados = {}
        erros = []
        titulos = {"data": "Data", "processo": "Processo", "mes_referencia": "Mês referência"}
        for chave, titulo in titulos.items():
            texto = self.vars_parametros[chave].get().strip()
            if not texto:
                padronizados[chave] = ""
                continue
            try:
                padronizados[chave], _ = padronizar_parametro_manual(chave, texto)
            except ValueError as erro:
                erros.append(f"- {titulo}: {erro}")
        numero_documento = self.vars_parametros["numero_documento"].get().strip()
        if len(numero_documento) > LIMITE_NUMERO_DOCUMENTO:
            erros.append(f"- Número Documento: tem {len(numero_documento)} letras; o SIGEF aceita até "
                         f"{LIMITE_NUMERO_DOCUMENTO}.")
        ano_sigef = self.vars_parametros["ano_sigef"].get().strip()
        if ano_sigef and not (ano_sigef.isdigit() and len(ano_sigef) == 4 and 2000 <= int(ano_sigef) <= 2100):
            erros.append("- Ano do SIGEF: use o ano com 4 números (ex: 2027), ou deixe vazio.")
        valores_observacoes, erros_observacoes = self._valores_observacoes(self.observacoes_planilha)
        erros.extend(erros_observacoes)

        # PP Ordem Cronológica: não é obrigatória para salvar (quem não usa
        # deixa vazio), mas um texto que passa do limite do SIGEF não é salvo.
        texto_natureza_oc = self.var_ordem_cron_natureza.get().strip()
        if texto_natureza_oc and not ordem_cron.normalizar_natureza(texto_natureza_oc):
            erros.append(
                "- PP Ordem Cronológica: a natureza do rendimento precisa ter 5 números (ex: 17099)."
            )
        justificativa_ordem_cron = self.texto_ordem_cron_justificativa.get("1.0", "end").strip()
        if justificativa_ordem_cron:
            final_ordem_cron = ordem_cron.montar_justificativa({
                ordem_cron.CHAVE_JUSTIFICATIVA: justificativa_ordem_cron,
                "mes_referencia": padronizados.get("mes_referencia", ""),
                "processo": padronizados.get("processo", ""),
            })
            if len(final_ordem_cron) > ordem_cron.LIMITE_JUSTIFICATIVA:
                erros.append(
                    f"- PP Ordem Cronológica: o texto da justificativa tem {len(final_ordem_cron)} "
                    f"letras e o SIGEF aceita até {ordem_cron.LIMITE_JUSTIFICATIVA}."
                )
        motivo_cancelar_nl, observacao_cancelar_nl, erros_cancelar_nl = self._valores_bloco_cancelar_nl(
            self.bloco_cancelar_nl_planilha
        )
        erros.extend(erros_cancelar_nl)
        if erros:
            messagebox.showwarning(NOME_APP, "Corrija antes de salvar (o que está com ❗):\n\n" + "\n".join(erros))
            return
        self.config.update(valores_observacoes)
        self.config[cancelar_nl_cfg.CHAVE_MOTIVO] = motivo_cancelar_nl
        self.config[cancelar_nl_cfg.CHAVE_OBSERVACAO] = observacao_cancelar_nl
        self.config[ordem_cron.CHAVE_MOTIVO] = ordem_cron.normalizar_motivo(self.var_ordem_cron_motivo.get())
        self.config[ordem_cron.CHAVE_JUSTIFICATIVA] = justificativa_ordem_cron
        self.config[ordem_cron.CHAVE_NATUREZA] = ordem_cron.normalizar_natureza(texto_natureza_oc)

        for chave, var in self.vars_parametros.items():
            if chave in ("linha_inicial", "caminho_planilha", "aba_planilha"):
                continue  # a planilha é gravada pelo "Conectar planilha"
            valor = var.get().strip()
            if chave in padronizados:
                self.config[chave] = padronizados[chave]
            else:
                self.config[chave] = valor

        salvar_configuracoes(self.config)
        for chave, valor in padronizados.items():
            self.vars_parametros[chave].set(valor)
        log_sucesso("Parâmetros atualizados com sucesso!")

    # ------------------------------------------------------------------
    # ABA: COLUNAS RETRÁTEIS
    # ------------------------------------------------------------------
    def _montar_aba_colunas(self):
        # Barra de botões FIXA embaixo (sempre visível, mesmo rolando a lista).
        botoes = ttk.Frame(self.aba_colunas)
        botoes.pack(side="bottom", fill="x", pady=(10, 0))
        frame_interno = _criar_area_rolavel(self.aba_colunas)

        _criar_cabecalho_aba(
            frame_interno,
            "🧱  Colunas Retráteis",
            "Diz ao programa em qual coluna (letra) do Excel está cada informação. "
            "Se você não sabe o que é isso, não precisa mexer: já vem pronto.",
            passos=[
                "Abra sua planilha e veja a letra de cada coluna (A, B, C...).",
                "Escreva aqui a letra certa de cada informação. Passe o mouse na caixa para ver "
                "a explicação completa.",
                "Duas informações não podem ficar na mesma letra: se isso acontecer, a caixa fica "
                "vermelha e o botão de salvar trava até corrigir.",
                "Clique em \"💾 Salvar colunas\". Se errar, \"↩ Voltar ao padrão de fábrica\" "
                "desfaz tudo.",
            ],
        )

        colunas_atuais = self.config.get("colunas")
        if not isinstance(colunas_atuais, dict):
            colunas_atuais = dict(COLUNAS_PADRAO)

        grupos = [
            ("👤  Dados da pessoa e do pagamento", CAMPOS_COLUNAS_BASICAS),
            ("📄  Números gerados pelo SIGEF (CE → NL → PP → OB)", CAMPOS_COLUNAS_ENCADEADAS),
            ("📝  Mensagens e conferências", CAMPOS_COLUNAS_AVANCADAS),
        ]

        for titulo, campos in grupos:
            grupo_frame = Cartao(frame_interno, text=titulo, padding=12)
            grupo_frame.pack(fill="x", pady=(0, 18))
            for indice, (chave, rotulo, padrao) in enumerate(campos):
                # 2 colunas lado a lado: fica mais curto e fácil de comparar.
                linha, coluna = divmod(indice, 2)
                bloco = ttk.Frame(grupo_frame)
                bloco.grid(row=linha, column=coluna, sticky="w", padx=(0 if coluna == 0 else 40, 0), pady=5)
                ttk.Label(bloco, text=NOMES_CURTOS_COLUNAS.get(chave, rotulo), width=26).pack(side="left")
                valor_atual = str(colunas_atuais.get(chave) or padrao).strip().upper()
                var = tk.StringVar(value=valor_atual)
                var.trace_add("write", lambda *_args: self._revalidar_colunas())
                entrada = ttk.Entry(bloco, textvariable=var, width=5, justify="center")
                entrada.pack(side="left", padx=(8, 10))
                ttk.Label(bloco, text=f"padrão: {padrao}", style="Dica.TLabel").pack(side="left")
                Dica(entrada, f"{rotulo}\n\nPadrão de fábrica: coluna {padrao}.")
                self.vars_colunas[chave] = var
                self.entradas_colunas[chave] = entrada

        self.rotulo_colisao_colunas = ttk.Label(botoes, text="", style="Erro.TLabel", wraplength=560, justify="left")
        self.rotulo_colisao_colunas.pack(side="left")
        botao_restaurar = ttk.Button(botoes, text="↩  Voltar ao padrão de fábrica", command=self._restaurar_colunas_padrao)
        botao_restaurar.pack(side="right", padx=(0, 10))
        Dica(botao_restaurar, "Coloca de volta as letras originais (B, D, E, F, G, H, I, J, K, L, M, N). "
                              "Só vale depois de clicar em \"💾 Salvar colunas\".")
        self.botao_salvar_colunas = ttk.Button(
            botoes, text="💾  Salvar colunas", style="Principal.TButton", command=self._salvar_colunas,
        )
        self.botao_salvar_colunas.pack(side="right", padx=(0, 10))

        self._revalidar_colunas()

    def _colunas_propostas(self) -> dict:
        return {chave: var.get().strip().upper() for chave, var in self.vars_colunas.items()}

    def _revalidar_colunas(self):
        propostas = self._colunas_propostas()
        colisoes = _detectar_colisoes(propostas)

        chaves_em_conflito = set()
        for _letra, itens in colisoes.items():
            chaves_em_conflito.update(chave for chave, _rotulo in itens)

        for chave, entrada in self.entradas_colunas.items():
            estilo = ESTILO_ENTRADA_CONFLITO if chave in chaves_em_conflito else ESTILO_ENTRADA_NORMAL
            entrada.configure(style=estilo)

        if colisoes:
            partes = [
                f"coluna {letra}: {', '.join(rotulo for _c, rotulo in itens)}"
                for letra, itens in colisoes.items()
            ]
            self.rotulo_colisao_colunas.config(
                text="❗  Letra repetida - corrija antes de salvar: " + " | ".join(partes)
            )
            self.botao_salvar_colunas.config(state="disabled")
        else:
            self.rotulo_colisao_colunas.config(text="")
            self.botao_salvar_colunas.config(state="normal")

    def _salvar_colunas(self):
        propostas = self._colunas_propostas()
        if _detectar_colisoes(propostas):
            messagebox.showerror(NOME_APP, "Ainda há colunas duplicadas. Corrija antes de salvar.")
            return

        for chave, letra in propostas.items():
            if not letra:
                messagebox.showerror(NOME_APP, "Nenhuma coluna pode ficar vazia.")
                return

        self.config["colunas"] = propostas
        salvar_configuracoes(self.config)
        aplicar_colunas(propostas)
        log_sucesso("Colunas atualizadas com sucesso!")

    def _restaurar_colunas_padrao(self):
        resposta = messagebox.askyesno(
            NOME_APP, "Isso volta TODAS as colunas para o padrão de fábrica. Confirma?"
        )
        if not resposta:
            return
        for chave, var in self.vars_colunas.items():
            var.set(COLUNAS_PADRAO[chave])
        # As mudanças acima só ficam valendo de verdade quando o usuário
        # clicar em "Salvar colunas" - mesma confirmação em duas etapas do
        # menu de terminal.

    # ------------------------------------------------------------------
    # ABA: ESTATÍSTICAS
    #
    # Ao lado da aba "Colunas Retráteis": tempo economizado com a
    # automação (frente a uma estimativa de tempo manual, ajustável nesta
    # própria aba) e como esse tempo se comporta em função do número de
    # itens a processar - dados pensados para embasar um estudo de
    # implementação de automações em larga escala na secretaria, e não só
    # o uso individual do Amigo. Os números vêm do mesmo historico.json da
    # aba "Relatório" (via `amigo.estatisticas`), então nenhuma automação
    # precisa gravar nada diferente do que já grava hoje.
    # ------------------------------------------------------------------
    def _montar_aba_estatisticas(self):
        conteudo = _criar_area_rolavel(self.aba_estatisticas)

        _criar_cabecalho_aba(
            conteudo,
            "📊  Estatísticas",
            "Quanto tempo a automação já economizou, comparado a fazer tudo à mão - e quanto "
            "tempo levaria se o volume crescesse.",
            passos=[
                "Escolha o período: \"Todo o período\" ou um mês.",
                "O tempo da automação é medido de verdade, sozinho, a cada execução.",
                "O tempo \"à mão\" é uma estimativa: ajuste os minutos por item conforme a "
                "realidade do seu setor e clique em \"💾 Salvar estimativas\".",
                "Veja nos quadros o total economizado e, embaixo, a projeção para volumes maiores "
                "(útil para planejar o uso em toda a secretaria).",
            ],
        )

        # ---- período ----
        topo = ttk.Frame(conteudo)
        topo.pack(fill="x", pady=(0, 22))
        ttk.Label(topo, text="📆  Período:", style="Subtitulo.TLabel").pack(side="left", padx=(0, 10))
        self.var_periodo_estatisticas = tk.StringVar()
        self.combo_periodo_estatisticas = ttk.Combobox(
            topo, textvariable=self.var_periodo_estatisticas, state="readonly", width=16,
        )
        self.combo_periodo_estatisticas.pack(side="left")
        self.combo_periodo_estatisticas.bind(
            "<<ComboboxSelected>>", lambda _evento: self._atualizar_estatisticas()
        )
        ttk.Button(topo, text="🔄  Atualizar", command=self._atualizar_estatisticas).pack(side="left", padx=(10, 0))

        # ---- tempo manual estimado (editável) ----
        frame_tempos = Cartao(
            conteudo, text="✋  Quanto tempo leva fazer 1 item à mão (sem o Seduc pag)", padding=12,
        )
        frame_tempos.pack(fill="x", pady=(0, 22))
        tempos_atuais = obter_tempos_manuais(self.config)
        for coluna, categoria in enumerate(CATEGORIAS_ESTATISTICAS):
            bloco_categoria = ttk.Frame(frame_tempos)
            bloco_categoria.grid(row=0, column=coluna, padx=(0 if coluna == 0 else 16, 0), sticky="w")
            ttk.Label(bloco_categoria, text=categoria, style="Campo.TLabel").pack(anchor="w")
            var = tk.StringVar(value=f"{tempos_atuais.get(categoria, 0):.1f}")
            entrada_tempo = ttk.Entry(bloco_categoria, textvariable=var, width=8, justify="center")
            entrada_tempo.pack(anchor="w", pady=(2, 0))
            Dica(entrada_tempo, f"Quantos minutos uma pessoa leva para fazer 1 {categoria} à mão no SIGEF "
                                "(abrir a tela, digitar, conferir e confirmar). Pode usar vírgula: 2,5.")
            ttk.Label(bloco_categoria, text="minutos", style="Dica.TLabel").pack(anchor="w")
            self.vars_tempos_manuais[categoria] = var
        frame_tempos.columnconfigure(len(CATEGORIAS_ESTATISTICAS), weight=1)
        ttk.Button(
            frame_tempos, text="💾  Salvar estimativas", command=self._salvar_tempos_manuais,
        ).grid(row=0, column=len(CATEGORIAS_ESTATISTICAS), padx=(20, 0), sticky="e")

        # ---- cartões-resumo (totais do período) ----
        frame_cartoes = ttk.Frame(conteudo)
        frame_cartoes.pack(fill="x", pady=(0, 22))
        # Chave interna (usada em `_atualizar_estatisticas`) -> nome curto na tela.
        titulos_cartoes = {
            "Itens processados": "📦  Itens feitos", "Tempo com automação": "🤖  Com automação",
            "Tempo manual estimado": "✋  À mão (estimado)", "Tempo economizado": "🎉  Economizado",
        }
        for indice, titulo in enumerate(
            ["Itens processados", "Tempo com automação", "Tempo manual estimado", "Tempo economizado"]
        ):
            cartao = Cartao(frame_cartoes)
            cartao.grid(row=0, column=indice, sticky="nsew", padx=(0 if indice == 0 else 16, 0))
            frame_cartoes.columnconfigure(indice, weight=1, uniform="kpi")
            ttk.Label(cartao, text=titulos_cartoes[titulo], style="Campo.TLabel").pack(anchor="w", pady=(0, 8))
            rotulo_valor = ttk.Label(cartao, text="-", style="NumeroGrande.TLabel")
            rotulo_valor.pack(anchor="w")
            rotulo_extra = ttk.Label(cartao, text="", style="Dica.TLabel", wraplength=230, justify="left")
            rotulo_extra.pack(anchor="w", pady=(6, 0))
            self.cartoes_estatisticas[titulo] = (rotulo_valor, rotulo_extra)

        # ---- detalhamento por categoria ----
        frame_categorias = Cartao(conteudo, text="🧾  Economia por tipo de automação", padding=12)
        frame_categorias.pack(fill="x", pady=(0, 22))
        cabecalho_categorias = ttk.Frame(frame_categorias)
        cabecalho_categorias.pack(fill="x")
        for coluna, titulo in enumerate(
            ["Categoria", "Itens", "Com automação", "À mão (estim.)", "Economizado", "Economia"]
        ):
            ttk.Label(
                cabecalho_categorias, text=titulo, style="Campo.TLabel", width=15,
            ).grid(row=0, column=coluna, sticky="w", padx=4, pady=(0, 8))
        self.frame_linhas_estatisticas = ttk.Frame(frame_categorias)
        self.frame_linhas_estatisticas.pack(fill="x")

        # ---- projeção para larga escala ----
        frame_projecao = Cartao(
            conteudo,
            text="🚀  E se o volume crescesse? (projeção)",
            padding=12,
        )
        frame_projecao.pack(fill="x", pady=(0, 22))
        ttk.Label(
            frame_projecao,
            text="Estimativa para volumes maiores (por exemplo, a secretaria inteira usando), "
                 "mantendo a velocidade média já medida nas execuções reais do período escolhido.",
            style="Dica.TLabel", wraplength=1000, justify="left",
        ).pack(anchor="w", pady=(0, 10))
        cabecalho_projecao = ttk.Frame(frame_projecao)
        cabecalho_projecao.pack(fill="x")
        for coluna, titulo in enumerate(
            ["Itens", "Tempo automatizado", "Tempo manual (est.)", "Tempo economizado"]
        ):
            ttk.Label(
                cabecalho_projecao, text=titulo, style="Campo.TLabel", width=20,
            ).grid(row=0, column=coluna, sticky="w", padx=4, pady=(0, 8))
        self.frame_linhas_projecao = ttk.Frame(frame_projecao)
        self.frame_linhas_projecao.pack(fill="x")

        self._atualizar_estatisticas()

    def _salvar_tempos_manuais(self):
        novos_tempos = {}
        for categoria, var in self.vars_tempos_manuais.items():
            texto = var.get().strip().replace(",", ".")
            try:
                novos_tempos[categoria] = max(0.0, float(texto)) if texto else 0.0
            except ValueError:
                messagebox.showerror(
                    NOME_APP,
                    f"O tempo manual de '{categoria}' precisa ser um número (ex: 3 ou 3.5).",
                )
                return
        salvar_tempos_manuais(self.config, novos_tempos)
        log_sucesso("Estimativas de tempo manual atualizadas.")
        self._atualizar_estatisticas()

    def _popular_periodos_estatisticas(self):
        """Preenche o seletor de período com 'Todo o período' + os meses
        que já têm alguma execução registrada - mesmo esquema do seletor
        de mês da aba Relatório (`_popular_meses_relatorio`), preservando
        a seleção do usuário quando ela continua existindo na lista."""
        selecao_atual = self.var_periodo_estatisticas.get()
        periodos = ["Todo o período"] + meses_disponiveis()
        self.combo_periodo_estatisticas["values"] = periodos
        if selecao_atual in periodos:
            self.var_periodo_estatisticas.set(selecao_atual)
        else:
            self.var_periodo_estatisticas.set(periodos[0])

    def _atualizar_estatisticas(self):
        """Recarrega a aba Estatísticas a partir do histórico em disco,
        para o período escolhido. Chamada ao abrir a aba, ao trocar de
        período, no botão 'Atualizar' e automaticamente assim que
        qualquer automação termina (ver `_executar_automacao`) - mesmo
        padrão da aba Relatório (`_atualizar_relatorio`)."""
        if not hasattr(self, "var_periodo_estatisticas"):
            return  # aba ainda não foi montada

        self._popular_periodos_estatisticas()
        periodo = self.var_periodo_estatisticas.get() or "Todo o período"
        dados = calcular_estatisticas(periodo, self.config)
        totais = dados["totais"]

        def texto_percentual(valor):
            sinal = "+" if valor >= 0 else ""
            return f"{sinal}{valor:.0f}%"

        if "Itens processados" in self.cartoes_estatisticas:
            rotulo_valor, rotulo_extra = self.cartoes_estatisticas["Itens processados"]
            rotulo_valor.config(text=str(totais["processados"]))
            rotulo_extra.config(text=f"{totais['execucoes']} execução(ões)")
        if "Tempo com automação" in self.cartoes_estatisticas:
            rotulo_valor, rotulo_extra = self.cartoes_estatisticas["Tempo com automação"]
            rotulo_valor.config(text=formatar_duracao(totais["duracao_automacao_segundos"]))
            rotulo_extra.config(
                text=(
                    f"{formatar_duracao(totais['segundos_por_item_automacao'])}/item"
                    if totais["processados"] else "-"
                )
            )
        if "Tempo manual estimado" in self.cartoes_estatisticas:
            rotulo_valor, rotulo_extra = self.cartoes_estatisticas["Tempo manual estimado"]
            rotulo_valor.config(text=formatar_duracao(totais["duracao_manual_segundos"]))
            rotulo_extra.config(text="se feito à mão, com as estimativas acima")
        if "Tempo economizado" in self.cartoes_estatisticas:
            rotulo_valor, rotulo_extra = self.cartoes_estatisticas["Tempo economizado"]
            estilo = "NumeroGrandeOk.TLabel" if totais["tempo_economizado_segundos"] >= 0 else "Erro.TLabel"
            _configurar(
                rotulo_valor, text=formatar_duracao(abs(totais["tempo_economizado_segundos"])), style=estilo,
            )
            rotulo_extra.config(text=f"{texto_percentual(totais['percentual_economia'])} frente ao manual")

        for widget in self.frame_linhas_estatisticas.winfo_children():
            widget.destroy()
        for linha, categoria in enumerate(CATEGORIAS_ESTATISTICAS):
            bloco = dados["por_categoria"][categoria]
            valores = [
                categoria,
                str(bloco["processados"]),
                formatar_duracao(bloco["duracao_automacao_segundos"]),
                formatar_duracao(bloco["duracao_manual_segundos"]),
                formatar_duracao(abs(bloco["tempo_economizado_segundos"])),
                texto_percentual(bloco["percentual_economia"]) if bloco["processados"] else "-",
            ]
            for coluna, valor in enumerate(valores):
                ttk.Label(
                    self.frame_linhas_estatisticas, text=valor, style="Instrucao.TLabel", width=15,
                ).grid(row=linha, column=coluna, sticky="w", padx=4, pady=2)

        for widget in self.frame_linhas_projecao.winfo_children():
            widget.destroy()
        for linha, bloco in enumerate(dados["projecao"]):
            valores = [
                f"{bloco['itens']:,}".replace(",", "."),
                formatar_duracao(bloco["tempo_automatizado_segundos"]),
                formatar_duracao(bloco["tempo_manual_segundos"]),
                formatar_duracao(bloco["tempo_economizado_segundos"]),
            ]
            for coluna, valor in enumerate(valores):
                ttk.Label(
                    self.frame_linhas_projecao, text=valor, style="Instrucao.TLabel", width=20,
                ).grid(row=linha, column=coluna, sticky="w", padx=4, pady=3)
        _ajustar_cartoes(self.frame_linhas_estatisticas)
        _ajustar_cartoes(self.frame_linhas_projecao)

    # ------------------------------------------------------------------
    # ABA: RELATÓRIO
    #
    # Mostra quantas CE/NL/PP/OB foram feitas num mês escolhido pelo
    # usuário e quanto tempo cada uma levou, a partir do histórico salvo
    # em `amigo.relatorio` (historico.json) - 1 registro por automação
    # executada, gravado automaticamente pela aba "Automações"
    # (`_executar_automacao`), com sucesso ou com erro. Os dados ficam
    # guardados no disco, então continuam disponíveis mesmo depois de
    # fechar e reabrir o programa.
    # ------------------------------------------------------------------
    def _montar_aba_relatorio(self):
        conteudo = _criar_area_rolavel(self.aba_relatorio)

        _criar_cabecalho_aba(
            conteudo,
            "📅  Relatório do mês",
            "Quantas CE, NL, PP e OB foram feitas no mês escolhido e quanto tempo levaram. "
            "Fica guardado neste computador, mesmo depois de fechar o programa.",
        )

        topo = ttk.Frame(conteudo)
        topo.pack(fill="x", pady=(0, 22))
        ttk.Label(topo, text="📆  Mês:", style="Subtitulo.TLabel").pack(side="left", padx=(0, 10))
        self.var_mes_relatorio = tk.StringVar()
        self.combo_mes_relatorio = ttk.Combobox(
            topo, textvariable=self.var_mes_relatorio, state="readonly", width=10,
        )
        self.combo_mes_relatorio.pack(side="left")
        self.combo_mes_relatorio.bind("<<ComboboxSelected>>", lambda _evento: self._atualizar_relatorio())
        ttk.Button(topo, text="🔄  Atualizar", command=self._atualizar_relatorio).pack(side="left", padx=(10, 0))

        # ---- Resumo do mês: 1 "cartão" por categoria (CE / NL / PP / OB) ----
        frame_resumo = ttk.Frame(conteudo)
        frame_resumo.pack(fill="x", pady=(0, 6), padx=2)
        self.cartoes_relatorio = {}
        for indice, categoria in enumerate(CATEGORIAS_PRINCIPAIS):
            cartao = Cartao(frame_resumo, text=f"📄  {categoria}", padding=12)
            cartao.grid(row=0, column=indice, sticky="nsew", padx=(0 if indice == 0 else 16, 0))
            frame_resumo.columnconfigure(indice, weight=1)
            rotulo_quantidade = ttk.Label(cartao, text="0 feita(s)", style="Subtitulo.TLabel")
            rotulo_quantidade.pack(anchor="w")
            rotulo_tempo = ttk.Label(cartao, text="Tempo total: -", style="Instrucao.TLabel")
            rotulo_tempo.pack(anchor="w", pady=(6, 0))
            rotulo_media = ttk.Label(cartao, text="Média por item: -", style="Instrucao.TLabel")
            rotulo_media.pack(anchor="w")
            self.cartoes_relatorio[categoria] = (rotulo_quantidade, rotulo_tempo, rotulo_media)

        self.rotulo_resumo_relatorio = ttk.Label(conteudo, text="", style="Instrucao.TLabel")
        self.rotulo_resumo_relatorio.pack(anchor="w", pady=(10, 18), padx=2)

        # ---- Detalhamento: 1 linha por automação (CE, Raspar CE, NL...) ----
        frame_detalhe = Cartao(conteudo, text="🧾  Detalhe de cada automação", padding=12)
        frame_detalhe.pack(fill="x", pady=(0, 22))

        cabecalho = ttk.Frame(frame_detalhe)
        cabecalho.pack(fill="x")
        titulos_colunas = ["Automação", "Execuções", "Itens processados", "Tempo total", "Média por item"]
        for coluna, titulo in enumerate(titulos_colunas):
            ttk.Label(
                cabecalho, text=titulo, style="Campo.TLabel", width=18 if coluna == 0 else 16,
            ).grid(row=0, column=coluna, sticky="w", padx=4, pady=(0, 8))

        self.frame_linhas_relatorio = ttk.Frame(frame_detalhe)
        self.frame_linhas_relatorio.pack(fill="x")

        self._atualizar_relatorio()

    def _popular_meses_relatorio(self):
        """Preenche o seletor de mês com os meses que já têm alguma
        execução registrada (mais o mês atual), preservando a seleção do
        usuário quando ela continua existindo na lista."""
        selecao_atual = self.var_mes_relatorio.get()
        meses = meses_disponiveis()
        self.combo_mes_relatorio["values"] = meses
        if selecao_atual in meses:
            self.var_mes_relatorio.set(selecao_atual)
        elif meses:
            self.var_mes_relatorio.set(meses[0])

    def _atualizar_relatorio(self):
        """Recarrega o resumo do mês escolhido a partir do histórico em
        disco. Chamada ao abrir a aba, ao trocar de mês, no botão
        'Atualizar' e automaticamente assim que qualquer automação
        termina (ver `_executar_automacao`)."""
        if not hasattr(self, "var_mes_relatorio"):
            return  # aba ainda não foi montada

        self._popular_meses_relatorio()
        mes_ano = self.var_mes_relatorio.get() or datetime.now().strftime("%m/%Y")
        resumo = resumo_mes(mes_ano)

        for categoria, (rotulo_qtd, rotulo_tempo, rotulo_media) in self.cartoes_relatorio.items():
            bloco = resumo["categorias"].get(categoria, {})
            processados = bloco.get("processados", 0)
            rotulo_qtd.config(text=f"{processados} feita(s)")
            rotulo_tempo.config(
                text=f"Tempo total: {formatar_duracao(bloco.get('duracao_total_segundos', 0))}"
            )
            rotulo_media.config(
                text=(
                    f"Média por item: {formatar_duracao(bloco.get('duracao_media_segundos', 0))}"
                    if processados else "Média por item: -"
                )
            )

        if resumo["total_execucoes"]:
            self.rotulo_resumo_relatorio.config(
                text=f"{resumo['total_execucoes']} automação(ões) executada(s) em {resumo['mes_ano']} "
                     "no total (inclui as etapas de conferência/raspagem, detalhadas abaixo)."
            )
        else:
            self.rotulo_resumo_relatorio.config(
                text=f"Nenhuma automação foi executada em {resumo['mes_ano']} ainda."
            )

        for widget in self.frame_linhas_relatorio.winfo_children():
            widget.destroy()

        detalhamento_por_programa = {item["programa"]: item for item in resumo["detalhamento"]}
        nomes_programas = [nome for _numero, (nome, _funcao) in sorted(PROGRAMAS.items())]
        bloco_vazio = {"execucoes": 0, "processados": 0, "duracao_total_segundos": 0, "duracao_media_segundos": 0}
        for linha, nome_programa in enumerate(nomes_programas):
            bloco = detalhamento_por_programa.get(nome_programa, bloco_vazio)
            valores = [
                nome_programa,
                str(bloco["execucoes"]),
                str(bloco["processados"]),
                formatar_duracao(bloco["duracao_total_segundos"]),
                formatar_duracao(bloco["duracao_media_segundos"]) if bloco["processados"] else "-",
            ]
            for coluna, valor in enumerate(valores):
                ttk.Label(
                    self.frame_linhas_relatorio, text=valor, style="Instrucao.TLabel",
                    width=18 if coluna == 0 else 16,
                ).grid(row=linha, column=coluna, sticky="w", padx=4, pady=3)
        _ajustar_cartoes(self.frame_linhas_relatorio)


    # ------------------------------------------------------------------
    # TELA: ACESSIBILIDADE
    #
    # Tamanho das letras, alto contraste e contorno de foco do teclado
    # (amigo/acessibilidade.py). Valem ao abrir o programa de novo - o
    # botão "Salvar e reabrir" faz isso sozinho quando nada está rodando.
    # ------------------------------------------------------------------
    ATALHOS_TECLADO = [
        ("Ctrl + 1 a 8", "Ir para a tela do menu (1 = Início, 2 = Com planilha, ... na ordem do menu)"),
        ("Ctrl + M", "Abrir / fechar o painel de mensagens"),
        ("F1", "Mostrar esta lista de atalhos"),
        ("Tab / Shift + Tab", "Passar para o próximo / voltar ao anterior botão ou campo"),
        ("Enter ou Espaço", "Apertar o botão que está com o contorno destacado"),
        ("Esc", "Na conferência antes de rodar: corrigir (não roda nada)"),
    ]

    def _ligar_atalhos_teclado(self):
        chaves = [chave for _grupo, chave, _texto, _dica in self.MENU_LATERAL]
        for indice, chave in enumerate(chaves[:9], start=1):
            self.root.bind_all(f"<Control-Key-{indice}>", lambda _e, c=chave: self._ir_para_pagina(c))
        self.root.bind_all("<Control-m>", lambda _e: self._alternar_gaveta_teclado())
        self.root.bind_all("<Control-M>", lambda _e: self._alternar_gaveta_teclado())
        self.root.bind_all("<F1>", lambda _e: self._mostrar_atalhos())
        # Enter aperta o botão que está com o foco (antes só o Espaço fazia isso).
        for sequencia in ("<Return>", "<KP_Enter>"):
            self.root.bind_class("TButton", sequencia, self._enter_no_botao)

    @staticmethod
    def _enter_no_botao(evento):
        try:
            evento.widget.invoke()
        except tk.TclError:
            pass
        return "break"

    def _ir_para_pagina(self, chave):
        if self.root.grab_current() is not None:
            return "break"  # uma janela de conferência está aberta
        self._mostrar_pagina(chave)
        botao, _marca = self.itens_menu.get(chave, (None, None))
        if botao is not None:
            botao.focus_set()  # o foco vai junto, para continuar pelo teclado
        return "break"

    def _alternar_gaveta_teclado(self):
        if self.root.grab_current() is None:
            self._alternar_gaveta()
            if self.gaveta_aberta:
                self.texto_log.focus_set()
        return "break"

    def _mostrar_atalhos(self):
        if self.root.grab_current() is not None:
            return "break"
        messagebox.showinfo(
            f"{NOME_APP} - Atalhos de teclado",
            "\n".join(f"{tecla}:  {o_que}" for tecla, o_que in self.ATALHOS_TECLADO),
        )
        return "break"

    def _montar_aba_acessibilidade(self):
        conteudo = _criar_area_rolavel(self.aba_acessibilidade)
        _criar_cabecalho_aba(
            conteudo,
            "♿  Acessibilidade",
            "Deixe a tela mais fácil de ler e de usar só pelo teclado. As mudanças valem ao "
            "abrir o Seduc pag de novo (o botão abaixo já reabre para você).",
            passos=[
                "Escolha o tamanho das letras.",
                "Ligue o alto contraste se as cores atuais forem difíceis de distinguir.",
                "Deixe o contorno de foco ligado para ver onde está o teclado ao usar Tab.",
                "Clique em \"💾 Salvar e reabrir\".",
            ],
        )
        prefs = acessibilidade.preferencias(self.config)

        cartao_texto = Cartao(conteudo, text="🔠  Tamanho das letras")
        cartao_texto.pack(fill="x", pady=(0, 22))
        self.var_tamanho_texto = tk.IntVar(value=prefs["tamanho_texto"])
        for tamanho in acessibilidade.TAMANHOS_TEXTO:
            ttk.Radiobutton(
                cartao_texto, text=acessibilidade.NOMES_TAMANHOS[tamanho],
                value=tamanho, variable=self.var_tamanho_texto,
            ).pack(anchor="w")

        cartao_cores = Cartao(conteudo, text="🌓  Cores e foco")
        cartao_cores.pack(fill="x", pady=(0, 22))
        self.var_alto_contraste = tk.BooleanVar(value=prefs["alto_contraste"])
        self.var_foco_visivel = tk.BooleanVar(value=prefs["foco_visivel"])
        ttk.Checkbutton(cartao_cores, text="Alto contraste (fundo preto, letras brancas, destaque amarelo)",
                        variable=self.var_alto_contraste).pack(anchor="w")
        ttk.Checkbutton(cartao_cores, text="Contorno bem visível em quem está com o foco do teclado",
                        variable=self.var_foco_visivel).pack(anchor="w")

        cartao_atalhos = Cartao(conteudo, text="⌨  Atalhos de teclado")
        cartao_atalhos.pack(fill="x", pady=(0, 22))
        grade = ttk.Frame(cartao_atalhos)
        grade.pack(fill="x")
        for linha, (tecla, o_que) in enumerate(self.ATALHOS_TECLADO):
            ttk.Label(grade, text=tecla, style="Campo.TLabel").grid(row=linha, column=0, sticky="nw",
                                                                    padx=(0, 24), pady=3)
            rotulo = ttk.Label(grade, text=o_que, wraplength=px(560), justify="left")
            rotulo._quebra_automatica = True  # quebra fixa: cabe na coluna da direita
            rotulo.grid(row=linha, column=1, sticky="w", pady=3)

        barra = ttk.Frame(conteudo)
        barra.pack(fill="x")
        ttk.Button(barra, text="💾  Salvar e reabrir", style="Principal.TButton",
                   command=self._salvar_acessibilidade).pack(side="left")
        self.rotulo_acessibilidade = ttk.Label(barra, text="", style="Instrucao.TLabel")
        self.rotulo_acessibilidade.pack(side="left", padx=(16, 0))

    def _salvar_acessibilidade(self):
        self.config[acessibilidade.CHAVE_CONFIG] = acessibilidade.preferencias({
            acessibilidade.CHAVE_CONFIG: {
                "tamanho_texto": self.var_tamanho_texto.get(),
                "alto_contraste": self.var_alto_contraste.get(),
                "foco_visivel": self.var_foco_visivel.get(),
            }
        })
        salvar_configuracoes(self.config)
        log_sucesso("Preferências de acessibilidade salvas.")
        if self.automacao_em_andamento or self.itens_manual_resultados:
            _configurar(self.rotulo_acessibilidade, style="Aviso.TLabel",
                        text="✅  Salvo. Feche e abra o Seduc pag quando terminar o que está fazendo para aplicar.")
            return
        if not messagebox.askyesno(NOME_APP, "Preferências salvas.\n\nReabrir o Seduc pag agora para aplicar?"):
            _configurar(self.rotulo_acessibilidade, style="Sucesso.TLabel",
                        text="✅  Salvo. Vale na próxima vez que o Seduc pag abrir.")
            return
        self._reabrir_programa()

    def _reabrir_programa(self):
        import subprocess
        ambiente = dict(os.environ)
        if getattr(sys, "frozen", False):
            # Amigo.exe (PyInstaller): a nova cópia precisa ser independente
            # desta (senão usaria a pasta temporária que esta apaga ao fechar).
            ambiente["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
            comando = [sys.executable]
        else:
            raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            comando = [sys.executable, os.path.join(raiz, "main_gui.py")]
        try:
            subprocess.Popen(comando, env=ambiente, close_fds=True)
        except Exception:
            _configurar(self.rotulo_acessibilidade, style="Aviso.TLabel",
                        text="✅  Salvo. Não consegui reabrir sozinho - feche e abra o Seduc pag.")
            return
        remover_ouvinte(self._receber_log)
        self.root.destroy()

def _ativar_nitidez_windows() -> None:
    """
    Avisa o Windows que o programa sabe desenhar na resolução real da tela.
    Sem isso, com a tela em 125%/150% (comum em notebooks), o Windows
    desenha o programa pequeno e depois "estica" a imagem - e tudo fica
    borrado/embaçado assim que a janela abre. Precisa rodar ANTES de criar
    a janela. Em outros sistemas não faz nada.
    """
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # nítido na resolução do monitor principal
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()  # Windows mais antigo
        except Exception:
            pass


def _aplicar_icone(root) -> None:
    """Ícone do Seduc pag na janela, nas janelas de aviso e na barra de tarefas.
    Os arquivos ficam em amigo/ (o build_exe.bat leva os dois para dentro do .exe)."""
    pasta = os.path.dirname(os.path.abspath(__file__))
    try:
        # Sem isto o Windows agrupa a janela como "Python" e mostra o ícone dele.
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Seduc.Pag")
    except Exception:
        pass
    try:
        root.iconbitmap(default=os.path.join(pasta, "seduc_pag.ico"))  # Windows: nítido em todos os tamanhos
    except tk.TclError:
        pass
    try:
        root._icone = tk.PhotoImage(file=os.path.join(pasta, "seduc_pag.png"))  # guardado: senão o Python apaga
        root.iconphoto(True, root._icone)
    except tk.TclError:
        pass


def iniciar():
    """Ponto de entrada da interface gráfica (chamado por main_gui.py)."""
    _ativar_nitidez_windows()
    root = tk.Tk()
    _aplicar_icone(root)
    try:
        _aplicar_acessibilidade(acessibilidade.preferencias(carregar_configuracoes()))
    except Exception:
        pass  # preferência ilegível nunca impede o programa de abrir
    _aplicar_tema_escuro(root)
    AplicativoAmigo(root)
    root.mainloop()

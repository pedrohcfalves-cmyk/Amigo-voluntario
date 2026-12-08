# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
CONFERÊNCIA ANTES DE RODAR UMA AUTOMAÇÃO
========================================
Antes de QUALQUER automação começar, a tela mostra os dados que ELA vai
usar (e só eles) e pergunta duas vezes:

    1. "Os dados estão corretos?"        -> Sim, estão corretos / Corrigir
    2. "Deseja realmente continuar?"     -> Continuar / Corrigir

Automações que não usam nenhum parâmetro próprio (ex: as "Buscar ... já
feita") pulam a etapa 1 e mostram só a pergunta de continuar ou corrigir.

Este módulo NÃO usa Tkinter: só monta, a partir da configuração, a lista
de dados de cada automação - exatamente os mesmos textos que a automação
vai escrever no SIGEF (as mesmas funções `montar_*` que ela chama), para
que o que aparece na conferência seja o que vai ser digitado. A janela em
si fica em `amigo.gui` (`DialogoConfirmacao`).
"""
from typing import Dict, List, Optional, Tuple

from . import cancelar_nl as cancelar_nl_cfg
from . import ordem_cronologica as ordem_cron
from .constantes import ano_do_exercicio
from .observacoes import montar_observacao

VAZIO = "(não preenchido)"

# Números de amigo.automacoes.PROGRAMAS.
CE, RASPAR_CE, NL, RASPAR_NL, PP, RASPAR_PP, RASPAR_CONTAS = 1, 2, 3, 4, 5, 6, 7
GERAR_OB, RASPAR_OB, CONFIRMAR_OB, PP_ORDEM_CRONOLOGICA, CANCELAR_NL, CANCELAR_CE = 8, 9, 10, 11, 12, 13
OB_UNITARIA = 14


def _valor(texto) -> str:
    texto = str(texto if texto is not None else "").strip()
    return texto or VAZIO


def _data_formatada(texto) -> str:
    """'30062026' -> '30/06/2026' (outros formatos aparecem como estão)."""
    digitos = "".join(c for c in str(texto or "") if c.isdigit())
    if len(digitos) == 8:
        return f"{digitos[:2]}/{digitos[2:4]}/{digitos[4:]}"
    return _valor(texto)


def _ano_sigef(config: dict) -> str:
    try:
        ano = ano_do_exercicio(config)
    except Exception:
        return VAZIO
    automatico = not str(config.get("ano_sigef") or "").strip()
    return f"{ano}" + ("  (automático, pela Data)" if automatico else "")


def _numero_documento(config: dict) -> str:
    return _valor(str(config.get("numero_documento") or "").strip() or config.get("mes_referencia", ""))


def _motivo_oc(config: dict) -> str:
    codigo = ordem_cron.normalizar_motivo(config.get(ordem_cron.CHAVE_MOTIVO))
    return ordem_cron.rotulo_motivo(codigo) if codigo else VAZIO


def _natureza_oc(config: dict) -> str:
    codigo = ordem_cron.normalizar_natureza(config.get(ordem_cron.CHAVE_NATUREZA))
    return ordem_cron.rotulo_natureza(codigo) if codigo else VAZIO


def _motivo_cancelar_nl(config: dict) -> str:
    codigo = cancelar_nl_cfg.motivo_ou_padrao(config.get(cancelar_nl_cfg.CHAVE_MOTIVO))
    return cancelar_nl_cfg.rotulo_motivo(codigo) if codigo else VAZIO


def _observacao_cancelar_nl(config: dict) -> str:
    return cancelar_nl_cfg.montar_observacao(config) or "(vazia - fica o texto que o próprio SIGEF preenche)"


def dados_da_automacao(numero: int, config: dict) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    """
    Os dados que a automação `numero` usa, em duas listas:
      - campos curtos:  [(rótulo, valor)]  (Data, Processo, Motivo...)
      - textos longos:  [(rótulo, texto)]  (Observação, Justificativa...)
    As duas vazias = a automação não tem parâmetros próprios.
    """
    config = config or {}
    data = ("📅  Data", _data_formatada(config.get("data")))
    processo = ("📁  Processo", _valor(config.get("processo")))
    mes = ("🗓  Mês referência", _valor(config.get("mes_referencia")))
    ano = ("📆  Ano do SIGEF", _ano_sigef(config))

    if numero == CE:
        return (
            [data, processo, mes, ("🔢  Número Documento", _numero_documento(config)), ano],
            [("📝  Observação da CE", _valor(montar_observacao("ce", config)))],
        )
    if numero in (NL, PP):
        return [("📅  Data" + (" de vencimento" if numero == NL else ""), _data_formatada(config.get("data"))), ano], []
    if numero == PP_ORDEM_CRONOLOGICA:
        return (
            [
                data, processo, mes, ano,
                ("⚖  Motivo da quebra", _motivo_oc(config)),
                ("🏷  Natureza do rendimento", _natureza_oc(config)),
                ("📰  Data de publicação", _data_formatada(ordem_cron.data_publicacao(config))),
            ],
            [("📝  Justificativa", _valor(ordem_cron.montar_justificativa(config)))],
        )
    if numero in (GERAR_OB, OB_UNITARIA):
        return (
            [processo, mes, ano, ("🏦  Conta de origem", _valor(config.get("conta_origem") or "100005"))],
            [("📝  Observação da OB", _valor(montar_observacao("ob", config)))],
        )
    if numero == CANCELAR_NL:
        return (
            [processo, mes, ("🚫  Motivo do cancelamento", _motivo_cancelar_nl(config))],
            [("📝  Observação do cancelamento", _observacao_cancelar_nl(config))],
        )
    # Buscar CE/NL/PP/OB, Conferir contas, Confirmar OB e Apagar CE: não usam
    # parâmetro próprio (só o que já está na planilha).
    return [], []


def dados_lancamento_manual(config: dict) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    """Modo "Sem planilha": a cadeia CE -> NL -> PP -> OB inteira, então
    aparecem os dados de todas as etapas (uma vez cada)."""
    config = config or {}
    ordem = str(config.get("pp_ordem_cronologica") or "") == "sim"  # ver lancamento_manual
    campos = [
        ("📅  Data", _data_formatada(config.get("data"))),
        ("📁  Processo", _valor(config.get("processo"))),
        ("🗓  Mês referência", _valor(config.get("mes_referencia"))),
        ("🔢  Número Documento", _numero_documento(config)),
        ("📆  Ano do SIGEF", _ano_sigef(config)),
        ("🧾  Tipo de PP", "PP Ordem Cronológica" if ordem else "PP normal"),
        ("🏦  Tipo de OB", "Ordem Bancária unitária" if str(config.get("ob_unitaria") or "") == "sim"
                          else "Ordem Bancária em lote"),
    ]
    textos = [
        ("📝  Observação da CE", _valor(montar_observacao("ce", config))),
        ("📝  Observação da OB", _valor(montar_observacao("ob", config))),
    ]
    if ordem:
        campos += [
            ("⚖  Motivo da quebra", _motivo_oc(config)),
            ("🏷  Natureza do rendimento", _natureza_oc(config)),
            ("📰  Data de publicação", _data_formatada(ordem_cron.data_publicacao(config))),
        ]
        textos.append(("📝  Justificativa", _valor(ordem_cron.montar_justificativa(config))))
    return campos, textos


def dados_cancelar_nl_manual(config: dict, exibicao: Dict[str, str]) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    """Cancelar NL do modo "Sem planilha": a NL digitada + motivo e observação."""
    config = config or {}
    exibicao = exibicao or {}
    return (
        [
            ("📄  CE", _valor(exibicao.get("ce"))),
            ("🧾  NL a cancelar", _valor(exibicao.get("nl"))),
            ("💰  Valor líquido", _valor(exibicao.get("valor"))),
            ("🚫  Motivo do cancelamento", _motivo_cancelar_nl(config)),
        ],
        [("📝  Observação do cancelamento", _observacao_cancelar_nl(config))],
    )


def resumo_planilha(config: dict, total_linhas: Optional[int], linhas_alvo=None) -> str:
    """Uma linha dizendo ONDE a automação vai trabalhar (vai junto da
    pergunta de continuar, inclusive nas automações sem parâmetros)."""
    config = config or {}
    partes = []
    caminho = str(config.get("caminho_planilha") or "").strip()
    if caminho:
        partes.append(f"Planilha: {caminho.replace(chr(92), '/').rsplit('/', 1)[-1]}")
    aba = str(config.get("aba_planilha") or "").strip()
    if aba:
        partes.append(f"aba {aba}")
    if linhas_alvo:
        partes.append(f"só {len(linhas_alvo)} linha(s) que deram erro")
    elif total_linhas is not None:
        partes.append(f"{total_linhas} linha(s) a partir da linha {config.get('linha_inicial', 2)}")
    try:
        partes.append(f"SIGEF {ano_do_exercicio(config)}")
    except Exception:
        pass
    return " • ".join(partes)


def campos_vazios(campos: List[Tuple[str, str]], textos: List[Tuple[str, str]]) -> List[str]:
    """Rótulos (sem o ícone) dos dados que estão vazios - a tela avisa em amarelo."""
    vazios = []
    for rotulo, valor in list(campos) + list(textos):
        if valor == VAZIO:
            vazios.append(rotulo.split("  ", 1)[-1])
    return vazios


def conferir_no_terminal(numero: int, nome: str, config: dict, total_linhas: Optional[int] = None,
                         entrada=input, saida=print) -> bool:
    """Mesma conferência em 2 etapas, para o modo terminal (`python main.py`).
    Devolve True só se a pessoa confirmar as duas perguntas."""
    campos, textos = dados_da_automacao(numero, config)

    def sim(pergunta: str) -> bool:
        while True:
            resposta = str(entrada(pergunta) or "").strip().lower()
            if resposta in ("s", "sim"):
                return True
            if resposta in ("n", "nao", "não", "c", "corrigir"):
                return False
            saida("Responda S (sim) ou N (não / corrigir).")

    saida("")
    saida("=" * 64)
    saida(f"CONFERÊNCIA ANTES DE RODAR: {nome}")
    saida("=" * 64)
    contexto = resumo_planilha(config, total_linhas)
    if contexto:
        saida(contexto)
    if campos or textos:
        saida("")
        for rotulo, valor in campos:
            saida(f"  {rotulo.split('  ', 1)[-1]:<26}: {valor}")
        for rotulo, texto in textos:
            saida(f"  {rotulo.split('  ', 1)[-1]}:")
            saida(f"      {texto}")
        vazios = campos_vazios(campos, textos)
        if vazios:
            saida(f"\n  ATENÇÃO - sem preenchimento: {', '.join(vazios)}")
        saida("")
        if not sim("Os dados estão corretos? (S/N): "):
            saida("Ok - corrija os dados no menu principal e rode de novo.")
            return False
    if not sim("Deseja realmente continuar? (S = continuar / N = corrigir): "):
        saida("Ok - nada foi feito.")
        return False
    return True

# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
PARÂMETROS DO "CANCELAR NL"
===========================
A automação "Cancelar NL" cancela, na tela "Cancelar Liquidação de Despesa
Certificada" do SIGEF, a NL de cada linha. O SIGEF pede 2 coisas ao
cancelar, e é disso que este módulo cuida:

    - o MOTIVO do cancelamento (um dos códigos da tabela "Motivo de
      Cancelamento" do SIGEF; o padrão é o 0014);
    - a OBSERVAÇÃO. Se o usuário não escrever nada, a automação usa o
      texto que o próprio SIGEF preenche ao escolher o motivo (campo
      "Motivo do Cancelamento"); se escrever, vale o texto dele.

Os dois são parâmetros SÓ desta automação. Ficam no config.json em
`cancelar_nl_motivo` e `cancelar_nl_observacao`.

No texto da observação, {mes} e {processo} são trocados pelo Mês
referência e pelo Processo dos Parâmetros (mesma regra dos textos de
observação da CE/OB).
"""
import re

from .observacoes import aplicar_marcacoes

CHAVE_MOTIVO = "cancelar_nl_motivo"
CHAVE_OBSERVACAO = "cancelar_nl_observacao"

MOTIVO_PADRAO = "0014"

# Unidade gestora e gestão preenchidas na tela de cancelamento (mesmos
# valores do script original do cancelamento).
UNIDADE_GESTORA = "160001"
GESTAO = "1"

# Motivos conhecidos da tabela "Motivo de Cancelamento" do SIGEF (código ->
# descrição). A lista serve para o usuário escolher na tela; a automação,
# porém, aceita qualquer código numérico: se o SIGEF criar um motivo novo,
# basta digitar o código (a automação procura o código nas páginas da tabela).
MOTIVOS_CANCELAMENTO_NL = {
    "0001": "Alteração de Domicílio Bancário Origem - Restos a Pagar",
    "0002": "Favorecido invalido",
    "0004": "FALTA DE TERMO DE RECEBIMENTO JUNTO AO PROCESSO SEI",
    "0005": "CANCELAMENTO DE DIÁRIAS NÃO PAGAS POR MOTIVO DE CANCELAMENTO DE VIAGENS",
    "0006": "CANCELAMENTO DE LIQUIDAÇÃO POR RETENÇÃO INDEVIDA",
    "0007": "CANCELAMENTO POR GUIA DE GPS VENCIDA, ALTERAÇÃO DE VALOR DA RETENÇÃO DE INSS.",
    "0008": "Alteração do domicílio bancário folha de pagamento",
    "0009": "Cancelamento Para Correção do Repasse Financeiro a Solicitar",
    "0010": "Lançamento em duplicidade",
    "0011": "VALOR LIQUIDADO A MENOR",
    "0012": "CNPJ INCORRETO",
    "0013": "NOTA FISCAL INCORRETA",
    "0014": "CANCELAMENTO PARA CORREÇÃO DE EMPENHO.",
    "0015": "CANCELAMENTO PARA ALTERAÇÃO DA MODALIDADE DO EMPENHO",
    "0016": "Cancelamento para retirada da Ordem Cronológica.",
    "0018": "Cancelamento para Correção da data vencimento na CE.",
    "0019": "Cancelamento para Correção do número da NF (NOTA FISCAL).",
    "0020": "VALOR LIQUIDADO A MAIOR",
    "0021": "Lançamento Incorreto na Descrição do Boleto Bancário",
    "0022": "CANCELAMENTO PARA CORREÇÃO DA OBSERVAÇAÕ DA NOTA LANÇAMENTO",
    "0023": "CANCELAMENTO POR NÃO REALIZAR RETENÇÃO",
    "0024": "Cancelamento por apropriação de glosas aplicadas",
}


def normalizar_motivo(valor) -> str:
    """'14', '0014' ou ' 0014 - CANCELAMENTO...' -> '0014'. Devolve '' se
    não começar com um código numérico de até 4 números."""
    texto = str(valor or "").strip()
    inicio = re.match(r"\d{1,4}(?!\d)", texto)
    if not inicio:
        return ""
    codigo = inicio.group(0).zfill(4)
    return codigo if int(codigo) > 0 else ""


def motivo_ou_padrao(valor) -> str:
    """O código escolhido, ou o padrão (0014) quando nada foi escolhido."""
    if not str(valor or "").strip():
        return MOTIVO_PADRAO
    return normalizar_motivo(valor)


def rotulo_motivo(codigo: str, tamanho_maximo: int = 0) -> str:
    """'0014 - CANCELAMENTO PARA CORREÇÃO DE EMPENHO.' (opcionalmente
    encurtado). Código fora da lista conhecida aparece só como o código."""
    descricao = MOTIVOS_CANCELAMENTO_NL.get(codigo)
    texto = f"{codigo} - {descricao}" if descricao else codigo
    if tamanho_maximo and len(texto) > tamanho_maximo:
        texto = texto[: tamanho_maximo - 1].rstrip() + "…"
    return texto


def rotulos_motivos(tamanho_maximo: int = 0) -> list:
    return [rotulo_motivo(codigo, tamanho_maximo) for codigo in MOTIVOS_CANCELAMENTO_NL]


def montar_observacao(config: dict) -> str:
    """Observação escrita pelo usuário (com {mes}/{processo} trocados e
    espaços das pontas removidos). Vazia = usar o texto do próprio SIGEF."""
    config = config or {}
    texto = aplicar_marcacoes(
        str(config.get(CHAVE_OBSERVACAO) or ""),
        config.get("mes_referencia", ""),
        config.get("processo", ""),
    )
    return texto.replace("\r\n", "\n").strip()


def validar_parametros(config: dict) -> list:
    """
    Confere se o Cancelar NL tem tudo de que precisa ANTES de abrir o
    SIGEF. Devolve a lista de problemas (vazia = pode rodar). O motivo
    vazio é aceito (usa o padrão 0014); só um valor que não é código é erro.
    """
    config = config or {}
    erros = []
    if not motivo_ou_padrao(config.get(CHAVE_MOTIVO)):
        erros.append(
            "O motivo do cancelamento precisa ser um código numérico (ex: 0014). "
            "Escolha um da lista em Parâmetros > Cancelar NL."
        )
    return erros

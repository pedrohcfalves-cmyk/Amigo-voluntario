# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
PARÂMETROS DA "PP ORDEM CRONOLÓGICA"
====================================
A "PP Ordem Cronológica" é a PP de sempre, só que pelo caminho "Obedece
Ordem Cronológica" do SIGEF - que, ao escolher o registro, abre a tela
"Justificar Quebra da Ordem Cronológica". Essa tela pede 3 coisas, e é
disso que este módulo cuida:

    - o MOTIVO da quebra (um dos códigos 0001 a 0006 do SIGEF);
    - a DATA DE PUBLICAÇÃO - é a mesma "Data" dos Parâmetros normais, não
      tem campo próprio;
    - o TEXTO da justificativa (até 400 letras).

Depois da justificativa, a PP Ordem Cronológica ainda passa pela aba REINF
da tela de preparação de pagamento, que pede a NATUREZA DO RENDIMENTO
(código de 5 números, ex: 17099 = "Demais serviços"). Ela também é escolhida
nos Parâmetros. O "Motivo de não retenção do IRRF" dessa aba é sempre o "9"
(Outros) - não é parâmetro.

O motivo, o texto e a natureza são parâmetros SÓ desta automação (a PP comum
não usa). Ficam no config.json em `pp_oc_motivo`, `pp_oc_justificativa` e
`pp_oc_natureza_rendimento`.

No texto, {mes} e {processo} são trocados pelo Mês referência e pelo
Processo dos Parâmetros (mesma regra dos textos de observação da CE/OB).
"""
import re

from .observacoes import aplicar_marcacoes

CHAVE_MOTIVO = "pp_oc_motivo"
CHAVE_JUSTIFICATIVA = "pp_oc_justificativa"
CHAVE_NATUREZA = "pp_oc_natureza_rendimento"

# Aba REINF: "Motivo de não retenção do IRRF" = "9" (Outros), valor do <option>.
MOTIVO_NAO_RETENCAO_IRRF = "9"

# O SIGEF limita o campo "Justificativa" a 400 caracteres.
LIMITE_JUSTIFICATIVA = 400

# Motivos da tabela "Motivo Quebra Ordem Cronológica" do SIGEF
# (código -> descrição completa). O código é o que a automação clica.
MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA = {
    "0001": "I - grave perturbação da ordem, situação de emergência ou calamidade pública",
    "0002": "II - pagamento a microempresa, empresa de pequeno porte...",
    "0003": "III - pagamento de serviços necessários ao funcionamento dos sistemas estruturantes...",
    "0004": "IV - pagamento de direitos oriundos de contratos em caso de falência...",
    "0005": "V- pagamento de contrato cujo objeto seja imprescindível para assegurar a integridade...",
    "0006": (
        "*Empenhos emitidos antes da Implantação do RCM 94: Data de corte para implantação das "
        "melhorias da Ordem Cronológica de Pagamento. Processo sei: 0088.001150/2023-12. "
        "Início da data de corte 30/07/2024."
    ),
}

# Naturezas de rendimento REINF conhecidas (código -> nome). O SIGEF pode listar
# outras: qualquer código de 5 números é aceito e a automação confere, na grade
# do SIGEF, se ele existe (se não existir, a linha é pulada sem registrar nada).
NATUREZAS_RENDIMENTO = {
    "14002": "Prêmios distribuídos, sob a forma de dinheiro, mediante loterias, concursos e sorteios...",
    "17099": "Demais serviços",
}

_REGEX_DATA = re.compile(r"\D")
_REGEX_NATUREZA = re.compile(r"\s*(\d{5})(?!\d)")


def normalizar_natureza(valor) -> str:
    """'17099' ou '17099 - Demais serviços' -> '17099'. Devolve '' se o texto
    não começar com um código de exatamente 5 números."""
    encontrado = _REGEX_NATUREZA.match(str(valor or ""))
    return encontrado.group(1) if encontrado else ""


def rotulo_natureza(codigo: str, tamanho_maximo: int = 0) -> str:
    """'17099 - Demais serviços' (código fora da lista conhecida: só o código)."""
    nome = NATUREZAS_RENDIMENTO.get(codigo)
    texto = f"{codigo} - {nome}" if nome else codigo
    if tamanho_maximo and len(texto) > tamanho_maximo:
        texto = texto[: tamanho_maximo - 1].rstrip() + "…"
    return texto


def normalizar_motivo(valor) -> str:
    """'3', '0003' ou ' 0003 - III - ...' -> '0003'. Devolve '' se não for um
    código conhecido."""
    texto = str(valor or "").strip()
    inicio = re.match(r"\d+", texto)
    if not inicio:
        return ""
    codigo = inicio.group(0).zfill(4)
    return codigo if codigo in MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA else ""


def rotulo_motivo(codigo: str, tamanho_maximo: int = 0) -> str:
    """'0003 - III - pagamento de serviços...' (opcionalmente encurtado)."""
    texto = f"{codigo} - {MOTIVOS_QUEBRA_ORDEM_CRONOLOGICA[codigo]}"
    if tamanho_maximo and len(texto) > tamanho_maximo:
        texto = texto[: tamanho_maximo - 1].rstrip() + "…"
    return texto


def montar_justificativa(config: dict) -> str:
    """Texto final que a automação escreve no campo Justificativa do SIGEF:
    marcações trocadas, espaços das pontas removidos e SEM apóstrofo (o
    próprio SIGEF apaga o apóstrofo desse campo ao digitar)."""
    config = config or {}
    texto = aplicar_marcacoes(
        str(config.get(CHAVE_JUSTIFICATIVA) or ""),
        config.get("mes_referencia", ""),
        config.get("processo", ""),
    )
    return texto.replace("'", "").replace("\r\n", "\n").strip()


def data_publicacao(config: dict) -> str:
    """A Data dos Parâmetros só com os 8 dígitos (DDMMAAAA), ou '' se não
    estiver nesse formato."""
    digitos = _REGEX_DATA.sub("", str((config or {}).get("data") or ""))
    return digitos if len(digitos) == 8 else ""


def validar_parametros(config: dict) -> list:
    """
    Confere se a PP Ordem Cronológica tem tudo de que precisa ANTES de
    abrir o SIGEF. Devolve a lista de problemas (vazia = pode rodar).
    """
    config = config or {}
    erros = []

    if not normalizar_motivo(config.get(CHAVE_MOTIVO)):
        erros.append(
            "Escolha o motivo da quebra da ordem cronológica (Parâmetros > PP Ordem Cronológica)."
        )

    if not normalizar_natureza(config.get(CHAVE_NATUREZA)):
        erros.append(
            "Escolha a natureza do rendimento REINF, com 5 números (Parâmetros > PP Ordem Cronológica)."
        )

    justificativa = montar_justificativa(config)
    if not justificativa:
        erros.append(
            "Escreva o texto da justificativa (Parâmetros > PP Ordem Cronológica)."
        )
    elif len(justificativa) > LIMITE_JUSTIFICATIVA:
        erros.append(
            f"O texto da justificativa tem {len(justificativa)} letras e o SIGEF aceita no "
            f"máximo {LIMITE_JUSTIFICATIVA}. Encurte o texto."
        )

    if not data_publicacao(config):
        erros.append(
            "Informe a Data nos Parâmetros (8 números, ex: 30062026): ela é usada como data de "
            "publicação da justificativa."
        )

    return erros

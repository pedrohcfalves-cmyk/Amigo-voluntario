# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
ACESSIBILIDADE
==============
Preferências de leitura da tela, guardadas em config.json na chave
"acessibilidade":

    {
        "tamanho_texto": 100,     # 100, 115, 130 ou 150 (% do tamanho normal)
        "alto_contraste": false,  # fundo preto, letras brancas, destaque amarelo
        "foco_visivel": true      # contorno bem visível em quem está com o foco do teclado
    }

Este módulo não usa Tkinter: só lê/valida as preferências e calcula as
cores e tamanhos. Quem aplica na tela é `amigo.gui` (antes de montar a
janela - por isso a troca vale ao abrir o programa de novo).
"""
from typing import Dict, Tuple

CHAVE_CONFIG = "acessibilidade"

TAMANHOS_TEXTO = (100, 115, 130, 150)
NOMES_TAMANHOS = {100: "Normal (100%)", 115: "Grande (115%)", 130: "Maior (130%)", 150: "Muito grande (150%)"}

PADRAO = {"tamanho_texto": 100, "alto_contraste": False, "foco_visivel": True}

# Alto contraste: preto/branco puros e UM destaque amarelo (o mais visível
# sobre preto). Mesmos nomes das cores de amigo.gui, para a troca ser 1:1.
PALETA_ALTO_CONTRASTE = {
    "COR_LATERAL": "#000000",
    "COR_FUNDO": "#000000",
    "COR_CARTAO": "#0b0b0b",
    "COR_CAMPO": "#000000",
    "COR_BORDA": "#ffffff",
    "COR_PAINEL_CLARO": "#262626",
    "COR_BOTAO": "#1f1f1f",
    "COR_BOTAO_HOVER": "#3a3a3a",
    "COR_MENU_ATIVO": "#333300",
    "COR_AZUL": "#5c4a00",
    "COR_AZUL_CLARO": "#ffd400",
    "COR_AZUL_HOVER": "#ffe55c",
    "COR_TEXTO": "#ffffff",
    "COR_TEXTO_SECUNDARIO": "#f0f0f0",
    "COR_TEXTO_APAGADO": "#d0d0d0",
    "COR_VERDE": "#5cff9d",
    "COR_VERMELHO": "#ff8a8a",
    "COR_AMARELO": "#ffd400",
    "COR_SIMULACAO": "#3d3200",
}

# Ajustes pequenos no tema normal: só os textos que ficavam abaixo do
# contraste mínimo recomendado (WCAG AA 4,5:1) ficam um pouco mais claros.
# A aparência continua a mesma.
AJUSTES_CONTRASTE_TEMA_NORMAL = {
    "COR_TEXTO_APAGADO": "#8291a5",
}


def preferencias(config: dict) -> Dict:
    """As preferências salvas, sempre completas e válidas."""
    salvas = (config or {}).get(CHAVE_CONFIG)
    if not isinstance(salvas, dict):
        salvas = {}
    prefs = dict(PADRAO)
    try:
        tamanho = int(salvas.get("tamanho_texto", PADRAO["tamanho_texto"]))
    except (TypeError, ValueError):
        tamanho = PADRAO["tamanho_texto"]
    prefs["tamanho_texto"] = tamanho if tamanho in TAMANHOS_TEXTO else PADRAO["tamanho_texto"]
    prefs["alto_contraste"] = bool(salvas.get("alto_contraste", PADRAO["alto_contraste"]))
    prefs["foco_visivel"] = bool(salvas.get("foco_visivel", PADRAO["foco_visivel"]))
    return prefs


def fator_texto(prefs: Dict) -> float:
    return preferencias({CHAVE_CONFIG: prefs})["tamanho_texto"] / 100.0


def escalar_fonte(fonte: Tuple, fator: float) -> Tuple:
    """('Segoe UI', 12, 'bold') com fator 1.3 -> ('Segoe UI', 16, 'bold')."""
    if fator == 1.0 or not isinstance(fonte, tuple) or len(fonte) < 2:
        return fonte
    return (fonte[0], max(1, int(round(fonte[1] * fator)))) + tuple(fonte[2:])


def paleta(prefs: Dict) -> Dict[str, str]:
    """As cores a trocar no tema, conforme as preferências."""
    if preferencias({CHAVE_CONFIG: prefs})["alto_contraste"]:
        return dict(PALETA_ALTO_CONTRASTE)
    return dict(AJUSTES_CONTRASTE_TEMA_NORMAL)


def _luminancia(cor: str) -> float:
    cor = cor.lstrip("#")
    canais = [int(cor[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
    lineares = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in canais]
    return 0.2126 * lineares[0] + 0.7152 * lineares[1] + 0.0722 * lineares[2]


def contraste(cor_a: str, cor_b: str) -> float:
    """Razão de contraste WCAG entre duas cores (1 a 21)."""
    clara, escura = sorted((_luminancia(cor_a), _luminancia(cor_b)), reverse=True)
    return (clara + 0.05) / (escura + 0.05)

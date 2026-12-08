# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
Pacote das automações SIGEF. Cada módulo aqui dentro implementa uma etapa
do fluxo (CE -> NL -> PP -> Raspar contas -> OB); este `__init__.py` só
reúne todas elas no dicionário `PROGRAMAS`, usado pelo submenu "Executar
automação" (`amigo.menu.menu_programas`) para listar e disparar a opção
escolhida pelo usuário.

Para adicionar uma nova automação no futuro, basta:
    1. Criar "def minha_automacao(dados, config=None, worksheet=None)"
       num módulo deste pacote (novo ou existente).
    2. Importá-la aqui embaixo.
    3. Adicionar uma entrada nova em PROGRAMAS.
A opção já aparece automaticamente no menu.

OBS: a numeração é contígua de 1 a 14. A "Ordem Bancária unitária" entrou como 14 (a "Gerar OB" de
sempre virou "Ordem Bancária em lote", no mesmo número 8). O "Cancelar CE" entrou como 13, o "Cancelar NL" como 12 e a "PP Ordem
Cronológica" como 11, sem renumerar as demais (para não mudar os números já conhecidos). Antes
disso, a "Raspar contas" entrou como 7 e empurrou "Gerar OB" e "Raspar OB" para 8 e 9, ocupando o slot que estava
reservado; "Confirmar OB" seguiu em 10 (número 9 originalmente reservado).
"""
from .ce import ce, raspar_ce
from .nl import nl, raspar_nl
from .cancelar_nl import cancelar_nl
from .cancelar_ce import cancelar_ce
from .pp import pp, pp_ordem_cronologica, raspar_pp
from .raspar_contas import raspar_conta
from .ob import gerar_ob, gerar_ob_unitaria, raspar_ob, confirmar_ob

PROGRAMAS = {
    1: ("CE", ce),
    2: ("Raspar CE", raspar_ce),
    3: ("NL", nl),
    4: ("Raspar NL", raspar_nl),
    5: ("PP", pp),
    6: ("Raspar PP", raspar_pp),
    7: ("Raspar contas", raspar_conta),
    8: ("Ordem Bancária em lote", gerar_ob),
    9: ("Raspar OB", raspar_ob),
    10: ("Confirmar OB", confirmar_ob),
    11: ("PP Ordem Cronológica", pp_ordem_cronologica),
    12: ("Cancelar NL", cancelar_nl),
    13: ("Cancelar CE", cancelar_ce),
    14: ("Ordem Bancária unitária", gerar_ob_unitaria),
}

__all__ = [
    "PROGRAMAS",
    "ce", "raspar_ce", "nl", "raspar_nl", "cancelar_nl", "cancelar_ce", "pp", "pp_ordem_cronologica", "raspar_pp",
    "raspar_conta", "gerar_ob", "gerar_ob_unitaria", "raspar_ob", "confirmar_ob",
]

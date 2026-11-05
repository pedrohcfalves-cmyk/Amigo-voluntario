# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""
CRONÔMETRO POR ETAPA
====================
Soma quanto tempo cada etapa/espera consumiu durante uma execução e, no fim,
mostra no log onde o tempo foi gasto (maiores primeiro). Serve para decidir
o que otimizar com números reais, não com palpite.

As etapas podem se sobrepor (ex: "linha completa" contém todas as outras, e
"espera: página ociosa" contém um "networkidle") - o resumo é para comparar
etapas, não para somar.

Zerado em `execucao.iniciar_execucao()` e mostrado em
`execucao.finalizar_execucao()`.
"""
import time
from collections import defaultdict
from contextlib import contextmanager
from functools import wraps

from .log import log_info

_tempos = defaultdict(lambda: [0, 0.0])  # etapa -> [vezes, segundos]


def zerar() -> None:
    _tempos.clear()


def somar(etapa: str, segundos: float) -> None:
    registro = _tempos[etapa]
    registro[0] += 1
    registro[1] += segundos


@contextmanager
def cronometrar(etapa: str):
    inicio = time.monotonic()
    try:
        yield
    finally:
        somar(etapa, time.monotonic() - inicio)


def cronometrado(etapa: str):
    """Decorador: cronometra cada chamada da função como `etapa`."""
    def decorador(funcao):
        @wraps(funcao)
        def envolvida(*args, **kwargs):
            with cronometrar(etapa):
                return funcao(*args, **kwargs)
        return envolvida
    return decorador


def resumo() -> list:
    ordenado = sorted(_tempos.items(), key=lambda item: -item[1][1])
    return [f"{etapa}: {segundos:.1f}s em {vezes}x (média {segundos / vezes:.2f}s)"
            for etapa, (vezes, segundos) in ordenado]


def registrar_resumo() -> None:
    if _tempos:
        log_info("Tempo por etapa (maiores primeiro):\n    " + "\n    ".join(resumo()))

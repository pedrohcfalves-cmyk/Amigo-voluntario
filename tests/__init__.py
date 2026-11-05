# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Testes automáticos do Amigo. Para rodar (na pasta do projeto):

    python -m unittest discover -s tests -t . -v

ou dois cliques em `rodar_testes.bat`. Nenhum teste abre o navegador, o
Excel ou o SIGEF de verdade, e nenhum mexe no config.json/historico.json
reais (cada teste usa uma pasta temporária).
"""

# Os diagnósticos automáticos dos testes vão para uma pasta temporária, não
# para a `diagnostico/` de verdade (senão se misturam com os erros reais).
import atexit as _atexit
import shutil as _shutil
import tempfile as _tempfile

from amigo import diagnostico as _diagnostico

_diagnostico.PASTA = _tempfile.mkdtemp(prefix="amigo_teste_diagnostico_")
_atexit.register(_shutil.rmtree, _diagnostico.PASTA, True)

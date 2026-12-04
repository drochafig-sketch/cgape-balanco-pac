"""Log do CGAPE (revisão de 04/12/2026).

Erros que o programa contorna sozinho (backup que não grava, logo que não
carrega, histórico que não é escrito...) eram engolidos em silêncio
("except: pass"). O comportamento continua o mesmo, mas agora cada um fica
registrado no logger "cgape":

  - arquivo %LOCALAPPDATA%\\CGAPE\\cgape.log (no servidor web: pasta temporária),
    com rotação em 3 arquivos de 1 MB;
  - e também na saída de erro, quando ela existe (console do .py, log do
    servidor web). O .exe sem console não tem saída de erro: fica só o arquivo.

Uso:  from registro import log, avisar_uma_vez
"""
from __future__ import annotations

import logging
import logging.handlers
import os
import sys
import tempfile

log = logging.getLogger("cgape")


def pasta_log() -> str:
    return os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "CGAPE")


def _configurar() -> None:
    if getattr(log, "_cgape_configurado", False):
        return
    log.setLevel(logging.INFO)
    formato = logging.Formatter("%(asctime)s %(levelname)s [%(module)s] %(message)s", "%d/%m/%Y %H:%M:%S")
    try:
        os.makedirs(pasta_log(), exist_ok=True)
        arquivo = logging.handlers.RotatingFileHandler(
            os.path.join(pasta_log(), "cgape.log"), maxBytes=1_000_000, backupCount=3,
            encoding="utf-8", delay=True)
        arquivo.setFormatter(formato)
        log.addHandler(arquivo)
    except OSError:
        pass   # sem pasta gravável: fica só a saída de erro
    if sys.stderr is not None:
        tela = logging.StreamHandler()
        tela.setLevel(logging.WARNING)
        tela.setFormatter(formato)
        log.addHandler(tela)
    log._cgape_configurado = True


_configurar()

_avisados: set[str] = set()


def avisar_uma_vez(chave: str, mensagem: str, *args) -> None:
    """Aviso que se repetiria a cada página/chamada (ex.: logo ausente no
    PDF): registra só a primeira vez nesta execução."""
    if chave in _avisados:
        return
    _avisados.add(chave)
    log.warning(mensagem, *args)

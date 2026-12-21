# -*- coding: utf-8 -*-
"""Bases do MONITORAMENTO já prontas para o site (Render) — 19/12/2026.

Ler "Ações do Cronograma.xlsx" é a parte mais lenta e a que mais gasta memória
do site, e a CPU do plano gratuito é fraca. No deploy (buildCommand do
render.yaml) as bases são lidas e guardadas prontas em _cache_web/:

    python cache_bases.py

O site usa a cópia só se a planilha for exatamente a mesma (SHA-256); senão,
lê a planilha como sempre.

No computador (21/12/2026) a ideia é a mesma: a primeira leitura (~15 s) fica
guardada em %LOCALAPPDATA%\\CGAPE\\bases e as próximas aberturas do programa
usam a cópia, enquanto a planilha e o próprio programa forem os mesmos.
"""
from __future__ import annotations

import glob
import hashlib
import os
import pickle
import platform
import sys
import tempfile

from registro import log

PASTA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_cache_web")


def _digital(caminho) -> str:
    with open(caminho, "rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def _arquivo(nome) -> str:
    return os.path.join(PASTA, nome + ".pkl")


def guardar(nome, caminho, base) -> None:
    os.makedirs(PASTA, exist_ok=True)
    with open(_arquivo(nome), "wb") as f:
        pickle.dump({"planilha": _digital(caminho), "base": base}, f, protocol=pickle.HIGHEST_PROTOCOL)


def disponivel() -> bool:
    return all(os.path.isfile(_arquivo(n)) for n in ("mon", "resumo"))


def _arquivo_local(nome):
    """Cópia deste computador; None no site, fora do Windows e nos testes
    (CGAPE_SEM_BASE_LOCAL, tests/apoio.py), que usam bases de mentira."""
    if os.environ.get("RENDER") or os.environ.get("CGAPE_SEM_BASE_LOCAL") or not os.environ.get("LOCALAPPDATA"):
        return None
    return os.path.join(os.environ["LOCALAPPDATA"], "CGAPE", "bases", nome + ".pkl")


def _versao_programa() -> str:
    """Muda quando o programa (ou a biblioteca que grava a cópia) muda: a base
    guardada por uma versão antiga pode não ter as colunas da nova."""
    import pandas
    if getattr(sys, "frozen", False):
        arquivos = [sys.executable]
    else:
        arquivos = sorted(glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "*.py")))
    partes = [platform.python_version(), pandas.__version__]
    for a in arquivos:
        st = os.stat(a)
        partes.append(f"{os.path.basename(a)}|{st.st_mtime_ns}|{st.st_size}")
    return hashlib.sha256("\n".join(partes).encode("utf-8")).hexdigest()


def guardar_local(nome, caminho, base) -> None:
    """Guarda a base lida neste computador. Falha aqui nunca atrapalha a tela."""
    arquivo = _arquivo_local(nome)
    if not arquivo:
        return
    temporario = None
    try:
        os.makedirs(os.path.dirname(arquivo), exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=os.path.dirname(arquivo), suffix=".tmp", delete=False) as f:
            temporario = f.name
            pickle.dump({"planilha": _digital(caminho), "programa": _versao_programa(), "base": base},
                        f, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(temporario, arquivo)
    except Exception as exc:
        log.warning("Base '%s' não guardada neste computador (%s)", nome, exc)
        if temporario and os.path.exists(temporario):
            try:
                os.remove(temporario)
            except OSError:
                pass


def _pronta_local(nome, caminho):
    arquivo = _arquivo_local(nome)
    if not arquivo or not os.path.isfile(arquivo):
        return None
    try:
        with open(arquivo, "rb") as f:
            guardado = pickle.load(f)
        if guardado["planilha"] == _digital(caminho) and guardado["programa"] == _versao_programa():
            return guardado["base"]
    except Exception as exc:
        log.warning("Base guardada '%s' não usada (%s); lendo a planilha", nome, exc)
    return None


def pronta(nome, caminho):
    """A base guardada (no deploy ou neste computador), ou None se não houver
    ou não servir."""
    if not os.environ.get("RENDER"):
        return _pronta_local(nome, caminho)
    if not os.path.isfile(_arquivo(nome)):
        return None
    try:
        with open(_arquivo(nome), "rb") as f:
            guardado = pickle.load(f)
        return guardado["base"] if guardado["planilha"] == _digital(caminho) else None
    except Exception as exc:
        log.warning("Base pronta '%s' não usada (%s); lendo a planilha", nome, exc)
        return None


def _modulo_principal():
    # mesmo carregamento do servidor_web.py (o nome do arquivo tem espaço e acento)
    import importlib.util
    os.environ["PAC_WEB_MODE"] = "1"
    raiz = os.path.dirname(os.path.abspath(__file__))
    spec = importlib.util.spec_from_file_location(
        "cgape_balanco_pac", os.path.join(raiz, "CGAPE - BALANÇO PAC.py"))
    modulo = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = modulo
    spec.loader.exec_module(modulo)
    return modulo


def main() -> int:
    try:
        pac = _modulo_principal()
        mon, resumo = pac._modulo_monitoramento(), pac._modulo_resumo_acoes()
        caminho = resumo.caminho_planilha()
        guardar("mon", caminho, mon.ler_base(caminho))
        guardar("resumo", caminho, resumo._ra_montar_base(caminho))
        print("Bases do MONITORAMENTO prontas em", PASTA)
    except Exception:
        # não impede a publicação: sem a base pronta, o site lê a planilha
        log.exception("Bases do MONITORAMENTO não preparadas no deploy")
    return 0


if __name__ == "__main__":
    sys.exit(main())

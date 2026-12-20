# -*- coding: utf-8 -*-
"""Bases do MONITORAMENTO já prontas para o site (Render) — 19/12/2026.

Ler "Ações do Cronograma.xlsx" é a parte mais lenta e a que mais gasta memória
do site, e a CPU do plano gratuito é fraca. No deploy (buildCommand do
render.yaml) as bases são lidas e guardadas prontas em _cache_web/:

    python cache_bases.py

O site usa a cópia só se a planilha for exatamente a mesma (SHA-256); senão,
ou fora do Render, lê a planilha como sempre.
"""
from __future__ import annotations

import hashlib
import os
import pickle
import sys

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


def pronta(nome, caminho):
    """A base guardada no deploy, ou None se não houver ou não servir."""
    if not os.environ.get("RENDER") or not os.path.isfile(_arquivo(nome)):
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

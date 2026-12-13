# -*- coding: utf-8 -*-
"""Revoga as senhas cujos hashes ficaram no histórico PÚBLICO do git
(auditoria de segurança de 13/12/2026, achado A4).

Entre 25 e 27/11/2026 o acesso.py guardou login, sal e hash PBKDF2 dos
primeiros usuários. O repositório é público, então esses hashes podem ser
atacados offline. Este script:

1. lê esses registros do próprio histórico do git (nada é copiado para o
   código de novo);
2. para cada login que ainda existe no cadastro (usuarios.json), grava o hash
   exposto como senha PROIBIDA (a pessoa nunca mais consegue voltar a ela) e
   exige troca de senha no próximo login.

Por padrão só mostra o que faria. Para gravar:

    python revogar_senhas_expostas.py --aplicar

Precisa rodar numa máquina com o cadastro gravável (rede X: ou
CGAPE_SISTEMA_PASTA). Rodar de novo não duplica nada.
"""
from __future__ import annotations

import os
import re
import subprocess
import sys

PASTA = os.path.dirname(os.path.abspath(__file__))
_REGISTRO = re.compile(
    r'"([a-z0-9][a-z0-9._-]{1,40})"\s*:\s*\(\s*"[^"]*"\s*,\s*"([0-9a-f]{32})"\s*,\s*"([0-9a-f]{64})"\s*,?\s*\)')
_ITERACOES = re.compile(r"^ITERACOES\s*=\s*([\d_]+)", re.MULTILINE)


def _git(*args) -> str:
    return subprocess.check_output(["git", "-C", PASTA, *args], text=True, encoding="utf-8",
                                   errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def hashes_expostos(arquivo: str = "acesso.py") -> dict[str, list[dict]]:
    """{login: [{sal, hash, iteracoes, commit}, ...]} de todos os commits em
    que `arquivo` tinha hashes de 64 dígitos hexadecimais."""
    commits = _git("log", "--all", "--format=%H", "-G", r'"[0-9a-f]{64}"', "--", arquivo).split()
    achados: dict[str, list[dict]] = {}
    for commit in commits:
        try:
            texto = _git("show", f"{commit}:{arquivo}")
        except subprocess.CalledProcessError:
            continue
        m_it = _ITERACOES.search(texto)
        iteracoes = int(m_it.group(1).replace("_", "")) if m_it else 310_000
        for login, sal, hash_hex in _REGISTRO.findall(texto):
            lista = achados.setdefault(login, [])
            if not any(x["sal"] == sal and x["hash"] == hash_hex for x in lista):
                lista.append({"sal": sal, "hash": hash_hex, "iteracoes": iteracoes, "commit": commit[:7]})
    return achados


def main(argv: list[str]) -> int:
    aplicar = "--aplicar" in argv
    sys.path.insert(0, PASTA)
    import acesso

    expostos = hashes_expostos()
    if not expostos:
        print("Nenhum hash de senha encontrado no histórico do git.")
        return 0
    dados, gravavel = acesso._carregar()
    cadastro = (dados or {}).get("usuarios") or {}
    print(f"Cadastro: {acesso.caminho_usuarios()} ({'gravável' if gravavel else 'SOMENTE LEITURA'})")
    print(f"Contas com hash exposto no histórico: {len(expostos)}\n")
    for login, itens in sorted(expostos.items()):
        reg = cadastro.get(login)
        if not reg:
            print(f"- {login}: não existe mais no cadastro (nada a fazer)")
            continue
        mesma = any(reg.get("sal") == i["sal"] and reg.get("hash") == i["hash"] for i in itens)
        situacao = "AINDA USA a senha exposta" if mesma else "senha atual é outra"
        print(f"- {login}: {len(itens)} hash(es) exposto(s), commits {', '.join(i['commit'] for i in itens)}; {situacao}")
        if aplicar:
            if not gravavel:
                print("  ! cadastro somente leitura: rode dentro da rede")
                continue
            for i in itens:
                r = acesso.marcar_senha_exposta(login, i["sal"], i["hash"], i["iteracoes"], por="revogar_senhas_expostas")
                if r["troca"]:
                    print("  -> troca de senha exigida no próximo login")
            print("  -> senha(s) exposta(s) proibida(s)")
    if not aplicar:
        print("\nNada foi gravado. Para aplicar: python revogar_senhas_expostas.py --aplicar")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

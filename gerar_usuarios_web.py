# -*- coding: utf-8 -*-
"""Gera o arquivo de contas do SITE (Secret File do Render) a partir do
cadastro de usuários — ver DEPLOY_WEB.md, "Login no site (Render)".

    python gerar_usuarios_web.py nome.sobrenome [outro.login ...]

Leva só as contas pedidas e só os campos que o login usa (sem histórico de
senhas, cargo ou observações; o e-mail vai). O arquivo tem hash de senha: fica fora do
projeto e do git, e deve ser apagado depois de colado no Render.
"""
from __future__ import annotations

import os
import sys

import acesso
import revogar_senhas_expostas

CAMPOS = ("nome", "email", "secoes", "sal", "hash", "iteracoes", "versao_sessao")


def montar(dados: dict, logins: list[str], expostos: dict) -> dict:
    """Cadastro reduzido para o site; ValueError se alguma conta não puder ir."""
    usuarios, problemas = {}, []
    for login in dict.fromkeys(str(x).strip().lower() for x in logins):
        reg = (dados.get("usuarios") or {}).get(login)
        if not reg:
            problemas.append(f"{login}: não existe no cadastro")
        elif not reg.get("ativo", True):
            problemas.append(f"{login}: conta inativa")
        elif reg.get("trocar_senha"):
            problemas.append(f"{login}: senha provisória — defina a senha pessoal no programa antes")
        elif any(reg.get("hash") == h["hash"] for h in expostos.get(login, [])) or any(
                h.get("exposta") and h.get("hash") == reg.get("hash") for h in (reg.get("historico_senhas") or [])):
            problemas.append(f"{login}: usa uma senha exposta no histórico do GitHub — troque antes")
        else:
            novo = {c: reg[c] for c in CAMPOS if c in reg}
            # o cadastro do site é só leitura: as telas de administrador não
            # funcionariam lá, então ninguém entra com esse perfil
            novo["perfil"] = "usuario"
            novo["permissoes"] = acesso.permissoes_de_registro(login, reg)
            novo["ativo"] = True
            usuarios[login] = novo
    if problemas:
        raise ValueError("\n".join(problemas))
    saida = {"revisao": dados.get("revisao"), "usuarios": usuarios,
             "config_seguranca": acesso.obter_politicas(dados)}
    acesso._assinar(saida)
    return saida


def main(argv: list[str]) -> int:
    if not argv:
        print(__doc__)
        return 2
    dados, _gravavel = acesso._carregar()
    if not dados:
        print("Cadastro de usuários inacessível.")
        return 1
    try:
        saida = montar(dados, argv, revogar_senhas_expostas.hashes_expostos())
    except ValueError as exc:
        print(f"Nada foi gerado:\n{exc}")
        return 1
    destino = os.path.join(os.path.dirname(acesso.caminho_reserva()), "usuarios_web.json")
    acesso._gravar_json_atomico(destino, saida)
    print(f"Gerado com {len(saida['usuarios'])} conta(s): {destino}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

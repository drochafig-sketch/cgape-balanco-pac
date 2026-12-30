# -*- coding: utf-8 -*-
"""Gera a cópia do Controle de Prazos para o SITE (Secret File do Render) —
ver DEPLOY_WEB.md, "Controle de Prazos no site (Render)".

    python gerar_prazos_web.py

O site só mostra esses dados a quem entra com login, e não os altera. O
arquivo fica fora do projeto e do git; apague-o depois de colado no Render.
"""
from __future__ import annotations

import os
import sys

import controle_prazos as cp

# dados de controle interno que as telas e os relatórios não usam
FORA = ("criado_em", "criado_por")


def montar(dados: dict, situacao_em) -> dict:
    return {"revisao": dados.get("revisao"),
            "situacao_em": situacao_em.isoformat(timespec="minutes") if situacao_em else "",
            "itens": [{k: v for k, v in r.items() if k not in FORA} for r in dados.get("itens", [])]}


def gerar():
    """(cópia para o site, aviso). OSError se o cadastro não puder ser lido
    ou estiver vazio. Usada também por enviar_prazos_render.py (30/12/2026)."""
    dados, caminho, aviso, da_rede = cp._carregar()
    if not caminho or not dados.get("itens"):
        raise OSError("cadastro do Controle de Prazos não encontrado ou vazio")
    situacao = cp.relogio.agora_bahia().replace(tzinfo=None) if da_rede else cp._data_dos_dados(caminho, dados)
    return montar(dados, situacao), aviso


def main() -> int:
    try:
        saida, aviso = gerar()
    except OSError as exc:
        print(f"Nada foi gerado: {exc}")
        return 1
    destino = os.path.join(os.path.dirname(cp.caminho_reserva_dados()), "prazos_web.json")
    cp._gravar_json_atomico(destino, saida)
    print(f"Gerado com {len(saida['itens'])} ação(ões), revisão {saida['revisao']}, "
          f"dados de {saida['situacao_em'] or '?'}: {destino}")
    if aviso:
        print(f"Atenção: {aviso}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())

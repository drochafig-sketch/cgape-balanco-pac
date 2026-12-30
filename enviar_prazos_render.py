# -*- coding: utf-8 -*-
"""Envia ao site (Render) a cópia do Controle de Prazos — 30/12/2026.

Pedido do usuário: no link do Render os prazos não se atualizavam, porque a
cópia (ver gerar_prazos_web.py e DEPLOY_WEB.md) era colada à mão no Secret
File. Este script grava o Secret File "prazos_web.json" pela API do Render e
pede um deploy novo, para o site passar a ler a cópia nova. O vigia
(VIGIAR_GITHUB.ps1) o chama a cada 10 minutos com --se-mudou.

    python enviar_prazos_render.py              envia agora
    python enviar_prazos_render.py --se-mudou   só envia se o cadastro mudou
    python enviar_prazos_render.py --listar     mostra os serviços (nome -> id)

Chave da API e id do serviço: FORA do Git (o repositório é público), no
arquivo %LOCALAPPDATA%\\CGAPE\\render_api.json:

    {"api_key": "rnd_...", "servico_id": "srv-..."}

ou nas variáveis RENDER_API_KEY e RENDER_SERVICO_ID. A chave nunca é
mostrada nas mensagens.

Saída: 0 enviado; 3 nada mudou; 2 não configurado; 1 erro.
"""
from __future__ import annotations

import hashlib
import json
import os
import sys
import urllib.error
import urllib.request

API = "https://api.render.com/v1"
NOME_SECRET = "prazos_web.json"
NOME_CONFIG = "render_api.json"
NOME_ESTADO = "prazos_render.estado"
TEMPO_LIMITE = 60


def pasta_local() -> str:
    return os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "CGAPE")


def ler_config():
    """{"api_key", "servico_id"} ou None se faltar algum dos dois."""
    cfg = {}
    caminho = os.path.join(pasta_local(), NOME_CONFIG)
    if os.path.isfile(caminho):
        try:
            with open(caminho, encoding="utf-8-sig") as f:
                cfg = json.load(f) or {}
        except (OSError, ValueError):
            cfg = {}
    chave = os.environ.get("RENDER_API_KEY") or cfg.get("api_key") or ""
    servico = os.environ.get("RENDER_SERVICO_ID") or cfg.get("servico_id") or ""
    if not chave.strip():
        return None
    return {"api_key": chave.strip(), "servico_id": servico.strip()}


def assinatura(saida: dict) -> str:
    """O que importa para o site: revisão e itens (não a hora da cópia)."""
    base = json.dumps({"revisao": saida.get("revisao"), "itens": saida.get("itens")},
                      ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(base.encode("utf-8")).hexdigest()


def gerar_copia():
    import gerar_prazos_web
    return gerar_prazos_web.gerar()


def _pedido(metodo, caminho, cfg, corpo=None):
    dados = None if corpo is None else json.dumps(corpo).encode("utf-8")
    req = urllib.request.Request(API + caminho, data=dados, method=metodo)
    req.add_header("Authorization", "Bearer " + cfg["api_key"])
    req.add_header("Accept", "application/json")
    if dados is not None:
        req.add_header("Content-Type", "application/json")
    return req


def _chamar(req, abrir):
    with abrir(req, timeout=TEMPO_LIMITE) as resp:
        corpo = resp.read()
    return json.loads(corpo) if corpo else None


def enviar(conteudo: str, cfg: dict, abrir=urllib.request.urlopen):
    """Grava o Secret File e pede o deploy (a troca do arquivo sozinha não
    chega ao site em execução)."""
    sid = cfg["servico_id"]
    _chamar(_pedido("PUT", f"/services/{sid}/secret-files/{NOME_SECRET}", cfg,
                    {"content": conteudo}), abrir)
    return _chamar(_pedido("POST", f"/services/{sid}/deploys", cfg, {}), abrir)


def listar(cfg, abrir=urllib.request.urlopen):
    r = _chamar(_pedido("GET", "/services?limit=100", cfg), abrir) or []
    for item in r:
        s = item.get("service", item)
        print(f"{s.get('name')}: {s.get('id')}")


def _sem_chave(texto: str, cfg) -> str:
    chave = (cfg or {}).get("api_key")
    return texto.replace(chave, "***") if chave else texto


def _descrever(exc) -> str:
    if isinstance(exc, urllib.error.HTTPError):
        return f"o Render respondeu {exc.code} ({exc.reason})"
    return str(exc)


def main(argv=None, abrir=urllib.request.urlopen) -> int:
    argv = sys.argv[1:] if argv is None else argv
    cfg = ler_config()
    if not cfg:
        print(f"Não configurado: falta a chave da API do Render em "
              f"{os.path.join(pasta_local(), NOME_CONFIG)} (ver DEPLOY_WEB.md).")
        return 2
    try:
        if "--listar" in argv:
            listar(cfg, abrir)
            return 0
        if not cfg["servico_id"]:
            print("Não configurado: falta o servico_id (rode com --listar para ver os ids).")
            return 2
        saida, aviso = gerar_copia()
        marca = assinatura(saida)
        estado = os.path.join(pasta_local(), NOME_ESTADO)
        if "--se-mudou" in argv and os.path.isfile(estado):
            with open(estado, encoding="utf-8") as f:
                if f.read().strip() == marca:
                    print("Controle de Prazos sem mudança desde o último envio ao site.")
                    return 3
        enviar(json.dumps(saida, ensure_ascii=False), cfg, abrir)
        os.makedirs(pasta_local(), exist_ok=True)
        with open(estado, "w", encoding="utf-8") as f:
            f.write(marca)
        print(f"Enviado ao site: {len(saida['itens'])} ação(ões), revisão {saida['revisao']}, "
              f"dados de {saida['situacao_em'] or '?'}; deploy pedido."
              + (f" Atenção: {aviso}." if aviso else ""))
        return 0
    except Exception as exc:   # rede, Render fora do ar, cadastro ilegível
        print("Não consegui enviar ao site: " + _sem_chave(_descrever(exc), cfg))
        return 1


if __name__ == "__main__":
    sys.exit(main())

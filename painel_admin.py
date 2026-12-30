# -*- coding: utf-8 -*-
"""PAINEL DE GESTÃO DO ADMINISTRADOR — acesso exclusivo (perfil 'admin').

Incorporado em 11/12/2026 a pedido do usuário: botão exclusivo no canto
superior direito da página HOME (visível e acessível apenas para administradores
autenticados, conferido em todas as rotas Python). Reúne em um único painel:
  1. Visão Geral (indicadores de contas, acessos, edições, saúde das bases e armazenamento);
  2. Gestão de Usuários, Permissões e Novos Usuários (CRUD completo, renomeação de login,
     seções liberadas e permissões granulares por módulo);
  3. Gestão de Senhas e Políticas de Credenciais (senha provisória ou fixa, gerador de
     senha segura, desbloqueio, validade, regras de complexidade e seções do Acesso Livre);
  4. Monitoramento de Acessos e Edições (trilha unificada de logins, tentativas falhas,
     ações administrativas, histórico de edições do Controle de Prazos e sincronizações);
  5. Relatórios de Log e Exportação Executiva (leitura filtrável de cgape.log e do vigia,
     lista de backups e exportação completa em HTML e Excel .xlsx).
"""
from __future__ import annotations

import datetime as dt
import html as _html
import io
import json
import os
import subprocess

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

import acesso
import config
import identidade_visual as iv
import registro
import relogio
import seguranca

_NEGADO = {"ok": False, "mensagem": "Acesso restrito exclusivamente ao administrador do sistema."}


def _exigir_admin(sessao: dict | None) -> tuple[bool, str]:
    s = sessao or {}
    if not acesso.eh_admin(s):
        acesso.registrar_evento(
            "acesso_admin_negado",
            usuario=str(s.get("usuario") or "anonimo"),
            categoria="seguranca",
            detalhe="Tentativa bloqueada de chamada à API administrativa sem perfil admin",
        )
        return False, ""
    return True, str(s.get("usuario") or "admin")


def _fmt_iso_br(valor: str | None) -> str:
    if not valor:
        return "—"
    try:
        d = dt.datetime.fromisoformat(str(valor))
        return d.strftime("%d/%m/%Y %H:%M:%S")
    except ValueError:
        return str(valor)


def _resumo_edicao_prazos(ev: dict) -> tuple[str, dict]:
    acao = str(ev.get("acao") or "")
    antes = ev.get("antes") if isinstance(ev.get("antes"), dict) else {}
    depois = ev.get("depois") if isinstance(ev.get("depois"), dict) else {}
    id_reg = ev.get("id")
    alvo = f"Prazo #{id_reg}" if id_reg is not None else "Controle de Prazos"
    if acao == "criar":
        proj = depois.get("projeto") or depois.get("entrega") or ""
        return f"Criou registro ({alvo}): {proj[:90]}", {"antes": antes, "depois": depois}
    if acao == "excluir":
        proj = antes.get("projeto") or antes.get("entrega") or ""
        return f"Excluiu registro ({alvo}): {proj[:90]}", {"antes": antes, "depois": depois}
    if acao == "importar":
        qtd = depois.get("acoes", "")
        return f"Importação inicial da planilha ({qtd} ações)", {"depois": depois}
    # editar: destaca os campos que mudaram
    mudou = []
    chaves = sorted(set(antes.keys()) | set(depois.keys()))
    for k in chaves:
        if k in ("ultima_atualizacao", "atualizado_por"):
            continue
        v1 = str(antes.get(k) or "").strip()
        v2 = str(depois.get(k) or "").strip()
        if v1 != v2:
            mudou.append(f"{k}: '{v1[:35]}' → '{v2[:35]}'")
    proj = depois.get("projeto") or antes.get("projeto") or ""
    resumo_m = "; ".join(mudou[:4]) if mudou else "dados salvos"
    return f"Editou {alvo} ({proj[:50]}): {resumo_m}", {"antes": antes, "depois": depois}


def _ler_edicoes_prazos(limite: int = 400) -> list[dict]:
    eventos: list[dict] = []
    try:
        import controle_prazos as cp
        caminho = os.path.join(cp._pasta_dados(), cp.NOME_HISTORICO)
        if not os.path.isfile(caminho):
            return []
        with open(caminho, encoding="utf-8", errors="replace") as f:
            linhas = f.readlines()[-limite:]
        for lin in reversed(linhas):
            lin = lin.strip()
            if not lin:
                continue
            try:
                ev = json.loads(lin)
            except ValueError:
                continue
            detalhe, extra = _resumo_edicao_prazos(ev)
            eventos.append({
                "quando": str(ev.get("quando") or ""),
                "categoria": "edicao",
                "tipo": f"prazos_{ev.get('acao') or 'editar'}",
                "usuario": str(ev.get("usuario") or ""),
                "alvo": f"Prazo #{ev.get('id')}" if ev.get("id") is not None else "Prazos",
                "modo": "Sistema",
                "origem": "Controle de Prazos",
                "detalhe": detalhe,
                "extra": extra,
            })
    except Exception:
        pass
    return eventos


def _ler_sincronizacoes_git(pasta_base: str, limite: int = 30) -> list[dict]:
    eventos: list[dict] = []
    try:
        if not os.path.isdir(os.path.join(pasta_base, ".git")):
            return []
        out = subprocess.check_output(
            ["git", "-C", pasta_base, "log", f"-n{limite}", "--format=%h|%aI|%an|%s"],
            text=True, encoding="utf-8", errors="replace", timeout=4,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        for lin in out.strip().splitlines():
            partes = lin.split("|", 3)
            if len(partes) < 4:
                continue
            h, iso_dt, autor, msg = partes
            try:
                d_loc = dt.datetime.fromisoformat(iso_dt).astimezone(
                    dt.timezone(dt.timedelta(hours=-3))
                ).replace(tzinfo=None)
                quando = d_loc.isoformat(timespec="seconds")
            except ValueError:
                quando = iso_dt[:19]
            eventos.append({
                "quando": quando,
                "categoria": "sincronizacao",
                "tipo": "git_commit",
                "usuario": autor,
                "alvo": h,
                "modo": "Git / Vigia",
                "origem": "Repositório",
                "detalhe": msg,
            })
    except Exception:
        pass
    return eventos


def _coletar_eventos_unificados(pasta_base: str, limite: int = 800) -> list[dict]:
    evs = acesso.ler_eventos_auditoria(limite=limite)
    evs.extend(_ler_edicoes_prazos(limite=400))
    evs.extend(_ler_sincronizacoes_git(pasta_base, limite=30))
    evs.sort(key=lambda e: str(e.get("quando") or ""), reverse=True)
    return evs[:limite]


def _ler_linhas_log_aplicacao(limite: int = 400) -> list[dict]:
    arq = os.path.join(registro.pasta_log(), "cgape.log")
    saida: list[dict] = []
    if not os.path.isfile(arq):
        return saida
    try:
        with open(arq, encoding="utf-8", errors="replace") as f:
            linhas = f.readlines()[-limite:]
        for lin in reversed(linhas):
            txt = lin.rstrip("\r\n")
            if not txt:
                continue
            # Formato padrão: "dd/mm/aaaa HH:MM:SS NIVEL [modulo] mensagem"
            partes = txt.split(" ", 4)
            if len(partes) >= 5 and len(partes[0]) == 10 and partes[2] in ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL"):
                saida.append({
                    "quando": f"{partes[0]} {partes[1]}",
                    "nivel": partes[2],
                    "modulo": partes[3].strip("[]"),
                    "mensagem": partes[4],
                })
            else:
                saida.append({"quando": "", "nivel": "INFO", "modulo": "log", "mensagem": txt})
    except OSError:
        pass
    return saida


def _ler_linhas_log_vigia(pasta_base: str, limite: int = 250) -> tuple[list[dict], str]:
    trava_info = "Inativo ou não detectado"
    arq_trava = os.path.join(pasta_base, "_vigia_ativo.trava")
    if os.path.isfile(arq_trava):
        try:
            with open(arq_trava, encoding="utf-8", errors="replace") as f_trava:
                bruto = f_trava.read().strip()
            p = bruto.split("|")
            if len(p) >= 2:
                ticks = int(p[1])
                dt_utc = dt.datetime(1, 1, 1) + dt.timedelta(microseconds=ticks // 10)
                idade_s = max(0, int((dt.datetime.utcnow() - dt_utc).total_seconds()))
                status_v = "Ativo" if idade_s < 900 else "Sinal antigo"
                trava_info = f"{status_v} na máquina {p[0]} (sinal há {idade_s}s)"
        except Exception:
            trava_info = "Trava presente"

    arq = os.path.join(pasta_base, "_vigia_sincronizacao.log")
    saida: list[dict] = []
    if not os.path.isfile(arq):
        return saida, trava_info
    try:
        # Lê só os últimos ~120 KB para ser instantâneo mesmo em logs grandes
        tam = os.path.getsize(arq)
        with open(arq, "rb") as f:
            if tam > 120_000:
                f.seek(tam - 120_000)
                f.readline()
            texto = f.read().decode("utf-8", errors="replace")
        for lin in reversed(texto.splitlines()[-limite:]):
            txt = lin.strip()
            if not txt:
                continue
            nivel = "ERROR" if ("ERRO" in txt.upper() or "CONFLITO" in txt.upper()) else (
                "WARNING" if ("FALHA" in txt.upper() or "TENTA DE NOVO" in txt.upper() or "PULADO" in txt.upper()) else "INFO"
            )
            saida.append({"quando": txt[1:20] if txt.startswith("[") and len(txt) > 20 else "", "nivel": nivel, "modulo": "vigia", "mensagem": txt})
    except OSError:
        pass
    return saida, trava_info


def _listar_backups_usuarios(limite: int = 40) -> list[dict]:
    pasta = os.path.join(acesso.pasta_sistema(), acesso.NOME_BACKUPS)
    saida: list[dict] = []
    if not os.path.isdir(pasta):
        return saida
    try:
        arqs = sorted((f for f in os.listdir(pasta) if f.startswith("usuarios_") and f.endswith(".json")), reverse=True)[:limite]
        for nome in arqs:
            cam = os.path.join(pasta, nome)
            try:
                st = os.stat(cam)
                saida.append({
                    "arquivo": nome,
                    "quando": dt.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M:%S"),
                    "tamanho_kb": round(st.st_size / 1024.0, 1),
                })
            except OSError:
                continue
    except OSError:
        pass
    return saida


def _diagnostico_bases(pasta_base: str) -> list[dict]:
    bases = []

    def checar(nome: str, caminho: str, obs: str = ""):
        existe = os.path.isfile(caminho)
        atualizado = "—"
        tam_mb = "—"
        if existe:
            try:
                st = os.stat(caminho)
                atualizado = dt.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y às %H:%M")
                tam_mb = f"{st.st_size / (1024 * 1024):.2f} MB" if st.st_size >= 512 * 1024 else f"{st.st_size / 1024:.1f} KB"
            except OSError:
                pass
        bases.append({"nome": nome, "disponivel": existe, "atualizado_em": atualizado, "tamanho": tam_mb, "detalhe": obs or os.path.basename(caminho)})

    checar("Planilha Panorama PAC", os.path.join(pasta_base, "PANORAMA - PAC ORIGINAL - PAC SELEÇÕES - 2026.xlsx"), "Carteira PAC Original e Seleções")
    checar("Base Monitoramento (INFORMS)", os.path.join(pasta_base, "Ações do Cronograma.xlsx"), "Sincronizada c/ serviço ArcGIS CONDER")
    info_u = acesso.info_armazenamento()
    checar("Cadastro de Usuários (CGAPE)", info_u["caminho"], info_u["origem"])
    try:
        import controle_prazos as cp
        c_prz = cp.caminho_dados() if os.path.isfile(cp.caminho_dados()) else cp.caminho_reserva_dados()
        checar("Cadastro Controle de Prazos", c_prz, "Rede" if os.path.isfile(cp.caminho_dados()) else "Reserva local")
    except Exception:
        pass
    try:
        import doe_monitor as dm
        checar("Base Diário Oficial (DOE)", dm.caminho_dados(), "Publicações indexadas")
    except Exception:
        pass
    return bases


# --------------------------------------------------- endpoints da API -----
def api_dados(sessao: dict | None, pasta_base: str) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)

    dados_brutos, gravavel = acesso._carregar()
    usuarios = acesso.listar_usuarios()
    politicas = acesso.obter_politicas(dados_brutos)
    armazenamento = acesso.info_armazenamento()
    armazenamento["revisao"] = (dados_brutos or {}).get("revisao", 0)
    armazenamento["alterado_em"] = (dados_brutos or {}).get("alterado_em") or "—"

    eventos = _coletar_eventos_unificados(pasta_base, limite=800)
    logs_app = _ler_linhas_log_aplicacao(limite=350)
    logs_vigia, status_vigia = _ler_linhas_log_vigia(pasta_base, limite=250)
    backups = _listar_backups_usuarios(limite=40)
    bases = _diagnostico_bases(pasta_base)

    agora = relogio.agora_bahia()
    hoje_prefix = agora.strftime("%Y-%m-%d")
    sete_dias = (agora - dt.timedelta(days=7)).isoformat()

    logins_hoje = sum(1 for e in eventos if e.get("tipo") == "login_ok" and str(e.get("quando") or "").startswith(hoje_prefix))
    logins_7d = sum(1 for e in eventos if e.get("tipo") == "login_ok" and str(e.get("quando") or "") >= sete_dias)
    falhas_7d = sum(1 for e in eventos if str(e.get("tipo") or "") in ("login_recusado", "login_senha_incorreta", "conta_bloqueada", "acesso_admin_negado",
                                                                 "login_bloqueado", "troca_senha_falha", "troca_senha_bloqueado",
                                                                 "integridade_violada") and str(e.get("quando") or "") >= sete_dias)
    edicoes_total = sum(1 for e in eventos if e.get("categoria") in ("edicao", "admin"))
    avisos_log = sum(1 for l in logs_app if l.get("nivel") in ("WARNING", "ERROR", "CRITICAL"))

    return {
        "ok": True,
        "admin_atual": admin_user,
        "gravavel": bool(gravavel),
        "armazenamento": armazenamento,
        "status_vigia": status_vigia,
        "usuarios": usuarios,
        "politicas": politicas,
        "bases": bases,
        "eventos": eventos,
        "logs_app": logs_app,
        "logs_vigia": logs_vigia,
        "backups": backups,
        "resumo": {
            "total_usuarios": len(usuarios),
            "ativos": sum(1 for u in usuarios if u["ativo"]),
            "inativos": sum(1 for u in usuarios if not u["ativo"]),
            "admins": sum(1 for u in usuarios if u["perfil"] == "admin" and u["ativo"]),
            "provisorias": sum(1 for u in usuarios if u["trocar_senha"]),
            "bloqueados": sum(1 for u in usuarios if u["bloqueado_ativo"]),
            "logins_hoje": logins_hoje,
            "logins_7d": logins_7d,
            "falhas_7d": falhas_7d,
            "edicoes_total": edicoes_total,
            "avisos_log": avisos_log,
        },
    }


def api_criar_usuario(sessao: dict | None, payload: dict | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    p = payload or {}
    try:
        chave = acesso.criar_usuario(
            usuario=p.get("usuario"),
            nome=p.get("nome"),
            senha_provisoria=p.get("senha"),
            secoes=p.get("secoes"),
            perfil=p.get("perfil") or "usuario",
            por=admin_user,
            permissoes=p.get("permissoes"),
            cargo=p.get("cargo") or "",
            email=p.get("email") or "",
            observacao=p.get("observacao") or "",
            exigir_troca=bool(p.get("exigir_troca", True)),
            dias_validade=p.get("dias_validade"),
        )
        return {"ok": True, "usuario": chave, "mensagem": f"Usuário '{chave}' criado com sucesso."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


def api_alterar_usuario(sessao: dict | None, payload: dict | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    p = payload or {}
    try:
        destino = acesso.alterar_usuario(
            usuario=p.get("usuario"),
            novo_usuario=p.get("novo_usuario"),
            nome=p.get("nome"),
            secoes=p.get("secoes"),
            perfil=p.get("perfil"),
            ativo=p.get("ativo"),
            por=admin_user,
            permissoes=p.get("permissoes"),
            cargo=p.get("cargo"),
            email=p.get("email"),
            observacao=p.get("observacao"),
            forcar_troca_senha=p.get("forcar_troca_senha"),
        )
        return {"ok": True, "usuario": destino, "mensagem": f"Configurações de '{destino}' salvas com sucesso."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


def api_redefinir_senha(sessao: dict | None, payload: dict | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    p = payload or {}
    try:
        chave = acesso.redefinir_senha(
            usuario=p.get("usuario"),
            senha_provisoria=p.get("senha"),
            por=admin_user,
            exigir_troca=bool(p.get("exigir_troca", True)),
            dias_validade=p.get("dias_validade"),
        )
        return {"ok": True, "usuario": chave, "mensagem": f"Nova senha definida para '{chave}'."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


def api_desbloquear(sessao: dict | None, usuario: str | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    try:
        chave = acesso.desbloquear(usuario, por=admin_user)
        return {"ok": True, "usuario": chave, "mensagem": f"Conta '{chave}' desbloqueada."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


def api_excluir_usuario(sessao: dict | None, usuario: str | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    try:
        chave = acesso.excluir_usuario(usuario, por=admin_user)
        return {"ok": True, "usuario": chave, "mensagem": f"Usuário '{chave}' removido do sistema."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


def api_salvar_politicas(sessao: dict | None, payload: dict | None) -> dict:
    ok, admin_user = _exigir_admin(sessao)
    if not ok:
        return dict(_NEGADO)
    try:
        pol = acesso.salvar_politicas(payload or {}, por=admin_user)
        return {"ok": True, "politicas": pol, "mensagem": "Políticas de credenciais e segurança atualizadas."}
    except Exception as exc:
        return {"ok": False, "mensagem": str(exc)}


# ------------------------------------------- relatórios de auditoria ------
def gerar_relatorio_html_bytes(sessao: dict | None, pasta_base: str) -> tuple[bytes, str]:
    snap = api_dados(sessao, pasta_base)
    if not snap.get("ok"):
        raise PermissionError(snap.get("mensagem") or "Acesso negado")

    agora = relogio.agora_bahia()
    nome_arq = f"RELATORIO AUDITORIA ADMIN CGAPE_{agora:%d-%m-%Y_%Hh%M}.html"
    e = _html.escape
    res = snap["resumo"]
    pol = snap["politicas"]
    arm = snap["armazenamento"]

    linhas_usr = []
    for u in snap["usuarios"]:
        perms = [k for k, v in (u.get("permissoes") or {}).items() if v]
        st = "Inativo" if not u["ativo"] else ("Bloqueado" if u["bloqueado_ativo"] else ("Senha Provisória" if u["trocar_senha"] else "Ativo"))
        linhas_usr.append(
            f"<tr><td><b>{e(u['nome'])}</b><br><small>{e(u['usuario'])}</small></td>"
            f"<td>{e(u['perfil'].upper())}</td>"
            f"<td>{e(', '.join(u['secoes']))}</td>"
            f"<td>{e(', '.join(perms) or 'Padrão')}</td>"
            f"<td>{e(st)}</td>"
            f"<td>{e(_fmt_iso_br(u.get('ultimo_login')))} ({u.get('total_logins', 0)}x)</td></tr>"
        )

    linhas_ev = []
    for ev in snap["eventos"][:250]:
        linhas_ev.append(
            f"<tr><td>{e(_fmt_iso_br(ev.get('quando')))}</td>"
            f"<td>{e(ev.get('categoria', '').upper())}</td>"
            f"<td>{e(ev.get('tipo', ''))}</td>"
            f"<td><b>{e(ev.get('usuario') or '—')}</b></td>"
            f"<td>{e(ev.get('modo') or '')} · {e(ev.get('origem') or '')}</td>"
            f"<td>{e(ev.get('detalhe') or '')}</td></tr>"
        )

    linhas_log = []
    for lg in snap["logs_app"][:120]:
        linhas_log.append(
            f"<tr><td>{e(lg.get('quando', ''))}</td><td><b>{e(lg.get('nivel', ''))}</b></td>"
            f"<td>{e(lg.get('modulo', ''))}</td><td>{e(lg.get('mensagem', ''))}</td></tr>"
        )

    doc = f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<title>CGAPE — Relatório de Gestão e Auditoria do Administrador</title>
<style>
{iv.CSS_TOKENS}
body {{ margin:0; font-family:var(--ivp-fonte); background:#F2F4F7; color:#0B1F3F; }}
.wrap {{ max-width:1360px; margin:0 auto; padding:24px 32px 48px; }}
.kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:12px; margin:18px 0 24px; }}
.kpi {{ background:#fff; border:1px solid #D8DCE3; border-left:4px solid #0B5CAD; border-radius:10px; padding:12px 16px; }}
.kpi small {{ display:block; font-size:11px; font-weight:700; color:#5B6576; text-transform:uppercase; }}
.kpi strong {{ font-size:24px; display:block; margin-top:4px; }}
h2 {{ font-size:16px; text-transform:uppercase; margin:26px 0 10px; color:#0B1F3F; border-bottom:2px solid #D8DCE3; padding-bottom:6px; }}
.meta-box {{ background:#fff; border:1px solid #D8DCE3; border-radius:10px; padding:14px 18px; font-size:13px; line-height:1.6; }}
table.ivp-tabela th, table.ivp-tabela td {{ font-size:12.5px; padding:7px 10px; vertical-align:top; }}
@media print {{ body {{ background:#fff; }} .nao-imprimir {{ display:none; }} }}
</style></head><body>
<div class="ivp-cabecalho">
  <div class="ivp-titulo">CGAPE — RELATÓRIO DE AUDITORIA E GESTÃO DE ACESSOS</div>
  <div class="ivp-subtitulo">GERADO EM {agora:%d/%m/%Y ÀS %H:%M} POR {e(snap['admin_atual'].upper())}</div>
</div>
<div class="wrap">
  <div class="nao-imprimir" style="text-align:right;margin-bottom:10px">
    <button class="ivp-botao" style="padding:8px 16px;font-size:13px" onclick="window.print()">Imprimir / Salvar PDF</button>
  </div>
  <div class="kpis">
    <div class="kpi"><small>Usuários Ativos</small><strong>{res['ativos']} / {res['total_usuarios']}</strong></div>
    <div class="kpi"><small>Senhas Provisórias</small><strong>{res['provisorias']}</strong></div>
    <div class="kpi"><small>Contas Bloqueadas</small><strong>{res['bloqueados']}</strong></div>
    <div class="kpi"><small>Logins (Hoje / 7d)</small><strong>{res['logins_hoje']} / {res['logins_7d']}</strong></div>
    <div class="kpi"><small>Edições & Ações Admin</small><strong>{res['edicoes_total']}</strong></div>
    <div class="kpi"><small>Avisos no Log</small><strong>{res['avisos_log']}</strong></div>
  </div>

  <div class="meta-box">
    <b>Armazenamento de Credenciais:</b> {e(arm['origem'])} · Revisão #{arm['revisao']} (última alteração: {e(str(arm['alterado_em']))}) · Backups salvos: {arm['backups']}<br>
    <b>Políticas Ativas:</b> Validade provisória = {pol['dias_provisoria']} dias · Bloqueio = {pol['max_tentativas']} tentativas ({pol['minutos_bloqueio']} min) · Tamanho mínimo = {pol['tamanho_minimo']} caracteres · Acesso Livre = {e(', '.join(pol['secoes_livre']))}<br>
    <b>Vigia de Sincronização:</b> {e(snap['status_vigia'])}
  </div>

  <h2>1. Cadastro de Usuários e Permissões ({len(snap['usuarios'])})</h2>
  <table class="ivp-tabela">
    <thead><tr><th>Nome / Usuário</th><th>Perfil</th><th>Seções</th><th>Permissões Especiais</th><th>Situação</th><th>Último Login</th></tr></thead>
    <tbody>{''.join(linhas_usr)}</tbody>
  </table>

  <h2>2. Monitoramento Recente de Acessos, Administração e Edições</h2>
  <table class="ivp-tabela">
    <thead><tr><th>Data/Hora (Bahia)</th><th>Categoria</th><th>Evento</th><th>Usuário</th><th>Origem</th><th>Detalhes</th></tr></thead>
    <tbody>{''.join(linhas_ev) or '<tr><td colspan="6">Sem eventos registrados.</td></tr>'}</tbody>
  </table>

  <h2>3. Últimos Registros do Log Técnico (cgape.log)</h2>
  <table class="ivp-tabela">
    <thead><tr><th>Data/Hora</th><th>Nível</th><th>Módulo</th><th>Mensagem</th></tr></thead>
    <tbody>{''.join(linhas_log) or '<tr><td colspan="4">Sem entradas no log local.</td></tr>'}</tbody>
  </table>
</div></body></html>"""
    return doc.encode("utf-8"), nome_arq


def gerar_relatorio_xlsx_bytes(sessao: dict | None, pasta_base: str) -> tuple[bytes, str]:
    snap = api_dados(sessao, pasta_base)
    if not snap.get("ok"):
        raise PermissionError(snap.get("mensagem") or "Acesso negado")

    agora = relogio.agora_bahia()
    nome_arq = f"AUDITORIA_ADMIN_CGAPE_{agora:%d-%m-%Y_%Hh%M}.xlsx"

    wb = openpyxl.Workbook()
    f_cab = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_cab = PatternFill("solid", fgColor="FF0B1F3F")

    def estilizar(ws, larguras):
        for cel in ws[1]:
            cel.font = f_cab
            cel.fill = fill_cab
            cel.alignment = Alignment(horizontal="center", vertical="center")
        for idx, larg in enumerate(larguras, 1):
            col_letra = openpyxl.utils.get_column_letter(idx)
            ws.column_dimensions[col_letra].width = larg
        ws.freeze_panes = "A2"

    # Aba 1: Usuários
    ws_u = wb.active
    ws_u.title = "Usuarios_e_Permissoes"
    ws_u.append(["Usuário (Login)", "Nome", "E-mail", "Perfil", "Cargo / Setor", "Ativo", "Seções Liberadas",
                 "Editar Prazos", "Alerta DOE", "Módulo Restrito Prazos", "Troca de Senha Pendente",
                 "Expira em", "Bloqueado", "Total Logins", "Último Login", "Senha Alterada em", "Observação"])
    for u in snap["usuarios"]:
        pm = u.get("permissoes") or {}
        ws_u.append([
            u["usuario"], u["nome"], u.get("email") or "", u["perfil"], u.get("cargo") or "",
            "SIM" if u["ativo"] else "NÃO", ", ".join(u["secoes"]),
            "SIM" if pm.get("editar_prazos") else "NÃO",
            "SIM" if pm.get("alerta_doe") else "NÃO",
            "SIM" if pm.get("sistema_prisional") else "NÃO",
            "SIM" if u["trocar_senha"] else "NÃO",
            _fmt_iso_br(u.get("provisoria_expira_em")),
            "SIM" if u["bloqueado_ativo"] else "NÃO",
            u.get("total_logins", 0),
            _fmt_iso_br(u.get("ultimo_login")),
            _fmt_iso_br(u.get("senha_alterada_em")),
            u.get("observacao") or "",
        ])
    estilizar(ws_u, [22, 26, 34, 12, 20, 10, 20, 14, 14, 20, 20, 20, 12, 13, 22, 22, 32])

    # Aba 2: Auditoria de Acessos e Edições
    ws_e = wb.create_sheet("Acessos_e_Edicoes")
    ws_e.append(["Data/Hora (Bahia)", "Categoria", "Tipo de Evento", "Usuário", "Alvo / Registro", "Modo", "Máquina / IP / Origem", "Detalhes"])
    for ev in snap["eventos"]:
        ws_e.append([
            _fmt_iso_br(ev.get("quando")),
            ev.get("categoria") or "",
            ev.get("tipo") or "",
            ev.get("usuario") or "",
            ev.get("alvo") or "",
            ev.get("modo") or "",
            ev.get("origem") or "",
            ev.get("detalhe") or "",
        ])
    estilizar(ws_e, [22, 16, 24, 22, 20, 14, 22, 65])

    # Aba 3: Logs Técnicos
    ws_l = wb.create_sheet("Logs_Sistema")
    ws_l.append(["Fonte", "Data/Hora", "Nível", "Módulo", "Mensagem"])
    for lg in snap["logs_app"]:
        ws_l.append(["cgape.log", lg.get("quando") or "", lg.get("nivel") or "", lg.get("modulo") or "", lg.get("mensagem") or ""])
    for lg in snap["logs_vigia"]:
        ws_l.append(["vigia_sync", lg.get("quando") or "", lg.get("nivel") or "", lg.get("modulo") or "", lg.get("mensagem") or ""])
    estilizar(ws_l, [14, 22, 12, 16, 85])

    # O login digitado numa tentativa recusada (e outros textos de usuário)
    # chega aqui: nada que comece com "=" vira fórmula (achado M2).
    seguranca.neutralizar_planilha(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), nome_arq


# ------------------------------------------- interface HTML (#adm-overlay) --
HTML_JANELA = r"""
<style>
#adm-overlay {
  position: fixed; inset: 0; z-index: 9600;
  background: var(--adm-bg, #F2F4F7); color: var(--adm-fg, #0B1F3F);
  display: flex; flex-direction: column; font-family: 'Roboto','Segoe UI',Arial,sans-serif;
  --adm-bg: #F2F4F7; --adm-card: #FFFFFF; --adm-card-alt: #F7F9FC; --adm-borda: #D8DCE3;
  --adm-fg: #0B1F3F; --adm-muted: #5B6576; --adm-azul: #0B5CAD; --adm-input: #FFFFFF;
}
html[data-tema="escuro"] #adm-overlay {
  --adm-bg: #0A1628; --adm-card: #13233B; --adm-card-alt: #0E1B30; --adm-borda: #1E3454;
  --adm-fg: #EAF0F7; --adm-muted: #A9B8CC; --adm-azul: #3B8EEA; --adm-input: #0A1628;
}
#adm-overlay[hidden] { display: none !important; }

.adm-topo {
  background: linear-gradient(135deg, #071326 0%, #0B1F3F 65%, #12315E 100%);
  color: #FFF; padding: 14px 28px 0; border-bottom: 1px solid rgba(125,187,243,.22); flex: none;
}
.adm-topo-linha { display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-wrap: wrap; }
.adm-tit-bloco { display: flex; align-items: center; gap: 12px; }
.adm-escudo {
  width: 38px; height: 38px; border-radius: 10px; background: rgba(79,163,224,.18);
  border: 1px solid rgba(79,163,224,.4); display: flex; align-items: center; justify-content: center; color: #7DBBF3;
}
.adm-tit { font-size: 19px; font-weight: 800; letter-spacing: .3px; margin: 0; }
.adm-sub { font-size: 12px; color: #B4C7E0; margin-top: 2px; }
.adm-acoes-topo { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
.adm-btn-topo {
  background: rgba(255,255,255,.09); color: #EAF0F7; border: 1px solid rgba(255,255,255,.2);
  border-radius: 8px; padding: 7px 13px; font-size: 12.5px; font-weight: 700; cursor: pointer; font-family: inherit;
}
.adm-btn-topo:hover { background: rgba(79,163,224,.25); border-color: #7DBBF3; }
.adm-btn-fechar { background: rgba(198,40,40,.22); border-color: rgba(255,138,128,.35); }
.adm-btn-fechar:hover { background: rgba(198,40,40,.42); border-color: #FF8A80; }

.adm-abas { display: flex; gap: 4px; margin-top: 12px; overflow-x: auto; }
.adm-aba {
  background: transparent; color: #B4C7E0; border: none; border-bottom: 3px solid transparent;
  padding: 9px 15px; font-size: 13px; font-weight: 700; cursor: pointer; font-family: inherit; white-space: nowrap;
}
.adm-aba:hover { color: #FFF; background: rgba(255,255,255,.05); border-radius: 8px 8px 0 0; }
.adm-aba.ativa { color: #FFF; border-bottom-color: #4FA3E0; background: rgba(79,163,224,.14); border-radius: 8px 8px 0 0; }

.adm-corpo { flex: 1; overflow-y: auto; padding: 20px 28px 40px; }
.adm-container { max-width: 1480px; margin: 0 auto; }
.adm-secao { display: none; }
.adm-secao.ativa { display: block; }

.adm-aviso-rede {
  margin-bottom: 16px; padding: 11px 15px; border-radius: 10px; font-size: 13px; font-weight: 600;
  background: rgba(230,138,0,.15); border: 1px solid rgba(230,138,0,.45); color: var(--adm-fg);
}

.adm-kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 12px; margin-bottom: 18px; }
.adm-kpi {
  background: var(--adm-card); border: 1px solid var(--adm-borda); border-left: 4px solid var(--c, #0B5CAD);
  border-radius: 11px; padding: 14px 16px;
}
.adm-kpi-rot { font-size: 11px; font-weight: 800; text-transform: uppercase; letter-spacing: .5px; color: var(--adm-muted); }
.adm-kpi-val { font-size: 26px; font-weight: 800; margin: 5px 0 3px; font-variant-numeric: tabular-nums; }
.adm-kpi-sub { font-size: 12px; color: var(--adm-muted); }

.adm-card {
  background: var(--adm-card); border: 1px solid var(--adm-borda); border-radius: 12px;
  padding: 18px 20px; margin-bottom: 18px;
}
.adm-card-tit {
  font-size: 15px; font-weight: 800; margin: 0 0 12px; display: flex; align-items: center;
  justify-content: space-between; gap: 12px; flex-wrap: wrap;
}
.adm-grade-2 { display: grid; grid-template-columns: 1.2fr 1fr; gap: 16px; }
@media (max-width: 980px) { .adm-grade-2 { grid-template-columns: 1fr; } }

.adm-barra-filtros { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 12px; }
.adm-input, .adm-select, .adm-textarea {
  padding: 8px 12px; border-radius: 8px; border: 1px solid var(--adm-borda);
  background: var(--adm-input); color: var(--adm-fg); font: inherit; font-size: 13px;
}
.adm-input:focus, .adm-select:focus, .adm-textarea:focus { outline: 2px solid var(--adm-azul); border-color: transparent; }
.adm-pilula {
  padding: 6px 12px; border-radius: 999px; border: 1px solid var(--adm-borda);
  background: var(--adm-card-alt); color: var(--adm-muted); font: inherit; font-size: 12px; font-weight: 700; cursor: pointer;
}
.adm-pilula.ativa { background: #0B5CAD; color: #FFF; border-color: #0B5CAD; }

.adm-btn {
  padding: 8px 15px; border-radius: 8px; border: none; font: inherit; font-size: 13px; font-weight: 700;
  cursor: pointer; background: #0B5CAD; color: #FFF; display: inline-flex; align-items: center; gap: 6px;
}
.adm-btn:hover { background: #094A8C; }
.adm-btn-sec { background: var(--adm-card-alt); color: var(--adm-fg); border: 1px solid var(--adm-borda); }
.adm-btn-sec:hover { border-color: var(--adm-azul); color: var(--adm-azul); background: var(--adm-card-alt); }
.adm-btn-perigo { background: rgba(198,40,40,.14); color: #EF5350; border: 1px solid rgba(198,40,40,.35); }
.adm-btn-perigo:hover { background: #C62828; color: #FFF; }
.adm-btn-mini { padding: 5px 9px; font-size: 11.5px; border-radius: 6px; }

.adm-tabela-wrap { overflow-x: auto; border: 1px solid var(--adm-borda); border-radius: 10px; }
table.adm-tb { width: 100%; border-collapse: collapse; font-size: 12.8px; }
table.adm-tb th {
  background: #0B1F3F; color: #FFF; text-align: left; padding: 9px 12px; font-size: 11px;
  text-transform: uppercase; letter-spacing: .5px; white-space: nowrap;
}
table.adm-tb td { padding: 9px 12px; border-bottom: 1px solid var(--adm-borda); vertical-align: middle; }
table.adm-tb tr:last-child td { border-bottom: none; }
table.adm-tb tr:hover td { background: rgba(79,163,224,.06); }

.adm-tag {
  display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 10.5px; font-weight: 800;
  margin: 1px 2px 1px 0; white-space: nowrap;
}
.adm-tag-verde { background: rgba(46,125,50,.18); color: #4CAF50; border: 1px solid rgba(76,175,80,.35); }
.adm-tag-azul { background: rgba(11,92,173,.18); color: #5CA9F7; border: 1px solid rgba(92,169,247,.35); }
.adm-tag-laranja { background: rgba(230,138,0,.18); color: #FFA726; border: 1px solid rgba(255,167,38,.35); }
.adm-tag-vermelho { background: rgba(198,40,40,.18); color: #EF5350; border: 1px solid rgba(239,83,80,.35); }
.adm-tag-cinza { background: rgba(140,150,165,.16); color: var(--adm-muted); border: 1px solid var(--adm-borda); }
html:not([data-tema="escuro"]) .adm-tag-verde { color: #1B5E20; background: #E6F4EA; }
html:not([data-tema="escuro"]) .adm-tag-azul { color: #0B5CAD; background: #E8F0FE; }
html:not([data-tema="escuro"]) .adm-tag-laranja { color: #B06000; background: #FEF3E0; }
html:not([data-tema="escuro"]) .adm-tag-vermelho { color: #B71C1C; background: #FCE8E6; }

/* Modais internos do Admin */
.adm-modal-bg {
  position: fixed; inset: 0; z-index: 9700; background: rgba(5,12,24,.68);
  display: flex; align-items: center; justify-content: center; padding: 20px;
}
.adm-modal-bg[hidden] { display: none !important; }
.adm-modal {
  background: var(--adm-card); color: var(--adm-fg); border: 1px solid var(--adm-borda);
  border-radius: 14px; width: 580px; max-width: 100%; max-height: 90vh; overflow-y: auto;
  padding: 22px 24px; box-shadow: 0 20px 60px rgba(0,0,0,.45);
}
.adm-modal h3 { margin: 0 0 4px; font-size: 17px; font-weight: 800; }
.adm-modal-sub { font-size: 12.5px; color: var(--adm-muted); margin: 0 0 16px; }
.adm-form-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
@media (max-width: 560px) { .adm-form-grid { grid-template-columns: 1fr; } }
.adm-campo { display: flex; flex-direction: column; gap: 5px; margin-bottom: 11px; }
.adm-campo label { font-size: 11.5px; font-weight: 800; text-transform: uppercase; color: var(--adm-muted); }
.adm-checks { display: flex; flex-wrap: wrap; gap: 8px; padding: 8px 10px; border-radius: 8px; background: var(--adm-card-alt); border: 1px solid var(--adm-borda); }
.adm-check-item { display: inline-flex; align-items: center; gap: 6px; font-size: 12.5px; font-weight: 600; cursor: pointer; margin-right: 8px; }
.adm-msg-feedback { min-height: 18px; font-size: 12.5px; font-weight: 700; margin: 6px 0; }
.adm-cred-box {
  background: var(--adm-card-alt); border: 1px dashed var(--adm-azul); border-radius: 10px;
  padding: 12px 14px; font-family: Consolas, monospace; font-size: 13px; white-space: pre-wrap; margin: 10px 0;
}
</style>

<div id="adm-overlay" hidden role="dialog" aria-modal="true" aria-label="Painel de Gestão do Administrador">
  <header class="adm-topo">
    <div class="adm-topo-linha">
      <div class="adm-tit-bloco">
        <div class="adm-escudo" aria-hidden="true">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path>
            <path d="M9 12l2 2 4-4"></path>
          </svg>
        </div>
        <div>
          <h1 class="adm-tit">Painel de Gestão do Administrador</h1>
          <div class="adm-sub" id="admSubInfo">Controle de usuários, credenciais, permissões, auditoria de acessos/edições e logs</div>
        </div>
      </div>
      <div class="adm-acoes-topo">
        <button type="button" class="adm-btn-topo" id="admBtnAtualizar" title="Recarregar informações">↻ Atualizar</button>
        <button type="button" class="adm-btn-topo" id="admBtnRelHtml" title="Gerar relatório executivo de auditoria em HTML">📄 Relatório HTML</button>
        <button type="button" class="adm-btn-topo" id="admBtnRelXlsx" title="Exportar auditoria completa para Excel">📊 Exportar Excel</button>
        <button type="button" class="adm-btn-topo adm-btn-fechar" id="admBtnFechar">← Voltar ao Início</button>
      </div>
    </div>
    <nav class="adm-abas" id="admAbas" role="tablist" aria-label="Seções do Painel do Administrador">
      <button type="button" class="adm-aba ativa" role="tab" aria-selected="true" data-aba="visao">1. Visão Geral</button>
      <button type="button" class="adm-aba" role="tab" aria-selected="false" tabindex="-1" data-aba="usuarios">2. Usuários & Permissões</button>
      <button type="button" class="adm-aba" role="tab" aria-selected="false" tabindex="-1" data-aba="politicas">3. Políticas & Credenciais</button>
      <button type="button" class="adm-aba" role="tab" aria-selected="false" tabindex="-1" data-aba="auditoria">4. Acessos & Edições</button>
      <button type="button" class="adm-aba" role="tab" aria-selected="false" tabindex="-1" data-aba="logs">5. Relatórios de Log</button>
    </nav>
  </header>

  <div class="adm-corpo">
    <div class="adm-container">
      <div id="admAvisoModoLeitura" class="adm-aviso-rede" hidden></div>

      <!-- ABA 1: VISÃO GERAL -->
      <section class="adm-secao ativa" id="adm-sec-visao">
        <div class="adm-kpis" id="admKpis"></div>

        <div class="adm-grade-2">
          <div class="adm-card">
            <h2 class="adm-card-tit">
              <span>Últimos Acessos e Eventos de Segurança</span>
              <button type="button" class="adm-btn adm-btn-sec adm-btn-mini" onclick="admTrocarAba('auditoria')">Ver todos →</button>
            </h2>
            <div class="adm-tabela-wrap">
              <table class="adm-tb">
                <thead><tr><th>Data/Hora</th><th>Usuário</th><th>Evento</th><th>Modo / Origem</th></tr></thead>
                <tbody id="admTbUltimosAcessos"></tbody>
              </table>
            </div>
          </div>

          <div class="adm-card">
            <h2 class="adm-card-tit"><span>Saúde das Bases e Armazenamento</span></h2>
            <div id="admInfoArmazenamento" style="font-size:12.5px;color:var(--adm-muted);margin-bottom:10px;line-height:1.5"></div>
            <div class="adm-tabela-wrap">
              <table class="adm-tb">
                <thead><tr><th>Base / Recurso</th><th>Status</th><th>Última Atualização</th></tr></thead>
                <tbody id="admTbBases"></tbody>
              </table>
            </div>
          </div>
        </div>

        <div class="adm-card">
          <h2 class="adm-card-tit">
            <span>Últimas Edições e Ações Administrativas Registradas</span>
            <button type="button" class="adm-btn adm-btn-sec adm-btn-mini" onclick="admIrEdicoes()">Filtrar edições →</button>
          </h2>
          <div class="adm-tabela-wrap">
            <table class="adm-tb">
              <thead><tr><th>Data/Hora</th><th>Categoria</th><th>Responsável</th><th>Alvo</th><th>Resumo da Alteração</th></tr></thead>
              <tbody id="admTbUltimasEdicoes"></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- ABA 2: USUÁRIOS & PERMISSÕES -->
      <section class="adm-secao" id="adm-sec-usuarios">
        <div class="adm-card">
          <div class="adm-card-tit">
            <span>Gestão de Usuários, Seções e Credenciais Específicas</span>
            <button type="button" class="adm-btn" id="admBtnNovoUsuario">+ Novo Usuário</button>
          </div>
          <div class="adm-barra-filtros" id="admPilulasUsuarios">
            <button type="button" class="adm-pilula ativa" data-f="TODOS">Todos</button>
            <button type="button" class="adm-pilula" data-f="ATIVOS">Ativos</button>
            <button type="button" class="adm-pilula" data-f="ADMINS">Administradores</button>
            <button type="button" class="adm-pilula" data-f="PROVISORIA">Senha Provisória</button>
            <button type="button" class="adm-pilula" data-f="BLOQUEADOS">Bloqueados / Expirados</button>
            <button type="button" class="adm-pilula" data-f="INATIVOS">Inativos</button>
            <input type="search" id="admBuscaUsuario" class="adm-input" aria-label="Buscar usuário por nome, login, cargo ou e-mail" style="margin-left:auto;min-width:240px" placeholder="Buscar nome, login, cargo ou e-mail...">
          </div>
          <div class="adm-tabela-wrap">
            <table class="adm-tb">
              <thead>
                <tr>
                  <th>Nome / Login</th>
                  <th>Perfil</th>
                  <th>Seções Liberadas</th>
                  <th>Permissões Especiais</th>
                  <th>Situação da Conta / Senha</th>
                  <th>Último Acesso</th>
                  <th>Ações de Gestão</th>
                </tr>
              </thead>
              <tbody id="admTbUsuarios"></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- ABA 3: POLÍTICAS & CREDENCIAIS -->
      <section class="adm-secao" id="adm-sec-politicas">
        <div class="adm-grade-2">
          <form class="adm-card" id="admFormPoliticas">
            <h2 class="adm-card-tit"><span>Políticas Globais de Senhas, Bloqueio e Acesso Livre</span></h2>
            <div class="adm-form-grid">
              <div class="adm-campo">
                <label for="polDiasProv">Validade da Senha Provisória (dias)</label>
                <input type="number" id="polDiasProv" class="adm-input" min="1" max="90" required>
              </div>
              <div class="adm-campo">
                <label for="polTamMin">Tamanho Mínimo da Senha (caracteres)</label>
                <input type="number" id="polTamMin" class="adm-input" min="6" max="32" required>
              </div>
              <div class="adm-campo">
                <label for="polMaxTent">Tentativas Erradas até Bloquear</label>
                <input type="number" id="polMaxTent" class="adm-input" min="3" max="20" required>
              </div>
              <div class="adm-campo">
                <label for="polMinBloq">Duração do Bloqueio Automático (min)</label>
                <input type="number" id="polMinBloq" class="adm-input" min="1" max="240" required>
              </div>
            </div>
            <div class="adm-campo">
              <label>Regras Obrigatórias na Criação/Troca de Senha pelo Usuário</label>
              <div class="adm-checks">
                <label class="adm-check-item"><input type="checkbox" id="polLetra"> Exigir letra</label>
                <label class="adm-check-item"><input type="checkbox" id="polNumero"> Exigir número</label>
                <label class="adm-check-item"><input type="checkbox" id="polEspecial"> Exigir caractere especial</label>
                <label class="adm-check-item"><input type="checkbox" id="polSemLogin"> Proibir conter o login na senha</label>
              </div>
            </div>
            <div class="adm-campo">
              <label>Modo "ACESSO LIVRE" (Sem Login) e Seções Liberadas</label>
              <div class="adm-checks" style="margin-bottom:8px">
                <label class="adm-check-item"><input type="checkbox" id="polAcessoLivreAtivo" checked> Habilitar botão "ACESSO LIVRE" na tela de login</label>
              </div>
              <div class="adm-checks">
                <label class="adm-check-item"><input type="checkbox" name="polSecLivre" value="PAC"> Balanço PAC</label>
                <label class="adm-check-item"><input type="checkbox" name="polSecLivre" value="MON"> Monitoramento</label>
                <label class="adm-check-item"><input type="checkbox" name="polSecLivre" value="PRZ"> Controle de Prazos</label>
                <label class="adm-check-item"><input type="checkbox" name="polSecLivre" value="DOE"> Diário Oficial (DOE)</label>
              </div>
            </div>
            <div class="adm-msg-feedback" id="polFeedback"></div>
            <button type="submit" class="adm-btn">Salvar Políticas de Segurança</button>
          </form>

          <div>
            <form class="adm-card" id="admFormMinhaSenha">
              <h2 class="adm-card-tit"><span>Alterar Minha Própria Senha (Administrador)</span></h2>
              <div class="adm-campo">
                <label for="admMinhaAtual">Senha Atual</label>
                <input type="password" id="admMinhaAtual" class="adm-input" autocomplete="current-password">
              </div>
              <div class="adm-form-grid">
                <div class="adm-campo">
                  <label for="admMinhaNova">Nova Senha</label>
                  <input type="password" id="admMinhaNova" class="adm-input" autocomplete="new-password">
                </div>
                <div class="adm-campo">
                  <label for="admMinhaConf">Confirmar Nova Senha</label>
                  <input type="password" id="admMinhaConf" class="adm-input" autocomplete="new-password">
                </div>
              </div>
              <div class="adm-msg-feedback" id="admMinhaFeedback"></div>
              <button type="submit" class="adm-btn adm-btn-sec">Atualizar Minha Senha</button>
            </form>

            <div class="adm-card">
              <h2 class="adm-card-tit"><span>Criptografia e Backups Automáticos</span></h2>
              <div id="admResumoCripto" style="font-size:12.8px;line-height:1.6;color:var(--adm-muted)"></div>
            </div>
          </div>
        </div>
      </section>

      <!-- ABA 4: MONITORAMENTO DE ACESSOS & EDIÇÕES -->
      <section class="adm-secao" id="adm-sec-auditoria">
        <div class="adm-card">
          <div class="adm-card-tit">
            <span>Trilha Unificada de Monitoramento: Acessos, Credenciais, Edições e Sincronizações</span>
            <span id="admContadorEventos" style="font-size:12px;color:var(--adm-muted)"></span>
          </div>
          <div class="adm-barra-filtros" id="admPilulasEventos">
            <button type="button" class="adm-pilula ativa" data-c="TODOS">Todos</button>
            <button type="button" class="adm-pilula" data-c="ACESSOS">Logins & Acessos</button>
            <button type="button" class="adm-pilula" data-c="FALHAS">Falhas & Bloqueios</button>
            <button type="button" class="adm-pilula" data-c="ADMIN">Gestão de Usuários & Senhas</button>
            <button type="button" class="adm-pilula" data-c="EDICOES">Edições no Sistema</button>
            <button type="button" class="adm-pilula" data-c="SYNC">Sincronizações (Git/Vigia)</button>
          </div>
          <div class="adm-barra-filtros">
            <select id="admFiltroEvUsuario" class="adm-select" aria-label="Filtrar eventos por usuário"><option value="">Todos os usuários</option></select>
            <input type="search" id="admBuscaEventos" class="adm-input" aria-label="Pesquisar nos eventos de auditoria" style="flex:1;min-width:220px" placeholder="Pesquisar por usuário, ação, detalhe, IP/máquina ou ID de registro...">
          </div>
          <div class="adm-tabela-wrap" style="max-height:560px;overflow-y:auto">
            <table class="adm-tb">
              <thead>
                <tr>
                  <th>Data/Hora (Bahia)</th>
                  <th>Categoria</th>
                  <th>Evento</th>
                  <th>Usuário</th>
                  <th>Alvo</th>
                  <th>Canal / Origem</th>
                  <th>Descrição Detalhada</th>
                  <th></th>
                </tr>
              </thead>
              <tbody id="admTbEventos"></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- ABA 5: RELATÓRIOS DE LOG -->
      <section class="adm-secao" id="adm-sec-logs">
        <div class="adm-card">
          <div class="adm-card-tit">
            <span>Inspeção de Logs Técnicos e Backups de Segurança</span>
            <span id="admContadorLogs" style="font-size:12px;color:var(--adm-muted)"></span>
          </div>
          <div class="adm-barra-filtros" id="admPilulasFonteLog">
            <button type="button" class="adm-pilula ativa" data-fonte="APP">Log da Aplicação (cgape.log)</button>
            <button type="button" class="adm-pilula" data-fonte="VIGIA">Log do Vigia de Sincronização</button>
            <button type="button" class="adm-pilula" data-fonte="BACKUPS">Backups de Usuários</button>
            <select id="admFiltroNivelLog" class="adm-select" aria-label="Filtrar nível de severidade do log" style="margin-left:auto">
              <option value="TODOS">Todos os níveis</option>
              <option value="WARN">Avisos e Erros (WARNING+)</option>
              <option value="ERROR">Apenas Erros (ERROR/CRITICAL)</option>
            </select>
            <input type="search" id="admBuscaLogs" class="adm-input" aria-label="Filtrar texto no log técnico" style="min-width:240px" placeholder="Filtrar texto no log...">
          </div>
          <div class="adm-tabela-wrap" style="max-height:540px;overflow-y:auto">
            <table class="adm-tb">
              <thead id="admLogHead"></thead>
              <tbody id="admLogBody"></tbody>
            </table>
          </div>
        </div>
      </section>

    </div>
  </div>

  <!-- MODAL: CRIAR / EDITAR USUÁRIO -->
  <div class="adm-modal-bg" id="admModalUsuario" hidden>
    <form class="adm-modal" id="admFormUsuario" role="dialog" aria-modal="true" aria-labelledby="admModalUsrTit">
      <h3 id="admModalUsrTit">Novo Usuário</h3>
      <p class="adm-modal-sub" id="admModalUsrSub">Defina a credencial de acesso, perfil, seções e permissões granulares.</p>
      <input type="hidden" id="usrModo" value="criar">
      <input type="hidden" id="usrLoginOriginal" value="">

      <div class="adm-form-grid">
        <div class="adm-campo">
          <label for="usrLogin">Identificador de Login *</label>
          <input type="text" id="usrLogin" class="adm-input" placeholder="nome.sobrenome" autocapitalize="off" spellcheck="false" required>
        </div>
        <div class="adm-campo">
          <label for="usrNome">Nome de Exibição *</label>
          <input type="text" id="usrNome" class="adm-input" placeholder="Nome Sobrenome" required>
        </div>
        <div class="adm-campo">
          <label for="usrPerfil">Perfil de Acesso</label>
          <select id="usrPerfil" class="adm-select">
            <option value="usuario">Usuário Padrão</option>
            <option value="admin">Administrador Total</option>
          </select>
        </div>
        <div class="adm-campo">
          <label for="usrCargo">Cargo / Coordenação (opcional)</label>
          <input type="text" id="usrCargo" class="adm-input" placeholder="Ex.: Coordenador COAPI">
        </div>
        <div class="adm-campo">
          <label for="usrEmail">E-mail (opcional)</label>
          <input type="email" id="usrEmail" class="adm-input" placeholder="nome.sobrenome@casacivil.ba.gov.br" autocapitalize="off" spellcheck="false">
        </div>
      </div>

      <div class="adm-campo">
        <label>Seções Liberadas na Tela Inicial (privilégio mínimo por padrão)</label>
        <div class="adm-checks">
          <label class="adm-check-item"><input type="checkbox" name="usrSec" value="PAC" checked> Balanço PAC</label>
          <label class="adm-check-item"><input type="checkbox" name="usrSec" value="MON" checked> Monitoramento</label>
          <label class="adm-check-item"><input type="checkbox" name="usrSec" value="PRZ"> Controle de Prazos</label>
          <label class="adm-check-item"><input type="checkbox" name="usrSec" value="DOE"> Diário Oficial (DOE)</label>
        </div>
      </div>

      <div class="adm-campo">
        <label>Permissões Especiais dentro dos Módulos</label>
        <div class="adm-checks">
          <label class="adm-check-item"><input type="checkbox" id="usrPermPrazos"> Pode criar/editar/excluir no Controle de Prazos</label>
          <label class="adm-check-item"><input type="checkbox" id="usrPermDoe"> Ver Alerta de Nomes no DOE</label>
          <label class="adm-check-item"><input type="checkbox" id="usrPermPrisional"> Acesso ao Módulo Restrito em Prazos (Desktop)</label>
        </div>
      </div>

      <!-- Bloco de senha inicial (apenas ao criar) -->
      <div id="usrBlocoSenhaInicial">
        <div class="adm-form-grid">
          <div class="adm-campo">
            <label for="usrSenhaInicial">Senha Inicial *</label>
            <div style="display:flex;gap:6px">
              <input type="text" id="usrSenhaInicial" class="adm-input" style="flex:1" placeholder="Mínimo 6 caracteres">
              <button type="button" class="adm-btn adm-btn-sec adm-btn-mini" onclick="admGerarSenha('usrSenhaInicial')" title="Gerar senha segura aleatória">🎲 Gerar</button>
            </div>
          </div>
          <div class="adm-campo">
            <label for="usrDiasVal">Validade Provisória (dias)</label>
            <input type="number" id="usrDiasVal" class="adm-input" value="7" min="1" max="90">
          </div>
        </div>
        <label class="adm-check-item" style="margin-bottom:10px">
          <input type="checkbox" id="usrExigirTroca" checked> Senha provisória (exigir que o usuário defina uma nova no 1º acesso)
        </label>
      </div>

      <!-- Opções extras na edição -->
      <div id="usrBlocoStatusEdicao" hidden style="margin-bottom:10px">
        <div class="adm-checks">
          <label class="adm-check-item"><input type="checkbox" id="usrAtivo" checked> Conta Ativa (permitir login)</label>
          <label class="adm-check-item"><input type="checkbox" id="usrForcarTroca"> Exigir troca de senha no próximo login</label>
        </div>
      </div>

      <div class="adm-campo">
        <label for="usrObs">Observações Administrativas (opcional)</label>
        <input type="text" id="usrObs" class="adm-input" placeholder="Anotação interna visível apenas ao administrador">
      </div>

      <div class="adm-msg-feedback" id="usrFeedback"></div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px">
        <button type="button" class="adm-btn adm-btn-sec" onclick="admFecharModais()">Cancelar</button>
        <button type="submit" class="adm-btn" id="usrBtnSalvar">Salvar Usuário</button>
      </div>
    </form>
  </div>

  <!-- MODAL: REDEFINIR SENHA -->
  <div class="adm-modal-bg" id="admModalSenha" hidden>
    <form class="adm-modal" id="admFormSenha" role="dialog" aria-modal="true" aria-labelledby="admModalSenTit" style="width:460px">
      <h3 id="admModalSenTit">Gestão de Senha do Usuário</h3>
      <p class="adm-modal-sub" id="senSubUsuario"></p>
      <input type="hidden" id="senUsuario" value="">
      <div class="adm-campo">
        <label for="senNova">Nova Senha *</label>
        <div style="display:flex;gap:6px">
          <input type="text" id="senNova" class="adm-input" style="flex:1" required>
          <button type="button" class="adm-btn adm-btn-sec adm-btn-mini" onclick="admGerarSenha('senNova')">🎲 Gerar</button>
        </div>
      </div>
      <div class="adm-campo">
        <label for="senDias">Validade se Provisória (dias)</label>
        <input type="number" id="senDias" class="adm-input" value="7" min="1" max="90">
      </div>
      <label class="adm-check-item" style="margin-bottom:10px">
        <input type="checkbox" id="senExigirTroca" checked> Senha provisória (usuário deverá trocar no próximo acesso)
      </label>
      <div class="adm-msg-feedback" id="senFeedback"></div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px">
        <button type="button" class="adm-btn adm-btn-sec" onclick="admFecharModais()">Cancelar</button>
        <button type="submit" class="adm-btn">Definir Nova Senha</button>
      </div>
    </form>
  </div>

  <!-- MODAL: CREDENCIAIS PRONTAS / DETALHE DE EVENTO -->
  <div class="adm-modal-bg" id="admModalInfo" hidden>
    <div class="adm-modal" role="dialog" aria-modal="true" aria-labelledby="admInfoTit" style="width:520px">
      <h3 id="admInfoTit">Credenciais Atualizadas</h3>
      <p class="adm-modal-sub" id="admInfoSub"></p>
      <div class="adm-cred-box" id="admInfoConteudo"></div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px">
        <button type="button" class="adm-btn adm-btn-sec" id="admBtnCopiarInfo">📋 Copiar Texto</button>
        <button type="button" class="adm-btn" onclick="admFecharModais()">Fechar</button>
      </div>
    </div>
  </div>
</div>

<script>
(function () {
  var ESTADO = null;
  var filtroUsr = "TODOS";
  var filtroEv = "TODOS";
  var fonteLog = "APP";

  function apiDesktop() { return !!(window.pywebview && window.pywebview.api); }

  async function chamarAdmin(metodo) {
    var args = Array.prototype.slice.call(arguments, 1);
    if (apiDesktop()) return await window.pywebview.api[metodo].apply(null, args);
    var r = await fetch("/api/" + metodo, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(args)
    });
    return await r.json();
  }

  async function baixarRelatorioAdmin(metodo) {
    if (apiDesktop()) {
      var res = await window.pywebview.api[metodo]();
      if (res && !res.ok && res.mensagem) alert(res.mensagem);
      return;
    }
    var r = await fetch("/api/" + metodo, { method: "POST", headers: { "Content-Type": "application/json" }, body: "[]" });
    var ct = (r.headers.get("Content-Type") || "").toLowerCase();
    if (ct.indexOf("application/json") !== -1) {
      var j = await r.json();
      alert((j && j.mensagem) || "Não foi possível gerar o relatório.");
      return;
    }
    var blob = await r.blob();
    var disp = r.headers.get("Content-Disposition") || "";
    var m = disp.match(/filename="([^"]+)"/);
    var nome = m ? m[1] : "auditoria_cgape";
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url; a.download = nome; a.click();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  // Botões da tabela de usuários: o login vai em data-usuario e um único
  // ouvinte chama a ação — nada de onclick="...('login')" montado em texto
  // (auditoria de segurança, achado B3).
  document.addEventListener("click", function (ev) {
    var btn = ev.target && ev.target.closest ? ev.target.closest("#admTbUsuarios button[data-acao]") : null;
    if (!btn) return;
    var login = btn.getAttribute("data-usuario") || "";
    var acoes = { editar: window.admAbrirEditar, senha: window.admAbrirSenha,
                  desbloquear: window.admDesbloquear, excluir: window.admExcluir };
    var fn = acoes[btn.getAttribute("data-acao")];
    if (typeof fn === "function") fn(login);
  });

  function fmtData(iso) {
    if (!iso) return "—";
    var s = String(iso);
    var m = s.match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?/);
    if (!m) return s;
    return m[3] + "/" + m[2] + "/" + m[1] + " " + m[4] + ":" + m[5] + (m[6] ? ":" + m[6] : "");
  }

  window.admGerarSenha = function (idCampo) {
    var mai = "ABCDEFGHJKLMNPQRSTUVWXYZ";
    var min = "abcdefghijkmnopqrstuvwxyz";
    var num = "23456789";
    var esp = "@#$%&*!?";
    function pick(str) { return str.charAt(Math.floor(Math.random() * str.length)); }
    var chars = [pick(mai), pick(mai), pick(min), pick(min), pick(min), pick(num), pick(num), pick(esp), pick(min + num)];
    for (var i = chars.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var t = chars[i]; chars[i] = chars[j]; chars[j] = t;
    }
    var el = document.getElementById(idCampo);
    if (el) el.value = "Cg" + chars.join("");
  };

  window.admTrocarAba = function (aba, focarAba) {
    document.querySelectorAll("#admAbas .adm-aba").forEach(function (b) {
      var ativa = b.dataset.aba === aba;
      b.classList.toggle("ativa", ativa);
      b.setAttribute("aria-selected", ativa ? "true" : "false");
      b.setAttribute("tabindex", ativa ? "0" : "-1");
      if (ativa && focarAba) b.focus();
    });
    document.querySelectorAll("#adm-overlay .adm-secao").forEach(function (s) {
      s.classList.toggle("ativa", s.id === "adm-sec-" + aba);
    });
  };

  window.admIrEdicoes = function () {
    filtroEv = "EDICOES";
    document.querySelectorAll("#admPilulasEventos .adm-pilula").forEach(function (b) {
      b.classList.toggle("ativa", b.dataset.c === filtroEv);
    });
    admTrocarAba("auditoria");
    renderEventos();
  };

  window.admFecharModais = function () {
    ["admModalUsuario", "admModalSenha", "admModalInfo"].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.hidden = true;
    });
  };

  function mostrarCredenciaisProntas(titulo, sub, texto) {
    admFecharModais();
    document.getElementById("admInfoTit").textContent = titulo;
    document.getElementById("admInfoSub").textContent = sub;
    document.getElementById("admInfoConteudo").textContent = texto;
    document.getElementById("admModalInfo").hidden = false;
  }

  document.getElementById("admBtnCopiarInfo").onclick = async function () {
    var txt = document.getElementById("admInfoConteudo").textContent;
    try {
      await navigator.clipboard.writeText(txt);
      this.textContent = "✓ Copiado!";
      var self = this;
      setTimeout(function () { self.textContent = "📋 Copiar Texto"; }, 1800);
    } catch (e) {}
  };

  async function carregarTudo() {
    var btn = document.getElementById("admBtnAtualizar");
    btn.textContent = "↻ Carregando…";
    try {
      var r = await chamarAdmin("admin_dados");
      if (!r || !r.ok) {
        alert((r && r.mensagem) || "Acesso negado ao Painel do Administrador.");
        fecharPainelAdmin();
        return;
      }
      ESTADO = r;
      renderTudo();
    } catch (e) {
      alert("Erro ao carregar o Painel do Administrador: " + e);
    }
    btn.textContent = "↻ Atualizar";
  }

  function renderTudo() {
    if (!ESTADO) return;
    var res = ESTADO.resumo, arm = ESTADO.armazenamento, pol = ESTADO.politicas;
    document.getElementById("admSubInfo").textContent =
      "Administrador conectado: " + ESTADO.admin_atual + " · Revisão #" + arm.revisao + " · " + arm.origem;

    var av = document.getElementById("admAvisoModoLeitura");
    if (!ESTADO.gravavel) {
      av.hidden = false;
      av.textContent = "⚠ Pasta principal de credenciais inacessível no momento — exibindo cópia local em modo somente leitura. Conecte-se à rede para criar/editar usuários ou senhas.";
    } else {
      av.hidden = true;
    }

    // KPIs
    document.getElementById("admKpis").innerHTML = [
      { rot: "Usuários Cadastrados", val: res.ativos + " / " + res.total_usuarios, sub: res.admins + " admin · " + res.inativos + " inativos", c: "#0B5CAD" },
      { rot: "Senhas Provisórias", val: res.provisorias, sub: "Aguardando troca no 1º acesso", c: "#E68A00" },
      { rot: "Contas Bloqueadas", val: res.bloqueados, sub: "Bloqueio automático (" + pol.minutos_bloqueio + " min)", c: res.bloqueados ? "#C62828" : "#2E7D32" },
      { rot: "Logins Realizados", val: res.logins_hoje + " hoje", sub: res.logins_7d + " acessos nos últimos 7 dias", c: "#2F7F92" },
      { rot: "Tentativas Recusadas (7d)", val: res.falhas_7d, sub: "Senhas incorretas ou bloqueios", c: res.falhas_7d ? "#E68A00" : "#2E7D32" },
      { rot: "Edições & Ações Admin", val: res.edicoes_total, sub: res.avisos_log + " avisos/erros no log local", c: "#4FA3E0" }
    ].map(function (k) {
      return '<div class="adm-kpi" style="--c:' + k.c + '"><div class="adm-kpi-rot">' + esc(k.rot) +
             '</div><div class="adm-kpi-val">' + esc(k.val) + '</div><div class="adm-kpi-sub">' + esc(k.sub) + '</div></div>';
    }).join("");

    // Últimos acessos
    var acessos = ESTADO.eventos.filter(function (e) { return e.categoria === "acesso" || e.categoria === "seguranca"; }).slice(0, 8);
    document.getElementById("admTbUltimosAcessos").innerHTML = acessos.length ? acessos.map(function (ev) {
      var cor = ev.tipo === "login_ok" ? "adm-tag-verde" : (ev.tipo.indexOf("falha") !== -1 || ev.tipo.indexOf("incorreta") !== -1 || ev.tipo.indexOf("recusado") !== -1 || ev.tipo.indexOf("bloquead") !== -1 ? "adm-tag-vermelho" : "adm-tag-azul");
      return "<tr><td>" + esc(fmtData(ev.quando)) + "</td><td><b>" + esc(ev.usuario || "Acesso livre") + "</b></td>" +
             '<td><span class="adm-tag ' + cor + '">' + esc(ev.tipo) + "</span></td>" +
             "<td>" + esc(ev.modo + " · " + ev.origem) + "</td></tr>";
    }).join("") : '<tr><td colspan="4" style="color:var(--adm-muted)">Os novos logins e acessos passam a aparecer aqui automaticamente.</td></tr>';

    // Saúde das bases
    document.getElementById("admInfoArmazenamento").innerHTML =
      "<b>Origem de Usuários:</b> " + esc(arm.origem) + " (" + arm.backups + " backups salvos)<br>" +
      "<b>Vigia GitHub/CONDER:</b> " + esc(ESTADO.status_vigia);
    document.getElementById("admTbBases").innerHTML = ESTADO.bases.map(function (b) {
      var tg = b.disponivel ? '<span class="adm-tag adm-tag-verde">Online (' + esc(b.tamanho) + ")</span>" : '<span class="adm-tag adm-tag-laranja">Offline / Rede</span>';
      return "<tr><td><b>" + esc(b.nome) + "</b><br><small style='color:var(--adm-muted)'>" + esc(b.detalhe) + "</small></td><td>" + tg + "</td><td>" + esc(b.atualizado_em) + "</td></tr>";
    }).join("");

    // Últimas edições
    var eds = ESTADO.eventos.filter(function (e) { return e.categoria === "edicao" || e.categoria === "admin"; }).slice(0, 8);
    document.getElementById("admTbUltimasEdicoes").innerHTML = eds.length ? eds.map(function (ev) {
      var tg = ev.categoria === "admin" ? "adm-tag-azul" : "adm-tag-laranja";
      return "<tr><td>" + esc(fmtData(ev.quando)) + '</td><td><span class="adm-tag ' + tg + '">' + esc(ev.categoria.toUpperCase()) + "</span></td>" +
             "<td><b>" + esc(ev.usuario || "—") + "</b></td><td>" + esc(ev.alvo || "—") + "</td><td>" + esc(ev.detalhe) + "</td></tr>";
    }).join("") : '<tr><td colspan="5" style="color:var(--adm-muted)">Nenhuma edição registrada ainda.</td></tr>';

    // Popular políticas
    document.getElementById("polDiasProv").value = pol.dias_provisoria;
    document.getElementById("polTamMin").value = pol.tamanho_minimo;
    document.getElementById("polMaxTent").value = pol.max_tentativas;
    document.getElementById("polMinBloq").value = pol.minutos_bloqueio;
    document.getElementById("polLetra").checked = !!pol.exigir_letra;
    document.getElementById("polNumero").checked = !!pol.exigir_numero;
    document.getElementById("polEspecial").checked = !!pol.exigir_especial;
    document.getElementById("polSemLogin").checked = !!pol.bloquear_nome_usuario;
    var elLivreAtivo = document.getElementById("polAcessoLivreAtivo");
    if (elLivreAtivo) elLivreAtivo.checked = pol.acesso_livre_ativo !== false;
    document.querySelectorAll('input[name="polSecLivre"]').forEach(function (ck) {
      ck.checked = (pol.secoes_livre || []).indexOf(ck.value) !== -1;
    });
    document.getElementById("admResumoCripto").innerHTML =
      "• <b>Algoritmo de Senhas:</b> PBKDF2-HMAC-SHA256 com 310.000 iterações e sal exclusivo de 128 bits (nenhuma senha em texto puro é armazenada).<br>" +
      "• <b>Revisão do Cadastro:</b> #" + esc(arm.revisao) + " (última gravação: " + esc(arm.alterado_em) + ")<br>" +
      "• <b>Backups Rotativos:</b> " + esc(arm.backups) + " cópias preservadas automaticamente antes de cada alteração.";

    // Popular filtro de usuários na auditoria
    var selU = document.getElementById("admFiltroEvUsuario");
    var valAnt = selU.value;
    var usUnicos = [];
    ESTADO.eventos.forEach(function (ev) { if (ev.usuario && usUnicos.indexOf(ev.usuario) === -1) usUnicos.push(ev.usuario); });
    usUnicos.sort();
    selU.innerHTML = '<option value="">Todos os usuários</option>' + usUnicos.map(function (u) {
      return '<option value="' + esc(u) + '">' + esc(u) + "</option>";
    }).join("");
    selU.value = valAnt;

    renderUsuarios();
    renderEventos();
    renderLogs();
  }

  function renderUsuarios() {
    if (!ESTADO) return;
    var q = (document.getElementById("admBuscaUsuario").value || "").trim().toLowerCase();
    var lista = ESTADO.usuarios.filter(function (u) {
      if (filtroUsr === "ATIVOS" && !u.ativo) return false;
      if (filtroUsr === "INATIVOS" && u.ativo) return false;
      if (filtroUsr === "ADMINS" && u.perfil !== "admin") return false;
      if (filtroUsr === "PROVISORIA" && !u.trocar_senha) return false;
      if (filtroUsr === "BLOQUEADOS" && !(u.bloqueado_ativo || u.provisoria_expirada)) return false;
      if (q && (u.usuario + " " + u.nome + " " + (u.cargo || "") + " " + (u.email || "")).toLowerCase().indexOf(q) === -1) return false;
      return true;
    });

    document.getElementById("admTbUsuarios").innerHTML = lista.map(function (u) {
      var ehProprio = u.usuario === ESTADO.admin_atual;
      var tagPerfil = u.perfil === "admin"
        ? '<span class="adm-tag adm-tag-azul">ADMIN</span>'
        : '<span class="adm-tag adm-tag-cinza">USUÁRIO</span>';
      var secs = (u.secoes || []).map(function (s) { return '<span class="adm-tag adm-tag-cinza">' + esc(s) + "</span>"; }).join("");
      var pm = u.permissoes || {};
      var permsHtml = [];
      if (pm.editar_prazos) permsHtml.push('<span class="adm-tag adm-tag-azul">Editar Prazos</span>');
      if (pm.alerta_doe) permsHtml.push('<span class="adm-tag adm-tag-laranja">Alerta DOE</span>');
      if (pm.sistema_prisional) permsHtml.push('<span class="adm-tag adm-tag-cinza">Mód. Restrito</span>');
      if (!permsHtml.length) permsHtml.push('<span style="font-size:11.5px;color:var(--adm-muted)">Visualização</span>');

      var stHtml = "";
      if (!u.ativo) stHtml = '<span class="adm-tag adm-tag-vermelho">Inativo</span>';
      else if (u.bloqueado_ativo) stHtml = '<span class="adm-tag adm-tag-vermelho">Bloqueado até ' + esc(fmtData(u.bloqueado_ate)) + "</span>";
      else if (u.provisoria_expirada) stHtml = '<span class="adm-tag adm-tag-vermelho">Provisória Expirada</span>';
      else if (u.trocar_senha) stHtml = '<span class="adm-tag adm-tag-laranja">Provisória (até ' + esc(fmtData(u.provisoria_expira_em).slice(0, 10)) + ")</span>";
      else stHtml = '<span class="adm-tag adm-tag-verde">Ativa · Regular</span>';

      var dataU = ' data-usuario="' + esc(u.usuario) + '"';
      var btnDesbloq = (u.bloqueado_ativo || u.tentativas_falhas > 0)
        ? '<button type="button" class="adm-btn adm-btn-sec adm-btn-mini" data-acao="desbloquear"' + dataU + '>🔓 Desbloquear</button> '
        : "";
      var btnExcl = !ehProprio
        ? '<button type="button" class="adm-btn adm-btn-perigo adm-btn-mini" data-acao="excluir"' + dataU + '>Excluir</button>'
        : "";

      return "<tr>" +
        "<td><b>" + esc(u.nome) + "</b>" + (ehProprio ? ' <span class="adm-tag adm-tag-verde">Você</span>' : "") +
        "<br><small style='color:var(--adm-muted)'>" + esc(u.usuario) + (u.cargo ? " · " + esc(u.cargo) : "") + "</small>" +
        (u.email ? "<br><small style='color:var(--adm-muted)'>✉ " + esc(u.email) + "</small>" : "") + "</td>" +
        "<td>" + tagPerfil + "</td>" +
        "<td>" + secs + "</td>" +
        "<td>" + permsHtml.join(" ") + "</td>" +
        "<td>" + stHtml + "</td>" +
        "<td>" + esc(fmtData(u.ultimo_login)) + (u.total_logins ? "<br><small style='color:var(--adm-muted)'>" + u.total_logins + " acesso(s)</small>" : "") + "</td>" +
        "<td style='white-space:nowrap'>" +
          '<button type="button" class="adm-btn adm-btn-sec adm-btn-mini" data-acao="editar"' + dataU + '>✏ Editar</button> ' +
          '<button type="button" class="adm-btn adm-btn-sec adm-btn-mini" data-acao="senha"' + dataU + '>🔑 Senha</button> ' +
          btnDesbloq + btnExcl +
        "</td></tr>";
    }).join("") || '<tr><td colspan="7" style="color:var(--adm-muted)">Nenhum usuário encontrado para este filtro.</td></tr>';
  }

  function renderEventos() {
    if (!ESTADO) return;
    var q = (document.getElementById("admBuscaEventos").value || "").trim().toLowerCase();
    var uSel = document.getElementById("admFiltroEvUsuario").value;
    var lista = ESTADO.eventos.filter(function (ev) {
      var t = String(ev.tipo || "");
      if (filtroEv === "ACESSOS" && ev.categoria !== "acesso") return false;
      if (filtroEv === "FALHAS" && !(ev.categoria === "seguranca" || t.indexOf("recusado") !== -1 || t.indexOf("incorreta") !== -1 || t.indexOf("bloquead") !== -1 || t.indexOf("falha") !== -1)) return false;
      if (filtroEv === "ADMIN" && ev.categoria !== "admin") return false;
      if (filtroEv === "EDICOES" && ev.categoria !== "edicao") return false;
      if (filtroEv === "SYNC" && ev.categoria !== "sincronizacao") return false;
      if (uSel && ev.usuario !== uSel) return false;
      if (q) {
        var txt = (ev.quando + " " + ev.categoria + " " + ev.tipo + " " + ev.usuario + " " + ev.alvo + " " + ev.origem + " " + ev.detalhe).toLowerCase();
        if (txt.indexOf(q) === -1) return false;
      }
      return true;
    });

    document.getElementById("admContadorEventos").textContent = lista.length + " evento(s)";
    document.getElementById("admTbEventos").innerHTML = lista.slice(0, 350).map(function (ev, idx) {
      var cls = "adm-tag-cinza";
      if (ev.tipo === "login_ok") cls = "adm-tag-verde";
      else if (ev.categoria === "admin") cls = "adm-tag-azul";
      else if (ev.categoria === "edicao") cls = "adm-tag-laranja";
      else if (ev.categoria === "seguranca" || String(ev.tipo).indexOf("incorreta") !== -1 || String(ev.tipo).indexOf("recusado") !== -1 || String(ev.tipo).indexOf("bloquead") !== -1) cls = "adm-tag-vermelho";

      var btnDet = ev.extra
        ? '<button type="button" class="adm-btn adm-btn-sec adm-btn-mini" data-evidx="' + idx + '" onclick="admVerDetalheEv(this)">Detalhes</button>'
        : "";
      return "<tr>" +
        "<td style='white-space:nowrap'>" + esc(fmtData(ev.quando)) + "</td>" +
        '<td><span class="adm-tag ' + cls + '">' + esc((ev.categoria || "").toUpperCase()) + "</span></td>" +
        "<td><b>" + esc(ev.tipo) + "</b></td>" +
        "<td>" + esc(ev.usuario || "—") + "</td>" +
        "<td>" + esc(ev.alvo || "—") + "</td>" +
        "<td>" + esc((ev.modo || "") + (ev.origem ? " · " + ev.origem : "")) + "</td>" +
        "<td>" + esc(ev.detalhe) + "</td>" +
        "<td>" + btnDet + "</td></tr>";
    }).join("") || '<tr><td colspan="8" style="color:var(--adm-muted)">Nenhum evento correspondente aos filtros selecionados.</td></tr>';
    window._admEventosFiltrados = lista.slice(0, 350);
  }

  window.admVerDetalheEv = function (btn) {
    var idx = Number(btn.getAttribute("data-evidx"));
    var ev = (window._admEventosFiltrados || [])[idx];
    if (!ev) return;
    mostrarCredenciaisProntas(
      "Detalhes da Alteração — " + (ev.alvo || ev.tipo),
      fmtData(ev.quando) + " · Responsável: " + (ev.usuario || "—"),
      JSON.stringify(ev.extra, null, 2)
    );
  };

  function renderLogs() {
    if (!ESTADO) return;
    var q = (document.getElementById("admBuscaLogs").value || "").trim().toLowerCase();
    var nv = document.getElementById("admFiltroNivelLog").value;
    var head = document.getElementById("admLogHead");
    var body = document.getElementById("admLogBody");

    if (fonteLog === "BACKUPS") {
      head.innerHTML = "<tr><th>Arquivo de Backup</th><th>Data/Hora da Gravação</th><th>Tamanho</th></tr>";
      var bkps = ESTADO.backups.filter(function (b) { return !q || (b.arquivo + " " + b.quando).toLowerCase().indexOf(q) !== -1; });
      document.getElementById("admContadorLogs").textContent = bkps.length + " backup(s)";
      body.innerHTML = bkps.map(function (b) {
        return "<tr><td><b>" + esc(b.arquivo) + "</b></td><td>" + esc(b.quando) + "</td><td>" + b.tamanho_kb + " KB</td></tr>";
      }).join("") || '<tr><td colspan="3" style="color:var(--adm-muted)">Nenhum backup encontrado nesta pasta.</td></tr>';
      return;
    }

    head.innerHTML = "<tr><th>Data/Hora</th><th>Nível</th><th>Módulo</th><th>Mensagem Registrada</th></tr>";
    var base = fonteLog === "APP" ? ESTADO.logs_app : ESTADO.logs_vigia;
    var filtrados = base.filter(function (l) {
      if (nv === "WARN" && ["WARNING", "ERROR", "CRITICAL"].indexOf(l.nivel) === -1) return false;
      if (nv === "ERROR" && ["ERROR", "CRITICAL"].indexOf(l.nivel) === -1) return false;
      if (q && (l.quando + " " + l.nivel + " " + l.modulo + " " + l.mensagem).toLowerCase().indexOf(q) === -1) return false;
      return true;
    });
    document.getElementById("admContadorLogs").textContent = filtrados.length + " linha(s)";
    body.innerHTML = filtrados.map(function (l) {
      var cls = l.nivel === "ERROR" || l.nivel === "CRITICAL" ? "adm-tag-vermelho" : (l.nivel === "WARNING" ? "adm-tag-laranja" : "adm-tag-cinza");
      return "<tr><td style='white-space:nowrap'>" + esc(l.quando || "—") + '</td><td><span class="adm-tag ' + cls + '">' + esc(l.nivel) +
             "</span></td><td>" + esc(l.modulo) + "</td><td style='font-family:Consolas,monospace;font-size:12px'>" + esc(l.mensagem) + "</td></tr>";
    }).join("") || '<tr><td colspan="4" style="color:var(--adm-muted)">Nenhuma entrada de log encontrada.</td></tr>';
  }

  // Abrir modal Novo Usuário
  document.getElementById("admBtnNovoUsuario").onclick = function () {
    document.getElementById("usrModo").value = "criar";
    document.getElementById("usrLoginOriginal").value = "";
    document.getElementById("admModalUsrTit").textContent = "Cadastrar Novo Usuário";
    document.getElementById("admModalUsrSub").textContent = "Configure login, perfil, seções visíveis, permissões especiais e senha inicial.";
    document.getElementById("usrLogin").value = "";
    document.getElementById("usrNome").value = "";
    document.getElementById("usrPerfil").value = "usuario";
    document.getElementById("usrCargo").value = "";
    document.getElementById("usrEmail").value = "";
    document.getElementById("usrObs").value = "";
    document.querySelectorAll('input[name="usrSec"]').forEach(function (c) {
      c.checked = (c.value === "PAC" || c.value === "MON");
    });
    document.getElementById("usrPermPrazos").checked = false;
    document.getElementById("usrPermDoe").checked = false;
    document.getElementById("usrPermPrisional").checked = false;
    document.getElementById("usrBlocoSenhaInicial").hidden = false;
    document.getElementById("usrBlocoStatusEdicao").hidden = true;
    document.getElementById("usrDiasVal").value = (ESTADO && ESTADO.politicas && ESTADO.politicas.dias_provisoria) || 7;
    document.getElementById("usrExigirTroca").checked = true;
    admGerarSenha("usrSenhaInicial");
    document.getElementById("usrFeedback").textContent = "";
    document.getElementById("admModalUsuario").hidden = false;
    document.getElementById("usrLogin").focus();
  };

  window.admAbrirEditar = function (login) {
    if (!ESTADO) return;
    var u = ESTADO.usuarios.find(function (x) { return x.usuario === login; });
    if (!u) return;
    document.getElementById("usrModo").value = "editar";
    document.getElementById("usrLoginOriginal").value = u.usuario;
    document.getElementById("admModalUsrTit").textContent = "Editar Usuário — " + u.nome;
    document.getElementById("admModalUsrSub").textContent = "Altere credencial de login, nome, perfil, seções liberadas ou permissões.";
    document.getElementById("usrLogin").value = u.usuario;
    document.getElementById("usrNome").value = u.nome || "";
    document.getElementById("usrPerfil").value = u.perfil || "usuario";
    document.getElementById("usrCargo").value = u.cargo || "";
    document.getElementById("usrEmail").value = u.email || "";
    document.getElementById("usrObs").value = u.observacao || "";
    document.querySelectorAll('input[name="usrSec"]').forEach(function (c) {
      c.checked = (u.secoes || []).indexOf(c.value) !== -1;
    });
    var pm = u.permissoes || {};
    document.getElementById("usrPermPrazos").checked = !!pm.editar_prazos;
    document.getElementById("usrPermDoe").checked = !!pm.alerta_doe;
    document.getElementById("usrPermPrisional").checked = !!pm.sistema_prisional;
    document.getElementById("usrBlocoSenhaInicial").hidden = true;
    document.getElementById("usrBlocoStatusEdicao").hidden = false;
    document.getElementById("usrAtivo").checked = !!u.ativo;
    document.getElementById("usrForcarTroca").checked = !!u.trocar_senha;
    document.getElementById("usrFeedback").textContent = "";
    document.getElementById("admModalUsuario").hidden = false;
  };

  document.getElementById("admFormUsuario").addEventListener("submit", async function (ev) {
    ev.preventDefault();
    var fb = document.getElementById("usrFeedback");
    fb.style.color = "#EF5350";
    fb.textContent = "";
    var secoes = [];
    document.querySelectorAll('input[name="usrSec"]:checked').forEach(function (c) { secoes.push(c.value); });
    if (!secoes.length) { fb.textContent = "Selecione pelo menos uma seção."; return; }
    var perms = {
      editar_prazos: document.getElementById("usrPermPrazos").checked,
      alerta_doe: document.getElementById("usrPermDoe").checked,
      sistema_prisional: document.getElementById("usrPermPrisional").checked
    };
    var modo = document.getElementById("usrModo").value;
    if (modo === "criar") {
      var senha = document.getElementById("usrSenhaInicial").value;
      var exigir = document.getElementById("usrExigirTroca").checked;
      var dias = Number(document.getElementById("usrDiasVal").value || 7);
      var r = await chamarAdmin("admin_criar_usuario", {
        usuario: document.getElementById("usrLogin").value.trim(),
        nome: document.getElementById("usrNome").value.trim(),
        perfil: document.getElementById("usrPerfil").value,
        cargo: document.getElementById("usrCargo").value.trim(),
        email: document.getElementById("usrEmail").value.trim(),
        observacao: document.getElementById("usrObs").value.trim(),
        secoes: secoes,
        permissoes: perms,
        senha: senha,
        exigir_troca: exigir,
        dias_validade: dias
      });
      if (!r || !r.ok) { fb.textContent = (r && r.mensagem) || "Erro ao criar usuário."; return; }
      await carregarTudo();
      mostrarCredenciaisProntas(
        "Usuário Criado com Sucesso",
        "Copie as credenciais abaixo para enviar ao usuário:",
        "Acesso ao Sistema CGAPE\nUsuário: " + r.usuario + "\nSenha " + (exigir ? "provisória (" + dias + " dias): " : "definida: ") + senha +
        (exigir ? "\nObs.: No primeiro acesso o sistema solicitará a criação de uma senha pessoal." : "")
      );
    } else {
      var orig = document.getElementById("usrLoginOriginal").value;
      var r2 = await chamarAdmin("admin_alterar_usuario", {
        usuario: orig,
        novo_usuario: document.getElementById("usrLogin").value.trim(),
        nome: document.getElementById("usrNome").value.trim(),
        perfil: document.getElementById("usrPerfil").value,
        cargo: document.getElementById("usrCargo").value.trim(),
        email: document.getElementById("usrEmail").value.trim(),
        observacao: document.getElementById("usrObs").value.trim(),
        secoes: secoes,
        permissoes: perms,
        ativo: document.getElementById("usrAtivo").checked,
        forcar_troca_senha: document.getElementById("usrForcarTroca").checked
      });
      if (!r2 || !r2.ok) { fb.textContent = (r2 && r2.mensagem) || "Erro ao salvar alterações."; return; }
      admFecharModais();
      await carregarTudo();
    }
  });

  window.admAbrirSenha = function (login) {
    document.getElementById("senUsuario").value = login;
    document.getElementById("senSubUsuario").textContent = "Usuário: " + login + " (também desbloqueia a conta automaticamente)";
    document.getElementById("senDias").value = (ESTADO && ESTADO.politicas && ESTADO.politicas.dias_provisoria) || 7;
    document.getElementById("senExigirTroca").checked = true;
    admGerarSenha("senNova");
    document.getElementById("senFeedback").textContent = "";
    document.getElementById("admModalSenha").hidden = false;
  };

  document.getElementById("admFormSenha").addEventListener("submit", async function (ev) {
    ev.preventDefault();
    var fb = document.getElementById("senFeedback");
    fb.style.color = "#EF5350";
    var u = document.getElementById("senUsuario").value;
    var s = document.getElementById("senNova").value;
    var exigir = document.getElementById("senExigirTroca").checked;
    var dias = Number(document.getElementById("senDias").value || 7);
    var r = await chamarAdmin("admin_redefinir_senha", { usuario: u, senha: s, exigir_troca: exigir, dias_validade: dias });
    if (!r || !r.ok) { fb.textContent = (r && r.mensagem) || "Erro ao redefinir a senha."; return; }
    await carregarTudo();
    mostrarCredenciaisProntas(
      "Nova Senha Definida",
      "Credenciais prontas para envio ao usuário:",
      "Acesso ao Sistema CGAPE\nUsuário: " + u + "\nNova senha " + (exigir ? "provisória (" + dias + " dias): " : ": ") + s +
      (exigir ? "\nObs.: Será solicitada a troca por uma senha pessoal no próximo acesso." : "")
    );
  });

  window.admDesbloquear = async function (login) {
    var r = await chamarAdmin("admin_desbloquear", login);
    if (!r || !r.ok) { alert((r && r.mensagem) || "Não foi possível desbloquear."); return; }
    await carregarTudo();
  };

  window.admExcluir = async function (login) {
    if (!confirm("Confirma a exclusão permanente do usuário '" + login + "'?\nUm backup automático de usuarios.json será preservado antes da remoção.")) return;
    var r = await chamarAdmin("admin_excluir_usuario", login);
    if (!r || !r.ok) { alert((r && r.mensagem) || "Não foi possível excluir."); return; }
    await carregarTudo();
  };

  document.getElementById("admFormPoliticas").addEventListener("submit", async function (ev) {
    ev.preventDefault();
    var fb = document.getElementById("polFeedback");
    var livreAtivo = document.getElementById("polAcessoLivreAtivo") ? document.getElementById("polAcessoLivreAtivo").checked : true;
    var livres = [];
    document.querySelectorAll('input[name="polSecLivre"]:checked').forEach(function (c) { livres.push(c.value); });
    if (livreAtivo && !livres.length) { fb.style.color = "#EF5350"; fb.textContent = "Selecione ao menos uma seção ou desmarque o Acesso Livre."; return; }
    var r = await chamarAdmin("admin_salvar_politicas", {
      dias_provisoria: Number(document.getElementById("polDiasProv").value),
      tamanho_minimo: Number(document.getElementById("polTamMin").value),
      max_tentativas: Number(document.getElementById("polMaxTent").value),
      minutos_bloqueio: Number(document.getElementById("polMinBloq").value),
      exigir_letra: document.getElementById("polLetra").checked,
      exigir_numero: document.getElementById("polNumero").checked,
      exigir_especial: document.getElementById("polEspecial").checked,
      bloquear_nome_usuario: document.getElementById("polSemLogin").checked,
      acesso_livre_ativo: livreAtivo,
      secoes_livre: livres
    });
    if (r && r.ok) {
      fb.style.color = "#4CAF50";
      fb.textContent = "✓ " + r.mensagem;
      await carregarTudo();
    } else {
      fb.style.color = "#EF5350";
      fb.textContent = (r && r.mensagem) || "Erro ao salvar políticas.";
    }
  });

  document.getElementById("admFormMinhaSenha").addEventListener("submit", async function (ev) {
    ev.preventDefault();
    var fb = document.getElementById("admMinhaFeedback");
    var atual = document.getElementById("admMinhaAtual").value;
    var nova = document.getElementById("admMinhaNova").value;
    var conf = document.getElementById("admMinhaConf").value;
    if (!ESTADO || !ESTADO.admin_atual) return;
    var r = await chamarAdmin("trocar_senha", ESTADO.admin_atual, atual, nova, conf);
    if (r && r.ok) {
      fb.style.color = "#4CAF50";
      fb.textContent = "✓ Sua senha de administrador foi atualizada com sucesso.";
      document.getElementById("admMinhaAtual").value = "";
      document.getElementById("admMinhaNova").value = "";
      document.getElementById("admMinhaConf").value = "";
      await carregarTudo();
    } else {
      fb.style.color = "#EF5350";
      fb.textContent = (r && r.mensagem) || "Não foi possível alterar a senha.";
    }
  });

  // Eventos de abas e filtros
  var admAbasLista = Array.prototype.slice.call(document.querySelectorAll("#admAbas .adm-aba"));
  admAbasLista.forEach(function (b, idx) {
    b.onclick = function () { admTrocarAba(b.dataset.aba, false); };
    b.addEventListener("keydown", function (ev) {
      if (ev.key === "ArrowRight" || ev.key === "ArrowLeft") {
        ev.preventDefault();
        var prox = ev.key === "ArrowRight" ? (idx + 1) % admAbasLista.length : (idx - 1 + admAbasLista.length) % admAbasLista.length;
        admTrocarAba(admAbasLista[prox].dataset.aba, true);
      }
    });
  });
  document.querySelectorAll("#admPilulasUsuarios .adm-pilula").forEach(function (b) {
    b.onclick = function () {
      filtroUsr = b.dataset.f;
      document.querySelectorAll("#admPilulasUsuarios .adm-pilula").forEach(function (x) { x.classList.toggle("ativa", x === b); });
      renderUsuarios();
    };
  });
  document.getElementById("admBuscaUsuario").oninput = renderUsuarios;

  document.querySelectorAll("#admPilulasEventos .adm-pilula").forEach(function (b) {
    b.onclick = function () {
      filtroEv = b.dataset.c;
      document.querySelectorAll("#admPilulasEventos .adm-pilula").forEach(function (x) { x.classList.toggle("ativa", x === b); });
      renderEventos();
    };
  });
  document.getElementById("admFiltroEvUsuario").onchange = renderEventos;
  document.getElementById("admBuscaEventos").oninput = renderEventos;

  document.querySelectorAll("#admPilulasFonteLog .adm-pilula").forEach(function (b) {
    b.onclick = function () {
      fonteLog = b.dataset.fonte;
      document.querySelectorAll("#admPilulasFonteLog .adm-pilula").forEach(function (x) { x.classList.toggle("ativa", x === b); });
      renderLogs();
    };
  });
  document.getElementById("admFiltroNivelLog").onchange = renderLogs;
  document.getElementById("admBuscaLogs").oninput = renderLogs;

  document.getElementById("admBtnAtualizar").onclick = carregarTudo;
  document.getElementById("admBtnRelHtml").onclick = function () { baixarRelatorioAdmin("admin_relatorio_html"); };
  document.getElementById("admBtnRelXlsx").onclick = function () { baixarRelatorioAdmin("admin_relatorio_xlsx"); };

  var admOrigemFoco = null;
  function fecharPainelAdmin() {
    admFecharModais();
    document.getElementById("adm-overlay").hidden = true;
    if (admOrigemFoco && typeof admOrigemFoco.focus === "function") {
      try { admOrigemFoco.focus(); } catch (e) {}
    }
  }
  document.getElementById("admBtnFechar").onclick = fecharPainelAdmin;

  document.addEventListener("keydown", function (ev) {
    var ov = document.getElementById("adm-overlay");
    if (!ov || ov.hidden) return;
    var modalAbertoId = ["admModalUsuario", "admModalSenha", "admModalInfo"].find(function (id) {
      return !document.getElementById(id).hidden;
    });
    if (ev.key === "Escape") {
      ev.preventDefault();
      if (modalAbertoId) admFecharModais();
      else fecharPainelAdmin();
      return;
    }
    if (ev.key === "Tab") {
      var escopo = modalAbertoId ? document.getElementById(modalAbertoId) : ov;
      var focaveis = Array.prototype.slice.call(
        escopo.querySelectorAll('button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])')
      ).filter(function (el) { return !el.closest("[hidden]") && el.offsetParent !== null; });
      if (!focaveis.length) return;
      var pri = focaveis[0], ult = focaveis[focaveis.length - 1];
      if (ev.shiftKey && document.activeElement === pri) { ev.preventDefault(); ult.focus(); }
      else if (!ev.shiftKey && document.activeElement === ult) { ev.preventDefault(); pri.focus(); }
    }
  });

  window.admAbrir = function () {
    admOrigemFoco = document.activeElement;
    document.getElementById("adm-overlay").hidden = false;
    carregarTudo();
    document.getElementById("admBtnFechar").focus();
  };
})();
</script>
"""

"""GERAR RELATÓRIO do CONTROLE DE PRAZOS — pedido do usuário em 26/11/2026.

Gera HTML (página única, autossuficiente), PDF (reportlab, A4 paisagem) e
PPTX (python-pptx, 16:9) com as ações do RECORTE ATUAL do dash (filtros da
grade + busca — a tela manda os ids), com:
  - indicadores: total, um por alerta e investimento total;
  - resumo por órgão/ministério (quantidade por alerta + investimento);
  - as ações agrupadas por alerta (Vencido → Concluído), ordenadas pelo prazo.

A regra de alerta é a mesma do dash e do Excel (controle_prazos.py):
Concluído pelo status; sem data → "Sem data"; dias < 0 Vencido; ≤ 7 Crítico;
≤ 30 Atenção; senão OK.

Entrada: montar(itens, formato, recorte, atualizado_em) -> (bytes, extensão, mimetype).
"""
from __future__ import annotations

import datetime as dt
import html
import io
import json
import re
import unicodedata

import identidade_visual as iv
import interface_mobile
import relogio

ALERTAS = ["Vencido", "Crítico", "Atenção", "OK", "Sem data", "Concluído"]
ALERTA_COR = {"Vencido": "C62828", "Crítico": "E65100", "Atenção": "C99400",
              "OK": "2E7D32", "Sem data": "8C97A6", "Concluído": "0B5CAD"}
ALERTA_DESC = {"Vencido": "prazo já passou", "Crítico": "vence em até 7 dias",
               "Atenção": "vence em 8 a 30 dias", "OK": "vence em mais de 30 dias",
               "Sem data": "prazo a definir", "Concluído": "ações concluídas"}
VERMELHO = "C62828"
NAVY = "0B1F3F"
CINZA = "5B6576"
TITULO = "CONTROLE DE PRAZOS"
SUBTITULO = "Pautas do Gabinete"

MIMES = {
    "html": "text/html; charset=utf-8",
    "pdf": "application/pdf",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}


# ---------------------------------------------------------------- dados ----
def _norm(t):
    t = unicodedata.normalize("NFD", str(t or "")).encode("ascii", "ignore").decode()
    return t.lower().strip()


def _data(iso):
    try:
        return dt.date.fromisoformat(str(iso)[:10]) if iso else None
    except ValueError:
        return None


def moeda(v, curta=False):
    if v in (None, ""):
        return ""
    n = float(v)
    if curta:
        for lim, suf in ((1e9, "BI"), (1e6, "MI"), (1e3, "MIL")):
            if n >= lim:
                return f"R$ {n / lim:.1f} {suf}".replace(".", ",")
    s = f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return "R$ " + s


def preparar(itens, hoje=None):
    """Itens do cadastro -> linhas com alerta, dias e textos prontos."""
    hoje = hoje or relogio.hoje_bahia()
    linhas = []
    for r in itens:
        d = _data(r.get("data_prazo"))
        concl = _norm(r.get("status")).startswith("conclu")
        dias = (d - hoje).days if d else None
        alerta = ("Concluído" if concl else "Sem data" if d is None else "Vencido" if dias < 0
                  else "Crítico" if dias <= 7 else "Atenção" if dias <= 30 else "OK")
        if alerta == "Concluído":
            situacao = "concluído"
        elif alerta == "Sem data":
            situacao = "sem prazo definido"
        elif dias < 0:
            situacao = f"{-dias} {'dia' if dias == -1 else 'dias'} de atraso"
        elif dias == 0:
            situacao = "vence hoje"
        else:
            situacao = f"faltam {dias} {'dia' if dias == 1 else 'dias'}"
        inf = ""  # "prazo informado" (planilha antiga) não sai mais nos relatórios (30/11/2026)
        inv = r.get("investimento")
        try:
            inv = float(inv) if inv not in (None, "") else None
        except (TypeError, ValueError):
            inv = None
        linhas.append({
            "id": str(r.get("id") or ""), "descricao": str(r.get("descricao") or "").strip() or "(sem descrição)",
            "projeto": str(r.get("projeto") or "").strip(), "ministerio": str(r.get("ministerio") or "").strip(),
            "eixo": str(r.get("eixo") or "").strip(), "status": str(r.get("status") or "").strip(),
            "responsavel": str(r.get("responsavel") or "").strip() or "Não informado",
            "observacoes": str(r.get("observacoes") or "").strip(),
            "fonte": str(r.get("fonte") or "").strip(),
            "data": d, "data_txt": d.strftime("%d/%m/%Y") if d else "a definir",
            "prazo_informado": inf, "dias": dias, "alerta": alerta, "situacao": situacao,
            "investimento": inv,
        })
    linhas.sort(key=lambda x: (ALERTAS.index(x["alerta"]), x["data"] or dt.date.max, _norm(x["descricao"])))
    return linhas


def resumo(linhas):
    cont = {a: 0 for a in ALERTAS}
    for x in linhas:
        cont[x["alerta"]] += 1
    invs = [x["investimento"] for x in linhas if x["investimento"] is not None]
    por_orgao = {}
    for x in linhas:
        o = por_orgao.setdefault(x["ministerio"] or "Não informado",
                                 {"total": 0, "inv": 0.0, "n_inv": 0, **{a: 0 for a in ALERTAS}})
        o["total"] += 1
        o[x["alerta"]] += 1
        if x["investimento"] is not None:
            o["inv"] += x["investimento"]
            o["n_inv"] += 1
    orgaos = sorted(por_orgao.items(), key=lambda kv: (-kv[1]["total"], _norm(kv[0])))
    # status com ao menos uma ação — os zerados não aparecem nos relatórios (30/11/2026)
    ativos = [a for a in ALERTAS if cont[a]]
    return {"total": len(linhas), "cont": cont, "ativos": ativos, "inv_total": sum(invs), "n_inv": len(invs), "orgaos": orgaos}


def grupos(linhas):
    return [(a, [x for x in linhas if x["alerta"] == a]) for a in ALERTAS
            if any(x["alerta"] == a for x in linhas)]


def nome_arquivo(formato, agora=None):
    agora = agora or relogio.agora_bahia()
    return f"Relatório Controle de Prazos - {agora:%d-%m-%Y %Hh%M}.{formato}"


def montar(itens, formato, recorte="", atualizado_em=""):
    formato = str(formato or "").lower().strip(".")
    if formato not in MIMES:
        raise ValueError("formato inválido (use html, pdf ou pptx)")
    linhas = preparar(itens)
    info = {"recorte": str(recorte or "").strip() or "todas as ações cadastradas",
            "atualizado": str(atualizado_em or ""), "gerado": relogio.agora_bahia().strftime("%d/%m/%Y às %Hh%M")}
    fn = {"html": _html, "pdf": _pdf, "pptx": _pptx}[formato]
    return fn(linhas, resumo(linhas), info), formato, MIMES[formato]


# ----------------------------------------------------------------- HTML ----
# Página única e autossuficiente, pensada para três jeitos de abrir (pedido de
# 27/11/2026): tela 16:9 (ações em duas colunas), celular em retrato (tudo
# empilhado, resumo por órgão em cartões, barra de busca/filtro fixa no topo) e
# celular em paisagem (cabeçalho compacto, indicadores numa linha só, ações em
# duas colunas). Cada ação tem o seu botão de compartilhar no WhatsApp, com o
# texto da ação já montado (wa.me abre a escolha do contato).
# só símbolos do plano básico Unicode (3 bytes): no compartilhamento pelo .exe
# os emojis de 4 bytes (círculos coloridos) chegavam como "?" (30/11/2026)
# 03/12/2026: símbolos de TEXTO, não emoji — o relógio (emoji) chegava como
# "?" no WhatsApp, enquanto "—" e "·" chegavam certos.
# ■ vencido · ▲ crítico · ◆ atenção · ○ sem data · ✓ ok / concluído (igual a controle_prazos)
EMOJI_ALERTA = {"Vencido": "\u25A0", "Crítico": "\u25B2", "Atenção": "\u25C6", "OK": "\u2713", "Sem data": "\u25CB", "Concluído": "\u2713"}

_ICONE_WHATS = ('<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M12.04 2C6.58 2 2.13 6.45 '
                '2.13 11.91c0 1.75.46 3.45 1.32 4.95L2.05 22l5.25-1.38c1.45.79 3.08 1.21 4.74 1.21 5.46 0 9.91-4.45 '
                '9.91-9.91C21.95 6.45 17.5 2 12.04 2Zm5.8 14.02c-.24.68-1.42 1.31-1.96 1.36-.5.05-.97.24-3.27-.68-2.77'
                '-1.09-4.52-3.92-4.66-4.1-.13-.18-1.11-1.48-1.11-2.82 0-1.34.7-2 .95-2.27.25-.27.54-.34.72-.34h.52c.17 '
                '0 .4-.06.62.47.24.56.8 1.94.87 2.08.07.14.12.3.02.48-.09.18-.14.3-.27.46-.14.16-.29.36-.41.48-.14.14'
                '-.28.29-.12.56.16.27.71 1.17 1.52 1.9 1.05.93 1.93 1.22 2.2 1.36.27.14.43.12.59-.07.16-.18.68-.8.86'
                '-1.07.18-.27.36-.23.61-.14.25.09 1.58.75 1.85.88.27.14.45.2.52.32.07.11.07.66-.17 1.34Z"/></svg>')



# links clicáveis no relatório (03/12/2026): escapa e transforma http(s)://… e
# www.… em <a>; pontuação final fica fora do link
_RX_LINK = re.compile(r"\b(?:https?://|www\.)[^\s<>\"']+", re.IGNORECASE)


def _e_links(txt):
    partes, pos = [], 0
    for m in _RX_LINK.finditer(str(txt or "")):
        url = m.group(0).rstrip(".,;:!?)]")
        partes.append(html.escape(txt[pos:m.start()]))
        href = url if not url.lower().startswith("www.") else "http://" + url
        partes.append(f'<a href="{html.escape(href)}" target="_blank" rel="noopener">{html.escape(url)}</a>')
        pos = m.start() + len(url)
    partes.append(html.escape(txt[pos:]))
    return "".join(partes)

def _cabeca_whats(x):
    return f'*CONTROLE DE PRAZOS · CGAPE*\n{EMOJI_ALERTA[x["alerta"]]} *{x["alerta"].upper()}* — {x["situacao"]}'


def _corpo_whats(x, info):
    prazo = x["data_txt"] + (f' ({x["prazo_informado"]})' if x["prazo_informado"] else "")
    # cada item separado por uma linha em branco, para respirar na tela do WhatsApp
    itens = [f'*Ação:* {x["descricao"]}']
    for rot, chave in (("Órgão/Ministério", "ministerio"), ("Eixo", "eixo"), ("Projeto", "projeto")):
        if x[chave]:
            itens.append(f"*{rot}:* {x[chave]}")
    itens += [f"*Prazo:* {prazo}", f'*Status:* {x["status"] or "—"}', f'*Responsável:* {x["responsavel"]}']
    if x["investimento"] is not None:
        itens.append(f'*Investimento:* {moeda(x["investimento"])}')
    if x["observacoes"]:
        itens.append(f'*Observações:* {x["observacoes"]}')
    if x.get("fonte"):
        itens.append(f'*Fonte:* {x["fonte"]}')
    rodape = f'_Relatório gerado em {info["gerado"]} · ação #{x["id"]}_'
    return "\n\n".join([*itens, rodape])


def _texto_whats(x, info):
    return _cabeca_whats(x) + "\n\n" + _corpo_whats(x, info)


def _link_whats(x, info):
    from urllib.parse import quote
    return "https://wa.me/?text=" + quote(_texto_whats(x, info), safe="")


def _slug(a):
    return _norm(a).replace(" ", "-")


_CSS_HTML = r"""
:root { --fundo:#F2F4F7; --card:#fff; --borda:#D8DCE3; --txt:#0B1F3F; --txt2:#5B6576; --txt3:#8A93A3;
  --acento:#C62828; --sombra:0 1px 3px rgba(11,31,63,.08); --sombra2:0 6px 18px rgba(11,31,63,.14); --barra:rgba(242,244,247,.92); }
@media (prefers-color-scheme: dark) { :root:not([data-tema="claro"]) { --fundo:#0E1726; --card:#16233A; --borda:#26344D;
  --txt:#EAF0F8; --txt2:#AEB9CA; --txt3:#7D8AA0; --acento:#EF5350; --sombra:0 1px 3px rgba(0,0,0,.3);
  --sombra2:0 6px 18px rgba(0,0,0,.45); --barra:rgba(14,23,38,.92); } }
:root[data-tema="escuro"] { --fundo:#0E1726; --card:#16233A; --borda:#26344D; --txt:#EAF0F8; --txt2:#AEB9CA;
  --txt3:#7D8AA0; --acento:#EF5350; --sombra:0 1px 3px rgba(0,0,0,.3); --sombra2:0 6px 18px rgba(0,0,0,.45); --barra:rgba(14,23,38,.92); }
* { box-sizing:border-box; }
[hidden] { display:none !important; }
html { scroll-behavior:smooth; -webkit-text-size-adjust:100%; }
body { margin:0; background:var(--fundo); color:var(--txt); font-family:'Roboto','Segoe UI',Arial,sans-serif; font-size:14px;
  overflow-x:hidden; }
html { zoom:var(--zoom, 1.1); }
.cab-bot { flex:none; display:flex; gap:8px; align-items:center; flex-wrap:wrap; justify-content:flex-end; }
.fonte { display:flex; align-items:center; border:1px solid rgba(255,255,255,.3); border-radius:999px; overflow:hidden; }
.fonte button { font:inherit; font-size:12px; font-weight:800; color:#fff; background:rgba(255,255,255,.1); border:0;
  padding:7px 12px; cursor:pointer; min-height:36px; }
.fonte button:hover { background:rgba(255,255,255,.22); }
.fonte span { font-size:11.5px; color:#C9D6EA; padding:0 6px; min-width:42px; text-align:center; font-variant-numeric:tabular-nums; }

/* cabeçalho */
header { background:#0B1F3F; color:#fff; border-bottom:5px solid #C62828;
  padding:20px max(28px, env(safe-area-inset-right)) 16px max(28px, env(safe-area-inset-left)); }
.cab { max-width:1680px; margin:0 auto; display:flex; gap:16px; align-items:flex-end; justify-content:space-between; }
header .gov { font-size:11px; letter-spacing:1.5px; color:#4FA3E0; font-weight:700; }
header h1 { margin:4px 0 2px; font-size:26px; letter-spacing:.5px; line-height:1.15; }
header .sub { color:#C9D6EA; font-size:13px; }
/* "Sticky nav" (pedido do usuário em 07/12/2026): o cabeçalho fica preso no
   topo e encolhe ao rolar (html.topo-compacto, ligado por
   identidade_visual.JS_TOPO_COMPACTO_PAGINA, que também mantém --topo-h com
   a altura dele — a barra de busca/filtro fica presa logo abaixo). */
html { overflow-anchor:none; }
header { position:sticky; top:0; z-index:7; transition:padding .25s ease, box-shadow .25s ease; }
header h1 { transition:font-size .25s ease, margin .25s ease; }
header .gov, header .sub { max-height:40px; overflow:hidden; transition:max-height .25s ease, opacity .18s ease; }
html.topo-compacto header { padding-top:8px; padding-bottom:8px; box-shadow:0 8px 18px -8px rgba(11,31,63,.55); }
html.topo-compacto header h1 { font-size:18px; margin:0; }
html.topo-compacto header .gov, html.topo-compacto header .sub { max-height:0; opacity:0; }
html.topo-compacto .cab { align-items:center; }
@media (prefers-reduced-motion:reduce) { header, header * { transition:none !important; } }
#tema { flex:none; font:inherit; font-size:12px; font-weight:700; color:#fff; background:rgba(255,255,255,.1);
  border:1px solid rgba(255,255,255,.3); border-radius:999px; padding:7px 14px; cursor:pointer; min-height:36px; }

main { max-width:1680px; margin:0 auto; padding:20px max(20px, env(safe-area-inset-right)) 56px max(20px, env(safe-area-inset-left)); }

/* indicadores */
.kpis { display:grid; grid-template-columns:repeat(calc(var(--na, 6) + 4), minmax(0, 1fr)); gap:12px; margin-bottom:24px; }
.kpi { background:var(--card); border-radius:12px; padding:12px 14px; border-left:5px solid var(--c, var(--acento));
  box-shadow:var(--sombra); text-decoration:none; color:inherit; display:block; min-width:0; }
a.kpi { transition:box-shadow .15s, transform .15s; } a.kpi:hover { box-shadow:var(--sombra2); transform:translateY(-1px); }
.kpi.zero { opacity:.45; }
.kpi span { display:block; font-size:11px; font-weight:700; letter-spacing:.4px; color:var(--txt2); white-space:nowrap;
  overflow:hidden; text-overflow:ellipsis; }
.kpi b { display:block; font-size:32px; font-weight:900; color:var(--c, var(--txt)); line-height:1.2; font-variant-numeric:tabular-nums;
  white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.kpi small { display:block; font-size:11.5px; color:var(--txt3); line-height:1.3; }
.kpi.total { grid-column:span 2; --c:var(--txt); } .kpi.total b { font-size:40px; }
.kpi.inv { grid-column:span 2; --c:var(--acento); } .kpi.inv b.ni { font-size:20px; }

/* resumo por órgão */
h2.tit { font-size:15px; letter-spacing:.5px; margin:0 0 10px; color:var(--txt2); text-transform:uppercase; }
.tabela { background:var(--card); border-radius:12px; overflow:auto; box-shadow:var(--sombra); }
table { border-collapse:collapse; width:100%; font-size:13px; }
th { background:#0B1F3F; color:#fff; font-size:11.5px; font-weight:700; padding:9px 10px; text-align:center;
  border-bottom:3px solid var(--c, #C62828); white-space:nowrap; }
th:first-child { text-align:left; }
td { padding:8px 10px; border-bottom:1px solid var(--borda); }
tbody tr:last-child td { border-bottom:0; }
td.org { font-weight:600; } td.n { text-align:center; font-weight:800; color:var(--c, var(--txt)); font-variant-numeric:tabular-nums; }
td.z { color:var(--txt3); font-weight:400; } td.tot { color:var(--txt); } td.r { text-align:right; white-space:nowrap; font-weight:700; }
.orgs-m { display:none; }
.org-c { background:var(--card); border-radius:12px; box-shadow:var(--sombra); padding:12px 14px; }
.org-c .t { display:flex; justify-content:space-between; gap:10px; align-items:baseline; font-weight:700; }
.org-c .t b { font-size:20px; font-weight:900; font-variant-numeric:tabular-nums; }
.org-c .chips { display:flex; flex-wrap:wrap; gap:6px; margin-top:8px; }
.org-c .inv { margin-top:6px; font-size:12.5px; color:var(--txt2); } .org-c .inv b { color:var(--acento); }

/* selo de alerta (tom claro, legível nos dois temas) */
.chip { display:inline-flex; align-items:center; gap:6px; padding:3px 10px 3px 8px; border-radius:999px; font-size:12px;
  font-weight:800; white-space:nowrap; color:color-mix(in srgb, var(--c) 72%, #000);
  background:color-mix(in srgb, var(--c) 13%, #fff); border:1px solid color-mix(in srgb, var(--c) 45%, transparent); }
.chip::before { content:""; width:7px; height:7px; border-radius:50%; background:var(--c); flex:none; }
@media (prefers-color-scheme: dark) { :root:not([data-tema="claro"]) .chip { color:var(--c);
  background:color-mix(in srgb, var(--c) 18%, transparent); border-color:color-mix(in srgb, var(--c) 50%, transparent); } }
:root[data-tema="escuro"] .chip { color:var(--c); background:color-mix(in srgb, var(--c) 18%, transparent);
  border-color:color-mix(in srgb, var(--c) 50%, transparent); }

/* barra de busca e filtro (fica presa no topo ao rolar) */
.ferramentas { position:sticky; top:var(--topo-h, 0px); z-index:5; margin:26px -6px 6px; padding:10px 6px; background:var(--barra);
  -webkit-backdrop-filter:blur(8px); backdrop-filter:blur(8px); display:flex; gap:10px; align-items:center; flex-wrap:wrap; }
.ferramentas h2 { margin:0 auto 0 0; font-size:15px; letter-spacing:.5px; color:var(--txt2); }
#busca { font:inherit; font-size:16px; padding:9px 14px; border-radius:10px; border:1px solid var(--borda); background:var(--card);
  color:var(--txt); width:340px; max-width:100%; min-height:42px; }
#busca:focus-visible { outline:2px solid var(--acento); outline-offset:1px; border-color:var(--acento); }
.filtros { display:flex; gap:6px; flex-wrap:wrap; }
.filtros button { font:inherit; cursor:pointer; min-height:36px; }
.filtros button.chip[aria-pressed="false"] { opacity:.4; filter:grayscale(.6); }
#contador { font-size:12px; color:var(--txt2); width:100%; text-align:right; }
#contador:empty { display:none; }

/* ações */
.grupo { margin-top:18px; scroll-margin-top:calc(var(--topo-h, 0px) + 120px); }
.grupo h2 { font-size:16px; margin:0 0 10px; display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
.grupo h2 .chip { font-size:13px; }
.grupo h2 small { font-weight:400; color:var(--txt2); font-size:13px; }
.lista { display:grid; grid-template-columns:repeat(auto-fill, minmax(min(100%, 560px), 1fr)); gap:10px; align-items:start; }
.acao { container-type:inline-size; background:var(--card); border-radius:12px; border-left:5px solid var(--c);
  box-shadow:var(--sombra); break-inside:avoid; min-width:0; }
.acao .in { display:flex; gap:16px; padding:12px 16px; }
.acao .esq { flex:1; min-width:0; }
.acao .dir { flex:0 0 200px; text-align:right; display:flex; flex-direction:column; align-items:flex-end; gap:2px; }
.trilha { font-size:11.5px; color:var(--txt2); overflow-wrap:anywhere; }
.acao h3 { font-size:15px; margin:3px 0 7px; line-height:1.35; overflow-wrap:anywhere; }
.meta { display:flex; gap:6px 14px; flex-wrap:wrap; font-size:12.5px; color:var(--txt2); }
.meta b { color:var(--txt); font-weight:600; } .meta .id { color:var(--txt3); }
.obs { margin-top:7px; font-size:12.5px; color:var(--txt2); white-space:pre-wrap; overflow-wrap:anywhere;
  border-top:1px dashed var(--borda); padding-top:6px; }
.sit { font-weight:900; font-size:17px; color:var(--c); font-variant-numeric:tabular-nums; line-height:1.2; }
.prazo { font-size:12.5px; color:var(--txt2); } .prazo b { color:var(--txt); }
.inv-v { margin-top:4px; font-weight:800; color:var(--acento); font-variant-numeric:tabular-nums; }
.whats { margin-top:auto; padding-top:8px; }
.whats a { display:inline-flex; align-items:center; justify-content:center; width:32px; height:32px; border-radius:50%;
  color:#1FA855; background:color-mix(in srgb, #1FA855 8%, transparent);
  border:1px solid color-mix(in srgb, #1FA855 35%, transparent); text-decoration:none;
  transition:color .15s, background .15s, border-color .15s; }
.whats a:hover { color:#fff; background:#1FA855; border-color:#1FA855; }
.whats a:focus-visible { outline:3px solid color-mix(in srgb, #1FA855 45%, transparent); outline-offset:2px; }
.whats svg { width:17px; height:17px; flex:none; }
@container (max-width:520px) {
  .acao .in { flex-direction:column; gap:8px; }
  .acao .dir { flex-basis:auto; text-align:left; align-items:stretch; flex-direction:row; flex-wrap:wrap;
    column-gap:12px; row-gap:2px; border-top:1px solid var(--borda); padding-top:8px; }
  .acao .dir .sit { width:100%; }
  .acao .dir { position:relative; padding-right:44px; }
  .acao .whats { position:absolute; right:0; bottom:0; padding-top:0; }
  .acao .whats a { width:38px; height:38px; }
}
.vazio { color:var(--txt2); padding:30px; text-align:center; }
#nada { display:none; }
footer { text-align:center; color:var(--txt3); font-size:11.5px; padding:20px 20px max(20px, env(safe-area-inset-bottom)); }
#topo { position:fixed; right:max(16px, env(safe-area-inset-right)); bottom:max(16px, env(safe-area-inset-bottom)); z-index:6;
  width:44px; height:44px; border-radius:50%; border:0; background:#0B1F3F; color:#fff; font-size:20px; cursor:pointer;
  box-shadow:var(--sombra2); opacity:0; pointer-events:none; transition:opacity .2s; }
#topo.vis { opacity:1; pointer-events:auto; }

/* tela média (notebook / tablet paisagem) */
@media (max-width:1200px) {
  .kpis { grid-template-columns:repeat(4, minmax(0, 1fr)); }
}
/* celular / tablet em retrato */
@media (max-width:760px) {
  header { padding-top:16px; padding-bottom:12px; }
  header h1 { font-size:21px; }
  header .sub { font-size:12px; }
  .cab { align-items:flex-start; flex-wrap:wrap; }
  .cab-bot { width:100%; justify-content:flex-start; }
  html.topo-compacto .cab-bot { display:none; }   /* sticky nav: no celular, compacto = só o título */
  main { padding-top:14px; }
  .kpis { grid-template-columns:repeat(3, minmax(0, 1fr)); gap:8px; margin-bottom:18px; }
  .kpi { padding:9px 10px; border-left-width:4px; }
  .kpi b { font-size:24px; }
  .kpi small { display:none; }
  .kpi span { font-size:10px; }
  .kpi.total, .kpi.inv { grid-column:1 / -1; display:flex; align-items:center; gap:10px; flex-wrap:wrap; }
  .kpi.total span, .kpi.inv span { flex:1 1 auto; }
  .kpi.total b, .kpi.inv b { font-size:26px; order:2; }
  .kpi.total small, .kpi.inv small { display:block; width:100%; order:3; }
  .tabela { display:none; }
  .orgs-m { display:grid; gap:8px; }
  .ferramentas { margin-top:18px; }
  .ferramentas h2 { width:100%; font-size:13px; }
  #busca { width:100%; }
  .filtros { flex-wrap:nowrap; overflow-x:auto; width:100%; padding-bottom:2px; scrollbar-width:none; }
  .filtros::-webkit-scrollbar { display:none; }
  .lista { grid-template-columns:1fr; }
}
/* celular em paisagem (tela larga e baixa) */
@media screen and (orientation:landscape) and (max-height:540px) and (min-width:541px) {
  header { padding-top:10px; padding-bottom:8px; border-bottom-width:4px; }
  header .gov { display:none; }
  header h1 { font-size:18px; margin:0; }
  header .sub { font-size:11.5px; }
  main { padding-top:12px; }
  .kpis { grid-template-columns:minmax(0, .9fr) repeat(var(--na, 6), minmax(0, .75fr)) minmax(0, 1.6fr); gap:6px; margin-bottom:16px; }
  .kpi { padding:7px 8px; border-left-width:4px; display:block; }
  .kpi.total, .kpi.inv { grid-column:auto; display:block; }
  .kpi b, .kpi.total b, .kpi.inv b { font-size:20px; }
  .kpi.inv b { font-size:18px; } .kpi.inv b.ni { font-size:13px; }
  .kpi span { font-size:9.5px; }
  .kpi small, .kpi.total small, .kpi.inv small { display:none; }
  .tabela { display:block; } .orgs-m { display:none; }
  .ferramentas { position:static; margin-top:16px; }
  .ferramentas h2 { width:auto; }
  #busca { width:260px; }
  .filtros { width:auto; flex-wrap:wrap; }
  .lista { grid-template-columns:repeat(auto-fill, minmax(min(100%, 360px), 1fr)); }
}
/* celular em pé: a busca flutua embaixo, ao lado do botão de voltar ao topo
   (o desfoque da barra prenderia o campo nela, por isso sai) */
@media screen and (max-width:540px), screen and (max-width:768px) and (orientation:portrait), screen and (max-width:768px) and (min-height:541px) {
  .ferramentas { -webkit-backdrop-filter:none; backdrop-filter:none; background:var(--fundo); }
  #nada { scroll-margin-top:calc(var(--topo-h, 0px) + 120px); }
  #busca { position:fixed; z-index:7; width:auto; max-width:none; height:48px; padding:0 18px; border-radius:24px; border-color:var(--txt3);
    left:max(12px, env(safe-area-inset-left)); right:calc(70px + env(safe-area-inset-right));
    bottom:calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); box-shadow:0 6px 20px rgba(11,31,63,.35); -webkit-appearance:none; appearance:none; }
  #topo { right:calc(12px + env(safe-area-inset-right)); bottom:calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); width:48px; height:48px; }
  footer { padding-bottom:calc(80px + env(safe-area-inset-bottom)); }
}
@media print {
  html { zoom:1 !important; } body { background:#fff; } #tema, #topo, .fonte, .filtros, #busca, .whats { display:none !important; }
  .ferramentas { position:static; background:none; }
  header { position:static !important; box-shadow:none !important; }
  header .gov, header .sub { max-height:none !important; opacity:1 !important; }
  html.topo-compacto header { padding-top:20px; padding-bottom:16px; }
  html.topo-compacto header h1 { font-size:26px; margin:4px 0 2px; }
  .acao, .kpi, .tabela, .org-c { box-shadow:none; border:1px solid #D8DCE3; }
  .lista { display:block; } .acao { margin-bottom:8px; }
}
"""

_JS_HTML = r"""
// 04/12/2026: o alerta de cada ação é recalculado pela data de HOJE sempre que
// o arquivo é aberto (o relatório pode ser aberto dias depois de exportado).
(function () {
  var C = window.PRZ_CFG; if (!C) return;
  var agora = new Date(), hoje = Date.UTC(agora.getFullYear(), agora.getMonth(), agora.getDate());
  function dd(n) { return (n < 10 ? "0" : "") + n; }
  function norm(s) { return String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase(); }
  var cont = {}, porOrg = {};
  C.alertas.forEach(function (a) { cont[a] = 0; });
  var acoes = [].slice.call(document.querySelectorAll(".acao"));
  acoes.forEach(function (el) {
    var pz = el.dataset.prazo, dias = null, a, sit;
    if (pz) { var q = pz.split("-"); dias = Math.round((Date.UTC(+q[0], +q[1] - 1, +q[2]) - hoje) / 864e5); }
    if (el.dataset.concl === "1") { a = "Concluído"; sit = "concluído"; }
    else if (dias === null) { a = "Sem data"; sit = "sem prazo definido"; }
    else {
      a = dias < 0 ? "Vencido" : dias <= 7 ? "Crítico" : dias <= 30 ? "Atenção" : "OK";
      sit = dias < 0 ? (-dias) + (dias === -1 ? " dia" : " dias") + " de atraso"
          : dias === 0 ? "vence hoje" : "faltam " + dias + (dias === 1 ? " dia" : " dias");
    }
    el.dataset.alerta = a;
    el.style.setProperty("--c", "#" + C.cor[a]);
    el.querySelector(".sit").textContent = sit;
    el.dataset.busca = el.dataset.bbase + " " + norm(a);
    var cab = "*CONTROLE DE PRAZOS · CGAPE*\n" + C.simbolo[a] + " *" + a.toUpperCase() + "* — " + sit;
    var w = el.querySelector(".whats a");
    if (w) {
      w.href = "https://wa.me/?text=" + encodeURIComponent(cab + "\n\n" + el.dataset.wcorpo);
      w.rel = "noopener noreferrer";
      w.onclick = function (ev) {
        if (!window.confirm("Você está prestes a abrir o WhatsApp (serviço externo de terceiros) com os dados desta ação. Deseja continuar?")) ev.preventDefault();
      };
    }
    cont[a]++;
    var o = porOrg[el.dataset.org] = porOrg[el.dataset.org] || {};
    o[a] = (o[a] || 0) + 1;
  });
  // cada ação vai para o grupo do seu alerta, por prazo e depois descrição
  acoes.sort(function (x, y) {
    var kx = (x.dataset.prazo || "9999-99-99") + "|" + x.dataset.ord, ky = (y.dataset.prazo || "9999-99-99") + "|" + y.dataset.ord;
    return kx < ky ? -1 : kx > ky ? 1 : 0;
  });
  acoes.forEach(function (el) {
    var g = document.querySelector('.grupo[data-alerta="' + el.dataset.alerta + '"] .lista');
    if (g) g.appendChild(el);
  });
  var ativos = C.alertas.filter(function (a) { return cont[a]; });
  C.alertas.forEach(function (a) {
    var n = cont[a], sel = '[data-alerta="' + a + '"]';
    document.querySelectorAll(".grupo" + sel).forEach(function (g) {
      g.hidden = !n; g.querySelector(".qtd").textContent = n + (n === 1 ? " ação" : " ações");
    });
    document.querySelectorAll(".kpi" + sel).forEach(function (k) { k.hidden = !n; k.querySelector("b").textContent = n; });
    document.querySelectorAll(".filtros button" + sel).forEach(function (b) { b.hidden = !n; b.textContent = a + " · " + n; });
    document.querySelectorAll("th" + sel).forEach(function (t) { t.hidden = !n; });
  });
  var kp = document.querySelector(".kpis"); if (kp) kp.style.setProperty("--na", ativos.length);
  document.querySelectorAll("tr[data-org]").forEach(function (tr) {
    var o = porOrg[tr.dataset.org] || {};
    tr.querySelectorAll("td[data-alerta]").forEach(function (td) {
      var a = td.dataset.alerta, n = o[a] || 0;
      td.hidden = !cont[a]; td.textContent = n || "–"; td.classList.toggle("z", !n);
    });
  });
  document.querySelectorAll(".org-c[data-org]").forEach(function (c) {
    var o = porOrg[c.dataset.org] || {}, h = "";
    C.alertas.forEach(function (a) {
      if (o[a]) h += '<span class="chip" style="--c:#' + C.cor[a] + '">' + o[a] + " " + a.toLowerCase() + "</span>";
    });
    c.querySelector(".chips").innerHTML = h;
  });
  var calc = document.getElementById("calc");
  if (calc) calc.textContent = " · prazos contados até hoje, " + dd(agora.getDate()) + "/" + dd(agora.getMonth() + 1) + "/" + agora.getFullYear();
})();
(function () {
  var raiz = document.documentElement, z = 1.1;
  try { var zs = parseFloat(localStorage.getItem("prz-rel-zoom")); if (zs >= 0.8 && zs <= 1.8) z = zs; } catch (e) {}
  function zoom(nz) {
    z = Math.round(Math.min(1.8, Math.max(0.8, nz)) * 10) / 10;
    raiz.style.setProperty("--zoom", z);
    document.getElementById("fTam").textContent = Math.round(z * 100) + "%";
    try { localStorage.setItem("prz-rel-zoom", z); } catch (e) {}
  }
  zoom(z);
  document.getElementById("fMenos").addEventListener("click", function () { zoom(z - 0.1); });
  document.getElementById("fMais").addEventListener("click", function () { zoom(z + 0.1); });
})();
(function () {
  var raiz = document.documentElement, botTema = document.getElementById("tema");
  function temaAtual() {
    return raiz.dataset.tema || (window.matchMedia("(prefers-color-scheme: dark)").matches ? "escuro" : "claro");
  }
  function rotulo() { botTema.textContent = temaAtual() === "escuro" ? "☀ Modo claro" : "☾ Modo escuro"; }
  try { var salvo = localStorage.getItem("prz-rel-tema"); if (salvo) raiz.dataset.tema = salvo; } catch (e) {}
  rotulo();
  botTema.addEventListener("click", function () {
    raiz.dataset.tema = temaAtual() === "escuro" ? "claro" : "escuro"; rotulo();
    try { localStorage.setItem("prz-rel-tema", raiz.dataset.tema); } catch (e) {}
  });

  var caixa = document.getElementById("busca"), contador = document.getElementById("contador");
  var botoes = [].slice.call(document.querySelectorAll(".filtros button"));
  var total = document.querySelectorAll(".acao").length;
  function norm(s) { return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase(); }
  function aplicar() {
    var t = norm(caixa.value).split(/\s+/).filter(Boolean), vis = 0;
    var ligados = botoes.filter(function (b) { return b.getAttribute("aria-pressed") === "true"; })
                        .map(function (b) { return b.dataset.alerta; });
    document.querySelectorAll(".grupo").forEach(function (g) {
      var n = 0, liberado = ligados.indexOf(g.dataset.alerta) !== -1;
      g.querySelectorAll(".acao").forEach(function (a) {
        var ok = liberado && t.every(function (p) { return a.dataset.busca.indexOf(p) !== -1; });
        a.style.display = ok ? "" : "none"; if (ok) n++;
      });
      g.style.display = n ? "" : "none"; vis += n;
    });
    contador.textContent = vis === total ? "" : vis + " de " + total + " ações";
    document.getElementById("nada").style.display = vis || !total ? "none" : "block";
  }
  var esperaRolagem = null;
  caixa.addEventListener("input", function () {
    aplicar();
    // celular em pé: traz o 1º resultado para a tela só se estiver abaixo da área visível
    clearTimeout(esperaRolagem);
    if (!caixa.value.trim() || getComputedStyle(caixa).position !== "fixed") return;
    esperaRolagem = setTimeout(function () {
      var alvo = [].slice.call(document.querySelectorAll(".grupo, #nada")).filter(function (g) { return g.offsetHeight; })[0];
      if (!alvo) return;
      var altVis = window.visualViewport ? window.visualViewport.height : window.innerHeight;
      var topoAlvo = alvo.getBoundingClientRect().top;
      if (topoAlvo > altVis - 120 || topoAlvo < 0) alvo.scrollIntoView({block: "start"});
    }, 220);
  });
  botoes.forEach(function (b) {
    b.addEventListener("click", function () {
      b.setAttribute("aria-pressed", b.getAttribute("aria-pressed") === "true" ? "false" : "true"); aplicar();
    });
  });
  // clicar num indicador garante que o grupo esteja visível antes de rolar até ele
  document.querySelectorAll("a.kpi").forEach(function (k) {
    k.addEventListener("click", function () {
      var alvo = k.getAttribute("href").slice(1), g = document.getElementById(alvo);
      if (!g) return;
      botoes.forEach(function (b) { if (b.dataset.alerta === g.dataset.alerta) b.setAttribute("aria-pressed", "true"); });
      aplicar();
    });
  });
  var topo = document.getElementById("topo");
  window.addEventListener("scroll", function () { topo.classList.toggle("vis", window.scrollY > 600); }, {passive: true});
  topo.addEventListener("click", function () { window.scrollTo(0, 0); });
})();
"""


def _html(linhas, res, info):
    e = html.escape
    kpis = [f'<div class="kpi total"><span>AÇÕES NO RECORTE</span><b>{res["total"]}</b>'
            f'<small>{e(info["recorte"])}</small></div>']
    for a in ALERTAS:
        n = res["cont"][a]
        kpis.append(f'<a class="kpi" href="#g-{_slug(a)}" data-alerta="{e(a)}"{"" if n else " hidden"} '
                    f'style="--c:#{ALERTA_COR[a]}"><span>{e(a.upper())}</span><b>{n}</b>'
                    f'<small>{e(ALERTA_DESC[a])}</small></a>')
    inv_txt = moeda(res["inv_total"], True) if res["n_inv"] else "não informado"
    kpis.append(f'<div class="kpi inv"><span>INVESTIMENTO</span><b{"" if res["n_inv"] else " class=ni"}>{e(inv_txt)}</b>'
                f'<small>{res["n_inv"]} de {res["total"]} ações com valor informado</small></div>')

    cab_org = "".join(f'<th style="--c:#{ALERTA_COR[a]}" data-alerta="{e(a)}"{"" if res["cont"][a] else " hidden"}>{e(a)}</th>'
                      for a in ALERTAS)
    lin_org, cards_org = [], []
    for nome, o in res["orgaos"]:
        cels = "".join(f'<td class="n{" z" if not o[a] else ""}" style="--c:#{ALERTA_COR[a]}" data-alerta="{e(a)}"'
                       f'{"" if res["cont"][a] else " hidden"}>{o[a] or "–"}</td>' for a in ALERTAS)
        inv_o = moeda(o["inv"], True) if o["n_inv"] else ""
        lin_org.append(f'<tr data-org="{e(nome)}"><td class="org">{e(nome)}</td>{cels}<td class="n tot">{o["total"]}</td>'
                       f'<td class="r">{e(inv_o) or "–"}</td></tr>')
        chips = "".join(f'<span class="chip" style="--c:#{ALERTA_COR[a]}">{o[a]} {e(a.lower())}</span>'
                        for a in ALERTAS if o[a])
        cards_org.append(f'<div class="org-c" data-org="{e(nome)}"><div class="t"><span>{e(nome)}</span><b>{o["total"]}</b></div>'
                         f'<div class="chips">{chips}</div>'
                         + (f'<div class="inv">Investimento: <b>{e(inv_o)}</b></div>' if inv_o else "") + "</div>")

    secoes = []
    por_alerta = dict(grupos(linhas))
    for a in ALERTAS:
        lst = por_alerta.get(a, [])
        cor = ALERTA_COR[a]
        cards = []
        for x in lst:
            obs = (f'<div class="obs"><b>Observações:</b> {_e_links(x["observacoes"])}</div>' if x["observacoes"] else "")
            inf = f' <i>({e(x["prazo_informado"])})</i>' if x["prazo_informado"] else ""
            inv = (f'<div class="inv-v">{e(moeda(x["investimento"]))}</div>' if x["investimento"] is not None else "")
            bbase = _norm(" ".join([x["id"], x["descricao"], x["projeto"], x["ministerio"], x["eixo"], x["status"],
                                    x["responsavel"], x["observacoes"]]))
            busca = bbase + " " + _norm(a)
            dados = (f'data-prazo="{x["data"].isoformat() if x["data"] else ""}" '
                     f'data-concl="{"1" if a == "Concluído" else "0"}" data-org="{e(x["ministerio"] or "Não informado")}" '
                     f'data-ord="{e(_norm(x["descricao"]))}" data-bbase="{e(bbase)}" data-wcorpo="{e(_corpo_whats(x, info))}"')
            trilha = " · ".join(v for v in (x["ministerio"], x["eixo"], x["projeto"]) if v)
            cards.append(f'''<article class="acao" data-busca="{e(busca)}" {dados}><div class="in">
  <div class="esq">
    <div class="trilha">{e(trilha)}</div>
    <h3>{e(x["descricao"])}</h3>
    <div class="meta"><span><b>Status:</b> {e(x["status"] or "—")}</span><span><b>Responsável:</b> {e(x["responsavel"])}</span><span class="id">#{e(x["id"])}</span></div>
    {obs}
  </div>
  <div class="dir">
    <div class="sit">{e(x["situacao"])}</div>
    <div class="prazo">Prazo: <b>{e(x["data_txt"])}</b>{inf}</div>
    {inv}
    <div class="whats"><a href="{e(_link_whats(x, info))}" target="_blank" rel="noopener" title="Compartilhar esta ação no WhatsApp" aria-label="Compartilhar esta ação no WhatsApp">{_ICONE_WHATS}</a></div>
  </div>
</div></article>''')
        secoes.append(f'''<section class="grupo" id="g-{_slug(a)}" data-alerta="{e(a)}" style="--c:#{cor}"{"" if lst else " hidden"}>
  <h2><span class="chip">{e(a)}</span> <span class="qtd">{len(lst)} {"ação" if len(lst) == 1 else "ações"}</span> <small>· {e(ALERTA_DESC[a])}</small></h2>
  <div class="lista">{"".join(cards)}</div>
</section>''')

    filtros = "".join(f'<button type="button" class="chip" style="--c:#{ALERTA_COR[a]}" data-alerta="{e(a)}" '
                      f'aria-pressed="true"{"" if por_alerta.get(a) else " hidden"}>{e(a)} · {len(por_alerta.get(a, []))}</button>'
                      for a in ALERTAS)
    cfg = json.dumps({"alertas": ALERTAS, "cor": ALERTA_COR, "simbolo": EMOJI_ALERTA}, ensure_ascii=False)
    vazio = '<p class="vazio">Nenhuma ação no recorte.</p>' if not linhas else ""
    atual = f' · cadastro atualizado em {e(info["atualizado"])}' if info["atualizado"] else ""
    return f'''<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover, interactive-widget=resizes-visual">
<meta name="theme-color" content="#0B1F3F">
{interface_mobile.JS_TELA_LARGA}<title>Relatório · Controle de Prazos</title>
<style>{_CSS_HTML}</style></head>
<body>
<header><div class="cab">
  <div>
    <div class="gov">GOVERNO DO ESTADO DA BAHIA · CGAPE</div>
    <h1>{TITULO}</h1>
    <div class="sub">{e(SUBTITULO)} · relatório gerado em {e(info["gerado"])}{atual}<span id="calc"></span></div>
  </div>
  <div class="cab-bot">
    <div class="fonte" role="group" aria-label="Tamanho do texto">
      <button type="button" id="fMenos" title="Diminuir o texto" aria-label="Diminuir o texto">A−</button>
      <span id="fTam">110%</span>
      <button type="button" id="fMais" title="Aumentar o texto" aria-label="Aumentar o texto">A+</button>
    </div>
    <button type="button" id="tema">Tema</button>
  </div>
</div></header>
<main>
  <div class="kpis" style="--na:{len(res["ativos"])}">{"".join(kpis)}</div>
  <h2 class="tit">Resumo por órgão / ministério</h2>
  <div class="tabela"><table><thead><tr><th>Órgão / Ministério</th>{cab_org}<th>Total</th><th>Investimento</th></tr></thead>
  <tbody>{"".join(lin_org)}</tbody></table></div>
  <div class="orgs-m">{"".join(cards_org)}</div>
  <div class="ferramentas"><h2>AÇÕES POR ALERTA DE PRAZO</h2>
    <input id="busca" type="search" placeholder="Buscar ação, órgão, responsável…" aria-label="Buscar nas ações">
    <div class="filtros" role="group" aria-label="Filtrar por alerta">{filtros}</div>
    <div id="contador" aria-live="polite"></div></div>
  {vazio}<p class="vazio" id="nada">Nenhuma ação encontrada com essa busca e esses filtros.</p>{"".join(secoes)}
</main>
<footer>CGAPE · Controle de Prazos — recorte: {e(info["recorte"])}</footer>
<button type="button" id="topo" aria-label="Voltar ao topo">↑</button>
<script>window.PRZ_CFG = {cfg};</script>
<script>{_JS_HTML}</script>
<script>{interface_mobile.JS_TECLADO}</script>
<script>{iv.JS_TOPO_COMPACTO_PAGINA}</script>
</body></html>'''.encode("utf-8")


# ------------------------------------------------------------------ PDF ----
def _fontes_pdf():
    from reportlab.pdfbase import pdfmetrics
    nomes = pdfmetrics.getRegisteredFontNames()
    if "Calibri" in nomes and "Calibri-Bold" in nomes:
        return "Calibri", "Calibri-Bold"
    return "Helvetica", "Helvetica-Bold"


def _pdf(linhas, res, info):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)
    e = html.escape
    F, FB = _fontes_pdf()
    c = lambda h: colors.HexColor("#" + h)
    larg_pag, alt_pag = landscape(A4)
    margem = 12 * mm
    util = larg_pag - 2 * margem

    st = {
        "cel": ParagraphStyle("cel", fontName=F, fontSize=9.5, leading=12, textColor=c(NAVY)),
        "celb": ParagraphStyle("celb", fontName=FB, fontSize=9.5, leading=12, textColor=c(NAVY)),
        "num": ParagraphStyle("num", fontName=FB, fontSize=9.5, leading=12, textColor=c(NAVY), alignment=1),
        "dir": ParagraphStyle("dir", fontName=FB, fontSize=9.5, leading=12, textColor=c(NAVY), alignment=2),
        "cabc": ParagraphStyle("cabc", fontName=FB, fontSize=8, leading=10, textColor=colors.white, alignment=1),
        "cabd": ParagraphStyle("cabd", fontName=FB, fontSize=8, leading=10, textColor=colors.white, alignment=2),
        "pq": ParagraphStyle("pq", fontName=F, fontSize=8.5, leading=10.5, textColor=c(CINZA)),
        "cab": ParagraphStyle("cab", fontName=FB, fontSize=8.5, leading=10.5, textColor=colors.white),
        "sec": ParagraphStyle("sec", fontName=FB, fontSize=12, leading=15, textColor=c(NAVY), spaceBefore=8, spaceAfter=4),
        "kv": ParagraphStyle("kv", fontName=FB, fontSize=18, leading=21, alignment=1),
        "kr": ParagraphStyle("kr", fontName=FB, fontSize=7, leading=9, alignment=1, textColor=c(CINZA)),
        "ks": ParagraphStyle("ks", fontName=F, fontSize=6.8, leading=8.4, alignment=1, textColor=c("8A93A3")),
    }

    def topo(cv, doc):
        cv.saveState()
        cv.setFillColor(c(NAVY))
        cv.rect(0, alt_pag - 20 * mm, larg_pag, 20 * mm, stroke=0, fill=1)
        cv.setFillColor(c(VERMELHO))
        cv.rect(0, alt_pag - 21.5 * mm, larg_pag, 1.5 * mm, stroke=0, fill=1)
        cv.setFillColor(c("4FA3E0"))
        cv.setFont(FB, 7.5)
        cv.drawString(margem, alt_pag - 7 * mm, "GOVERNO DO ESTADO DA BAHIA · CGAPE")
        cv.setFillColor(colors.white)
        cv.setFont(FB, 15)
        cv.drawString(margem, alt_pag - 13.5 * mm, TITULO)
        cv.setFillColor(c("C9D6EA"))
        cv.setFont(F, 8.5)
        sub = f"{SUBTITULO} · gerado em {info['gerado']}"
        if info["atualizado"]:
            sub += f" · cadastro atualizado em {info['atualizado']}"
        cv.drawString(margem, alt_pag - 18 * mm, sub)
        cv.setFillColor(c(CINZA))
        cv.setFont(F, 7.5)
        cv.drawString(margem, 7 * mm, f"Recorte: {info['recorte']}"[:180])
        cv.drawRightString(larg_pag - margem, 7 * mm, f"página {doc.page}")
        cv.restoreState()

    def elementos(dividir):
        el = []
        # indicadores
        cel_k, cores_k = [], []
        itens_k = [("AÇÕES", str(res["total"]), "no recorte", NAVY)]
        itens_k += [(a.upper(), str(res["cont"][a]), ALERTA_DESC[a], ALERTA_COR[a]) for a in res["ativos"]]
        itens_k.append(("INVESTIMENTO", moeda(res["inv_total"], True) if res["n_inv"] else "—",
                        f"{res['n_inv']} de {res['total']} com valor", VERMELHO))
        for rot, val, sub, cor in itens_k:
            cel_k.append([Paragraph(e(rot), st["kr"]),
                          Paragraph(f'<font color="#{cor}">{e(val)}</font>', st["kv"]),
                          Paragraph(e(sub), st["ks"])])
            cores_k.append(cor)
        larg_k = util / len(itens_k)
        tk = Table([[Table([[p] for p in cel], colWidths=[larg_k - 6]) for cel in cel_k]],
                   colWidths=[larg_k] * len(itens_k))
        est_k = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BACKGROUND", (0, 0), (-1, -1), c("F2F4F7")),
                 ("BOX", (0, 0), (-1, -1), 0.5, c("D8DCE3")), ("INNERGRID", (0, 0), (-1, -1), 2, colors.white)]
        for i, cor in enumerate(cores_k):
            est_k.append(("LINEABOVE", (i, 0), (i, 0), 3, c(cor)))
        tk.setStyle(TableStyle(est_k))
        el += [tk, Spacer(1, 6)]

        # resumo por órgão
        el.append(Paragraph("Resumo por órgão / ministério", st["sec"]))
        cab = [Paragraph("Órgão / Ministério", st["cab"])] + [Paragraph(e(a), st["cabc"]) for a in res["ativos"]] + \
              [Paragraph("Total", st["cabc"]), Paragraph("Investimento", st["cabd"])]
        dados = [cab]
        for nome, o in res["orgaos"]:
            dados.append([Paragraph(e(nome), st["celb"])] +
                         [Paragraph(f'<font color="#{ALERTA_COR[a] if o[a] else "8A93A3"}">{o[a] or "–"}</font>', st["num"])
                          for a in res["ativos"]] +
                         [Paragraph(str(o["total"]), st["num"]),
                          Paragraph(e(moeda(o["inv"], True)) if o["n_inv"] else "–", st["dir"])])
        na = len(res["ativos"])
        lc = [util * (0.76 - 0.07 * na)] + [util * 0.07] * na + [util * 0.07, util * 0.17]
        to = Table(dados, colWidths=lc, repeatRows=1)
        to.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), c(NAVY)), ("LINEBELOW", (0, 0), (-1, 0), 2, c(VERMELHO)),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c("F7F8FA")]),
            ("LINEBELOW", (0, 1), (-1, -1), 0.4, c("D8DCE3")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (1, 1), (-2, -1), "CENTER"), ("ALIGN", (-1, 1), (-1, -1), "RIGHT"),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        el += [to, Spacer(1, 4)]

        # ações por alerta
        # fonte maior e observação completa, sem corte em 300 caracteres (pedido
        # do usuário em 28/12/2026); a coluna Ação ficou mais larga e a linha
        # só continua na página seguinte (splitInRow) se não couber numa página inteira
        lc = [util * 0.38, util * 0.16, util * 0.10, util * 0.12, util * 0.11, util * 0.13]
        for a, lst in grupos(linhas):
            cor = ALERTA_COR[a]
            tit = Paragraph(f'<font color="#{cor}">{e(a.upper())}</font> · {len(lst)} '
                            f'{"ação" if len(lst) == 1 else "ações"} <font size="9" color="#{CINZA}">({e(ALERTA_DESC[a])})</font>',
                            st["sec"])
            dados = [[Paragraph(t, st["cab"]) for t in ("Ação", "Órgão · Eixo · Projeto", "Prazo", "Situação",
                                                        "Status · Responsável", "Investimento")]]
            for x in lst:
                desc = f'<b>{e(x["descricao"])}</b>'
                if x["observacoes"]:
                    obs = e(x["observacoes"].strip()).replace("\r\n", "\n").replace("\n", "<br/>")
                    desc += f'<br/><font size="8.5" color="#{CINZA}">Obs.: {obs}</font>'
                prazo = e(x["data_txt"]) + (f'<br/><font size="8.5" color="#{CINZA}">{e(x["prazo_informado"])}</font>'
                                            if x["prazo_informado"] else "")
                dados.append([
                    Paragraph(desc, st["cel"]),
                    Paragraph(e(" · ".join(v for v in (x["ministerio"], x["eixo"], x["projeto"]) if v)), st["pq"]),
                    Paragraph(prazo, st["cel"]),
                    Paragraph(f'<font color="#{cor}"><b>{e(x["situacao"])}</b></font>', st["cel"]),
                    Paragraph(e(x["status"] or "—") + f'<br/><font size="8.5" color="#{CINZA}">{e(x["responsavel"])}</font>',
                              st["cel"]),
                    Paragraph(e(moeda(x["investimento"])) if x["investimento"] is not None else "–", st["cel"]),
                ])
            t = Table(dados, colWidths=lc, repeatRows=1, splitInRow=dividir)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), c(NAVY)), ("LINEBELOW", (0, 0), (-1, 0), 2, c(cor)),
                ("LINEBEFORE", (0, 1), (0, -1), 3, c(cor)),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c("F7F8FA")]),
                ("LINEBELOW", (0, 1), (-1, -1), 0.4, c("D8DCE3")), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (-1, 1), (-1, -1), "RIGHT"),
                ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]))
            el.append(KeepTogether([tit, t]) if len(lst) <= 3 else tit)
            if len(lst) > 3:
                el.append(t)
        if not linhas:
            el.append(Paragraph("Nenhuma ação no recorte.", st["cel"]))

        return el

    from reportlab.platypus.doctemplate import LayoutError
    for dividir in (0, 1):
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=margem, rightMargin=margem,
                                topMargin=26 * mm, bottomMargin=13 * mm, title="Relatório · Controle de Prazos",
                                author="CGAPE")
        try:
            doc.build(elementos(dividir), onFirstPage=topo, onLaterPages=topo)
            break
        except LayoutError:   # observação maior que uma página: divide a linha
            if dividir:
                raise
    return buf.getvalue()


# ----------------------------------------------------------------- PPTX ----
def _pptx(linhas, res, info):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt

    try:
        import identidade_visual as iv
        fonte = iv.FONTE_PPTX
    except Exception:
        fonte = "Calibri"
    rgb = lambda h: RGBColor.from_string(h)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    W, H = prs.slide_width, prs.slide_height
    cm = lambda v: Emu(int(v * 360000))
    vazio = prs.slide_layouts[6]

    def caixa(sl, x, y, w, h, cor=None, linha=None, forma=MSO_SHAPE.RECTANGLE):
        s = sl.shapes.add_shape(forma, x, y, w, h)
        if cor:
            s.fill.solid()
            s.fill.fore_color.rgb = rgb(cor)
        else:
            s.fill.background()
        if linha:
            s.line.color.rgb = rgb(linha)
            s.line.width = Pt(0.75)
        else:
            s.line.fill.background()
        s.shadow.inherit = False
        return s

    def texto(sl, x, y, w, h, partes, alin=PP_ALIGN.LEFT, ancora=MSO_ANCHOR.TOP):
        """partes: lista de parágrafos; cada parágrafo é lista de (txt, pt, negrito, cor)."""
        tb = sl.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = ancora
        tf.margin_left = tf.margin_right = cm(0.1)
        tf.margin_top = tf.margin_bottom = cm(0.05)
        for i, par in enumerate(partes):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = alin
            for txt, pt, neg, cor in par:
                r = p.add_run()
                r.text = txt
                r.font.size = Pt(pt)
                r.font.bold = neg
                r.font.name = fonte
                r.font.color.rgb = rgb(cor)
        return tb

    def cabecalho(sl, subtitulo):
        caixa(sl, 0, 0, W, cm(1.9), NAVY)
        caixa(sl, 0, cm(1.9), W, cm(0.14), VERMELHO)
        texto(sl, cm(0.8), cm(0.18), cm(24), cm(0.5), [[("GOVERNO DO ESTADO DA BAHIA · CGAPE", 9, True, "4FA3E0")]])
        texto(sl, cm(0.8), cm(0.62), cm(24), cm(1.2), [[(TITULO, 22, True, "FFFFFF"),
                                                        ("   " + subtitulo, 12, False, "C9D6EA")]])
        texto(sl, cm(22), cm(0.62), cm(11.1), cm(1.0), [[(f"gerado em {info['gerado']}", 10, False, "C9D6EA")]],
              alin=PP_ALIGN.RIGHT)
        texto(sl, cm(0.8), H - cm(0.75), cm(32), cm(0.6),
              [[(f"Recorte: {info['recorte']}"[:200], 9, False, CINZA)]])

    # --- slide 1: visão geral ---
    sl = prs.slides.add_slide(vazio)
    cabecalho(sl, "Visão geral")
    itens_k = [("AÇÕES NO RECORTE", str(res["total"]), "", NAVY)]
    itens_k += [(a.upper(), str(res["cont"][a]), ALERTA_DESC[a], ALERTA_COR[a]) for a in res["ativos"]]
    x0, y0, gap = cm(0.8), cm(2.6), cm(0.3)
    lk = (W - 2 * x0 - gap * (len(itens_k) - 1)) // len(itens_k)
    for i, (rot, val, sub, cor) in enumerate(itens_k):
        x = x0 + i * (lk + gap)
        caixa(sl, x, y0, lk, cm(2.9), "F2F4F7")
        caixa(sl, x, y0, lk, cm(0.12), cor)
        texto(sl, x, y0 + cm(0.25), lk, cm(2.6),
              [[(rot, 9, True, CINZA)], [(val, 30, True, cor)], [(sub, 8, False, "8A93A3")]],
              alin=PP_ALIGN.CENTER)
    yi = y0 + cm(3.3)
    caixa(sl, x0, yi, W - 2 * x0, cm(1.3), "FDECEC")
    texto(sl, x0 + cm(0.4), yi, W - 2 * x0 - cm(0.8), cm(1.3),
          [[("INVESTIMENTO TOTAL  ", 11, True, CINZA),
            (moeda(res["inv_total"]) if res["n_inv"] else "não informado", 20 if res["n_inv"] else 14, True, VERMELHO),
            (f"    {res['n_inv']} de {res['total']} ações com valor informado", 10, False, CINZA)]],
          ancora=MSO_ANCHOR.MIDDLE)
    # tabela por órgão (até 9 linhas aqui; o resto segue em slides próprios)
    orgaos = res["orgaos"]

    def tabela_orgaos(sl, y, lst):
        ativos = res["ativos"]
        na = len(ativos)
        cols = ["Órgão / Ministério"] + ativos + ["Total", "Investimento"]
        larg = [cm(32.27 - 2.2 * na - 6.3)] + [cm(2.2)] * na + [cm(1.9), cm(4.4)]
        tb = sl.shapes.add_table(len(lst) + 1, len(cols), x0, y, sum(larg, Emu(0)), cm(0.75) * (len(lst) + 1)).table
        for j, wj in enumerate(larg):
            tb.columns[j].width = wj
        for j, ctxt in enumerate(cols):
            _cel(tb.cell(0, j), ctxt, 10, True, "FFFFFF", NAVY if j not in range(1, na + 1) else ALERTA_COR[ativos[j - 1]],
                 PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
        for i, (nome, o) in enumerate(lst, 1):
            fundo = "FFFFFF" if i % 2 else "F7F8FA"
            _cel(tb.cell(i, 0), nome, 10, True, NAVY, fundo)
            for j, a in enumerate(ativos, 1):
                _cel(tb.cell(i, j), str(o[a]) if o[a] else "–", 11, bool(o[a]),
                     ALERTA_COR[a] if o[a] else "8A93A3", fundo, PP_ALIGN.CENTER)
            _cel(tb.cell(i, na + 1), str(o["total"]), 11, True, NAVY, fundo, PP_ALIGN.CENTER)
            _cel(tb.cell(i, na + 2), moeda(o["inv"], True) if o["n_inv"] else "–", 10, True, NAVY, fundo, PP_ALIGN.RIGHT)

    def _cel(cel, txt, pt, neg, cor, fundo, alin=PP_ALIGN.LEFT):
        cel.fill.solid()
        cel.fill.fore_color.rgb = rgb(fundo)
        cel.margin_left = cel.margin_right = cm(0.15)
        cel.margin_top = cel.margin_bottom = cm(0.05)
        cel.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cel.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = alin
        r = p.add_run()
        r.text = txt
        r.font.size = Pt(pt)
        r.font.bold = neg
        r.font.name = fonte
        r.font.color.rgb = rgb(cor)

    yt = yi + cm(1.7)
    texto(sl, x0, yt, cm(20), cm(0.7), [[("RESUMO POR ÓRGÃO / MINISTÉRIO", 11, True, CINZA)]])
    POR_SLIDE_ORG = 7
    tabela_orgaos(sl, yt + cm(0.7), orgaos[:POR_SLIDE_ORG])
    resto = orgaos[POR_SLIDE_ORG:]
    while resto:
        sl = prs.slides.add_slide(vazio)
        cabecalho(sl, "Resumo por órgão (continuação)")
        tabela_orgaos(sl, cm(2.6), resto[:13])
        resto = resto[13:]

    # --- slides das ações: fluxo contínuo por alerta (o selo do alerta abre
    # cada grupo e se repete, "continuação", quando o grupo vira de slide) ---
    # Desde 28/12/2026 (pedido do usuário): fonte maior, observação completa e
    # nenhum texto cortado. A altura de cada cartão acompanha o texto (estimada
    # pela largura média da letra); observação maior que o slide continua no
    # slide seguinte, num cartão marcado "continuação".
    import textwrap

    PT_TRILHA, PT_DESC, PT_META, PT_OBS = 10, 13, 10, 10.5
    LARG_ESQ_CM, LARG_DIR_CM = 23.2, 7.8   # área útil de texto dos dois lados

    def quebrar(txt, pt, larg_cm):
        """[(nº do parágrafo, linha)] do texto quebrado na largura."""
        por_linha = max(20, int(larg_cm / 2.54 * 72 / (pt * 0.53)))
        out = []
        for i, par in enumerate(str(txt or "").replace("\r\n", "\n").split("\n")):
            out += [(i, l) for l in (textwrap.wrap(par, por_linha) or [""])]
        return out

    def alt_linhas(n, pt):
        return cm(n * pt * 1.22 / 72 * 2.54)

    def paragrafos(lin, pt, neg, cor, prefixo=None):
        """Junta as linhas quebradas de volta nos parágrafos originais."""
        pars, atual, ultimo = [], None, None
        for i, l in lin:
            if i != ultimo:
                atual = []
                pars.append(atual)
                ultimo = i
            atual.append(l)
        res = [[(" ".join(p), pt, neg, cor)] for p in pars]
        if prefixo and res:
            res[0].insert(0, (prefixo, pt, True, cor))
        return res

    Y_INI, Y_FIM = cm(2.4), H - cm(1.0)
    ALT_CAB, ALT_MIN = cm(1.05), cm(2.15)
    PAD = cm(0.5)   # margens de cima/baixo do cartão + espaço entre cartões
    estado = {"sl": None, "y": Y_FIM}

    def novo_slide():
        estado["sl"] = prs.slides.add_slide(vazio)
        cabecalho(estado["sl"], "Ações por alerta de prazo")
        estado["y"] = Y_INI

    def selo_grupo(a, n, cont):
        sl, y, cor = estado["sl"], estado["y"], ALERTA_COR[a]
        selo = caixa(sl, x0, y, cm(4.2), cm(0.75), cor, forma=MSO_SHAPE.ROUNDED_RECTANGLE)
        tf = selo.text_frame
        tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = a.upper()
        r.font.size, r.font.bold, r.font.name = Pt(13), True, fonte
        r.font.color.rgb = rgb("FFFFFF")
        texto(sl, x0 + cm(4.4), y, cm(26), cm(0.75),
              [[(f"{n} {'ação' if n == 1 else 'ações'}", 13, True, NAVY),
                (f"  ·  {ALERTA_DESC[a]}" + ("  ·  continuação" if cont else ""), 11, False, CINZA)]],
              ancora=MSO_ANCHOR.MIDDLE)
        estado["y"] += ALT_CAB

    def cartao(cor, esq, dir_, alt):
        sl, y = estado["sl"], estado["y"]
        caixa(sl, x0, y, W - 2 * x0, alt - cm(0.2), "FFFFFF", linha="D8DCE3")
        caixa(sl, x0, y, cm(0.18), alt - cm(0.2), cor)
        texto(sl, x0 + cm(0.4), y + cm(0.05), cm(LARG_ESQ_CM + 0.2), alt - cm(0.3), esq)
        if dir_:
            texto(sl, W - x0 - cm(8.2), y + cm(0.05), cm(LARG_DIR_CM + 0.2), alt - cm(0.3), dir_,
                  alin=PP_ALIGN.RIGHT)
        estado["y"] += alt

    for a, lst in grupos(linhas):
        cor = ALERTA_COR[a]
        for k, x in enumerate(lst):
            trilha = " · ".join(v for v in (x["ministerio"], x["eixo"], x["projeto"]) if v)
            meta = f"Status: {x['status'] or '—'}   ·   Responsável: {x['responsavel']}"
            l_tri = quebrar(trilha, PT_TRILHA, LARG_ESQ_CM) if trilha else []
            l_desc = quebrar(x["descricao"] or "(sem descrição)", PT_DESC, LARG_ESQ_CM)
            l_meta = quebrar(meta, PT_META, LARG_ESQ_CM)
            l_obs = quebrar(x["observacoes"], PT_OBS, LARG_ESQ_CM) if x["observacoes"] else []
            topo = (paragrafos(l_tri, PT_TRILHA, False, CINZA) + paragrafos(l_desc, PT_DESC, True, NAVY)
                    + paragrafos(l_meta, PT_META, False, CINZA))
            alt_topo = (alt_linhas(len(l_tri), PT_TRILHA) + alt_linhas(len(l_desc), PT_DESC)
                        + alt_linhas(len(l_meta), PT_META))

            dir_ = [[(x["situacao"], 15, True, cor)],
                    [("Prazo: ", 10, False, CINZA), (x["data_txt"], 11, True, NAVY)]]
            alt_dir = alt_linhas(1, 15) + alt_linhas(1, 11)
            if x["prazo_informado"]:
                l_pi = quebrar(f"({x['prazo_informado']})", 9.5, LARG_DIR_CM)
                dir_ += paragrafos(l_pi, 9.5, False, CINZA)
                alt_dir += alt_linhas(len(l_pi), 9.5)
            if x["investimento"] is not None:
                dir_.append([(moeda(x["investimento"]), 12, True, VERMELHO)])
                alt_dir += alt_linhas(1, 12)

            # cabe o cartão inteiro (ou ao menos o topo + 3 linhas da obs) aqui?
            primeiro, resto = True, l_obs
            selo_feito = k > 0          # o selo abre o grupo (1ª ação) e cada slide novo
            while primeiro or resto:
                if estado["sl"] is None:
                    novo_slide()
                    selo_grupo(a, len(lst), k > 0 or not primeiro)
                    selo_feito = True
                fresco = estado["y"] <= Y_INI + ALT_CAB   # nada no slide além do selo
                cab = 0 if selo_feito else ALT_CAB
                base = alt_topo if primeiro else alt_linhas(len(l_desc), PT_DESC)
                livre = Y_FIM - estado["y"] - cab - base - PAD
                cabe_obs = max(0, int(livre / alt_linhas(1, PT_OBS)))
                nao_cabe = cabe_obs < min(len(resto), 3) or \
                    (primeiro and estado["y"] + cab + max(alt_dir, base) + PAD > Y_FIM)
                if nao_cabe and not fresco:
                    novo_slide()
                    selo_grupo(a, len(lst), k > 0 or not primeiro)
                    selo_feito = True
                    continue
                if not selo_feito:
                    selo_grupo(a, len(lst), False)
                    selo_feito = True
                if fresco:
                    cabe_obs = max(cabe_obs, 3)   # slide novo: sempre avança, sem laço infinito
                pedaco, resto = resto[:cabe_obs], resto[cabe_obs:]
                obs_pars = paragrafos(pedaco, PT_OBS, False, "4A5568",
                                      prefixo="Obs.: " if primeiro else "Obs. (continuação): ")
                if primeiro:
                    alt = max(ALT_MIN, max(alt_topo + alt_linhas(len(pedaco), PT_OBS), alt_dir) + PAD)
                    cartao(cor, topo + obs_pars, dir_, alt)
                else:
                    alt = base + alt_linhas(len(pedaco), PT_OBS) + PAD
                    cartao(cor, paragrafos(l_desc, PT_DESC, True, NAVY) + obs_pars, None, alt)
                primeiro = False
    if not linhas:
        texto(sl, x0, cm(8), cm(20), cm(1), [[("Nenhuma ação no recorte.", 14, False, CINZA)]])

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ------------------------------------------------- Apresentação CGAPE (HTML) ----
# Página CONTROLE DE PRAZOS da Apresentação CGAPE (15/12/2026), no lugar do
# Organograma e do Fluxo de Trabalho. Mesmos dados do relatório HTML, no desenho
# dos slides. Os dados vão uma vez no documento e o JS desenha a página: assim o
# alerta é sempre o do dia em que o arquivo é aberto, como no relatório.
def partes_apresentacao(itens, recorte="", atualizado_em=""):
    linhas = preparar(itens)
    dados = {
        "alertas": ALERTAS, "cor": ALERTA_COR, "desc": ALERTA_DESC,
        "itens": [{"id": x["id"], "d": x["descricao"], "p": x["projeto"], "m": x["ministerio"] or "Não informado",
                   "e": x["eixo"], "s": x["status"], "r": x["responsavel"], "o": x["observacoes"],
                   "z": x["data"].isoformat() if x["data"] else "", "c": int(x["alerta"] == "Concluído"),
                   "v": x["investimento"], "f": x["fonte"]} for x in linhas],
    }
    js = json.dumps(dados, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return {"html": '<div id="pz-corpo" class="pz"></div>', "css": _CSS_APRESENTACAO,
            "js": f'<script type="application/json" id="pz-dados">{js}</script>\n<script>{_JS_APRESENTACAO}</script>',
            "recorte": str(recorte or "").strip(), "atualizado": str(atualizado_em or "").strip()}


_CSS_APRESENTACAO = """
    .slide-prazos .cabecalho { border-bottom:5px solid #C62828; }
    .chip-prz-alerta { background:#C62828; color:#fff; border-color:#C62828; }
    .chip-prz-orgao { background:transparent; color:#fff; border-color:#fff; }
    #seletor-prz-alerta, #seletor-prz-orgao { display:flex; flex-direction:column; gap:2px; }
    #seletor-prz-alerta button, #seletor-prz-orgao button { background:transparent; color:#C9D6EA; border:none; border-radius:7px;
      padding:9px 12px; font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; letter-spacing:.3px; cursor:pointer; text-align:left; }
    #seletor-prz-alerta button:hover, #seletor-prz-orgao button:hover { background:rgba(255,255,255,.12); color:#fff; }
    #seletor-prz-alerta button.ativo, #seletor-prz-orgao button.ativo { background:#C62828; color:#fff; }
    .pz h2 { margin:26px 0 12px; font-size:17px; font-weight:800; letter-spacing:.3px; color:#5B6576; }
    .pz-kpis { display:grid; grid-template-columns:repeat(auto-fit, minmax(128px, 1fr)); gap:14px; }
    .pz-kpi { font:inherit; text-align:left; background:#fff; border:1px solid #D8DCE3; border-left:6px solid var(--c); border-radius:10px;
      padding:12px 14px; color:#5B6576; min-width:0;
      display:flex; flex-direction:column; justify-content:flex-start; align-items:flex-start; }
    button.pz-kpi { cursor:pointer; }
    button.pz-kpi:hover { border-color:var(--c); box-shadow:0 4px 14px rgba(11,31,63,.15); }
    .pz-kpi.ativo { background:#F2F4F7; box-shadow:inset 0 0 0 2px var(--c); }
    .pz button:focus-visible, .pz tr:focus-visible { outline:2px solid #0B5CAD; outline-offset:2px; }
    .pz-kpi span { display:block; font-size:12px; font-weight:800; letter-spacing:.3px; }
    .pz-kpi b { display:block; font-size:34px; line-height:1.15; font-weight:900; color:var(--t); white-space:nowrap; }
    .pz-kpi small { display:block; font-size:12px; }
    .pz-kpi.inv b { font-size:24px; line-height:1.65; }
    .pz-rolagem { overflow-x:auto; }
    .pz-tab { width:100%; min-width:640px; border-collapse:collapse; font-size:14px; }
    .pz-tab th { background:#0B1F3F; color:#fff; font-size:12.5px; padding:9px 10px; border-bottom:4px solid var(--c, #C62828); }
    .pz-tab td { padding:8px 10px; text-align:center; border-bottom:1px solid #D8DCE3; color:#0B1F3F; }
    .pz-tab th:first-child, .pz-tab td:first-child { text-align:left; font-weight:700; }
    .pz-tab td.n { font-weight:800; color:var(--t); } .pz-tab td.z { color:#8A93A3; font-weight:400; }
    .pz-tab td:last-child, .pz-tab th:last-child { text-align:right; white-space:nowrap; }
    .pz-tab tbody tr { cursor:pointer; } .pz-tab tbody tr:hover, .pz-tab tr.ativo { background:#F2F4F7; }
    .pz-grupo { margin-top:22px; }
    .pz-grupo h3 { display:flex; flex-wrap:wrap; align-items:center; gap:6px 10px; margin:0 0 12px; font-size:16px; color:#0B1F3F; }
    .pz-selo { background:var(--t); color:#fff; border-radius:12px; padding:4px 12px; font-size:13px; font-weight:800; text-transform:uppercase; }
    .pz-grupo h3 small { font-size:13px; font-weight:400; color:#5B6576; }
    .pz-lista { display:grid; grid-template-columns:repeat(auto-fill, minmax(min(430px, 100%), 1fr)); gap:14px; }
    .pz-acao { background:#fff; border:1px solid #D8DCE3; border-left:6px solid var(--c); border-radius:10px; padding:14px 16px;
      display:flex; flex-direction:column; min-width:0; scroll-margin-top:150px; }
    .pz-acao.achada { box-shadow:0 0 0 3px #0B5CAD; }
    .pz-trilha { font-size:12px; font-weight:700; color:#5B6576; text-transform:uppercase; letter-spacing:.2px; }
    .pz-acao h4 { margin:3px 0 6px; font-size:16px; line-height:1.3; color:#0B1F3F; overflow-wrap:anywhere; }
    .pz-meta { font-size:13px; color:#5B6576; display:flex; flex-wrap:wrap; gap:2px 16px; } .pz-meta b { color:#0B1F3F; }
    .pz-obs { margin-top:8px; font-size:13px; line-height:1.45; color:#3B4658; white-space:pre-line; overflow-wrap:anywhere; }
    .pz-obs a { color:#0B5CAD; }
    .pz-pe { margin-top:auto; padding-top:10px; display:flex; flex-wrap:wrap; align-items:baseline; gap:4px 18px; font-size:13px; color:#5B6576; }
    .pz-pe .sit { font-size:17px; font-weight:900; color:var(--t); } .pz-pe b { color:#0B1F3F; }
    .pz-vazio { color:#5B6576; padding:30px 0; text-align:center; }
    /* card com o básico; o clique abre a ficha com tudo (#pz-ficha-fundo) — pedido do usuário em 18/12/2026 */
    .pz-acao { cursor:pointer; transition:box-shadow .15s, transform .15s; }
    .pz-acao:hover { box-shadow:0 6px 18px rgba(11,31,63,.16); transform:translateY(-1px); }
    .pz-acao:focus-visible { outline:2px solid #0B5CAD; outline-offset:2px; }
    .pz-acao .pz-trilha { white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
    .pz-acao h4 { display:-webkit-box; -webkit-line-clamp:3; -webkit-box-orient:vertical; overflow:hidden; }
    .pz-det { display:none; }
    .pz-pe .pz-mais { margin-left:auto; font-size:12.5px; font-weight:700; color:#0B5CAD; white-space:nowrap; }
    #pz-ficha-fundo { display:none; position:fixed; inset:0; z-index:1250; background:rgba(11,31,63,.55); align-items:center;
      justify-content:center; padding:24px; font-family:'Roboto','Segoe UI',Arial,sans-serif; }
    #pz-ficha-fundo.aberta { display:flex; }
    .pz-ficha { background:#fff; border-radius:12px; border-top:6px solid var(--c); width:min(780px, 100%); max-height:100%;
      display:flex; flex-direction:column; box-shadow:0 20px 60px rgba(0,0,0,.35); overflow:hidden; color:#0B1F3F; }
    .pz-ficha-topo { display:flex; align-items:center; gap:10px; padding:10px 12px 10px 22px; background:#F7F8FA; border-bottom:1px solid #D8DCE3; }
    .pz-ficha-topo .tit { flex:1; min-width:0; font-size:12.5px; font-weight:800; letter-spacing:.3px; color:#5B6576; }
    .pz-ficha-fechar { flex:none; width:40px; height:40px; border:0; border-radius:8px; background:none; cursor:pointer;
      font-size:28px; line-height:1; color:#5B6576; }
    .pz-ficha-fechar:hover { background:#E9ECF2; color:#0B1F3F; }
    .pz-ficha-fechar:focus-visible { outline:2px solid #0B5CAD; outline-offset:1px; }
    .pz-ficha-corpo { padding:16px 22px 22px; overflow-y:auto; overscroll-behavior:contain; }
    .pz-ficha-sit { font-size:16px; font-weight:800; color:var(--t); line-height:1.2; }
    .pz-ficha-sit b { font-size:36px; font-weight:900; margin-right:2px; font-variant-numeric:tabular-nums; }
    .pz-ficha .pz-trilha { margin-top:12px; }
    .pz-ficha h3 { margin:4px 0 18px; font-size:20px; line-height:1.3; overflow-wrap:anywhere; }
    .pz-ficha-campos { display:grid; grid-template-columns:repeat(2, minmax(0, 1fr)); gap:14px 26px; }
    .pz-campo b { display:block; margin-bottom:2px; font-size:11.5px; font-weight:800; letter-spacing:.4px; text-transform:uppercase; color:#5B6576; }
    .pz-campo span { font-size:14.5px; line-height:1.45; overflow-wrap:anywhere; }
    .pz-campo.largo { grid-column:1 / -1; border-top:1px dashed #D8DCE3; padding-top:12px; }
    .pz-campo.largo span { white-space:pre-line; color:#3B4658; }
    .pz-campo a { color:#0B5CAD; }
    .pz-campo .inv { font-weight:900; color:#0B5CAD; }
    .pz-campo .nd { color:#8A93A3; }
    @media screen and (max-width:600px) { #pz-ficha-fundo { padding:10px; }
      .pz-ficha-corpo { padding:14px 16px 18px; } .pz-ficha-campos { grid-template-columns:1fr; gap:12px; } .pz-ficha h3 { font-size:18px; } }
    @media screen and (max-width:768px) { .pz-kpis { grid-template-columns:repeat(3, minmax(0, 1fr)); gap:8px; }
      .pz-kpi { padding:9px 10px; border-left-width:4px; } .pz-kpi span { font-size:10.5px; } .pz-kpi b { font-size:25px; }
      .pz-kpi small { display:none; } .pz-kpi.total, .pz-kpi.inv { grid-column:1 / -1; } .pz-kpi.inv b { font-size:22px; line-height:1.3; } }
    @media screen and (orientation:landscape) and (max-height:540px) { .pz-kpis { grid-template-columns:repeat(auto-fit, minmax(88px, 1fr)); gap:8px; }
      .pz-kpi { padding:7px 9px; border-left-width:4px; } .pz-kpi span { font-size:10.5px; } .pz-kpi b { font-size:24px; } .pz-kpi small { display:none; }
      .pz-kpi.inv b { font-size:17px; line-height:1.6; } .pz h2 { margin:16px 0 8px; } }
    @media print { #pz-ficha-fundo, .pz-pe .pz-mais { display:none !important; } .pz-det { display:block; }
      .pz-acao .pz-trilha { white-space:normal; } .pz-acao h4 { display:block; overflow:visible; }
      .pz-kpi, .pz-acao, .pz-tab tr { break-inside:avoid; } .pz-grupo h3 { break-after:avoid; } .pz-rolagem { overflow:visible; }
      .pz-kpi, .pz-selo, .pz-tab th { -webkit-print-color-adjust:exact; print-color-adjust:exact; } }
"""

_JS_APRESENTACAO = r"""
(function () {
  var el = document.getElementById('pz-dados'), raiz = document.getElementById('pz-corpo');
  if (!el || !raiz) return;
  var D = JSON.parse(el.textContent), sel = {a: '', o: ''};
  // amarelo e cinza escurecidos quando viram texto (contraste)
  var TEXTO = {'Atenção': '8A6500', 'Sem data': '5B6576'};
  function esc(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
  function links(t) {
    return esc(t).replace(/\b(?:https?:\/\/|www\.)(?:(?!&quot;|&#39;|&lt;|&gt;)[^\s])+/gi, function (u) {
      var fim = (u.match(/[.,;:!?)\]]+$/) || [''])[0], end = u.slice(0, u.length - fim.length);
      return '<a href="' + (/^www/i.test(end) ? 'https://' : '') + end + '" target="_blank" rel="noopener noreferrer">' + end + '</a>' + fim;
    });
  }
  function cores(a) { return '--c:#' + D.cor[a] + ';--t:#' + (TEXTO[a] || D.cor[a]); }
  function moeda(v) {
    function f(x) { return x.toFixed(1).replace('.', ','); }
    return v >= 1e9 ? 'R$ ' + f(v / 1e9) + ' BI' : v >= 1e6 ? 'R$ ' + f(v / 1e6) + ' MI' : v >= 1e3 ? 'R$ ' + f(v / 1e3) + ' MIL'
      : 'R$ ' + v.toFixed(2).replace('.', ',');
  }
  function plural(n) { return n + (n === 1 ? ' ação' : ' ações'); }
  function soma(l) {
    var c = l.filter(function (i) { return i.v != null; });
    return {n: c.length, txt: c.length ? moeda(c.reduce(function (s, i) { return s + i.v; }, 0)) : ''};
  }

  // alerta pela data de HOJE (o arquivo pode ser aberto dias depois)
  var agora = new Date(), hoje = Date.UTC(agora.getFullYear(), agora.getMonth(), agora.getDate());
  D.itens.forEach(function (i) {
    var q = i.z ? i.z.split('-') : null;
    i.dias = q ? Math.round((Date.UTC(+q[0], +q[1] - 1, +q[2]) - hoje) / 864e5) : null;
    i.data = q ? q[2] + '/' + q[1] + '/' + q[0] : 'a definir';
    if (i.c) { i.a = 'Concluído'; i.sit = 'concluído'; }
    else if (i.dias === null) { i.a = 'Sem data'; i.sit = 'sem prazo definido'; }
    else {
      i.a = i.dias < 0 ? 'Vencido' : i.dias <= 7 ? 'Crítico' : i.dias <= 30 ? 'Atenção' : 'OK';
      i.sit = i.dias < 0 ? (-i.dias) + (i.dias === -1 ? ' dia' : ' dias') + ' de atraso'
        : i.dias === 0 ? 'vence hoje' : (i.dias === 1 ? 'falta 1 dia' : 'faltam ' + i.dias + ' dias');
    }
  });
  D.itens.sort(function (x, y) {
    return D.alertas.indexOf(x.a) - D.alertas.indexOf(y.a) || (x.z || '9999').localeCompare(y.z || '9999') || x.d.localeCompare(y.d, 'pt-BR');
  });
  var orgaos = {};
  D.itens.forEach(function (i) { (orgaos[i.m] = orgaos[i.m] || []).push(i); });
  var nomes = Object.keys(orgaos).sort(function (x, y) { return orgaos[y].length - orgaos[x].length || x.localeCompare(y, 'pt-BR'); });
  var existentes = D.alertas.filter(function (a) { return D.itens.some(function (i) { return i.a === a; }); });

  function passa(i) { return (!sel.a || i.a === sel.a) && (!sel.o || i.m === sel.o); }
  function doAlerta(l, a) { return l.filter(function (i) { return i.a === a; }); }

  // card com o básico (como o Quadro de alertas do dash); status, responsável
  // e observações ficam na ficha aberta pelo clique — .pz-det só sai na impressão
  function acao(i) {
    var trilha = [i.m, i.e, i.p].filter(Boolean).join(' · ');
    return '<article class="pz-acao" tabindex="0" role="button" aria-haspopup="dialog" title="Clique para ver todas as informações" data-pz-id="'
      + esc(i.id) + '" style="' + cores(i.a) + '"><div class="pz-trilha" title="' + esc(trilha) + '">' + esc(trilha) + '</div>'
      + '<h4>' + esc(i.d) + '</h4><div class="pz-det"><div class="pz-meta"><span><b>Status:</b> ' + esc(i.s || '—') + '</span><span><b>Responsável:</b> ' + esc(i.r) + '</span></div>'
      + (i.o ? '<div class="pz-obs"><b>Observações:</b> ' + links(i.o) + '</div>' : '') + '</div>'
      + '<div class="pz-pe"><span class="sit">' + esc(i.sit) + '</span><span>Prazo: <b>' + esc(i.data) + '</b></span>'
      + (i.v != null ? '<span>Investimento: <b>' + moeda(i.v) + '</b></span>' : '') + '<span class="pz-mais" aria-hidden="true">ver tudo ›</span></div></article>';
  }

  // ---- ficha da ação (janela) ----
  var porId = {};
  D.itens.forEach(function (i) { porId[String(i.id)] = i; });
  var fundo = document.createElement('div');
  fundo.id = 'pz-ficha-fundo';
  fundo.innerHTML = '<div class="pz-ficha" role="dialog" aria-modal="true" aria-labelledby="pz-ficha-titulo"><div class="pz-ficha-topo">'
    + '<span class="pz-selo"></span><span class="tit"></span>'
    + '<button type="button" class="pz-ficha-fechar" title="Fechar (Esc)" aria-label="Fechar">&times;</button></div>'
    + '<div class="pz-ficha-corpo"></div></div>';
  document.body.appendChild(fundo);
  var janela = fundo.querySelector('.pz-ficha'), corpoFicha = fundo.querySelector('.pz-ficha-corpo'), voltarPara = null;
  function moedaCheia(v) { return 'R$ ' + v.toLocaleString('pt-BR', {minimumFractionDigits: 2, maximumFractionDigits: 2}); }
  function campo(rot, val, largo) {
    return '<div class="pz-campo' + (largo ? ' largo' : '') + '"><b>' + rot + '</b><span>' + val + '</span></div>';
  }
  function nd(t) { return '<i class="nd">' + t + '</i>'; }
  function abrirFicha(id) {
    var i = porId[String(id)];
    if (!i) return;
    voltarPara = document.activeElement;
    janela.setAttribute('style', cores(i.a));
    fundo.querySelector('.pz-selo').textContent = i.a;
    fundo.querySelector('.tit').textContent = 'CONTROLE DE PRAZOS' + (i.id ? ' · AÇÃO #' + i.id : '');
    corpoFicha.innerHTML = '<div class="pz-ficha-sit">' + esc(i.sit).replace(/^(\D*?)(\d+)/, '$1<b>$2</b> ') + '</div>'
      + '<div class="pz-trilha">' + esc([i.m, i.e, i.p].filter(Boolean).join(' · ')) + '</div>'
      + '<h3 id="pz-ficha-titulo">' + esc(i.d) + '</h3><div class="pz-ficha-campos">'
      + campo('Órgão / Ministério', esc(i.m))
      + campo('Eixo', i.e ? esc(i.e) : nd('não informado'))
      + campo('Projeto', i.p ? esc(i.p) : nd('não informado'))
      + campo('Status', i.s ? esc(i.s) : nd('não informado'))
      + campo('Responsável', esc(i.r))
      + campo('Prazo', i.z ? esc(i.data) : nd('a definir'))
      + campo('Investimento', i.v != null ? '<span class="inv">' + moedaCheia(i.v) + '</span>' : nd('não informado'))
      + campo('ID', esc(i.id || '—'))
      + campo('Observações', i.o ? links(i.o) : nd('nenhuma'), true)
      + (i.f ? campo('Fonte', links(i.f), true) : '')
      + '</div>';
    corpoFicha.scrollTop = 0;
    fundo.classList.add('aberta');
    fundo.querySelector('.pz-ficha-fechar').focus();
  }
  function fecharFicha() {
    if (!fundo.classList.contains('aberta')) return;
    fundo.classList.remove('aberta');
    if (voltarPara && voltarPara.focus) voltarPara.focus();
  }
  fundo.addEventListener('click', function (ev) {
    if (ev.target === fundo || ev.target.closest('.pz-ficha-fechar')) fecharFicha();
  });
  document.addEventListener('keydown', function (ev) {
    if (!fundo.classList.contains('aberta')) return;
    // com a janela aberta as teclas não chegam à apresentação (setas não trocam de slide)
    ev.stopPropagation();
    if (ev.key === 'Escape') { ev.preventDefault(); fecharFicha(); }
    else if (ev.key === 'Tab') {
      // o foco fica dentro da janela enquanto ela está aberta
      var f = [].slice.call(janela.querySelectorAll('button, a[href]'));
      var pri = f[0], ult = f[f.length - 1];
      if (ev.shiftKey && document.activeElement === pri) { ev.preventDefault(); ult.focus(); }
      else if (!ev.shiftKey && document.activeElement === ult) { ev.preventDefault(); pri.focus(); }
    }
  }, true);
  function desenhar() {
    var doOrgao = D.itens.filter(function (i) { return !sel.o || i.m === sel.o; }), vis = D.itens.filter(passa), inv = soma(vis);
    raiz.innerHTML = '<div class="pz-kpis"><div class="pz-kpi total" style="--c:#0B1F3F;--t:#0B1F3F"><span>AÇÕES</span><b>' + vis.length + '</b>'
      + '<small>no recorte</small></div>'
      + existentes.map(function (a) {
          return '<button type="button" class="pz-kpi' + (sel.a === a ? ' ativo' : '') + '" data-pz-a="' + esc(a) + '" aria-pressed="' + (sel.a === a) + '" style="'
            + cores(a) + '" title="Mostrar só estas ações"><span>' + esc(a.toUpperCase()) + '</span><b>' + doAlerta(doOrgao, a).length + '</b><small>' + esc(D.desc[a]) + '</small></button>';
        }).join('')
      + '<div class="pz-kpi inv" style="--c:#0B5CAD;--t:#0B5CAD"><span>INVESTIMENTO</span><b>' + (inv.txt || '—') + '</b><small>'
      + (inv.n ? inv.n + ' de ' + plural(vis.length) + ' com valor' : 'não informado') + '</small></div></div>'
      + (nomes.length ? '<h2>RESUMO POR ÓRGÃO / MINISTÉRIO</h2><div class="pz-rolagem"><table class="pz-tab"><thead><tr><th>Órgão / Ministério</th>'
      + existentes.map(function (a) { return '<th style="--c:#' + D.cor[a] + '">' + esc(a) + '</th>'; }).join('') + '<th>Total</th><th>Investimento</th></tr></thead><tbody>'
      + nomes.map(function (o) {
          return '<tr tabindex="0" data-pz-o="' + esc(o) + '"' + (sel.o === o ? ' class="ativo"' : '') + ' title="Mostrar só este órgão"><td>' + esc(o) + '</td>'
            + existentes.map(function (a) { var n = doAlerta(orgaos[o], a).length; return '<td class="n' + (n ? '' : ' z') + '" style="' + cores(a) + '">' + (n || '–') + '</td>'; }).join('')
            + '<td><b>' + orgaos[o].length + '</b></td><td>' + (soma(orgaos[o]).txt || '–') + '</td></tr>';
        }).join('') + '</tbody></table></div><h2>AÇÕES POR ALERTA DE PRAZO</h2>' : '')
      + D.alertas.map(function (a) {
          var l = doAlerta(vis, a);
          return l.length ? '<section class="pz-grupo" style="' + cores(a) + '"><h3><span class="pz-selo">' + esc(a) + '</span>' + plural(l.length)
            + ' <small>' + esc(D.desc[a]) + '</small></h3><div class="pz-lista">' + l.map(acao).join('') + '</div></section>' : '';
        }).join('')
      + (vis.length ? '' : '<p class="pz-vazio">Nenhuma ação neste recorte.</p>');
    grupo('seletor-prz-alerta', 'a', 'Todos os alertas', existentes);
    grupo('seletor-prz-orgao', 'o', 'Todos os órgãos', nomes);
    chip('.chip-prz-alerta', sel.a, 'Alerta'); chip('.chip-prz-orgao', sel.o, 'Órgão');
  }
  function grupo(id, k, todos, lista) {
    var g = document.getElementById(id);
    if (!g) return;
    g.innerHTML = [''].concat(lista).map(function (v) {
      return '<button type="button" data-pz-' + k + '="' + esc(v) + '"' + (sel[k] === v ? ' class="ativo"' : '') + '>' + esc(v || todos) + '</button>';
    }).join('');
    var atual = g.parentNode.querySelector('.sel-atual');
    if (atual) atual.textContent = sel[k] || todos;
  }
  function chip(s, txt, rot) {
    document.querySelectorAll(s).forEach(function (c) { c.textContent = txt; c.hidden = !txt; c.title = txt ? rot + ': ' + txt : ''; });
  }
  function escolher(k, v, alterna) { sel[k] = alterna && sel[k] === v ? '' : v; desenhar(); }

  raiz.addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-pz-a]'), t = ev.target.closest('[data-pz-o]'), c = ev.target.closest('.pz-acao');
    if (b) { escolher('a', b.dataset.pzA, true); }
    else if (t) { escolher('o', t.dataset.pzO, true); }
    else if (c && !ev.target.closest('a')) { abrirFicha(c.dataset.pzId); }
  });
  raiz.addEventListener('keydown', function (ev) {
    var c = ev.target.closest('.pz-acao');
    if (c && ev.target === c && (ev.key === 'Enter' || ev.key === ' ')) { ev.preventDefault(); abrirFicha(c.dataset.pzId); return; }
    var t = ev.target.closest('tr[data-pz-o]');
    if (!t || (ev.key !== 'Enter' && ev.key !== ' ')) return;
    ev.preventDefault();
    var o = t.dataset.pzO; escolher('o', o, true);
    raiz.querySelectorAll('tr[data-pz-o]').forEach(function (x) { if (x.dataset.pzO === o) x.focus(); });
  });
  // o clique redesenha os botões: parar aqui evita que o painel se feche
  // (o ouvinte do documento não acharia mais o botão dentro dele)
  ['seletor-prz-alerta', 'seletor-prz-orgao'].forEach(function (id) {
    var g = document.getElementById(id);
    if (g) g.addEventListener('click', function (ev) {
      var b = ev.target.closest('button');
      if (!b) return;
      ev.stopPropagation();
      if (b.dataset.pzA !== undefined) escolher('a', b.dataset.pzA); else escolher('o', b.dataset.pzO);
    });
  });
  desenhar();

  // usado pela busca geral (interface_mobile.py)
  window.PRZ_APRESENTACAO = {
    itens: D.itens, passa: passa,
    rotulo: function () { return [sel.a, sel.o].filter(Boolean).join(' · '); },
    // abre só a ficha, por cima da busca: a página de trás não muda e, ao
    // fechar, volta-se aos cards da busca (como no PAC e no MONITORAMENTO)
    ficha: abrirFicha
  };
})();
"""

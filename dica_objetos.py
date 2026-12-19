"""Tooltip "por objeto" dos gráficos da Apresentação CGAPE em HTML.

Pedido do usuário em 19/12/2026: o mesmo detalhamento do tooltip dos
gráficos do dash (#tooltip-objetos em "CGAPE - BALANÇO PAC.py") nos
gráficos do PAC e do MONITORAMENTO do HTML — no topo o recorte (coluna,
fase...) com a quantidade de ações e o investimento; embaixo, um objeto por
linha, com quantidade e investimento.

Uso: o elemento do gráfico leva o atributo de atributo(...) (data-objs, com
os textos já prontos em JSON) e a página inclui CSS e JS uma vez. Um só
balão (#obj-dica), ligado por delegação no documento: serve também para o
conteúdo que o JS troca depois (recortes do MONITORAMENTO).
"""
from __future__ import annotations

import html
import json

MAX_OBJETOS = 12   # depois disso, uma linha "outros N objetos"


def mi_bi(valor) -> str:
    """'R$ 119,93 Mi' / 'R$ 1,61 Bi' — o formatarMiBi do dash."""
    v = float(valor or 0)
    if v >= 1e9:
        return "R$ " + f"{v / 1e9:.2f}".replace(".", ",") + " Bi"
    if v >= 1e6:
        return "R$ " + f"{v / 1e6:.2f}".replace(".", ",") + " Mi"
    return "R$ " + f"{v:,.0f}".replace(",", ".")


def lista(objetos, fmt=mi_bi):
    """[(objeto, qtd, valor)] -> [[objeto, qtd, 'R$ ...']], do maior pro
    menor investimento; o que passa de MAX_OBJETOS vira uma linha só."""
    objs = sorted(((str(o or "Não informado"), int(q), float(v or 0)) for o, q, v in objetos),
                  key=lambda x: (-x[2], -x[1], x[0]))
    saida = [[o, q, fmt(v)] for o, q, v in objs[:MAX_OBJETOS]]
    resto = objs[MAX_OBJETOS:]
    if resto:
        n = len(resto)
        saida.append([f"outros {n} objeto{'s' if n != 1 else ''}",
                      sum(q for _, q, _ in resto), fmt(sum(v for _, _, v in resto))])
    return saida


def atributo(titulo, qtd, valor, objetos, fmt=mi_bi, avanco=(None, 0)) -> str:
    """' data-objs="..."' para o elemento do gráfico ('' sem objetos).
    avanco: (média do avanço físico, ações com avanço) — ver avanco_medio."""
    if not objetos:
        return ""
    av, nav = avanco
    dados = [str(titulo), int(qtd), fmt(valor), lista(objetos, fmt), av, int(nav)]
    return ' data-objs="' + html.escape(json.dumps(dados, ensure_ascii=False, separators=(",", ":"))) + '"'


def objetos_do_df(df, col_objeto, col_valor):
    """[(objeto, qtd, valor)] de um recorte (DataFrame)."""
    if df is None or not len(df) or col_objeto not in df.columns:
        return []
    g = df.groupby(df[col_objeto].fillna("").astype(str).str.strip())[col_valor].agg(["size", "sum"])
    return [(o, int(r["size"]), float(r["sum"])) for o, r in g.iterrows()]


def avanco_medio(serie):
    """(média simples do avanço físico em %, quantas ações têm avanço) — a
    média nunca chega a 100 se alguma obra não chegou (conversoes)."""
    import pandas as pd
    import conversoes
    s = pd.to_numeric(serie, errors="coerce").dropna() if serie is not None else []
    if not len(s):
        return None, 0
    return conversoes.avanco_para_card(float(s.mean())), int(len(s))


# Velocímetro do avanço físico médio no topo do tooltip (pedido do usuário em
# 19/12/2026), no dash e no HTML. Estilo em linha, com cores que funcionam no
# fundo escuro do HTML e nos dois temas do dash. Texto do percentual com a
# regra dos cards (inteiro; uma casa entre 99 e 100; duas abaixo de 1).
JS_GAUGE = r"""
function objDicaAvanco(av, nav, n) {
  if (!n) return '';
  var linha = 'display:flex;align-items:center;gap:12px;margin:0 0 8px;padding:0 0 8px;border-bottom:1px solid rgba(127,127,127,.35)';
  if (av == null || !nav)
    return '<div style="' + linha + ';font-size:12.5px;opacity:.8">Avanço físico médio: não informado</div>';
  var v = Math.max(0, Math.min(100, +av));
  var txt = v >= 100 ? '100' : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace('.', ',')
    : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace('.', ',') : String(Math.round(v));
  var arco = 'M 11.74 56.39 A 32.06 32.06 0 1 1 64.26 56.39', comum = '" fill="none" stroke-width="9.88" stroke-linecap="round" pathLength="100"';
  var svg = '<svg width="60" height="60" viewBox="0 0 76 76" style="flex:none" aria-hidden="true">'
    + '<path d="' + arco + comum + ' stroke="rgba(127,127,127,.35)"></path>'
    + (v > 0.5 ? '<path d="' + arco + comum + ' stroke="#3FA34D" stroke-dasharray="' + v.toFixed(1) + ' 200"></path>' : '')
    + '<text x="38" y="44" text-anchor="middle" font-size="17" font-weight="900" fill="currentColor">' + txt + '%</text></svg>';
  var nota = nav < n ? nav + ' de ' + n + ' ações com avanço informado' : (n === 1 ? 'de 1 ação' : 'média das ' + n + ' ações');
  return '<div style="' + linha + '">' + svg + '<div style="line-height:1.3"><div style="font-weight:800;font-size:13px;'
    + 'text-transform:uppercase;letter-spacing:.3px">Avanço físico médio</div><div style="font-size:12px;opacity:.75">' + nota + '</div></div></div>';
}
"""


CSS = """
    #obj-dica { position:fixed; z-index:1300; display:none; pointer-events:none; width:max-content; min-width:260px;
      max-width:min(400px, calc(100vw - 16px)); max-height:calc(100vh - 16px); overflow:hidden; background:#0B1F3F; color:#fff; border:1px solid #3E6FA8; border-radius:10px;
      padding:12px 15px 10px; box-shadow:0 10px 28px rgba(0,0,0,.32); font:400 14px/1.4 'Roboto','Segoe UI',Arial,sans-serif; }
    #obj-dica.visivel { display:block; }
    #obj-dica .od-topo { display:flex; justify-content:space-between; align-items:baseline; gap:14px; padding-bottom:7px;
      margin-bottom:5px; border-bottom:1px solid rgba(255,255,255,.18); font-weight:800; color:#9FD3FF; text-transform:uppercase; }
    #obj-dica .od-linha { display:flex; justify-content:space-between; align-items:baseline; gap:14px; padding:2px 0; }
    #obj-dica .od-nome { min-width:0; color:#E8EEF7; }
    #obj-dica b { color:#fff; font-weight:700; }
    #obj-dica .od-valor { flex:none; white-space:nowrap; font-weight:700; color:#9FD3FF; }
    #obj-dica .od-outros .od-nome { font-style:italic; color:#AFC0D6; }
    @media print { #obj-dica { display:none !important; } }
"""

JS = r"""
(function () {
  if (window.__objDica) return;   // uma vez por página
  window.__objDica = true;
  var dica = null, alvo = null;
  function esc(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function balao() {
    if (!dica) { dica = document.createElement('div'); dica.id = 'obj-dica'; dica.setAttribute('role', 'tooltip'); document.body.appendChild(dica); }
    return dica;
  }
  __JS_GAUGE__
  // [titulo, qtd, valor, [[objeto, qtd, valor], ...], avanço médio, ações com avanço]
  window.objDicaHtml = function (d, semTopo) {
    var h = semTopo ? '' : '<div class="od-topo"><span>' + esc(d[0]) + ' <b>(' + d[1] + ')</b></span><span>' + esc(d[2]) + '</span></div>';
    if (d.length > 4) h += objDicaAvanco(d[4], d[5], d[1]);
    (d[3] || []).forEach(function (o, i) {
      var outros = /^outros \d+ objeto/.test(o[0]) && i === d[3].length - 1;
      h += '<div class="od-linha' + (outros ? ' od-outros' : '') + '"><span class="od-nome">' + esc(o[0]) + ' <b>(' + o[1] + ')</b></span>'
        + '<span class="od-valor">' + esc(o[2]) + '</span></div>';
    });
    return h;
  };
  function posicionar(el) {
    var r = el.getBoundingClientRect(), b = dica.getBoundingClientRect(), m = 8;
    var x = Math.min(Math.max(m, r.left + r.width / 2 - b.width / 2), innerWidth - b.width - m);
    var y = r.bottom + m;
    if (y + b.height > innerHeight - m && r.top - b.height - m > m) y = r.top - b.height - m;
    dica.style.left = Math.max(m, x) + 'px';
    dica.style.top = Math.max(m, Math.min(y, innerHeight - b.height - m)) + 'px';
  }
  function mostrar(el) {
    var d;
    try { d = JSON.parse(el.getAttribute('data-objs')); } catch (e) { return; }
    alvo = el;
    balao().innerHTML = window.objDicaHtml(d);
    dica.classList.add('visivel');
    posicionar(el);
  }
  function esconder() { alvo = null; if (dica) dica.classList.remove('visivel'); }
  function achar(ev) { return ev.target && ev.target.closest ? ev.target.closest('[data-objs]') : null; }
  document.addEventListener('mouseover', function (ev) { var el = achar(ev); if (el && el !== alvo) mostrar(el); else if (!el && alvo) esconder(); });
  document.addEventListener('mouseout', function (ev) {
    if (alvo && (!ev.relatedTarget || !alvo.contains(ev.relatedTarget))) esconder();
  });
  document.addEventListener('focusin', function (ev) { var el = achar(ev); if (el) mostrar(el); });
  document.addEventListener('focusout', esconder);
  // clique abre os cards; toque e rolagem não deixam o balão perdido na tela
  ['click', 'touchstart', 'scroll', 'keydown'].forEach(function (t) { document.addEventListener(t, esconder, {capture: true, passive: true}); });
  window.addEventListener('resize', esconder);
})();
""".replace("__JS_GAUGE__", JS_GAUGE)

# -*- coding: utf-8 -*-
"""Interface para celular (retrato e paisagem) do painel, dos dashes e dos HTMLs.

Pedido do usuário em 15/12/2026: dash, painel de filtros e HTML com interface
mobile nas duas orientações; em RETRATO a busca geral fica flutuando na parte
de baixo da tela, ao alcance do polegar.

O que tem aqui:
  - MEDIA_*          as três consultas de tela usadas no projeto inteiro;
  - CSS_PAINEL /
    JS_PAINEL        dash (PAC, MONITORAMENTO, PRAZOS) e painel de filtros.
                     Entram por último no <body> (montar_html_painel), depois
                     dos <style> de resumo_acoes / controle_prazos / doe_monitor;
  - CSS_APRESENTACAO Apresentação CGAPE em HTML (gerar_pptx_pac);
  - CSS_BUSCA_HTML /
    HTML_BUSCA_HTML /
    JS_BUSCA_HTML    busca geral da Apresentação em HTML (todas as telas).

Só muda o que está dentro das consultas de tela: no computador nada se altera,
e "screen" deixa a impressão/PDF como sempre foi.
"""

# Retrato: tela estreita em pé (ou janela estreita no computador).
# Paisagem: celular deitado (baixinho). Todo celular deitado tem largura >= 568px
# (mesmo iPhone SE: 667x375), enquanto em pé fica <= 540px. Exigir min-width:541px
# na paisagem e max-width:540px no retrato impede que a abertura do teclado virtual
# (que encolhe a altura para ~350px no Android) vire a página para paisagem e
# desfoque o campo de busca.
MEDIA_PAISAGEM = "screen and (orientation: landscape) and (max-height: 540px) and (min-width: 541px)"
MEDIA_RETRATO = ("screen and (max-width: 540px), "
                 "screen and (max-width: 768px) and (orientation: portrait), "
                 "screen and (max-width: 768px) and (min-height: 541px)")
MEDIA_MOBILE = ("screen and (max-width: 768px), "
                "screen and (orientation: landscape) and (max-height: 540px) and (min-width: 541px)")


def _midias(css):
    return (css.replace("@RETRATO", "@media " + MEDIA_RETRATO)
               .replace("@PAISAGEM", "@media " + MEDIA_PAISAGEM)
               .replace("@MOBILE", "@media " + MEDIA_MOBILE))


# Altura do teclado virtual na variável --teclado: o que é fixo embaixo sobe
# junto com ele (Android e iPhone desenham o teclado POR CIMA da página).
JS_TECLADO = r"""
(function () {
  var vv = window.visualViewport;
  if (!vv) return;
  function medir() {
    var falta = vv.scale > 1.05 ? 0 : window.innerHeight - vv.height - vv.offsetTop;
    document.documentElement.style.setProperty("--teclado", (falta > 60 ? Math.round(falta) : 0) + "px");
  }
  vv.addEventListener("resize", medir);
  vv.addEventListener("scroll", medir);
  medir();
})();
"""


# HTML aberto no celular por um visualizador que IGNORA a <meta name="viewport">
# (relato do usuário em 02/01/2027: a Apresentação aberta pelo visualizador do
# app no celular aparecia como no computador — slide 16:9 pequeno, cards em 3
# colunas). Esses visualizadores desenham a página com ~980px e encolhem. Se a
# tela do aparelho é estreita (screen.width <= 900) e a janela bem mais larga
# que ela, o HTML:
#   - aplica zoom = janela / tela, para o conteúdo ter a largura do aparelho;
#   - reavalia as @media de largura/altura com a medida do aparelho (o CSS
#     do celular passa a valer) e faz o mesmo no window.matchMedia;
#   - divide vw/vh pelo zoom (senão ficam maiores que a tela);
#   - entrega aos scripts medidas em pixels da página (getBoundingClientRect,
#     clientX/Y, innerWidth/innerHeight, elementFromPoint), para as dicas e
#     menus aparecerem no lugar certo.
# No Chrome, no computador e no programa a condição não vale e o script sai
# sem mudar nada. Vai no <head>, antes de qualquer <style> e <script>.
JS_TELA_LARGA = r"""<script>
(function () {
  var dIW = Object.getOwnPropertyDescriptor(window, 'innerWidth'), dIH = Object.getOwnPropertyDescriptor(window, 'innerHeight');
  if (!window.matchMedia || !window.screen || !dIW || !dIW.get || !dIH || !dIH.get) return;
  function iwReal() { return dIW.get.call(window); }
  function ihReal() { return dIH.get.call(window); }
  function largo() { var sw = screen.width; return sw > 0 && sw <= 900 && iwReal() > sw * 1.15; }
  if (!largo()) return;
  var ORIG = window.matchMedia.bind(window), raiz = document.documentElement;
  var z = 1, W = 0, H = 0, K = 1, ativo = false, regras = [], tamanhos = [], vistas = [], ouvintes = [];
  function medir() {
    ativo = largo();
    z = ativo ? iwReal() / screen.width : 1;
    W = iwReal() / z; H = ihReal() / z;
  }
  var GBCR = Element.prototype.getBoundingClientRect, EFP = document.elementFromPoint;
  function medirK() {
    if (!ativo) return 1;
    var d = document.createElement('div');
    d.style.cssText = 'position:absolute;left:0;top:0;width:100px;height:100px;visibility:hidden;pointer-events:none';
    raiz.appendChild(d);
    var k = GBCR.call(d).width / 100;
    raiz.removeChild(d);
    return k > 0 ? k : 1;
  }
  Element.prototype.getBoundingClientRect = function () {
    var r = GBCR.call(this);
    return K === 1 ? r : new DOMRect(r.x / K, r.y / K, r.width / K, r.height / K);
  };
  document.elementFromPoint = function (x, y) { return EFP.call(document, x * K, y * K); };
  function envolver(alvo, nomes) {
    nomes.forEach(function (p) {
      var d = Object.getOwnPropertyDescriptor(alvo, p);
      if (!d || !d.get) return;
      Object.defineProperty(alvo, p, { configurable: true, enumerable: d.enumerable, set: d.set,
        get: function () { var v = d.get.call(this); return K === 1 ? v : v / K; } });
    });
  }
  envolver(window, ['innerWidth', 'innerHeight']);
  envolver(MouseEvent.prototype, ['clientX', 'clientY', 'pageX', 'pageY', 'x', 'y']);
  if (window.Touch) envolver(Touch.prototype, ['clientX', 'clientY', 'pageX', 'pageY']);

  function px(v) { var n = parseFloat(v); return /em\s*$/.test(v) ? n * 16 : n; }
  function avaliar(q) {
    return String(q).split(',').some(function (m) {
      m = m.trim().toLowerCase();
      var neg = /^not\s/.test(m);
      if (neg) m = m.slice(4);
      if (/(^|\s)print(\s|$)/.test(m)) return neg;
      var ok = true, re = /\(([^()]+)\)/g, x;
      while ((x = re.exec(m))) {
        var f = x[1].split(':'), k = f[0].trim(), v = (f[1] || '').trim();
        if (k === 'max-width') ok = ok && W <= px(v);
        else if (k === 'min-width') ok = ok && W >= px(v);
        else if (k === 'max-height') ok = ok && H <= px(v);
        else if (k === 'min-height') ok = ok && H >= px(v);
        else if (k === 'orientation') ok = ok && v === (W > H ? 'landscape' : 'portrait');
        else ok = ok && ORIG('(' + x[1] + ')').matches;
      }
      return neg ? !ok : ok;
    });
  }
  var DIM = /width|height|orientation/, UNID = /(-?\d*\.?\d+)(d?vw|[dsl]?vh|vmin|vmax)\b/g;
  function coletar(lista) {
    for (var i = 0; i < lista.length; i++) {
      var r = lista[i];
      if (r.media && r.cssRules && typeof r.conditionText === 'string' && DIM.test(r.media.mediaText))
        regras.push({ r: r, t: r.media.mediaText });
      if (r.style) for (var j = 0; j < r.style.length; j++) {
        var p = r.style[j], v = r.style.getPropertyValue(p);
        UNID.lastIndex = 0;
        if (UNID.test(v)) tamanhos.push({ s: r.style, p: p, v: v, pr: r.style.getPropertyPriority(p) });
      }
      if (r.cssRules) coletar(r.cssRules);
    }
  }
  function varrer() {
    for (var i = 0; i < document.styleSheets.length; i++) {
      var f = document.styleSheets[i];
      if (vistas.indexOf(f) >= 0) continue;
      vistas.push(f);
      try { coletar(f.cssRules); } catch (e) {}
    }
  }
  function aplicarZoom() {
    raiz.style.zoom = ativo ? String(z) : '';
    raiz.classList.toggle('tela-larga-celular', ativo);
    K = medirK();
  }
  function aplicarCss() {
    varrer();
    regras.forEach(function (o) { o.r.media.mediaText = !ativo ? o.t : (avaliar(o.t) ? 'screen' : 'not all'); });
    tamanhos.forEach(function (o) {
      var v = !ativo ? o.v : o.v.replace(UNID, function (m, n, u) { return 'calc(' + n + u + ' / ' + z.toFixed(4) + ')'; });
      o.s.setProperty(o.p, v, o.pr);
    });
  }
  window.matchMedia = function (q) {
    if (!DIM.test(q)) return ORIG(q);
    var real = ORIG(q), fs = [];
    var mql = {
      media: q, onchange: null,
      get matches() { return ativo ? avaliar(q) : real.matches; },
      addEventListener: function (t, f) { if (t === 'change') fs.push(f); },
      removeEventListener: function (t, f) { fs = fs.filter(function (g) { return g !== f; }); },
      addListener: function (f) { fs.push(f); },
      removeListener: function (f) { fs = fs.filter(function (g) { return g !== f; }); }
    };
    var antes = mql.matches;
    function avisar() {
      var m = mql.matches;
      if (m === antes) return;
      antes = m;
      var ev = { matches: m, media: q };
      fs.forEach(function (f) { f.call(mql, ev); });
      if (mql.onchange) mql.onchange(ev);
    }
    ouvintes.push(avisar);
    if (real.addEventListener) real.addEventListener('change', avisar);
    return mql;
  };
  function tudo() { medir(); aplicarZoom(); aplicarCss(); ouvintes.forEach(function (f) { f(); }); }
  medir();
  aplicarZoom();
  document.addEventListener('DOMContentLoaded', tudo);
  window.addEventListener('load', tudo);
  window.addEventListener('resize', tudo);
})();
</script>
"""


# Página Visão Geral: mesmo HTML na seção Detalhamento Financeiro do dash e na
# Apresentação CGAPE (gerar_pptx_pac), então o ajuste é um só.
_CSS_VISAO_GERAL_RETRATO = """
  .vg-topo { flex-direction: column; align-items: stretch !important; gap: 14px; }
  .vg-topo > div { min-width: 0; max-width: none !important; width: auto !important; }
  .vg-topo > div > .valor-principal { font-size: 44px !important; white-space: nowrap; }
  .vg-termos { display: grid !important; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px !important; margin: 0 !important; }
  .vg-termos .vg-recursos { text-align: left !important; margin: 0 !important; padding: 0 !important; min-width: 0; }
  .vg-termos .valor-principal { font-size: 25px !important; white-space: nowrap; }
  .vg-termos .linha-icone-detalhamento { justify-content: flex-start !important; }
  .cartoes-grade { display: grid !important; grid-template-columns: minmax(0, 1fr); gap: 10px !important; }
  .cartoes-grade .cartao-status { width: auto !important; max-width: none !important; }
  .fase-cards { grid-template-columns: minmax(0, 1fr) !important; }
"""

# Ficha Cadastral (FichaVisual) — mesma peça no dash, na Apresentação e na
# página do MONITORAMENTO.
_CSS_FICHA = """
  .fv-hero { padding: 14px !important; }
  .fv-objeto { font-size: 19px !important; }
  .fv-links { grid-template-columns: minmax(0, 1fr) !important; }
  .fv-link { padding: 12px !important; gap: 12px !important; }
  .fv-qr { width: 92px !important; height: 92px !important; }
  .fv-qr svg, .fv-qr img { max-width: 100%; height: auto; }
  .fv-grid { grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)) !important; }
  .fv-titulo-extra { display: block; margin: 4px 0 0 !important; }
"""

CSS_PAINEL = _midias(r"""
<style>
/* ===== INTERFACE MOBILE (interface_mobile.py, 15/12/2026) ===== */
@MOBILE {
  html, body { -webkit-text-size-adjust: 100%; }
  /* 16px: com menos que isso o iPhone dá zoom sozinho ao focar o campo */
  .busca-geral-campo, #raBuscaGeral, #przBuscaGeral, .bloco-busca input,
  .mon-data-campos input { font-size: 16px !important; }

  /* --- chave casa | PAC | MONITORAMENTO | PRAZOS: contagem embaixo do nome --- */
  .seletor-secao.troca-base button[data-secao] {
    display: flex; flex-direction: column; align-items: center; justify-content: center;
    line-height: 1.15; min-height: 38px; }
  .seletor-secao.troca-base .contagem-base { margin: 0; font-size: 10px; }

  /* --- botão do painel de filtros: canto de baixo, ao alcance do polegar --- */
  .fab-filtros { top: auto !important; left: auto; right: calc(12px + env(safe-area-inset-right));
    bottom: calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); width: 48px; height: 48px; }
  body:has(#przPainel.aberto) .fab-filtros, body:has(.prz-form-fundo.aberto) .fab-filtros { display: none; }
  /* trilho 01..07: as seções já são uma lista recolhida; o trilho só tirava largura */
  .preview-nav-rapida { display: none !important; }
  #preview-corpo { padding: 12px 12px calc(84px + env(safe-area-inset-bottom)) !important; }
  .ra-corpo, .prz-corpo { padding: 12px 12px calc(84px + env(safe-area-inset-bottom)); }

  /* --- cabeçalhos dos dashes --- */
  #preview-modal .modal-titulo, #ra-overlay .ra-cabecalho, #prz-overlay .ra-cabecalho {
    padding: 8px 12px; padding-left: calc(12px + env(safe-area-inset-left));
    padding-right: calc(12px + env(safe-area-inset-right)); gap: 8px; }
  #app { padding: 8px 12px 0; padding-left: calc(12px + env(safe-area-inset-left));
    padding-right: calc(12px + env(safe-area-inset-right)); }
  .botao-icone-topo, .ra-botoes .ra-botao-tema, .ra-botoes .ra-botao-icone, .ra-botoes .ra-menu-btn {
    width: 38px !important; height: 38px !important; }
  .dash-filtros-rapidos { scrollbar-width: none; }
  .dash-filtros-rapidos::-webkit-scrollbar { display: none; }

  /* --- painel de filtros: blocos em acordeão nas três bases --- */
  #grade, #grade-mon, #grade-prz { overflow-y: auto; overflow-x: hidden; gap: 10px; min-height: 0;
    align-content: start; -webkit-overflow-scrolling: touch;
    padding-bottom: calc(84px + env(safe-area-inset-bottom)); }
  #grade .bloco, #grade-mon .bloco, #grade-prz .bloco { flex: 0 0 auto; height: auto; min-height: 0; }
  .bloco-par { gap: 10px; flex: 0 0 auto; }
  .bloco-titulo { cursor: pointer; min-height: 44px; padding: 8px 14px; justify-content: flex-start; }
  #grade .bloco-seta { font-size: 18px; line-height: 1; }
  #grade-mon .bloco-titulo::after, #grade-prz .bloco-titulo::after { content: "▾"; margin-left: auto;
    font-size: 18px; line-height: 1; color: var(--cor-texto-terciario); transition: transform .15s; }
  #grade-mon .bloco:not(.mob-aberto) .bloco-titulo::after,
  #grade-prz .bloco:not(.mob-aberto) .bloco-titulo::after { transform: rotate(-90deg); }
  #grade-mon .bloco:not(.mob-aberto) > :not(.bloco-titulo),
  #grade-prz .bloco:not(.mob-aberto) > :not(.bloco-titulo) { display: none; }
  .bloco-colapsado .bloco-titulo, #grade-mon .bloco:not(.mob-aberto) .bloco-titulo,
  #grade-prz .bloco:not(.mob-aberto) .bloco-titulo { border-bottom-color: transparent; }
  /* bolinha: bloco recolhido que tem algo marcado dentro */
  .bloco:has(.bloco-lista input:checked) .bloco-titulo > span:first-child::after {
    content: ""; display: inline-block; width: 8px; height: 8px; border-radius: 50%; margin-left: 8px;
    vertical-align: 1px; background: var(--cor-acento-teal-texto); }
  #grade-mon .bloco:has(.bloco-lista input:checked) .bloco-titulo > span:first-child::after { background: var(--cor-acento-secundario); }
  #grade-prz .bloco:has(.bloco-lista input:checked) .bloco-titulo > span:first-child::after { background: var(--cor-acento-prazos); }
  .bloco-lista { max-height: 46vh; overflow-y: auto; }
  .bloco-lista label.item { padding-top: 8px; padding-bottom: 8px; }
  .btn-mini { min-height: 34px; padding: 6px 14px; }

  .mon-datas-bloco { padding: 10px 12px; }
  .mon-datas-toggle { min-height: 38px; }
  .mon-datas-chaves { gap: 10px 22px; }
  .mon-outros-filtros { padding: 0; }
  .mon-outros-filtros .mon-outros-btn { min-height: 48px; height: auto; flex-direction: row; gap: 10px; }
  .mon-recorte { padding: 10px; }
  /* DATAS E PRAZOS / OUTROS PRAZOS / OUTROS FILTROS: folha que cobre a tela */
  .mon-datas-dialogo, .mon-outros-painel, .mon-outros-filtros .mon-outros-painel {
    position: fixed; left: 8px; right: 8px; top: 8px; bottom: 8px; width: auto; z-index: 95;
    overflow-y: auto; padding: 14px; }
  .mon-datas-dialogo-topo, .mon-outros-painel-topo { position: sticky; top: -14px; z-index: 2;
    background: var(--cor-card); padding: 10px 0; margin-top: -10px; }
  .mon-datas-fechar, .mon-outros-fechar { font-size: 22px; width: 40px; height: 40px; }
  .mon-outros-grade-filtros .bloco { height: auto; }

  /* --- janelas por cima: aproveitam a tela toda --- */
  #raOcFundo, .prz-form-fundo { padding: 0; }
  .ra-oc-janela { width: 100%; height: 100%; border-radius: 0; border: none; }
  .ra-oc-cab { padding: 12px 14px; flex-wrap: wrap; align-items: center; }
  .ra-oc-cab > div:first-child { flex: 1 1 0; min-width: 0; }
  .ra-oc-cab .ra-oc-fechar { order: 1; width: 40px; height: 40px; }
  .cards-busca select, .cards-busca input { font-size: 16px !important; height: 40px; }
  .ra-oc-corpo { padding: 12px 12px 24px; grid-template-columns: repeat(auto-fill, minmax(min(300px, 100%), 1fr)); }
  .prz-form { width: 100%; max-height: 100%; border-radius: 0; }
  .prz-form-corpo input, .prz-form-corpo select, .prz-form-corpo textarea { font-size: 16px; }

  /* --- PAC --- */
  .preview-grid { grid-template-columns: minmax(0, 1fr); }
  .preview-secretaria-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .preview-grafico-card { min-width: 0; padding-left: 12px; padding-right: 12px; }
  .grafico-legenda { min-width: 0; }
  .comp-conteudo, .fase-detalhe, .detalhamento-fontes { max-width: 100%; overflow-x: auto; }
  .fase-detalhe .pac-tabela { min-width: 600px; }
  /* cards das ações e ficha: tela inteira */
  #cards-acoes-fundo { padding: 0; }
  .cards-acoes-janela { width: 100% !important; max-width: none !important; height: 100%; max-height: 100% !important; border-radius: 0; }
  .cards-acoes-cabecalho { flex-wrap: wrap; align-items: center; padding: 12px 14px; gap: 8px; }
  .cards-acoes-cabecalho > div:first-child { flex: 1 1 0; min-width: 0; }
  .cards-acoes-fechar { order: 1; width: 40px; height: 40px; }
  .cards-acoes-corpo { padding: 12px 12px 24px !important; grid-template-columns: repeat(auto-fill, minmax(min(300px, 100%), 1fr)) !important; }
  #ficha-painel { width: 100% !important; max-width: none !important; height: 100%; max-height: 100% !important; border-radius: 0; }
  #ficha-corpo { padding: 12px !important; }
  #ficha-corpo .ficha-secao-grid { grid-template-columns: repeat(auto-fit, minmax(min(150px, 100%), 1fr)); }
  #ficha-corpo .ficha-secao-grid.ficha-grid-largo { grid-template-columns: repeat(auto-fit, minmax(min(300px, 100%), 1fr)); }
__FICHA__
  .preview-mapa-wrap { flex-direction: column; align-items: stretch; }
  .preview-mapa-wrap > svg { width: 100% !important; height: auto; touch-action: pan-y; }
  .preview-mapa-legenda { display: grid; grid-template-columns: repeat(auto-fill, minmax(150px, 1fr)); gap: 6px 10px; width: 100%; }

  /* --- janela "Selecione as páginas do relatório" --- */
  .paginas-formato { max-width: 100%; overflow-x: auto; flex-shrink: 0; scrollbar-width: none; }
  .paginas-formato button { flex: 0 0 auto; padding-left: 10px !important; padding-right: 10px !important; letter-spacing: 0; white-space: nowrap; }
  .paginas-det-toggle { overflow: hidden; }

  /* --- MONITORAMENTO --- */
  .ra-destaque-valor { font-size: clamp(34px, 11vw, 60px); }
  .ra-graf-card { padding: 12px; }
  /* folga à direita para o valor escrito depois da barra maior */
  .ra-gbar-linha { padding-right: 46px; }
  /* card estreito (deitado ficam dois lado a lado): o valor que não cabe
     depois da barra desce para baixo dela em vez de invadir o card vizinho */
  .ra-gbar-linha { flex-wrap: wrap; row-gap: 1px; }
  .ra-graf-comp .ra-gbar-linha { padding-right: 0; }
  /* colunas da previsão de conclusão rolam de lado em vez de se sobrepor */
  .ra-conc-graf { overflow-x: auto; padding-bottom: 4px; }
  .ra-conc-col { flex: 1 0 58px; }
  .ra-tab th:first-child, .ra-tab td:first-child { min-width: 104px; }

  /* --- PRAZOS --- */
  .prz-kpi { padding: 10px 12px; }
  .prz-abas-dica { display: none; }
  .prz-abas-btn { margin-left: auto; white-space: nowrap; }
  .prz-aba { white-space: nowrap; }
  .prz-radar { scrollbar-width: none; }
  #przVisTempo { max-height: 80vh; min-height: 0; }
  .prz-viewport { height: 70vh; min-height: 260px; touch-action: none; }
  .prz-painel { max-width: 100vw; }
  .prz-zoom { right: auto; left: 12px; }
  .prz-tl-linha.item .prz-tl-rot, .prz-tl-grupo .prz-tl-rot { z-index: 4; }
  .prz-toast { bottom: calc(76px + env(safe-area-inset-bottom)); }

  /* --- dicas (tooltips) dos gráficos: cabem na tela (19/12/2026). A do PAC
     (#tooltip-objetos) é medida em posicionarTooltipObjetos; a do
     MONITORAMENTO (#raGrafDica) segue o dedo e não rola. --- */
  #raGrafDica { max-width: calc(100vw - 16px); max-height: calc(100vh - 16px); overflow: hidden; }
}

@RETRATO {
  /* cabeçalho em 3 faixas: título + ícones / chave / botões de ação. As
     divs que agrupavam tudo somem do layout (display:contents) e cada peça
     vai para a sua faixa pelo "order". */
  .modal-titulo-botoes, .ra-botoes, #app .topo-titulo-bloco, #app .linha-chave-busca,
  #botoes-topo { display: contents; }
  #topo { flex-wrap: wrap; align-items: center; gap: 8px; padding-bottom: 10px; margin-bottom: 10px; }
  #topo .topo-titulo-textos, #preview-modal .modal-titulo-textos, #ra-overlay .ra-cabecalho h2,
  #prz-overlay .ra-cabecalho h2 { order: 1; flex: 1 1 0; min-width: 0; }
  #preview-modal .modal-titulo-textos { flex-direction: column; align-items: flex-start; flex-wrap: nowrap; }
  .modal-titulo-principal, .topo-titulo-principal, .ra-cabecalho h2 { font-size: 15px; white-space: nowrap;
    overflow: hidden; text-overflow: ellipsis; max-width: 100%; }
  .ra-cabecalho h2 small { display: block; margin: 1px 0 0; font-size: 11px; overflow: hidden; text-overflow: ellipsis; }
  .topo-orientacao { order: 6; flex: 1 1 100%; font-size: 11.5px; font-weight: 400; color: var(--cor-texto-secundario); line-height: 1.35; }
  .modal-titulo .botao-icone-topo, .modal-titulo .acesso-rapido-wrap, #topo .botao-icone-topo,
  #topo .acesso-rapido-wrap, .ra-botoes .ra-botao-icone, .ra-botoes .ra-botao-tema, .ra-botoes .ra-menu { order: 2; flex: none; margin: 0; }
  .seletor-secao.troca-base, .ra-botoes .seletor-secao.troca-base { order: 3; flex: 1 0 100%; width: 100%; margin: 0; display: flex; }
  .seletor-secao.troca-base button[data-secao], .ra-botoes .seletor-secao.troca-base button[data-secao] {
    flex: 1 1 auto; padding: 4px 4px; font-size: 11.5px; letter-spacing: 0; }
  .seletor-secao.troca-base .btn-casa { min-width: 44px; justify-content: center; }
  .modal-titulo-botoes > .btn, #botoes-topo > .btn, .ra-botoes > button:not(.ra-botao-icone):not(.ra-botao-tema) {
    order: 4; flex: 1 1 auto; height: 38px; padding: 0 8px !important; white-space: nowrap;
    background: var(--cor-card); border: 1px solid var(--cor-card-elevado); text-align: center; justify-content: center; }
  .modal-titulo-botoes > .btn { background: var(--cor-card); }
  #prz-overlay .ra-botoes > .prz-btn-nova { background: var(--cor-acento-prazos); }
  #dash-qc-btn, #filtros-qc-btn { order: 2; }
  /* rolou: fica só a chave; voltando ao início o cabeçalho reabre inteiro */
  .topo-compacto .modal-titulo > .modal-titulo-textos, .topo-compacto .ra-cabecalho h2,
  .topo-compacto .modal-titulo-botoes > :not(.dash-busca-geral),
  .topo-compacto .ra-botoes > :not(.ra-busca-geral):not(.seletor-secao) { display: none !important; }

  /* BUSCA GERAL flutuante embaixo, ao lado do botão do painel de filtros */
  #dash-busca-geral, #filtros-busca-geral, .ra-botoes .ra-busca-geral {
    position: fixed; z-index: 60; margin: 0; max-width: none; min-width: 0; width: auto;
    left: calc(12px + env(safe-area-inset-left)); right: calc(70px + env(safe-area-inset-right));
    bottom: calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); }
  #dash-busca-geral .busca-geral-campo, #filtros-busca-geral .busca-geral-campo, #raBuscaGeral, #przBuscaGeral {
    height: 48px; border-radius: 24px; padding-left: 44px; padding-right: 44px;
    background-color: var(--cor-card); background-position: 17px center;
    border: 1px solid var(--cor-texto-terciario); box-shadow: 0 6px 20px rgba(0, 0, 0, .4); text-overflow: ellipsis; }
  .busca-geral-limpar, #raBuscaGeralLimpar, #przBuscaGeralLimpar { font-size: 24px !important; width: 40px !important; height: 40px !important;
    right: 4px !important; padding: 0 !important; }
  /* no painel de filtros, o "voltar ao dash" ocupa o lugar do botão do funil */
  #app #btn-dash-filtros { position: fixed; z-index: 61; right: calc(12px + env(safe-area-inset-right));
    bottom: calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); width: 48px; height: 48px;
    border-radius: 50%; border: none; background: var(--cor-acento-teal); color: #fff;
    display: flex; align-items: center; justify-content: center; box-shadow: 0 6px 18px rgba(0, 0, 0, .35); }
  body.secao-mon #app #btn-dash-filtros { background: var(--cor-acento-secundario); }
  body.secao-prz #app #btn-dash-filtros { background: var(--cor-acento-prazos); }
  #app #btn-dash-filtros svg { width: 22px; height: 22px; }

  #grade-mon, #grade-prz { grid-template-columns: minmax(0, 1fr) !important; grid-template-rows: none !important; grid-auto-rows: max-content; }
  .prz-recorte { grid-column: auto; }
  .mon-datas-grade, .mon-outros-grade, .mon-outros-grade-filtros { grid-template-columns: minmax(0, 1fr); }

  .preview-destaque-qtd { padding-left: 14px !important; }
  .preview-secretaria-grid:not(:has(.preview-mini-card-gauge)) { grid-template-columns: minmax(0, 1fr); }
  .grafico-pizza-wrap { gap: 14px; }
  .preview-grafico-card .grafico-pizza { width: 118px !important; height: 118px !important; min-width: 118px !important; }
  .paginas-grade { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; gap: 10px !important; }
  .paginas-formato button { font-size: 11px; }
  .paginas-detalhamentos { flex-direction: column; gap: 8px; align-items: stretch; }
  .paginas-det { flex: none; }
__VISAO_GERAL__
  .ra-oc-cab .cards-busca, .cards-acoes-cabecalho .cards-busca { order: 2; flex: 1 1 100%; margin: 0; flex-wrap: wrap; }
  .ra-oc-cab .cards-busca-campo, .cards-acoes-cabecalho .cards-busca-campo { flex: 1 1 130px; min-width: 0; }
  .ra-oc-cab .cards-busca input, .cards-acoes-cabecalho .cards-busca input { width: 100% !important; max-width: none !important; }
  .ra-oc-cab .cards-busca select, .cards-acoes-cabecalho .cards-busca select { flex: 1 1 130px; min-width: 0; max-width: none !important; }

  /* MONITORAMENTO */
  .ra-destaques { gap: 14px; }
  .ra-destaque { gap: 12px 20px; }
  .ra-destaque-qtd { padding-left: 14px; }
  .ra-graf-herois { grid-template-columns: 1fr; gap: 8px; }
  .ra-gbar { grid-template-columns: minmax(0, 1fr); gap: 3px; }
  .ra-lt-linha { grid-template-columns: minmax(0, 1fr); gap: 2px; padding: 6px 4px; }
  .ra-graf-leg { margin-left: 0; margin-right: 12px; }
  .ra-top30-entrada { flex-wrap: wrap; gap: 8px; padding: 12px 14px; }
  .ra-top30-entrada span { flex: 1 1 100%; }
  .ra-conc-tit { flex-wrap: wrap; }

  /* PRAZOS */
  .prz-destaques { gap: 10px; }
  .prz-kpi-total { grid-column: 1 / -1; }
  .prz-radar { flex-direction: column; gap: 6px; overflow: visible; }
  .prz-radar-rot { align-self: flex-start; }
  .prz-radar-cards { overflow-x: auto; margin: 0 -12px; padding: 0 12px 6px; scrollbar-width: none; }
  .prz-abas { padding: 0 4px; overflow-x: auto; scrollbar-width: none; }
  .prz-aba { padding: 12px 10px 10px; }
  #przVisQuadro { padding: 10px; }
  .prz-qd, .prz-qd.filtrado { grid-template-columns: minmax(0, 1fr); min-width: 0; }
  .prz-qd .prz-qd-cards { display: flex !important; }
  .prz-tl-rot { flex-basis: 150px; width: 150px; padding: 7px 8px; }
  .prz-tl-fundo { left: 150px; }
  .prz-painel { width: 100%; }
}

@PAISAGEM {
  /* pouca altura: cabeçalho de uma linha só, com a busca dentro dele */
  .modal-titulo-textos, .ra-cabecalho h2, .topo-titulo-textos, .topo-orientacao { display: none !important; }
  #preview-modal .modal-titulo, #ra-overlay .ra-cabecalho, #prz-overlay .ra-cabecalho { padding-top: 5px; padding-bottom: 5px; }
  #preview-modal .modal-titulo, .ra-cabecalho { flex-wrap: nowrap; }
  #topo { align-items: center; gap: 8px; padding-bottom: 6px; margin-bottom: 8px; }
  #app .topo-titulo-bloco { flex: 1 1 auto; max-width: none; min-width: 0; }
  .linha-chave-busca { gap: 8px; min-width: 0; }
  #botoes-topo, .modal-titulo-botoes, .ra-botoes { gap: 4px; min-width: 0; }
  #preview-modal .modal-titulo-botoes, .ra-botoes { flex: 1 1 auto; }
  .seletor-secao.troca-base button[data-secao], .ra-botoes .seletor-secao.troca-base button[data-secao] {
    padding: 2px 8px; font-size: 11px; letter-spacing: 0; min-height: 36px; }
  .ra-botoes .seletor-secao.troca-base { margin-right: 4px; }
  .dash-busca-geral, .ra-botoes .ra-busca-geral { flex: 1 1 110px; min-width: 100px; max-width: none; }
  .busca-geral-campo, #raBuscaGeral, #przBuscaGeral { height: 38px; padding-left: 34px !important; padding-right: 30px !important;
    background-position: 10px center; text-overflow: ellipsis; }
  .modal-titulo-botoes > .btn, #botoes-topo > .btn, .ra-botoes > button:not(.ra-botao-icone):not(.ra-botao-tema) {
    padding: 0 7px !important; font-size: 11px; height: 38px; line-height: 1.1; letter-spacing: 0; white-space: normal; max-width: 86px; text-align: center; }
  .dash-filtros-rapidos-linha { max-height: 40px; }
  .ra-botoes .ra-botao-icone, .ra-botoes .ra-menu { flex: none; }
  /* rolou: como no HTML deitado, o topo fica numa linha só — a faixa dos
     filtros rápidos volta ao subir para o início (19/12/2026) */
  #preview-overlay.topo-compacto .dash-filtros-rapidos-linha,
  #ra-overlay.topo-compacto .ra-filtros-rapidos-linha { display: none; }

  /* filtros em três colunas de acordeões */
  #grade { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); grid-template-rows: none; grid-auto-rows: max-content; align-items: start; }
  #grade-mon, #grade-prz { grid-template-columns: repeat(3, minmax(0, 1fr)) !important; grid-template-rows: none !important;
    grid-auto-rows: max-content; align-items: start; }
  #grade, #grade-mon, #grade-prz { padding-bottom: 20px; }
  .bloco-lista { max-height: 56vh; }
  .prz-recorte { grid-column: auto; padding: 8px; }
  .mon-recorte-num, .prz-recorte-num { font-size: 26px; }
  .mon-datas-grade, .mon-outros-grade, .mon-outros-grade-filtros { grid-template-columns: repeat(3, minmax(0, 1fr)); }

  /* conteúdo */
  .preview-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .preview-grid > .preview-grafico-card:first-child { grid-column: 1 / -1; }
  .preview-grafico-card .grafico-pizza { width: 118px !important; height: 118px !important; min-width: 118px !important; }
  .preview-secretaria-grid:has(.preview-mini-card-gauge) { grid-template-columns: repeat(4, minmax(0, 1fr)); }
  .vg-topo .valor-principal { font-size: 34px !important; white-space: nowrap; }
  .vg-termos .valor-principal { font-size: 26px !important; }
  .preview-mapa-wrap { flex-direction: row; align-items: center; }
  .preview-mapa-wrap > svg { flex: 1 1 60%; width: 60% !important; max-height: 78vh; }
  .preview-mapa-legenda { flex: 0 0 200px; width: 200px; grid-template-columns: 1fr; }
  .ra-graf { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .ra-graf-mapa { grid-column: 2; grid-row: 1; }
  .ra-graf-herois b { font-size: 21px; }
  .preview-secao { margin-bottom: 14px; }
  .ra-destaque-valor { font-size: 40px; }
  .ra-destaque-qtd .ra-destaque-valor { font-size: 32px; }
  .prz-destaques { grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; }
  .prz-kpi b { font-size: 24px; }
  .prz-kpi-total b { font-size: 28px; }
  .prz-qd { min-width: 0; grid-template-columns: repeat(3, minmax(0, 1fr)); }
  .prz-tl-rot { flex-basis: 220px; width: 220px; }
  .prz-tl-fundo { left: 220px; }
  .prz-painel { width: min(520px, 70vw); }
}
/* tablet deitado / janela estreita: os gráficos do PAC encolhem em vez de sair da tela */
@media screen and (min-width: 769px) and (max-width: 1180px) and (min-height: 541px) {
  .preview-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .preview-grafico-card { min-width: 0; }
}
/* celular pequeno deitado: os botões do cabeçalho cabem na mesma linha */
@media screen and (orientation: landscape) and (max-height: 540px) and (min-width: 541px) and (max-width: 760px) {
  .seletor-secao.troca-base button[data-secao], .ra-botoes .seletor-secao.troca-base button[data-secao] { padding: 2px 5px; font-size: 10px; }
  .modal-titulo-botoes > .btn, #botoes-topo > .btn, .ra-botoes > button:not(.ra-botao-icone):not(.ra-botao-tema) { padding: 0 3px !important; font-size: 10px; }
  .modal-titulo-botoes, #botoes-topo, .ra-botoes { gap: 2px; }
  .seletor-secao.troca-base { flex: none; }
  .dash-busca-geral, .ra-botoes .ra-busca-geral { min-width: 84px; }
}
@media screen and (orientation: landscape) and (max-height: 540px) and (min-width: 541px) and (max-width: 640px) {
  .ra-botoes { flex-wrap: wrap; justify-content: flex-end; }
}
</style>
""").replace("__VISAO_GERAL__", _CSS_VISAO_GERAL_RETRATO).replace("__FICHA__", _CSS_FICHA)


JS_PAINEL = "<script>" + JS_TECLADO + r"""
// Acordeão dos blocos do MONITORAMENTO e do PRAZOS no celular (o do PAC é
// configurarAccordionFiltros). Essas grades são remontadas a cada carga: os
// blocos abertos ficam guardados pelo nome e são reabertos depois.
(function () {
  var consulta = window.matchMedia("__MEDIA__");
  var abertos = {};
  ["grade-mon", "grade-prz"].forEach(function (id) {
    var grade = document.getElementById(id);
    if (!grade) {
      // a grade do PRAZOS pode ser criada depois (controle_prazos.py)
      return;
    }
    function nome(bloco) {
      var t = bloco.querySelector(".bloco-titulo > span");
      return id + "|" + (t ? t.textContent : "");
    }
    function aplicar() {
      grade.querySelectorAll(".bloco").forEach(function (b) {
        var aberto = !!abertos[nome(b)], t = b.querySelector(".bloco-titulo");
        b.classList.toggle("mob-aberto", aberto);
        if (!t) return;
        if (consulta.matches) {
          t.setAttribute("role", "button"); t.setAttribute("tabindex", "0");
          t.setAttribute("aria-expanded", aberto ? "true" : "false");
        } else {
          t.removeAttribute("role"); t.removeAttribute("tabindex"); t.removeAttribute("aria-expanded");
        }
      });
    }
    function alternar(titulo) {
      var b = titulo.closest(".bloco"), k = nome(b);
      abertos[k] = !abertos[k];
      aplicar();
    }
    grade.addEventListener("click", function (ev) {
      var t = ev.target.closest(".bloco-titulo");
      if (t && consulta.matches && !ev.target.closest("button, input, a")) alternar(t);
    });
    grade.addEventListener("keydown", function (ev) {
      if ((ev.key === "Enter" || ev.key === " ") && consulta.matches &&
          ev.target.classList.contains("bloco-titulo")) { ev.preventDefault(); alternar(ev.target); }
    });
    new MutationObserver(aplicar).observe(grade, { childList: true });
    if (consulta.addEventListener) consulta.addEventListener("change", aplicar);
    aplicar();
  });
})();
</script>
""".replace("__MEDIA__", MEDIA_MOBILE)


# ---------------------------------------------------------------------------
# Apresentação CGAPE em HTML (gerar_pptx_pac.montar_html_apresentacao)
# ---------------------------------------------------------------------------
# Busca geral do HTML, em qualquer tela (pedido do usuário em 15/12/2026): o
# mesmo campo do dash e do painel de filtros. No computador e no celular
# deitado fica na linha do título; no celular em pé flutua embaixo. Os slides
# são páginas já calculadas: a busca ACHA AÇÕES (cards + ficha), não refaz os
# gráficos. Vale para as duas bases e respeita os filtros escolhidos no HTML.
HTML_BUSCA_HTML = """
<div id="bg-campo" class="bg-campo" role="search" hidden>
  <input type="search" id="bg-entrada" autocomplete="off" enterkeyhint="search" aria-label="Buscar ações em todos os campos da ficha" placeholder="Buscar em todos os campos…" title="Mostra as ações que têm TODAS as palavras digitadas em qualquer campo da ficha">
  <button type="button" id="bg-limpar" title="Limpar a busca" aria-label="Limpar a busca">×</button>
</div>
<div id="bg-painel" role="dialog" aria-label="Resultado da busca">
  <div class="bg-cab">
    <div class="bg-abas" role="tablist"></div>
    <div class="bg-resumo" role="status"></div>
    <button type="button" id="bg-fechar" title="Fechar a busca (Esc)" aria-label="Fechar a busca">×</button>
  </div>
  <div class="bg-corpo"></div>
</div>
"""

CSS_BUSCA_HTML = """
    .bg-campo { position:relative; flex:1 1 170px; min-width:150px; max-width:300px; margin-left:auto; }
    .bg-campo[hidden] { display:none !important; }
    #bg-entrada { width:100%; box-sizing:border-box; height:36px; border:1px solid #C9CFD8; border-radius:18px; outline:none;
      padding:0 36px 0 38px; font:400 14px 'Roboto','Segoe UI',Arial,sans-serif; letter-spacing:0; color:#0B1F3F; background-color:#fff;
      -webkit-appearance:none; appearance:none; text-overflow:ellipsis;
      background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='16' height='16' viewBox='0 0 24 24' fill='none' stroke='%235B6576' stroke-width='2.4' stroke-linecap='round'%3E%3Ccircle cx='11' cy='11' r='7'/%3E%3Cpath d='M20 20l-4-4'/%3E%3C/svg%3E");
      background-repeat:no-repeat; background-position:13px center; }
    #bg-entrada::-webkit-search-cancel-button { display:none; }
    #bg-entrada::placeholder { color:#5B6576; opacity:1; }
    #bg-entrada:focus { border-color:#0B5CAD; box-shadow:0 0 0 2px rgba(11,92,173,.25); }
    #bg-limpar { position:absolute; right:4px; top:50%; transform:translateY(-50%); width:30px; height:30px; border:none;
      background:none; color:#5B6576; font-size:20px; line-height:1; cursor:pointer; padding:0; display:none; }
    .bg-campo.ativo #bg-limpar { display:block; }
    /* capa e imagens não têm cabeçalho: no computador o campo não cobre a arte */
    body > .bg-campo:not(:focus-within) { display:none; }
    #bg-painel { display:none; position:fixed; z-index:1040; left:var(--bg-esq, 0); right:var(--bg-dir, 0);
      top:var(--bg-topo, 100px); bottom:0; background:#F2F4F7; flex-direction:column; box-shadow:0 12px 34px rgba(11,31,63,.3); }
    #bg-painel.aberto { display:flex; }
    .bg-cab { display:flex; align-items:center; gap:16px; padding:12px 40px; background:#fff; border-bottom:1px solid #D8DCE3; }
    .bg-abas { display:flex; gap:6px; flex:none; }
    .bg-abas button { font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; border:1px solid #C9CFD8; background:#fff; color:#0B1F3F;
      border-radius:16px; padding:7px 14px; cursor:pointer; white-space:nowrap; }
    .bg-abas button.ativo { background:#0B5CAD; border-color:#0B5CAD; color:#fff; }
    .bg-abas button:focus-visible, #bg-fechar:focus-visible, .bg-mais:focus-visible { outline:2px solid #0B5CAD; outline-offset:2px; }
    .bg-resumo { flex:1; min-width:0; font-size:14px; color:#5B6576; }
    .bg-resumo b { color:#0B1F3F; }
    #bg-fechar { border:none; background:none; font-size:28px; line-height:1; color:#5B6576; cursor:pointer; width:36px; height:36px; }
    .bg-corpo { flex:1; overflow-y:auto; padding:18px 40px 30px; display:grid; gap:16px; align-content:start;
      grid-template-columns:repeat(auto-fill, minmax(min(290px, 100%), 1fr)); overscroll-behavior:contain; }
    .bg-corpo .entrega-card { height:auto; }
    .bg-situacao { display:inline-block; margin-top:7px; font-size:10.5px; font-weight:700; text-transform:uppercase; letter-spacing:.3px;
      color:#5B6576; background:#F2F4F7; border-radius:9px; padding:3px 8px; }
    .bg-aviso { grid-column:1 / -1; text-align:center; color:#5B6576; font-size:15px; padding:34px 10px; }
    .bg-mais { grid-column:1 / -1; justify-self:center; font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; color:#0B5CAD; background:#fff;
      border:1px solid #0B5CAD; border-radius:18px; padding:10px 20px; cursor:pointer; }
    @media print { .bg-campo, #bg-painel { display:none !important; } }
"""

JS_BUSCA_HTML = JS_TECLADO + r"""
(function () {
  var campo = document.getElementById('bg-campo'), painel = document.getElementById('bg-painel');
  if (!campo || !painel) return;
  var entrada = document.getElementById('bg-entrada');
  var abas = painel.querySelector('.bg-abas'), resumo = painel.querySelector('.bg-resumo'), corpo = painel.querySelector('.bg-corpo');
  var emPe = window.matchMedia('__RETRATO__');
  var POR_VEZ = 60;

  function norm(t) { return String(t == null ? '' : t).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(); }
  function esc(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
  function jsonDe(el) { try { return el ? JSON.parse(el.textContent) : null; } catch (e) { return null; } }
  function descompactar(el) {
    if (!el || !window.DecompressionStream) return Promise.resolve(null);
    var b = atob(el.textContent.trim()), u = new Uint8Array(b.length);
    for (var i = 0; i < b.length; i++) u[i] = b.charCodeAt(i);
    return new Response(new Blob([u]).stream().pipeThrough(new DecompressionStream('gzip'))).json().catch(function () { return null; });
  }
  function indice(campos) { var c = {}; (campos || []).forEach(function (k, i) { c[k] = i; }); return c; }
  function moeda(v) {
    if (v >= 1e9) return 'R$ ' + (v / 1e9).toFixed(2).replace('.', ',') + ' BI';
    if (v >= 1e6) return 'R$ ' + (v / 1e6).toFixed(1).replace('.', ',') + ' MI';
    return 'R$ ' + Math.round(v).toLocaleString('pt-BR');
  }

  // ---- as duas bases, no mesmo formato ----
  var pac = jsonDe(document.getElementById('oc-dados'));
  var elMon = document.querySelector('.ra-qd-dados');
  var BASES = [];
  function ativo(seletor, chave) { var b = document.querySelector(seletor + ' button.ativo'); return (b && b.dataset[chave]) || ''; }
  if (pac && pac.acoes && pac.acoes.length) BASES.push({
    nome: 'PAC', itens: null,
    carregar: function () {
      var C = indice(pac.campos), F = jsonDe(document.getElementById('cl-fichas-dados'));
      this.itens = pac.acoes.map(function (a) {
        return { o: a[C.o], mun: a[C.mu], ex: a[C.ex], ds: a[C.ds], av: a[C.av], dt: a[C.dt], val: a[C.inv], v: a[C.v] || 0, fi: a[C.fi],
                 sit: a[C.st], g: a[C.g], se: a[C.se], st: a[C.st],
                 t: norm(a.join(' | ') + ' | ' + ((F && F.fichas[a[C.fi]]) || []).join(' | ')) };
      });
      return Promise.resolve();
    },
    recorte: function () {
      var g = ativo('#seletor-gestao', 'gestao'), se = ativo('#seletor-secretaria', 'secretaria'), st = ativo('#seletor-fase', 'fase');
      if (g === 'todas') g = '';
      return { passa: function (i) { return (!g || i.g === g) && (!se || i.se === se) && (!st || i.st === st); },
               rotulo: [g && norm(se) !== 'gestao ' + g && (g === 'federal' ? 'Gestão Federal' : 'Gestão Estadual'), se, st].filter(Boolean).join(' · ') };
    },
    abrir: function (fi) { if (window.clAbrirFicha) window.clAbrirFicha(+fi); }
  });
  if (elMon) BASES.push({
    nome: 'MONITORAMENTO', itens: null,
    carregar: function () {
      var eu = this;
      return Promise.all([descompactar(elMon), descompactar(document.querySelector('.ra-fichas-dados'))]).then(function (r) {
        var D = r[0] || { campos: [], acoes: [] }, F = r[1], C = indice(D.campos);
        eu.itens = D.acoes.map(function (a) {
          var f = F && F.linhas[String(a[C.fi])];
          return { o: a[C.nome], mun: a[C.mun], ex: a[C.ex], ds: a[C.ds], av: a[C.av], dt: a[C.pz] || 'A definir', val: a[C.val], v: a[C.vn] || 0,
                   fi: a[C.fi], sit: String(a[C.fs] || a[C.st] || '').replace(/^\d+\s*-\s*/, ''), ei: a[C.ei], fx: a[C.fx], ob: a[C.ob],
                   t: norm(a.join(' | ') + ' | ' + (f || []).join(' | ')) };
        });
      });
    },
    recorte: function () {
      var q = document.querySelector('.slide-monitoramento .ra-quadros'), d = q ? q.dataset : {};
      var fe = d.fe || '', fx = d.fx || '', fo = d.fo || '';
      return { passa: function (i) { return (!fe || i.ei === fe) && (!fx || i.fx === fx) && (!fo || i.ob === fo); },
               rotulo: [fx, fe, fo].filter(Boolean).join(' · ') };
    },
    abrir: function (fi) { if (window.raAbrirFicha) window.raAbrirFicha(fi); }
  });
  // Controle de Prazos (relatorio_prazos.partes_apresentacao): o clique abre a
  // ficha por cima da busca, sem trocar de página (igual ao PAC e ao MONITORAMENTO)
  var prz = window.PRZ_APRESENTACAO;
  if (prz && prz.itens.length) BASES.push({
    nome: 'PRAZOS', itens: null,
    carregar: function () {
      this.itens = prz.itens.map(function (x, n) {
        return { o: x.d, mun: [x.m, x.e, x.p].filter(Boolean).join(' · '), ex: x.r, ds: x.o, dt: x.data, val: x.sit, rot: ['Prazo', 'Situação'],
                 v: x.v || 0, ord: -n, fi: x.id, sit: x.a, orig: x, semAvanco: true,
                 t: norm([x.id, x.d, x.p, x.m, x.e, x.s, x.r, x.o, x.data, x.sit, x.a].join(' | ')) };
      });
      return Promise.resolve();
    },
    recorte: function () { return { passa: function (i) { return prz.passa(i.orig); }, rotulo: prz.rotulo() }; },
    abrir: function (fi) { prz.ficha(fi); }
  });
  if (!BASES.length) return;
  campo.hidden = false;
  var atual = 0, escolhida = 0, quantos = POR_VEZ, achados = [];

  // ---- onde o campo fica ----
  function slideAtivo() { return document.querySelector('.slide.ativo'); }
  window.posicionarBuscaGeral = function () {
    if (document.activeElement === entrada) {
      if (painel.classList.contains('aberto')) medirPainel();
      return;
    }
    var linha = !emPe.matches && slideAtivo() && slideAtivo().querySelector('.cabecalho .titulo-linha');
    var destino = linha || document.body;
    if (campo.parentNode !== destino) destino.appendChild(campo);
    if (painel.classList.contains('aberto')) medirPainel();
  };
  function medirPainel() {
    var s = slideAtivo(), cab = s && s.querySelector('.cabecalho'), r = document.documentElement.style;
    if (emPe.matches || !cab) { ['--bg-topo', '--bg-esq', '--bg-dir'].forEach(function (k) { r.setProperty(k, '0px'); }); return; }
    var c = cab.getBoundingClientRect();
    r.setProperty('--bg-topo', Math.max(0, Math.round(c.bottom)) + 'px');
    r.setProperty('--bg-esq', Math.max(0, Math.round(c.left)) + 'px');
    r.setProperty('--bg-dir', Math.max(0, Math.round(document.documentElement.clientWidth - c.right)) + 'px');
  }
  if (emPe.addEventListener) emPe.addEventListener('change', window.posicionarBuscaGeral);
  window.addEventListener('resize', window.posicionarBuscaGeral);

  // ---- resultado ----
  function gauge(v) {
    if (v == null) return '<div class="entrega-sem-gauge">Avanço<br>não<br>informado</div>';
    v = Math.max(0, Math.min(100, v));
    var arco = 'M 11.74 56.39 A 32.06 32.06 0 1 1 64.26 56.39', fim = '" fill="none" stroke-width="9.88" stroke-linecap="round" pathLength="100"';
    var txt = v >= 100 ? '100' : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace('.', ',')
      : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace('.', ',') : String(Math.round(v));
    return '<svg width="76" height="76" viewBox="0 0 76 76"><path d="' + arco + fim + ' stroke="#E9ECF2"></path>'
      + (v > 0.5 ? '<path d="' + arco + fim + ' stroke="#2E7D32" stroke-dasharray="' + v.toFixed(1) + ' 200"></path>' : '')
      + '<text x="38" y="43.8" text-anchor="middle" font-size="16" font-weight="900" fill="#0B1F3F">' + txt + '%</text></svg>';
  }
  function card(i) {
    return '<div class="entrega-card" role="button" tabindex="0" data-bg-ficha="' + esc(i.fi) + '" title="Clique para ver a ficha da ação">'
      + '<div class="entrega-topo"><div class="entrega-identificacao"><div class="entrega-objeto">' + esc(i.o) + '</div>'
      + '<div class="entrega-municipio">' + esc(i.mun || 'Município não informado') + '</div>'
      + (i.ex ? '<div class="entrega-executor">' + esc(i.ex) + '</div>' : '')
      + (i.sit ? '<span class="bg-situacao">' + esc(i.sit) + '</span>' : '')
      + '</div>' + (i.semAvanco ? '' : '<div class="entrega-gauge">' + gauge(i.av) + '</div>') + '</div>'
      + (i.ds ? '<div class="entrega-descricao">' + esc(i.ds) + '</div>' : '')
      + '<div class="entrega-rodape"><div><div class="entrega-destaque-rotulo">' + (i.rot ? i.rot[0] : 'Conclusão prevista') + '</div>'
      + '<div class="entrega-destaque-valor">' + esc(i.dt) + '</div></div><div><div class="entrega-destaque-rotulo">' + (i.rot ? i.rot[1] : 'Investimento') + '</div>'
      + '<div class="entrega-destaque-valor entrega-destaque-investimento">' + esc(i.val) + '</div></div></div></div>';
  }
  function filtrar(base, termos) {
    var r = base.recorte();
    return (base.itens || []).filter(function (i) {
      return r.passa(i) && termos.every(function (p) { return i.t.indexOf(p) !== -1; });
    }).sort(function (a, b) { return a.ord != null ? b.ord - a.ord : b.v - a.v; });
  }
  function plural(n) { return n.toLocaleString('pt-BR') + (n === 1 ? ' ação' : ' ações'); }
  function desenhar() {
    var base = BASES[atual], lista = achados[atual] || [], r = base.recorte();
    abas.innerHTML = BASES.map(function (b, i) {
      return '<button type="button" role="tab" data-i="' + i + '" aria-selected="' + (i === atual) + '"' + (i === atual ? ' class="ativo"' : '') + '>'
        + b.nome + ' (' + (achados[i] || []).length.toLocaleString('pt-BR') + ')</button>';
    }).join('');
    // três abas não cabem em pé: a ativa vem para a parte visível
    var at = abas.querySelector('.ativo');
    if (at) abas.scrollLeft = at.offsetLeft - abas.offsetLeft - 40;
    var total = lista.reduce(function (s, i) { return s + i.v; }, 0);
    resumo.innerHTML = lista.length ? '<b>' + plural(lista.length) + '</b>' + (total ? ' · ' + moeda(total) : '') + (r.rotulo ? ' · filtros: ' + esc(r.rotulo) : '')
      : (r.rotulo ? 'filtros: ' + esc(r.rotulo) : '');
    corpo.innerHTML = lista.slice(0, quantos).map(card).join('')
      + (lista.length > quantos ? '<button type="button" class="bg-mais">Mostrar mais ' + Math.min(POR_VEZ, lista.length - quantos) + ' (faltam '
        + (lista.length - quantos).toLocaleString('pt-BR') + ')</button>' : '')
      + (lista.length ? '' : '<div class="bg-aviso">Nenhuma ação com “' + esc(entrada.value.trim()) + '” ' + (r.rotulo ? 'nos filtros escolhidos.' : 'nesta base.') + '</div>');
  }
  function fechar(limpar) {
    painel.classList.remove('aberto');
    document.body.classList.remove('buscando');
    if (limpar) { entrada.value = ''; campo.classList.remove('ativo'); }
  }
  var pronto = null;
  function preparar() {
    if (!pronto) pronto = Promise.all(BASES.map(function (b) { return b.carregar(); }));
    return pronto;
  }
  function buscar(trocarAba) {
    var termos = norm(entrada.value).split(/\s+/).filter(Boolean);
    campo.classList.toggle('ativo', !!entrada.value);
    if (!termos.length) { fechar(false); return; }
    medirPainel();
    if (!painel.classList.contains('aberto')) {
      var s = slideAtivo(), c = s ? s.classList : null;
      var daPagina = c && c.contains('slide-monitoramento') ? 'MONITORAMENTO' : c && c.contains('slide-prazos') ? 'PRAZOS' : 'PAC';
      escolhida = Math.max(0, BASES.findIndex(function (b) { return b.nome === daPagina; }));
      atual = escolhida; corpo.innerHTML = '<div class="bg-aviso">Buscando…</div>'; resumo.textContent = ''; abas.innerHTML = '';
    }
    painel.classList.add('aberto');
    document.body.classList.add('buscando');
    preparar().then(function () {
      if (!painel.classList.contains('aberto')) return;
      achados = BASES.map(function (b) { return filtrar(b, termos); });
      // nada na base escolhida e a outra tem: mostra a que tem (a cada termo
      // digitado parte-se de novo da escolhida)
      if (trocarAba) atual = escolhida;
      if (trocarAba && !achados[atual].length) {
        var outra = achados.findIndex(function (l) { return l.length; });
        if (outra >= 0) atual = outra;
      }
      quantos = POR_VEZ; desenhar(); corpo.scrollTop = 0;
    });
  }

  // ---- eventos (as teclas do campo não viram o slide) ----
  var espera = null;
  entrada.addEventListener('input', function () { clearTimeout(espera); campo.classList.toggle('ativo', !!entrada.value); espera = setTimeout(function () { buscar(true); }, 180); });
  entrada.addEventListener('focus', function () {
    setTimeout(preparar, 30);
    if (entrada.value.trim() && !painel.classList.contains('aberto')) buscar(false);
  });
  entrada.addEventListener('blur', function () {
    setTimeout(window.posicionarBuscaGeral, 150);
  });
  document.getElementById('bg-limpar').addEventListener('click', function () { fechar(true); entrada.focus(); });
  document.getElementById('bg-fechar').addEventListener('click', function () { fechar(true); });
  painel.addEventListener('click', function (ev) {
    ev.stopPropagation();
    var aba = ev.target.closest('.bg-abas button'), c = ev.target.closest('[data-bg-ficha]');
    if (aba) { atual = escolhida = +aba.dataset.i; quantos = POR_VEZ; desenhar(); corpo.scrollTop = 0; }
    else if (ev.target.closest('.bg-mais')) { quantos += POR_VEZ; desenhar(); }
    else if (c && c.dataset.bgFicha !== '') BASES[atual].abrir(c.dataset.bgFicha);
  });
  // arrastar o dedo aqui rola a lista, não troca de slide
  [campo, painel].forEach(function (el) {
    ['touchstart', 'touchend'].forEach(function (t) { el.addEventListener(t, function (ev) { ev.stopPropagation(); }, { passive: true }); });
  });
  // com uma ficha aberta o Esc fecha só ela e volta-se aos cards da busca
  var FICHAS = '.cl-ficha-fundo.aberta, #ra-ficha-fundo.aberta, #pz-ficha-fundo.aberta';
  window.addEventListener('keydown', function (ev) {
    var noCampo = ev.target === entrada, aberto = painel.classList.contains('aberto');
    if ((!noCampo && !aberto) || document.querySelector(FICHAS)) return;
    ev.stopImmediatePropagation();
    if (ev.key === 'Escape') { ev.preventDefault(); if (noCampo && !aberto) entrada.blur(); fechar(true); }
    else if (ev.key === 'Enter' && noCampo) { clearTimeout(espera); buscar(true); if (emPe.matches) entrada.blur(); }
    else if ((ev.key === 'Enter' || ev.key === ' ') && ev.target.dataset && ev.target.dataset.bgFicha) {
      ev.preventDefault(); BASES[atual].abrir(ev.target.dataset.bgFicha);
    }
  }, true);
  window.posicionarBuscaGeral();
})();
""".replace("__RETRATO__", MEDIA_RETRATO)


CSS_APRESENTACAO = _midias("""
/* ===== Apresentação no celular (15/12/2026) ===== */
@MOBILE {
  html { -webkit-text-size-adjust:100%; }
  #bg-entrada, .cards-busca input, .cards-busca select { font-size:16px !important; }
  /* cada página ocupa a tela toda e rola por dentro */
  .slide.ativo { inset:0; margin:0; width:auto; height:auto; max-width:none; max-height:none; aspect-ratio:unset; border-radius:0;
    box-shadow:none; overflow-y:auto; overflow-x:hidden; -webkit-overflow-scrolling:touch; }
  .slide .cabecalho, .slide-continua.ativo.topo-compacto .cabecalho { padding:9px 12px 8px; padding-left:calc(12px + env(safe-area-inset-left));
    padding-right:calc(12px + env(safe-area-inset-right)); }
  .slide.ativo .cabecalho { position:sticky; top:0; z-index:20; }
  .slide .cabecalho .titulo, .slide-continua.ativo.topo-compacto .cabecalho .titulo { font-size:17px; line-height:1.2; gap:10px; min-width:0; }
  .cabecalho .titulo-linha { padding-right:0 !important; gap:6px 10px; }
  .slide .cabecalho .logo-pac, .slide-continua.ativo.topo-compacto .cabecalho .logo-pac { height:24px; width:56px; flex:none; }
  .cabecalho .governo { display:none; }
  .cabecalho .subtitulo { font-size:12px; margin-top:2px; }
  .cabecalho .base-atualizada { font-size:11px; }
  .chip-filtro { font-size:11px; padding:3px 9px; }
  .conteudo { padding:16px 12px calc(84px + env(safe-area-inset-bottom)) !important; padding-left:calc(12px + env(safe-area-inset-left)) !important;
    padding-right:calc(12px + env(safe-area-inset-right)) !important; }
  .slide .rodape { display:none; }

  /* botões: filtros embaixo, ao alcance do polegar; PDF junto */
  .btn-filtros { left:auto; top:auto; right:calc(12px + env(safe-area-inset-right)); width:48px; height:48px;
    bottom:calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); }
  .btn-gerar-pdf { left:auto; top:auto; right:calc(16px + env(safe-area-inset-right)); bottom:calc(70px + env(safe-area-inset-bottom)); width:40px; height:40px; }
  #nav-carrossel { bottom:calc(74px + env(safe-area-inset-bottom)); }
  #nav-carrossel span + span { display:none; }
  .nav-seta { width:40px; height:64px; }
  #painel-filtros-pac, .sel-recorte { width:min(300px, 84vw); padding-top:16px !important; padding-bottom:calc(84px + env(safe-area-inset-bottom)) !important; height:100%; }
  body.buscando .btn-filtros, body.buscando .btn-gerar-pdf, body.buscando .nav-seta, body.buscando #nav-carrossel { display:none; }

  /* janelas de cards e de ficha: tela inteira */
  .cl-ficha-fundo, #oc-fundo, #ra-oc-fundo, #ra-ficha-fundo { padding:0 !important; }
  .cl-ficha-janela, #oc-fundo .cl-ficha-janela, #ra-oc-fundo .ra-oc-janela, #ra-ficha-fundo .ra-ficha-janela { width:100% !important; max-width:none !important;
    height:100%; max-height:100% !important; border-radius:0 !important; }
  .cl-ficha-topo, #ra-oc-fundo .ra-oc-topo, #ra-ficha-fundo .ra-ficha-topo { padding:12px 14px !important; flex-wrap:wrap; gap:8px; align-items:center; }
  .cl-ficha-topo > div:first-child, #ra-oc-fundo .ra-oc-topo > div:first-child, #ra-ficha-fundo .ra-ficha-titulo { flex:1 1 0; min-width:0; }
  .cl-ficha-titulo, #ra-ficha-fundo .ra-ficha-titulo, #ra-oc-fundo .ra-oc-titulo { font-size:17px !important; }
  .cl-ficha-fechar, .ra-oc-fechar, .ra-ficha-fechar { order:1; width:40px; height:40px; }
  .cl-ficha-corpo, #ra-ficha-fundo .ra-ficha-corpo { padding:12px 12px 30px !important; }
  #oc-corpo, #ra-oc-fundo .ra-oc-corpo { padding:12px 12px 30px !important; grid-template-columns:repeat(auto-fill, minmax(min(280px, 100%), 1fr)) !important; }
  .cl-ficha-campos { grid-template-columns:repeat(auto-fill, minmax(140px, 1fr)); gap:10px 14px; }
__FICHA__
  /* resultado da busca */
  .bg-cab { padding:8px 12px; gap:8px 12px; flex-wrap:wrap; }
  .bg-corpo { padding:12px 12px calc(84px + env(safe-area-inset-bottom)); gap:12px; }
  .grade-entrega { grid-template-columns:repeat(auto-fill, minmax(min(270px, 100%), 1fr)); gap:12px; }

  /* conteúdo */
  .comp-conteudo, .fase-detalhe, .detalhamento-fontes, .composicao-fase { max-width:100%; overflow-x:auto; }
  table.pac-tabela, .composicao-fase table.pac-tabela, .visao-geral table.pac-tabela { min-width:600px; font-size:14px; }
  .composicao-fase table.pac-tabela th, .visao-geral table.pac-tabela th { font-size:12px; }
  .fase-card { padding:14px; }
  .cartoes-pendencia, .linha-sintese { flex-wrap:wrap; }
  .barra-linha { flex-wrap:wrap; gap:6px 12px; }
  .entrega-semestre-stats { flex-wrap:wrap; gap:14px 28px; }
  .entrega-panorama-corpo, .entrega-mapa-conteudo { flex-wrap:wrap; gap:16px; }
  .entrega-mapa-svg { width:100%; max-width:360px; }
  .entrega-tl { max-width:100%; }
  .vgd-card { padding:14px 12px; }
  .vgd-pizza { width:118px; height:118px; }
  .vgd-pizza-wrap { gap:14px; }
  .vgd-barras:has(.vgd-col:nth-child(9)) { justify-content:flex-start; overflow-x:auto; overflow-y:hidden; }
  .vgd-barras:has(.vgd-col:nth-child(9)) .vgd-col { flex:0 0 40px; }
  .cl-legenda { flex-wrap:wrap; gap:6px 16px; }

  /* Ações em Monitoramento */
  .slide .mon-ra section { padding:14px 12px; }
  .slide .mon-ra .ra-conc-graf { overflow-x:auto; padding-bottom:4px; }
  .slide .mon-ra .ra-conc-col { flex:1 0 58px; }
  .slide .mon-ra .card-nota { padding-left:0; overflow-wrap:anywhere; }
}

@RETRATO {
  /* BUSCA flutuante embaixo, ao lado do botão de filtros */
  body > .bg-campo, body > .bg-campo:not(:focus-within) { display:block; position:fixed; z-index:1045; margin:0; min-width:0; max-width:none; left:calc(12px + env(safe-area-inset-left));
    right:calc(70px + env(safe-area-inset-right)); bottom:calc(12px + env(safe-area-inset-bottom) + var(--teclado, 0px)); }
  #bg-entrada { height:48px; border-radius:24px; padding:0 46px 0 44px; background-position:17px center; border-color:#8C97A8;
    box-shadow:0 6px 20px rgba(11,31,63,.35); }
  #bg-limpar { width:42px; height:42px; font-size:26px; }
  body.buscando > .bg-campo { right:calc(12px + env(safe-area-inset-right)); }
  body.filtros-abertos > .bg-campo { display:none; }
  .bg-abas { order:1; flex:1 1 0; min-width:0; overflow-x:auto; scrollbar-width:none; gap:5px; }
  .bg-abas button { padding:8px 9px; font-size:11.5px; }
  #bg-fechar { order:2; margin-left:auto; }
  .bg-resumo { order:3; flex:1 1 100%; font-size:13px; }

  /* capa */
  .slide-capa .capa-faixa { height:auto; padding:14px 16px; gap:12px; }
  .slide-capa .capa-sigla { font-size:24px; }
  .slide-capa .capa-coord { font-size:11px; }
  .slide-capa .capa-governo { font-size:11.5px; }
  .slide-capa .capa-corpo { left:20px; right:20px; top:36%; }
  .slide-capa .capa-titulo { font-size:clamp(24px, 8.4vw, 60px); white-space:normal; line-height:1.08; }
  .slide-capa .capa-pagina { bottom:78px; right:72px; }

  /* organograma e fluxo: uma coluna */
  .og-direcao { flex-direction:column; gap:8px; }
  .og-geral { min-width:0; }
  .og-total { position:static; text-align:center; }
  .og-ramos { display:none; }
  .og-colunas { grid-template-columns:minmax(0, 1fr); margin-top:12px; gap:12px; }
  .og-subs { grid-template-columns:minmax(0, 1fr); }
  .fx-coords { grid-template-columns:minmax(0, 1fr); gap:12px; }
  .fx-ferramentas { grid-template-columns:minmax(0, 1fr); gap:12px; }
  .fx-setas { display:none; }
  .fx-ferr-cab { width:auto; margin:14px 0 12px; }

  .vgd-destaque { gap:10px; }
  .vgd-destaque-valor { font-size:44px; }
  .vgd-destaque-qtd { padding-left:14px; }
  .vgd-destaque-qtd .vgd-destaque-valor { font-size:34px; }
  .vgd-grade, .vgd-kpis { grid-template-columns:minmax(0, 1fr); gap:14px; }
  .slide .mon-ra .destaque { gap:10px 20px; }
  .slide .mon-ra .destaque-valor { font-size:clamp(32px, 11.5vw, 60px); }
  .slide .mon-ra .destaque-qtd { padding-left:14px; }
  .slide .mon-ra .destaque-qtd .destaque-valor { font-size:34px; }
  .slide .mon-ra .quadro th:first-child, .slide .mon-ra .quadro td:first-child { min-width:104px; }
  .duas-colunas, .duas-colunas-desiguais, .tres-colunas, .cl-grade { grid-template-columns:minmax(0, 1fr); gap:12px; }
  .entrega-panorama-corpo.sem-mapa .entrega-panorama-stats { display:grid; grid-template-columns:repeat(2, minmax(0, 1fr)); gap:14px; }
  .entrega-panorama-stat-valor { font-size:24px; }
  .entrega-semestre-stat-valor { font-size:26px; }
__VISAO_GERAL__
  .cartoes-grade.cl-kpis { grid-template-columns:repeat(2, minmax(0, 1fr)); margin-top:0; }
  .cl-kpis .cs-num { font-size:30px; padding:8px 12px 0; }
  .cl-kpis .cs-rotulo { font-size:12px; padding:4px 12px 10px; }
  .cl-ficha-topo .cards-busca, #ra-oc-fundo .cards-busca { order:2; flex:1 1 100%; margin:0; flex-wrap:wrap; }
  .cards-busca .cards-busca-campo { flex:1 1 130px; min-width:0; }
  .cards-busca input { width:100% !important; max-width:none !important; }
  .cards-busca select { flex:1 1 130px; min-width:0; max-width:none !important; }
}

@PAISAGEM {
  .cabecalho .subtitulo, .cabecalho .base-atualizada { display:none; }
  .slide .cabecalho { padding-top:6px; padding-bottom:6px; }
  .cabecalho .titulo-linha { flex-wrap:nowrap; }
  .slide .cabecalho .titulo { font-size:15px; }
  .bg-campo { max-width:260px; }
  .btn-gerar-pdf { right:calc(68px + env(safe-area-inset-right)); bottom:calc(16px + env(safe-area-inset-bottom)); }
  #nav-carrossel { bottom:12px; }
  .chips-filtro { flex-wrap:nowrap; overflow:hidden; }
  .bg-corpo { padding-bottom:16px; }
  .bg-cab { flex-wrap:nowrap; padding:4px 12px; }

  .slide-capa .capa-titulo { font-size:clamp(30px, 5.2vw, 60px); }
  .slide-capa .capa-pagina { right:124px; }
  .slide-capa .capa-faixa { height:auto; padding:8px 20px; }
  .slide-capa .capa-sigla { font-size:22px; }
  .slide-capa .capa-coord, .slide-capa .capa-governo { font-size:11px; }

  .og-colunas { gap:10px; grid-template-columns:repeat(3, minmax(0, 1fr)); }
  .og-ramos { grid-template-columns:repeat(3, minmax(0, 1fr)); }
  .og-subs { grid-template-columns:minmax(0, 1fr); }
  .og-geral { min-width:0; }
  .og-total { position:static; align-self:flex-end; }
  .fx-coords { gap:16px; }
  .fx-ferramentas { gap:12px; }
  .fx-setas { display:none; }
  .fx-ferr-cab { margin:12px auto; font-size:16px; }

  .vgd-destaque-valor { font-size:44px; }
  .vgd-destaque-qtd .vgd-destaque-valor { font-size:34px; }
  .vgd-grade { grid-template-columns:repeat(2, minmax(0, 1fr)); gap:12px; }
  .visao-geral .vg-topo .valor-principal { font-size:34px; white-space:nowrap; }
  .visao-geral .vg-termos .valor-principal { font-size:26px; }
  .vg-termos { gap:24px; }
  .cl-grade { grid-template-columns:repeat(2, minmax(0, 1fr)); }
  .fase-cards { grid-template-columns:repeat(2, minmax(0, 1fr)); }
  .comp-cards { grid-template-columns:repeat(3, minmax(0, 1fr)); }
  .entrega-panorama-stat-valor { font-size:24px; }
}
""").replace("__VISAO_GERAL__", _CSS_VISAO_GERAL_RETRATO).replace("__FICHA__", _CSS_FICHA)

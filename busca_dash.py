# -*- coding: utf-8 -*-
"""Busca geral dos dashes em cards, como na Apresentação em HTML.

Pedido do usuário em 27/12/2026: "preciso que campo de busca do dash tenha o
mesmo comportamento do campo de busca do html". Decisão dele no mesmo dia:
cards + filtro. Digitar no campo de busca de qualquer dash (PAC,
MONITORAMENTO ou PRAZOS) abre, logo abaixo do cabeçalho, os cards das ações
que têm TODAS as palavras digitadas, com uma aba por base e a quantidade de
cada uma (igual à busca do HTML, interface_mobile.JS_BUSCA_HTML). Cada base
respeita os demais filtros do seu dash. O clique no card abre a ficha por
cima dos cards, e fechar a ficha volta a eles. O botão FILTRAR O DASH aplica
a busca como filtro do dash da aba escolhida (o comportamento de antes:
gráficos, números e relatórios só com essas ações).

Enquanto os cards estão abertos, o campo mostra o que está sendo digitado;
ao fechá-los (×, Esc ou troca de base) volta a mostrar a busca aplicada ao
dash. Apagar todo o texto ou clicar no × do campo tira o filtro, como antes.

Os cards vêm do servidor (busca_dash_pac / busca_dash_mon, de
"CGAPE - BALANÇO PAC.py") em páginas de 60; os do Controle de Prazos, dos
dados que o dash de lá já tem (window.przBuscaGeral, controle_prazos.py).
"""

from interface_mobile import MEDIA_RETRATO, _midias

CSS = _midias("""
<style>
/* ===== Busca geral do dash em cards (busca_dash.py, 27/12/2026) ===== */
/* z-index 3, logo abaixo do cabeçalho do dash (z-index 4): no celular o campo
   de busca flutuante mora dentro dele e precisa ficar por cima dos cards */
#bgd-painel { display:none; position:fixed; left:0; right:0; bottom:0; top:var(--bgd-topo, 80px); z-index:3;
  background:var(--cor-fundo); color:var(--cor-texto-primario); flex-direction:column;
  border-top:2px solid var(--cor-acento-teal); box-shadow:0 12px 34px rgba(0,0,0,.35); }
#bgd-painel.aberto { display:flex; }
/* botão de filtros e índice lateral do dash ficam por cima de tudo: somem durante a busca */
body.bgd-buscando #fab-filtros, body.bgd-buscando .preview-nav-rapida { display:none !important; }
/* cores de alerta dos PRAZOS (as de #prz-overlay, controle_prazos.py): os cards
   de lá também aparecem na busca feita nos outros dashes */
#bgd-painel { --prz-venc:#C62828; --prz-crit:#E65100; --prz-aten:#C99400; --prz-ok:#2E7D32; --prz-sem:#8C97A6; --prz-concl:#0B5CAD; }
html[data-tema="escuro"] #bgd-painel { --prz-venc:#EF5350; --prz-crit:#FF8A3D; --prz-aten:#F2C14E; --prz-ok:#4CAF50;
  --prz-sem:#8D9CB2; --prz-concl:#5B9BE6; }
.bgd-cab { display:flex; align-items:center; flex-wrap:wrap; gap:10px 14px; padding:10px 22px;
  background:var(--cor-card); border-bottom:1px solid var(--cor-card-elevado); }
.bgd-abas { display:flex; gap:6px; flex:none; max-width:100%; overflow-x:auto; scrollbar-width:none; }
.bgd-abas::-webkit-scrollbar { display:none; }
.bgd-abas button { font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; border:1px solid var(--cor-card-elevado); background:transparent;
  color:var(--cor-texto-primario); border-radius:16px; padding:7px 14px; cursor:pointer; white-space:nowrap; }
.bgd-abas button:hover { border-color:var(--cor-texto-secundario); }
.bgd-abas button.ativo { background:var(--cor-acento-teal); border-color:var(--cor-acento-teal); color:#fff; }
.bgd-resumo { flex:1 1 200px; min-width:0; font-size:13.5px; color:var(--cor-texto-secundario); }
.bgd-resumo b { color:var(--cor-texto-primario); }
.bgd-filtrar { font:700 12.5px 'Roboto','Segoe UI',Arial,sans-serif; letter-spacing:.3px; border:1px solid var(--cor-acento-teal);
  color:var(--cor-acento-teal-texto); background:transparent; border-radius:8px; padding:8px 12px; cursor:pointer; white-space:nowrap; }
.bgd-filtrar:hover:not(:disabled) { background:var(--cor-acento-teal); color:#fff; }
.bgd-filtrar:disabled { opacity:.45; cursor:default; }
.bgd-fechar { border:none; background:none; font-size:28px; line-height:1; color:var(--cor-texto-secundario); cursor:pointer;
  width:36px; height:36px; flex:none; }
.bgd-fechar:hover { color:var(--cor-texto-primario); }
.bgd-abas button:focus-visible, .bgd-filtrar:focus-visible, .bgd-fechar:focus-visible, .bgd-mais:focus-visible {
  outline:2px solid var(--cor-acento-teal); outline-offset:2px; }
.bgd-corpo { flex:1; overflow-y:auto; padding:18px 22px 28px; display:grid; gap:16px; align-content:start;
  grid-template-columns:repeat(auto-fill, minmax(min(280px, 100%), 1fr)); overscroll-behavior:contain; }
.bgd-situacao { display:inline-block; margin-top:7px; font-size:10.5px; font-weight:700; text-transform:uppercase; letter-spacing:.3px;
  color:var(--cor-texto-secundario); background:var(--cor-card-elevado); border-radius:9px; padding:3px 8px; }
.bgd-card .bgd-alerta { font-size:14px; white-space:normal; text-align:right; }
.bgd-aviso { grid-column:1 / -1; text-align:center; color:var(--cor-texto-secundario); font-size:15px; padding:34px 10px; }
.bgd-mais { grid-column:1 / -1; justify-self:center; font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; color:var(--cor-acento-teal-texto);
  background:var(--cor-card); border:1px solid var(--cor-acento-teal); border-radius:18px; padding:10px 20px; cursor:pointer; }
@MOBILE {
  .bgd-cab { padding:8px 12px; gap:8px 10px; }
  .bgd-abas { order:1; flex:1 1 100%; }
  .bgd-resumo { order:2; flex:1 1 0; font-size:12.5px; }
  .bgd-filtrar { order:3; padding:7px 10px; font-size:12px; }
  .bgd-filtrar-base { display:none; }
  .bgd-fechar { order:4; }
  .bgd-corpo { padding:12px 12px calc(96px + env(safe-area-inset-bottom)); gap:12px; }
}
@media print { #bgd-painel { display:none !important; } }
</style>
""")

JS = "<script>" + r"""
(function () {
  var CAMPOS = { PAC: "dash-busca-geral-campo", MON: "raBuscaGeral", PRZ: "przBuscaGeral" };
  var LIMPAR = { "dash-busca-geral-limpar": 1, "raBuscaGeralLimpar": 1, "przBuscaGeralLimpar": 1 };
  var POR_VEZ = 60;
  var emPe = window.matchMedia("__RETRATO__");
  if (!document.getElementById(CAMPOS.PAC) && !document.getElementById(CAMPOS.MON)) return;

  function norm(t) { return String(t == null ? "" : t).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase(); }
  function esc(t) { return String(t == null ? "" : t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;"); }
  function moeda(v) {
    if (typeof window.formatarMiBi === "function") return window.formatarMiBi(v || 0);
    if (v >= 1e9) return "R$ " + (v / 1e9).toFixed(2).replace(".", ",") + " Bi";
    if (v >= 1e6) return "R$ " + (v / 1e6).toFixed(1).replace(".", ",") + " Mi";
    return "R$ " + Math.round(v || 0).toLocaleString("pt-BR");
  }
  function indice(campos) { var c = {}; (campos || []).forEach(function (k, i) { c[k] = i; }); return c; }
  function campoDe(b) { return document.getElementById(CAMPOS[b]); }
  function baseDoCampo(el) {
    if (!el || !el.id) return null;
    for (var b in CAMPOS) if (CAMPOS[b] === el.id) return b;
    return null;
  }
  function api(nome) {
    var args = Array.prototype.slice.call(arguments, 1);
    return Promise.resolve(window.chamarAPI.apply(null, [nome].concat(args)));
  }

  // ---- texto aplicado como filtro em cada dash (o que o campo mostra com os cards fechados) ----
  var aplicadoPac = (campoDe("PAC") || {}).value || "";
  function aplicado(b) {
    if (b === "MON") return window.raBuscaGeralAtual ? window.raBuscaGeralAtual() : "";
    if (b === "PRZ") return window.przBuscaAtual ? window.przBuscaAtual() : "";
    return aplicadoPac;
  }
  function restaurarCampo(b) {
    var c = campoDe(b);
    if (!c) return;
    c.value = aplicado(b);
    c.parentNode.classList.toggle("ativo", !!c.value.trim());
  }
  function aplicarFiltro(b, texto) {
    texto = String(texto || "");
    if (b === "PAC") { aplicadoPac = texto; if (window.pacAplicarBusca) window.pacAplicarBusca(texto); }
    else if (b === "MON") { if (window.raAplicarBuscaGeral) window.raAplicarBuscaGeral(texto); }
    else if (window.przDefinirBusca) window.przDefinirBusca(texto);
    restaurarCampo(b);
    if (window.agendarContadoresBase) window.agendarContadoresBase();
  }

  // Enquanto se digita no campo do PAC (texto ainda não aplicado), o dash e os
  // relatórios continuam com a busca aplicada.
  var montarOriginal = typeof window.montarFiltrosAtuais === "function" ? window.montarFiltrosAtuais : null;
  if (montarOriginal) {
    window.montarFiltrosAtuais = function () {
      var f = montarOriginal.apply(this, arguments), c = campoDe("PAC");
      if (f && c && c.value !== aplicadoPac && (aberto || document.activeElement === c)) f.BUSCA = aplicadoPac;
      return f;
    };
  }
  var FORA_PAC = { BUSCA: 1, COLUNAS_DETALHAMENTO: 1, FINANCEIRO_DETALHADO: 1, MONITORAMENTO: 1, PRAZOS: 1 };
  function temValor(v) { return Array.isArray(v) ? v.length > 0 : (v && typeof v === "object") ? Object.keys(v).length > 0 : !!v; }

  // ---- as três bases, no mesmo formato de card ----
  function basesDisponiveis() {
    var lista = [];
    if (campoDe("PAC") && montarOriginal) lista.push({
      chave: "PAC", nome: "PAC",
      pedir: function (texto, limite) {
        var f = montarOriginal(); f.BUSCA = texto;
        var filtros = Object.keys(f).some(function (k) { return !FORA_PAC[k] && temValor(f[k]); });
        return api("busca_dash_pac", f, limite).then(function (r) {
          if (!r || !r.ok) throw new Error((r && (r.erro || r.mensagem)) || "sem resposta");
          return { n: r.n, total: r.total, filtros: filtros, itens: r.acoes.map(function (a) {
            return { o: a.o, mun: a.mu, ex: a.ex, ds: a.ds, av: a.av, sit: a.st, lk: a.lk, dt: a.dt, val: moeda(a.v),
                     rot: ["Conclusão prevista (" + (a.fase ? "fase" : "atual") + ")", "Investimento"],
                     abrir: function () { if (typeof window.abrirFicha === "function") window.abrirFicha(a.ficha || {}); } };
          }) };
        });
      }
    });
    if (campoDe("MON") && window.raFiltrosSemBusca) lista.push({
      chave: "MON", nome: "MONITORAMENTO",
      pedir: function (texto, limite) {
        var f = window.raFiltrosSemBusca(), filtros = Object.keys(f).some(function (k) { return temValor(f[k]); });
        f.busca = texto;
        return api("busca_dash_mon", f, limite).then(function (r) {
          if (!r || !r.ok) throw new Error((r && (r.mensagem || r.erro)) || "sem resposta");
          var C = indice(r.campos);
          return { n: r.n, total: r.total, filtros: filtros, itens: r.acoes.map(function (a) {
            return { o: a[C.nome], mun: a[C.mun], ex: a[C.ex], ds: a[C.ds], av: a[C.av], sit: a[C.st], dt: a[C.pz] || "A definir",
                     val: a[C.val], rot: ["Conclusão prevista", a[C.orc] ? "Orçamento*" : "Investimento"],
                     abrir: function () { if (window.raAbrirFichaDash) window.raAbrirFichaDash(a[C.fi]); } };
          }) };
        });
      }
    });
    if (campoDe("PRZ") && window.przBuscaGeral) lista.push({
      chave: "PRZ", nome: "PRAZOS",
      pedir: function (texto, limite) {
        return Promise.resolve(window.przGarantirCarga ? window.przGarantirCarga() : null).then(function () {
          var todos = window.przBuscaGeral(texto);
          return { n: todos.length, total: todos.reduce(function (s, x) { return s + x.v; }, 0),
                   filtros: window.przTemFiltros ? window.przTemFiltros() : false,
                   itens: todos.slice(0, limite).map(function (x) {
            return { o: x.o, mun: x.mun, ex: x.ex, ds: x.ds, sit: x.sit, dt: x.dt, val: x.val, rot: x.rot, cor: x.cor, semAvanco: true,
                     abrir: function () {
                       if (window.przAbrirFichaBusca) window.przAbrirFichaBusca(x.id);
                       else if (window.abrirFichaLivre && window.przFichaHtml) window.abrirFichaLivre("Ficha · Controle de Prazos", window.przFichaHtml(x.id));
                     } };
          }) };
        });
      }
    });
    return lista;
  }

  // ---- painel ----
  var painel = document.createElement("div");
  painel.id = "bgd-painel";
  painel.setAttribute("role", "dialog");
  painel.setAttribute("aria-label", "Resultado da busca");
  painel.innerHTML = '<div class="bgd-cab"><div class="bgd-abas" role="tablist"></div><div class="bgd-resumo" role="status"></div>'
    + '<button type="button" class="bgd-filtrar">FILTRAR O DASH<span class="bgd-filtrar-base"></span></button>'
    + '<button type="button" class="bgd-fechar" title="Fechar a busca (Esc)" aria-label="Fechar a busca">×</button></div>'
    + '<div class="bgd-corpo"></div>';
  document.body.appendChild(painel);
  var abas = painel.querySelector(".bgd-abas"), resumo = painel.querySelector(".bgd-resumo");
  var corpo = painel.querySelector(".bgd-corpo"), botaoFiltrar = painel.querySelector(".bgd-filtrar");

  var aberto = false, baseCampo = "PAC", texto = "", BASES = [], res = [], atual = 0, escolhida = 0, pedido = 0, espera = null;

  function medir() {
    var c = campoDe(baseCampo), cab = c && c.closest(".modal-titulo, .ra-cabecalho");
    var topo = cab ? Math.max(0, Math.round(cab.getBoundingClientRect().bottom)) : 0;
    painel.style.setProperty("--bgd-topo", topo + "px");
  }
  function posicionar() {
    // dentro da janela do dash: o campo flutuante do celular (z-index 60 lá
    // dentro) fica por cima dos cards, e as fichas (no <body>) por cima de tudo
    var c = campoDe(baseCampo), host = (c && c.closest("#preview-overlay, #ra-overlay, #prz-overlay")) || document.body;
    if (painel.parentNode !== host) host.appendChild(painel);
    medir();
  }
  window.addEventListener("resize", function () { if (aberto) medir(); });

  function gauge(v) {
    if (v == null) return '<div class="cards-sem-gauge">Avanço<br>não<br>informado</div>';
    v = Math.max(0, Math.min(100, v));
    var arco = "M 11.74 56.39 A 32.06 32.06 0 1 1 64.26 56.39";
    var txt = v >= 100 ? "100" : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace(".", ",")
      : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace(".", ",") : String(Math.round(v));
    return '<svg width="76" height="76" viewBox="0 0 76 76">'
      + '<path d="' + arco + '" fill="none" stroke="var(--cor-card-elevado)" stroke-width="9.88" stroke-linecap="round" pathLength="100"></path>'
      + (v > 0.5 ? '<path d="' + arco + '" fill="none" stroke="#2E7D32" stroke-width="9.88" stroke-linecap="round" pathLength="100" stroke-dasharray="' + v.toFixed(1) + ' 200"></path>' : '')
      + '<text x="38" y="43.8" text-anchor="middle" font-size="16" font-weight="900" fill="currentColor">' + txt + '%</text></svg>';
  }
  var LOCAL = '<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"></path><circle cx="12" cy="10" r="3"></circle></svg>';
  function card(i, k) {
    var local = /^https?:\/\//i.test(i.lk || "") ? '<a href="' + esc(i.lk) + '" target="_blank" rel="noopener" class="cards-icone-local" title="Ver localização">' + LOCAL + '</a>' : '';
    return '<div class="cards-acao bgd-card" role="button" tabindex="0" data-k="' + k + '" title="Clique para ver a ficha da ação">'
      + '<div class="cards-topo"><div class="cards-identificacao"><div class="cards-objeto">' + esc(i.o) + '</div>'
      + '<div class="cards-municipio-linha"><span class="cards-municipio">' + esc(i.mun || "Município não informado") + '</span>' + local + '</div>'
      + (i.ex ? '<div class="cards-executor">' + esc(i.ex) + '</div>' : '')
      + (i.sit ? '<span class="bgd-situacao">' + esc(i.sit) + '</span>' : '')
      + '</div>' + (i.semAvanco ? '' : '<div class="cards-gauge">' + gauge(i.av) + '</div>') + '</div>'
      + (i.ds ? '<div class="cards-descricao">' + esc(i.ds) + '</div>' : '')
      + '<div class="cards-rodape"><div><div class="cards-destaque-rotulo">' + esc(i.rot[0]) + '</div>'
      + '<div class="cards-destaque-valor">' + esc(i.dt) + '</div></div>'
      + '<div><div class="cards-destaque-rotulo">' + esc(i.rot[1]) + '</div>'
      + '<div class="cards-destaque-valor cards-destaque-investimento' + (i.cor ? ' bgd-alerta" style="color:' + esc(i.cor) : '') + '">' + esc(i.val) + '</div></div></div></div>';
  }
  function plural(n) { return n.toLocaleString("pt-BR") + (n === 1 ? " ação" : " ações"); }
  function desenhar() {
    abas.innerHTML = BASES.map(function (b, i) {
      var r = res[i], n = !r ? "…" : r.erro ? "–" : r.n.toLocaleString("pt-BR");
      return '<button type="button" role="tab" data-i="' + i + '" aria-selected="' + (i === atual) + '"' + (i === atual ? ' class="ativo"' : '') + '>'
        + b.nome + ' (' + n + ')</button>';
    }).join("");
    var at = abas.querySelector(".ativo");
    if (at) abas.scrollLeft = at.offsetLeft - abas.offsetLeft - 40;
    var b = BASES[atual], r = res[atual];
    botaoFiltrar.disabled = !b || !r || !!r.erro;
    var doDash = b ? (b.chave === "PRZ" ? "DOS PRAZOS" : "DO " + b.nome) : "";
    botaoFiltrar.querySelector(".bgd-filtrar-base").textContent = doDash ? " " + doDash : "";
    if (b) botaoFiltrar.title = "Aplica esta busca como filtro do dash " + doDash.toLowerCase().replace("pac", "PAC").replace("monitoramento", "MONITORAMENTO").replace("prazos", "PRAZOS")
      + (window.baseAtiva !== b.chave ? " e abre esse dash" : "") + ": gráficos, números e relatórios ficam só com estas ações";
    if (!r) { resumo.textContent = "Buscando…"; corpo.innerHTML = '<div class="bgd-aviso">Buscando…</div>'; return; }
    if (r.erro) { resumo.textContent = ""; corpo.innerHTML = '<div class="bgd-aviso">Não foi possível buscar nesta base: ' + esc(r.erro) + '</div>'; return; }
    resumo.innerHTML = r.n ? "<b>" + plural(r.n) + "</b>" + (r.total ? " · " + esc(moeda(r.total)) : "") + (r.filtros ? " · com os filtros do dash" : "")
      : (r.filtros ? "com os filtros do dash" : "");
    corpo.innerHTML = r.itens.map(card).join("")
      + (r.n > r.itens.length ? '<button type="button" class="bgd-mais">Mostrar mais ' + Math.min(POR_VEZ, r.n - r.itens.length)
        + ' (faltam ' + (r.n - r.itens.length).toLocaleString("pt-BR") + ')</button>' : '')
      + (r.n ? '' : '<div class="bgd-aviso">Nenhuma ação com “' + esc(texto.trim()) + '” ' + (r.filtros ? "nos filtros do dash." : "nesta base.") + '</div>');
  }
  function pedirBase(i, limite, meu) {
    return BASES[i].pedir(texto, limite).then(function (r) { r.limite = limite; return r; }, function (e) { return { erro: String((e && e.message) || e), n: 0, itens: [] }; })
      .then(function (r) { if (meu === pedido) res[i] = r; return r; });
  }
  function buscar(trocarAba) {
    var c = campoDe(baseCampo);
    texto = c ? c.value : "";
    if (!norm(texto).trim()) { fechar(false); return; }
    var meu = ++pedido;
    if (!aberto) {
      BASES = basesDisponiveis();
      if (!BASES.length) return;
      escolhida = Math.max(0, BASES.findIndex(function (b) { return b.chave === baseCampo; }));
      atual = escolhida;
    }
    aberto = true;
    posicionar();
    painel.classList.add("aberto");
    document.body.classList.add("bgd-buscando");
    res = BASES.map(function () { return null; });
    if (trocarAba) atual = escolhida;
    desenhar();
    BASES.forEach(function (b, i) {
      pedirBase(i, POR_VEZ, meu).then(function () {
        if (meu !== pedido || !aberto) return;
        // nada na base escolhida e outra tem: mostra a que tem
        if (trocarAba && res[escolhida] && !res[escolhida].erro && !res[escolhida].n && res.every(function (x) { return x; })) {
          var outra = res.findIndex(function (x) { return x && x.n; });
          if (outra >= 0) atual = outra;
        }
        var rolagem = corpo.scrollTop;
        desenhar();
        if (i === atual) corpo.scrollTop = rolagem;
      });
    });
    corpo.scrollTop = 0;
  }
  function fechar(restaurar) {
    pedido++;
    clearTimeout(espera);
    if (!aberto) return;
    aberto = false;
    painel.classList.remove("aberto");
    document.body.classList.remove("bgd-buscando");
    if (restaurar !== false) Object.keys(CAMPOS).forEach(restaurarCampo);
  }
  window.buscaDashFechar = function () { fechar(true); };
  // refaz a busca de uma base (ex.: depois de editar/excluir um prazo pela
  // ficha), mantendo a aba, a quantidade já mostrada e a rolagem
  window.buscaDashAtualizar = function (chave) {
    if (!aberto) return;
    var meu = pedido;
    BASES.forEach(function (b, i) {
      if (chave && b.chave !== chave) return;
      pedirBase(i, (res[i] && res[i].limite) || POR_VEZ, meu).then(function () {
        if (meu !== pedido || !aberto) return;
        var y = corpo.scrollTop;
        desenhar();
        corpo.scrollTop = y;
      });
    });
  };

  // ---- eventos dos três campos: chegam aqui antes dos ouvintes de cada dash ----
  document.addEventListener("input", function (ev) {
    var b = baseDoCampo(ev.target);
    if (!b) return;
    ev.stopImmediatePropagation();
    var c = ev.target;
    c.parentNode.classList.toggle("ativo", !!c.value.trim());
    clearTimeout(espera);
    if (!c.value.trim()) {
      // apagou tudo: sai da busca e tira o filtro, como o × do campo
      fechar(false);
      if (aplicado(b).trim()) aplicarFiltro(b, "");
      return;
    }
    if (aberto && baseCampo !== b) fechar(false);
    baseCampo = b;
    espera = setTimeout(function () { buscar(true); }, 250);
  }, true);
  document.addEventListener("keydown", function (ev) {
    var b = baseDoCampo(ev.target);
    if (!b || (ev.key !== "Enter" && ev.key !== "Escape")) return;
    ev.preventDefault();
    ev.stopImmediatePropagation();
    if (ev.key === "Enter") {
      clearTimeout(espera);
      baseCampo = b;
      if (ev.target.value.trim()) { buscar(true); if (emPe.matches) ev.target.blur(); }
    } else if (aberto) fechar(true);
    else { restaurarCampo(b); ev.target.blur(); }
  }, true);
  document.addEventListener("focusin", function (ev) {
    var b = baseDoCampo(ev.target);
    if (!b || aberto) return;
    if (b === "PAC") aplicadoPac = ev.target.value;
    if (ev.target.value.trim()) { baseCampo = b; buscar(false); }
  });
  document.addEventListener("focusout", function (ev) {
    var b = baseDoCampo(ev.target);
    if (b && !aberto) setTimeout(function () { if (!aberto && document.activeElement !== ev.target) restaurarCampo(b); }, 0);
  });
  // × do campo (tira o filtro) e troca de base no cabeçalho fecham os cards
  document.addEventListener("click", function (ev) {
    var t = ev.target;
    if (!aberto || !t || !t.closest || painel.contains(t)) return;
    var bt = t.closest("button");
    if (bt && LIMPAR[bt.id]) fechar(false);
    else if (t.closest("[data-secao]")) fechar(true);
  }, true);
  // Esc fecha os cards (a ficha aberta por cima trata o próprio Esc antes)
  window.addEventListener("keydown", function (ev) {
    if (ev.key !== "Escape" || !aberto) return;
    if (document.querySelector("#cards-acoes-fundo.aberta, #raOcFundo.aberta, .prz-form-fundo.aberto")) return;
    ev.stopImmediatePropagation();
    ev.preventDefault();
    fechar(true);
  }, true);

  // ---- cliques no painel ----
  painel.addEventListener("click", function (ev) {
    var aba = ev.target.closest(".bgd-abas button"), c = ev.target.closest(".bgd-card");
    if (ev.target.closest(".bgd-fechar")) { fechar(true); return; }
    if (aba) { atual = escolhida = +aba.dataset.i; desenhar(); corpo.scrollTop = 0; return; }
    if (ev.target.closest(".bgd-filtrar")) {
      var b = BASES[atual], t = texto;
      if (!b) return;
      fechar(true);
      aplicarFiltro(b.chave, t);
      if (window.baseAtiva !== b.chave && typeof window.trocarBase === "function") window.trocarBase(b.chave, { tela: "dash" });
      return;
    }
    if (ev.target.closest(".bgd-mais")) {
      var i = atual, r = res[i], meu = pedido;
      ev.target.closest(".bgd-mais").disabled = true;
      pedirBase(i, (r.limite || POR_VEZ) + POR_VEZ, meu).then(function () { if (meu === pedido && aberto && i === atual) { var y = corpo.scrollTop; desenhar(); corpo.scrollTop = y; } });
      return;
    }
    if (ev.target.closest(".cards-icone-local")) return;
    if (c && res[atual] && res[atual].itens[+c.dataset.k]) res[atual].itens[+c.dataset.k].abrir();
  });
  painel.addEventListener("keydown", function (ev) {
    var c = ev.target.closest && ev.target.closest(".bgd-card");
    if (c && (ev.key === "Enter" || ev.key === " ")) {
      ev.preventDefault();
      if (res[atual] && res[atual].itens[+c.dataset.k]) res[atual].itens[+c.dataset.k].abrir();
    }
  });
  // arrastar o dedo nos cards rola a lista, não troca de dash
  ["touchstart", "touchend"].forEach(function (t) { painel.addEventListener(t, function (ev) { ev.stopPropagation(); }, { passive: true }); });
  // links da ficha dos PRAZOS: no .exe abrem no navegador padrão
  var fichaCorpo = document.getElementById("ficha-corpo");
  if (fichaCorpo) fichaCorpo.addEventListener("click", function (ev) {
    var a = ev.target.closest ? ev.target.closest("a.prz-link") : null;
    if (!a || !(window.pywebview && window.pywebview.api && window.pywebview.api.abrir_link_externo)) return;
    ev.preventDefault();
    window.pywebview.api.abrir_link_externo(a.href);
  });
})();
""".replace("__RETRATO__", MEDIA_RETRATO) + "</script>"

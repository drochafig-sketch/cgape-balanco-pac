"""Botão PDF da Ficha Cadastral nos arquivos HTML (pedido do usuário em
21/12/2026): PAC, MONITORAMENTO e PRAZOS.

O HTML abre sem internet e sem o programa, então quem gera o PDF é o próprio
navegador: a impressão sai só com a ficha aberta, em A4 retrato, com o nome da
ação no arquivo, e com os links clicáveis. A impressão da apresentação inteira
(gerarPdfCompleto) não muda.

CSS entra por último no <style>; JS depois dos scripts que criam as fichas.
"""

_FICHAS = ("#cl-ficha-fundo", "#ra-ficha-fundo", "#pz-ficha-fundo")
_IMP = "html.imprimindo-ficha body > "


def _cada(sufixo="", prefixo=_IMP):
    return ", ".join(f"{prefixo}{f}.ficha-impressa{sufixo}" for f in _FICHAS)


_MUITOS = "html.imprimindo-ficha .ficha-impressa .fv-tl-faixa:has(> :nth-child(13))"

CSS = """
    /* PDF da ficha (ficha_pdf.py) */
    .ficha-pdf-btn { flex:none; margin-left:auto; display:inline-flex; align-items:center; gap:6px; min-height:40px; padding:0 14px; border:1px solid #0B5CAD;
      border-radius:8px; background:#fff; color:#0B5CAD; font:700 13px/1 'Roboto','Segoe UI',Arial,sans-serif; cursor:pointer; }
    .ficha-pdf-btn:hover { background:#0B5CAD; color:#fff; }
    .ficha-pdf-btn:focus-visible { outline:2px solid #0B5CAD; outline-offset:2px; }
    .ficha-pdf-btn svg { width:16px; height:16px; }
    .ficha-pdf-aviso { position:fixed; left:50%; bottom:24px; transform:translateX(-50%); z-index:1400; width:min(440px, calc(100vw - 32px)); box-sizing:border-box;
      padding:14px 16px; border-radius:10px; background:#0B1F3F; color:#fff; font:500 14px/1.45 'Roboto','Segoe UI',Arial,sans-serif; }
    @media print {
      .ficha-pdf-btn, .ficha-pdf-aviso { display:none !important; }
      html.imprimindo-ficha, html.imprimindo-ficha body { width:auto !important; height:auto !important; min-height:0 !important; margin:0 !important; padding:0 !important;
        overflow:visible !important; background:#fff !important; }
      html.imprimindo-ficha body > * { display:none !important; }
      __FICHA__ { display:block !important; position:static !important; padding:0 !important; background:none !important; }
      __JANELA__ { display:block !important; width:100% !important; max-width:none !important; max-height:none !important;
        height:auto !important; overflow:visible !important; border-radius:0 !important; box-shadow:none !important; }
      /* mais conteúdo por folha; o PAC costuma caber em uma */
      __JANELA__ { zoom:.78; }
      /* linha do tempo com 7 marcos ou mais: trechos iguais, para caber na folha (a duração vem escrita em cada um) */
      __TLMUITOS__ { padding-left:52px !important; padding-right:52px !important; min-width:0 !important; }
      __TLMUITOS__ > .fv-tl-seg { flex:1 1 0 !important; min-width:0 !important; }
      __TLMUITOS__ .fv-tl-rotulo { width:98px !important; }
      __TL__ { overflow:visible !important; break-inside:avoid; }
      __CORPO__ { overflow:visible !important; max-height:none !important; height:auto !important; padding:4px 0 0 !important; }
      __TOPO__ { padding:0 0 10px !important; background:none !important; }
      __FECHAR__ { display:none !important; }
      __TUDO__ { -webkit-print-color-adjust:exact !important; print-color-adjust:exact !important; }
      __BLOCOS__ { break-inside:avoid; }
      __TITULOS__ { break-after:avoid; }
      __DEPOIS__ { content:attr(data-emissao); display:block; margin-top:14px; padding-top:6px; border-top:1px solid #D8DCE3; font:500 10.5px/1.4 'Roboto','Segoe UI',Arial,sans-serif; color:#5B6576; }
    }
""".replace("__FICHA__", _cada()) \
   .replace("__JANELA__", _cada(" > *")) \
   .replace("__TLMUITOS__", _MUITOS).replace("__TL__", _cada(" .fv-tl")) \
   .replace("__CORPO__", _cada(" > * > :last-child")) \
   .replace("__TOPO__", _cada(" > * > :first-child")) \
   .replace("__FECHAR__", _cada(" > * > :first-child button")) \
   .replace("__TUDO__", _cada(" *")) \
   .replace("__BLOCOS__", _cada(" .fv-hero") + ", " + _cada(" .fv-link") + ", " + _cada(" .cl-ficha-campos > *") + ", " + _cada(" .pz-campo:not(.largo)")
             + ", " + _cada(" .fv-grid > :not(.fv-largo)")) \
   .replace("__TITULOS__", _cada(" .cl-ficha-secao-titulo") + ", " + _cada(" .fv-secao-titulo")) \
   .replace("__DEPOIS__", _cada("::after"))

JS = r"""
(function () {
  if (window.__fichaPdf) return;   // uma vez por página
  window.__fichaPdf = true;
  var ICONE = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
    + '<path d="M12 3v12M7 11l5 5 5-5M5 21h14"></path></svg>';
  var raiz = document.documentElement, desfazer = null;

  function texto(fundo, seletores) {
    for (var i = 0; i < seletores.length; i++) {
      var el = fundo.querySelector(seletores[i]);
      if (el && el.textContent.trim()) return el.textContent.replace(/\s+/g, ' ').trim();
    }
    return '';
  }
  // nome sugerido para o arquivo: "Ficha Cadastral - objeto - município"
  function nome(fundo) {
    return ['Ficha Cadastral', texto(fundo, ['.fv-objeto', '#pz-ficha-titulo', '.cl-ficha-titulo']), texto(fundo, ['.fv-municipio'])]
      .filter(Boolean).join(' - ').replace(/[\\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').slice(0, 120).trim();
  }
  function limpar() { if (desfazer) { var f = desfazer; desfazer = null; f(); } }
  function avisar(msg) {
    var a = document.querySelector('.ficha-pdf-aviso');
    if (a) a.remove();
    a = document.createElement('div');
    a.className = 'ficha-pdf-aviso';
    a.setAttribute('role', 'alert');
    a.textContent = msg;
    document.body.appendChild(a);
    setTimeout(function () { a.remove(); }, 9000);
  }

  window.fichaPdf = function (fundo) {
    if (!fundo || fundo.querySelector('.ra-ficha-vazio')) return;   // ainda carregando
    limpar();
    if (fundo.parentNode !== document.body) document.body.appendChild(fundo);
    var agora = new Date(), titulo = document.title, folha = document.createElement('style'), abriu = false;
    // A4 em pé só nesta impressão (a da apresentação é paisagem, CSS_IMPRESSAO)
    folha.textContent = '@page { size:A4 portrait; margin:12mm; @bottom-right { content:counter(page) " / " counter(pages); '
      + "font:500 9px 'Segoe UI', Arial, sans-serif; color:#5B6576; padding:0; vertical-align:middle; } }";
    document.head.appendChild(folha);
    fundo.setAttribute('data-emissao', 'CGAPE · Casa Civil · Governo do Estado da Bahia · ficha gerada em ' + agora.toLocaleDateString('pt-BR')
      + ' às ' + agora.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }));
    raiz.classList.add('imprimindo-ficha');
    fundo.classList.add('ficha-impressa');
    document.title = nome(fundo);
    function aoAbrir() { abriu = true; }
    window.addEventListener('beforeprint', aoAbrir);
    desfazer = function () {
      window.removeEventListener('beforeprint', aoAbrir);
      window.removeEventListener('afterprint', depois);
      folha.remove();
      raiz.classList.remove('imprimindo-ficha');
      fundo.classList.remove('ficha-impressa');
      document.title = titulo;
    };
    // No celular o "afterprint" chega com a prévia ainda aberta: ali a página
    // só volta ao normal no próximo toque (as mudanças não aparecem na tela).
    function depois() { if (!window.matchMedia('(pointer:coarse)').matches) limpar(); }
    window.addEventListener('afterprint', depois);
    try { window.print(); } catch (e) { abriu = false; }
    setTimeout(function () {
      if (abriu) return;
      limpar();
      avisar('Este visualizador não gera PDF. Abra o arquivo no navegador (Chrome, Edge ou Safari) e toque em PDF de novo.');
    }, 1500);
  };

  ['pointerdown', 'keydown'].forEach(function (t) { document.addEventListener(t, limpar, true); });

  function colocarBotoes() {
    ['cl-ficha-fundo', 'ra-ficha-fundo', 'pz-ficha-fundo'].forEach(function (id) {
      var fundo = document.getElementById(id), fechar = fundo && fundo.querySelector('.cl-ficha-fechar, .ra-ficha-fechar, .pz-ficha-fechar');
      if (!fechar || fundo.querySelector('.ficha-pdf-btn')) return;
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'ficha-pdf-btn';
      b.title = 'Gerar o PDF desta ficha';
      b.setAttribute('aria-label', 'Gerar PDF desta ficha');
      b.innerHTML = ICONE + 'PDF';
      b.addEventListener('click', function () { window.fichaPdf(fundo); });
      fechar.parentNode.insertBefore(b, fechar);
    });
  }
  colocarBotoes();
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', colocarBotoes);
})();
"""

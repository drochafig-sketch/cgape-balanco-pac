"""Aviso de carregamento dos dashes do PAC e do MONITORAMENTO (21/12/2026).

Primeira abertura: no lugar das seções vazias, um desenho da tela com o texto
do que está acontecendo. Troca de filtro: os números atuais ficam na tela,
mais claros, com um aviso embaixo, e são trocados quando a resposta chega. Se
falhar, aparece o motivo e o botão "Tentar de novo".
"""

CSS = """
/* aviso de carregamento (carregamento.py) */
.dash-vazio > .preview-secao, .dash-vazio > #preview-nota-secretaria, .dash-vazio > #raMsg, .dash-vazio > #raQuadro,
.dash-vazio > #raTabela { display:none !important; }
.dash-atualizando > .preview-secao, .dash-atualizando > #raQuadro, .dash-atualizando > #raTabela { opacity:.55; transition:opacity .2s ease .3s; }
.dash-esq { max-width:1400px; margin:0 auto; }
.dash-carga-linha { display:flex; align-items:center; gap:12px; min-height:32px; margin:0 0 16px; font-size:15px; font-weight:600; color:var(--cor-texto-primario); }
.dash-carga-linha button { font:inherit; font-size:14px; padding:8px 14px; min-height:40px; border:1px solid var(--cor-acento-teal-texto); border-radius:8px;
  background:transparent; color:var(--cor-acento-teal-texto); cursor:pointer; }
.dash-giro { flex:none; width:18px; height:18px; box-sizing:border-box; border:3px solid var(--cor-card-elevado); border-top-color:var(--cor-acento-teal-texto); border-radius:50%;
  animation:dash-giro .8s linear infinite; }
.dash-esq-grade { display:grid; grid-template-columns:repeat(2, minmax(0,1fr)); gap:16px; }
.dash-esq-grade i { display:block; height:260px; border-radius:12px; background:var(--cor-card); animation:dash-pulso 1.6s ease-in-out infinite; }
.dash-esq-grade i:first-child { grid-column:1 / -1; height:112px; }
.dash-pilula { position:fixed; left:50%; bottom:24px; transform:translateX(-50%); z-index:90; display:flex; align-items:center; gap:10px; padding:10px 18px;
  border-radius:999px; background:var(--cor-card); color:var(--cor-texto-primario); border:1px solid var(--cor-acento-teal-texto); font-size:14px; font-weight:600;
  max-width:calc(100vw - 32px); box-sizing:border-box; animation:dash-surge .2s ease .3s both; }
@keyframes dash-giro { to { transform:rotate(360deg); } }
@keyframes dash-pulso { 50% { opacity:.55; } }
@keyframes dash-surge { from { opacity:0; } }
@media (max-width:768px) { .dash-pilula { bottom:88px; width:max-content; } .dash-esq-grade { grid-template-columns:1fr; } .dash-esq-grade i { height:200px; } }
@media (prefers-reduced-motion:reduce) { .dash-esq-grade i { animation:none; } .dash-giro { animation-duration:2.4s; } }
@media print { .dash-esq, .dash-pilula { display:none !important; } }
"""

JS = r"""
  // Aviso de carregamento dos dashes (carregamento.py). "vazio": ainda não há
  // números na tela (primeira abertura).
  window.dashCarregando = function (alvo, vazio, texto) {
    if (!alvo) return;
    window.dashCarregado(alvo);
    var el = document.createElement("div");
    el.className = vazio ? "dash-esq" : "dash-pilula";
    var linha = '<span class="dash-giro" aria-hidden="true"></span><span class="dash-carga-txt" role="status">' + texto + "</span>";
    el.innerHTML = vazio
      ? '<div class="dash-carga-linha">' + linha + '</div><div class="dash-esq-grade" aria-hidden="true"><i></i><i></i><i></i><i></i><i></i></div>'
      : linha;
    alvo.insertBefore(el, alvo.firstChild);
    alvo.classList.add(vazio ? "dash-vazio" : "dash-atualizando");
    alvo.setAttribute("aria-busy", "true");
    alvo._carga = { el: el, relogio: setTimeout(function () {
      var t = el.querySelector(".dash-carga-txt");
      if (t) t.textContent = "Ainda calculando… o primeiro acesso demora mais; os próximos abrem na hora.";
    }, 6000) };
  };
  window.dashCarregado = function (alvo) {
    if (!alvo) return;
    if (alvo._carga) { clearTimeout(alvo._carga.relogio); alvo._carga.el.remove(); alvo._carga = null; }
    alvo.classList.remove("dash-vazio", "dash-atualizando");
    alvo.removeAttribute("aria-busy");
  };
  window.dashFalhou = function (alvo, motivo, refazer) {
    if (!alvo) return;
    window.dashCarregado(alvo);
    var el = document.createElement("div");
    el.className = "dash-esq";
    el.innerHTML = '<div class="dash-carga-linha" role="alert"><span></span><button type="button">Tentar de novo</button></div>';
    el.querySelector("span").textContent = motivo;
    el.querySelector("button").onclick = refazer;
    alvo.insertBefore(el, alvo.firstChild);
    alvo.classList.add("dash-vazio");
    alvo._carga = { el: el, relogio: 0 };
  };
"""

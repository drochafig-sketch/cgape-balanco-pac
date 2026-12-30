# -*- coding: utf-8 -*-
"""Indicação de progresso na geração dos relatórios (pedido de 30/12/2026).

Os geradores (PDF do PAC, apresentação HTML/PPTX) avisam aqui em que etapa
estão; o painel do programa lê esse estado a cada meio segundo pela API
`progresso_geracao` e mostra a janela `HTML_JANELA` (window.cgapeProgresso).

No site (vários usuários ao mesmo tempo) o estado não é lido: a janela só
mostra o tempo decorrido. Por isso este módulo nunca guarda dado de usuário.
"""
from __future__ import annotations

import contextlib
import threading
import time

_trava = threading.Lock()
_estado: dict = {"ativo": False}


def iniciar(titulo: str, total: int | None = None, texto: str = "Preparando…", unidade: str = "") -> None:
    """unidade: como contar as etapas quando não há total (ex.: "recortes")."""
    with _trava:
        _estado.clear()
        _estado.update({"ativo": True, "titulo": str(titulo or ""), "texto": str(texto or ""),
                        "unidade": str(unidade or ""),
                        "feito": 0, "total": int(total) if total else None,
                        "pagina": None, "inicio": time.monotonic()})


def definir_total(total: int | None) -> None:
    with _trava:
        if _estado.get("ativo"):
            _estado["total"] = int(total) if total else None


def etapa(texto: str, avancar: bool = True) -> None:
    """Nova etapa; avancar=False só troca o texto (ex.: 'Montando as páginas')."""
    with _trava:
        if not _estado.get("ativo"):
            return
        _estado["texto"] = str(texto or "")
        if avancar:
            _estado["feito"] = int(_estado.get("feito") or 0) + 1


def pagina(numero: int) -> None:
    with _trava:
        if _estado.get("ativo"):
            _estado["pagina"] = int(numero)


def concluir() -> None:
    with _trava:
        _estado.clear()
        _estado["ativo"] = False


@contextlib.contextmanager
def acompanhar(titulo: str, total: int | None = None, texto: str = "Preparando…", unidade: str = ""):
    """Bloco com progresso que termina sempre, mesmo com erro."""
    iniciar(titulo, total, texto, unidade)
    try:
        yield
    finally:
        concluir()


def ler() -> dict:
    with _trava:
        if not _estado.get("ativo"):
            return {"ativo": False}
        feito, total = int(_estado.get("feito") or 0), _estado.get("total")
        return {
            "ativo": True,
            "titulo": _estado.get("titulo", ""),
            "texto": _estado.get("texto", ""),
            "feito": feito,
            "total": total,
            "percentual": min(100, round(100 * feito / total)) if total else None,
            "pagina": _estado.get("pagina"),
            "unidade": _estado.get("unidade", ""),
            "segundos": int(time.monotonic() - _estado.get("inicio", time.monotonic())),
        }


# ---- janela no painel (injetada antes do </body>) ---------------------------
HTML_JANELA = r"""
<style>
  #cgape-progresso { position:fixed; inset:0; z-index:2147483000; display:none; align-items:center;
    justify-content:center; background:rgba(8,18,36,.42); }
  #cgape-progresso.aberto { display:flex; }
  #cgape-progresso .cp-caixa { width:min(420px, calc(100vw - 32px)); background:#0B1F3F; color:#fff;
    border-radius:14px; padding:20px 22px 18px; box-shadow:0 18px 50px rgba(0,0,0,.35);
    font-family:inherit; }
  #cgape-progresso .cp-titulo { font-size:15px; font-weight:800; letter-spacing:.4px; text-transform:uppercase; }
  #cgape-progresso .cp-texto { margin-top:8px; font-size:13.5px; color:#C9D6EA; min-height:18px;
    white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  #cgape-progresso .cp-trilho { position:relative; margin-top:14px; height:8px; border-radius:5px;
    background:rgba(255,255,255,.16); overflow:hidden; }
  #cgape-progresso .cp-barra { position:absolute; left:0; top:0; bottom:0; width:0; border-radius:5px;
    background:#E68A00; transition:width .35s ease; }
  #cgape-progresso.indeterminado .cp-barra { width:34%; animation:cpVai 1.25s ease-in-out infinite; }
  @keyframes cpVai { 0% { left:-34%; } 100% { left:100%; } }
  #cgape-progresso .cp-rodape { display:flex; justify-content:space-between; margin-top:9px;
    font-size:12px; color:#9FB3D1; font-variant-numeric:tabular-nums; }
  @media (prefers-reduced-motion: reduce) {
    #cgape-progresso.indeterminado .cp-barra { animation:none; left:0; width:100%; opacity:.45; } }
</style>
<div id="cgape-progresso" role="dialog" aria-modal="true" aria-labelledby="cpTitulo" aria-hidden="true">
  <div class="cp-caixa">
    <div class="cp-titulo" id="cpTitulo">Gerando o relatório</div>
    <div class="cp-texto" id="cpTexto" aria-live="polite">Preparando…</div>
    <div class="cp-trilho" role="progressbar" aria-valuemin="0" aria-valuemax="100" id="cpTrilho">
      <div class="cp-barra" id="cpBarra"></div></div>
    <div class="cp-rodape"><span id="cpDetalhe"></span><span id="cpTempo">0 s</span></div>
  </div>
</div>
<script>
(function () {
  if (window.cgapeProgresso) return;
  var raiz = document.getElementById("cgape-progresso");
  var elTit = document.getElementById("cpTitulo"), elTxt = document.getElementById("cpTexto");
  var elBarra = document.getElementById("cpBarra"), elTrilho = document.getElementById("cpTrilho");
  var elDet = document.getElementById("cpDetalhe"), elTempo = document.getElementById("cpTempo");
  var relogio = null, consulta = null, inicio = 0, aberta = false, emConsulta = false;

  function fmtTempo(s) {
    s = Math.max(0, Math.round(s));
    return s < 60 ? s + " s" : Math.floor(s / 60) + " min " + String(s % 60).padStart(2, "0") + " s";
  }
  function apiDesktop() {
    return !window.PAC_MODO_WEB && window.pywebview && window.pywebview.api &&
      window.pywebview.api.progresso_geracao ? window.pywebview.api : null;
  }
  function aplicar(e) {
    if (!aberta || !e || !e.ativo) return;
    if (e.titulo) elTit.textContent = e.titulo;
    if (e.texto) elTxt.textContent = e.texto;
    var det = [];
    if (e.total) det.push(e.feito + " de " + e.total);
    else if (e.unidade && e.feito) det.push(e.feito + " " + e.unidade);
    if (e.pagina) det.push("página " + e.pagina);
    elDet.textContent = det.join(" · ");
    if (e.percentual !== null && e.percentual !== undefined) {
      raiz.classList.remove("indeterminado");
      elBarra.style.width = e.percentual + "%";
      elTrilho.setAttribute("aria-valuenow", String(e.percentual));
    } else {
      raiz.classList.add("indeterminado");
      elTrilho.removeAttribute("aria-valuenow");
    }
  }
  function consultar() {
    var a = apiDesktop();
    if (!a || emConsulta) return;
    emConsulta = true;
    Promise.resolve(a.progresso_geracao()).then(aplicar, function () {})
      .then(function () { emConsulta = false; });
  }
  window.cgapeProgresso = {
    // opcoes.texto: o que mostrar até o gerador dar notícia (ex.: "Escolha
    // onde salvar o arquivo…", quando o diálogo de salvar vem antes)
    abrir: function (titulo, opcoes) {
      opcoes = opcoes || {};
      aberta = true;
      inicio = Date.now();
      elTit.textContent = titulo || "Gerando o relatório";
      elTxt.textContent = opcoes.texto || "Preparando…";
      elDet.textContent = "";
      elTempo.textContent = "0 s";
      elBarra.style.width = "0";
      raiz.classList.add("indeterminado");
      raiz.classList.add("aberto");
      raiz.setAttribute("aria-hidden", "false");
      clearInterval(relogio); clearInterval(consulta);
      relogio = setInterval(function () { elTempo.textContent = fmtTempo((Date.now() - inicio) / 1000); }, 500);
      if (apiDesktop()) consulta = setInterval(consultar, 500);
    },
    fechar: function () {
      aberta = false;
      clearInterval(relogio); clearInterval(consulta);
      raiz.classList.remove("aberto");
      raiz.setAttribute("aria-hidden", "true");
    }
  };
})();
</script>
"""

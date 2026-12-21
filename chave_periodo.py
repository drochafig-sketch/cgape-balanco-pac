# -*- coding: utf-8 -*-
"""Chave 3M | 6M da Previsão de Conclusão (pedido do usuário em 21/12/2026).

Substitui a chave "Semestral": os textos ficam dentro da própria chave e a
parte colorida desliza para a visão em uso — 3M (por trimestre) ou 6M (por
semestre). A mesma peça serve ao PAC e ao MONITORAMENTO, no dash e na
Apresentação HTML; cada tela só troca as cores (variáveis --c3-*).

TRILHO vai logo depois do <input type="checkbox"> (ligado = 6M). No botão do
HTML do MONITORAMENTO, sem <input>, quem liga é a classe .conc-sem.
"""

ROTULO = "Previsão por semestre (6M); desligada, por trimestre (3M)"   # leitor de tela
TRILHO = '<span class="chave-3m6m" aria-hidden="true"><span>3M</span><span>6M</span></span>'

CSS = """
/* chave 3M | 6M (chave_periodo.py) */
.chave-3m6m { --c3-cor:#0B5CAD; --c3-ativo:#FFFFFF; --c3-fundo:#E9EDF3; --c3-borda:#C3CCD8; --c3-texto:#5B6576;
  position:relative; display:inline-grid; grid-template-columns:1fr 1fr; align-items:center; box-sizing:border-box;
  width:78px; height:28px; padding:2px; border:1px solid var(--c3-borda); border-radius:999px; background:var(--c3-fundo);
  font-size:12px; font-weight:700; line-height:1; letter-spacing:.2px; user-select:none; cursor:pointer; flex:none; }
.chave-3m6m::before { content:""; position:absolute; top:2px; bottom:2px; left:2px; width:calc(50% - 2px); border-radius:999px;
  background:var(--c3-cor); box-shadow:0 1px 3px rgba(0,0,0,.25); transition:transform .18s ease; }
.chave-3m6m::after { content:""; position:absolute; inset:-9px 0; }   /* área de toque maior */
.chave-3m6m > span { position:relative; text-align:center; color:var(--c3-texto); transition:color .18s ease; }
.chave-3m6m > span:first-child { color:var(--c3-ativo); }
input:checked + .chave-3m6m::before, .conc-sem .ra-conc-chave .chave-3m6m::before { transform:translateX(100%); }
input:checked + .chave-3m6m > span:first-child, .conc-sem .ra-conc-chave .chave-3m6m > span:first-child { color:var(--c3-texto); }
input:checked + .chave-3m6m > span:last-child, .conc-sem .ra-conc-chave .chave-3m6m > span:last-child { color:var(--c3-ativo); }
label:hover > .chave-3m6m, button:hover > .chave-3m6m { border-color:var(--c3-cor); }
input:focus-visible + .chave-3m6m, button:focus-visible > .chave-3m6m { outline:2px solid var(--c3-cor); outline-offset:2px; }
@media (prefers-reduced-motion:reduce) { .chave-3m6m::before, .chave-3m6m > span { transition:none; } }
"""

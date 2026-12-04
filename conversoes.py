"""Conversões de dados das planilhas (revisão de 04/12/2026).

numero_br: um só jeito de ler valor em reais, usado pelo PAC
(converter_valor) e pelo Monitoramento (resumo_acoes._ra_numero), que antes
tinham cada um a sua cópia, com o mesmo defeito:
  - "1.234" (milhar sem centavos) virava 1,234;
  - "1.234.567" virava 0, sem aviso nenhum.
"""
from __future__ import annotations

import logging
import re

log = logging.getLogger("cgape")

# ponto como separador de milhar: 1.234 / 12.345.678 (grupos de 3 dígitos)
_RX_MILHAR = re.compile(r"^-?\d{1,3}(?:\.\d{3})+$")
_VAZIOS = {"", "-", "NAN", "NAT", "NONE"}


def numero_br(valor) -> float:
    """Valor da planilha em float: número como está; texto no formato
    brasileiro ("R$ 1.234,56", "1.234.567", "12,5") ou com ponto decimal
    ("1234.56"). Vazio vira 0; texto que não é número vira 0 e fica
    registrado no log "cgape"."""
    if valor is None or isinstance(valor, bool):
        return float(valor or 0)
    if isinstance(valor, (int, float)):
        return 0.0 if valor != valor else float(valor)   # NaN -> 0
    if valor != valor:   # NaT e outros "nulos" do pandas
        return 0.0
    try:
        return float(valor) if not isinstance(valor, str) else _texto_br(valor)
    except (TypeError, ValueError):
        return _texto_br(str(valor))


def _texto_br(texto: str) -> float:
    t = re.sub(r"\s", "", texto.replace("R$", ""))   # \s inclui o espaço fixo (\xa0)
    if t.upper() in _VAZIOS:
        return 0.0
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif _RX_MILHAR.match(t):
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        log.warning("Valor não reconhecido como número, contado como 0: %r", texto)
        return 0.0

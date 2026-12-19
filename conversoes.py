"""Conversões de dados das planilhas (revisão de 04/12/2026).

numero_br: um só jeito de ler valor em reais, usado pelo PAC
(converter_valor) e pelo Monitoramento (resumo_acoes._ra_numero), que antes
tinham cada um a sua cópia, com o mesmo defeito:
  - "1.234" (milhar sem centavos) virava 1,234;
  - "1.234.567" virava 0, sem aviso nenhum.

Limpeza de textos da planilha PAC (executor, status, fase, cláusula
suspensiva, termo de compromisso, item): tiradas do arquivo principal no
Lote 3 da revisão, sem mudar o resultado (tests/test_caracterizacao.py).
"""
from __future__ import annotations

import re
import unicodedata
from typing import Any

import numpy as np
import pandas as pd

from registro import log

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


def avanco_para_card(valor, casas: int = 2):
    """Avanço físico (%) arredondado para os dados dos cards, sem nunca
    chegar a 100 se a obra não chegou: 99,95 virava 100,0 no card enquanto a
    ficha mostrava 99,9 (pedido do usuário em 19/12/2026). Perto de 100 o
    valor é cortado (não arredondado); o texto do velocímetro segue a mesma
    regra da ficha (uma casa truncada entre 99% e 100%). None/NaN -> None."""
    if valor is None:
        return None
    v = float(valor)
    if v != v:
        return None
    r = round(v, casas)
    if v < 100 <= r:
        r = int(v * 10 ** casas) / 10 ** casas
    return r


# ---- limpeza de textos da planilha PAC (tirado do arquivo principal) ----
def limpar_executor(txt: Any) -> str:
    """Tira o prefixo "01 - GOV BA - " do órgão executor; vazio vira ""."""
    if pd.isna(txt):
        return ""
    texto = str(txt)
    texto = re.sub(r"^\s*\d+\s*-\s*GOV.*?-\s*", "", texto, flags=re.IGNORECASE)
    return texto.strip()


def remover_acentos(txt: Any) -> str:
    """Texto sem acentos (NFD sem as marcas); vazio vira ""."""
    if pd.isna(txt):
        return ""
    return "".join(
        c
        for c in unicodedata.normalize("NFD", str(txt))
        if unicodedata.category(c) != "Mn"
    )


def normalizar_item(item_bruto: Any) -> str:
    """ITEM da planilha como texto comparável ("12.0" -> "12")."""
    # Mesma normalização já usada no controle de qualidade: o ITEM pode vir
    # como número (int/float do Excel) ou texto — sempre devolve texto
    # comparável, sem ".0" sobrando em números inteiros.
    if isinstance(item_bruto, (int, float, np.integer, np.floating)) and not pd.isna(item_bruto):
        return str(int(item_bruto)) if float(item_bruto).is_integer() else str(item_bruto)
    return str(item_bruto).strip() if item_bruto is not None else ""


def classificar_termo_compromisso(valor: Any) -> str:
    """"SIM" se o Nº do TC está preenchido; "NÃO" se vazio, "-", "0" ou "nan"."""
    if pd.isna(valor):
        return "NÃO"
    txt = str(valor).strip()
    if txt == "" or txt.upper() == "NAN" or txt == "-" or txt == "0":
        return "NÃO"
    return "SIM"


def extrair_ordem_clausula_suspensiva(valor: Any) -> int:
    """Número do início do texto (para ordenar); 999 se não houver."""
    m = re.match(r"^\s*(\d+)", str(valor))
    return int(m.group(1)) if m else 999


def tratar_clausula_suspensiva(valor: Any) -> str:
    """Texto da cláusula sem o número do início; vazio vira "NÃO DEFINIDA"."""
    # Usa o texto que já vem preenchido na própria coluna CLÁUSULA SUSPENSIVA
    # da planilha (ex: "01 - Retirada Total"), removendo o número do início
    # — igual ao tratamento já usado em STATUS e FASE — pois esse número
    # serve só para ordenação, não para exibição no filtro/relatório.
    if pd.isna(valor):
        return "NÃO DEFINIDA"
    txt = str(valor).strip()
    if txt == "" or txt.upper() == "NAN":
        return "NÃO DEFINIDA"
    texto_limpo = re.sub(r"^\s*\d+\s*-\s*", "", txt).strip()
    return texto_limpo if texto_limpo else txt


def extrair_ordem_status(status: Any) -> int:
    """Número do início do status (para ordenar); 999 se não houver."""
    m = re.match(r"^\s*(\d+)", str(status))
    return int(m.group(1)) if m else 999


# Status ou Fase em branco na planilha (decisão do usuário em 04/12/2026):
# a ação continua na base e aparece como "NÃO INFORMADO" — antes virava o
# texto "nan" nos filtros e gráficos.
TEXTO_NAO_INFORMADO = "NÃO INFORMADO"


def _celula_vazia(valor: Any) -> bool:
    """None, NaN ou texto só com espaços."""
    return valor is None or (isinstance(valor, float) and pd.isna(valor)) or not str(valor).strip()


def sem_prefixo_numerico(texto: Any) -> str:
    """ "03 - ANDAMENTO" -> "ANDAMENTO" (vazio continua vazio)."""
    return re.sub(r"^\s*\d+\s*-\s*", "", str(texto)).strip()


def limpar_texto_status(status: Any) -> str:
    """Status sem o número do início; em branco vira "NÃO INFORMADO"."""
    if _celula_vazia(status):
        return TEXTO_NAO_INFORMADO
    return sem_prefixo_numerico(status) or TEXTO_NAO_INFORMADO


def extrair_ordem_fase(fase: Any) -> int:
    """Número da fase ("F2 - ..." -> 2); 999 se não houver."""
    m = re.match(r"F\s*(\d+)", str(fase), re.IGNORECASE)
    return int(m.group(1)) if m else 999


def limpar_texto_fase(fase: Any) -> str:
    """Fase sem o "F2 - "; "Captação de Recurso" vira "SELECIONADA"; em branco
    vira "NÃO INFORMADO"."""
    if _celula_vazia(fase):
        return TEXTO_NAO_INFORMADO
    texto = re.sub(r"F\s*\d+\s*-\s*", "", str(fase), flags=re.IGNORECASE).strip()
    # Fase "Captação de Recurso" renomeada para "Selecionada" em todo o
    # projeto — pedido do usuário em 15/11/2026. A base de dados ainda não
    # foi atualizada com o novo nome, então normaliza aqui: tanto o texto
    # antigo (hoje, na planilha) quanto o novo (quando a planilha for
    # atualizada) caem em "SELECIONADA".
    if texto.upper() == "CAPTAÇÃO DE RECURSO":
        return "SELECIONADA"
    return texto or TEXTO_NAO_INFORMADO

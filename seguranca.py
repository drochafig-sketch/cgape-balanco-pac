# -*- coding: utf-8 -*-
"""Rotinas de segurança compartilhadas (auditoria de segurança de 13/12/2026).

- celula_segura / linha_segura: neutraliza "injeção de fórmula" em planilhas
  exportadas (achado M2): texto que começa com = + - @ TAB ou CR vira texto
  literal no Excel, em vez de fórmula.
- texto_para_log: limpa e encurta o que vai para a trilha de auditoria
  (caracteres de controle, quebras de linha, tamanho).
- LimitadorTaxa: limite de requisições por chave (IP + grupo de rotas) em
  janela deslizante, em memória (achado M1). Com mais de um processo
  (gunicorn com N workers), cada processo conta o seu.
- validar_estrutura_json: teto de profundidade, de itens e de tamanho de
  texto para o que chega no corpo das requisições (achado M7).
"""
from __future__ import annotations

import re
import threading
import time
from collections import deque

_INICIO_FORMULA = ("=", "+", "-", "@", "\t", "\r")
_CONTROLE = re.compile(r"[\x00-\x1f\x7f]+")


def celula_segura(valor):
    """Valor pronto para uma célula de planilha: texto iniciado por um
    caractere que o Excel interpreta como fórmula ganha um apóstrofo na frente
    (aparece como texto). Números, datas e None passam intactos."""
    if isinstance(valor, str) and valor.startswith(_INICIO_FORMULA):
        return "'" + valor
    return valor


def linha_segura(valores):
    return [celula_segura(v) for v in valores]


def neutralizar_planilha(wb) -> int:
    """Aplica celula_segura em todas as células de texto de um workbook do
    openpyxl, logo antes de salvar. O openpyxl grava como FÓRMULA todo texto
    iniciado por "=" — aqui ele volta a ser texto. Devolve quantas mudaram."""
    mudadas = 0
    for ws in wb.worksheets:
        for linha in ws.iter_rows():
            for cel in linha:
                v = cel.value
                if isinstance(v, str) and v.startswith(_INICIO_FORMULA):
                    cel.value = "'" + v
                    cel.data_type = "s"
                    mudadas += 1
    return mudadas


def texto_para_log(valor, limite: int = 500) -> str:
    """Texto de uma linha, sem caracteres de controle, com no máximo `limite`
    caracteres — para gravar na auditoria o que veio do usuário."""
    texto = _CONTROLE.sub(" ", str(valor or "")).strip()
    if len(texto) > limite:
        texto = texto[:limite] + "…"
    return texto


class LimitadorTaxa:
    """Janela deslizante: no máximo `limite` eventos por `janela_s` segundos
    para cada chave. Seguro entre threads."""

    def __init__(self):
        self._eventos: dict[str, deque] = {}
        self._trava = threading.Lock()
        self._ultima_limpeza = time.monotonic()

    def permitir(self, chave: str, limite: int, janela_s: float) -> tuple[bool, int]:
        """(permitido, segundos até liberar)."""
        agora = time.monotonic()
        with self._trava:
            fila = self._eventos.setdefault(chave, deque())
            while fila and agora - fila[0] >= janela_s:
                fila.popleft()
            if len(fila) >= limite:
                espera = int(janela_s - (agora - fila[0])) + 1
                return False, max(1, espera)
            fila.append(agora)
            if agora - self._ultima_limpeza > 300:
                self._limpar(agora, janela_s)
            return True, 0

    def _limpar(self, agora: float, janela_s: float) -> None:
        # Chaves sem evento recente saem da memória (evita crescer sem fim).
        self._ultima_limpeza = agora
        for chave in [c for c, f in self._eventos.items() if not f or agora - f[-1] > max(janela_s, 3600)]:
            del self._eventos[chave]

    def zerar(self) -> None:
        with self._trava:
            self._eventos.clear()


class EstruturaInvalida(ValueError):
    pass


def validar_estrutura_json(obj, profundidade_max: int = 12, itens_max: int = 20000,
                           texto_max: int = 100_000) -> None:
    """Levanta EstruturaInvalida se o JSON recebido passar dos tetos."""
    contador = [0]

    def visitar(o, nivel):
        if nivel > profundidade_max:
            raise EstruturaInvalida("estrutura aninhada demais")
        contador[0] += 1
        if contador[0] > itens_max:
            raise EstruturaInvalida("itens demais na requisição")
        if isinstance(o, str):
            if len(o) > texto_max:
                raise EstruturaInvalida("texto longo demais")
        elif isinstance(o, list):
            for item in o:
                visitar(item, nivel + 1)
        elif isinstance(o, dict):
            for k, v in o.items():
                if not isinstance(k, str) or len(k) > 200:
                    raise EstruturaInvalida("chave inválida")
                visitar(v, nivel + 1)
        elif o is None or isinstance(o, (bool, int, float)):
            return
        else:
            raise EstruturaInvalida("tipo de dado não aceito")

    visitar(obj, 0)

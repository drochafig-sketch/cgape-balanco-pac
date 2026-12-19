# -*- coding: utf-8 -*-
"""Secretaria de cada ação da base de Ações em Monitoramento
("Ações do Cronograma.xlsx").

Desde 19/12/2026 (pedido do usuário) a Secretaria vem SÓ da coluna
"Secretaria" da própria base — campo SECRETARIA do serviço da CONDER, que
importar_cronograma.py grava na planilha. Ação com a coluna vazia (ou
planilha antiga, ainda sem a coluna) fica como "NÃO INFORMADA".

Antes disso a Secretaria era deduzida de Executor + Eixo por um de-para
editável ("DE-PARA SECRETARIA EXECUTOR.xlsx", 18/11/2026), que deixou de ser
usado.

Ligado ao módulo principal pelo mesmo padrão dos outros satélites
(resumo_acoes.py, relatorio_monitoramento.py): configurar(modulo).
"""
import unicodedata

import pandas as pd

pac = None


def configurar(modulo):
    global pac
    pac = modulo


COLUNA_BASE = "Secretaria"
NAO_INFORMADA = "NÃO INFORMADA"


def _chave(texto):
    s = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in s if not unicodedata.combining(c)).strip().lower()


def coluna_secretaria(df):
    """Nome da coluna de Secretaria em df (sem diferenciar caixa/acento), ou
    None se a planilha ainda não tiver essa coluna."""
    alvo = _chave(COLUNA_BASE)
    for c in df.columns:
        if _chave(c) == alvo:
            return c
    return None


def secretaria_da_base(df):
    """Série com a Secretaria de cada linha de df: o texto da coluna, sem
    espaços nas pontas e em maiúsculas (siglas: SEINFRA, SSP...); vazio vira
    NÃO INFORMADA."""
    coluna = coluna_secretaria(df)
    if coluna is None:
        return pd.Series(NAO_INFORMADA, index=df.index, dtype=object)
    texto = df[coluna].map(lambda v: "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip().upper())
    return texto.where(texto.ne("") & texto.ne("NAN"), NAO_INFORMADA)

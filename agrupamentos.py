"""Agrupamentos dos dashes numa passada só (21/12/2026).

Os gráficos do PAC e do MONITORAMENTO filtravam a tabela inteira de novo para
cada coluna, fase, objeto ou município (centenas de filtros por abertura), e a
CPU do site é fraca. Aqui a tabela é agrupada uma vez, e cada recorte só soma
as suas linhas. Os números são os mesmos de antes.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

import dica_objetos


def _ordem_desc(valores):
    """Mesma ordem de sort_values(ascending=False), inclusive nos empates."""
    v = np.asarray(valores, dtype=float)
    return np.arange(len(v))[::-1][v[::-1].argsort(kind="quicksort")][::-1]


def objetos_por(df, chaves, col_objeto, col_valor):
    """{chave: [{"objeto", "qtd", "valor"}, ...]}, do maior valor pro menor.
    chaves: uma coluna (a chave é o valor) ou uma lista (a chave é a tupla)."""
    uma = isinstance(chaves, str)
    colunas = [chaves] if uma else list(chaves)
    if df.empty:
        return {}
    g = df.groupby([*colunas, col_objeto])[col_valor].agg(["size", "sum"])
    grupos = {}
    for chave, qtd, valor in zip(g.index, g["size"].tolist(), g["sum"].tolist()):
        grupos.setdefault(chave[0] if uma else chave[:-1], []).append((chave[-1], qtd, valor))
    return {k: [{"objeto": str(itens[i][0]), "qtd": int(itens[i][1]), "valor": float(itens[i][2])}
                for i in _ordem_desc([x[2] for x in itens])]
            for k, itens in grupos.items()}


def avancos_por(df, chaves, col_avanco):
    """{chave: {"av": avanço físico médio, "nav": ações com avanço}} — ver
    dica_objetos.avanco_medio."""
    if col_avanco not in df.columns or df.empty:
        return {}
    serie = pd.to_numeric(df[col_avanco], errors="coerce").reset_index(drop=True)
    saida = {}
    for chave, posicoes in posicoes_por(df, chaves).items():
        av, nav = dica_objetos.avanco_medio(serie.iloc[posicoes])
        saida[chave] = {"av": av, "nav": nav}
    return saida


def posicoes_por(df, chaves):
    """{chave: posições das linhas do grupo} (para usar com numpy)."""
    return df.groupby(chaves).indices if len(df) else {}


def posicoes(*series):
    """{chave: posições} de uma ou mais séries alinhadas."""
    if not len(series[0]):
        return {}
    nomes = [f"k{i}" for i in range(len(series))]
    tab = pd.DataFrame({n: np.asarray(s, dtype=object) for n, s in zip(nomes, series)})
    return tab.groupby(nomes[0] if len(nomes) == 1 else nomes, sort=False).indices


def numeros(serie):
    """Coluna numérica como numpy, com vazio valendo zero nas somas."""
    v = serie.to_numpy(dtype=float)
    return np.where(np.isnan(v), 0.0, v)

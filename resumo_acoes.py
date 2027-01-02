# -*- coding: utf-8 -*-
"""Resumo das Ações Prioritárias e PAC — janela própria do dash.

Portado do Relatório SSP (pedido do usuário em 12/11/2026: "incluir esse
painel no dash do panorama pac conforme feito no relatório SSP"). Base
própria, a mesma do MONITORAMENTO ("Ações do Cronograma.xlsx", lida da
pasta do programa); independe da planilha e dos filtros do PAC.

Ligado ao módulo principal pelo mesmo padrão do gerar_pptx_pac:
configurar(sys.modules[__name__]).
"""
import base64
import gzip
import json
import math
import os
import re
import sys
import threading
import unicodedata
from datetime import datetime

import numpy as np
import pandas as pd

import agrupamentos
import cache_bases
import cache_respostas
import chave_periodo
import conversoes
import dica_objetos
import ficha_pdf
from registro import log

import identidade_visual as iv
import interface_mobile
import relogio

pac = None


def configurar(modulo):
    global pac
    pac = modulo


def _modulo_hierarquia_secretaria():
    # Secretaria de cada ação desta base (ver hierarquia_secretaria.py) — mesmo
    # padrão de satélite independente usado pelos outros módulos (nunca
    # "pac._modulo_X()"; cada satélite define o seu próprio).
    import hierarquia_secretaria
    hierarquia_secretaria.configurar(pac)
    return hierarquia_secretaria


RA_PLANILHA = "Ações do Cronograma.xlsx"
RA_COL_EIXO, RA_COL_STATUS = "Eixo", "Status"
RA_COL_VALOR, RA_COL_ORCAMENTO = "Valor de Investimento", "Valor do Orçamento"
RA_EIXOS = ["Mobilidade", "Educação", "Saneamento",
            "Prevenção a Desastres Naturais", "Turismo e Cultura", "Saúde"]
# Cores da fonte única (ver identidade_visual.py) — RA_AZUL era #1F5C85,
# RA_CLARO era #EEF3F8 e o segundo tom de RA_CORES_TOP3 era um dourado
# (#F2B632), todos divergentes da referência — corrigido a pedido do
# usuário em 14/11/2026.
RA_CORES_TOP3, RA_COR_TOTAL = [iv.VERDE, iv.LARANJA, iv.TEAL], iv.NAVY
RA_AZUL, RA_CLARO = iv.AZUL, iv.CINZA_CLARO
# painel de filtros: (chave, coluna da base, rótulo)
RA_FILTROS = [("eixo", RA_COL_EIXO, "Eixo"),
              ("status", RA_COL_STATUS, "Status"),
              ("territorio", "Território Identidade", "Território"),
              ("municipio", "Município", "Município"),
              ("secretaria", "Secretaria", "Secretaria"),
              ("executor", "Executor", "Executor"),
              ("programa", "Programa de Transferência de Recursos", "Programa"),
              ("escopo", "Escopo", "Escopo"),
              ("objeto", "Objeto", "Objeto"),
              ("prazo", "Prazo Contratual", "Prazo contratual")]
# filtros de data (intervalo de/até). Com um intervalo preenchido, ações sem
# data nessa coluna ficam de fora.
RA_DATAS = [("atualizacao", "Última Atualização", "Última atualização"),
            ("estudos", "Conclusão dos Estudos", "Conclusão dos estudos"),
            ("projeto", "Conclusão do Projeto", "Conclusão do projeto"),
            ("aviso", "Aviso de Licitação", "Aviso de licitação"),
            ("licitacao", "Licitação / Contratação",
             "Licitação / contratação"),
            ("os", "Ordem de Serviço", "Ordem de serviço"),
            # 26/11/2026 (PRV_ENTREGA_INICIAL da CONDER, ver importar_cronograma)
            ("entrega_inicial", "Previsão Entrega Inicial", "Previsão de entrega inicial"),
            ("entrega", "Entrega Obra", "Entrega da obra"),
            ("equipamentos", "Instalação Equipamentos",
             "Instalação de equipamentos"),
            ("funcionalidade", "Funcionalidade", "Funcionalidade")]
RA_SEM_INFO = "(não informado)"

# Filtro "30 maiores municípios" (pedido do usuário em 12/11/2026). Critério
# escolhido: POPULAÇÃO — estimativa IBGE 2026 (SIDRA, tabela 6579). Comparado
# com o eleitorado (TSE, aptos no 1º turno de 2024) e com o Censo 2022: os
# três dão as mesmas 30 cidades. Lista fixa, em ordem de população; revisar
# quando sair nova estimativa do IBGE (a 31ª hoje é Bom Jesus da Lapa).
RA_TOP30_FONTE = "30 maiores municípios por população (IBGE, estimativa 2026)"
RA_TOP30 = [
    "Salvador", "Feira de Santana", "Vitória da Conquista", "Camaçari",
    "Juazeiro", "Lauro de Freitas", "Itabuna", "Ilhéus", "Porto Seguro",
    "Barreiras", "Jequié", "Alagoinhas", "Teixeira de Freitas", "Eunápolis",
    "Simões Filho", "Luís Eduardo Magalhães", "Paulo Afonso",
    "Santo Antônio de Jesus", "Guanambi", "Valença", "Jacobina", "Serrinha",
    "Irecê", "Senhor do Bonfim", "Casa Nova", "Dias d'Ávila",
    "Campo Formoso", "Candeias", "Brumado", "Conceição do Coité"]

# População de cada um dos 30 acima — MESMA fonte/arquivo de RA_TOP30_FONTE
# (IBGE, "Estimativas da População Residente nos Municípios Brasileiros",
# data de referência 01/07/2026, arquivo oficial
# https://ftp.ibge.gov.br/Estimativas_de_Populacao/Estimativas_2026/estimativa_dou_2026.xlsx,
# aba "municípios", UF=BA). Conferido em 15/11/2026: a ordem de RA_TOP30
# bate exatamente com a ordem decrescente de população deste arquivo, e o
# 31º colocado é mesmo Bom Jesus da Lapa — usada para os indicadores da
# avaliação quantitativa (item 3.1 do pedido do usuário em 15/11/2026:
# per capita, gap de participação, Índice de Necessidade de Investimento).
RA_TOP30_POP = {
    "Salvador": 2_559_945, "Feira de Santana": 663_408,
    "Vitória da Conquista": 398_970, "Camaçari": 323_676,
    "Juazeiro": 257_616, "Lauro de Freitas": 221_023,
    "Itabuna": 196_041, "Ilhéus": 189_259, "Porto Seguro": 184_087,
    "Barreiras": 172_521, "Jequié": 169_623, "Alagoinhas": 161_682,
    "Teixeira de Freitas": 154_114, "Eunápolis": 121_577,
    "Simões Filho": 120_429, "Luís Eduardo Magalhães": 119_947,
    "Paulo Afonso": 119_686, "Santo Antônio de Jesus": 110_268,
    "Guanambi": 93_873, "Valença": 90_075, "Jacobina": 87_121,
    "Serrinha": 84_928, "Irecê": 79_105, "Senhor do Bonfim": 78_193,
    "Casa Nova": 76_416, "Dias d'Ávila": 75_516, "Campo Formoso": 75_311,
    "Candeias": 74_645, "Brumado": 74_617, "Conceição do Coité": 71_860,
}


def _chave_municipio(nome):
    """Só letras e números, sem acento e em maiúsculas: "Dias D'Ávila" e
    "DIAS D AVILA" viram a mesma chave."""
    s = unicodedata.normalize("NFKD", str(nome or ""))
    return "".join(c for c in s if c.isalnum()
                   and not unicodedata.combining(c)).upper()


RA_TOP30_CHAVES = {_chave_municipio(m) for m in RA_TOP30}
# Mesma chave normalizada de RA_TOP30_CHAVES, pra achar a população de um
# município pelo NOME COMO ELE VEM DA PLANILHA (pode diferir de RA_TOP30 em
# acento/maiúscula — ex.: "Dias D'Ávila" na planilha x "Dias d'Ávila" aqui),
# em vez de por igualdade exata de string — corrigido a pedido do usuário
# em 15/11/2026, depois de "Dias D'Ávila" sair com população 0 no teste.
RA_TOP30_POP_CHAVE = {_chave_municipio(nome): pop for nome, pop in RA_TOP30_POP.items()}

# ---- Carteira dos 30 maiores municípios: mapa oculto + gráfico/avaliação ---
# Pedido do usuário em 15/11/2026: o mapa de investimento por município sai
# de vista (mas as funções continuam existindo, religáveis por aqui), e no
# lugar entram um gráfico de colunas e uma avaliação quantitativa dos 30
# maiores municípios por população, antes da grade de cards.
RA_HTML_MOSTRAR_MAPA = True   # religado em 16/11/2026, com as cores do índice
RA_COR_SEM_ACAO_TOP30 = "#C3CAD5"   # 30 maiores sem ação no recorte
RA_COR_FORA_TOP30 = "#F1F3F6"       # demais municípios do estado

# Pesos do Índice de Necessidade de Investimento (0 a 100) — combinação
# ponderada e normalizada (min-max entre os 30) de: investimento per capita
# (invertido — quanto menor, maior a necessidade), gap de participação
# (população % menos investimento %), fração do investimento ainda em
# status iniciais da carteira (maturidade) e cobertura — nº de ações e de
# eixos atendidos (invertida — quanto menor a cobertura, maior a
# necessidade). Pedido do usuário em 15/11/2026; pesos documentados aqui
# porque a fórmula depende deles — mudar um sem mudar o outro descalibra o
# índice.
RA_PESOS_NECESSIDADE = {
    "per_capita": 0.40,
    "gap": 0.30,
    "maturidade": 0.20,
    "cobertura": 0.10,
}

# Classificação de maturidade da carteira por STATUS — mesmo código "NN -"
# no início do texto do Status já usado em todo o resto do módulo (ver
# re.sub em _acoes_do_municipio), aqui para decidir se o valor da ação
# ainda está em estágio inicial (estudo/projeto/licitação) ou já avançou
# para obra/conclusão. "14 - Obras Canceladas" fica de fora dos dois
# grupos — não é nem um bom nem um mau sinal de maturidade, é uma ação que
# saiu da carteira.
RA_CODIGOS_STATUS_INICIAL = {"03", "04", "05", "07", "08", "12", "13"}
RA_CODIGOS_STATUS_AVANCADO = {"01", "02", "09", "10"}

# Cores das 3 classes de prioridade (mesma paleta já usada nas faixas do
# mapa, RA_FAIXAS_MAPA — reaproveitadas aqui a pedido do usuário em
# 15/11/2026, sem inventar uma paleta nova): vermelho = Prioridade alta,
# laranja = Atenção, azul da marca (RA_AZUL) = Adequado.
RA_COR_PRIORIDADE_ALTA = "#D32F45"
RA_COR_ATENCAO = "#F0834E"
RA_COR_ADEQUADO = f"#{RA_AZUL}"


def _maturidade_status(status_bruto):
    """"inicial"/"avancado"/None (cancelada ou código não mapeado) a partir
    do código "NN - " no início do texto bruto do Status."""
    m = re.match(r"^\s*(\d+)\s*-", str(status_bruto or ""))
    codigo = m.group(1) if m else ""
    if codigo in RA_CODIGOS_STATUS_INICIAL:
        return "inicial"
    if codigo in RA_CODIGOS_STATUS_AVANCADO:
        return "avancado"
    return None
_ra_cache = None   # (caminho, data do arquivo, base)
_RA_TRAVA = threading.Lock()   # dois pedidos juntos não leem a planilha duas vezes

# PPTX (mesmas cores/fontes do slide do SSP)
# Mesma fonte do PPTX de referência (gerar_pptx_pac.py: FONTE = "Roboto")
# — antes "Segoe UI"/"Segoe UI Black" — corrigido a pedido do usuário em
# 14/11/2026. Sem um peso "Black" equivalente de Roboto já estabelecido no
# projeto, PE_FONTE_BLACK vira a mesma Roboto (o negrito já vem do
# estilo "b"/"k" marcado em cada chamada de escrever()).
PE_FONTE = iv.FONTE_PPTX
PE_FONTE_BLACK = iv.FONTE_PPTX
PE_COR = {"navy": iv.NAVY, "cinza": iv.CINZA_TEXTO, "gov": iv.AZUL_CLARO_MARCA,
          "subcab": iv.AZUL_CLARO_TEXTO}


# ---- utilitários ------------------------------------------------------------
def caminho_planilha():
    caminho = pac.caminho_recurso(RA_PLANILHA) if pac else RA_PLANILHA
    return caminho if os.path.exists(caminho) else None


def data_atualizacao_base():
    """Data/hora de modificação de "Ações do Cronograma.xlsx" — base própria
    do MONITORAMENTO, independente da planilha do PAC (ver cabeçalho do
    módulo). Usada no cartão MONITORAMENTO da tela HOME — pedido do usuário
    em 14/11/2026. None se o arquivo não existir (tela HOME sem o cartão
    quebrar por causa disso)."""
    caminho = caminho_planilha()
    if caminho is None:
        return None
    return datetime.fromtimestamp(os.path.getmtime(caminho))


def pasta_downloads():
    pasta = getattr(pac, "PASTA_DOWNLOADS_PADRAO", None)
    if pasta and os.path.isdir(pasta):
        return pasta
    padrao = os.path.join(os.path.expanduser("~"), "Downloads")
    return padrao if os.path.isdir(padrao) else os.getcwd()


def _normalizar(texto):
    if texto is None or (isinstance(texto, float) and math.isnan(texto)):
        return ""
    s = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in s if not unicodedata.combining(c)).strip().lower()


def _pe_larg(texto, fs, estilo="n"):
    """Largura estimada (px) do texto em Segoe UI (o PowerPoint não mede)."""
    k = {"n": 0.52, "b": 0.56, "k": 0.64}[estilo]
    return sum(fs * k * (1.18 if c.isupper() else
                         (0.45 if c in " .,:;|/·'" else 1.0))
               for c in str(texto))


def _pe_fs(texto, largura, fs, estilo="n", minimo=11):
    while fs > minimo and _pe_larg(texto, fs, estilo) > largura:
        fs -= 1
    return fs


def _ra_numero(v):
    """Valor da base ("R$ 12.752.146,77", número ou vazio) em float.
    Revisão de 04/12/2026: regra única em conversoes.numero_br (a mesma do
    PAC); antes "1.234.567" virava 0 sem aviso."""
    return conversoes.numero_br(v)


def _ra_rs(v):
    if v >= 999.95e6:
        # "BI", "MI" e "mil" (pedido do usuário em 13/11/2026)
        return "R$ " + f"{v / 1e9:.2f}".replace(".", ",") + " BI"
    if v >= 1e6:
        return "R$ " + f"{v / 1e6:.1f}".replace(".", ",") + " MI"
    if v > 0:
        return f"R$ {v / 1e3:.0f} mil"
    return "R$ 0"


def _ra_qtd(q):
    return "1 ação" if q == 1 else f"{q:,} ações".replace(",", ".")


def _ra_larguras(dados, disponivel, fs_max=19.0):
    """Maior fonte (até fs_max) em que os valores cabem em 1 linha, com a
    largura de cada coluna (eixos + Total)."""
    n = len(dados["eixos"])
    linhas = dados["linhas"] + [dados["total"]]
    valores = [[lin["celulas"][j]["txt"] for lin in linhas
                if lin["celulas"][j]] for j in range(n)]
    palavras = [e.split() for e in dados["eixos"]]
    totais = [lin["total"]["txt"] for lin in linhas if lin["total"]]

    def largura(txts, fs, cab):
        maior = max([_pe_larg(t, fs, "b") for t in txts]
                    + [_pe_larg(p, min(fs, 12), "n") for p in cab] + [0])
        return maior + 10

    fs = fs_max
    while True:
        cols = [largura(valores[j], fs, palavras[j]) for j in range(n)]
        cols.append(largura(totais, fs + 2, ["Total"]))
        if sum(cols) <= disponivel or fs <= 10:
            break
        fs -= 0.5
    if sum(cols) > disponivel:
        cols = [c * disponivel / sum(cols) for c in cols]
    else:
        cols = [c + (disponivel - sum(cols)) / len(cols) for c in cols]
    return fs, cols


def _ra_opcao_filtro(serie):
    """Vazio vira "(não informado)" e grafias que só diferem em caixa ou
    espaços viram uma só."""
    s = serie.map(lambda v: " ".join(str(v).split()) if pd.notna(v) else "")
    s = s.where(s != "", RA_SEM_INFO)
    chave = s.str.casefold()
    return chave.map(s.groupby(chave).agg(lambda g: g.mode().iloc[0]))


def _ra_data(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return pd.NaT
    if isinstance(v, (datetime, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    t = str(v).strip()
    if not t:
        return pd.NaT
    formato = "%Y-%m-%d" if re.match(r"\d{4}-\d{2}-\d{2}", t) else None
    d = pd.to_datetime(t[:10] if formato else t, format=formato,
                       dayfirst=True, errors="coerce")
    return d.normalize() if pd.notna(d) else pd.NaT


def _ra_ordem(v):
    """Ordem natural: "36 Meses" antes de "120 Meses"."""
    return [(0, int(p)) if p.isdigit() else (1, p)
            for p in re.split(r"(\d+)", _normalizar(v))]


def _ra_brl(v):
    """1234.5 -> '1.234,50' (como a tabela da página mostra o valor)."""
    return f"{float(v):,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")


def _ra_texto_busca(v):
    """Célula como texto pesquisável: data em dd/mm/aaaa, número também no
    formato brasileiro, tudo sem acento e em minúsculas."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    if isinstance(v, (datetime, pd.Timestamp)):
        return f"{v:%d/%m/%Y}"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        txt = _ra_brl(v)
        return f"{v} {txt}" if float(v) != int(float(v)) else f"{int(float(v))} {txt}"
    return _normalizar(" ".join(str(v).split()))


def _ra_termos(termo):
    """Palavras do que foi digitado (sem acento, minúsculas)."""
    return [p for p in _normalizar(termo).split() if p]


def _ra_contem_todos(serie_txt, termos):
    """Linhas cujo texto (já normalizado) contém TODAS as palavras."""
    marca = pd.Series(True, index=serie_txt.index)
    for p in termos:
        marca &= serie_txt.str.contains(p, regex=False)
    return marca


def _ra_texto_coluna(tipo, serie):
    """Coluna da tabela como a página mostra, normalizada (busca por coluna)."""
    if tipo == "data":
        return serie.map(lambda d: f"{d:%d/%m/%Y}" if pd.notna(d) else "")
    if tipo == "valor":
        return serie.map(lambda v: _ra_brl(v or 0))
    if tipo == "pct":
        return serie.map(lambda v: _ra_pct_tabela(v))
    if tipo == "moeda":
        return serie.map(lambda v: _ra_brl(v) if v is not None and pd.notna(v) else "")
    return serie.map(_normalizar)


def _ra_pct_tabela(v):
    """Avanço (0 a 100) como a tabela mostra: "54,87%"; vazio sem dado."""
    if pd.isna(v):
        return ""
    return f"{float(v):.2f}".rstrip("0").rstrip(".").replace(".", ",") + "%"


RA_COL_AVANCO = "Avanço"


def _ra_num_avanco(v):
    """Número de uma célula de avanço: número como está; texto "54,87%",
    "54.87" ou "1.234,5" convertido (sem multiplicar). None sem dado."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    t = str(v).strip().replace("%", "").replace(" ", "")
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def _ra_avanco_pelo_formato(caminho, df):
    """Avanço (%) avaliado pelo TIPO/FORMATO de cada célula (pedido do
    usuário em 03/12/2026, mesma regra do PAC de 02/12/2026): célula com
    formato porcentagem ("0%", "0,00%") guarda a FRAÇÃO -> x100; formato
    número/geral já é o percentual (0,12 = 0,12%, sem a regra "<1 -> x100");
    texto ("54,87%") é convertido sem multiplicar. Se a leitura célula a
    célula (openpyxl) não casar com a do pandas, não multiplica nada e avisa."""
    numeros = [_ra_num_avanco(v) for v in df[RA_COL_AVANCO]]
    try:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
        try:
            ws = wb.worksheets[0]
            linhas = ws.iter_rows()
            cab = [str(c.value).strip() if c.value is not None else "" for c in next(linhas)]
            idx = cab.index(RA_COL_AVANCO)
            celulas = []
            for r in linhas:
                c = r[idx] if idx < len(r) else None
                v = getattr(c, "value", None)
                celulas.append((v, isinstance(v, (int, float)) and not isinstance(v, bool)
                                and "%" in str(getattr(c, "number_format", "") or "")))
        finally:
            wb.close()
        while len(celulas) > len(df) and all(v is None for v in [celulas[-1][0]]):
            celulas.pop()   # linhas vazias no fim da aba
        if len(celulas) != len(df):
            raise ValueError(f"{len(celulas)} linhas no openpyxl x {len(df)} no pandas")
        novos = []
        for (v_xl, eh_pct), n_pd in zip(celulas, numeros):
            n_xl = _ra_num_avanco(v_xl)
            if (n_xl is None) != (n_pd is None) or (n_pd is not None and abs(float(n_pd) - float(n_xl)) > 1e-9):
                raise ValueError("valores do openpyxl e do pandas não casam")
            novos.append(round(float(n_pd) * 100, 10) if (n_pd is not None and eh_pct) else n_pd)
        return novos
    except Exception as exc:
        log.warning("[Ações em Monitoramento] formato das células de %s não lido (%s); "
                    "usando os valores como estão (sem x100).", RA_COL_AVANCO, exc)
        return numeros


def _ra_base(caminho):
    """Planilha já preparada; só é lida de novo se o arquivo tiver mudado."""
    with _RA_TRAVA:
        return _ra_base_travada(caminho)


def _ra_base_travada(caminho):
    global _ra_cache
    data_arquivo = os.path.getmtime(caminho)
    if _ra_cache and _ra_cache[:2] == (caminho, data_arquivo):
        return _ra_cache[2]
    df = cache_bases.pronta("resumo", caminho)
    if df is None:
        df = _ra_montar_base(caminho)
        cache_bases.guardar_local("resumo", caminho, df)
    _ra_cache = (caminho, data_arquivo, df)
    return df


def _ra_montar_base(caminho):
    df = pd.read_excel(caminho, dtype=object)
    if RA_COL_AVANCO in df.columns:   # percentual pelo formato da célula, uma vez só
        df[RA_COL_AVANCO] = pd.Series(_ra_avanco_pelo_formato(caminho, df), index=df.index, dtype=object)
    faltando = [c for c in (RA_COL_EIXO, RA_COL_STATUS, RA_COL_VALOR,
                            RA_COL_ORCAMENTO) if c not in df.columns]
    if faltando:
        raise ValueError("coluna(s) ausente(s): " + ", ".join(faltando))
    df = df[df[RA_COL_EIXO].notna() & df[RA_COL_STATUS].notna()].copy()
    df = df.reset_index(drop=True)
    # texto de TODAS as colunas da base, normalizado, para a busca geral
    # (pedido do usuário em 17/11/2026)
    originais = list(df.columns)
    df["_busca"] = [" | ".join(_ra_texto_busca(v) for v in linha)
                    for linha in df[originais].itertuples(index=False, name=None)]
    df["_eixo"] = df[RA_COL_EIXO].astype(str).str.strip()
    # sem valor de investimento: usa o orçamento e marca para o asterisco
    investimento = df[RA_COL_VALOR].map(_ra_numero)
    orcamento = df[RA_COL_ORCAMENTO].map(_ra_numero)
    df["_orc"] = (investimento == 0) & (orcamento > 0)
    df["_valor"] = investimento.where(~df["_orc"], orcamento)
    # valores brutos, separados, pros gráficos Orçamento × Investimento
    # (pedido do usuário em 19/11/2026, ver _ra_graficos)
    df["_inv"], df["_orcv"] = investimento, orcamento
    # Secretaria: só a coluna "Secretaria" da própria base, vazio = NÃO
    # INFORMADA (19/12/2026; antes vinha do de-para Executor x Eixo) — ver
    # hierarquia_secretaria.py.
    hier = _modulo_hierarquia_secretaria()
    df.attrs["tem_coluna_secretaria"] = hier.coluna_secretaria(df) is not None
    df["Secretaria"] = hier.secretaria_da_base(df)
    for chave, coluna, _ in RA_FILTROS:
        if coluna in df.columns:
            df["_f_" + chave] = _ra_opcao_filtro(df[coluna])
    for chave, coluna, _ in RA_DATAS:
        if coluna in df.columns:
            df["_d_" + chave] = pd.to_datetime(df[coluna].map(_ra_data),
                                               errors="coerce")
    df["_top30"] = (df["Município"].map(_chave_municipio).isin(RA_TOP30_CHAVES)
                    if "Município" in df.columns else False)
    return df


# Seletor "ENTREGUE" (pedido do usuário em 13/11/2026): Obras Concluídas e
# Obras Inauguradas viram um só status, somando ações e valores. Não é
# filtro: não restringe o recorte e não é zerado pelo LIMPAR FILTROS.
RA_STATUS_ENTREGUE = "01 - Entregue"


def _ra_sem_num(status):
    """Status sem o prefixo numérico ("03 - Em obras" -> "Em obras"), SÓ pra
    escrita (dash, HTML, .pptx); a ordenação continua usando o valor completo
    — pedido do usuário em 17/11/2026."""
    return re.sub(r"^\d+\s*-\s*", "", str(status if status is not None else ""))


def _ra_juntar_entregues(base):
    """Cópia da base com os status de concluída/inaugurada trocados por
    RA_STATUS_ENTREGUE, e a lista dos status que foram juntados."""
    st = base["_f_status"]
    chave = st.map(lambda v: _normalizar(v).casefold())
    juntar = chave.str.contains("conclu") | chave.str.contains("inaugur")
    juntados = sorted(st[juntar].unique(), key=_ra_ordem)
    if not juntados:
        return base, []
    return base.assign(_f_status=st.where(~juntar, RA_STATUS_ENTREGUE)), juntados


# ---- gráficos da tela (pedido do usuário em 19/11/2026) ---------------------
# Logo abaixo dos cards macro: Orçamento × Investimento no total, por eixo,
# por status e pelos principais objetos, e o mapa da distribuição do
# investimento por município. Orçamento = coluna RA_COL_ORCAMENTO e
# Investimento = RA_COL_VALOR, cada uma somada por si (sem a troca do
# asterisco); o mapa usa _valor, o mesmo valor dos cards e quadros.
RA_GRAFICO_MAX_OBJETOS = 15


def _ra_chave_mapa(nome):
    """Município da planilha -> data-k do desenho do mapa (mesmos apelidos
    do MONITORAMENTO, ex.: grafias antigas)."""
    import relatorio_monitoramento as mon
    k = mon.normalizar(nome)
    return _chave_municipio(mon.APELIDOS_MUNICIPIO.get(k, k))


RA_CONC_TRIMESTRES = 9   # trimestres a partir do atual; depois, "AAAA+"


def _ra_eh_andamento(serie_status):
    em_andamento = {v: "andamento" in _normalizar(v).casefold() for v in serie_status.unique()}
    return serie_status.map(em_andamento).astype(bool)


def _ra_conclusao_andamento(df, com_ix=False):
    """Previsão de conclusão (data Entrega Obra) das obras em andamento do
    recorte, por trimestre — pedido do usuário em 24/11/2026. Colunas:
    vencidas (prazo antes de hoje), os próximos RA_CONC_TRIMESTRES
    trimestres a partir do atual, "AAAA+" (depois disso) e sem data. "pe" =
    chave do período para a janela de cards (ver api_cards)."""
    if not len(df) or "_d_entrega" not in df.columns:
        return {"colunas": [], "n": 0}
    a = df[_ra_eh_andamento(df["_f_status"])]
    if not len(a):
        return {"colunas": [], "n": 0}
    hoje = pd.Timestamp.today().normalize()
    d = a["_d_entrega"]
    cols = []

    def add(rot, sub, p, pe, tipo):
        cols.append({"rot": rot, "sub": sub, "qtd": int(len(p)), "valor": float(p["_valor"].sum()),
                     "orc": bool(p["_orc"].any()), "pe": pe, "tipo": tipo})
        if com_ix:   # HTML: ações de cada coluna (ver _html_conclusao_andamento)
            cols[-1]["ix"] = list(p.index)
            # tooltip por objeto (19/12/2026)
            cols[-1]["objs"] = dica_objetos.objetos_do_df(p, "_f_objeto", "_valor")
            cols[-1]["avanco"] = dica_objetos.avanco_medio(p[RA_COL_AVANCO] if RA_COL_AVANCO in p.columns else None)

    venc = a[d < hoje]
    if len(venc):
        add("Vencidas", "prazo já passou", venc, "venc", "venc")
    fut = a[d >= hoje]
    per = fut["_d_entrega"].dt.to_period("Q")
    q0 = hoje.to_period("Q")
    ult = q0 + (RA_CONC_TRIMESTRES - 1)
    tri = []
    for q in pd.period_range(q0, ult, freq="Q"):
        p = fut[per == q]
        ini = max(q.start_time.normalize(), hoje)
        tri.append((f"{q.quarter}º tri", str(q.year), p,
                    f"{ini:%Y-%m-%d}|{q.end_time:%Y-%m-%d}"))
    while tri and not len(tri[-1][2]):   # sem trimestres vazios no fim
        tri.pop()
    for rot, sub, p, pe in tri:
        add(rot, sub, p, pe, "tri")
    resto = fut[per > ult]
    if len(resto):
        add(f"{(ult + 1).year}+" if (ult + 1).quarter == 1 else f"{(ult + 1).quarter}º tri {(ult + 1).year}+",
            "em diante", resto, f"{(ult + 1).start_time:%Y-%m-%d}|", "tri")
    sem = a[d.isna()]
    if len(sem):
        add("Sem data", "não informada", sem, "sem", "sem")
    trimestral = cols
    # Visão semestral (chave "Semestral" do card, como na Previsão de
    # Conclusão da Fase do PAC — pedido do usuário em 25/11/2026): vencidas,
    # até dezembro do ano atual, 1º semestre do seguinte e, por último (em
    # vermelho), depois disso junto com as sem data.
    cols = []
    ano = hoje.year
    fim_ano = pd.Timestamp(ano, 12, 31)
    fim_sem = pd.Timestamp(ano + 1, 6, 30)
    if len(venc):
        add("Vencidas", "prazo já passou", venc, "venc", "venc")
    add(f"Até dez/{ano}", "a partir de hoje", fut[fut["_d_entrega"] <= fim_ano],
        f"{hoje:%Y-%m-%d}|{fim_ano:%Y-%m-%d}", "semestre")
    add(f"1º sem/{ano + 1}", "jan a jun", fut[(fut["_d_entrega"] > fim_ano) & (fut["_d_entrega"] <= fim_sem)],
        f"{fim_ano + pd.Timedelta(days=1):%Y-%m-%d}|{fim_sem:%Y-%m-%d}", "semestre")
    add(f"Após jun/{ano + 1}", "e sem data", pd.concat([fut[fut["_d_entrega"] > fim_sem], sem]),
        f"apos|{fim_sem + pd.Timedelta(days=1):%Y-%m-%d}", "apos")
    return {"colunas": trimestral, "semestre": cols, "n": int(len(a))}


def _html_conclusao_andamento(conc, pos):
    """Gráfico "Previsão de conclusão · obras em andamento" do HTML das
    Ações em Monitoramento, com a chave 3M | 6M (pedido do usuário em
    25/11/2026 — o mesmo do dash). As duas visões vão prontas; a chave só
    alterna qual aparece (classe conc-sem em .ra-sel-raiz, ver
    JS do clique em .ra-conc-chave). `pos`: índice da ação na base ->
    posição na lista de cards (.ra-qd-dados), usada pelo clique nas colunas."""
    if not conc.get("colunas"):
        return ""

    def graf(cols, cls):
        mx = max(c["qtd"] for c in cols) or 1
        partes = []
        for c in cols:
            h = max(3, round(c["qtd"] / mx * 100)) if c["qtd"] else 0
            nome = f'{c["rot"]} {c["sub"]}' if c["tipo"] == "tri" else c["rot"]
            if c["qtd"]:
                ix = ",".join(str(pos[i]) for i in c.get("ix", []) if i in pos)
                # tooltip por objeto, como no dash (19/12/2026); sem objeto, o title simples
                dica = dica_objetos.atributo(f"Conclusão · {nome}", c["qtd"], c["valor"],
                                             c.get("objs"), fmt=_ra_rs, avanco=c.get("avanco", (None, 0)))
                if not dica:
                    txt = (f'Conclusão prevista: {nome} — {c["qtd"]} obra{"s" if c["qtd"] != 1 else ""} · '
                           f'{_ra_rs(c["valor"])}{"*" if c["orc"] else ""} · clique para ver as obras')
                    dica = f' title="{_esc(txt)}"'
                extra = (f' ra-conc-clic" tabindex="0" role="button" data-ix="{ix}" '
                         f'data-nome="{_esc(nome)}"{dica}')
            else:
                extra = '"'
            partes.append(
                f'<div class="ra-conc-col ra-conc-{c["tipo"]}{extra}>'
                f'<div class="ra-conc-area"><span class="ra-conc-n">{c["qtd"] or ""}</span>'
                f'<i style="height:{h}%"></i></div>'
                f'<div class="ra-conc-rot">{_esc(c["rot"])}<small>{_esc(c["sub"])}</small></div></div>')
        return f'<div class="ra-conc-graf {cls}">{"".join(partes)}</div>'

    n = conc["n"]
    obras = f'{n} obra{"s" if n != 1 else ""}'
    return ('<section class="ra-conc">'
            '<div class="ra-conc-tit"><div><h2>PREVISÃO DE CONCLUSÃO · OBRAS EM ANDAMENTO</h2>'
            f'<small><span class="ra-conc-so-tri">{obras} · data de entrega da obra, por trimestre</span>'
            f'<span class="ra-conc-so-sem">{obras} · data de entrega da obra, por semestre</span>'
            '<span class="so-tela"> · clique numa coluna para ver as obras</span></small></div>'
            f'<button type="button" class="ra-conc-chave" role="switch" aria-checked="false" aria-label="{chave_periodo.ROTULO}" '
            'title="3M: por trimestre. 6M: por semestre — vencidas, até dezembro do ano atual, '
            '1º semestre do ano seguinte e depois disso (junto com as obras sem data).">'
            + chave_periodo.TRILHO + '</button></div>'
            + graf(conc["colunas"], "ra-conc-tri-graf") + graf(conc["semestre"], "ra-conc-sem-graf")
            + '</section>')


def _ra_linha_tempo(df, eixos):
    """Linha do tempo por eixo > executor (pedido do usuário em 24/11/2026):
    para cada grupo, a MAIOR data de cada marco (RA_FICHA_ESQUEMA["marcos"])
    entre as ações do recorte — o prazo mais longo do grupo em cada etapa.
    Datas em "AAAA-MM-DD"; "com" = ações com pelo menos um marco datado."""
    marcos = [(k, rot) for k, rot in RA_FICHA_ESQUEMA["marcos"] if "_d_" + k in df.columns]
    if not marcos or not len(df):
        return {"marcos": [], "eixos": []}
    cols = ["_d_" + k for k, _ in marcos]

    datas = [pd.to_datetime(df[c]).to_numpy(dtype="datetime64[ns]") for c in cols]
    com_data = df[cols].notna().any(axis=1).to_numpy()

    def resumo(ix):
        m = {}
        for (k, _), d in zip(marcos, datas):
            d = d[ix]
            d = d[~np.isnat(d)]
            if len(d):
                m[k] = str(d.max().astype("datetime64[D]"))
        return {"n": int(len(ix)), "com": int(com_data[ix].sum()), "m": m}

    def fim(g):
        return max(g["m"].values()) if g["m"] else ""

    saida = []
    por_eixo = agrupamentos.posicoes(df["_eixo"])
    por_executor = {}
    if "_f_executor" in df.columns:
        for (e, x), ix in agrupamentos.posicoes(df["_eixo"], df["_f_executor"]).items():
            por_executor.setdefault(e, []).append((x, ix))
    for e in eixos:
        if e not in por_eixo:
            continue
        g = {"nome": e, **resumo(por_eixo[e]), "ex": []}
        if e in por_executor:
            g["ex"] = [{"nome": x, **resumo(ix)} for x, ix in por_executor[e]]
            # maior prazo primeiro (sem nenhuma data por último); empate pelo nome
            g["ex"].sort(key=lambda x: x["nome"])
            g["ex"].sort(key=fim, reverse=True)
        saida.append(g)
    return {"marcos": [[k, rot] for k, rot in marcos], "eixos": saida}


def _ra_mapa_municipios(df, v_inv=None, v_valor=None, e_orc=None):
    """Mapa da distribuição do investimento por município do recorte:
    {data-k do desenho do mapa: [valor total, ações, tem orçamento,
    investimento, orçamento das ações sem investimento]} — o do dash
    (_ra_graficos) e o do HTML, ao lado da previsão de conclusão
    (_html_mapa_conclusao, pedido do usuário em 02/01/2027)."""
    mapa = {}
    if "Município" not in df.columns or not len(df):
        return mapa
    if v_inv is None:
        v_inv, v_valor = agrupamentos.numeros(df["_inv"]), agrupamentos.numeros(df["_valor"])
        e_orc = df["_orc"].to_numpy(dtype=bool)
    chave_de = {nome: _ra_chave_mapa(nome) for nome in df["Município"].unique()}
    por_municipio = agrupamentos.posicoes(df["Município"].map(chave_de))
    for k in sorted(por_municipio):
        if k:
            ix = por_municipio[k]
            mapa[k] = [float(v_valor[ix].sum()), int(len(ix)), bool(e_orc[ix].any()),
                       float(v_inv[ix].sum()), float(v_valor[ix][e_orc[ix]].sum())]
    return mapa


# Cores do mapa por município (as mesmas do dash: RA_MAPA_RAMPA/raMapaCores
# no JS da janela) — rampa de um tom, do claro ao escuro, classes por quintil
RA_MAPA_RAMPA = ["#CFE0F1", "#9DC1E4", "#5F9AD0", "#2F6FB3", "#0B4A8A"]
RA_MAPA_SEM_ACAO = "#E7EBF0"


def _ra_mapa_classes(mapa):
    """(cor de cada município, legenda [(cor, texto)]) com as quebras por
    quintil dos municípios com valor — a mesma conta de raPintarMapa (dash)."""
    vals = sorted(v[0] for v in mapa.values() if v[0] > 0)
    n = len(RA_MAPA_RAMPA)
    quebras = []
    for q in range(1, n):
        v = vals[min(len(vals) - 1, int(len(vals) * q / n))] if vals else 0
        if v > 0 and v not in quebras:
            quebras.append(v)
    primeira = n - 1 - len(quebras)

    def classe(v):
        c = 0
        while c < len(quebras) and v >= quebras[c]:
            c += 1
        return min(c + primeira, n - 1)

    cores = {k: (RA_MAPA_RAMPA[classe(v[0])] if v[0] > 0 else RA_MAPA_SEM_ACAO) for k, v in mapa.items()}
    limites = [0] + quebras
    legenda = []
    for i, ini in enumerate(limites):
        fim = limites[i + 1] if i + 1 < len(limites) else None
        txt = ((f"até {_ra_rs(fim)}" if i == 0 else f"{_ra_rs(ini)} a {_ra_rs(fim)}") if fim
               else f"acima de {_ra_rs(ini)}")
        legenda.append((RA_MAPA_RAMPA[primeira + i], txt))
    legenda.append((RA_MAPA_SEM_ACAO, "sem ação"))
    return cores, legenda


def _html_mapa_conclusao(mapa, fe="", fx="", fo=""):
    """Mapa "Distribuição do investimento por município" do HTML das Ações em
    Monitoramento, ao lado do gráfico da previsão de conclusão (16:9) e logo
    abaixo dele no celular — pedido do usuário em 02/01/2027; o mesmo mapa
    do dash. O desenho é o da página (.ra-mapa-guarda, copiado pelo JS em
    ligarMapaConc); aqui vão só as cores e as dicas do recorte. fe/fx/fo:
    eixo, secretaria e objeto do recorte (o clique num município abre os
    cards das ações dele, como as células dos quadros)."""
    if not mapa:
        return ""
    cores, legenda = _ra_mapa_classes(mapa)
    dados = {k: [cores[k], _ra_rs(v[0]) + ("*" if v[2] else ""), _ra_rs(v[3]), _ra_rs(v[4]), _ra_qtd(v[1])]
             for k, v in mapa.items()}
    n = sum(1 for v in mapa.values() if v[0] > 0)
    json_mapa = json.dumps(dados, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    itens = "".join(f'<span><i style="background:{cor}"></i>{_esc(txt)}</span>' for cor, txt in legenda)
    return ('<section class="ra-cm" '
            f'data-fe="{_esc(fe)}" data-fx="{_esc(fx)}" data-fo="{_esc(fo)}">'
            '<div class="ra-conc-tit"><div><h2>DISTRIBUIÇÃO DO INVESTIMENTO POR MUNICÍPIO</h2>'
            f'<small>{n} município{"s" if n != 1 else ""} com valor no recorte'
            '<span class="so-tela"> · clique num município para ver as ações</span></small></div></div>'
            '<div class="ra-cm-slot"></div>'
            f'<div class="ra-cm-leg">{itens}</div>'
            '<div class="ra-cm-nota">Cor pelo valor total (investimento + orçamento das ações sem '
            'investimento); classes por quintil.</div>'
            f'<script type="application/json" class="ra-cm-dados">{json_mapa}</script></section>')


def _ra_graficos(df, eixos):
    # Composição do VALOR TOTAL (mesma regra dos cards, pedido do usuário em
    # 19/11/2026): inv = Valor de Investimento; orc = Valor do Orçamento SÓ
    # das ações sem investimento (o orçamento de quem já tem investimento é
    # desconsiderado). inv + orc = soma de _valor = total dos cards.
    # Somas pelas posições das linhas de cada grupo (ver agrupamentos.py).
    v_inv, v_valor = agrupamentos.numeros(df["_inv"]), agrupamentos.numeros(df["_valor"])
    e_orc = df["_orc"].to_numpy(dtype=bool)

    def soma(ix):
        inv = float(v_inv[ix].sum())
        orc = float(v_valor[ix][e_orc[ix]].sum())
        return {"orc": orc, "inv": inv, "total": inv + orc, "qtd": int(len(ix))}

    total = soma(np.arange(len(df)))
    total["n_orc"] = int(df["_orc"].sum())
    total["n_inv"] = int((df["_inv"] > 0).sum())
    total["n_sem"] = int((df["_valor"] == 0).sum())
    ix_eixo = agrupamentos.posicoes(df["_eixo"])
    por_eixo = [{"nome": e, **soma(ix_eixo[e])} for e in eixos if e in ix_eixo]
    por_status = [{"nome": _ra_sem_num(st), "st": st, **soma(ix)}
                  for st, ix in sorted(sorted(agrupamentos.posicoes(df["_f_status"]).items(), key=lambda x: x[0]),
                                       key=lambda x: _ra_ordem(x[0]))]
    por_objeto, n_objetos = [], 0
    if "_f_objeto" in df.columns and len(df):
        grupos = [{"nome": o, "eixo": e, **soma(ix)}
                  for (e, o), ix in sorted(agrupamentos.posicoes(df["_eixo"], df["_f_objeto"]).items(),
                                           key=lambda x: x[0])]
        grupos.sort(key=lambda g: (-g["total"], -g["qtd"], g["nome"]))
        n_objetos = len(grupos)
        por_objeto = grupos[:RA_GRAFICO_MAX_OBJETOS]
    return {"total": total, "eixos": por_eixo, "status": por_status,
            "objetos": por_objeto, "n_objetos": n_objetos,
            "mapa": _ra_mapa_municipios(df, v_inv, v_valor, e_orc),
            "linha_tempo": _ra_linha_tempo(df, eixos),
            "conclusao": _ra_conclusao_andamento(df)}


def api_cards(filtros=None, alvo=None):
    """Cards das ações de uma célula dos quadros resumo (ou de uma barra dos
    gráficos) da tela — pedido do usuário em 19/11/2026, mesmo recurso do
    HTML. alvo = {"st": status completo, "ei": eixo, "ob": objeto,
    "mu": chave do município}; vazio = sem restrição naquela dimensão."""
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        dados = resumo_acoes_dados(caminho, filtros)
        base = _ra_base(caminho)
        if dados.get("entregue"):
            base, _ = _ra_juntar_entregues(base)
        df = base.loc[dados["ids"]]
        alvo = alvo or {}
        if alvo.get("st"):
            df = df[df["_f_status"] == alvo["st"]]
        if alvo.get("ei"):
            df = df[df["_eixo"] == alvo["ei"]]
        if alvo.get("ob") and "_f_objeto" in df.columns:
            df = df[df["_f_objeto"] == alvo["ob"]]
        # "pe": período da previsão de conclusão das obras em andamento
        # (gráfico do card Total do recorte — ver _ra_conclusao_andamento)
        if alvo.get("pe"):
            df = df[_ra_eh_andamento(df["_f_status"])]
            d, hoje = df["_d_entrega"], pd.Timestamp.today().normalize()
            if alvo["pe"] == "venc":
                df = df[d < hoje]
            elif alvo["pe"] == "sem":
                df = df[d.isna()]
            elif alvo["pe"].startswith("apos|"):
                # coluna "Após jun/AAAA e sem data" da visão semestral
                df = df[d.isna() | (d >= pd.Timestamp(alvo["pe"][5:]))]
            else:
                ini, _, fim = alvo["pe"].partition("|")
                marca = d >= pd.Timestamp(ini)
                if fim:
                    marca &= d <= pd.Timestamp(fim) + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
                df = df[marca]
        if alvo.get("ex") and "_f_executor" in df.columns:
            df = df[df["_f_executor"] == alvo["ex"]]
        if alvo.get("mu") and "Município" in df.columns:
            df = df[df["Município"].map(_ra_chave_mapa) == alvo["mu"]]
        # maior valor primeiro
        df = df.sort_values("_valor", ascending=False)
        return {"ok": True, **_dados_cards_acoes(df)}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao buscar as ações: {exc}"}


def api_mapa():
    """Desenho do mapa da Bahia (SVG, sem cor de dado) — pedido uma vez
    pela tela; quem pinta é o JS, com graficos.mapa de cada recorte."""
    try:
        return {"ok": True, "svg": _svg_mapa_base()}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Mapa indisponível: {exc}"}


# ---- dados ------------------------------------------------------------------
def _ra_linhas_do_recorte(caminho, filtros=None):
    """As linhas de _ra_base (já com as entregues juntadas, se pedido) no
    recorte de `filtros` — o MESMO critério de resumo_acoes_dados (conferido
    em tests/test_busca_dash.py), mas sem montar o dash: a busca geral em
    cards (api_busca_dash) roda a cada palavra digitada (27/12/2026)."""
    base = _ra_base(caminho)
    filtros = filtros or {}
    juntados = []
    if filtros.get("entregue"):
        base, juntados = _ra_juntar_entregues(base)
    marca = pd.Series(True, index=base.index)
    codigos = filtros.get("_codigos")
    if codigos is not None and "Código" in base.columns:
        marca &= base["Código"].astype(str).str.strip().isin({str(c).strip() for c in codigos})
    busca_geral = str(filtros.get("busca") or "").strip()
    if busca_geral:
        marca &= _ra_contem_todos(base["_busca"], _ra_termos(busca_geral))
    busca_cols = {r: str(t).strip() for r, t in (filtros.get("bcol") or {}).items() if str(t or "").strip()}
    if busca_cols:
        for rot, tipo, _c, serie in _ra_colunas_tabela(base):
            if rot in busca_cols:
                marca &= _ra_contem_todos(_ra_texto_coluna(tipo, serie), _ra_termos(busca_cols[rot]))
    if filtros.get("top30"):
        marca &= base["_top30"]
    for c, _, _ in RA_DATAS:
        if "_d_" + c not in base.columns:
            continue
        faixa = filtros.get("d_" + c) or {}
        de = pd.to_datetime(faixa.get("de") or None, errors="coerce")
        ate = pd.to_datetime(faixa.get("ate") or None, errors="coerce")
        if pd.notna(de) or pd.notna(ate):
            d = base["_d_" + c]
            marca &= d.notna()
            if pd.notna(de):
                marca &= d >= de
            if pd.notna(ate):
                marca &= d <= ate
    for c, _, _ in RA_FILTROS:
        valores = filtros.get(c)
        if not valores or "_f_" + c not in base.columns:
            continue
        if juntados and c == "status":
            valores = list(dict.fromkeys(RA_STATUS_ENTREGUE if v in juntados else v for v in valores))
        marca &= base["_f_" + c].isin(valores)
    return base[marca]


def resumo_acoes_dados(caminho, filtros=None):
    """Quadro por eixo e status, já formatado para a página e para o slide.
    filtros: {chave de RA_FILTROS: [valores], "d_<chave>": {de, ate},
    "_codigos": [Código, ...]}. "_codigos" (pedido do usuário em
    20/11/2026): restringe a base a estes valores da coluna "Código" ANTES
    de qualquer outro filtro — usado pela Apresentação CGAPE (HTML/slides
    MON_*) pra seguir exatamente o mesmo recorte da grade de filtros do
    MONITORAMENTO (relatorio_monitoramento.codigos_do_recorte), em vez dos
    filtros próprios deste overlay. None = sem essa restrição."""
    base = _ra_base(caminho)
    filtros = filtros or {}
    entregue = bool(filtros.get("entregue"))
    juntados = []
    if entregue:
        base, juntados = _ra_juntar_entregues(base)
    campos = [f for f in RA_FILTROS if "_f_" + f[0] in base.columns]
    sel = {c: filtros.get(c) for c, _, _ in campos if filtros.get(c)}
    if juntados and sel.get("status"):
        sel["status"] = list(dict.fromkeys(
            RA_STATUS_ENTREGUE if v in juntados else v for v in sel["status"]))

    campos_data = [f for f in RA_DATAS if "_d_" + f[0] in base.columns]
    sel_datas = {}
    for c, _, _ in campos_data:
        faixa = filtros.get("d_" + c) or {}
        de = pd.to_datetime(faixa.get("de") or None, errors="coerce")
        ate = pd.to_datetime(faixa.get("ate") or None, errors="coerce")
        if pd.notna(de) or pd.notna(ate):
            sel_datas[c] = (de, ate)

    top30 = bool(filtros.get("top30"))

    # Buscas digitadas (pedido do usuário em 17/11/2026): "busca" = geral,
    # em todas as colunas da base; "bcol" = {rótulo da coluna da tabela:
    # texto}, só naquela coluna. Todas as palavras precisam aparecer. Valem
    # como filtro: cards, quadros, tabela, Excel e HTML seguem o recorte.
    busca_geral = str(filtros.get("busca") or "").strip()
    busca_cols = {r: str(t).strip() for r, t in (filtros.get("bcol") or {}).items()
                  if str(t or "").strip()}
    marca_busca = pd.Series(True, index=base.index)
    codigos = filtros.get("_codigos")
    if codigos is not None and "Código" in base.columns:
        codigos_norm = {str(c).strip() for c in codigos}
        marca_busca &= base["Código"].astype(str).str.strip().isin(codigos_norm)
    if busca_geral:
        marca_busca &= _ra_contem_todos(base["_busca"], _ra_termos(busca_geral))
    if busca_cols:
        for rot, tipo, _c, serie in _ra_colunas_tabela(base):
            if rot in busca_cols:
                marca_busca &= _ra_contem_todos(_ra_texto_coluna(tipo, serie),
                                                _ra_termos(busca_cols[rot]))

    def marca_datas(com_top30=True):
        marca = marca_busca.copy()
        if top30 and com_top30:
            marca &= base["_top30"]
        for c, (de, ate) in sel_datas.items():
            d = base["_d_" + c]
            marca &= d.notna()
            if pd.notna(de):
                marca &= d >= de
            if pd.notna(ate):
                marca &= d <= ate
        return marca

    def recorte(exceto=None, com_top30=True):
        marca = marca_datas(com_top30)
        for c, valores in sel.items():
            if c != exceto:
                marca &= base["_f_" + c].isin(valores)
        return base[marca]

    df = recorte()

    # opções de cada filtro: o que existe dado o que os OUTROS filtros têm;
    # o que já foi escolhido fica na lista mesmo zerado, para poder desmarcar
    painel = []
    for c, _, rotulo in campos:
        qtd = recorte(c)["_f_" + c].value_counts()
        nomes = sorted(set(qtd.index) | set(sel.get(c, [])), key=_ra_ordem)
        painel.append({"chave": c, "rotulo": rotulo,
                       "opcoes": [{"v": v, "n": int(qtd.get(v, 0))}
                                  for v in nomes]})
    painel_datas = []
    for c, _, rotulo in campos_data:
        col = base["_d_" + c].dropna()
        painel_datas.append({
            "chave": c, "rotulo": rotulo,
            "min": f"{col.min():%Y-%m-%d}" if len(col) else "",
            "max": f"{col.max():%Y-%m-%d}" if len(col) else "",
            "n": int(df["_d_" + c].notna().sum())})

    # sem filtro: todos os eixos, mesmo sem ação; com filtro, só os que têm
    # ação; sempre do maior para o menor investimento
    por_eixo = df.groupby("_eixo")["_valor"].sum()
    # "_descricao": texto dos filtros do PAINEL que viraram "_codigos" (ver
    # relatorio_monitoramento.descrever_filtros) — sem ele, um recorte vindo
    # do painel aparecia como "Base completa." — pedido do usuário em
    # 20/11/2026.
    descricao_externa = str(filtros.get("_descricao") or "").strip()
    filtrado = bool(sel or sel_datas or top30 or busca_geral or busca_cols or descricao_externa)
    eixos = sorted(set(df["_eixo"]) if filtrado
                   else set(RA_EIXOS) | set(df["_eixo"]),
                   key=lambda e: (-por_eixo.get(e, 0), e))

    def celula(parte):
        if not len(parte):
            return None
        return {"txt": _ra_rs(float(parte["_valor"].sum()))
                + ("*" if parte["_orc"].any() else ""),
                "qtd": _ra_qtd(len(parte))}

    # Células dos quadros: cada uma soma só as suas linhas (posições), em vez
    # de filtrar a base inteira de novo (21/12/2026)
    v_linha, orc_linha = agrupamentos.numeros(df["_valor"]), df["_orc"].to_numpy(dtype=bool)

    def celula_ix(ix):
        if ix is None or not len(ix):
            return None
        return {"txt": _ra_rs(float(v_linha[ix].sum())) + ("*" if orc_linha[ix].any() else ""),
                "qtd": _ra_qtd(len(ix))}

    ix_st, ix_ei = agrupamentos.posicoes(df["_f_status"]), agrupamentos.posicoes(df["_eixo"])
    ix_st_ei = agrupamentos.posicoes(df["_f_status"], df["_eixo"])
    linhas = [{"status": st,
               "celulas": [celula_ix(ix_st_ei.get((st, e))) for e in eixos],
               "total": celula_ix(ix_st.get(st))}
              for st in sorted(df["_f_status"].unique())]
    total = {"status": "TOTAL",
             "celulas": [celula_ix(ix_ei.get(e)) for e in eixos],
             "total": celula(df)}
    # quadro Status × Objeto (pedido do usuário em 12/11/2026): colunas
    # agrupadas pelo eixo a que o objeto pertence, na MESMA ordem de eixos
    # do quadro acima; dentro do eixo, do maior para o menor investimento.
    # Objeto presente em mais de um eixo aparece em cada um deles.
    grupos_obj, colunas_obj = [], []
    if "_f_objeto" in df.columns:
        for e in eixos:
            parte_e = df[df["_eixo"] == e]
            if not len(parte_e):
                continue
            por_obj = parte_e.groupby("_f_objeto")["_valor"].agg(["sum", "size"])
            nomes = sorted(por_obj.index,
                           key=lambda o: (-por_obj.loc[o, "sum"], -por_obj.loc[o, "size"], o))
            grupos_obj.append({"eixo": e, "objetos": nomes})
            colunas_obj += [(e, o) for o in nomes]
    por_seo = agrupamentos.posicoes(df["_f_status"], df["_eixo"], df["_f_objeto"]) if colunas_obj else {}
    por_eo = agrupamentos.posicoes(df["_eixo"], df["_f_objeto"]) if colunas_obj else {}
    linhas_obj = [{"status": l["status"],
                   "celulas": [celula_ix(por_seo.get((l["status"], e, o)))
                               for e, o in colunas_obj],
                   "total": l["total"]}
                  for l in linhas] if colunas_obj else []
    total_obj = {"status": "TOTAL",
                 "celulas": [celula_ix(por_eo.get((e, o))) for e, o in colunas_obj],
                 "total": total["total"]}
    quadro_objeto = {"grupos": grupos_obj, "linhas": linhas_obj, "total": total_obj}

    # Cards de valor macro (pedido do usuário em 13/11/2026): sem os cards
    # dos 3 maiores eixos. VALOR TOTAL = estado todo (segue os demais
    # filtros, mas NÃO a chave dos 30 maiores); com a chave ligada, ao lado
    # direito entra o total dos 30 maiores municípios (= quadros, mapa, lista).
    vazio_card = {"txt": "R$ 0", "qtd": _ra_qtd(0)}
    df_estado = recorte(com_top30=False) if top30 else df

    def nota_asterisco(parte):
        # explicação do "*" logo abaixo do card (pedido do usuário em 13/11/2026)
        orc = parte[parte["_orc"]]
        if not len(orc):
            return ""
        return (f"* Inclui {RA_COL_ORCAMENTO} em {_ra_qtd(len(orc))} sem {RA_COL_VALOR} "
                f"({_ra_rs(float(orc['_valor'].sum()))}).")

    # "n": quantidade em número, pro bloco de destaque (valor grande +
    # quantidade de ações ao lado) — pedido do usuário em 19/11/2026
    cards = [{"rotulo": "VALOR TOTAL · ESTADO" if top30 else "VALOR TOTAL", "cor": RA_COR_TOTAL,
              **(celula(df_estado) or vazio_card), "n": int(len(df_estado)),
              "nota": nota_asterisco(df_estado)}]
    aviso_cards = ""
    if top30:
        cards.append({"rotulo": "VALOR TOTAL · 30 MAIORES MUNICÍPIOS", "cor": RA_CORES_TOP3[2],
                      **(celula(df) or vazio_card), "n": int(len(df)), "nota": nota_asterisco(df)})
        aviso_cards = ("O total do estado não segue a chave dos 30 maiores municípios; o total "
                       "dos 30 maiores, o mapa, os quadros e a lista seguem.")

    data_base = datetime.fromtimestamp(os.path.getmtime(caminho))
    nota = (f"Fonte: Ações do Cronograma, coluna {RA_COL_VALOR} "
            f"(base de {data_base:%d/%m/%Y}).")
    filtros_txt = ""
    if filtrado:
        def faixa_txt(de, ate):
            if pd.notna(de) and pd.notna(ate):
                return f"{de:%d/%m/%Y} a {ate:%d/%m/%Y}"
            return (f"a partir de {de:%d/%m/%Y}" if pd.notna(de)
                    else f"até {ate:%d/%m/%Y}")

        def resumo_filtros(limite):
            return "; ".join(
                ([descricao_externa] if descricao_externa else [])
                + ([RA_TOP30_FONTE] if top30 else [])
                + [f"{rotulo}: " + (", ".join(_ra_sem_num(v) if c == "status" else v for v in sel[c])
                                    if len(sel[c]) <= limite
                                  else f"{len(sel[c])} selecionado(s)")
                 for c, _, rotulo in campos if c in sel]
                + [f"{rotulo}: {faixa_txt(*sel_datas[c])}"
                   for c, _, rotulo in campos_data if c in sel_datas]
                + ([f'Busca: "{busca_geral}"'] if busca_geral else [])
                + [f'{rot} contém "{t}"' for rot, t in busca_cols.items()])
        escolhidos = resumo_filtros(3)
        if len(escolhidos) > 220:
            escolhidos = resumo_filtros(0)
        # lista completa (todos os valores escolhidos) para o topo do HTML
        filtros_txt = resumo_filtros(10 ** 6)
        nota = f"Filtros: {escolhidos}. {nota}"
        if top30:
            nota += " Valor total · estado: todos os municípios (sem a chave dos 30 maiores)."
    if juntados:
        nota += (" Status Entregue = "
                 + " + ".join(re.sub(r"^\d+\s*-\s*", "", s) for s in juntados) + ".")
    com_orcamento = df[df["_orc"]]
    if len(com_orcamento):
        nota += (f" * Inclui {RA_COL_ORCAMENTO} em "
                 f"{_ra_qtd(len(com_orcamento))} sem {RA_COL_VALOR} "
                 f"({_ra_rs(float(com_orcamento['_valor'].sum()))}).")
    sem_valor = int((df["_valor"] == 0).sum())
    if sem_valor:
        nota += (f" {_ra_qtd(sem_valor)} sem nenhum dos dois valores "
                 "somam R$ 0.")
    return {"eixos": eixos, "cards": cards,
            "graficos": _ra_graficos(df, eixos),
            "linhas": linhas, "total": total, "nota": nota,
            "quadro_objeto": quadro_objeto,
            "filtros": painel, "datas": painel_datas,
            "filtrado": filtrado, "vazio": df.empty, "top30": top30,
            "entregue": bool(juntados), "aviso_cards": aviso_cards, "filtros_txt": filtros_txt,
            "top30_fonte": RA_TOP30_FONTE,
            "ids": [int(i) for i in df.index],
            # dia/hora da base, ao lado de "base Ações do Cronograma" no
            # cabeçalho (pedido do usuário em 18/11/2026)
            "atualizado_em": f"{datetime.fromtimestamp(os.path.getmtime(caminho)):%d/%m/%Y às %Hh%M}",
            "versao": str(os.path.getmtime(caminho))}


def _ra_colunas_tabela(base):
    """[(rótulo, tipo, chave do filtro ou "", série)] da tabela de ações."""
    cols = [(rot, "txt", "", base[col].map(
                lambda v: " ".join(str(v).split()) if pd.notna(v) else ""))
            for col, rot in (("Código", "Código"), ("Ação", "Ação"))
            if col in base.columns]
    cols += [(rot, "txt", c, base["_f_" + c].where(
                 base["_f_" + c] != RA_SEM_INFO, ""))
             for c, _, rot in RA_FILTROS if "_f_" + c in base.columns]
    # Número do contrato logo depois do Executor (pedido do usuário em 03/12/2026)
    if "Número do Contrato" in base.columns:
        pos = next((i + 1 for i, c in enumerate(cols) if c[0] == "Executor"), len(cols))
        cols.insert(pos, ("Nº do contrato", "txt", "", base["Número do Contrato"].map(
            lambda v: " ".join(str(v).split()) if pd.notna(v) else "")))
    # Percentual de avanço logo depois do Status (pedido do usuário em 03/12/2026)
    if "Avanço" in base.columns:
        pos = next((i + 1 for i, c in enumerate(cols) if c[0] == "Status"), len(cols))
        cols.insert(pos, ("Avanço (%)", "pct", "", pd.to_numeric(base["Avanço"], errors="coerce")))
    cols.append(("Valor (R$)", "valor", "", base["_valor"]))
    cols += [(rot, "data", "d_" + c, base["_d_" + c])
             for c, _, rot in RA_DATAS if "_d_" + c in base.columns]
    # campos que o site da CONDER não exporta (importar_cronograma.EXTRAS —
    # pedido do usuário em 04/12/2026): só se a planilha já os tiver
    for col, rot, tipo in RA_COLS_EXTRAS:
        if col not in base.columns:
            continue
        if tipo == "moeda":
            serie = base[col].map(lambda v: _ra_numero(v) if pd.notna(v) else None)
            serie = serie.where(serie.notna() & (serie != 0), None)
        else:
            serie = base[col].map(lambda v: " ".join(str(v).split()) if pd.notna(v) else "")
        if col == "Valor do Contrato":
            # entre o Prazo contratual e o Valor (R$) — pedido de 04/12/2026
            pos = next((i for i, c in enumerate(cols) if c[0] == "Valor (R$)"), len(cols))
            cols.insert(pos, (rot, tipo, "", serie))
        else:
            cols.append((rot, tipo, "", serie))
    return cols


# (coluna da planilha, rótulo na tabela, tipo) — ver importar_cronograma.EXTRAS
# Ordem (pedido de 04/12/2026): Observações logo depois de Funcionalidade
# (última data), Endereço logo antes da Câmera; o Valor do contrato vai
# para antes do Valor (R$) (ver _ra_colunas_tabela)
RA_COLS_EXTRAS = [
    ("Valor do Contrato", "Valor do contrato (R$)", "moeda"),
    ("Observações", "Observações", "longo"),
    ("Processo SEI", "Processo SEI", "txt"),
    ("Endereço", "Endereço", "txt"),
    ("Link da Câmera", "Câmera", "link"),
    ("Link de Localização", "Localização", "link"),
    ("Link Monitora Bahia", "Monitora Bahia", "link"),
    ("Link POLO", "POLO", "link"),
]


def resumo_acoes_tabela(caminho):
    """Todas as linhas da base para a tabela da página."""
    base = _ra_base(caminho)
    cols = _ra_colunas_tabela(base)
    series = []
    for _rot, tipo, _c, s in cols:
        if tipo == "data":
            s = s.map(lambda d: f"{d:%Y-%m-%d}" if pd.notna(d) else "")
        elif tipo == "valor":
            s = s.astype(float).round(2)
        elif tipo in ("pct", "moeda"):
            s = pd.to_numeric(s, errors="coerce")
            s = s.round(2).astype(object).where(s.notna(), None)
        series.append(s.tolist())
    return {"colunas": [{"rotulo": r, "tipo": t, "filtro": c}
                        for r, t, c, _ in cols],
            "linhas": [list(v) for v in zip(*series)],
            "orc": base["_orc"].astype(bool).tolist(),
            "versao": str(os.path.getmtime(caminho))}


def gerar_xlsx_resumo_acoes(caminho_base, dados, caminho):
    """Planilha (.xlsx) das ações do recorte."""
    base = _ra_base(caminho_base)
    linhas = base.iloc[dados["ids"]]
    tabela = pd.DataFrame({rot: s.loc[linhas.index]
                           for rot, _t, _c, s in _ra_colunas_tabela(base)})
    tabela.insert(tabela.columns.get_loc("Valor (R$)") + 1,
                  "Valor do orçamento?",
                  linhas["_orc"].map({True: "Sim", False: ""}))
    with pd.ExcelWriter(caminho, engine="openpyxl") as escritor:
        tabela.to_excel(escritor, index=False, sheet_name="Ações")
        pd.DataFrame({"Resumo": [dados["nota"]]}).to_excel(
            escritor, index=False, sheet_name="Filtros")
        ws = escritor.sheets["Ações"]
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        tipos = {rot: t for rot, t, _c, _s in _ra_colunas_tabela(base)}
        for i, nome in enumerate(tabela.columns, start=1):
            letra = ws.cell(row=1, column=i).column_letter
            tipo = tipos.get(nome, "txt")
            largura = {"data": 13, "valor": 18, "moeda": 18, "pct": 12, "link": 40, "longo": 80}.get(tipo)
            if largura is None:
                maior = tabela[nome].astype(str).str.len().quantile(.9)
                largura = max(len(nome) + 2, min(60, int(maior or 0) + 2))
            ws.column_dimensions[letra].width = largura
            formato = {"data": "DD/MM/YYYY", "moeda": '"R$" #,##0.00',
                       "valor": '"R$" #,##0.00', "pct": '0.00"%"'}.get(tipo)
            if formato:
                for cel in ws[letra][1:]:
                    cel.number_format = formato
        escritor.sheets["Filtros"].column_dimensions["A"].width = 120


def gerar_pptx_resumo_acoes(dados, caminho):
    """Slide único (16:9, editável, com tabela nativa) do resumo."""
    from lxml import etree
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt

    navy, branco = PE_COR["navy"], "FFFFFF"
    # D8DCE3 = cinza de borda da identidade única (era D9DFE8) — corrigido
    # a pedido do usuário em 14/11/2026.
    cinza, linha_tab = PE_COR["cinza"], "D8DCE3"
    px = lambda v: Emu(int(v * 9525))   # noqa: E731 — slide de 1280 x 720 px

    def escrever(par, txt, tam, cor, estilo="n", alin=PP_ALIGN.LEFT):
        par.alignment = alin
        r = par.add_run()
        r.text = txt
        r.font.size = Pt(tam * 0.75)
        r.font.color.rgb = RGBColor.from_string(cor)
        r.font.name = PE_FONTE_BLACK if estilo == "k" else PE_FONTE
        # "k" (antes a fonte "Segoe UI Black" fazia o peso sozinha) agora
        # é a mesma Roboto do resto do PPTX — sem um peso Black dedicado,
        # o negrito do python-pptx é quem carrega esse destaque agora;
        # sem isso "k" saía sem nenhum peso extra — corrigido a pedido do
        # usuário em 14/11/2026.
        r.font.bold = estilo in ("b", "k")
        return r

    def texto(x, y, w, h, linhas, alin=PP_ALIGN.LEFT, vert=MSO_ANCHOR.TOP):
        tf = slide.shapes.add_textbox(px(x), px(y), px(w), px(h)).text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = vert
        for i, (txt, tam, cor, estilo) in enumerate(linhas):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            escrever(par, txt, tam, cor, estilo, alin)
        return tf

    def retangulo(x, y, w, h, fundo, nome, raio=0):
        tipo = (MSO_SHAPE.ROUNDED_RECTANGLE if raio else MSO_SHAPE.RECTANGLE)
        s = slide.shapes.add_shape(tipo, px(x), px(y), px(w), px(h))
        if raio:
            s.adjustments[0] = min(0.5, raio / min(w, h))
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(fundo)
        s.line.fill.background()
        s.shadow.inherit = False
        s.name = nome

    def celula(cel, linhas, fundo, alin=PP_ALIGN.CENTER):
        tf = cel.text_frame
        tf.word_wrap = True
        for i, (txt, tam, cor, estilo) in enumerate(linhas):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            escrever(par, txt, tam, cor, estilo, alin)
        cel.vertical_anchor = MSO_ANCHOR.MIDDLE
        cel.margin_left = px(8 if alin == PP_ALIGN.LEFT else 4)
        cel.margin_right = px(4)
        cel.margin_top = cel.margin_bottom = px(1 if compacto else 2)
        cel.fill.solid()
        cel.fill.fore_color.rgb = RGBColor.from_string(fundo)
        # as bordas precisam vir antes do preenchimento no XML da célula
        tc_pr = cel._tc.get_or_add_tcPr()
        ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for i, lado in enumerate(("lnL", "lnR", "lnT", "lnB")):
            ln = etree.Element(f"{{{ns}}}{lado}", w="9525", cap="flat",
                               cmpd="sng", algn="ctr")
            sol = etree.SubElement(ln, f"{{{ns}}}solidFill")
            etree.SubElement(sol, f"{{{ns}}}srgbClr", val=linha_tab)
            tc_pr.insert(i, ln)

    def conteudo(c, tam, cor=navy, cor_qtd=cinza):
        if not c:
            return [("–", 10 if compacto else 15, cinza, "n")]
        tam_qtd = 9 if compacto else max(10.5, min(14, tam - 1.5))
        return [(c["txt"], tam, cor, "b"), (c["qtd"], tam_qtd, cor_qtd, "n")]

    compacto = len(dados["linhas"]) > 5

    prs = Presentation()
    prs.slide_width, prs.slide_height = px(1280), px(720)
    slide = prs.slides.add_slide(prs.slide_layouts[5])   # só título

    retangulo(0, 0, 1280, 92, navy, "Cabeçalho")
    titulo = slide.shapes.title
    titulo.left, titulo.top = px(36), px(16)
    titulo.width, titulo.height = px(960), px(38)
    tf = titulo.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    escrever(tf.paragraphs[0], "AÇÕES EM MONITORAMENTO", 26,
             branco, "k")
    arvore = slide.shapes._spTree
    arvore.remove(titulo._element)
    arvore.append(titulo._element)
    texto(36, 56, 960, 18,
          [("COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS",
            11.5, PE_COR["subcab"], "b")])
    texto(994, 26, 250, 40,
          [("GOVERNO DO ESTADO DA BAHIA", 12, PE_COR["gov"], "b"),
           ("CASA CIVIL", 12, PE_COR["gov"], "b")], PP_ALIGN.RIGHT)

    cards = dados["cards"]
    larg = min(400, (1208 - 16 * (len(cards) - 1)) / len(cards))
    for i, c in enumerate(cards):
        x = 36 + i * (larg + 16)
        y, h = (104, 82) if compacto else (110, 122)
        retangulo(x, y, larg, h, RA_CLARO, f"Card {c['rotulo']}", raio=8)
        retangulo(x, y, 6, h, c["cor"], f"Marca {c['rotulo']}")
        if compacto:
            texto(x + 24, y + 6, larg - 36, 16, [(c["rotulo"], 12, cinza, "b")])
            texto(x + 24, y + 22, larg - 36, 36,
                  [(c["txt"], _pe_fs(c["txt"], larg - 36, 28, "k", 16),
                    RA_AZUL, "k")], vert=MSO_ANCHOR.MIDDLE)
            texto(x + 24, y + 59, larg - 36, 20, [(c["qtd"], 15, cinza, "b")])
        else:
            texto(x + 24, y + 12, larg - 36, 20,
                  [(c["rotulo"], 14, cinza, "b")])
            texto(x + 24, y + 32, larg - 36, 58,
                  [(c["txt"], _pe_fs(c["txt"], larg - 36, 40, "k", 20),
                    RA_AZUL, "k")], vert=MSO_ANCHOR.MIDDLE)
            texto(x + 24, y + 92, larg - 36, 24, [(c["qtd"], 17, cinza, "b")])

    eixos, linhas = dados["eixos"], dados["linhas"]
    n_lin, n_col = len(linhas) + 2, len(eixos) + 2
    if compacto:
        topo, cab, rod = 194, 42, 44
        alturas = [cab] + [(656 - topo - cab - rod) / len(linhas)] * len(linhas)
        alturas.append(rod)
    else:
        topo = 246
        alturas = [64] + [min(84, 252 / len(linhas))] * len(linhas) + [88]
    grade = slide.shapes.add_table(n_lin, n_col, px(36), px(topo), px(1208),
                                   px(sum(alturas)))
    grade.name = "Quadro resumo"
    tab = grade.table
    tab.first_row = tab.horz_banding = False
    larg_status = 200 if compacto else 140
    fs, larguras = _ra_larguras(dados, 1208 - larg_status,
                                10.5 if compacto else 19.0)
    fs_cab = min(fs, 12)
    fs_st, fs_rot = (10.5, 12) if compacto else (13, 15)
    tab.columns[0].width = px(larg_status)
    for j, w in enumerate(larguras, 1):
        tab.columns[j].width = px(w)
    for i, a in enumerate(alturas):
        tab.rows[i].height = px(a)

    celula(tab.cell(0, 0), [("Status", fs_rot, navy, "b")], branco,
           PP_ALIGN.LEFT)
    for j, e in enumerate(eixos, 1):
        celula(tab.cell(0, j), [(e, fs_cab, navy, "n")], branco)
    celula(tab.cell(0, n_col - 1), [("Total", fs_rot, branco, "b")], navy)

    for i, l in enumerate(linhas, 1):
        celula(tab.cell(i, 0), [(_ra_sem_num(l["status"]), fs_st, navy, "n")], branco,
               PP_ALIGN.LEFT)
        for j, c in enumerate(l["celulas"], 1):
            celula(tab.cell(i, j), conteudo(c, fs, RA_AZUL), branco)
        celula(tab.cell(i, n_col - 1), conteudo(l["total"], fs), branco)

    ult, tot = n_lin - 1, dados["total"]
    celula(tab.cell(ult, 0), [("TOTAL", fs_rot, navy, "b")], RA_CLARO,
           PP_ALIGN.LEFT)
    for j, c in enumerate(tot["celulas"], 1):
        celula(tab.cell(ult, j), conteudo(c, fs), RA_CLARO)
    celula(tab.cell(ult, n_col - 1),
           conteudo(tot["total"], fs + 2, branco, branco), navy)

    nota = texto(36, 664, 1208, 22, [(dados["nota"], 14, cinza, "n")])
    for par in nota.paragraphs:
        for r in par.runs:
            r.font.italic = True

    # ---- Status × Objeto: slide(s) seguinte(s), objetos agrupados pelo
    # eixo (mesma ordem do quadro Status × Eixo). Com muitos objetos o
    # quadro é dividido em partes, sem cortar um eixo ao meio; o Total vai
    # na última parte.
    q = dados.get("quadro_objeto") or {}
    if q.get("grupos"):
        compacto = True
        larg_st, larg_tot, fs_v = 170, 96, 11
        linhas_q = q["linhas"] + [q["total"]]

        def larg_col(k, nome):
            txts = [l["celulas"][k]["txt"] for l in linhas_q if l["celulas"][k]]
            palavras = [_pe_larg(p, 9.5, "n") for p in str(nome).split()] or [0]
            return max(max([_pe_larg(t, fs_v, "b") for t in txts] + [0]),
                       max(palavras)) + 12

        blocos, k = [], 0
        for g in q["grupos"]:
            ix = list(range(k, k + len(g["objetos"])))
            k += len(g["objetos"])
            blocos.append((g, ix, [max(58, larg_col(i, o))
                                   for i, o in zip(ix, g["objetos"])]))
        disp = 1208 - larg_st - larg_tot
        partes, atual, soma = [], [], 0
        for b in blocos:
            w = sum(b[2])
            if atual and soma + w > disp:
                partes.append(atual)
                atual, soma = [], 0
            atual.append(b)
            soma += w
        if atual:
            partes.append(atual)

        for n_parte, parte in enumerate(partes, 1):
            slide = prs.slides.add_slide(prs.slide_layouts[6])   # em branco
            retangulo(0, 0, 1280, 92, navy, "Cabeçalho")
            texto(36, 16, 960, 38, [("AÇÕES EM MONITORAMENTO", 26,
                                     branco, "k")], vert=MSO_ANCHOR.MIDDLE)
            texto(36, 56, 960, 18,
                  [("COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS "
                    "ESTRATÉGICAS", 11.5, PE_COR["subcab"], "b")])
            texto(994, 26, 250, 40,
                  [("GOVERNO DO ESTADO DA BAHIA", 12, PE_COR["gov"], "b"),
                   ("CASA CIVIL", 12, PE_COR["gov"], "b")], PP_ALIGN.RIGHT)
            sufixo = (f"  (parte {n_parte} de {len(partes)})"
                      if len(partes) > 1 else "")
            texto(36, 102, 1208, 22,
                  [("QUADRO RESUMO — STATUS × OBJETO" + sufixo, 15, navy, "b")])

            ultimo = n_parte == len(partes)
            ix = [i for _g, idx, _w in parte for i in idx]
            ws = [w for _g, _idx, wl in parte for w in wl]
            n_col = 1 + len(ix) + (1 if ultimo else 0)
            n_lin = 2 + len(q["linhas"]) + 1
            topo = 132
            h_g, h_o, h_t = 24, 44, 40
            h_l = min(46, (652 - topo - h_g - h_o - h_t) / max(1, len(q["linhas"])))
            alturas = [h_g, h_o] + [h_l] * len(q["linhas"]) + [h_t]
            # o que sobrar da largura vai para as colunas de objeto
            usado = larg_st + sum(ws) + (larg_tot if ultimo else 0)
            extra = max(0, 1208 - usado) / (len(ws) + (1 if ultimo else 0))
            grade = slide.shapes.add_table(n_lin, n_col, px(36), px(topo),
                                           px(1208), px(sum(alturas)))
            grade.name = "Quadro Status x Objeto"
            tab = grade.table
            tab.first_row = tab.horz_banding = False
            tab.columns[0].width = px(larg_st)
            for j, w in enumerate(ws, 1):
                tab.columns[j].width = px(w + extra)
            if ultimo:
                tab.columns[n_col - 1].width = px(larg_tot + extra)
            for i, a in enumerate(alturas):
                tab.rows[i].height = px(a)

            fs_st = 10.5 if len(q["linhas"]) > 5 else 13
            tab.cell(0, 0).merge(tab.cell(1, 0))
            celula(tab.cell(0, 0), [("Status", 12, navy, "b")], branco, PP_ALIGN.LEFT)
            j = 1
            for g, idx, _w in parte:
                if len(idx) > 1:
                    tab.cell(0, j).merge(tab.cell(0, j + len(idx) - 1))
                celula(tab.cell(0, j), [(g["eixo"], 10.5, navy, "b")], RA_CLARO)
                for o in g["objetos"]:
                    celula(tab.cell(1, j), [(o, 9.5, cinza, "n")], branco)
                    j += 1
            if ultimo:
                tab.cell(0, n_col - 1).merge(tab.cell(1, n_col - 1))
                celula(tab.cell(0, n_col - 1), [("Total", 12, branco, "b")], navy)

            for r, l in enumerate(q["linhas"], 2):
                celula(tab.cell(r, 0), [(_ra_sem_num(l["status"]), fs_st, navy, "n")], branco,
                       PP_ALIGN.LEFT)
                for j, i in enumerate(ix, 1):
                    celula(tab.cell(r, j), conteudo(l["celulas"][i], fs_v, RA_AZUL), branco)
                if ultimo:
                    celula(tab.cell(r, n_col - 1), conteudo(l["total"], fs_v), branco)
            ult = n_lin - 1
            celula(tab.cell(ult, 0), [("TOTAL", 12, navy, "b")], RA_CLARO, PP_ALIGN.LEFT)
            for j, i in enumerate(ix, 1):
                celula(tab.cell(ult, j), conteudo(q["total"]["celulas"][i], fs_v), RA_CLARO)
            if ultimo:
                celula(tab.cell(ult, n_col - 1),
                       conteudo(q["total"]["total"], fs_v + 1, branco, branco), navy)
            nota = texto(36, 664, 1208, 22, [(dados["nota"], 14, cinza, "n")])
            for par in nota.paragraphs:
                for r in par.runs:
                    r.font.italic = True
    prs.save(caminho)


# ---- HTML autônomo: mapa de investimento + quadro Status × Eixo ------------
# Pedido do usuário em 12/11/2026 (botão GERAR HTML da janela). Mesmas faixas
# do mapa do MONITORAMENTO (mesma base): até R$ 30 Mi, R$ 30–60 Mi e acima.
# "Gerar PDF" do HTML abre o detalhamento destes primeiros do ranking
RA_PDF_DETALHADOS = 4
RA_FAIXAS_MAPA = [(60e6, None, "#D32F45"), (30e6, 60e6, "#F0834E"),
                  (0, 30e6, "#2E75B6")]
RA_COR_SEM_ACAO = "#DCE1E8"


def _esc(t):
    return (str(t if t is not None else "").replace("&", "&amp;")
            .replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def _rs_cheio(v):
    return ("R$ " + f"{v:,.2f}").replace(",", "X").replace(".", ",").replace("X", ".")


def _cor_faixa(v):
    for minimo, maximo, cor in RA_FAIXAS_MAPA:
        if v > 0 and v >= minimo and (maximo is None or v < maximo):
            return cor
    return RA_COR_SEM_ACAO


def _investimento_por_municipio(caminho_base, dados):
    """({chave normalizada do geojson: {nome, valor, qtd, orc, eixos}} do
    recorte atual, a lista dos que não casaram com o geojson, dados dos
    cards de ação dos 30 maiores — ver _dados_cards_acoes_top30)."""
    import relatorio_monitoramento as mon
    base = _ra_base(caminho_base)
    if dados.get("entregue"):
        base, _ = _ra_juntar_entregues(base)
    df = base.iloc[dados["ids"]]
    if "Município" not in df.columns:
        return {}, [], {"campos": [], "acoes": []}
    chave = df["Município"].map(mon.normalizar).map(
        lambda k: mon.APELIDOS_MUNICIPIO.get(k, k))
    saida = {}
    for k, parte in df.groupby(chave):
        if not k:
            continue
        por_eixo = parte.groupby("_eixo")["_valor"].sum().sort_values(ascending=False)
        eixos_com_valor = [(e, float(v)) for e, v in por_eixo.items() if v > 0]
        # Maturidade da carteira (pedido do usuário em 15/11/2026, ver
        # RA_CODIGOS_STATUS_INICIAL/AVANCADO e _maturidade_status): soma do
        # _valor por grupo de status, à parte dos campos já formatados de
        # "acoes" — o índice de necessidade precisa do número bruto, não do
        # texto "R$ X Mi" que _acoes_do_municipio devolve.
        maturidade = parte["_f_status"].map(_maturidade_status)
        nome = parte["Município"].astype(str).str.strip().mode().iloc[0]
        top30 = _chave_municipio(nome) in RA_TOP30_CHAVES
        saida[k] = {"valor": float(parte["_valor"].sum()), "qtd": int(len(parte)),
                    # por objeto, pro tooltip do gráfico e do mapa (19/12/2026)
                    "objetos": (dica_objetos.lista(dica_objetos.objetos_do_df(parte, "_f_objeto", "_valor"), _ra_rs)
                                if top30 else []),
                    # avanço físico médio, pro velocímetro do tooltip (19/12/2026)
                    "avanco": (dica_objetos.avanco_medio(parte[RA_COL_AVANCO] if RA_COL_AVANCO in parte.columns else None)
                               if top30 else (None, 0)),
                    "orc": bool(parte["_orc"].any()),
                    "nome": nome,
                    "eixos": eixos_com_valor[:4],
                    "n_eixos": len(eixos_com_valor),
                    "valor_inicial": float(parte.loc[maturidade == "inicial", "_valor"].sum()),
                    "valor_avancado": float(parte.loc[maturidade == "avancado", "_valor"].sum()),
                    # detalhamento só dos 30 maiores (único uso: detalhe_rank
                    # do ranking dos 30) — era ~80% do tempo de cada recorte
                    # do HTML; otimizado em 23/11/2026 pro filtro de Objeto
                    "acoes": (_acoes_do_municipio(parte)
                              if _chave_municipio(nome) in RA_TOP30_CHAVES else [])}
    return saida, [], _dados_cards_acoes_top30(df)


def _dados_cards_acoes_top30(df):
    """Uma linha por ação dos 30 maiores municípios (RA_TOP30), pra janela de
    cards aberta ao clicar num objeto na grade Município > Status > Objeto
    (ver detalhe_rank/cartao_municipio) — pedido do usuário em 15/11/2026.
    Município/status/objeto na MESMA forma usada pelos data-* do clique (ver
    _acoes_do_municipio), pra o filtro em JS bater certo com a linha."""
    if "_top30" not in df.columns:
        return _dados_cards_acoes(df.iloc[0:0])
    return _dados_cards_acoes(df[df["_top30"]])


def _dados_cards_acoes(parte):
    """Uma linha por ação de `parte` pra janela de cards (ver
    _dados_cards_acoes_top30). "fs"/"ei"/"fx" = status (com o número, igual
    às linhas dos quadros), eixo e SECRETARIA (não Executor — tem que bater
    com a dimensão do recorte em .ra-quadros data-fx, ver _montar_recortes):
    usados pelo clique nas células dos quadros Status × Eixo/Objeto —
    pedido do usuário em 17/11/2026 (secretaria a partir de 18/11/2026)."""
    # "fi": linha da ação na base (_ra_base) — abre a Ficha Cadastral ao
    # clicar no card (pedido do usuário em 22/11/2026, ver api_ficha /
    # _fichas_mon_tabela)
    # "vn" (02/12/2026): investimento em número, pra ordenar os cards
    # (JS_CARDS_BUSCA) — "val" já vem formatado ("R$ 1,2 BI")
    # "mk" (02/01/2027): município no desenho do mapa (_ra_chave_mapa, com os
    # apelidos) — clique no mapa ao lado da previsão de conclusão do HTML
    campos = ["mu", "st", "ob", "nome", "mun", "ex", "ds", "av", "pz", "val", "orc",
              "fs", "ei", "fx", "fi", "vn", "mk"]
    if parte.empty:
        return {"campos": campos, "acoes": []}
    objeto = (parte["_f_objeto"] if "_f_objeto" in parte.columns
              else pd.Series(RA_SEM_INFO, index=parte.index))
    status = parte["_f_status"].map(lambda s: re.sub(r"^\d+\s*-\s*", "", str(s)))
    nome_acao = (parte["Ação"] if "Ação" in parte.columns else objeto).map(
        lambda v: " ".join(str(v).split()) if pd.notna(v) else "")
    executor = (parte["Executor"] if "Executor" in parte.columns
                else pd.Series("", index=parte.index)).fillna("")
    if "Detalhamento Escopo" in parte.columns:
        descricao = parte["Detalhamento Escopo"]
    elif "Escopo" in parte.columns:
        descricao = parte["Escopo"]
    else:
        descricao = pd.Series("", index=parte.index)
    descricao = descricao.fillna("")
    avanco = (pd.to_numeric(parte["Avanço"], errors="coerce") if "Avanço" in parte.columns
              else pd.Series(float("nan"), index=parte.index))
    prazo = (parte["_d_entrega"] if "_d_entrega" in parte.columns
             else pd.Series(pd.NaT, index=parte.index))
    f_sec = (parte["_f_secretaria"] if "_f_secretaria" in parte.columns
             else pd.Series("", index=parte.index))
    municipio = (parte["Município"] if "Município" in parte.columns
                 else pd.Series("", index=parte.index))
    chave_mapa = {m: (_ra_chave_mapa(m) if pd.notna(m) else "") for m in municipio.unique()}

    acoes = []
    for i in parte.index:
        av, pz, nome = avanco.loc[i], prazo.loc[i], str(nome_acao.loc[i]).strip()
        mu = municipio.loc[i]
        acoes.append([
            _chave_municipio(mu), status.loc[i], objeto.loc[i],
            nome or str(objeto.loc[i]),
            str(mu).strip() if pd.notna(mu) else "",
            str(executor.loc[i]).strip(), " ".join(str(descricao.loc[i]).split()),
            # 2 casas e sem virar 100 (99,95 aparecia 100% no card e 99,9% na ficha)
            conversoes.avanco_para_card(av) if pd.notna(av) else None,
            pz.strftime("%d/%m/%Y") if pd.notna(pz) else "A definir",
            _ra_rs(float(parte.loc[i, "_valor"])) + ("*" if bool(parte.loc[i, "_orc"]) else ""),
            bool(parte.loc[i, "_orc"]),
            str(parte.loc[i, "_f_status"]), str(parte.loc[i, "_eixo"]), str(f_sec.loc[i]),
            int(i),
            round(float(parte.loc[i, "_valor"]), 2),
            chave_mapa.get(mu, ""),
        ])
    return {"campos": campos, "acoes": acoes}


# ---- Ficha Cadastral das ações em monitoramento ----------------------------
# Pedido do usuário em 22/11/2026 ("adicione o recurso de ficha cadastral
# para as ações em monitoramento"): mesmo desenho da ficha do PAC
# (JS_FICHA_VISUAL em "CGAPE - BALANÇO PAC.py", FichaVisual.generica) —
# cabeçalho do card com o velocímetro do avanço, os marcos da planilha numa
# linha do tempo logo abaixo e os demais campos em seções. Esquema: chaves
# dos valores de _ficha_mon_valores.
RA_FICHA_ESQUEMA = {
    "rotulo_item": "Código",
    # pino de localização sempre ao lado do município (09/12/2026): sem o
    # Link de Localização da obra, abre o município no mapa (FichaVisual)
    "uf_mapa": "Bahia",
    "destaques": [["Conclusão prevista (entrega)", "entrega", ""],
                  ["Status", "status", "fv-destaque-menor"],
                  ["Valor do orçamento", "orcamento_curto", ""],
                  ["Investimento", "valor_card", "fv-destaque-investimento"]],
    "marcos": [["estudos", "Conclusão dos Estudos"], ["projeto", "Conclusão do Projeto"],
               ["aviso", "Aviso de Licitação"], ["licitacao", "Licitação / Contratação"],
               ["os", "Ordem de Serviço"], ["entrega_inicial", "Previsão de Entrega Inicial"],
               ["entrega", "Entrega da Obra"],
               ["equipamentos", "Instalação de Equipamentos"], ["funcionalidade", "Funcionalidade"]],
    "secoes": [
        # Observações logo abaixo da linha do tempo dos prazos (09/12/2026);
        # campo extra da CONDER (04/12/2026)
        {"titulo": "Observações", "opcional": True, "campos": [["observacoes", "Observações"]]},
        {"titulo": "Execução", "campos": [
            ["item", "Código"], ["eixo", "Eixo"], ["objeto_tipo", "Objeto"], ["escopo", "Escopo"],
            ["territorio", "Território de Identidade"], ["municipio", "Município"],
            ["endereco", "Endereço"],
            ["secretaria", "Secretaria"], ["executor", "Executor"],
            ["responsavel", "Responsável Informação"],
            ["programa", "Programa de Transferência de Recursos"]]},
        {"titulo": "Contratação", "campos": [
            ["contratada", "Empresa Contratada"], ["contrato", "Número do Contrato"],
            ["prazo_contratual", "Prazo Contratual"], ["processo_sei", "Processo SEI"]]},
        {"titulo": "Financeiro", "campos": [
            ["orcamento", "Valor do Orçamento"], ["investimento", "Valor de Investimento"],
            ["valor_contrato", "Valor do Contrato"]]},
        {"titulo": "Situação", "campos": [
            ["status", "Status"], ["avanco_ideal", "Avanço Ideal"],
            ["faixa_atraso", "Faixa de Atraso (De Avanço)"], ["dias_atraso", "Dias em Atraso (De Marco)"],
            ["atualizacao", "Última Atualização"]]},
        # campos extras da CONDER (04/12/2026): links (o desenho da ficha
        # transforma endereço http(s) em link clicável)
        {"titulo": "Links", "opcional": True, "campos": [
            ["link_camera", "Câmera"], ["link_localizacao", "Localização"],
            ["link_monitora", "Monitora Bahia"], ["link_polo", "POLO"]]},
        {"titulo": "Usina Fotovoltaica", "opcional": True, "campos": [
            ["fotovoltaica", "Fotovoltaica"], ["fv_diag", "Diagnóstico Energético"],
            ["fv_proj", "Projeto Executivo aprovado e Adequação SEs"],
            ["fv_parecer", "Parecer Concessionária (mini/micro geração)"],
            ["fv_pedidos", "Emissão pedidos compra materiais"], ["fv_receb", "Recebimento materiais"],
            ["fv_obras", "Execução obras"], ["fv_comiss", "Comissionamento"],
            ["fv_usina", "Usina fotovoltaica incorporada"], ["fv_trein", "Treinamentos e Manuais"]]},
    ],
}
# chave do valor -> coluna da planilha (texto como está)
_RA_FICHA_TEXTO = {
    "item": "Código", "eixo": "Eixo", "objeto_tipo": "Objeto", "escopo": "Escopo",
    "territorio": "Território Identidade", "municipio": "Município", "secretaria": "Secretaria",
    "executor": "Executor", "responsavel": "Responsável Informação",
    "programa": "Programa de Transferência de Recursos", "contratada": "Contratada",
    "contrato": "Número do Contrato", "prazo_contratual": "Prazo Contratual",
    "avanco_ideal": "Avanço Ideal", "faixa_atraso": "Faixa de Atraso (De Avanço)",
    "dias_atraso": "Dias em Atraso (De Marco)", "fotovoltaica": "Fotovoltaica",
    "endereco": "Endereço", "processo_sei": "Processo SEI",
    "link_camera": "Link da Câmera", "link_localizacao": "Link de Localização",
    "link_monitora": "Link Monitora Bahia", "link_polo": "Link POLO",
}
# etapas da usina fotovoltaica (percentuais)
_RA_FICHA_PCT = {
    "fv_diag": "Diagnóstico Energético", "fv_proj": "Projeto Executivo aprovado e Adequação SEs",
    "fv_parecer": "Parecer Concessionária conexão mini ou micro geração",
    "fv_pedidos": "Emissão pedidos compra materiais", "fv_receb": "Recebimento materiais",
    "fv_obras": "Execução obras", "fv_comiss": "Comissionamento",
    "fv_usina": "Usina fotovoltaica incorporada", "fv_trein": "Treinamentos e Manuais",
}
# campos fixos da tabela compacta do HTML (ordem das colunas)
_RA_FICHA_CAMPOS = (["objeto", "descricao", "avanco", "status", "valor_card", "orcamento",
                     "orcamento_curto", "investimento", "atualizacao", "valor_contrato", "observacoes"]
                    + list(_RA_FICHA_TEXTO) + list(_RA_FICHA_PCT)
                    + [c for c, _r in RA_FICHA_ESQUEMA["marcos"]])


def _ra_moeda_cheia(v):
    return ("R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")) if v else ""


def _ra_pct_txt(v):
    n = pd.to_numeric(v, errors="coerce")
    if pd.isna(n):
        return ""
    # inteiro; uma casa (truncada) só entre 99% e 100% (30/11/2026)
    v = float(n)
    if v >= 100:
        return "100%"
    if v > 99:
        return f"{int(v * 10) / 10:.1f}".replace(".", ",") + "%"
    # abaixo de 1%, até duas casas, como o card e o PAC (19/12/2026)
    if 0 < v < 1:
        return f"{round(v, 2):g}".replace(".", ",") + "%"
    return str(int(v + 0.5)) + "%"


def _ficha_mon_valores(base, i):
    """Valores (texto pronto) da ficha da ação na linha i de _ra_base."""
    r = base.loc[i]

    def txt(col):
        v = r.get(col) if col in r.index else None
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return ""
        if isinstance(v, (pd.Timestamp, datetime)):
            return f"{v:%d/%m/%Y}"
        return " ".join(str(v).split())

    def data(chave):
        v = r.get("_d_" + chave)
        return f"{v:%d/%m/%Y}" if v is not None and pd.notna(v) else txt(dict((c, col) for c, col, _ in RA_DATAS).get(chave, ""))

    nome = txt("Ação") or txt("Objeto")
    descricao = txt("Detalhamento Escopo") or txt("Escopo")
    inv, orc = float(r.get("_inv") or 0), float(r.get("_orcv") or 0)
    f = {
        "objeto": nome, "descricao": descricao, "avanco": _ra_pct_txt(r.get("Avanço")),
        "status": _ra_sem_num(txt(RA_COL_STATUS)),
        "valor_card": _ra_rs(float(r.get("_valor") or 0)) + ("*" if bool(r.get("_orc")) else ""),
        "orcamento": _ra_moeda_cheia(orc), "orcamento_curto": _ra_rs(orc) if orc else "",
        "investimento": _ra_moeda_cheia(inv), "atualizacao": data("atualizacao"),
        "valor_contrato": _ra_moeda_cheia(_ra_numero(r.get("Valor do Contrato")))
        if "Valor do Contrato" in r.index and pd.notna(r.get("Valor do Contrato")) else "",
        # observações com as quebras de linha (txt() juntaria tudo)
        "observacoes": str(r.get("Observações")).strip()
        if "Observações" in r.index and pd.notna(r.get("Observações")) else "",
    }
    for chave, col in _RA_FICHA_TEXTO.items():
        f[chave] = txt(col)
    for chave, col in _RA_FICHA_PCT.items():
        f[chave] = _ra_pct_txt(r.get(col)) if col in r.index else ""
    for chave, _rot in RA_FICHA_ESQUEMA["marcos"]:
        f[chave] = data(chave)
    return f


def _fichas_mon_tabela(parte):
    """Fichas de todas as ações de `parte` em tabela compacta pro HTML
    (nomes dos campos uma vez, cada ação uma lista) — "linhas" por "fi"."""
    linhas = {}
    for i in parte.index:
        f = _ficha_mon_valores(parte, i)
        linhas[str(int(i))] = [f.get(k, "") for k in _RA_FICHA_CAMPOS]
    return {"campos": _RA_FICHA_CAMPOS, "linhas": linhas, "esquema": RA_FICHA_ESQUEMA}


def api_busca_dash(filtros=None, limite=60):
    """Busca geral do dash em cards (busca_dash.py, 27/12/2026): as ações do
    recorte de `filtros` (com a busca digitada em filtros["busca"]), do
    maior investimento pro menor. Vão só os `limite` primeiros cards, com a
    quantidade e o investimento da busca inteira."""
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        df = _ra_linhas_do_recorte(caminho, filtros).sort_values("_valor", ascending=False, kind="stable")
        total = float(pd.to_numeric(df["_valor"], errors="coerce").fillna(0).sum())
        return {"ok": True, "n": int(len(df)), "total": round(total, 2),
                **_dados_cards_acoes(df.iloc[:max(1, int(limite or 60))])}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao buscar as ações: {exc}"}


def api_ficha(indice):
    """Ficha Cadastral de uma ação (linha `indice` de _ra_base) pro dash."""
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        base = _ra_base(caminho)
        i = int(indice)
        if i not in base.index:
            return {"ok": False, "mensagem": "Ação não encontrada."}
        return {"ok": True, "ficha": _ficha_mon_valores(base, i), "esquema": RA_FICHA_ESQUEMA}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao abrir a ficha: {exc}"}


def _acoes_do_municipio(parte):
    """Detalhamento do município no ranking, em 2 níveis (pedido do usuário
    em 13/11/2026): Município > Status > Objeto. Um grupo por status (na
    ordem dos status, 01, 02...), com investimento e quantidade somados;
    dentro dele, uma linha por objeto, do maior investimento para o menor."""
    objeto = (parte["_f_objeto"] if "_f_objeto" in parte.columns
              else pd.Series(RA_SEM_INFO, index=parte.index))
    tab = pd.DataFrame({"o": objeto, "s": parte["_f_status"], "v": parte["_valor"],
                        "orc": parte["_orc"]})
    saida = []
    for st in sorted(tab["s"].unique(), key=_ra_ordem):
        p = tab[tab["s"] == st]
        objetos = (p.groupby("o").agg(v=("v", "sum"), n=("v", "size"), orc=("orc", "any"))
                   .reset_index().sort_values(["v", "n"], ascending=False))
        saida.append({
            "status": re.sub(r"^\d+\s*-\s*", "", st),
            "valor": _ra_rs(float(p["v"].sum())) + ("*" if p["orc"].any() else ""),
            "qtd": _ra_qtd(len(p)),
            "objetos": [[g.o, _ra_qtd(int(g.n)) if g.n > 1 else "",
                         _ra_rs(float(g.v)) + ("*" if g.orc else "")]
                        for g in objetos.itertuples()]})
    return saida


_ra_mapa_base_cache = None


def _svg_mapa_base(largura=640):
    """Bahia em SVG só com o desenho: cada município com data-k (chave de
    _chave_municipio) e data-n (nome), sem cor de dado — quem pinta é o JS
    (ligarMapa), com as cores do recorte visível. O desenho não muda, então
    fica guardado para as próximas páginas."""
    global _ra_mapa_base_cache
    if _ra_mapa_base_cache:
        return _ra_mapa_base_cache
    import relatorio_monitoramento as mon
    geo = pac.carregar_geojson_municipios() if pac else None
    if not geo:
        return '<div class="sem-mapa">Mapa indisponível: falta municipios_bahia.geojson</div>'
    feats = geo["features"]
    pts = [p for f in feats for pol in mon._poligonos(f) for anel in pol for p in anel]
    minlon, maxlon = min(p[0] for p in pts), max(p[0] for p in pts)
    minlat, maxlat = min(p[1] for p in pts), max(p[1] for p in pts)
    cx = math.cos(math.radians((minlat + maxlat) / 2))
    esc_x = largura / ((maxlon - minlon) * cx)
    altura = (maxlat - minlat) * esc_x
    def projetar(lon, lat):
        return (lon - minlon) * cx * esc_x, (maxlat - lat) * esc_x

    def centro(anel):
        # centroide do polígono (fórmula da área); cai pra média dos pontos
        # se a área for ~0
        pts = [projetar(lon, lat) for lon, lat in anel]
        a = sx = sy = 0.0
        for (x1, y1), (x2, y2) in zip(pts, pts[1:] + pts[:1]):
            c = x1 * y2 - x2 * y1
            a += c
            sx += (x1 + x2) * c
            sy += (y1 + y2) * c
        if abs(a) < 1e-9:
            return (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts)), 0.0
        return (sx / (3 * a), sy / (3 * a)), abs(a) / 2

    caminhos = []
    for f in feats:
        nome = str(f["properties"].get("name", ""))
        aneis = [anel for pol in mon._poligonos(f) for anel in pol]
        d = "".join("M" + "L".join(
            "{:.1f},{:.1f}".format(*projetar(lon, lat)) for lon, lat in anel) + "Z" for anel in aneis)
        # centro do maior anel: onde vai o rótulo do município (ver
        # rotulosMapa no JS — só nos de Prioridade alta, pedido do usuário
        # em 16/11/2026)
        (px, py), _ = max((centro(anel) for anel in aneis if len(anel) > 2),
                          key=lambda c: c[1], default=((0.0, 0.0), 0.0))
        caminhos.append(f'<path d="{d}" fill="{RA_COR_FORA_TOP30}" '
                        f'data-k="{_chave_municipio(nome)}" data-n="{_esc(nome)}" '
                        f'data-cx="{px:.1f}" data-cy="{py:.1f}"/>')
    _ra_mapa_base_cache = (
        f'<svg class="mapa" viewBox="0 0 {largura:.0f} {altura:.0f}" role="img" '
        'aria-label="Mapa dos 30 maiores municípios pelo Índice de Necessidade">'
        + "".join(caminhos) + "</svg>")
    return _ra_mapa_base_cache


# ---- Avaliação da carteira dos 30 maiores municípios -----------------------
# Pedido do usuário em 15/11/2026 (substitui o mapa, oculto por
# RA_HTML_MOSTRAR_MAPA): indicadores quantitativos/comparativos e o Índice
# de Necessidade de Investimento de cada um dos 30 maiores municípios por
# população, usados no gráfico de colunas, na "Leitura da carteira" e no
# selo de cada cartão.
def _calcular_indicadores_carteira_top30(ranking):
    """[{pos_pop, nome, populacao, valor, qtd, orc, per_capita, pct_pop,
    pct_investimento, gap_participacao, fracao_inicial, n_eixos, indice,
    classe, cor_classe}], mediana_per_capita — um item por município de
    `ranking` (já na ordem de RA_TOP30, com os campos de
    _investimento_por_municipio ou os de reserva de município sem ação).
    A mediana usa só os municípios com ação no recorte atual, para o filtro
    não arrastar a mediana pra baixo com municípios zerados por ele."""
    investimento_total = sum(m["valor"] for m in ranking) or 1.0
    populacao_total = sum(RA_TOP30_POP.values()) or 1.0

    itens = []
    for i, m in enumerate(ranking):
        populacao = RA_TOP30_POP_CHAVE.get(_chave_municipio(m["nome"]), 0)
        per_capita = (m["valor"] / populacao) if populacao else 0.0
        pct_pop = populacao / populacao_total * 100
        pct_investimento = m["valor"] / investimento_total * 100
        base_maturidade = m.get("valor_inicial", 0.0) + m.get("valor_avancado", 0.0)
        fracao_inicial = (m.get("valor_inicial", 0.0) / base_maturidade
                          if base_maturidade else 0.0)
        itens.append({
            "pos_pop": i + 1, "nome": m["nome"], "populacao": populacao,
            "valor": m["valor"], "qtd": m["qtd"], "orc": m.get("orc", False),
            "per_capita": per_capita, "pct_pop": pct_pop,
            "pct_investimento": pct_investimento,
            "gap_participacao": pct_pop - pct_investimento,
            "fracao_inicial": fracao_inicial, "n_eixos": m.get("n_eixos", 0),
            "objetos": m.get("objetos") or [],
            "avanco": m.get("avanco") or (None, 0),
        })

    def minmax(valores):
        # 0.5 (meio da escala) quando todos os valores são iguais — não há
        # necessidade nem excesso relativo para distinguir.
        baixo, alto = min(valores), max(valores)
        if alto <= baixo:
            return [0.5] * len(valores)
        return [(v - baixo) / (alto - baixo) for v in valores]

    cobertura_qtd = minmax([it["qtd"] for it in itens])
    cobertura_eixo = minmax([it["n_eixos"] for it in itens])
    coberturas = [(a + b) / 2 for a, b in zip(cobertura_qtd, cobertura_eixo)]
    norm_per_capita = minmax([it["per_capita"] for it in itens])
    norm_gap = minmax([it["gap_participacao"] for it in itens])
    norm_maturidade = minmax([it["fracao_inicial"] for it in itens])
    pesos = RA_PESOS_NECESSIDADE

    for it, npc, ngap, nmat, cob in zip(
        itens, norm_per_capita, norm_gap, norm_maturidade, coberturas
    ):
        # per_capita e cobertura entram invertidos: quanto MENOR o valor
        # per capita/a cobertura, MAIOR a necessidade de investimento.
        it["indice"] = round(100 * (
            pesos["per_capita"] * (1 - npc)
            + pesos["gap"] * ngap
            + pesos["maturidade"] * nmat
            + pesos["cobertura"] * (1 - cob)
        ), 1)

    indices = pd.Series([it["indice"] for it in itens])
    q75, q50 = indices.quantile(0.75), indices.quantile(0.50)
    for it in itens:
        if it["indice"] >= q75:
            it["classe"], it["cor_classe"] = "Prioridade alta", RA_COR_PRIORIDADE_ALTA
        elif it["indice"] >= q50:
            it["classe"], it["cor_classe"] = "Atenção", RA_COR_ATENCAO
        else:
            it["classe"], it["cor_classe"] = "Adequado", RA_COR_ADEQUADO

    per_capitas_com_acao = [it["per_capita"] for it in itens if it["qtd"] > 0]
    mediana_per_capita = (float(pd.Series(per_capitas_com_acao).median())
                          if per_capitas_com_acao else 0.0)
    return itens, mediana_per_capita


def _gerar_leitura_carteira(itens, mediana_per_capita):
    """(html da lista dos 5 mais prioritários, html do parágrafo geral) —
    texto gerado a partir dos números de `itens` (ver
    _calcular_indicadores_carteira_top30), nunca um texto fixo."""
    por_investimento = sorted(itens, key=lambda it: -it["valor"])
    pos_investimento = {it["nome"]: i + 1 for i, it in enumerate(por_investimento)}
    prioritarios = sorted(itens, key=lambda it: -it["indice"])[:5]

    frases = []
    for it in prioritarios:
        delta = ((it["per_capita"] - mediana_per_capita) / mediana_per_capita * 100
                 if mediana_per_capita else 0.0)
        sentido = "acima" if delta >= 0 else "abaixo"
        frases.append(
            f'<li><b>{_esc(it["nome"])}</b>: {it["pos_pop"]}º mais populoso, '
            f'{pos_investimento[it["nome"]]}º em investimento; per capita de '
            f'{_esc(_rs_cheio(it["per_capita"]))}, {abs(delta):.0f}% {sentido} da '
            f'mediana dos 30; {it["fracao_inicial"] * 100:.0f}% do valor ainda em '
            'estudo/projeto/licitação.</li>'
        )

    total = sum(it["valor"] for it in itens) or 1.0
    valor_salvador = next(
        (it["valor"] for it in itens if _chave_municipio(it["nome"]) == _chave_municipio("Salvador")),
        0.0,
    )
    com_acao = sum(1 for it in itens if it["qtd"])
    abaixo_mediana = sum(1 for it in itens if it["qtd"] and it["per_capita"] < mediana_per_capita)
    paragrafo = (
        f'Salvador concentra {valor_salvador / total * 100:.0f}% do investimento '
        f'somado dos 30 maiores municípios por população. Entre os {com_acao} com '
        f'ação no recorte, {abaixo_mediana} têm investimento per capita abaixo da '
        'mediana do grupo — a desigualdade por habitante é maior do que a '
        'distribuição do investimento bruto, sozinha, sugere.'
    )
    return "".join(frases), paragrafo


# Geometria do gráfico de colunas (SVG) — ver _svg_grafico_investimento_top30.
# Margens esquerda/direita calibradas pelo texto mais largo que de fato
# aparece nelas (rótulo "R$ 1,04 BI" do eixo Y e o nome do último município,
# sempre "Conceição do Coité" — RA_TOP30 é fixa), medindo o getBBox() real
# no navegador: com as margens antigas (58/10) os rótulos mais largos do
# eixo Y e o nome da última coluna ficavam com as pontas cortadas pelo
# viewBox do SVG — corrigido a pedido do usuário em 15/11/2026.
RA_GRAFICO_LARGURA = 920
RA_GRAFICO_ALTURA = 260
RA_GRAFICO_MARGEM_ESQ = 68
RA_GRAFICO_MARGEM_DIR = 90
RA_GRAFICO_MARGEM_SUP = 34   # espaço para o rótulo das barras em destaque
RA_GRAFICO_MARGEM_INF = 108


def _svg_grafico_investimento_top30(itens, quebra, escala, vmax, mediana_per_capita):
    """Colunas (SVG puro, sem internet) do investimento dos 30 maiores
    municípios por população, na ordem de RA_TOP30 — substitui o mapa
    (RA_HTML_MOSTRAR_MAPA=False) a pedido do usuário em 15/11/2026. Cor por
    classe de prioridade (ver _calcular_indicadores_carteira_top30); traço
    pontilhado = investimento esperado pela população do município, pela
    mediana per capita dos que têm ação no recorte."""
    n = len(itens)
    largura_total = RA_GRAFICO_LARGURA
    altura_total = RA_GRAFICO_MARGEM_SUP + RA_GRAFICO_ALTURA + RA_GRAFICO_MARGEM_INF
    largura_util = largura_total - RA_GRAFICO_MARGEM_ESQ - RA_GRAFICO_MARGEM_DIR
    largura_col = largura_util / n if n else largura_util
    largura_barra = largura_col * 0.62
    base_y = RA_GRAFICO_MARGEM_SUP + RA_GRAFICO_ALTURA

    def y_de(valor):
        return base_y - (min(valor, escala) / escala * RA_GRAFICO_ALTURA if escala else 0)

    partes = []
    n_linhas_grade = 4
    for i in range(n_linhas_grade + 1):
        y = base_y - (RA_GRAFICO_ALTURA * i / n_linhas_grade)
        valor_linha = escala * i / n_linhas_grade
        partes.append(
            f'<line x1="{RA_GRAFICO_MARGEM_ESQ}" y1="{y:.1f}" x2="{largura_total - 6}" y2="{y:.1f}" '
            'class="grafico-grade"/>'
            f'<text x="{RA_GRAFICO_MARGEM_ESQ - 8}" y="{y + 4:.1f}" text-anchor="end" '
            f'class="grafico-eixo-y">{_esc(_ra_rs(valor_linha) if valor_linha else "R$ 0")}</text>'
        )

    for i, it in enumerate(itens):
        x = RA_GRAFICO_MARGEM_ESQ + i * largura_col + (largura_col - largura_barra) / 2
        tem_acao = it["qtd"] > 0
        y = y_de(it["valor"]) if tem_acao else base_y - 3
        altura_barra = max(0.0, base_y - y) if tem_acao else 3.0
        cor = it["cor_classe"] if tem_acao else "#D8DCE3"
        # investimento adequado esmaecido, pra destacar quem precisa de
        # atenção — pedido do usuário em 16/11/2026
        esmaecer = (' fill-opacity="0.35"'
                    if tem_acao and it["classe"] == "Adequado" else "")
        tip = (
            f'data-n="{_esc(it["nome"])}" data-pos="{it["pos_pop"]}" '
            f'data-v="{_esc(_ra_rs(it["valor"]) if tem_acao else "sem ação no recorte")}" '
            f'data-q="{_esc(_ra_qtd(it["qtd"]) if tem_acao else "")}" '
            f'data-pc="{_esc(_rs_cheio(it["per_capita"])) if it["populacao"] and tem_acao else ""}" '
            f'data-idx="{it["indice"]:.0f}" data-classe="{_esc(it["classe"])}"'
            # objetos do município (19/12/2026): [[objeto, qtd, "R$ ..."], ...]
            + (f' data-objetos="{_esc(json.dumps(it["objetos"], ensure_ascii=False, separators=(",", ":")))}"'
               f' data-avanco="{_esc(json.dumps([it["avanco"][0], it["avanco"][1], it["qtd"]]))}"'
               if tem_acao and it.get("objetos") else "")
        )
        partes.append(
            f'<rect class="barra-top30" tabindex="0" data-alvo="mun-card-{i}" '
            f'x="{x:.1f}" y="{y:.1f}" width="{largura_barra:.1f}" height="{altura_barra:.1f}" '
            f'rx="3" fill="{cor}"{esmaecer} {tip}><title>{_esc(it["nome"])}</title></rect>'
        )
        if quebra and it["valor"] == vmax:
            partes.append(
                f'<text x="{x + largura_barra / 2:.1f}" y="{y - 6:.1f}" text-anchor="middle" '
                'class="grafico-quebra">≈</text>'
            )
        if it["populacao"] and mediana_per_capita:
            y_esperado = y_de(mediana_per_capita * it["populacao"])
            if y_esperado >= RA_GRAFICO_MARGEM_SUP:
                partes.append(
                    f'<line x1="{x - 2:.1f}" y1="{y_esperado:.1f}" x2="{x + largura_barra + 2:.1f}" '
                    f'y2="{y_esperado:.1f}" class="grafico-esperado"/>'
                )
        centro_x = x + largura_barra / 2
        # rótulo de dados só nas barras em destaque (Prioridade alta e
        # Atenção), em duas linhas (número / unidade) para caber na coluna,
        # logo acima da própria barra — pedido do usuário em 16/11/2026
        if tem_acao and it["classe"] != "Adequado":
            numero, _, unidade = _ra_rs(it["valor"]).replace("R$ ", "").partition(" ")
            y2 = max(24.0, y - 4)
            partes.append(
                f'<text x="{centro_x:.1f}" y="{y2 - 10:.1f}" text-anchor="middle" '
                f'class="grafico-rotulo" fill="{cor}">{_esc(numero)}</text>'
                + (f'<text x="{centro_x:.1f}" y="{y2:.1f}" text-anchor="middle" '
                   f'class="grafico-rotulo-un" fill="{cor}">{_esc(unidade)}</text>' if unidade else ""))
        rotulo = it["nome"] if tem_acao else f'{it["nome"]} (sem ação)'
        partes.append(
            f'<text x="{centro_x:.1f}" y="{base_y + 14:.1f}" '
            f'transform="rotate(45 {centro_x:.1f} {base_y + 14:.1f})" '
            f'class="grafico-eixo-x{"" if tem_acao else " sem-acao"}">{_esc(rotulo)}</text>'
        )

    partes.append(
        f'<line x1="{RA_GRAFICO_MARGEM_ESQ}" y1="{base_y:.1f}" x2="{largura_total - 6}" '
        f'y2="{base_y:.1f}" class="grafico-eixo"/>'
    )
    return (
        f'<svg class="grafico-top30" viewBox="0 0 {largura_total} {altura_total}" '
        'role="img" aria-label="Investimento dos 30 maiores municípios por população">'
        + "".join(partes) + "</svg>"
    )


def _escopar_css(css, escopo, nao_escopar=()):
    """Prefixa cada seletor de nível superior do `css` (inclusive dentro de
    @media) com `escopo `, convertendo ":root" e "*" nos equivalentes
    escopados — usado para isolar o CSS do Monitoramento (`.mon-ra`) de
    qualquer CSS global da Apresentação CGAPE quando os dois aparecem na
    mesma página (pedido do usuário em 15/11/2026: "nada de seletores
    globais como header, main, body, .card, .cards, :root" vazando de um
    pro outro, nos dois sentidos). Reaproveita o MESMO texto de CSS usado
    pela página autônoma (gerar_html_resumo_acoes) em vez de manter uma
    segunda cópia, que haveria o risco de divergir dela com o tempo.

    `nao_escopar`: prefixos de seletor que saem de "escopo" sem nenhum
    prefixo — caso do tooltip #mon-dica, que fica fora de qualquer
    .mon-ra de propósito (ver montar_partes_html_monitoramento)."""
    # Comentários removidos ANTES de tudo: um comentário logo antes de um
    # seletor (ex.: antes de ":root{...}") entrava junto do texto do
    # seletor e quebrava a comparação exata com ":root"/"*" abaixo — bug
    # encontrado na validação em 15/11/2026 (as variáveis de cor --navy/
    # --azul ficavam indefinidas dentro de .mon-ra).
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)

    def pertence_a(sel, p):
        # sel é o próprio p, ou p seguido de combinador/pseudo-classe/classe/
        # atributo (ex.: "p .x", "p:hover", "p.aberta", "p[data-x]") — NUNCA
        # um id/classe diferente que só começa igual (ex.: "p2" não é "p").
        # Faltava o caso "p.classe" (sem espaço): "#ra-oc-fundo.aberta" caía
        # no escopo .mon-ra por engano (a janela nunca aparecia, pois o
        # elemento de verdade fica FORA de .mon-ra) — bug encontrado na
        # validação em 15/11/2026.
        if sel == p:
            return True
        if not sel.startswith(p):
            return False
        seguinte = sel[len(p)]
        return not (seguinte.isalnum() or seguinte in "-_")

    def prefixar_seletor(sel):
        sel = sel.strip()
        if not sel:
            return sel
        if any(pertence_a(sel, p) for p in nao_escopar):
            return sel
        if sel == ":root":
            return escopo
        if sel == "*":
            return f"{escopo}, {escopo} *"
        if sel.startswith(escopo):
            return sel
        return f"{escopo} {sel}"

    def prefixar_lista(seletores):
        return ", ".join(prefixar_seletor(s) for s in seletores.split(","))

    def processar_bloco(texto):
        saida, i, n = [], 0, len(texto)
        while i < n:
            if texto[i].isspace():
                i += 1
                continue
            fim_sel = texto.index("{", i)
            seletor = texto[i:fim_sel]
            if seletor.strip().startswith("@media"):
                j, profundidade = fim_sel + 1, 1
                while profundidade:
                    if texto[j] == "{":
                        profundidade += 1
                    elif texto[j] == "}":
                        profundidade -= 1
                    j += 1
                conteudo = texto[fim_sel + 1:j - 1]
                saida.append(f"{seletor.strip()}{{{processar_bloco(conteudo)}}}")
                i = j
                continue
            fim_corpo = texto.index("}", fim_sel)
            corpo = texto[fim_sel + 1:fim_corpo]
            saida.append(f"{prefixar_lista(seletor)}{{{corpo}}}")
            i = fim_corpo + 1
        return "".join(saida)

    return processar_bloco(css)


def _sufixar_ids_monitoramento(html, sufixo="monra"):
    """Garante que os ids do bloco embutido na Apresentação CGAPE não
    colidam com os da própria apresentação (mesmo princípio do
    _sufixar_ids usado lá entre variantes de gestão/secretaria, ver
    gerar_pptx_pac.py) — pedido do usuário em 15/11/2026. Troca tanto a
    declaração ("id=") quanto toda referência a ela (aria-controls=,
    data-alvo=), já que o JS do Monitoramento lê esses atributos em vez de
    guardar o id como texto fixo. Também usada pelas variantes por eixo da
    página autônoma (sufixo = chave do eixo)."""
    for id_html in set(re.findall(r'\bid="([^"]+)"', html)):
        novo = f"{id_html}--{sufixo}"
        html = html.replace(f'"{id_html}"', f'"{novo}"').replace(f"'{id_html}'", f"'{novo}'")
    return html


def _montar_blocos_monitoramento(caminho_base, dados):
    """Monta as peças reaproveitáveis do HTML "Ações em Monitoramento":
    cards, gráfico/avaliação dos 30 maiores municípios, grade de cards por
    município (com o detalhamento Município > Status > Objeto) e os dois
    quadros Status × Eixo/Objeto — junto do CSS e do JS que os fazem
    funcionar, tudo em texto bruto (sem nenhum isolamento/prefixo ainda).
    Usada tanto pela página autônoma (gerar_html_resumo_acoes, que monta
    essas peças exatamente como antes) quanto pelas páginas MON_* da
    Apresentação CGAPE (montar_partes_html_monitoramento, que embrulha e
    isola as mesmas peças) — pedido do usuário em 15/11/2026, pra
    incorporar o Monitoramento na apresentação do PAC sem duplicar a
    lógica de geração nem criar um terceiro gerador."""
    # Municípios (mapa, ranking/cartões e cards dos 30 maiores) só entram na
    # página com a chave "30 MAIORES MUNICÍPIOS" ligada (ver _montar_recortes):
    # sem ela, não calcula — era o grosso do tempo de cada recorte, e o filtro
    # de Objeto multiplica os recortes (otimização de 23/11/2026).
    if dados.get("top30"):
        por_mun, _, dados_cards_acoes = _investimento_por_municipio(caminho_base, dados)
    else:
        por_mun, dados_cards_acoes = {}, _dados_cards_acoes(pd.DataFrame())

    # Lista = os 30 maiores municípios por POPULAÇÃO (RA_TOP30, já em ordem
    # de população), não mais os 15 maiores investimentos — pedido do usuário
    # em 13/11/2026. Município sem ação no recorte aparece zerado, sem "+".
    por_chave = {_chave_municipio(i["nome"]): i for i in por_mun.values()}
    ranking = [por_chave.get(_chave_municipio(nome))
               or {"nome": nome, "valor": 0.0, "qtd": 0, "orc": False, "eixos": [],
                   "n_eixos": 0, "valor_inicial": 0.0, "valor_avancado": 0.0, "acoes": []}
               for nome in RA_TOP30]
    valores_rank = sorted((m["valor"] for m in ranking), reverse=True)
    vmax = valores_rank[0] if valores_rank and valores_rank[0] > 0 else 1
    # um município muito acima dos demais (Salvador) achataria todas as
    # outras barras: a escala passa a ser a do 2º maior e a barra do maior
    # leva uma marca de quebra
    quebra = len(valores_rank) > 1 and valores_rank[1] > 0 and vmax > 3 * valores_rank[1]
    escala = valores_rank[1] * 1.15 if quebra else vmax

    indicadores, mediana_per_capita = _calcular_indicadores_carteira_top30(ranking)
    frases_leitura, paragrafo_leitura = _gerar_leitura_carteira(indicadores, mediana_per_capita)
    grafico_top30 = _svg_grafico_investimento_top30(
        indicadores, quebra, escala, vmax, mediana_per_capita)

    # detalhamento de cada município (Município > Status > Objeto) abre pelo
    # "+" (mesmo botão das seções do HTML do PAC), sem caixa de diálogo —
    # reaproveitado tanto pelos cards dos 30 maiores quanto, se o mapa for
    # religado (RA_HTML_MOSTRAR_MAPA), pela lista de ranking ao lado dele.
    # Cada status é um subtítulo com o seu próprio "+"; tudo fica oculto
    # enquanto o município estiver recolhido. Clicar no NOME do objeto abre
    # a janela de cards com cada ação daquele Município > Status > Objeto
    # (ver raObjClic no JS e _dados_cards_acoes_top30) — pedido do usuário
    # em 15/11/2026.
    def detalhe_rank(prefixo, m):
        chave_mun = _chave_municipio(m["nome"])
        blocos = []
        for j, g in enumerate(m["acoes"]):
            tabela = ('<table><thead><tr><th>Objeto</th><th class="r">Investimento</th>'
                      '</tr></thead><tbody>'
                      + "".join(
                          f'<tr><td><span class="ra-obj-clic" data-mun="{_esc(chave_mun)}" '
                          f'data-status="{_esc(g["status"])}" data-objeto="{_esc(o)}" '
                          f'title="Ver os cards das ações">{_esc(o)}</span>'
                          + (f"<small>{_esc(q)}</small>" if q else "") + "</td>"
                          f'<td class="r">{_esc(v)}</td></tr>' for o, q, v in g["objetos"])
                      + "</tbody></table>")
            blocos.append(
                f'<div class="rk-st"><div class="rk-st-linha"><button type="button" class="det det-st" '
                f'aria-expanded="false" aria-controls="rk-det-{prefixo}-{j}" '
                f'title="Ver objetos — {_esc(g["status"])}">+</button>'
                f'<span class="rk-st-nome">{_esc(g["status"])}<small>{_esc(g["qtd"])}</small></span>'
                f'<b>{_esc(g["valor"])}</b></div>'
                f'<div class="rk-st-obj oculto" id="rk-det-{prefixo}-{j}">{tabela}</div></div>')
        return "".join(blocos)

    # ---- Grade dos 30 maiores municípios — cards acima dos quadros, no
    # lugar da antiga lista ao lado do mapa (pedido do usuário em
    # 15/11/2026). Cada card abre, logo abaixo (ocupando a largura toda da
    # grade — ver .mun-det{{grid-column:1/-1}} no CSS), o detalhamento por
    # status (reaproveita detalhe_rank acima); município sem ação fica
    # esmaecido e não clicável.
    def cartao_municipio(i, m, it):
        selo = f'<span class="mun-selo" style="background:{it["cor_classe"]}">{_esc(it["classe"])}</span>'
        if not m["qtd"]:
            return (
                '<div class="mun-card sem-acao" aria-disabled="true">'
                f'<div class="mun-card-topo"><span class="mun-pos">{it["pos_pop"]}º em população</span></div>'
                f'<div class="mun-nome">{_esc(m["nome"])}</div>'
                '<div class="mun-vazio">sem ação no recorte</div></div>'
            )
        corpo = (
            f'<div class="mun-card-topo"><span class="mun-pos">{it["pos_pop"]}º em população</span>{selo}</div>'
            f'<div class="mun-nome">{_esc(m["nome"])}</div>'
            '<div class="mun-metricas">'
            f'<div><span class="mun-rot">INVESTIMENTO</span><b>{_esc(_ra_rs(m["valor"]))}'
            f'{"*" if m["orc"] else ""}</b></div>'
            f'<div><span class="mun-rot">AÇÕES</span><b>{m["qtd"]}</b></div>'
            '</div>'
        )
        return (
            f'<div class="mun-card" id="mun-card-{i}" role="button" tabindex="0" '
            f'aria-expanded="false" aria-controls="mun-det-{i}" '
            f'title="Ver detalhamento por status — {_esc(m["nome"])}">{corpo}</div>'
            f'<div class="rk-det mun-det oculto" id="mun-det-{i}">{detalhe_rank(f"m{i}", m)}</div>'
        )

    cartoes_mun = "".join(
        cartao_municipio(i, m, it) for i, (m, it) in enumerate(zip(ranking, indicadores)))

    # Metodologia dos indicadores, recolhida num <details> — pedido do
    # usuário em 15/11/2026 (nota pequena, não precisa estar sempre à vista).
    pesos_pct = {k: f"{v * 100:.0f}%" for k, v in RA_PESOS_NECESSIDADE.items()}
    nota_metodologia = (
        '<details class="leitura-metodologia"><summary>Metodologia do Índice de Necessidade de Investimento</summary>'
        '<p>Combinação ponderada e normalizada (mín-máx entre os 30) de: investimento per capita — '
        f'invertido, peso {pesos_pct["per_capita"]} (quanto menor o valor por habitante, maior a '
        'necessidade); gap de participação — % da população menos % do investimento dos 30, peso '
        f'{pesos_pct["gap"]}; fração do investimento ainda em status iniciais da carteira (em '
        'estudo, verificação de viabilidade, desenvolvimento de projetos, autorizo ou licitação), '
        f'peso {pesos_pct["maturidade"]}; e cobertura — nº de ações e de eixos atendidos, invertida, '
        f'peso {pesos_pct["cobertura"]}. Classificação por quartil do índice entre os 30: Prioridade '
        'alta (25% mais altos), Atenção (entre o 2º e o 3º quartil) e Adequado (os demais 50%). '
        f'População: {_esc(RA_TOP30_FONTE)}. A mediana per capita (linha pontilhada do gráfico) usa '
        'só os municípios com ação no recorte atual.</p></details>'
    )

    # Separadas em duas variáveis (gráfico/avaliação x grade de cards) —
    # pedido do usuário em 15/11/2026: na Apresentação CGAPE elas viram
    # páginas MON_* diferentes (MON_TOP30 e MON_MUNICIPIOS); concatenadas
    # as duas, dá exatamente o antigo "secao_top30" da página autônoma.
    secao_top30_grafico = (
        '<section class="sec-top30"><h2>INVESTIMENTO DOS 30 MAIORES MUNICÍPIOS (POPULAÇÃO)'
        '<small>passe o mouse (ou clique) numa coluna para ver o detalhe</small></h2>'
        '<div class="legenda-top30">'
        f'<span><i style="background:{RA_COR_PRIORIDADE_ALTA}"></i>Prioridade alta</span>'
        f'<span><i style="background:{RA_COR_ATENCAO}"></i>Atenção</span>'
        f'<span><i style="background:{RA_COR_ADEQUADO};opacity:.35"></i>Adequado</span>'
        '<span><i class="legenda-esperado"></i>investimento esperado pela população '
        '(mediana per capita dos 30)</span></div>'
        f'<div class="rolagem-grafico">{grafico_top30}</div>'
        '<div class="nota-mapa">Em ordem de população (IBGE, estimativa 2026).'
        + (' Barra do maior investimento interrompida (≈) para não achatar as demais.'
           if quebra else '') + '</div>'
        '<h3>LEITURA DA CARTEIRA</h3>'
        f'<ol class="leitura-lista">{frases_leitura}</ol>'
        f'<p class="leitura-paragrafo">{_esc(paragrafo_leitura)}</p>'
        f'{nota_metodologia}</section>'
    )
    secao_cartoes = (
        '<section class="sec-cartoes"><h2>OS 30 MAIORES MUNICÍPIOS (POPULAÇÃO)</h2>'
        f'<div class="mun-grade">{cartoes_mun}</div></section>'
    )

    # Mapa dos 30 maiores municípios colorido pela classe do Índice de
    # Necessidade (mesmas cores do gráfico; "Adequado" esmaecido) — religado
    # a pedido do usuário em 16/11/2026. O desenho (SVG) é um só para a página
    # toda (p["mapa_svg"], guardado em .ra-mapa-guarda): cada recorte só
    # traz as cores/dicas em JSON (.ra-mapa-dados) e o JS (ligarMapa) move o
    # SVG para o .mapa-slot do recorte visível e o pinta.
    secao_mapa, mapa_svg = "", ""
    if RA_HTML_MOSTRAR_MAPA:
        mapa_svg = _svg_mapa_base()
        cores_mapa, grupos = {}, {"Prioridade alta": [], "Atenção": [], "Adequado": []}
        sem_acao = []
        # último item = id do cartão do município (o mesmo data-alvo da
        # coluna do gráfico): clicar no mapa faz o mesmo que clicar na
        # coluna — pedido do usuário em 16/11/2026
        for i, it in enumerate(indicadores):
            k = _chave_municipio(it["nome"])
            if not it["qtd"]:
                cores_mapa[k] = [RA_COR_SEM_ACAO_TOP30, "sem ação no recorte", "", "", "", "", ""]
                sem_acao.append(it["nome"])
                continue
            cores_mapa[k] = [it["cor_classe"], it["classe"],
                             _ra_rs(it["valor"]) + ("*" if it["orc"] else ""),
                             _ra_qtd(it["qtd"]), f'{it["indice"]:.0f}',
                             "0.35" if it["classe"] == "Adequado" else "",
                             f"mun-card-{i}", it.get("objetos") or [],
                             [it["avanco"][0], it["avanco"][1], it["qtd"]]]
            grupos[it["classe"]].append(it["nome"])
        cor_de = {"Prioridade alta": RA_COR_PRIORIDADE_ALTA, "Atenção": RA_COR_ATENCAO,
                  "Adequado": RA_COR_ADEQUADO}

        def item_legenda(rotulo, cor, nomes, opacidade=""):
            estilo = f"background:{cor}" + (f";opacity:{opacidade}" if opacidade else "")
            n = len(nomes)
            if not n:
                return ""
            return (f'<li><div class="leg-linha"><i style="{estilo}"></i>{_esc(rotulo)}'
                    f'<b>{n} município{"s" if n != 1 else ""}</b></div>'
                    + (f'<small>{_esc(", ".join(nomes))}</small>' if nomes else "") + "</li>")

        legenda = (item_legenda("Prioridade alta", cor_de["Prioridade alta"], grupos["Prioridade alta"])
                   + item_legenda("Atenção", cor_de["Atenção"], grupos["Atenção"])
                   + item_legenda("Adequado", cor_de["Adequado"], grupos["Adequado"], ".35")
                   + (item_legenda("Sem ação no recorte", RA_COR_SEM_ACAO_TOP30, sem_acao)
                      if sem_acao else "")
                   + f'<li><div class="leg-linha"><i style="background:{RA_COR_FORA_TOP30};'
                     'border:1px solid #D8DCE3"></i>Demais municípios (fora dos 30 maiores)</div></li>')
        json_mapa = json.dumps(cores_mapa, ensure_ascii=False,
                               separators=(",", ":")).replace("</", "<\\/")
        secao_mapa = (
            '<section class="sec-mapa"><h2>MAPA DOS 30 MAIORES MUNICÍPIOS — ÍNDICE DE NECESSIDADE'
            '<small>passe o mouse num município para ver o detalhe</small></h2>'
            '<div class="mapa-grade"><div><div class="mapa-slot"></div>'
            '<div class="nota-mapa">Cores pela classe do Índice de Necessidade de Investimento '
            '(ver metodologia abaixo do gráfico), calculado entre os 30 maiores municípios por população.</div></div>'
            f'<div><h3>CLASSIFICAÇÃO</h3><ul class="legenda legenda-prioridade">{legenda}</ul></div></div>'
            f'<script type="application/json" class="ra-mapa-dados">{json_mapa}</script></section>'
        )

    # Bloco de destaque no mesmo desenho da Visão Geral do PAC (pedido do
    # usuário em 19/11/2026): valor grande à esquerda e a quantidade de
    # ações, um pouco menor, à direita.
    def _qtd_destaque(c):
        n = c.get("n", 0)
        return (f'<div class="destaque-bloco destaque-qtd"><span class="destaque-rot">'
                f'{"AÇÃO" if n == 1 else "AÇÕES"}</span><b class="destaque-valor">{n:,}</b>'.replace(",", ".")
                + f'<small>{"acompanhada" if n == 1 else "acompanhadas"} pelo Estado da Bahia</small></div>')
    def _bloco_destaque(c):
        return (f'<div><div class="destaque"><div class="destaque-bloco"><span class="destaque-rot">{_esc(c["rotulo"])}</span>'
                f'<b class="destaque-valor">{_esc(c["txt"])}</b></div>{_qtd_destaque(c)}</div>'
                + (f'<div class="card-nota">{_esc(c["nota"])}</div>' if c.get("nota") else "")
                + "</div>")
    cards_html = "".join(_bloco_destaque(c) for c in dados["cards"])
    # valor e quantidade macro do recorte, SEMPRE no topo da página (antes
    # só existiam dentro da seção dos 30 maiores) — pedido de 19/11/2026
    card_total_html = _bloco_destaque(dados["cards"][0]) if dados["cards"] else ""
    filtros_html = (f'<b>Recorte filtrado.</b> Filtros: {_esc(dados.get("filtros_txt") or "")}. '
                    if dados["filtrado"] else "<b>Base completa.</b> ")
    aviso_cards_html = (f'<div class="aviso-cards">{_esc(dados.get("aviso_cards"))}</div>'
                        if dados.get("aviso_cards") else "")
    # Recorte em texto puro (sem HTML), pro selo "AÇÕES EM MONITORAMENTO ·
    # base Ações do Cronograma · <recorte>" da Apresentação CGAPE — pedido
    # do usuário em 15/11/2026.
    recorte_txt = (f"Filtros: {dados.get('filtros_txt') or ''}"
                   if dados["filtrado"] else "Base completa")

    # Clique numa célula dos quadros abre a janela de cards com as ações
    # daquele Status × Eixo/Objeto (linha TOTAL = todos os status; coluna
    # Total = todos os eixos) — pedido do usuário em 17/11/2026. Os data-*
    # casam com os campos "fs"/"ei"/"ob" de _dados_cards_acoes.
    # Fonte dos quadros cresce quando há poucas colunas (pedido do usuário em
    # 23/11/2026): fator --qe no style da tabela, 1 com 11+ colunas de dados
    # até 1,6 com 2 (ex.: um só eixo/objeto + Total).
    def escala(n):
        k = min(1.6, max(1.0, 1 + (11 - n) * 0.07))
        return f' style="--qe:{k:.2f}"'

    def cel(c, cls="", st="", ei="", ob=""):
        if not c:
            cl = f' class="{cls}"' if cls else ""
            return f'<td{cl}><span class="tr">–</span></td>'
        attrs = "".join(f' data-{k}="{_esc(v)}"' for k, v in (("st", st), ("ei", ei), ("ob", ob)) if v)
        return (f'<td class="{(cls + " ra-cel-clic").strip()}"{attrs} role="button" tabindex="0" '
                f'title="Ver os cards das ações"><b>{_esc(c["txt"])}</b><small>{_esc(c["qtd"])}</small></td>')

    def st_de(l):
        return "" if l is dados["total"] or l is (dados.get("quadro_objeto") or {}).get("total") else l["status"]

    def linha(l, cls=""):
        st = st_de(l)
        return (f"<td>{_esc(_ra_sem_num(l['status']))}</td>"
                + "".join(cel(c, cls, st, e) for c, e in zip(l["celulas"], dados["eixos"]))
                + cel(l["total"], "tot", st))

    quadro = (f'<table class="quadro"{escala(len(dados["eixos"]) + 1)}><thead><tr><th>Status</th>'
              + "".join(f"<th>{_esc(e)}</th>" for e in dados["eixos"])
              + '<th class="tot">Total</th></tr></thead><tbody>'
              + "".join(f"<tr>{linha(l)}</tr>" for l in dados["linhas"])
              + f'</tbody><tfoot><tr>{linha(dados["total"], "rod")}</tr></tfoot></table>')

    q = dados.get("quadro_objeto") or {}
    quadro_obj = ""
    if q.get("grupos"):
        inicio, n = set(), 0
        for g in q["grupos"]:
            inicio.add(n)
            n += len(g["objetos"])
        colunas_eo = [(g["eixo"], o) for g in q["grupos"] for o in g["objetos"]]

        def linha_obj(l, cls=""):
            st = st_de(l)
            return (f"<td>{_esc(_ra_sem_num(l['status']))}</td>"
                    + "".join(cel(c, (cls + (" ig" if i in inicio else "")).strip(), st, e, o)
                              for i, (c, (e, o)) in enumerate(zip(l["celulas"], colunas_eo)))
                    + cel(l["total"], "tot ig", st))

        quadro_obj = (
            f'<table class="quadro quadro-obj"{escala(len(colunas_eo) + 1)}><thead><tr><th rowspan="2">Status</th>'
            + "".join(f'<th class="grupo ig" colspan="{len(g["objetos"])}">{_esc(g["eixo"])}</th>'
                      for g in q["grupos"])
            + '<th class="tot ig" rowspan="2">Total</th></tr><tr>'
            + "".join(f'<th class="obj{" ig" if j == 0 else ""}">{_esc(o)}</th>'
                      for g in q["grupos"] for j, o in enumerate(g["objetos"]))
            + "</tr></thead><tbody>"
            + "".join(f"<tr>{linha_obj(l)}</tr>" for l in q["linhas"])
            + f'</tbody><tfoot><tr>{linha_obj(q["total"], "rod")}</tr></tfoot></table>')

    quadro_status_eixo_html = (
        '<section><h2>QUADRO RESUMO — STATUS × EIXO</h2>'
        f'<div class="rolagem">{quadro}</div>'
        f'<div class="nota">{_esc(dados["nota"])}</div></section>'
    )
    quadro_status_objeto_html = (
        '<section><h2>QUADRO RESUMO — STATUS × OBJETO '
        '<small>objetos agrupados pelo eixo, na mesma ordem do quadro acima</small></h2>'
        f'<div class="rolagem rolagem-obj">{quadro_obj}</div>'
        f'<div class="nota">{_esc(dados["nota"])}</div></section>'
    ) if quadro_obj else ""

    css_bruto = f"""/* Tokens alinhados à identidade visual única do projeto (ver
   identidade_visual.py) — --azul era #1F5C85 (divergente da referência) e
   os cinzas eram quase, mas não exatamente, os da referência — corrigido
   a pedido do usuário em 14/11/2026. */
:root{{--navy:#0B1F3F;--azul:#0B5CAD;--cinza:#5B6576;--linha:#D8DCE3;--claro:#F2F4F7;--fundo:#EDEFF3}}
*{{box-sizing:border-box}}
body{{margin:0;background:var(--fundo);color:#1A2433;font-family:'Roboto','Segoe UI',Arial,sans-serif}}
header{{background:var(--navy);color:#fff;padding:18px 36px;display:flex;justify-content:space-between;align-items:center;gap:20px}}
header h1{{margin:0;font-size:24px;font-weight:900;letter-spacing:.3px}}
header p{{margin:4px 0 0;color:#C9D6EA;font-size:12px;font-weight:600;letter-spacing:.4px}}
header .gov{{text-align:right;color:#4FA3E0;font-weight:700;font-size:13px;line-height:1.4}}
/* "Sticky nav" (pedido do usuário em 07/12/2026): nas páginas avulsas (30
   maiores municípios, Ações em Monitoramento) o cabeçalho fica preso no topo
   e encolhe ao rolar (html.topo-compacto, ligado por
   identidade_visual.JS_TOPO_COMPACTO_PAGINA). Dentro da apresentação este
   CSS vai escopado e não pega o cabeçalho dos slides (lá é .cabecalho). */
html{{overflow-anchor:none}}
header{{position:sticky;top:0;z-index:50;transition:padding .25s ease,box-shadow .25s ease}}
header h1{{transition:font-size .25s ease}}
header p{{max-height:32px;overflow:hidden;transition:max-height .25s ease,opacity .18s ease,margin .25s ease}}
header .gov{{transition:font-size .25s ease}}
html.topo-compacto header{{padding-top:8px;padding-bottom:8px;box-shadow:0 8px 18px -8px rgba(11,31,63,.55)}}
html.topo-compacto header h1{{font-size:17px}}
html.topo-compacto header p{{max-height:0;opacity:0;margin-top:0}}
html.topo-compacto header .gov{{font-size:11px}}
@media (prefers-reduced-motion:reduce){{header,header *{{transition:none!important}}}}
@media print{{header{{position:static!important;box-shadow:none!important;padding:18px 36px!important}}
  header h1{{font-size:24px!important}} header p{{max-height:none!important;opacity:1!important;margin-top:4px!important}}
  header .gov{{font-size:13px!important}}}}
main{{max-width:1500px;margin:0 auto;padding:20px 36px 36px}}
.filtros{{font-size:13px;color:var(--cinza);margin-bottom:14px}}
.filtros b{{color:var(--navy)}}
.card-nota{{font-size:12px;font-style:italic;color:var(--cinza);margin-top:6px;padding-left:4px}}
.aviso-cards{{display:inline-block;background:#FDECD2;border:1px solid #E68A00;color:#7A4A00;border-radius:8px;padding:6px 12px;font-size:13px;font-weight:600;margin-bottom:10px}}
.cards{{display:flex;flex-wrap:wrap;gap:18px 64px;margin-bottom:22px}}
.destaque{{display:flex;flex-wrap:wrap;align-items:flex-start;gap:12px 40px}}
.destaque-rot{{display:block;font-size:16px;font-weight:800;color:var(--cinza);letter-spacing:.3px}}
.destaque-valor{{display:block;font-size:64px;font-weight:900;line-height:1.05;color:#0B1F3F;margin:2px 0 4px;white-space:nowrap}}
.destaque-qtd{{padding-left:40px;border-left:2px solid #D8DCE3}}
.destaque-qtd .destaque-valor{{font-size:42px;color:var(--azul)}}
.destaque small{{display:block;font-size:15px;color:var(--cinza)}}
.card{{background:var(--claro);border-radius:10px;padding:14px 20px;border-left:6px solid var(--c)}}
.card span{{display:block;font-size:13px;font-weight:700;color:var(--cinza)}}
.card b{{display:block;font-size:34px;font-weight:900;color:var(--azul);margin:4px 0;white-space:nowrap}}
.card small{{font-size:17px;font-weight:600;color:var(--cinza)}}
section{{background:#fff;border-radius:12px;box-shadow:0 4px 24px rgba(11,31,63,.08);padding:20px 24px;margin-bottom:22px}}
h2{{margin:0 0 14px;font-size:15px;letter-spacing:.6px;color:var(--navy)}}
.mapa-grade{{display:grid;grid-template-columns:minmax(0,1fr) minmax(320px,1.2fr);gap:28px;align-items:start}}
.mapa{{width:100%;max-width:560px;height:auto;display:block;margin:0 auto}}
.rk-linha.vazio{{opacity:.55}}
.mapa path{{stroke:#fff;stroke-width:.6;transition:opacity .1s}}
.mapa path:hover{{stroke:var(--navy);stroke-width:1.6;opacity:.85}}
.mapa path.top30{{cursor:pointer}}
.mapa-rotulos text{{font-size:11px;font-weight:800;fill:#0B1F3F;paint-order:stroke;stroke:#fff;stroke-width:3px;stroke-linejoin:round;pointer-events:none;font-family:inherit}}
.legenda{{list-style:none;padding:0;margin:0 0 18px;font-size:13px}}
.legenda li{{display:flex;align-items:center;gap:8px;margin:5px 0}}
.legenda i{{width:16px;height:16px;border-radius:4px;flex:none}}
.legenda b{{margin-left:auto;color:var(--cinza);font-weight:600}}
.legenda-prioridade li{{display:block;margin:10px 0}}
.leg-linha{{display:flex;align-items:center;gap:8px;font-weight:600;color:var(--navy)}}
.legenda-prioridade small{{display:block;margin:3px 0 0 24px;color:var(--cinza);font-size:12.5px;line-height:1.45}}
.ra-mapa-guarda{{display:none}}
h3{{font-size:13px;margin:0 0 8px;color:var(--navy);letter-spacing:.4px}}
.ranking{{list-style:none;padding:0;margin:0;font-size:14.5px}}
.ranking li{{border-bottom:1px solid #EEF1F5}}
.ranking .rk-linha{{display:grid;grid-template-columns:24px minmax(0,1.3fr) minmax(0,1fr) 108px 28px;align-items:center;gap:8px;padding:4px 0}}
.ranking .pos{{color:var(--cinza);text-align:right}}
.ranking .nm{{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}}
.ranking .nm small{{color:var(--cinza);margin-left:6px}}
.ranking .barra{{height:10px;background:#EEF1F5;border-radius:5px;overflow:hidden}}
.ranking .barra span{{display:block;height:100%;border-radius:5px}}
.ranking .barra{{position:relative}}
.ranking .barra.quebra::after{{content:"";position:absolute;top:-2px;bottom:-2px;right:14%;width:6px;background:#fff;transform:skewX(-20deg)}}
.ranking b{{text-align:right;color:var(--navy)}}
.nota-mapa{{font-size:12px;color:var(--cinza);margin-top:10px}}
/* ---- Gráfico + avaliação dos 30 maiores municípios (substitui o mapa
   oculto — RA_HTML_MOSTRAR_MAPA — pedido do usuário em 15/11/2026) ---- */
.legenda-top30{{display:flex;flex-wrap:wrap;gap:16px;font-size:12.5px;color:var(--cinza);margin-bottom:10px}}
.legenda-top30 i{{width:14px;height:14px;border-radius:3px;display:inline-block;margin-right:5px;vertical-align:-2px}}
.legenda-top30 i.legenda-esperado{{background:none;border-top:2px dashed var(--navy);width:16px;height:0;vertical-align:4px}}
.rolagem-grafico{{overflow-x:auto}}
/* ocupa toda a largura da seção (até o limite do <main>) em telas largas —
   só cai pro mínimo de 920px, com rolagem horizontal, se a tela for estreita
   demais pra isso (pedido do usuário em 15/11/2026, aproveitar o espaço
   lateral que sobrava com a largura fixa) */
.grafico-top30{{width:100%;min-width:920px;height:auto;display:block}}
.grafico-grade{{stroke:#E3E8EF;stroke-width:1}}
.grafico-eixo{{stroke:var(--navy);stroke-width:1.2}}
.grafico-eixo-y,.grafico-eixo-x{{font-size:10.5px;font-family:inherit}}
.grafico-eixo-y{{fill:var(--cinza)}}
.grafico-eixo-x{{fill:var(--navy);text-anchor:start}}
.grafico-eixo-x.sem-acao{{fill:var(--cinza);font-style:italic}}
.grafico-rotulo{{font-size:9.5px;font-weight:800;font-family:inherit;paint-order:stroke;stroke:#fff;stroke-width:3px;stroke-linejoin:round}}
.grafico-rotulo-un{{font-size:8px;font-weight:700;font-family:inherit;paint-order:stroke;stroke:#fff;stroke-width:3px;stroke-linejoin:round}}
.grafico-quebra{{font-size:13px;font-weight:700;fill:var(--navy);font-family:inherit}}
.grafico-esperado{{stroke:var(--navy);stroke-width:1.6;stroke-dasharray:3 2;opacity:.55}}
.barra-top30{{cursor:pointer;transition:opacity .1s}}
.barra-top30:hover,.barra-top30:focus-visible{{opacity:.78;outline:none}}
.leitura-lista{{margin:10px 0 14px;padding-left:20px;font-size:13.5px;line-height:1.55}}
.leitura-lista li{{margin-bottom:6px}}
.leitura-lista b{{color:var(--navy)}}
.leitura-paragrafo{{font-size:13.5px;color:var(--cinza);line-height:1.55;margin:0 0 10px}}
.leitura-metodologia{{font-size:12px;color:var(--cinza)}}
.leitura-metodologia summary{{cursor:pointer;color:var(--navy);font-weight:600}}
.leitura-metodologia p{{margin:8px 0 0}}
.ra-top30-colapsavel{{border:0;margin:0 0 18px}}
.ra-top30-colapsavel>summary{{cursor:pointer;list-style:none;display:flex;align-items:center;gap:10px;
  font:700 15px "Segoe UI",Roboto,system-ui,sans-serif;color:var(--navy);padding:14px 18px;
  background:#F3F5F9;border-radius:10px;user-select:none}}
.ra-top30-colapsavel>summary::-webkit-details-marker{{display:none}}
.ra-top30-colapsavel>summary::marker{{content:""}}
.ra-top30-colapsavel>summary:hover{{background:#E8EBF1}}
.ra-top30-colapsavel>summary .ra-top30-seta{{margin-left:auto;width:0;height:0;flex:none;
  border-style:solid;border-width:6px 0 6px 8px;border-color:transparent transparent transparent var(--cinza);
  transition:transform .15s}}
.ra-top30-colapsavel[open]>summary .ra-top30-seta{{transform:rotate(90deg)}}
.ra-top30-colapsavel-corpo{{padding-top:16px}}
@media print{{.ra-top30-colapsavel>*{{display:block!important}}}}
.mun-grade{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}}
@media (max-width:900px){{.mun-grade{{grid-template-columns:repeat(2,1fr)}}}}
@media (max-width:560px){{.mun-grade{{grid-template-columns:1fr}}}}
.mun-card{{background:#fff;border:1px solid var(--linha);border-top:4px solid var(--azul);border-radius:10px;padding:14px 16px;box-shadow:0 2px 10px rgba(11,31,63,.06);cursor:pointer;transition:box-shadow .15s}}
.mun-card:hover,.mun-card:focus-visible{{box-shadow:0 6px 18px rgba(11,31,63,.16);outline:none}}
.mun-card.aberto{{border-top-color:var(--navy)}}
.mun-card.sem-acao{{opacity:.55;cursor:default;border-top-color:#D8DCE3}}
.mun-card-topo{{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:6px}}
.mun-pos{{font-size:11px;color:var(--cinza);font-weight:600}}
.mun-selo{{font-size:10.5px;font-weight:700;color:#fff;padding:2px 9px;border-radius:10px;white-space:nowrap}}
.mun-nome{{font-size:15.5px;font-weight:700;color:var(--navy);margin-bottom:8px}}
.mun-metricas{{display:flex;gap:20px}}
.mun-rot{{display:block;font-size:10px;color:var(--cinza);letter-spacing:.4px;margin-bottom:2px}}
.mun-metricas b{{font-size:18px;color:var(--azul);font-weight:800}}
.mun-vazio{{font-size:12.5px;color:var(--cinza);font-style:italic;margin-top:4px}}
.mun-det{{grid-column:1/-1}}
.ranking .det{{width:26px;height:26px;border-radius:50%;border:1px solid #D8DCE3;background:#F2F4F7;color:var(--navy);font-size:16px;font-weight:700;line-height:1;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;padding:0;font-family:inherit}}
.ranking .det:hover{{background:#E6E9EE}}
.ranking .det:focus-visible{{outline:2px solid var(--azul);outline-offset:1px}}
.oculto{{display:none}}
.rk-det{{margin:2px 0 10px 30px;background:#F8FAFC;border-left:3px solid var(--azul);border-radius:0 6px 6px 0;padding:4px 10px 6px;max-height:420px;overflow:auto;font-size:15px}}
.rk-st{{border-bottom:1px solid #E8ECF2}}
.rk-st:last-child{{border-bottom:none}}
.rk-st-linha{{display:grid;grid-template-columns:24px minmax(0,1fr) auto;align-items:center;gap:8px;padding:5px 0}}
.rk-st-nome{{font-weight:700;color:var(--navy)}}
.rk-st-nome small{{font-weight:400;color:var(--cinza);margin-left:8px;font-size:13px}}
.rk-st-linha b{{color:var(--navy);white-space:nowrap}}
.ranking .det.det-st{{width:22px;height:22px;font-size:14px}}
.rk-st-obj{{margin:0 0 8px 32px}}
.rk-det table{{width:100%;border-collapse:collapse;font-size:15px}}
.rk-det th{{text-align:left;color:var(--navy);padding:6px 6px 4px;border-bottom:2px solid var(--navy);font-size:14px}}
.rk-det td{{padding:5px 6px;border-bottom:1px solid #E8ECF2;vertical-align:top}}
.rk-det td small{{display:block;color:var(--cinza);font-size:12.5px}}
.rk-det .r{{text-align:right;white-space:nowrap}}
.quadro{{width:100%;border-collapse:collapse;font-size:calc(12px*var(--qe,1))}}
.quadro th,.quadro td{{border:1px solid var(--linha);padding:calc(8px*var(--qe,1)) 4px;text-align:center}}
.quadro th{{color:var(--navy);font-weight:600}}
.quadro th:first-child,.quadro td:first-child{{text-align:left;padding-left:8px;min-width:150px;color:var(--navy)}}
.quadro th.tot{{background:var(--navy);color:#fff;font-weight:700}}
.quadro td b{{display:block;color:var(--azul);font-size:calc(13px*var(--qe,1));white-space:nowrap}}
.quadro td small{{color:var(--cinza);font-size:calc(11px*var(--qe,1));white-space:nowrap}}
.quadro td.tot b{{color:var(--navy)}}
.quadro tfoot td{{background:var(--claro);font-weight:700}}
.quadro tfoot td b{{color:var(--navy)}}
.quadro tfoot td.tot{{background:var(--navy)}}
.quadro tfoot td.tot b,.quadro tfoot td.tot small{{color:#fff}}
.tr{{color:#AAB2BF}}
h2 small{{font-weight:400;font-size:12px;color:var(--cinza);letter-spacing:0;margin-left:8px}}
.quadro-obj th.grupo{{background:var(--claro);color:var(--navy);font-weight:700}}
.quadro-obj th.obj{{font-size:calc(11.5px*var(--qe,1));min-width:96px;color:var(--cinza)}}
.quadro-obj .ig{{border-left:2px solid var(--azul)}}
.quadro-obj td:first-child,.quadro-obj th:first-child{{position:sticky;left:0;background:#fff;z-index:1}}
.quadro-obj tfoot td:first-child{{background:var(--claro)}}
.quadro-obj thead tr+tr th:first-child{{position:static;text-align:center;min-width:96px;padding-left:4px;color:var(--cinza);background:transparent}}
@media print{{.rolagem-obj{{overflow:visible}}}}
.rolagem{{overflow-x:auto}}
.nota{{font-size:12.5px;font-style:italic;color:var(--cinza);margin-top:12px}}
footer{{text-align:center;font-size:11.5px;color:var(--cinza);padding:0 0 24px}}
/* Cor fixa (não var(--navy)): na Apresentação CGAPE o tooltip (#mon-dica)
   fica DE PROPÓSITO fora de .mon-ra, então não herdaria a variável — ficava
   com fundo transparente, texto branco ilegível sobre o gráfico. Bug
   encontrado pelo usuário em 15/11/2026. */
#dica{{position:fixed;pointer-events:none;background:#0B1F3F;color:#fff;border-radius:8px;padding:9px 12px;font-size:12.5px;box-shadow:0 6px 20px rgba(0,0,0,.25);display:none;max-width:280px;z-index:5}}
#dica b{{display:block;font-size:13.5px;margin-bottom:2px}}
#dica .v{{color:#9FD3FF;font-weight:700}}
#dica ul{{list-style:none;padding:6px 0 0;margin:6px 0 0;border-top:1px solid rgba(255,255,255,.2)}}
#dica li{{display:flex;justify-content:space-between;gap:12px;color:#C9D6EA}}
#dica{{max-width:min(400px,calc(100vw - 16px));min-width:260px;font-size:14px;padding:11px 14px}}
#dica b{{font-size:15px}}
#dica .dica-av{{margin-top:10px}}
#dica .dica-objs li span:first-child{{min-width:0}}
#dica .dica-objs b{{display:inline;font-size:inherit;margin:0;color:#fff}}
#dica .dica-objs .v{{flex:none;white-space:nowrap}}
@media (max-width:900px){{.mapa-grade{{grid-template-columns:1fr}}.cards{{grid-template-columns:1fr 1fr}}main,header{{padding-left:16px;padding-right:16px}}}}
@media print{{body{{background:#fff}}section{{box-shadow:none;break-inside:avoid}}#dica{{display:none!important}}}}
.btn-pdf{{position:fixed;top:18px;right:24px;z-index:20;padding:11px 22px;font:700 14px "Segoe UI",Roboto,system-ui,sans-serif;color:#fff;background:#0B5CAD;border:none;border-radius:8px;cursor:pointer;box-shadow:0 4px 16px rgba(0,0,0,.3)}}
.btn-pdf:hover{{background:#0A4E92}}
@media print{{.btn-pdf,.ranking .det,.mun-det .det{{display:none!important}}.rk-det{{max-height:none;overflow:visible}}section.sec-mapa{{break-inside:auto}}.rk-det tr{{break-inside:avoid}}
.mapa-grade{{grid-template-columns:minmax(0,1fr) minmax(0,1.15fr);gap:18px}}.mapa{{max-width:330px;margin:0}}.mapa-grade>div:first-child{{break-inside:avoid}}
.ranking .rk-linha{{grid-template-columns:18px minmax(0,1.9fr) minmax(0,.7fr) 96px;gap:6px}}.ranking .nm small{{margin-left:4px}}
/* Gráfico/avaliação numa página só, cards com o status (nível 1) já
   aberto e os objetos (nível 2) escondidos — pedido do usuário em
   15/11/2026. Força a visibilidade por CSS, independente da classe
   "oculto" que o JS controla na tela. */
.sec-top30,.sec-cartoes{{break-inside:avoid}}
.rolagem-grafico{{overflow:visible}}
.mun-card{{break-inside:avoid;cursor:default}}
.mun-det.oculto{{display:block!important}}
.mun-det .rk-st-obj{{display:none!important}}}}
/* Janela de cards ao clicar num objeto da grade de município (ver
   detalhe_rank) — pedido do usuário em 15/11/2026. Tudo dentro dela
   prefixado por "#ra-oc-fundo " (como o tooltip #dica) pra ficar de fora
   do escopo .mon-ra quando embutida na Apresentação CGAPE: a janela
   precisa ficar FORA de qualquer slide (ver oc_html em
   montar_partes_html_monitoramento), senão o overflow:hidden do slide a
   recortaria. ".ra-obj-clic" fica de fora dessa regra de propósito: o
   objeto clicável é parte do conteúdo normal (dentro de .mon-ra).*/
.ra-obj-clic{{cursor:pointer;color:var(--azul);text-decoration:underline dotted;text-underline-offset:2px}}
.ra-obj-clic:hover{{color:var(--navy);text-decoration-style:solid}}
.quadro td.ra-cel-clic{{cursor:pointer}}
.quadro td.ra-cel-clic:hover,.quadro td.ra-cel-clic:focus-visible{{background:#E3EEFA;outline:none;box-shadow:inset 0 0 0 2px #0B5CAD}}
#ra-oc-fundo{{display:none;position:fixed;inset:0;z-index:1150;background:rgba(11,31,63,.55);align-items:center;justify-content:center;padding:24px}}
#ra-oc-fundo.aberta{{display:flex}}
#ra-oc-fundo .ra-oc-janela{{background:#fff;border-radius:12px;width:min(1200px,100%);max-height:100%;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.35)}}
#ra-oc-fundo .ra-oc-topo{{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;padding:20px 24px 14px;border-bottom:1px solid var(--linha)}}
#ra-oc-fundo .ra-oc-titulo{{font-size:19px;font-weight:800;color:var(--navy)}}
#ra-oc-fundo .ra-oc-sub{{font-size:13px;color:var(--cinza);margin-top:4px}}
#ra-oc-fundo .ra-oc-fechar{{background:none;border:none;font-size:26px;line-height:1;color:var(--cinza);cursor:pointer;padding:0 4px}}
#ra-oc-fundo .ra-oc-fechar:hover{{color:var(--navy)}}
/* Cards no MESMO desenho dos cards de ação do HTML do PAC (.entrega-card
   em gerar_pptx_pac.py): velocímetro de 76px que nunca encolhe (a descrição
   não interfere mais no tamanho dele) e descrição em até 3 linhas — pedido
   do usuário em 16/11/2026. */
#ra-oc-fundo .ra-oc-corpo{{padding:16px 24px 24px;overflow-y:auto;display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:16px}}
#ra-oc-fundo .ra-oc-card{{background:#fff;border:1px solid #D8DCE3;border-top:4px solid #0B5CAD;border-radius:10px;padding:16px 18px;display:flex;flex-direction:column;height:100%}}
#ra-oc-fundo .ra-oc-card-topo{{display:flex;justify-content:space-between;align-items:flex-start;gap:10px}}
#ra-oc-fundo .ra-oc-card-id{{min-width:0}}
#ra-oc-fundo .ra-oc-card-objeto{{font-size:15px;font-weight:700;color:#0B1F3F;line-height:1.25}}
#ra-oc-fundo .ra-oc-card-mun{{font-size:13px;color:#5B6576;margin-top:2px}}
#ra-oc-fundo .ra-oc-card-ex{{font-size:12px;color:#8C8C8C;margin-top:3px}}
#ra-oc-fundo .ra-oc-card-gauge{{flex-shrink:0;width:76px;height:76px}}
#ra-oc-fundo .ra-oc-card-desc{{font-size:13px;color:#0B1F3F;line-height:1.35;margin-top:12px;margin-bottom:12px;display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden}}
#ra-oc-fundo .ra-oc-card-rodape{{display:flex;justify-content:space-between;gap:10px;margin-top:auto;border-top:1px solid #F0F2F6;padding-top:10px}}
#ra-oc-fundo .ra-oc-card-rotulo{{font-size:10.5px;font-weight:700;color:#5B6576;text-transform:uppercase}}
#ra-oc-fundo .ra-oc-card-valor{{font-size:14.5px;font-weight:700;color:#0B1F3F;margin-top:2px}}
#ra-oc-fundo .ra-oc-card-inv{{font-size:18px;font-weight:900;color:#0B5CAD;white-space:nowrap}}
#ra-oc-fundo .ra-oc-sem-gauge{{width:76px;height:76px;display:flex;align-items:center;justify-content:center;text-align:center;font-size:10.5px;font-weight:700;color:#8C8C8C;line-height:1.3}}
#ra-oc-fundo .ra-oc-vazio{{font-size:13px;color:var(--cinza);padding:20px 4px}}
@media print{{#ra-oc-fundo{{display:none!important}}.ra-obj-clic{{color:inherit;text-decoration:none}}}}
"""

    agora = relogio.agora_bahia()
    titulo = "AÇÕES EM MONITORAMENTO"
    js_bruto = f"""(function(){{
  // Tudo que liga eventos fica em ligar(raiz): a página autônoma troca o
  // recorte (eixo/executor) trocando o HTML e chama window.raLigar de novo
  // só no conteúdo novo — pedido do usuário em 16/11/2026.
  function todos(raiz,sel){{return Array.prototype.slice.call(raiz.querySelectorAll(sel));}}
  // "+" / "–" de cada status/objeto: abre/fecha o detalhamento no lugar.
  function alternar(b,abrir){{
    var alvo=document.getElementById(b.getAttribute("aria-controls"));
    if(abrir===undefined)abrir=alvo.classList.contains("oculto");
    alvo.classList.toggle("oculto",!abrir);
    b.textContent=abrir?"–":"+";
    b.setAttribute("aria-expanded",abrir?"true":"false");
    b.title=abrir?b.title.replace("Ver","Ocultar"):b.title.replace("Ocultar","Ver");
  }}

  // Dica (tooltip) ao passar o mouse — mapa e colunas do gráfico.
  var dica=document.getElementById("dica");
  function mostrarDica(html,ev,elemento){{
    dica.innerHTML=html;
    dica.style.display="block";
    var r=dica.getBoundingClientRect();
    var x,y;
    if(ev){{
      x=ev.clientX+14;y=ev.clientY+14;
    }} else {{
      var re=elemento.getBoundingClientRect();
      x=re.left;y=re.bottom+8;
    }}
    if(x+r.width>innerWidth-8)x=innerWidth-r.width-8;
    if(y+r.height>innerHeight-8)y=innerHeight-r.height-8;
    dica.style.left=Math.max(4,x)+"px";dica.style.top=Math.max(4,y)+"px";
  }}
  function linhaDica(rotulo,valor){{
    return valor?"<li><span>"+rotulo+"</span><span>"+valor+"</span></li>":"";
  }}
  // velocímetro do avanço físico médio (dica_objetos.JS_GAUGE, 19/12/2026)
  {dica_objetos.JS_GAUGE}
  function avancoDica(a){{return a?objDicaAvanco(a[0],a[1],a[2]):"";}}
  // Objetos do município, cada um com quantidade e investimento (19/12/2026)
  function objetosDica(lista){{
    if(!lista||!lista.length)return "";
    function e(t){{return String(t).replace(/&/g,"&amp;").replace(/</g,"&lt;");}}
    return "<ul class=\\"dica-objs\\">"+lista.map(function(o){{
      return "<li><span>"+e(o[0])+" <b>("+o[1]+")</b></span><span class=\\"v\\">"+e(o[2])+"</span></li>";
    }}).join("")+"</ul>";
  }}

  // Mapa: um SVG só para a página (guardado em .ra-mapa-guarda); vai para o
  // .mapa-slot do recorte visível e é pintado com as cores dele
  // (.ra-mapa-dados: chave -> [cor, classe, investimento, ações, índice, opacidade]).
  var mapaM={{}};
  function ligarMapa(raiz){{
    var slot=raiz.querySelector(".mapa-slot");
    var svg=document.querySelector(".ra-mapa-guarda svg")||document.querySelector(".mapa-slot svg");
    if(!slot||!svg)return;
    if(svg.parentNode!==slot)slot.appendChild(svg);
    var el=raiz.querySelector(".ra-mapa-dados");
    mapaM=el?JSON.parse(el.textContent):{{}};
    todos(svg,"path").forEach(function(p){{
      var d=mapaM[p.dataset.k];
      p.setAttribute("fill",d?d[0]:"{RA_COR_FORA_TOP30}");
      if(d&&d[5])p.setAttribute("fill-opacity",d[5]);else p.removeAttribute("fill-opacity");
      p.classList.toggle("top30",!!d);
    }});
    // nome do município no mapa só nos de Prioridade alta do recorte
    // visível — pedido do usuário em 16/11/2026
    var antigo=svg.querySelector(".mapa-rotulos");
    if(antigo)antigo.parentNode.removeChild(antigo);
    var NS="http://www.w3.org/2000/svg",g=document.createElementNS(NS,"g");
    g.setAttribute("class","mapa-rotulos");
    // caixas estimadas (largura ~6,2 por letra, 13 de altura): rótulo que
    // bateria em outro já posto desce uma linha (municípios vizinhos, ex.:
    // Candeias e Dias d'Ávila)
    var postos=[];
    todos(svg,"path").forEach(function(p){{
      var d=mapaM[p.dataset.k];
      if(!d||d[1]!=="Prioridade alta"||!p.dataset.cx)return;
      var x=+p.dataset.cx,y=+p.dataset.cy,w=p.dataset.n.length*6.2,tent=0;
      function bate(){{return postos.some(function(b){{return Math.abs(b.x-x)<(b.w+w)/2&&Math.abs(b.y-y)<13;}});}}
      while(bate()&&tent<6){{y+=13;tent++;}}
      postos.push({{x:x,y:y,w:w}});
      var t=document.createElementNS(NS,"text");
      t.setAttribute("x",x);t.setAttribute("y",y);
      t.setAttribute("text-anchor","middle");t.setAttribute("dy","0.35em");
      t.textContent=p.dataset.n;
      g.appendChild(t);
    }});
    svg.appendChild(g);
    if(svg.dataset.ligado)return;
    svg.dataset.ligado="1";
    svg.addEventListener("mousemove",function(ev){{
      var p=ev.target.closest("path");
      if(!p){{dica.style.display="none";return;}}
      var d=mapaM[p.dataset.k];
      mostrarDica("<b>"+p.dataset.n+"</b>"+(d?(d[2]
          ?"<ul>"+linhaDica("Classe",d[1])+linhaDica("Investimento",d[2])+linhaDica("Ações",d[3])+linhaDica("Índice de necessidade",d[4])+"</ul>"
            +(d[8]?"<div class=\\"dica-av\\">"+avancoDica(d[8])+"</div>":"")+objetosDica(d[7])
          :"sem ação no recorte"):"fora dos 30 maiores municípios"),ev);
    }});
    svg.addEventListener("mouseleave",function(){{dica.style.display="none";}});
    // clique num dos 30 maiores = clique na coluna dele no gráfico (rola até
    // o cartão do município e o abre)
    svg.addEventListener("click",function(ev){{
      var p=ev.target.closest("path"),d=p&&mapaM[p.dataset.k];
      if(!d||!d[6])return;
      var barra=document.querySelector('.barra-top30[data-alvo="'+d[6]+'"]');
      if(barra){{dica.style.display="none";barra.dispatchEvent(new MouseEvent("click",{{bubbles:true}}));}}
    }});
  }}

  // Mapa da distribuição do investimento por município ao lado da previsão
  // de conclusão (pedido do usuário em 02/01/2027): cópia do desenho da
  // página (.ra-mapa-guarda), pintada com as cores do recorte (.ra-cm-dados:
  // chave -> [cor, valor total, investimento, orçamento, ações]).
  function ligarMapaConc(raiz){{
    todos(raiz,".ra-cm").forEach(function(sec){{
      var slot=sec.querySelector(".ra-cm-slot"),el=sec.querySelector(".ra-cm-dados");
      if(!slot||!el||slot.querySelector("svg"))return;
      var base=document.querySelector(".ra-mapa-guarda svg")||document.querySelector(".mapa-slot svg");
      if(!base){{slot.innerHTML='<div class="ra-cm-vazio">Mapa indisponível</div>';return;}}
      var M=JSON.parse(el.textContent),svg=base.cloneNode(true);
      var rot=svg.querySelector(".mapa-rotulos");
      if(rot)rot.parentNode.removeChild(rot);
      svg.setAttribute("class","ra-cm-svg");
      svg.setAttribute("aria-label","Mapa da distribuição do investimento por município");
      todos(svg,"path").forEach(function(p){{
        var d=M[p.dataset.k];
        p.setAttribute("fill",d?d[0]:"{RA_MAPA_SEM_ACAO}");
        p.removeAttribute("fill-opacity");
        p.setAttribute("class",d?"com-acao":"");
      }});
      slot.appendChild(svg);
      svg.addEventListener("mousemove",function(ev){{
        var p=ev.target.closest("path");
        if(!p){{dica.style.display="none";return;}}
        var d=M[p.dataset.k];
        mostrarDica("<b>"+p.dataset.n+"</b>"+(d
          ?"<ul>"+linhaDica("Valor total",d[1])+linhaDica("Investimento",d[2])
            +linhaDica("Orçamento (sem investimento)",d[3])+linhaDica("Ações",d[4])+"</ul>"
          :"<div>sem ação no recorte</div>"),ev);
      }});
      svg.addEventListener("mouseleave",function(){{dica.style.display="none";}});
    }});
  }}

  function ligar(raiz){{
    todos(raiz,".det").forEach(function(b){{
      b.addEventListener("click",function(){{alternar(b);}});
    }});

    // Cartão de cada um dos 30 maiores municípios: abre logo abaixo o
    // detalhamento por status; só um cartão aberto por vez.
    var cartoes=todos(raiz,".mun-card:not(.sem-acao)");
    function alternarCartao(cartao){{
      var det=document.getElementById(cartao.getAttribute("aria-controls"));
      var vaiAbrir=det.classList.contains("oculto");
      cartoes.forEach(function(outro){{
        document.getElementById(outro.getAttribute("aria-controls")).classList.add("oculto");
        outro.classList.remove("aberto");
        outro.setAttribute("aria-expanded","false");
      }});
      det.classList.toggle("oculto",!vaiAbrir);
      cartao.classList.toggle("aberto",vaiAbrir);
      cartao.setAttribute("aria-expanded",vaiAbrir?"true":"false");
    }}
    cartoes.forEach(function(cartao){{
      cartao.addEventListener("click",function(){{alternarCartao(cartao);}});
      cartao.addEventListener("keydown",function(ev){{
        if(ev.key==="Enter"||ev.key===" "){{ev.preventDefault();alternarCartao(cartao);}}
      }});
    }});

    // Clicar numa coluna do gráfico rola até o cartão do município e o abre.
    todos(raiz,".barra-top30[data-alvo]").forEach(function(barra){{
      function irParaCartao(){{
        var cartao=document.getElementById(barra.dataset.alvo);
        if(!cartao||cartao.classList.contains("sem-acao"))return;
        cartao.scrollIntoView({{behavior:"smooth",block:"center"}});
        if(!cartao.classList.contains("aberto"))alternarCartao(cartao);
      }}
      barra.addEventListener("click",irParaCartao);
      barra.addEventListener("keydown",function(ev){{
        if(ev.key==="Enter"||ev.key===" "){{ev.preventDefault();irParaCartao();}}
      }});
    }});

    todos(raiz,".barra-top30").forEach(function(b){{
      function html(){{
        return "<b>"+b.dataset.n+"</b><ul>"
          +linhaDica("Posição (população)",b.dataset.pos+"º")
          +linhaDica("Investimento",b.dataset.v)
          +linhaDica("Ações",b.dataset.q)
          +linhaDica("Per capita",b.dataset.pc)
          +linhaDica("Índice de necessidade",b.dataset.idx+" ("+b.dataset.classe+")")
          +"</ul>"+(b.dataset.avanco?"<div class=\\"dica-av\\">"+avancoDica(JSON.parse(b.dataset.avanco))+"</div>":"")
          +(b.dataset.objetos?objetosDica(JSON.parse(b.dataset.objetos)):"");
      }}
      b.addEventListener("mousemove",function(ev){{mostrarDica(html(),ev);}});
      b.addEventListener("mouseleave",function(){{dica.style.display="none";}});
      b.addEventListener("focus",function(){{mostrarDica(html(),null,b);}});
      b.addEventListener("blur",function(){{dica.style.display="none";}});
    }});
    ligarMapa(raiz);
    ligarMapaConc(raiz);
  }}
  window.raLigar=ligar;
  ligar(document);

  // Imprimir/salvar em PDF: o CSS de @media print já abre o que precisa.
  window.gerarPdf=function(){{window.print();}};
}})();
// Janela de cards ao clicar num objeto da grade de município (ver
// detalhe_rank/_dados_cards_acoes_top30) — pedido do usuário em 15/11/2026.
(function(){{
  // Dados das ações: o bloco JSON "ra-oc-dados" do recorte visível (ou o
  // indicado em data-oc pelo contêiner).
  var fundo=document.getElementById("ra-oc-fundo");
  if(!fundo)return;
  if(window.cardsBusca)window.cardsBusca(fundo,{{fechar:".ra-oc-fechar",corpo:".ra-oc-corpo",card:".ra-oc-card"}});
  var D=null,C={{}};
  function carregar(id){{
    var el=document.getElementById(id);
    D=el?JSON.parse(el.textContent):{{campos:[],acoes:[]}};C={{}};
    (D.campos||[]).forEach(function(k,i){{C[k]=i;}});
  }}
  function esc(t){{var d=document.createElement("div");d.textContent=t==null?"":String(t);return d.innerHTML.replace(/"/g,"&quot;").replace(/'/g,"&#39;");}}
  // velocímetro igual ao do PAC (arco de 250°, 76px; ver #pac-gauge em
  // gerar_pptx_pac.py), desenhado aqui mesmo (sem <use>)
  var ARCO='M 11.74 56.39 A 32.06 32.06 0 1 1 64.26 56.39';
  function gauge(v){{
    if(v==null)return '<div class="ra-oc-sem-gauge">Avanço<br>não<br>informado</div>';
    v=Math.max(0,Math.min(100,v));
    return '<svg width="76" height="76" viewBox="0 0 76 76" class="ra-oc-card-gauge">'
      +'<path d="'+ARCO+'" fill="none" stroke="#E9ECF2" stroke-width="9.88" stroke-linecap="round" pathLength="100"></path>'
      +(v>0.5?'<path d="'+ARCO+'" fill="none" stroke="#2E7D32" stroke-width="9.88" stroke-linecap="round" pathLength="100" stroke-dasharray="'+v.toFixed(1)+' 200"></path>':'')
      +'<text x="38" y="43.8" text-anchor="middle" font-size="16" font-weight="900" fill="#0B1F3F">'+(v >= 100 ? "100" : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace(".", ",") : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace(".", ",") : String(Math.round(v)))+'%</text></svg>';
  }}
  function card(a){{
    // data-fi: abre a Ficha Cadastral (RA_JS_FICHA) — pedido de 22/11/2026
    // data-oi/od/oa: investimento, conclusão e avanço pra ordenar (JS_CARDS_BUSCA, 02/12/2026)
    return '<div class="ra-oc-card" data-fi="'+(a[C.fi]==null?'':a[C.fi])+'" data-oi="'+(a[C.vn]==null?'':a[C.vn])+'" data-od="'+esc(a[C.pz]||'')+'" data-oa="'+(a[C.av]==null?'':a[C.av])+'" role="button" tabindex="0" title="Clique para ver a ficha cadastral da ação"><div class="ra-oc-card-topo"><div class="ra-oc-card-id">'
      +'<div class="ra-oc-card-objeto">'+esc(a[C.nome])+'</div>'
      +'<div class="ra-oc-card-mun">'+esc(a[C.mun]||'Município não informado')+'</div>'
      +(a[C.ex]?'<div class="ra-oc-card-ex">'+esc(a[C.ex])+'</div>':'')
      +'</div>'+gauge(a[C.av])+'</div>'
      +(a[C.ds]?'<div class="ra-oc-card-desc" title="'+esc(a[C.ds])+'">'+esc(a[C.ds])+'</div>':'')
      +'<div class="ra-oc-card-rodape">'
      +'<div><div class="ra-oc-card-rotulo">Conclusão prevista</div><div class="ra-oc-card-valor">'+esc(a[C.pz]||'A definir')+'</div></div>'
      +'<div><div class="ra-oc-card-rotulo">Investimento</div><div class="ra-oc-card-inv">'+esc(a[C.val])+'</div></div>'
      +'</div></div>';
  }}
  window.raOcFechar=function(){{if(fundo)fundo.classList.remove("aberta");}};
  document.addEventListener("click",function(ev){{
    var alvo=ev.target.closest(".ra-obj-clic");
    if(!alvo)return;
    var var_el=alvo.closest("[data-oc]");
    carregar(var_el?var_el.dataset.oc:"ra-oc-dados");
    var mun=alvo.dataset.mun,status=alvo.dataset.status,objeto=alvo.dataset.objeto;
    var lista=D.acoes.filter(function(a){{
      return a[C.mu]===mun&&a[C.st]===status&&a[C.ob]===objeto;
    }});
    document.getElementById("ra-oc-titulo").textContent=objeto;
    document.getElementById("ra-oc-sub").textContent=[status,lista.length+(lista.length===1?" ação":" ações")].filter(Boolean).join(" · ");
    document.getElementById("ra-oc-corpo").innerHTML=lista.map(card).join("")
      ||'<div class="ra-oc-vazio">Nenhuma ação encontrada.</div>';
    fundo.classList.add("aberta");
  }});
  // Clique numa célula dos quadros Status × Eixo/Objeto (pedido do usuário
  // em 17/11/2026): ações de TODO o recorte ficam num bloco só, compactado
  // (.ra-qd-dados, gzip + base64, fora do conteúdo trocado pelo seletor
  // eixo × executor); o recorte visível (.ra-quadros data-fe/data-fx) e a
  // célula (data-st/ei/ob) dizem quais mostrar.
  var Q=null;
  function dadosQuadros(td){{
    if(Q)return Promise.resolve(Q);
    var raiz=td.closest(".ra-sel-raiz")||document,el=raiz.querySelector(".ra-qd-dados");
    if(!el||!window.DecompressionStream)return Promise.resolve({{campos:[],acoes:[]}});
    var b=atob(el.textContent.trim()),u=new Uint8Array(b.length);
    for(var i=0;i<b.length;i++)u[i]=b.charCodeAt(i);
    return new Response(new Blob([u]).stream().pipeThrough(new DecompressionStream("gzip"))).json()
      .then(function(d){{Q=d;return d;}});
  }}
  function semNumero(s){{return String(s||"").replace(/^\\d+\\s*-\\s*/,"");}}
  function abrirCelula(td){{
    // fo: objeto escolhido no seletor (23/11/2026)
    var q=td.closest(".ra-quadros")||td,fe=q.dataset.fe||"",fx=q.dataset.fx||"",fo=q.dataset.fo||"";
    var st=td.dataset.st||"",ei=td.dataset.ei||"",ob=td.dataset.ob||"";
    dadosQuadros(td).then(function(d){{
      D=d;C={{}};(D.campos||[]).forEach(function(k,i){{C[k]=i;}});
      var lista=D.acoes.filter(function(a){{
        return (!st||a[C.fs]===st)&&(!ei||a[C.ei]===ei)&&(!ob||a[C.ob]===ob)
          &&(!fe||a[C.ei]===fe)&&(!fx||a[C.fx]===fx)&&(!fo||a[C.ob]===fo);
      }});
      document.getElementById("ra-oc-titulo").textContent=ob||fo||ei||fe||"Todas as ações";
      document.getElementById("ra-oc-sub").textContent=[ob?(ei||fe):"",st?semNumero(st):"Todos os status",fx,
        lista.length+(lista.length===1?" ação":" ações")].filter(Boolean).join(" · ");
      document.getElementById("ra-oc-corpo").innerHTML=lista.map(card).join("")
        ||'<div class="ra-oc-vazio">Nenhuma ação encontrada.</div>';
      fundo.classList.add("aberta");
    }});
  }}
  document.addEventListener("click",function(ev){{
    var td=ev.target.closest&&ev.target.closest(".ra-cel-clic");
    if(td)abrirCelula(td);
  }});
  document.addEventListener("keydown",function(ev){{
    var td=ev.target.closest&&ev.target.closest(".ra-cel-clic");
    if(td&&(ev.key==="Enter"||ev.key===" ")){{ev.preventDefault();abrirCelula(td);}}
  }});
  // Previsão de conclusão das obras em andamento (25/11/2026): chave
  // Semestral (vale para todos os recortes do seletor) e clique na coluna
  function abrirConclusao(col){{
    dadosQuadros(col).then(function(d){{
      D=d;C={{}};(D.campos||[]).forEach(function(k,i){{C[k]=i;}});
      var lista=(col.dataset.ix||"").split(",").filter(Boolean).map(function(i){{return D.acoes[+i];}}).filter(Boolean);
      document.getElementById("ra-oc-titulo").textContent="Conclusão prevista: "+(col.dataset.nome||"");
      document.getElementById("ra-oc-sub").textContent="Obras/Serviços em Andamento · "+lista.length+(lista.length===1?" obra":" obras");
      document.getElementById("ra-oc-corpo").innerHTML=lista.map(card).join("")
        ||'<div class="ra-oc-vazio">Nenhuma obra encontrada.</div>';
      fundo.classList.add("aberta");
    }});
  }}
  document.addEventListener("click",function(ev){{
    var ch=ev.target.closest&&ev.target.closest(".ra-conc-chave");
    if(ch){{
      var raiz=ch.closest(".ra-sel-raiz")||document.body,liga=!raiz.classList.contains("conc-sem");
      raiz.classList.toggle("conc-sem",liga);
      raiz.querySelectorAll(".ra-conc-chave").forEach(function(b){{b.setAttribute("aria-checked",liga);}});
      return;
    }}
    var col=ev.target.closest&&ev.target.closest(".ra-conc-clic");
    if(col)abrirConclusao(col);
  }});
  document.addEventListener("keydown",function(ev){{
    var col=ev.target.closest&&ev.target.closest(".ra-conc-clic");
    if(col&&(ev.key==="Enter"||ev.key===" ")){{ev.preventDefault();abrirConclusao(col);}}
  }});
  // Clique num município do mapa ao lado da previsão de conclusão
  // (02/01/2027): cards das ações dele no recorte (eixo/secretaria/objeto
  // do recorte em data-fe/fx/fo, como nos quadros)
  function abrirMunicipio(p){{
    var sec=p.closest(".ra-cm");
    if(!sec)return;
    var fe=sec.dataset.fe||"",fx=sec.dataset.fx||"",fo=sec.dataset.fo||"",k=p.dataset.k;
    dadosQuadros(sec).then(function(d){{
      D=d;C={{}};(D.campos||[]).forEach(function(c,i){{C[c]=i;}});
      var lista=D.acoes.filter(function(a){{
        return a[C.mk]===k&&(!fe||a[C.ei]===fe)&&(!fx||a[C.fx]===fx)&&(!fo||a[C.ob]===fo);
      }});
      document.getElementById("ra-oc-titulo").textContent=p.dataset.n||"";
      document.getElementById("ra-oc-sub").textContent=[fe,fx,fo,lista.length+(lista.length===1?" ação":" ações")].filter(Boolean).join(" · ");
      document.getElementById("ra-oc-corpo").innerHTML=lista.map(card).join("")
        ||'<div class="ra-oc-vazio">Nenhuma ação encontrada.</div>';
      fundo.classList.add("aberta");
    }});
  }}
  document.addEventListener("click",function(ev){{
    var p=ev.target.closest&&ev.target.closest(".ra-cm-svg path.com-acao");
    if(!p)return;
    var dc=document.getElementById("dica");
    if(dc)dc.style.display="none";
    abrirMunicipio(p);
  }});
  if(fundo)fundo.addEventListener("click",function(ev){{if(ev.target===fundo)window.raOcFechar();}});
  document.addEventListener("keydown",function(e){{
    if(!fundo||!fundo.classList.contains("aberta"))return;
    if(e.key==="Escape")window.raOcFechar();
  }});
}})();
"""

    # Janela de cards ao clicar num objeto (ver detalhe_rank/.ra-obj-clic):
    # fica FORA de <main>, igual ao tooltip #dica, pelo mesmo motivo (ver
    # oc_html em montar_partes_html_monitoramento) — pedido do usuário em
    # 15/11/2026.
    oc_dados_json = json.dumps(dados_cards_acoes, ensure_ascii=False,
                               separators=(",", ":")).replace("</", "<\\/")
    oc_html = (
        f'<script type="application/json" id="ra-oc-dados">{oc_dados_json}</script>'
        '<div id="ra-oc-fundo">'
        '<div class="ra-oc-janela" role="dialog" aria-modal="true">'
        '<div class="ra-oc-topo"><div><div id="ra-oc-titulo" class="ra-oc-titulo"></div>'
        '<div id="ra-oc-sub" class="ra-oc-sub"></div></div>'
        '<button type="button" class="ra-oc-fechar" onclick="raOcFechar()" title="Fechar (Esc)">&times;</button></div>'
        '<div id="ra-oc-corpo" class="ra-oc-corpo"></div></div></div>'
        # Ficha Cadastral da ação, por cima da janela de cards (RA_JS_FICHA)
        '<div id="ra-ficha-fundo"><div class="ra-ficha-janela" role="dialog" aria-modal="true">'
        '<div class="ra-ficha-topo"><div class="ra-ficha-titulo">Ficha Cadastral · Ações em Monitoramento</div>'
        '<button type="button" class="ra-ficha-fechar" title="Fechar (Esc)">&times;</button></div>'
        '<div class="ra-ficha-corpo"></div></div></div>'
    )

    return {
        "cards_html": cards_html,
        "card_total_html": card_total_html,
        "aviso_cards_html": aviso_cards_html,
        "filtros_html": filtros_html,
        "secao_mapa": secao_mapa,
        "mapa_svg": mapa_svg,
        "secao_top30_grafico": secao_top30_grafico,
        "secao_cartoes": secao_cartoes,
        "quadro_status_eixo_html": quadro_status_eixo_html,
        "quadro_status_objeto_html": quadro_status_objeto_html,
        # + janela da Ficha Cadastral (pedido do usuário em 22/11/2026): CSS
        # e JS próprios dela e o desenho comum (pac.JS_FICHA_VISUAL)
        "css_bruto": css_bruto + RA_CSS_FICHA + (
            pac.css_ficha_visual_clara("#ra-ficha-fundo") if hasattr(pac, "css_ficha_visual_clara") else ""),
        "js_bruto": JS_CARDS_BUSCA + "\n" + js_bruto + RA_JS_FICHA + "\n" + getattr(pac, "JS_FICHA_VISUAL", ""),
        "oc_html": oc_html,
        "recorte_txt": recorte_txt,
        "agora": agora,
        "titulo": titulo,
    }


# Janela da Ficha Cadastral das ações em monitoramento no HTML (página
# autônoma e página MON_ACOES da Apresentação CGAPE) — pedido do usuário em
# 22/11/2026. Fica fora de .mon-ra (como #ra-oc-fundo), por cima da janela
# de cards; cores fixas (as variáveis --navy etc. ficam presas em .mon-ra).
RA_CSS_FICHA = """
#ra-oc-fundo .ra-oc-card{cursor:pointer;transition:box-shadow .15s,border-color .15s}
#ra-oc-fundo .ra-oc-card:hover,#ra-oc-fundo .ra-oc-card:focus{border-color:#0B1F3F;box-shadow:0 4px 14px rgba(11,31,63,.15);outline:none}
#ra-ficha-fundo{display:none;position:fixed;inset:0;z-index:1250;background:rgba(11,31,63,.55);align-items:center;justify-content:center;padding:24px;font-family:'Roboto','Segoe UI',Arial,sans-serif}
#ra-ficha-fundo.aberta{display:flex}
#ra-ficha-fundo .ra-ficha-janela{background:#fff;border-radius:12px;width:min(1100px,100%);max-height:100%;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.35);overflow:hidden}
#ra-ficha-fundo .ra-ficha-topo{display:flex;justify-content:space-between;align-items:center;gap:16px;padding:16px 22px;border-bottom:3px solid #E0AB45;background:#F7F8FA}
#ra-ficha-fundo .ra-ficha-titulo{font-size:20px;font-weight:900;color:#0B1F3F}
#ra-ficha-fundo .ra-ficha-fechar{font-size:28px;line-height:1;border:none;background:none;cursor:pointer;color:#5B6576}
#ra-ficha-fundo .ra-ficha-fechar:hover{color:#0B1F3F}
#ra-ficha-fundo .ra-ficha-corpo{padding:0 22px 22px;overflow-y:auto}
#ra-ficha-fundo .ra-ficha-vazio{padding:30px 4px;color:#5B6576;font-size:14px}
@media print{#ra-ficha-fundo{display:none!important}}
"""

# Clique num card da janela de cards (#ra-oc-fundo) abre a ficha: os dados
# de TODAS as ações do recorte vêm compactados (.ra-fichas-dados, gzip +
# base64, ver _fichas_mon_tabela) e são lidos uma vez só, no 1º clique.
# Campo de busca em TODAS as janelas de cards (pedido do usuário em
# 24/11/2026): dash do PAC (#cards-acoes-fundo), dash do Monitoramento
# (#raOcFundo), HTML do Monitoramento (#ra-oc-fundo) e Apresentação HTML
# (#oc-fundo). Filtra os cards já desenhados pelo texto de cada um (todas as
# palavras, sem acento/caixa); conteúdo novo na janela zera a busca. Definição
# única, protegida contra inclusão repetida na mesma página.
JS_CARDS_BUSCA = r"""
(function () {
  if (window.cardsBusca) return;
  var CSS = ".cards-busca{display:flex;align-items:center;gap:10px;margin-left:auto;margin-right:6px;align-self:center;flex:none}" +
    ".cards-busca-campo{position:relative;display:block}" +
    ".cards-busca input{font:inherit;font-size:13px;color:inherit;background:rgba(128,128,128,.10);border:1px solid rgba(128,128,128,.45);" +
    "border-radius:8px;padding:7px 10px 7px 30px;width:280px;max-width:40vw;outline:none;box-sizing:border-box}" +
    ".cards-busca input:focus{border-color:#2B8FD6;box-shadow:0 0 0 2px rgba(43,143,214,.25)}" +
    ".cards-busca svg{position:absolute;left:10px;top:50%;transform:translateY(-50%);opacity:.6;pointer-events:none}" +
    ".cards-busca-n{font-size:12px;opacity:.75;white-space:nowrap}" +
    ".cards-busca-vazio{grid-column:1/-1;padding:20px 4px;font-size:13px;opacity:.7}" +
    ".cards-ordem{font:inherit;font-size:13px;color:inherit;background-color:rgba(128,128,128,.10);border:1px solid rgba(128,128,128,.45);" +
    "border-radius:8px;padding:6px 8px;outline:none;cursor:pointer;max-width:30vw;box-sizing:border-box}" +
    ".cards-ordem:focus-visible{border-color:#2B8FD6;box-shadow:0 0 0 2px rgba(43,143,214,.25)}" +
    ".cards-ordem option{background-color:#fff;color:#0B1F3F}" +
    "@media print{.cards-busca{display:none!important}}";
  function norm(t) { return String(t || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase(); }
  function ehVazio(n) { return n.classList && n.classList.contains("cards-busca-vazio"); }
  // ORDENAR os cards (02/12/2026, pedido do usuário): por investimento,
  // conclusão prevista ou avanço físico, em todas as janelas de cards. Cada
  // card traz data-oi (investimento, número), data-od (dd/mm/aaaa ou "A
  // definir") e data-oa (avanço em %). Sem o dado, o card vai pro fim. A
  // escolha fica salva no navegador e vale pra todas as janelas.
  var ORDENS = [["", "Ordem padrão"], ["inv-desc", "Maior investimento"], ["inv-asc", "Menor investimento"],
    ["dt-asc", "Conclusão mais próxima"], ["dt-desc", "Conclusão mais distante"],
    ["av-desc", "Maior avanço físico"], ["av-asc", "Menor avanço físico"]];
  var CHAVE_ORDEM = "cgapeOrdemCards";
  function lerOrdem() { try { return localStorage.getItem(CHAVE_ORDEM) || ""; } catch (e) { return ""; } }
  function gravarOrdem(v) { try { localStorage.setItem(CHAVE_ORDEM, v); } catch (e) {} }
  function numero(s) { if (s == null || s === "") return null; var x = parseFloat(s); return isNaN(x) ? null : x; }
  function dataNum(s) { var m = /(\d{2})\/(\d{2})\/(\d{4})/.exec(s || ""); return m ? +(m[3] + m[2] + m[1]) : null; }
  function valorOrdem(c, campo) {
    if (campo === "inv") return numero(c.getAttribute("data-oi"));
    if (campo === "dt") return dataNum(c.getAttribute("data-od"));
    return numero(c.getAttribute("data-oa"));
  }
  var seqOrdem = 0;
  // fundo: a janela; o.fechar / o.corpo / o.card: seletores do botão de
  // fechar (o campo entra antes dele), da área dos cards e de cada card.
  window.cardsBusca = function (fundo, o) {
    if (!fundo || fundo._cardsBusca) return;
    var fechar = fundo.querySelector(o.fechar), corpo = fundo.querySelector(o.corpo);
    if (!fechar || !corpo) return;
    fundo._cardsBusca = true;
    if (!document.getElementById("cards-busca-css")) {
      var st = document.createElement("style");
      st.id = "cards-busca-css"; st.textContent = CSS;
      document.head.appendChild(st);
    }
    var w = document.createElement("div");
    w.className = "cards-busca";
    w.innerHTML = '<span class="cards-busca-n"></span>' +
      '<select class="cards-ordem" aria-label="Ordenar os cards" title="Ordenar os cards">' +
      ORDENS.map(function (op) { return '<option value="' + op[0] + '">' + op[1] + '</option>'; }).join("") +
      '</select><label class="cards-busca-campo">' +
      '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round">' +
      '<circle cx="11" cy="11" r="7"></circle><path d="M21 21l-4.3-4.3"></path></svg>' +
      '<input type="search" placeholder="Buscar nos cards (ação, município, executor…)" autocomplete="off" aria-label="Buscar nos cards"></label>';
    fechar.parentNode.insertBefore(w, fechar);
    var inp = w.querySelector("input"), n = w.querySelector(".cards-busca-n");
    // Janela (filho direto do fundo): durante a busca fica com o tamanho de
    // antes de filtrar — com poucos cards ela encolhia e, centralizada, o
    // cabeçalho (título, busca, fechar) mudava de lugar (pedido do usuário
    // em 25/11/2026)
    var jan = corpo;
    while (jan.parentNode && jan.parentNode !== fundo) jan = jan.parentNode;
    function travar(sim) {
      if (!jan || jan === document.body) return;
      if (sim && !jan._cbTrava) {
        jan.style.minHeight = jan.offsetHeight + "px";
        jan.style.minWidth = jan.offsetWidth + "px";
        jan._cbTrava = true;
      } else if (!sim && jan._cbTrava) {
        jan.style.minHeight = ""; jan.style.minWidth = "";
        jan._cbTrava = false;
      }
    }
    function aplicar() {
      var termos = norm(inp.value).split(/\s+/).filter(Boolean);
      travar(termos.length > 0);
      var cards = corpo.querySelectorAll(o.card), vis = 0;
      Array.prototype.forEach.call(cards, function (c) {
        if (c._cbTxt == null) c._cbTxt = norm(c.textContent);
        var ok = termos.every(function (t) { return c._cbTxt.indexOf(t) !== -1; });
        c.style.display = ok ? "" : "none";
        if (ok) vis++;
      });
      var vazio = corpo.querySelector(".cards-busca-vazio");
      if (termos.length && cards.length && !vis) {
        if (!vazio) {
          vazio = document.createElement("div");
          vazio.className = "cards-busca-vazio";
          vazio.textContent = "Nenhum card com o texto buscado.";
          corpo.appendChild(vazio);
        }
      } else if (vazio) vazio.parentNode.removeChild(vazio);
      n.textContent = termos.length && cards.length ? vis + " de " + cards.length : "";
    }
    inp.addEventListener("input", aplicar);
    inp.addEventListener("keydown", function (ev) {
      // Esc com texto limpa a busca; sem texto, segue e fecha a janela
      if (ev.key === "Escape" && inp.value) { ev.preventDefault(); inp.value = ""; aplicar(); }
      if (ev.key !== "Escape") ev.stopPropagation();
    });
    var sel = w.querySelector(".cards-ordem"), obs = null;
    sel.value = lerOrdem();
    if (sel.selectedIndex < 0) sel.value = "";
    function ordenar() {
      var cards = Array.prototype.slice.call(corpo.querySelectorAll(o.card));
      cards.forEach(function (c) { if (c._cbOrd == null) c._cbOrd = seqOrdem++; });
      var v = sel.value, campo = v.split("-")[0], desc = /-desc$/.test(v);
      var pais = [];
      cards.forEach(function (c) { if (pais.indexOf(c.parentNode) < 0) pais.push(c.parentNode); });
      pais.forEach(function (p) {
        var lista = cards.filter(function (c) { return c.parentNode === p; });
        var marca = document.createComment("");
        p.insertBefore(marca, lista[0]);
        lista.sort(function (a, b) {
          if (v) {
            var x = valorOrdem(a, campo), y = valorOrdem(b, campo);
            if (x == null && y != null) return 1;
            if (y == null && x != null) return -1;
            if (x != null && y != null && x !== y) return desc ? y - x : x - y;
          }
          return a._cbOrd - b._cbOrd;   // empate / padrão: ordem original
        });
        lista.forEach(function (c) { p.insertBefore(c, marca); });
        p.removeChild(marca);
      });
      // a reordenação não conta como "cards novos" (não zera a busca)
      if (obs) obs.takeRecords();
    }
    sel.addEventListener("change", function () { gravarOrdem(sel.value); ordenar(); });
    // setas no seletor não acionam atalhos do dash por trás; Esc segue e fecha
    sel.addEventListener("keydown", function (ev) { if (ev.key !== "Escape") ev.stopPropagation(); });
    // cards novos na janela (outro clique) -> busca zerada, ordem escolhida mantida
    obs = new MutationObserver(function (ms) {
      var novo = ms.some(function (m) {
        return Array.prototype.some.call(m.addedNodes, function (x) { return !ehVazio(x); }) ||
               Array.prototype.some.call(m.removedNodes, function (x) { return !ehVazio(x); });
      });
      if (novo) { inp.value = ""; aplicar(); ordenar(); }
    });
    obs.observe(corpo, {childList: true});
    ordenar();
  };
})();
"""


RA_JS_FICHA = r"""
(function(){
  var fundo=document.getElementById("ra-ficha-fundo");
  if(!fundo)return;
  document.body.appendChild(fundo);
  var corpo=fundo.querySelector(".ra-ficha-corpo"),F=null;
  function dados(){
    if(F)return Promise.resolve(F);
    var el=document.querySelector(".ra-fichas-dados");
    if(!el||!window.DecompressionStream)return Promise.resolve(null);
    var b=atob(el.textContent.trim()),u=new Uint8Array(b.length);
    for(var i=0;i<b.length;i++)u[i]=b.charCodeAt(i);
    return new Response(new Blob([u]).stream().pipeThrough(new DecompressionStream("gzip"))).json()
      .then(function(d){F=d;return d;});
  }
  function fechar(){fundo.classList.remove("aberta");}
  function abrir(fi){
    corpo.innerHTML='<div class="ra-ficha-vazio">Carregando a ficha…</div>';
    fundo.classList.add("aberta");
    dados().then(function(d){
      var linha=d&&d.linhas[String(fi)];
      if(!linha||!window.FichaVisual){corpo.innerHTML='<div class="ra-ficha-vazio">Ficha indisponível.</div>';return;}
      var f={};d.campos.forEach(function(k,i){f[k]=linha[i];});
      corpo.innerHTML=window.FichaVisual.generica(f,d.esquema);
      corpo.scrollTop=0;
    });
  }
  window.raAbrirFicha=abrir;   // busca geral da Apresentação (interface_mobile.py)
  document.addEventListener("click",function(ev){
    var c=ev.target.closest&&ev.target.closest("#ra-oc-fundo .ra-oc-card[data-fi]");
    if(c&&c.dataset.fi!=="")abrir(c.dataset.fi);
  });
  document.addEventListener("keydown",function(ev){
    var c=ev.target.closest&&ev.target.closest("#ra-oc-fundo .ra-oc-card[data-fi]");
    if(c&&c.dataset.fi!==""&&(ev.key==="Enter"||ev.key===" ")){ev.preventDefault();abrir(c.dataset.fi);}
  });
  fundo.addEventListener("click",function(ev){if(ev.target===fundo||ev.target.closest(".ra-ficha-fechar"))fechar();});
  // Esc fecha só a ficha (a janela de cards por baixo continua aberta)
  window.addEventListener("keydown",function(ev){
    if(ev.key!=="Escape"||!fundo.classList.contains("aberta"))return;
    ev.stopImmediatePropagation();ev.preventDefault();fechar();
  },true);
})();
"""


CSS_CONC_HTML = """
/* Previsão de conclusão das obras em andamento com a chave Semestral
   (pedido do usuário em 25/11/2026) */
.ra-conc-tit{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;margin-bottom:10px}
.ra-conc-tit h2{margin:0 0 3px}
.ra-conc-tit small{font-size:12px;color:var(--cinza)}
.ra-conc-chave{display:inline-flex;background:none;border:0;padding:0;cursor:pointer;font:inherit;flex:none}
.ra-conc-chave:focus-visible{outline:none}
.ra-conc-chave .chave-3m6m{--c3-cor:#0C7D6D}
.ra-conc-graf{display:flex;align-items:stretch;gap:6px}
.ra-conc-col{flex:1;min-width:0;display:flex;flex-direction:column;border-radius:6px;padding:2px 0}
.ra-conc-clic{cursor:pointer}
.ra-conc-clic:hover,.ra-conc-clic:focus-visible{background:var(--claro);outline:none}
.ra-conc-area{height:150px;display:flex;flex-direction:column;justify-content:flex-end;align-items:center}
.ra-conc-area i{display:block;width:62%;max-width:38px;border-radius:4px 4px 0 0;background:var(--azul)}
.ra-conc-venc .ra-conc-area i{background:#D9822B}
.ra-conc-sem .ra-conc-area i{background:#8C96A5}
.ra-conc-apos .ra-conc-area i{background:#D64545}
.ra-conc-n{font-size:12px;font-weight:800;color:var(--navy);margin-bottom:3px}
.ra-conc-rot{text-align:center;font-size:11.5px;font-weight:700;color:var(--navy);line-height:1.25;margin-top:4px}
.ra-conc-rot small{display:block;font-size:10.5px;font-weight:400;color:var(--cinza)}
.ra-conc-venc .ra-conc-rot{color:#D9822B}
/* visão trimestral x semestral (depois de .ra-conc-graf, que define o flex) */
.ra-conc .ra-conc-so-sem,.ra-conc .ra-conc-sem-graf{display:none}
.conc-sem .ra-conc .ra-conc-so-sem{display:inline}
.conc-sem .ra-conc .ra-conc-so-tri{display:none}
.conc-sem .ra-conc .ra-conc-sem-graf{display:flex}
.conc-sem .ra-conc .ra-conc-tri-graf{display:none}
/* celular (02/01/2027): as colunas encolhiam até os rótulos se encostarem
   ("Vencidas" x "1º tri"); o gráfico passa a rolar para o lado, com colunas
   de no mínimo 58px — como na Apresentação (interface_mobile) */
@media screen and (max-width:768px){.ra-conc-graf{overflow-x:auto;padding-bottom:4px}.ra-conc-col{flex:1 0 58px}}
@media print{.ra-conc{break-inside:avoid}}
/* Mapa da distribuição do investimento por município: à direita da previsão
   de conclusão na tela larga (16:9) e logo abaixo dela no celular — pedido
   do usuário em 02/01/2027 */
.ra-conc-duo{display:grid;grid-template-columns:minmax(0,1.6fr) minmax(0,1fr);gap:22px;align-items:stretch;margin-bottom:22px}
.ra-conc-duo>section{margin-bottom:0;min-width:0}
.ra-conc-duo>section:only-child{grid-column:1/-1}
.ra-cm{display:flex;flex-direction:column}
.ra-cm-slot{flex:1;display:flex;align-items:center;justify-content:center;min-height:150px}
.ra-cm-svg{width:100%;height:auto;max-height:250px;display:block}
.ra-cm-svg path{stroke:#fff;stroke-width:.4}
.ra-cm-svg path.com-acao{cursor:pointer}
.ra-cm-svg path.com-acao:hover{stroke:var(--navy);stroke-width:1.4}
.ra-cm-vazio{font-size:12.5px;color:var(--cinza)}
.ra-cm-leg{display:flex;flex-wrap:wrap;gap:4px 12px;margin-top:10px;font-size:11.5px;color:var(--cinza)}
.ra-cm-leg i{display:inline-block;width:14px;height:10px;border-radius:2px;margin-right:5px;vertical-align:-1px}
.ra-cm-nota{margin-top:4px;font-size:11px;font-style:italic;color:var(--cinza)}
@media (max-width:900px){.ra-conc-duo{grid-template-columns:1fr}}
@media print{.ra-cm{break-inside:avoid}.ra-cm-svg{max-height:320px}}
"""


# Só no HTML avulso (na Apresentação as mesmas regras já existem em
# interface_mobile, sob .slide .mon-ra) — 02/01/2027: no celular o "R$ 53,64
# BI*" e a nota de rodapé passavam da borda, e o botão de filtros (fixo, à
# esquerda, logo abaixo do cabeçalho) cobria o começo do "Base completa.".
CSS_MON_AVULSO_CELULAR = """
@media screen and (max-width:768px){.destaque{gap:10px 20px}.destaque-valor{font-size:clamp(32px,11.5vw,60px)}.destaque-qtd{padding-left:14px}.destaque-qtd .destaque-valor{font-size:34px}.card-nota{padding-left:0;overflow-wrap:anywhere}.ra-recorte>.filtros{padding-left:52px;min-height:32px}}
"""


CSS_SELETOR_RECORTE = """
/* Painel lateral (esquerda) no lugar da barra flutuante no rodapé — pedido
   do usuário em 18/11/2026: cobria conteúdo da página ao abrir perto do
   fim da tela, e misturava com o resto do conteúdo. Desliza por cima do
   conteúdo (não empurra), com rolagem própria se a lista for comprida. */
.sel-recorte{position:fixed;left:0;top:0;height:100vh;width:260px;max-width:82vw;z-index:1000;display:flex;flex-direction:column;gap:16px;background:rgba(11,31,63,.97);padding:calc(var(--topo-filtros,16px) + 54px) 14px 16px;overflow-y:auto;transform:translateX(-100%);transition:transform .25s;pointer-events:none}
body.filtros-abertos .sel-recorte{transform:translateX(0);pointer-events:auto;box-shadow:4px 0 18px rgba(0,0,0,.35)}
.sel-recorte-grupo{display:flex;flex-direction:column;gap:2px}
.sel-recorte-titulo{color:#8FA6C9;font:700 11px 'Roboto','Segoe UI',Arial,sans-serif;letter-spacing:.8px;text-transform:uppercase;margin:0 0 4px 10px}
.sel-barra{display:flex;flex-direction:column;gap:2px}
.sel-barra button{background:transparent;color:#C9D6EA;border:none;border-radius:7px;padding:9px 12px;font:700 13px 'Roboto','Segoe UI',Arial,sans-serif;letter-spacing:.3px;cursor:pointer;text-align:left}
.sel-barra button:hover{background:rgba(255,255,255,.12);color:#fff}
.sel-barra button.oculto{display:none}
.sel-barra-eixo button.ativo{background:#4FA3E0;color:#0B1F3F}
.sel-barra-sec button.ativo{background:#E68A00;color:#fff}
/* Objeto (23/11/2026): grupo recolhível, objeto escolhido ao lado do título */
.sel-barra-obj button.ativo{background:#2E8B57;color:#fff}
.sel-obj-grupo{display:block}
.sel-obj-titulo{list-style:none;cursor:pointer;user-select:none;display:flex;align-items:center;gap:8px;color:#8FA6C9;font:700 11px 'Roboto','Segoe UI',Arial,sans-serif;letter-spacing:.8px;text-transform:uppercase;padding:6px 10px;border-radius:7px}
.sel-obj-titulo::-webkit-details-marker{display:none}
.sel-obj-titulo::before{content:"▸";font-size:11px;transition:transform .2s}
.sel-obj-grupo[open]>.sel-obj-titulo::before{transform:rotate(90deg)}
.sel-obj-titulo:hover{background:rgba(255,255,255,.08);color:#fff}
.sel-obj-atual{margin-left:auto;max-width:130px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;text-transform:none;letter-spacing:0;font-weight:600;color:#fff}
.sel-obj-grupo[open] .sel-obj-atual{display:none}
@media print{.sel-recorte{display:none!important}}
/* Botão que liga/desliga o painel (só existe na página autônoma — embutida
   na Apresentação CGAPE, o botão é o dela, .btn-filtros também, e já
   controla o mesmo body.filtros-abertos) — pedido do usuário em
   17/11/2026, no lugar da régua de proximidade da borda inferior, que
   cobria conteúdo da página ao rolar. Posição (top) logo abaixo da faixa
   do cabeçalho, calculada em JS (ver posicionarBotaoFiltros) porque a
   altura do cabeçalho varia — pedido do usuário em 18/11/2026. */
.btn-filtros{position:fixed;left:14px;top:var(--topo-filtros,16px);z-index:1001;width:44px;height:44px;border-radius:50%;border:none;background:rgba(11,31,63,.85);color:#C9D6EA;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;box-shadow:0 4px 16px rgba(0,0,0,.3);transition:background .2s,color .2s}
.btn-filtros svg{width:20px;height:20px}
.btn-filtros:hover{background:rgba(11,31,63,1);color:#fff}
.btn-filtros.ativo{background:#4FA3E0;color:#0B1F3F}
@media print{.btn-filtros{display:none!important}}
"""

JS_SELETOR_RECORTE = """
(function(){
  // Seletor EIXO x SECRETARIA (pedido do usuário em 16/11/2026),
  // no mesmo desenho dos seletores de Gestão/Secretaria do PAC: barras
  // flutuantes no rodapé, que só aparecem com um clique no botão
  // .btn-filtros (body.filtros-abertos — pedido do usuário em 17/11/2026,
  // no lugar da régua de proximidade da borda inferior). Cada combinação
  // com ação é o conteúdo inteiro já calculado, guardado compactado (gzip
  // + base64) num <script class="ra-v" data-k="E|X">; ao escolher, é
  // descompactado, posto no lugar e os eventos ligados de novo
  // (window.raLigar).
  function bytes(s){var b=atob(s),u=new Uint8Array(b.length);for(var i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u;}
  function esconderDica(){["dica","mon-dica"].forEach(function(id){var d=document.getElementById(id);if(d)d.style.display="none";});}
  var raiz=document.querySelector(".ra-sel-raiz"),barra=document.querySelector(".sel-recorte");
  if(!raiz||!barra)return;
  var lista=raiz.querySelector(".ra-v-lista");
  if(!lista)return;
  // chaves "eixo|secretaria|objeto" (objeto desde 23/11/2026)
  var V=JSON.parse(lista.textContent),cache={},atual="0|0|0",e=0,x=0,o=0;
  var cont=raiz.querySelector(".ra-recorte");
  var bEixo=Array.prototype.slice.call(barra.querySelectorAll(".sel-eixo-btn"));
  var bSec=Array.prototype.slice.call(barra.querySelectorAll(".sel-sec-btn"));
  var bObj=Array.prototype.slice.call(barra.querySelectorAll(".sel-obj-btn"));
  var objAtual=barra.querySelector(".sel-obj-atual");
  function tem(a,b,c){return V.indexOf(a+"|"+b+"|"+c)>=0;}
  // Botão .btn-filtros logo abaixo da faixa do cabeçalho (pedido do usuário
  // em 18/11/2026): a altura do cabeçalho varia (título, subtítulo, "base
  // atualizada em"), então é medida em JS em vez de um valor fixo no CSS.
  // Grava em --topo-filtros (document.documentElement): o botão usa direto
  // (top:var(--topo-filtros)) e o painel lateral soma a altura do botão pra
  // não cobrir o primeiro item da lista (ver .sel-recorte no CSS).
  // Compartilhada com a Apresentação CGAPE (gerar_pptx_pac.py define a
  // mesma função, idêntica — ver lá): cada página calcula a sua.
  window.posicionarBotaoFiltros=window.posicionarBotaoFiltros||function(){
    var cab=document.querySelector(".slide.ativo .cabecalho")||document.querySelector("header");
    var topo=cab?cab.getBoundingClientRect().bottom+10:16;
    document.documentElement.style.setProperty("--topo-filtros",Math.max(10,topo)+"px");
  };
  // página autônoma: o botão .btn-filtros é dela (na Apresentação CGAPE o
  // botão e o clique-fora-fecha já são do carrossel, que liga o mesmo
  // body.filtros-abertos — ver JS em gerar_pptx_pac.py).
  if(!document.getElementById("nav-carrossel")){
    var btnFiltros=document.getElementById("btn-filtros");
    if(btnFiltros){
      window.posicionarBotaoFiltros();
      window.addEventListener("resize",window.posicionarBotaoFiltros);
      btnFiltros.onclick=function(ev){
        ev.stopPropagation();
        var aberto=document.body.classList.toggle("filtros-abertos");
        btnFiltros.classList.toggle("ativo",aberto);
        btnFiltros.setAttribute("aria-expanded",aberto?"true":"false");
      };
      document.addEventListener("click",function(ev){
        if(!document.body.classList.contains("filtros-abertos"))return;
        if(ev.target.closest(".sel-recorte,.btn-filtros"))return;
        document.body.classList.remove("filtros-abertos");
        btnFiltros.classList.remove("ativo");
        btnFiltros.setAttribute("aria-expanded","false");
      });
    }
  }
  function abrir(k){
    if(cache[k])return Promise.resolve(cache[k]);
    var el=raiz.querySelector('.ra-v[data-k="'+k+'"]');
    var fluxo=new Blob([bytes(el.textContent.trim())]).stream().pipeThrough(new DecompressionStream("gzip"));
    return new Response(fluxo).text().then(function(h){cache[k]=h;return h;});
  }
  function controles(){
    bEixo.forEach(function(b){b.classList.toggle("ativo",+b.dataset.e===e);});
    // secretaria/objeto sem ação no que já foi escolhido some da barra
    // (igual ao PAC)
    bSec.forEach(function(b){
      var i=+b.dataset.x;
      b.classList.toggle("ativo",i===x);
      b.classList.toggle("oculto",i!==0&&!tem(e,i,o));
    });
    bObj.forEach(function(b){
      var i=+b.dataset.o;
      b.classList.toggle("ativo",i===o);
      b.classList.toggle("oculto",i!==0&&!tem(e,x,i));
      if(i===o&&objAtual)objAtual.textContent=i===0?"Todos":b.textContent;
    });
  }
  function mostrar(ne,nx,no){
    // combinação inexistente: solta primeiro o objeto, depois a secretaria
    if(!tem(ne,nx,no))no=0;
    if(!tem(ne,nx,no))nx=0;
    var k=ne+"|"+nx+"|"+no;
    e=ne;x=nx;o=no;controles();
    if(k===atual)return;
    if(!window.DecompressionStream){alert("Este navegador não consegue abrir os recortes. Use o Edge ou o Chrome atualizados.");return;}
    document.body.style.cursor="progress";
    abrir(k).then(function(h){
      var svg=cont.querySelector(".mapa-slot svg"),guarda=document.querySelector(".ra-mapa-guarda");
      if(svg&&guarda)guarda.appendChild(svg);
      cont.innerHTML=h;atual=k;
      window.raLigar(cont);
      esconderDica();
      document.body.style.cursor="";
    }).catch(function(err){document.body.style.cursor="";alert("Não consegui abrir o recorte: "+err);});
  }
  bEixo.forEach(function(b){b.addEventListener("click",function(){mostrar(+b.dataset.e,x,o);});});
  bSec.forEach(function(b){b.addEventListener("click",function(){mostrar(e,+b.dataset.x,o);});});
  bObj.forEach(function(b){b.addEventListener("click",function(){mostrar(e,x,+b.dataset.o);});});
  controles();
})();
"""


def _variantes_recorte(caminho_base, dados, filtros):
    """Combinações EIXO x SECRETARIA do recorte para o seletor — pedido do
    usuário em 16/11/2026 (SECRETARIA no lugar de EXECUTOR a partir de
    18/11/2026, pra não multiplicar demais as combinações pré-renderizadas;
    por Executor continua dando pra filtrar pelo painel de filtros). Devolve
    (eixos, secretarias, combinações) com eixos = ["TODOS OS EIXOS", ...],
    secretarias = ["TODAS AS SECRETARIAS", ...] e combinações = [(i_eixo,
    i_secretaria, filtros)] só das que têm ação; o índice 0 é sempre "todos"."""
    # 23/11/2026: terceira dimensão OBJETO (pedido do usuário). Só entram as
    # combinações que existem nos dados (cada ação gera as 8 combinações de
    # "todos"/valor nas 3 dimensões) — devolve (eixos, secretarias, objetos,
    # [(i_eixo, i_secretaria, i_objeto, filtros)]).
    eixos = ["TODOS OS EIXOS"]
    secretarias = ["TODOS"]
    objetos = ["TODOS"]
    if filtros is None:
        return eixos, secretarias, objetos, [(0, 0, 0, None)]
    base = _ra_base(caminho_base)
    linhas = base.iloc[dados["ids"]]
    if "_f_secretaria" not in linhas.columns:
        linhas = linhas.assign(_f_secretaria="")
    if "_f_objeto" not in linhas.columns:
        linhas = linhas.assign(_f_objeto="")
    eixos += [e for e, c in zip(dados["eixos"], dados["total"]["celulas"]) if c]
    secretarias += sorted(set(linhas["_f_secretaria"]) - {""}, key=_ra_ordem)
    objetos += sorted(set(linhas["_f_objeto"]) - {""}, key=_ra_ordem)
    i_eixo = {e: i for i, e in enumerate(eixos)}
    i_sec = {x: i for i, x in enumerate(secretarias)}
    i_obj = {o: i for i, o in enumerate(objetos)}
    existentes = set()
    for e, x, o in set(zip(linhas["_eixo"], linhas["_f_secretaria"], linhas["_f_objeto"])):
        ie, ix, io = i_eixo.get(e, 0), i_sec.get(x, 0), i_obj.get(o, 0)
        for a in (0, ie):
            for b in (0, ix):
                for c in (0, io):
                    existentes.add((a, b, c))
    combos = []
    for ie, ix, io in sorted(existentes):
        f = dict(filtros)
        if ie:
            f["eixo"] = [eixos[ie]]
        if ix:
            f["secretaria"] = [secretarias[ix]]
        if io:
            f["objeto"] = [objetos[io]]
        combos.append((ie, ix, io, f))
    if len(eixos) < 3 and len(secretarias) < 3 and len(objetos) < 3:
        return eixos, secretarias, objetos, [(0, 0, 0, None)]
    return eixos, secretarias, objetos, combos


def _montar_recortes(caminho_base, dados, filtros, sufixo=None):
    """(html, seletor, p) — conteúdo do recorte inicial + as demais
    combinações compactadas (dentro de .ra-sel-raiz), as barras flutuantes
    EIXO x SECRETARIA (.sel-recorte, fora do conteúdo: ficam
    fixas no rodapé — ver JS_SELETOR_RECORTE) e p = peças do recorte
    inicial (CSS/JS/janela/mapa). `sufixo`: ids de cada recorte sufixados (página
    embutida na Apresentação CGAPE — ver _sufixar_ids_monitoramento)."""
    eixos, secretarias, objetos, combos = _variantes_recorte(caminho_base, dados, filtros)
    p, inicial, guardados, chaves = None, "", [], []
    # ações de todo o recorte (todas as combinações eixo × secretaria são
    # subconjuntos dele) pra janela de cards das células dos quadros e das
    # colunas da previsão de conclusão
    base_qd = _ra_base(caminho_base)
    if dados.get("entregue"):
        base_qd, _ = _ra_juntar_entregues(base_qd)
    pos_qd = {i: k for k, i in enumerate(base_qd.iloc[dados["ids"]].index)}
    for ie, ix, io, f in combos:
        dv = dados if (ie, ix, io) == (0, 0, 0) else resumo_acoes_dados(caminho_base, f)
        if dv["vazio"]:
            continue
        pv = _montar_blocos_monitoramento(caminho_base, dv)
        if p is None:
            p = pv
        json_oc, _, _ = pv["oc_html"].partition('<div id="ra-oc-fundo">')
        # Chave "30 MAIORES MUNICÍPIOS" desligada: só os dois quadros resumo
        # (sem mapa, gráfico e cartões dos 30 maiores). Ligada: os cards
        # (total sem a chave + total com a chave), o mapa, o gráfico e os
        # cartões por município entram ABAIXO dos quadros por eixo/objeto,
        # não antes — pedido do usuário em 17/11/2026.
        bloco_cards = f'{pv["aviso_cards_html"]}<div class="cards">{pv["cards_html"]}</div>'
        # Mapa + gráfico + cartões por município começam recolhidos: um
        # único título clicável (<details>/<summary>) expande a seção toda
        # de uma vez, em vez de abrir sempre tudo já expandido — pedido do
        # usuário em 17/11/2026.
        secoes_top30 = (
            '<details class="ra-top30-colapsavel">'
            '<summary>30 MAIORES MUNICÍPIOS (POPULAÇÃO)<span class="ra-top30-seta"></span></summary>'
            f'<div class="ra-top30-colapsavel-corpo">'
            # cards de valor total (estado x 30 maiores) DENTRO da seção:
            # só aparecem quando ela é aberta — pedido do usuário em 18/11/2026
            f'{bloco_cards}'
            f'{pv["secao_mapa"]}{pv["secao_top30_grafico"]}{pv["secao_cartoes"]}</div></details>{json_oc}'
            if dv.get("top30") else "")
        bloco_quadros = (
            f'<div class="ra-quadros" data-fe="{_esc(eixos[ie]) if ie else ""}" '
            f'data-fx="{_esc(secretarias[ix]) if ix else ""}" '
            f'data-fo="{_esc(objetos[io]) if io else ""}">'
            f'{pv["quadro_status_eixo_html"]}{pv["quadro_status_objeto_html"]}</div>')
        corpo_filtros = (
            f'<div class="filtros">{pv["filtros_html"]}'
            + (f'Gerado em {pv["agora"]:%d/%m/%Y às %Hh%M}.' if not sufixo else "") + '</div>')
        # valor + quantidade macro do recorte logo abaixo dos filtros, com ou
        # sem a chave dos 30 maiores (pedido do usuário em 19/11/2026; antes,
        # com a chave desligada, não havia card nenhum)
        bloco_total = f'<div class="cards">{pv["card_total_html"]}</div>' if pv.get("card_total_html") else ""
        # previsão de conclusão das obras em andamento, com a chave
        # Semestral, logo abaixo do total (pedido do usuário em 25/11/2026)
        conc_html = mapa_html = ""
        try:
            conc_html = _html_conclusao_andamento(
                _ra_conclusao_andamento(base_qd.iloc[dv["ids"]], com_ix=True), pos_qd)
        except Exception as exc:
            log.warning("[MONITORAMENTO] previsão de conclusão fora do HTML: %s", exc)
        # ao lado dela (16:9) / logo abaixo (celular), o mapa da distribuição
        # do investimento por município do recorte — o mesmo do dash (pedido
        # do usuário em 02/01/2027)
        try:
            mapa_html = _html_mapa_conclusao(
                _ra_mapa_municipios(base_qd.iloc[dv["ids"]]),
                eixos[ie] if ie else "", secretarias[ix] if ix else "", objetos[io] if io else "")
        except Exception as exc:
            log.warning("[MONITORAMENTO] mapa por município fora do HTML: %s", exc)
        if conc_html or mapa_html:
            bloco_total += f'<div class="ra-conc-duo">{conc_html}{mapa_html}</div>'
        if dv.get("top30"):
            corpo = f'{corpo_filtros}{bloco_total}{bloco_quadros}{secoes_top30}'
        else:
            corpo = f'{corpo_filtros}{bloco_total}{bloco_quadros}'
        if sufixo:
            corpo = _sufixar_ids_monitoramento(corpo, sufixo)
        if (ie, ix, io) == (0, 0, 0):
            inicial = corpo
        if len(combos) > 1:
            chave = f"{ie}|{ix}|{io}"
            chaves.append(chave)
            dado = base64.b64encode(gzip.compress(corpo.encode("utf-8"), 9)).decode("ascii")
            guardados.append(f'<script type="application/octet-stream" class="ra-v" data-k="{chave}">{dado}</script>')
    data_oc = "ra-oc-dados" + (f"--{sufixo}" if sufixo else "")
    seletor = ""
    if len(combos) > 1:
        b_eixo = "".join(
            f'<button type="button" class="sel-eixo-btn{" ativo" if i == 0 else ""}" data-e="{i}">'
            f'{_esc(e)}</button>' for i, e in enumerate(eixos))
        b_sec = "".join(
            f'<button type="button" class="sel-sec-btn{" ativo" if i == 0 else ""}" data-x="{i}">'
            f'{_esc("Todas as secretarias" if i == 0 else x)}</button>'
            for i, x in enumerate(secretarias))
        b_obj = "".join(
            f'<button type="button" class="sel-obj-btn{" ativo" if i == 0 else ""}" data-o="{i}">'
            f'{_esc("Todos os objetos" if i == 0 else o)}</button>'
            for i, o in enumerate(objetos))
        # Objeto (pedido do usuário em 23/11/2026): lista longa, então vem
        # num grupo recolhível com o objeto escolhido ao lado do título
        seletor = ('<div class="sel-recorte" role="group" aria-label="Eixo, secretaria e objeto">'
                   '<div class="sel-recorte-grupo"><div class="sel-recorte-titulo">Secretaria</div>'
                   f'<div class="sel-barra sel-barra-sec">{b_sec}</div></div>'
                   '<div class="sel-recorte-grupo"><div class="sel-recorte-titulo">Eixo</div>'
                   f'<div class="sel-barra sel-barra-eixo">{b_eixo}</div></div>'
                   + ('<details class="sel-obj-grupo"><summary class="sel-obj-titulo">Objeto'
                      '<span class="sel-obj-atual">Todos</span></summary>'
                      f'<div class="sel-barra sel-barra-obj">{b_obj}</div></details>'
                      if len(objetos) > 1 else "")
                   + '</div>')
        guardados.append('<script type="application/json" class="ra-v-lista">'
                         + json.dumps(chaves) + "</script>")
    json_qd = json.dumps(_dados_cards_acoes(base_qd.iloc[dados["ids"]]),
                         ensure_ascii=False, separators=(",", ":"))
    guardados.append('<script type="application/octet-stream" class="ra-qd-dados">'
                     + base64.b64encode(gzip.compress(json_qd.encode("utf-8"), 9)).decode("ascii")
                     + "</script>")
    # fichas cadastrais de todas as ações do recorte (RA_JS_FICHA) — pedido
    # do usuário em 22/11/2026
    json_fichas = json.dumps(_fichas_mon_tabela(base_qd.iloc[dados["ids"]]),
                             ensure_ascii=False, separators=(",", ":"))
    guardados.append('<script type="application/octet-stream" class="ra-fichas-dados">'
                     + base64.b64encode(gzip.compress(json_fichas.encode("utf-8"), 9)).decode("ascii")
                     + "</script>")
    html = (f'<div class="ra-sel-raiz">'
            f'<div class="ra-recorte" data-oc="{data_oc}">{inicial}</div>'
            f'{"".join(guardados)}</div>')
    return html, seletor, p


def gerar_html_resumo_acoes(caminho_base, dados, filtros=None):
    """Página única (abre sem internet) com cards, mapa e gráfico/avaliação
    dos 30 maiores municípios por população, cartões por município e os
    quadros Status × Eixo/Objeto do recorte atual. Com `filtros`, ganha no
    topo o seletor EIXO (botões) x SECRETARIA (lista)."""
    html_recortes, seletor, p = _montar_recortes(caminho_base, dados, filtros)
    fundo_oc = '<div id="ra-oc-fundo">' + p["oc_html"].partition('<div id="ra-oc-fundo">')[2]
    guarda_mapa = f'<div class="ra-mapa-guarda">{p["mapa_svg"]}</div>' if p.get("mapa_svg") else ""
    # Botão que liga/desliga o seletor EIXO x SECRETARIA/EXECUTOR acima — só
    # faz sentido se existir algo pra filtrar (`seletor` vazio = recorte sem
    # combinações) — pedido do usuário em 17/11/2026.
    btn_filtros = (
        '<button type="button" id="btn-filtros" class="btn-filtros" '
        'title="Mostrar/ocultar filtros" aria-expanded="false">'
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<polygon points="4 4 20 4 14 12 14 19 10 21 10 12 4 4"></polygon></svg></button>'
        if seletor else "")
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
{interface_mobile.JS_TELA_LARGA}<title>Ações em Monitoramento</title>
<style>
{p["css_bruto"]}{CSS_SELETOR_RECORTE}{chave_periodo.CSS}{CSS_CONC_HTML}{CSS_MON_AVULSO_CELULAR}{dica_objetos.CSS}{ficha_pdf.CSS}
</style></head><body>
<button type="button" class="btn-pdf" onclick="gerarPdf()" title="Imprime/salva em PDF o recorte selecionado, com o mapa, o gráfico, a avaliação e o detalhamento por status de cada município já abertos">Gerar PDF</button>
<header><div><h1>{p["titulo"]}</h1><p>COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS</p></div>
<div class="gov">GOVERNO DO ESTADO DA BAHIA<br>CASA CIVIL</div></header>
<main>
{html_recortes}
</main>
<footer>CGAPE · Casa Civil · Base Ações do Cronograma</footer>
{btn_filtros}
{seletor}
<div id="dica"></div>
{guarda_mapa}
{fundo_oc}
<script>
{p["js_bruto"]}{JS_SELETOR_RECORTE}
</script>
<script>{dica_objetos.JS}</script>
<script>{ficha_pdf.JS}</script>
<script>{iv.JS_TOPO_COMPACTO_PAGINA}</script>
</body></html>"""


def gerar_html_top30(caminho_base, dados):
    """Página dedicada "30 maiores municípios — necessidades" (pedido do
    usuário em 24/11/2026): no dash, a chave 30 MAIORES MUNICÍPIOS deixou de
    mexer no painel principal e passou a abrir esta página, com os cards
    (estado x 30 maiores), o mapa e o gráfico do Índice de Necessidade, a
    leitura da carteira e os cartões por município com a classificação —
    as mesmas peças da seção dos 30 maiores do HTML, num recorte só (sem as
    variantes Eixo x Secretaria x Objeto). `dados` já vem com top30."""
    pv = _montar_blocos_monitoramento(caminho_base, dados)
    json_oc, _, resto = pv["oc_html"].partition('<div id="ra-oc-fundo">')
    fundo_oc = '<div id="ra-oc-fundo">' + resto
    guarda = f'<div class="ra-mapa-guarda">{pv["mapa_svg"]}</div>' if pv.get("mapa_svg") else ""
    base_qd = _ra_base(caminho_base)
    if dados.get("entregue"):
        base_qd, _ = _ra_juntar_entregues(base_qd)
    json_fichas = json.dumps(_fichas_mon_tabela(base_qd.iloc[dados["ids"]]),
                             ensure_ascii=False, separators=(",", ":"))
    fichas = ('<script type="application/octet-stream" class="ra-fichas-dados">'
              + base64.b64encode(gzip.compress(json_fichas.encode("utf-8"), 9)).decode("ascii")
              + "</script>")
    corpo = (f'<div class="filtros">{pv["filtros_html"]}'
             f'Gerado em {pv["agora"]:%d/%m/%Y às %Hh%M}.</div>'
             f'<div class="cards">{pv["cards_html"]}</div>'
             f'{pv["secao_mapa"]}{pv["secao_top30_grafico"]}{pv["secao_cartoes"]}{json_oc}')
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>30 maiores municípios — necessidades</title>
<style>
{pv["css_bruto"]}
</style></head><body>
<header><div><h1>30 MAIORES MUNICÍPIOS — NECESSIDADES DE INVESTIMENTO</h1>
<p>AÇÕES EM MONITORAMENTO · ÍNDICE DE NECESSIDADE POR POPULAÇÃO</p></div>
<div class="gov">GOVERNO DO ESTADO DA BAHIA<br>CASA CIVIL</div></header>
<main>
<div class="ra-sel-raiz"><div class="ra-recorte" data-oc="ra-oc-dados">{corpo}</div>{fichas}</div>
</main>
<footer>CGAPE · Casa Civil · Base Ações do Cronograma</footer>
<div id="dica"></div>
{guarda}
{fundo_oc}
<script>
{pv["js_bruto"]}
</script>
<script>{iv.JS_TOPO_COMPACTO_PAGINA}</script>
</body></html>"""


def api_top30_html(filtros=None):
    """Página dos 30 maiores (gerar_html_top30) para o dash do Monitoramento,
    que a mostra numa camada própria por cima dele."""
    try:
        caminho_base = caminho_planilha()
        if not caminho_base:
            return {"ok": False, "mensagem": _sem_planilha()}
        f = dict(filtros or {})
        f["top30"] = True
        dados = resumo_acoes_dados(caminho_base, f)
        if dados["vazio"]:
            return {"ok": False, "mensagem": "Nenhuma ação dos 30 maiores municípios no recorte."}
        return {"ok": True, "html": gerar_html_top30(caminho_base, dados)}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao montar a página dos 30 maiores: {exc}"}


def montar_partes_html_monitoramento(caminho_base, dados, filtros=None):
    """Pedaços do HTML "Ações em Monitoramento", já isolados (CSS sob
    .mon-ra, ids sufixados, tooltip em #mon-dica) prontos para entrar como a
    página MON_ACOES da Apresentação CGAPE (ver gerar_pptx_pac.py) — pedido
    do usuário em 15/11/2026. Mesma estrutura da página autônoma
    (gerar_html_resumo_acoes), inclusive o seletor EIXO x
    SECRETARIA (pedido do usuário em 16/11/2026: os seletores de
    Gestão/Secretaria da apresentação, que são do PAC, somem nesta página).
    Base e filtros do Monitoramento são independentes dos do PAC; a página
    MON_ACOES é renderizada uma única vez, fora das variantes de
    gestão/secretaria do PAC."""
    html_recortes, seletor, p = _montar_recortes(caminho_base, dados,
                                                 {} if filtros is None else filtros, sufixo="monra")
    guarda = f'<div class="ra-mapa-guarda">{p["mapa_svg"]}</div>' if p.get("mapa_svg") else ""
    secoes = {"MON_ACOES": f'<div class="mon-ra">{html_recortes}{guarda}</div>'}

    # O tooltip (#dica) da página autônoma vira, no embutido, #mon-dica —
    # fora de qualquer .mon-ra, pra não sumir se o slide que o contém não
    # for o ativo — e window.gerarPdf vira window.monRaGerarPdf, sem botão
    # próprio: a apresentação já tem o seu, que imprime a página inteira.
    css_renomeado = (p["css_bruto"] + CSS_SELETOR_RECORTE + CSS_CONC_HTML).replace("#dica", "#mon-dica")
    css_isolado = _escopar_css(css_renomeado, ".mon-ra",
                               nao_escopar=("#mon-dica", "#ra-oc-fundo", "#ra-ficha-fundo", ".sel-recorte",
                                            ".sel-barra", ".sel-barra-eixo", ".sel-barra-sec",
                                            ".sel-barra-obj", ".sel-obj-grupo", ".sel-obj-titulo", ".sel-obj-atual",
                                            ".btn-filtros", "body.filtros-abertos"))
    js_isolado = (
        p["js_bruto"]
        .replace('getElementById("dica")', 'getElementById("mon-dica")')
        .replace("window.gerarPdf=", "window.monRaGerarPdf=")
        + JS_SELETOR_RECORTE
    )
    fundo_oc = '<div id="ra-oc-fundo">' + p["oc_html"].partition('<div id="ra-oc-fundo">')[2]
    return {
        "css": css_isolado,
        "secoes": secoes,
        "js": js_isolado,
        # barras EIXO x SECRETARIA: fora de qualquer slide (fixas no
        # rodapé), visíveis só na página do Monitoramento — ver
        # atualizarSeletoresMonitoramento() em gerar_pptx_pac.py
        "dica_html": '<div id="mon-dica"></div>' + seletor,
        # Janela de cards ao clicar num objeto (ver .ra-obj-clic): fica fora
        # de qualquer .mon-ra/slide; os dados de cada recorte vêm do
        # "ra-oc-dados--monra" do recorte visível (data-oc).
        "oc_html": fundo_oc,
        "recorte": p["recorte_txt"],
        # Data da planilha "Ações do Cronograma" pro cabeçalho da página
        # MON_ACOES (gerar_pptx_pac._slide_monitoramento troca por ela a data
        # do PAC) — a chave era lida lá mas nunca preenchida aqui, e a página
        # saía com a data/hora da planilha do PAC. Mesma fonte do cartão da
        # tela HOME (data_atualizacao_base) — corrigido a pedido do usuário em
        # 20/11/2026.
        "data_atualizacao_texto": _texto_data_apresentacao(data_atualizacao_base()),
        # Rodapé da mesma página: planilha e mês do MONITORAMENTO, não os do PAC.
        "fonte_texto": os.path.splitext(RA_PLANILHA)[0],
        "posicao_texto": (f"{data_atualizacao_base():%m/%Y}" if data_atualizacao_base() else ""),
    }


def _texto_data_apresentacao(data):
    # Mesmo formato de gerar_pptx_pac.texto_base_atualizada().
    if data is None:
        return ""
    return f"Base atualizada em: {data:%d/%m/%Y} às {data:%Hh%M}"


# ---- API (chamada pelo painel) ----------------------------------------------
def _sem_planilha():
    return f"Planilha '{RA_PLANILHA}' não encontrada na pasta do programa."


def texto_dados(filtros=None):
    """O JSON do dash do MONITORAMENTO para estes filtros, calculado uma vez
    por recorte, planilha e dia (ver cache_respostas.py)."""
    recorte = dict(filtros or {})
    if recorte.get("_codigos") is not None:   # a ordem dos códigos não muda nada
        recorte["_codigos"] = sorted(map(str, recorte["_codigos"]))
    caminho = caminho_planilha()
    versao = (caminho, os.path.getmtime(caminho) if caminho else None,
              pd.Timestamp.today().date(), relogio.agora_bahia().date())
    return cache_respostas.CACHE.texto("mon", versao, recorte, lambda: _calcular_dados(filtros))


def api_dados(filtros=None):
    return json.loads(texto_dados(filtros))


def _calcular_dados(filtros=None):
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        return {"ok": True, "dados": resumo_acoes_dados(caminho, filtros)}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao ler '{RA_PLANILHA}': {exc}"}


def api_base():
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        return {"ok": True, **resumo_acoes_tabela(caminho)}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao ler '{RA_PLANILHA}': {exc}"}


def api_qualidade_secretaria():
    """Botão QUALIDADE SECRETARIA (18/11/2026; refeito em 19/12/2026, quando a
    Secretaria passou a vir só da coluna da base): quantas ações estão com a
    Secretaria vazia na base da CONDER, agrupadas por quem informa
    (Responsável Informação) e Eixo — o que ainda falta a CONDER preencher."""
    try:
        caminho = caminho_planilha()
        if not caminho:
            return {"ok": False, "mensagem": _sem_planilha()}
        base = _ra_base(caminho)
        hier = _modulo_hierarquia_secretaria()
        vazias = base[base["Secretaria"] == hier.NAO_INFORMADA]
        col_resp = "Responsável Informação"
        chaves = [c for c in (col_resp, RA_COL_EIXO) if c in vazias.columns]
        grupos = []
        if chaves and len(vazias):
            agrupado = (vazias.groupby(chaves, dropna=False).size()
                        .reset_index(name="qtd").sort_values("qtd", ascending=False))
            grupos = [{"responsavel": "" if col_resp not in r or pd.isna(r[col_resp]) else str(r[col_resp]),
                       "eixo": "" if pd.isna(r[RA_COL_EIXO]) else str(r[RA_COL_EIXO]),
                       "qtd": int(r["qtd"])} for _, r in agrupado.iterrows()]
        return {"ok": True, "total": int(len(vazias)), "de": int(len(base)), "grupos": grupos,
                "tem_coluna": bool(base.attrs.get("tem_coluna_secretaria"))}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao apurar a qualidade da Secretaria: {exc}"}


def api_atualizar_conder():
    """Botão "ATUALIZAR DA CONDER" (pedido do usuário em 17/11/2026): baixa
    a planilha do serviço público da CONDER (importar_cronograma.py, mesmo
    conteúdo do botão "Exportar para planilha" do site) e grava por cima da
    da pasta do programa — só troca se o conteúdo mudou."""
    global _ra_cache
    try:
        import importar_cronograma as ic
        caminho = pac.caminho_recurso(RA_PLANILHA) if pac else RA_PLANILHA
        r = ic.atualizar_se_mudou(caminho)
    except PermissionError:
        return {"ok": False, "mensagem": f"Não consegui gravar '{RA_PLANILHA}': ela está aberta "
                                         "em outro programa (Excel?). Feche e tente de novo."}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Não consegui baixar do serviço da CONDER: {exc}"}
    _ra_cache = None
    # o MONITORAMENTO (relatorio_monitoramento.py) guarda a base lida uma vez
    rm = sys.modules.get("relatorio_monitoramento")
    if rm is not None and hasattr(rm, "_BASE"):
        with rm._TRAVA_BASE:
            rm._BASE = None
    qtd = f"{r['acoes']:,}".replace(",", ".")
    return {"ok": True, "mudou": r["mudou"],
            "mensagem": (f"Base atualizada pelo serviço da CONDER: {qtd} ações."
                         if r["mudou"] else
                         f"A base já estava igual à da CONDER ({qtd} ações).")}


def _caminho_livre(caminho):
    """Arquivo aberto (PowerPoint/Excel): grava com outro nome."""
    if os.path.exists(caminho):
        try:
            with open(caminho, "ab"):
                pass
        except OSError:
            raiz, ext = os.path.splitext(caminho)
            caminho = f"{raiz}_{relogio.agora_bahia():%Hh%Mmin}{ext}"
    return caminho


def _abrir(caminho):
    try:
        if os.name == "nt":
            os.startfile(caminho)  # noqa
    except Exception:
        pass


def api_pptx(filtros=None):
    """Grava o slide em Downloads e o abre."""
    try:
        caminho_base = caminho_planilha()
        if not caminho_base:
            return {"mensagem": _sem_planilha()}
        dados = resumo_acoes_dados(caminho_base, filtros)
        if dados["vazio"]:
            return {"mensagem": "Nenhuma ação com os filtros escolhidos: "
                                "apresentação não gerada.", "dados": dados}
        sufixo = "_Filtrado" if dados["filtrado"] else ""
        nome = ("Acoes_em_Monitoramento_"
                f"{relogio.agora_bahia():%d-%m-%Y}{sufixo}.pptx")
        caminho = _caminho_livre(os.path.join(pasta_downloads(), nome))
        gerar_pptx_resumo_acoes(dados, caminho)
        _abrir(caminho)
        return {"mensagem": "Apresentação salva em Downloads: "
                            + os.path.basename(caminho), "dados": dados}
    except Exception as exc:
        return {"mensagem": f"Erro ao gerar a apresentação: {exc}"}


def api_xlsx(filtros=None):
    """Grava em Downloads a planilha das ações filtradas e a abre."""
    try:
        caminho_base = caminho_planilha()
        if not caminho_base:
            return {"mensagem": _sem_planilha()}
        dados = resumo_acoes_dados(caminho_base, filtros)
        if dados["vazio"]:
            return {"mensagem": "Nenhuma ação com os filtros escolhidos: "
                                "planilha não gerada."}
        sufixo = "_Filtrado" if dados["filtrado"] else ""
        nome = (f"Acoes_em_Monitoramento_{relogio.agora_bahia():%d-%m-%Y_%Hh%Mmin}"
                f"{sufixo}.xlsx")
        caminho = _caminho_livre(os.path.join(pasta_downloads(), nome))
        gerar_xlsx_resumo_acoes(caminho_base, dados, caminho)
        _abrir(caminho)
        return {"mensagem": "Planilha salva em Downloads: "
                            + os.path.basename(caminho)}
    except Exception as exc:
        return {"mensagem": f"Erro ao gerar a planilha: {exc}"}


def api_html(filtros=None, devolver_conteudo=False):
    """Página HTML (mapa + quadro) do recorte. Desktop: grava em Downloads e
    abre no navegador padrão. Web (devolver_conteudo): devolve o HTML para o
    navegador abrir numa aba."""
    try:
        caminho_base = caminho_planilha()
        if not caminho_base:
            return {"ok": False, "mensagem": _sem_planilha()}
        dados = resumo_acoes_dados(caminho_base, filtros)
        if dados["vazio"]:
            return {"ok": False, "mensagem": "Nenhuma ação com os filtros "
                                             "escolhidos: HTML não gerado."}
        html = gerar_html_resumo_acoes(caminho_base, dados, filtros or {})
        if devolver_conteudo:
            return {"ok": True, "html": html,
                    "mensagem": "HTML aberto em uma nova aba."}
        sufixo = "_Filtrado" if dados["filtrado"] else ""
        nome = ("Acoes_em_Monitoramento_"
                f"{relogio.agora_bahia():%d-%m-%Y_%Hh%Mmin%Ss}{sufixo}.html")  # segundos: 2 no mesmo minuto não se sobrescrevem
        caminho = _caminho_livre(os.path.join(pasta_downloads(), nome))
        with open(caminho, "w", encoding="utf-8") as f:
            f.write(html)
        _abrir(caminho)
        return {"ok": True, "mensagem": "HTML salvo em Downloads: "
                                        + os.path.basename(caminho)}
    except Exception as exc:
        return {"ok": False, "mensagem": f"Erro ao gerar o HTML: {exc}"}


# ---- HTML / CSS / JS da janela (injetado no painel antes do </body>) --------
HTML_JANELA = r"""
<div id="ra-overlay" aria-hidden="true">
  <div id="ra-janela" role="dialog" aria-label="Ações em monitoramento">
    <div class="ra-cabecalho">
      <h2>AÇÕES EM MONITORAMENTO
        <small>base Ações do Cronograma<span id="raAtualizado"></span></small></h2>
      <div class="ra-botoes">
        <!-- Chave PAC | MONITORAMENTO (troca a base ativa — ver trocarBase()
             em "CGAPE - BALANÇO PAC.py"): PAC e MONITORAMENTO viram painéis
             irmãos, esta janela passa a SER o dash do MONITORAMENTO (não
             mais um overlay por cima do dash do PAC) — pedido do usuário em
             20/11/2026. Configurada via window.configurarSeletorSecao
             (definida lá, chamada aqui embaixo porque este HTML só existe
             depois daquele <script>). -->
        <div class="seletor-secao troca-base" data-tela="dash" role="tablist" title="Seção ativa (PAC, MONITORAMENTO ou PRAZOS) — o relatório gerado traz PAC e MONITORAMENTO. Atalho: Alt+1 / Alt+2 / Alt+3.">
          <!-- Início (casa) dentro da chave, à esquerda (casa | PAC |
               MONITORAMENTO), no lugar do "← Início" solto — pedido do
               usuário em 20/11/2026. -->
          <button type="button" class="btn-casa" id="raInicio" title="Início (voltar à tela inicial)" aria-label="Início — voltar à tela inicial"><svg viewBox="0 0 24 24" width="17" height="17" fill="currentColor" aria-hidden="true"><path d="M10 20v-6h4v6h5v-8h3L12 3 2 12h3v8z"></path></svg></button>
          <button type="button" data-secao="PAC" role="tab" aria-selected="false" tabindex="-1">PAC<span class="contagem-base"></span></button>
          <button type="button" class="ativo" data-secao="MON" role="tab" aria-selected="true" tabindex="0">MONITORAMENTO<span class="contagem-base"></span></button>
          <!-- Terceira seção: CONTROLE DE PRAZOS (controle_prazos.py) — 25/11/2026 -->
          <button type="button" data-secao="PRZ" role="tab" aria-selected="false" tabindex="-1">PRAZOS<span class="contagem-base"></span></button>
        </div>
        <!-- Busca geral logo à direita da chave casa | PAC | MONITORAMENTO,
             igual nos três cabeçalhos (dash do PAC, este e painel de
             filtros) — pedido do usuário em 21/11/2026. -->
        <div class="ra-busca-geral">
          <input type="search" id="raBuscaGeral" autocomplete="off"
            placeholder="Buscar em todas as colunas (código, ação, município, executor, objeto…)"
            title="Mostra só as ações que têm TODAS as palavras digitadas em qualquer coluna da planilha Ações do Cronograma">
          <button type="button" id="raBuscaGeralLimpar" title="Limpar a busca">×</button>
        </div>
        <!-- GERENCIAL, como no dash do PAC: seleciona os status de
             relatorio_monitoramento.STATUS_GERENCIAL — pedido do usuário em
             15/12/2026. -->
        <button type="button" class="btn-inicio" id="raGerencial" title="Seleciona os status: concluídas, inauguradas, em andamento, ordem de serviço e em licitação/contratação">GERENCIAL</button>
        <!-- "PAINEL DE FILTROS" saiu daqui: virou o botão flutuante
             #fab-filtros (ícone de funil, canto inferior direito), comum aos
             dashes do PAC e do MONITORAMENTO e definido em "CGAPE - BALANÇO
             PAC.py" — pedido do usuário em 20/11/2026. -->
        <button type="button" class="btn-inicio" id="ra-gerar-relatorio" data-botao-gerar title="Gerar relatório gerencial (PDF) ou Apresentação CGAPE (HTML/PPTX) com os filtros selecionados (o mesmo relatório do PAC, que já traz as duas bases)">GERAR RELATÓRIO</button>
        <!-- LIMPAR FILTROS em ícone, à direita do GERAR RELATÓRIO (classe
             ra-botao-icone) — pedido do usuário em 15/12/2026. -->
        <button type="button" class="ra-botao-icone" id="raLimparBase" title="Limpar filtros (MONITORAMENTO) — Shift+clique limpa PAC e MONITORAMENTO" aria-label="Limpar filtros (MONITORAMENTO)"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12.5 3H3a1 1 0 0 0-.74 1.67l7.22 7.99A2 2 0 0 1 10 14v6a1 1 0 0 0 .55.9l2 1A1 1 0 0 0 14 21v-7a2 2 0 0 1 .52-1.34l.43-.47"></path><path d="M16.5 3.5l5 5M21.5 3.5l-5 5"></path></svg></button>
        <!-- Tema claro/escuro, mesma posição do dash do PAC (depois do
             GERAR RELATÓRIO, antes do menu de grade) — pedido do usuário em
             21/11/2026. Ligado a window.alternarTema (definida em "CGAPE -
             BALANÇO PAC.py") lá embaixo no script. -->
        <button type="button" class="botao-tema ra-botao-tema" id="raTema" title="Tema escuro" aria-label="Ativar tema escuro" aria-pressed="false"><span class="icone-lua" aria-hidden="true"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path></svg></span><span class="icone-sol" aria-hidden="true"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4.5"></circle><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41"></path></svg></span></button>
        <div class="ra-menu" id="raMenu">
          <button type="button" class="ra-menu-btn" id="raMenuBtn" aria-haspopup="true" aria-expanded="false" title="Mais opções: atualizar da CONDER, qualidade da Secretaria e gerar apresentação"><svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><rect x="1.5" y="1.5" width="5.5" height="5.5" rx="1.2"/><rect x="9" y="1.5" width="5.5" height="5.5" rx="1.2"/><rect x="1.5" y="9" width="5.5" height="5.5" rx="1.2"/><rect x="9" y="9" width="5.5" height="5.5" rx="1.2"/></svg></button>
          <div class="ra-menu-lista" id="raMenuLista" role="menu">
            <button type="button" id="raConder" title="Baixa agora a planilha Ações do Cronograma do serviço da CONDER (o mesmo conteúdo do botão Exportar para planilha do site app.conder.ba.gov.br/cronogramaacoes)">ATUALIZAR DA CONDER</button>
            <button type="button" id="raQualidadeSecretaria" title="Quantas ações estão com a Secretaria vazia na base da CONDER, por responsável pela informação e eixo">QUALIDADE SECRETARIA</button>
            <!-- link externo (01/12/2026): abre no navegador padrão -->
            <button type="button" id="raLicitacoesSit" data-link="http://sit.infraestrutura.ba.gov.br/sisedi/licitacoes_andamento.asp" title="Abre no navegador: licitações em andamento (SIT / SISEDI)">LICITAÇÕES SIT</button>
            <button type="button" id="raGerar" title="Lê de novo a planilha Ações do Cronograma e gera o slide em Downloads">GERAR APRESENTAÇÃO</button>
          </div>
        </div>
        <!-- GERAR HTML e INCLUIR NA APRESENTAÇÃO removidos do cabeçalho —
             pedido do usuário em 21/11/2026 (a Apresentação CGAPE em HTML,
             com as páginas do Monitoramento, sai pelo GERAR RELATÓRIO). -->
      </div>
    </div>
    <div class="dash-filtros-rapidos-linha ra-filtros-rapidos-linha" id="raFiltrosRapidosLinha" hidden>
      <div id="ra-filtros-rapidos" class="dash-filtros-rapidos" role="group" aria-label="Filtro rápido por Secretaria">
        <div id="ra-secretaria-filtro" class="dash-secretaria-filtro"></div>
        <div id="ra-separador-executor" class="dash-separador-executor"></div>
        <div id="ra-executor-filtro" class="dash-secretaria-filtro"></div>
        <div id="ra-separador-objeto" class="dash-separador-executor"></div>
        <div id="ra-objeto-filtro" class="dash-secretaria-filtro"></div>
      </div>
    </div>
    <!-- Botão FILTROS (e sua janela suspensa de filtros) removido: o dash
         do MONITORAMENTO usa só os filtros do PAINEL DE FILTROS (#grade-mon)
         — pedido do usuário em 20/11/2026. -->
    <div class="ra-area">
    <div class="ra-corpo">
      <div class="ra-msg" id="raMsg"></div>
      <div id="raQuadro"></div>
      <div id="raTabela"></div>
    </div>
    </div>
  </div>
</div>
<style>
  /* z-index 70 (era 200): este overlay virou o dash irmão do PAC
     (#preview-overlay, também 70), nunca mais um modal por cima dele — o
     painel de filtros (#app, z-index 85) precisa poder cobrir os dois —
     pedido do usuário em 20/11/2026. */
  #ra-overlay { display:none; position:fixed; inset:0; z-index:70;
    background:var(--cor-fundo); color:var(--cor-texto-primario);
    font-family:var(--fonte); }
  #ra-overlay.aberto { display:flex; }
  #ra-janela { display:flex; flex-direction:column; width:100%; height:100%; }
  /* Borda teal -> --cor-acento-secundario (identidade_visual.TEAL): cor de
     destaque discreta da base MONITORAMENTO (TAREFA B), já que este
     cabeçalho só existe pra ela — pedido do usuário em 20/11/2026. */
  .ra-cabecalho { display:flex; justify-content:space-between; align-items:center;
    gap:12px; padding:10px 18px; border-bottom:1px solid var(--cor-card-elevado);
    background:var(--cor-card); }
  .ra-filtros-rapidos-linha { padding-right:0; border-bottom:2px solid var(--cor-acento-secundario); }
  .ra-filtros-rapidos-linha[hidden] { display:none; }
  #ra-filtros-rapidos .dash-secretaria-pill:hover { background:var(--cor-acento-secundario-hover); color:#fff; }
  #ra-filtros-rapidos .dash-secretaria-pill.ativo { background:var(--cor-acento-secundario); color:#fff; }
  #ra-filtros-rapidos .dash-separador-executor { background:var(--cor-acento-secundario); }
  .ra-cabecalho h2 { margin:0; font-size:16px; letter-spacing:.5px; }
  .ra-cabecalho h2 small { font-weight:400; font-size:12px; margin-left:8px;
    color:var(--cor-texto-terciario); letter-spacing:0; }
  .ra-botoes { display:flex; gap:8px; align-items:center; flex:1 1 auto; justify-content:flex-end; }
  .ra-cabecalho h2 { white-space:nowrap; flex-shrink:0; }
  /* Título sempre sozinho na 1ª linha e a chave casa | PAC | MONITORAMENTO
     sempre colada à esquerda na 2ª (antes, em tela larga, a fileira de
     botões subia pro lado do título e a chave mudava de lugar) — mesma
     posição no dash do PAC (#preview-modal .modal-titulo) — pedido do
     usuário em 20/11/2026. */
  .ra-cabecalho h2 { flex-basis:100%; }
  /* Desde 21/11/2026 (sem GERAR HTML / INCLUIR NA APRESENTAÇÃO) os botões
     seguem logo depois da chave, com o mesmo espaço (16px) e a mesma ordem
     do dash do PAC: busca, GERENCIAL, GERAR RELATÓRIO, limpar (ícone),
     sol/lua, grade. */
  .ra-botoes { justify-content:flex-start; }
  .ra-botoes .seletor-secao.troca-base { margin-right:8px; }
  .ra-cabecalho { flex-wrap:wrap; }
  .ra-botoes > button { white-space:nowrap; flex-shrink:0; }
  .ra-botoes button, .ra-mais { background:transparent;
    border:1px solid var(--cor-texto-terciario); color:var(--cor-texto-primario);
    border-radius:6px; padding:6px 14px; font-size:12px; cursor:pointer;
    font-family:inherit; }
  .ra-botoes button:hover, .ra-mais:hover {
    border-color:var(--cor-acento-teal); color:var(--cor-acento-teal-texto); }
  /* A chave PAC | MONITORAMENTO (.seletor-secao.troca-base, definida em
     "CGAPE - BALANÇO PAC.py") precisa continuar com a cara de pílula de lá
     mesmo dentro de ".ra-botoes button" acima — essa regra vem depois no
     documento (este <style> é injetado no fim do body) e ganharia o empate
     de especificidade — pedido do usuário em 20/11/2026. */
  /* Chave nunca encolhe (o rótulo "MONITORAMENTO" saía cortado com a
     janela estreita; quem cede espaço é a busca geral) — pedido do
     usuário em 20/11/2026. */
  .ra-botoes .seletor-secao.troca-base { flex-shrink:0; }
  .ra-botoes .seletor-secao.troca-base button {
    background:transparent; border:none; border-radius:0; padding:6px 16px;
    color:var(--cor-texto-primario); font-size:12px; font-weight:700;
    letter-spacing:0.04em;
  }
  .ra-botoes .seletor-secao.troca-base button:hover { border-color:transparent; color:var(--cor-texto-primario); }
  .ra-botoes .seletor-secao.troca-base button.ativo { background:var(--cor-acento-secundario); color:#fff; }
  .ra-botoes .seletor-secao.troca-base .contagem-base { font-weight:400; opacity:0.85; }
  /* Casa (Início) dentro da chave — mesma cara da regra .seletor-secao
     .btn-casa do painel, reforçada contra ".ra-botoes button" acima —
     pedido do usuário em 20/11/2026. */
  .ra-botoes .seletor-secao.troca-base .btn-casa {
    padding:0 11px; color:var(--cor-texto-secundario);
    border-right:1px solid var(--cor-card-elevado);
  }
  .ra-botoes .seletor-secao.troca-base .btn-casa:hover {
    color:var(--cor-texto-primario); background:var(--cor-card-elevado);
    border-color:var(--cor-card-elevado);
  }
  /* Texto branco — var(--cor-acento-teal) virou um azul escuro saturado na
     identidade única do projeto; #10251F (quase preto) não tinha mais
     contraste nenhum em cima dele (fazia sentido só com o teal claro
     antigo) — corrigido a pedido do usuário em 14/11/2026. */
  #raXlsx { background:var(--cor-acento-teal); color:#fff;
    border-color:var(--cor-acento-teal); font-weight:700; }
  #raXlsx:hover { background:var(--cor-acento-teal-hover);
    color:#fff; }
  /* Menu (ícone de grade) com ATUALIZAR DA CONDER, QUALIDADE SECRETARIA e
     GERAR APRESENTAÇÃO — pedido do usuário em 18/11/2026. */
  .ra-menu { position:relative; display:inline-flex; }
  .ra-botoes .ra-menu-btn { padding:5px 9px; display:inline-flex; align-items:center; }
  /* Botão sol/lua: mesmo tamanho do botão do menu de grade ao lado. */
  .ra-botoes .ra-botao-tema, .ra-botoes .ra-botao-icone { padding:5px 9px; display:inline-flex; align-items:center; }
  .ra-menu-btn svg { fill:currentColor; }
  .ra-menu.aberto .ra-menu-btn { border-color:var(--cor-acento-teal); color:var(--cor-acento-teal-texto); }
  .ra-menu-lista { display:none; position:absolute; top:calc(100% + 6px); right:0;
    z-index:20; min-width:220px; flex-direction:column; gap:2px; padding:6px;
    background:var(--cor-card); border:1px solid var(--cor-texto-terciario);
    border-radius:8px; box-shadow:0 8px 24px rgba(0,0,0,.25); }
  .ra-menu.aberto .ra-menu-lista { display:flex; }
  .ra-botoes .ra-menu-lista button { border:none; text-align:left; width:100%;
    padding:8px 12px; border-radius:5px; white-space:nowrap; }
  .ra-botoes .ra-menu-lista button:hover:not(:disabled) {
    background:var(--cor-fundo); color:var(--cor-acento-teal-texto); }
  #raGerar:disabled, #raXlsx:disabled, #raConder:disabled { opacity:.6; cursor:default; }
  /* Botões do cabeçalho com a MESMA reação dos do dash do PAC (.btn e
     .botao-icone-topo em "CGAPE - BALANÇO PAC.py"): planos, sem borda; com
     o mouse em cima, fundo na cor de destaque e texto branco; ícones em
     quadrado de 32px — só que na cor do MONITORAMENTO
     (--cor-acento-secundario) — pedido do usuário em 21/11/2026. Vem depois
     das regras ".ra-botoes button" acima, que valem pro resto. */
  .ra-botoes > button, .ra-botoes .ra-menu-btn {
    background:transparent; border:none; color:var(--cor-texto-primario);
    border-radius:var(--raio-md); padding:8px 14px; height:32px; box-sizing:border-box;
    font-size:12px; font-weight:500;
    transition:background var(--transicao-rapida), color var(--transicao-rapida), transform var(--transicao-rapida); }
  .ra-botoes > button:hover:not(:disabled) {
    background:var(--cor-acento-secundario-hover); color:#fff; }
  .ra-botoes > button:active:not(:disabled), .ra-botoes .ra-menu-btn:active { transform:scale(0.97); }
  .ra-botoes > button:disabled { opacity:.6; cursor:default; }
  .ra-botoes .ra-botao-tema, .ra-botoes .ra-botao-icone, .ra-botoes .ra-menu-btn {
    width:32px; padding:0; justify-content:center; border-radius:var(--raio-sm); }
  .ra-botoes > .ra-botao-tema:hover:not(:disabled), .ra-botoes > .ra-botao-icone:hover:not(:disabled),
  .ra-botoes .ra-menu-btn:hover,
  .ra-botoes .ra-menu.aberto .ra-menu-btn { background:var(--cor-acento-secundario); color:#fff; }
  @media (min-width:769px) and (max-width:1500px) {
    .ra-botoes > button:not(.ra-botao-tema):not(.ra-botao-icone) { padding-left:10px; padding-right:10px; }
  }
  .ra-area { flex:1; min-height:0; position:relative; display:flex; flex-direction:column; }
  /* Topo 62px: espaço do botão flutuante do painel de filtros (#fab-filtros,
     44px, canto superior esquerdo, definido em "CGAPE - BALANÇO PAC.py")
     — pedido do usuário em 20/11/2026. */
  .ra-corpo { flex:1; overflow:auto; padding:62px 18px 40px; }
  .ra-msg { font-size:13px; color:var(--cor-texto-secundario); min-height:18px;
    margin-bottom:10px; }
  .ra-cards { display:grid; gap:12px; margin-bottom:14px; }
  .ra-aviso-cards { display:inline-block; margin-bottom:8px; padding:5px 10px; border-radius:6px;
    font-size:12px; font-weight:600; color:#F2B632; background:rgba(242,182,50,.12);
    border:1px solid rgba(242,182,50,.5); }
  .ra-destaques { display:flex; flex-wrap:wrap; gap:18px 64px; margin-bottom:18px; }
  /* entrada e camada da página dos 30 maiores (24/11/2026) */
  .ra-top30-entrada { display:flex; align-items:center; gap:18px; width:100%; margin:0 0 16px; padding:14px 18px;
    background:var(--cor-card); color:var(--cor-texto-primario); border:1px solid var(--cor-acento-teal);
    border-left:5px solid var(--cor-acento-teal); border-radius:8px; cursor:pointer; text-align:left; font:inherit; }
  .ra-top30-entrada:hover, .ra-top30-entrada:focus-visible { background:var(--cor-card-elevado); outline:none; }
  .ra-top30-entrada span { flex:1; min-width:0; }
  .ra-top30-entrada b { display:block; font-size:14px; letter-spacing:.4px; }
  .ra-top30-entrada small { display:block; margin-top:3px; font-size:12px; color:var(--cor-texto-secundario); }
  .ra-top30-entrada i { font-style:normal; font-weight:800; font-size:13px; white-space:nowrap;
    color:var(--cor-acento-mint-texto); }
  #raTop30Pag { display:none; position:fixed; inset:0; z-index:300; background:var(--cor-fundo);
    flex-direction:column; }
  #raTop30Pag.aberta { display:flex; }
  .ra-top30-barra { display:flex; align-items:center; gap:16px; padding:10px 16px;
    background:var(--cor-card); border-bottom:1px solid var(--cor-card-elevado); }
  .ra-top30-barra b { font-size:13.5px; letter-spacing:.4px; color:var(--cor-texto-primario); }
  .ra-top30-msg { flex:1; font-size:12.5px; color:var(--cor-texto-secundario); }
  .ra-top30-barra button { font:inherit; font-size:12.5px; font-weight:700; cursor:pointer; border-radius:6px;
    padding:7px 14px; border:1px solid var(--cor-card-elevado); background:var(--cor-card-elevado);
    color:var(--cor-texto-primario); }
  .ra-top30-barra button:hover { border-color:var(--cor-acento-teal); }
  .ra-top30-quadro { flex:1; width:100%; border:0; background:#fff; }
  .ra-destaque { display:flex; flex-wrap:wrap; align-items:flex-start; gap:12px 40px; }
  .ra-destaque-rot { display:block; font-size:15px; font-weight:800; letter-spacing:.3px;
    text-transform:uppercase; color:var(--cor-texto-secundario); }
  .ra-destaque-valor { display:block; font-size:60px; font-weight:900; line-height:1.05;
    color:var(--cor-texto-primario); margin:2px 0 4px; white-space:nowrap; }
  .ra-destaque-qtd { padding-left:40px; border-left:2px solid var(--cor-card-elevado); }
  .ra-destaque-qtd .ra-destaque-valor { font-size:40px; color:var(--cor-acento-mint-texto); }
  .ra-destaque small { display:block; font-size:14px; color:var(--cor-texto-secundario); }
  .ra-card { background:var(--cor-card); border-radius:8px; padding:12px 16px;
    border-left:5px solid var(--ra-cor, var(--cor-acento-teal));
    box-shadow:var(--sombra-card); }
  .ra-card span { display:block; font-size:12px; color:var(--cor-texto-secundario); }
  .ra-card span + b + span { font-size:15px; font-weight:600; }
  .ra-card b { display:block; font-size:28px; color:var(--cor-acento-mint-texto);
    margin:4px 0; white-space:nowrap; }
  .ra-rolagem { overflow-x:auto; }
  .ra-tab { width:100%; border-collapse:collapse; font-size:calc(12px*var(--qe,1));
    background:var(--cor-card); }
  .ra-tab th, .ra-tab td { border:1px solid var(--cor-card-elevado);
    padding:calc(9px*var(--qe,1)) 6px; text-align:center; }
  .ra-tab th { color:var(--cor-texto-primario); }
  .ra-tab th:first-child, .ra-tab td:first-child { text-align:left; min-width:130px; }
  .ra-tab tfoot td, .ra-tab .tot { background:var(--cor-card-elevado); }
  .ra-tab b { display:block; font-size:calc(13px*var(--qe,1)); white-space:nowrap; }
  .ra-tab small { font-size:calc(11px*var(--qe,1)); }
  .ra-tab small { color:var(--cor-texto-secundario); }
  .ra-nota { font-size:12px; font-style:italic; color:var(--cor-texto-secundario);
    margin-top:10px; }
  /* Gráficos Orçamento × Investimento + mapa (pedido do usuário em 19/11/2026) */
  #ra-overlay { --ra-cor-orc:#A9B4C2; --ra-cor-inv:#0B5CAD; }
  html[data-tema="escuro"] #ra-overlay { --ra-cor-orc:#6B788B; --ra-cor-inv:#4E9BE0; }
  .ra-graf { display:grid; grid-template-columns:repeat(2, minmax(0, 1fr)); gap:14px; margin-bottom:6px; }
  .ra-graf-card { background:var(--cor-card); border-radius:8px; padding:14px 16px;
    box-shadow:var(--sombra-card); min-width:0; }
  /* mapa à direita, na altura dos 3 cards da esquerda (total, eixo, status) */
  /* mapa só ao lado do card "Total do recorte" (antes ocupava a altura de
     três cards) — pedido do usuário em 24/11/2026 */
  .ra-graf-mapa { grid-column:2; grid-row:1; display:flex; flex-direction:column; }
  .ra-graf-largo { grid-column:1 / -1; }
  .ra-graf-cab { display:flex; justify-content:space-between; align-items:center; gap:10px;
    flex-wrap:wrap; margin-bottom:12px; }
  .ra-graf-cab h4 { margin:0; font-size:12.5px; font-weight:800; letter-spacing:.5px;
    text-transform:uppercase; color:var(--cor-texto-primario); }
  .ra-graf-cab h4 small { font-weight:400; text-transform:none; letter-spacing:0;
    color:var(--cor-texto-terciario); }
  .ra-graf-leg { display:inline-flex; align-items:center; gap:6px; font-size:12px;
    color:var(--cor-texto-secundario); margin-left:12px; }
  .ra-graf-leg i, #raGrafDica li i { display:inline-block; width:10px; height:10px; border-radius:2px; }
  #ra-overlay i.orc { background:var(--ra-cor-orc); }
  #ra-overlay i.inv { background:var(--ra-cor-inv); }
  .ra-graf-herois { display:grid; grid-template-columns:1fr 1fr; gap:14px; }
  .ra-graf-herois span { display:block; font-size:12px; font-weight:700; text-transform:uppercase;
    letter-spacing:.4px; color:var(--cor-texto-secundario); }
  .ra-graf-herois b { display:block; font-size:30px; font-weight:900; line-height:1.15;
    color:var(--cor-texto-primario); white-space:nowrap; }
  .ra-graf-herois b.inv { color:var(--cor-acento-mint-texto); }
  .ra-graf-herois small { font-size:12px; color:var(--cor-texto-terciario); }
  .ra-graf-comp { display:flex; flex-direction:column; gap:4px; margin:14px 0 8px; }
  .ra-graf-razao { font-size:12.5px; color:var(--cor-texto-secundario); }
  .ra-graf-razao b { color:var(--cor-texto-primario); }
  .ra-gbar-lista { display:flex; flex-direction:column; gap:10px; }
  .ra-graf-legs { display:inline-flex; flex-wrap:wrap; gap:4px 0; }
  /* barra empilhada: segmentos lado a lado com 2px de respiro entre eles */
  .ra-gbar-linha i + i { margin-left:-4px; }   /* gap 6px - 4px = 2px */
  .ra-gbar-linha i.inv:not(:last-of-type) { border-radius:0; }
  .ra-graf-comp .ra-gbar-linha i { height:16px; }
  .ra-gbar-linha em small { font-weight:400; color:var(--cor-texto-terciario); }
  .ra-graf-valor-total span { display:block; font-size:12px; font-weight:700; text-transform:uppercase;
    letter-spacing:.4px; color:var(--cor-texto-secundario); }
  .ra-graf-valor-total b { display:block; font-size:34px; font-weight:900; line-height:1.15;
    color:var(--cor-texto-primario); }
  .ra-graf-herois span i { display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:6px; }
  .ra-graf-herois b small { font-size:13px; font-weight:600; color:var(--cor-texto-terciario); }
  .ra-gbar { display:grid; grid-template-columns:minmax(140px, 26%) 1fr; gap:10px; align-items:center;
    padding:2px 4px; border-radius:6px; cursor:default; }
  .ra-gbar:hover { background:var(--cor-card-elevado); }
  .ra-gbar-rot { min-width:0; }
  .ra-gbar-rot span { display:block; font-size:12.5px; font-weight:600; color:var(--cor-texto-primario);
    white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .ra-gbar-rot small { display:block; font-size:11px; color:var(--cor-texto-terciario);
    white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .ra-gbar-trilhos { display:flex; flex-direction:column; gap:3px; min-width:0; }
  .ra-gbar-linha { display:flex; align-items:center; gap:6px; min-width:0; }
  .ra-gbar-linha i { display:block; height:9px; border-radius:0 4px 4px 0; flex:none; }
  .ra-graf-comp .ra-gbar-linha i { height:12px; }
  .ra-gbar-linha em { font-style:normal; font-size:11.5px; font-weight:600; white-space:nowrap;
    color:var(--cor-texto-secundario); }
  .ra-mapa-slot { flex:1; display:flex; align-items:center; justify-content:center; min-height:200px; }
  .ra-mapa-svg { width:100%; height:auto; max-height:330px; display:block; }
  /* Previsão de conclusão das obras em andamento (24/11/2026) */
  .ra-conc { margin-top:16px; padding-top:12px; border-top:1px solid var(--cor-card-elevado); }
  .ra-conc-tit { font-size:12px; font-weight:800; letter-spacing:.4px; color:var(--cor-texto-secundario); margin-bottom:8px; }
  .ra-conc-tit small { font-weight:400; letter-spacing:0; color:var(--cor-texto-terciario); margin-left:6px; }
  .ra-conc-graf { display:flex; align-items:stretch; gap:6px; }
  .ra-conc-col { flex:1; min-width:0; display:flex; flex-direction:column; border-radius:6px; padding:2px 0; }
  .ra-conc-clic { cursor:pointer; }
  .ra-conc-clic:hover, .ra-conc-clic:focus-visible { background:var(--cor-card-elevado); outline:none; }
  .ra-conc-area { height:150px; display:flex; flex-direction:column; justify-content:flex-end; align-items:center; }
  .ra-conc-area i { display:block; width:62%; max-width:38px; border-radius:4px 4px 0 0; background:var(--ra-cor-inv); }
  .ra-conc-venc .ra-conc-area i { background:#D9822B; }
  .ra-conc-sem .ra-conc-area i { background:var(--ra-cor-orc); }
  .ra-conc-n { font-size:12px; font-weight:800; color:var(--cor-texto-primario); margin-bottom:3px; }
  .ra-conc-rot { text-align:center; font-size:11.5px; font-weight:700; color:var(--cor-texto-primario);
    border-top:1px solid var(--cor-card-elevado); padding-top:4px; white-space:nowrap; }
  .ra-conc-rot small { display:block; font-size:10.5px; font-weight:400; color:var(--cor-texto-terciario); }
  .ra-conc-venc .ra-conc-rot { color:#D9822B; }
  /* chave 3M | 6M à direita do título e coluna "Após jun/AAAA e sem data"
     em vermelho, como o último semestre do PAC (25/11/2026) */
  .ra-conc-tit { display:flex; align-items:center; justify-content:space-between; gap:12px; }
  .ra-conc-chave { flex-shrink:0; letter-spacing:0; }
  /* na cor do MONITORAMENTO (a chave do PAC usa o azul do PAC) */
  /* letra ativa na cor do card: branca no tema claro, escura no escuro (onde o acento é claro) */
  .ra-conc .ra-conc-chave .chave-3m6m { --c3-cor:var(--cor-acento-secundario); --c3-ativo:var(--cor-card); }
  .ra-conc-apos .ra-conc-area i { background:#D64545; }
  /* Linha do tempo eixo > executor (24/11/2026) */
  .ra-lt-linha { display:grid; grid-template-columns:minmax(190px, 24%) 1fr; gap:12px; align-items:center;
    padding:2px 4px; border-radius:6px; }
  .ra-lt-linha.ra-lt-dado:hover { background:var(--cor-card-elevado); }
  .ra-lt-rot { min-width:0; }
  .ra-lt-rot span { display:block; font-size:12.5px; font-weight:600; color:var(--cor-texto-primario);
    white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .ra-lt-rot small { display:block; font-size:11px; color:var(--cor-texto-terciario); white-space:nowrap; }
  .ra-lt-eixo .ra-lt-rot span { font-weight:800; }
  .ra-lt-eixo .ra-lt-rot span::before { content:"▸"; display:inline-block; width:14px; color:var(--cor-texto-terciario);
    transition:transform .15s; }
  .ra-lt-grupo.aberto .ra-lt-eixo .ra-lt-rot span::before { transform:rotate(90deg); }
  .ra-lt-eixo, .ra-lt-exec { cursor:pointer; }
  .ra-lt-execs { display:none; }
  .ra-lt-grupo.aberto .ra-lt-execs { display:block; }
  .ra-lt-execs .ra-lt-rot { padding-left:18px; }
  .ra-lt-execs .ra-lt-rot span { font-size:12px; font-weight:500; }
  .ra-lt-trilho { position:relative; height:24px; }
  .ra-lt-eixo-x .ra-lt-trilho { height:32px; }
  .ra-lt-ano { position:absolute; top:0; bottom:0; border-left:1px solid var(--cor-card-elevado); }
  .ra-lt-eixo-x .ra-lt-ano { border:none; top:auto; bottom:0; font-size:11px; font-weight:700;
    color:var(--cor-texto-terciario); transform:translateX(-50%); }
  .ra-lt-hoje { position:absolute; top:0; bottom:0; border-left:1.5px dashed var(--cor-acento-mint-texto); }
  .ra-lt-eixo-x .ra-lt-hoje { border:none; font-size:10.5px; font-weight:800; color:var(--cor-acento-mint-texto);
    transform:translateX(-50%); letter-spacing:.4px; top:0; bottom:auto; }
  .ra-lt-barra { position:absolute; top:50%; height:2px; margin-top:-1px; border-radius:1px;
    background:var(--cor-texto-terciario); opacity:.55; }
  .ra-lt-ponto { position:absolute; top:50%; width:8px; height:8px; border-radius:50%;
    transform:translate(-50%, -50%); background:var(--cor-texto-secundario); box-shadow:0 0 0 2px var(--cor-card); }
  .ra-lt-ponto.fim { width:12px; height:12px; background:var(--cor-acento-teal); }
  .ra-lt-data { position:absolute; top:50%; transform:translate(10px, -50%); font-size:11.5px; font-weight:700;
    white-space:nowrap; color:var(--cor-texto-primario); }
  .ra-lt-data.esq { transform:translate(calc(-100% - 10px), -50%); }
  .ra-lt-sem { font-size:11.5px; font-style:italic; color:var(--cor-texto-terciario); line-height:24px; }
  .ra-graf-leg i.ra-lt-leg-ponto, .ra-graf-leg i.ra-lt-leg-fim { border-radius:50%; }
  .ra-graf-leg i.ra-lt-leg-hoje { width:0; border-radius:0; }
  .ra-lt-leg-ponto { display:inline-block; width:8px; height:8px; border-radius:50%; background:var(--cor-texto-secundario); }
  .ra-lt-leg-fim { display:inline-block; width:11px; height:11px; border-radius:50%; background:var(--cor-acento-teal); }
  .ra-lt-leg-hoje { display:inline-block; width:0; height:12px; border-left:1.5px dashed var(--cor-acento-mint-texto); }
  .ra-mapa-svg path:hover { stroke:var(--cor-texto-primario) !important; stroke-width:1.2 !important; }
  .ra-mapa-escala { display:flex; flex-wrap:wrap; gap:6px 14px; margin-top:10px; font-size:12px;
    color:var(--cor-texto-secundario); }
  .ra-mapa-escala i { display:inline-block; width:14px; height:10px; border-radius:2px; margin-right:5px;
    vertical-align:-1px; border:1px solid rgba(0,0,0,.08); }
  .ra-mapa-nota { margin-top:6px; font-size:11.5px; font-style:italic; color:var(--cor-texto-terciario); }
  .ra-graf-vazio { font-size:12.5px; color:var(--cor-texto-terciario); padding:10px 0; }
  #raGrafDica { display:none; position:fixed; z-index:400; pointer-events:none; max-width:300px;
    background:var(--cor-card-elevado); color:var(--cor-texto-primario); border:1px solid var(--cor-acento-teal);
    border-radius:8px; padding:9px 11px; font-size:12px; box-shadow:0 8px 24px rgba(0,0,0,.3); }
  #raGrafDica ul { list-style:none; margin:6px 0 0; padding:0; }
  #raGrafDica li { display:flex; justify-content:space-between; gap:14px; padding:1px 0; }
  #raGrafDica li span { display:inline-flex; align-items:center; gap:6px; color:var(--cor-texto-secundario); }
  #raGrafDica > div { color:var(--cor-texto-terciario); }
  /* clique nos quadros/gráficos/mapa abre os cards das ações (19/11/2026) */
  #ra-overlay .ra-cel-clic { cursor:pointer; }
  #ra-overlay .ra-tab td.ra-cel-clic:hover, #ra-overlay .ra-tab td.ra-cel-clic:focus {
    background:var(--cor-card-elevado); outline:1px solid var(--cor-acento-teal); outline-offset:-1px; }
  #ra-overlay .ra-gbar.ra-cel-clic:focus { outline:1px solid var(--cor-acento-teal); }
  .ra-mapa-svg path { cursor:pointer; }
  #raOcFundo { display:none; position:fixed; inset:0; z-index:350; background:rgba(5,10,20,.6);
    align-items:center; justify-content:center; padding:24px; }
  #raOcFundo.aberta { display:flex; }
  /* janela mais larga e 4 colunas em telas 16:9 (pedido do usuário, 30/12/2026) */
  .ra-oc-janela { background:var(--cor-fundo); color:var(--cor-texto-primario); border-radius:12px;
    width:min(1640px, 100%); max-height:100%; display:flex; flex-direction:column;
    box-shadow:0 18px 50px rgba(0,0,0,.45); border:1px solid var(--cor-card-elevado); }
  .ra-oc-cab { display:flex; justify-content:space-between; align-items:flex-start; gap:12px;
    padding:16px 20px; border-bottom:2px solid var(--cor-acento-teal); }
  .ra-oc-titulo { font-size:18px; font-weight:800; }
  .ra-oc-sub { font-size:13px; color:var(--cor-texto-secundario); margin-top:2px; }
  .ra-oc-fechar { background:transparent; border:none; color:var(--cor-texto-secundario); font-size:28px;
    line-height:1; cursor:pointer; padding:0 4px; }
  .ra-oc-fechar:hover { color:var(--cor-texto-primario); }
  .ra-oc-corpo { overflow:auto; padding:16px 20px 20px; display:grid;
    grid-template-columns:repeat(auto-fill, minmax(320px, 1fr)); gap:14px; align-content:start; }
  @media (min-width:1280px) { .ra-oc-corpo { grid-template-columns:repeat(4, minmax(0, 1fr)); } }
  .ra-oc-card { background:var(--cor-card); border-radius:10px; padding:14px 16px; box-shadow:var(--sombra-card);
    display:flex; flex-direction:column; gap:10px; border-left:4px solid var(--ra-cor-inv); }
  /* clicável: abre a Ficha Cadastral (pedido de 22/11/2026) */
  .ra-oc-card[data-fi] { cursor:pointer; transition:box-shadow .15s, transform .15s; }
  .ra-oc-card[data-fi]:hover, .ra-oc-card[data-fi]:focus { box-shadow:0 4px 14px rgba(0,0,0,.28);
    transform:translateY(-1px); outline:none; }
  .ra-oc-topo-card { display:flex; justify-content:space-between; gap:10px; align-items:flex-start; }
  .ra-oc-id { min-width:0; }
  .ra-oc-objeto { font-size:14.5px; font-weight:800; line-height:1.25; }
  .ra-oc-mun { font-size:13px; font-weight:600; color:var(--cor-acento-mint-texto); margin-top:3px; }
  .ra-oc-ex { font-size:12px; color:var(--cor-texto-secundario); margin-top:2px; }
  .ra-oc-chips { display:flex; flex-wrap:wrap; gap:5px; margin-top:6px; }
  .ra-oc-chips span { font-size:10.5px; font-weight:700; text-transform:uppercase; letter-spacing:.3px;
    background:var(--cor-card-elevado); color:var(--cor-texto-secundario); border-radius:9px; padding:2px 8px; }
  .ra-oc-gauge { flex:none; color:var(--cor-texto-primario); }
  .ra-oc-gauge-trilho { stroke:var(--cor-card-elevado); }
  .ra-oc-sem-gauge { flex:none; width:76px; text-align:center; font-size:10.5px; line-height:1.2;
    color:var(--cor-texto-terciario); }
  .ra-oc-desc { font-size:12.5px; color:var(--cor-texto-secundario); line-height:1.35;
    display:-webkit-box; -webkit-line-clamp:3; -webkit-box-orient:vertical; overflow:hidden; }
  .ra-oc-rodape { display:flex; justify-content:space-between; gap:10px; margin-top:auto;
    border-top:1px solid var(--cor-card-elevado); padding-top:8px; }
  .ra-oc-rot { font-size:11px; font-weight:700; text-transform:uppercase; color:var(--cor-texto-terciario); }
  .ra-oc-val { font-size:14px; font-weight:700; }
  .ra-oc-inv { font-size:17px; font-weight:900; color:var(--cor-acento-mint-texto); text-align:right; }
  .ra-oc-rodape > div:last-child .ra-oc-rot { text-align:right; }
  .ra-oc-vazio { font-size:13px; color:var(--cor-texto-terciario); padding:14px 0; }
  @media (max-width:980px) { .ra-graf { grid-template-columns:1fr; } .ra-graf-mapa { grid-column:auto; grid-row:auto; } }
  .ra-quadro-titulo { margin:22px 0 8px; font-size:13px; font-weight:700;
    letter-spacing:.5px; color:var(--cor-texto-primario); }
  .ra-quadro-titulo small { font-weight:400; font-size:12px; letter-spacing:0;
    color:var(--cor-texto-terciario); }
  .ra-tab-obj th.ra-grupo { background:var(--cor-card-elevado);
    color:var(--cor-acento-mint-texto); font-size:12px; letter-spacing:.3px; }
  .ra-tab-obj th.ra-obj { font-weight:600; font-size:calc(11.5px*var(--qe,1)); min-width:92px;
    color:var(--cor-texto-secundario); }
  .ra-tab-obj .ra-ini-grupo { border-left:2px solid var(--cor-acento-teal); }
  .ra-tab-obj td:first-child, .ra-tab-obj th:first-child { position:sticky; left:0;
    z-index:1; background:var(--cor-card); }
  .ra-tab-obj tfoot td:first-child { background:var(--cor-card-elevado); }
  .ra-tab-obj thead tr + tr th:first-child { position:static; text-align:center;
    min-width:92px; background:transparent; }
  .ra-vazio { padding:40px 0; text-align:center; font-size:14px;
    color:var(--cor-texto-secundario); }
  #raTabela { margin-top:18px; }
  #raTabela:not(:empty) { min-height:calc(70vh + 90px); }
  .ra-tabela-topo { display:flex; align-items:center; gap:12px; margin-bottom:8px;
    font-size:12px; color:var(--cor-texto-secundario); }
  .ra-tabela-topo b { color:var(--cor-texto-primario); letter-spacing:.5px; }
  .ra-tabela-topo span { flex:1; }
  #raXlsx { border-radius:6px; padding:6px 12px; font-size:12px; cursor:pointer;
    border:none; font-family:inherit; }
  .ra-tabela-wrap { overflow:auto; max-height:70vh; border-radius:8px;
    border:1px solid var(--cor-card-elevado); }
  .ra-acoes { width:100%; border-collapse:collapse; font-size:12px;
    background:var(--cor-card); }
  .ra-acoes th { position:sticky; top:0; background:var(--cor-card-elevado);
    padding:7px 8px; text-align:left; cursor:pointer; white-space:nowrap; z-index:1; }
  .ra-acoes td { padding:5px 8px; border-top:1px solid var(--cor-card-elevado);
    white-space:nowrap; }
  .ra-acoes td:nth-child(3) { white-space:normal; min-width:260px; }
  .ra-acoes .dir { text-align:right; }
  .ra-acoes .ra-acao-ficha { cursor:pointer; }
  .ra-acoes .ra-acao-ficha:hover, .ra-acoes .ra-acao-ficha:focus { color:var(--cor-acento-teal-texto); text-decoration:underline; outline:none; }
  .ra-acoes .centro { text-align:center; }
  .ra-acoes th.ra-col-filtro { color:var(--cor-acento-teal-texto);
    box-shadow:inset 0 -2px 0 var(--cor-acento-teal); }
  .ra-mais { display:block; margin:10px auto 0; }
  /* Buscas digitadas (pedido do usuário em 17/11/2026) */
  /* Busca geral no cabeçalho, ao lado de "← Início" — fica sempre visível
     (pedido do usuário em 18/11/2026). */
  .ra-busca-geral { position:relative; flex:1 1 320px; max-width:620px; min-width:180px; }
  /* botões alinhados à direita, com espaço depois da busca (25/11/2026) */
  .ra-botoes .ra-busca-geral { margin-right:auto; }
  #raBuscaGeral { width:100%; box-sizing:border-box; background:var(--cor-card);
    color:var(--cor-texto-primario); border:1px solid var(--cor-card-elevado);
    border-radius:8px; padding:7px 36px 7px 38px; font-size:13px; font-family:inherit;
    box-shadow:var(--sombra-card); outline:none;
    background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='16' height='16' viewBox='0 0 24 24' fill='none' stroke='%23889' stroke-width='2.4' stroke-linecap='round'%3E%3Ccircle cx='11' cy='11' r='7'/%3E%3Cpath d='M20 20l-4-4'/%3E%3C/svg%3E");
    background-repeat:no-repeat; background-position:12px center; }
  #raBuscaGeral::-webkit-search-cancel-button { display:none; }
  #raBuscaGeral:focus, .ra-busca-geral.ativo #raBuscaGeral { border-color:var(--cor-acento-teal); }
  #raBuscaGeralLimpar { position:absolute; right:8px; top:50%; transform:translateY(-50%);
    background:none; border:none; color:var(--cor-texto-secundario); font-size:18px;
    line-height:1; cursor:pointer; padding:2px 6px; display:none; border-radius:0; }
  .ra-busca-geral.ativo #raBuscaGeralLimpar { display:block; }
  .ra-acoes th .ra-col-busca { display:block; width:100%; min-width:70px; box-sizing:border-box;
    margin-top:5px; background:var(--cor-fundo); color:var(--cor-texto-primario);
    border:1px solid var(--cor-texto-terciario); border-radius:5px; padding:3px 6px;
    font-size:11.5px; font-weight:400; font-family:inherit; cursor:text; outline:none; }
  .ra-acoes th .ra-col-busca:focus, .ra-acoes th .ra-col-busca.ativo {
    border-color:var(--cor-acento-teal); }
  .ra-acoes td.ra-sem-linhas { text-align:center; padding:18px; white-space:normal;
    color:var(--cor-texto-secundario); }
</style>
<script>
(function () {
  function esc(t) {
    return String(t == null ? "" : t).replace(/[&<>"']/g, function (c) {
      return {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c];
    });
  }
  // Status sem o prefixo numérico ("03 - Em obras" -> "Em obras") SÓ na
  // escrita — o valor completo segue sendo usado pra ordenar e filtrar
  // (pedido do usuário em 17/11/2026).
  function semNum(t) { return String(t == null ? "" : t).replace(/^\d+\s*-\s*/, ""); }
  function norm(t) {
    return String(t || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
  }
  async function api(nome) {
    var args = Array.prototype.slice.call(arguments, 1);
    if (window.pywebview && window.pywebview.api && window.pywebview.api[nome]) {
      return await window.pywebview.api[nome].apply(null, args);
    }
    var r = await fetch("/api/" + nome, {method: "POST",
      headers: {"Content-Type": "application/json"}, body: JSON.stringify(args)});
    return await r.json();
  }

  // Chave de localStorage pros filtros deste overlay sobreviverem a uma
  // troca de tela (HOME/PAC/MONITORAMENTO recarrega a página inteira, ver
  // _carregar_tela em "CGAPE - BALANÇO PAC.py") — pedido do usuário em
  // 15/11/2026: o botão "VER APRESENTAÇÃO (HTML)" do painel do PAC precisa
  // enxergar o último filtro escolhido aqui, mesmo se a pessoa tiver saído
  // desta tela antes de clicar nele.
  var MON_RA_CHAVE_STORAGE = "monRaFiltros";
  var raFiltros = {};
  var raTop30 = false;   // chave 30 MAIORES do painel (ver abrirResumoAcoes)
  // Prazo contratual, DATAS E PRAZOS e "30 MAIORES MUNICÍPIOS" saíram deste
  // popup e foram pro painel de filtros compartilhado (#grade-mon, ver
  // relatorio_monitoramento.CAMPOS_DATA) — pedido do usuário em 20/11/2026.
  // O recorte de lá chega aqui pelo "_codigos" e o "30 maiores" pela opção
  // top30 de window.abrirResumoAcoes (que ainda liga as seções próprias dos
  // 30 maiores desta janela). Sobras dessas chaves salvas numa sessão
  // antiga filtrariam sem nenhum controle na tela pra desfazer — por isso
  // saem ao carregar e nunca são salvas.
  // Depois, o próprio botão FILTROS saiu (pedido do usuário em 20/11/2026:
  // "vamos usar apenas os filtros do painel de filtros") — então NENHUMA
  // chave de filtro desse popup (eixo, status, município...) pode
  // sobreviver; daqui só ficam a busca geral ("busca") e as buscas das
  // colunas da tabela ("bcol"), que continuam na tela. "entregue" (STATUS
  // ENTREGUE) e "top30" chegam do painel a cada abertura, via
  // abrirResumoAcoes(opcoes).
  var RA_CHAVES_DA_TELA = { busca: 1, bcol: 1 };
  function raTirarMovidos(obj) {
    Object.keys(obj).forEach(function (c) {
      if (!RA_CHAVES_DA_TELA[c]) delete obj[c];
    });
    return obj;
  }
  try {
    var raFiltrosSalvos = window.localStorage && localStorage.getItem(MON_RA_CHAVE_STORAGE);
    if (raFiltrosSalvos) raFiltros = raTirarMovidos(JSON.parse(raFiltrosSalvos) || {});
  } catch (e) { /* localStorage indisponível (ex.: aba anônima) — segue com base completa */ }
  function raSalvarFiltros() {
    // "_codigos" (ver window.abrirResumoAcoes) é o recorte da grade
    // #grade-mon do painel no momento em que o overlay foi aberto por ele —
    // não é uma escolha do usuário dentro do overlay, então não entra na
    // persistência entre sessões (senão ficaria "grudado" mesmo depois de
    // fechar e reabrir o overlay sem vir do painel) — pedido do usuário em
    // 20/11/2026.
    try {
      if (!window.localStorage) return;
      var paraSalvar = raTirarMovidos(Object.assign({}, raFiltros));
      delete paraSalvar._codigos;
      localStorage.setItem(MON_RA_CHAVE_STORAGE, JSON.stringify(paraSalvar));
    } catch (e) { /* ignora — não é crítico, só perde a persistência entre telas */ }
  }
  // Exposto pro script do painel (montar_html_painel), que injeta este
  // overlay na mesma página — usado pelo botão "VER APRESENTAÇÃO (HTML)" /
  // "INCLUIR NA APRESENTAÇÃO" pra levar o filtro do Monitoramento junto do
  // filtro do PAC, sem cruzar as duas bases — pedido do usuário em
  // 15/11/2026.
  window.monRaFiltrosAtuais = function () { return raFiltros; };
  var raPedido = 0;
  var overlay = document.getElementById("ra-overlay");

  // alvo {st, ei, ob}: célula clicável que abre os cards das ações dela
  // (pedido do usuário em 19/11/2026, mesmo recurso do HTML)
  function raCelula(c, classe, alvo) {
    var clic = c && alvo;
    var cls = [classe || "", clic ? "ra-cel-clic" : ""].join(" ").trim();
    var cl = cls ? ' class="' + cls + '"' : "";
    var dados = clic ? ' tabindex="0" title="Ver as ações" data-st="' + esc(alvo.st || "") + '" data-ei="' +
      esc(alvo.ei || "") + '" data-ob="' + esc(alvo.ob || "") + '"' : "";
    return c ? "<td" + cl + dados + "><b>" + esc(c.txt) + "</b><small>" + esc(c.qtd) + "</small></td>"
             : "<td" + cl + ">–</td>";
  }
  function raStatusAlvo(s) { return s === "TOTAL" ? "" : s; }
  // O popup de filtros próprio deste dash (botão FILTROS: blocos de
  // seleção, datas, mandatos, LIMPAR) foi removido — o MONITORAMENTO usa só
  // o PAINEL DE FILTROS compartilhado (#grade-mon), que chega aqui como
  // _codigos/top30/entregue em window.abrirResumoAcoes — pedido do usuário
  // em 20/11/2026. Código morto do popup apagado na refatoração do mesmo dia.

  // ---- tabela das ações do recorte ----------------------------------------
  var raBase = null, raBaseVersao = null, raBasePedido = null;
  var raIds = [];
  var raTab = {col: null, dir: 1, limite: 200};
  var RA_PASSO = 200;
  var raBRL = new Intl.NumberFormat("pt-BR", {minimumFractionDigits: 2, maximumFractionDigits: 2});
  // Buscas digitadas (pedido do usuário em 17/11/2026): geral (todas as
  // colunas da base, raFiltros.busca) e por coluna da tabela (raFiltros.bcol
  // = {rótulo: texto}). O filtro em si é feito no Python (resumo_acoes_dados),
  // então cards, quadros, tabela, Excel e HTML seguem o mesmo recorte.
  var raBuscaTimer = null;
  function raConsultarDepois() {
    clearTimeout(raBuscaTimer);
    raBuscaTimer = setTimeout(raConsultar, 350);
  }
  function raTemBuscaColuna() {
    return !!(raFiltros.bcol && Object.keys(raFiltros.bcol).length);
  }
  function raDefinirBuscaColuna(rot, texto) {
    var b = raFiltros.bcol || {};
    if (texto.trim()) b[rot] = texto; else delete b[rot];
    if (Object.keys(b).length) raFiltros.bcol = b; else delete raFiltros.bcol;
    raConsultarDepois();
  }
  (function () {
    var caixa = document.getElementById("raBuscaGeral");
    var limpar = document.getElementById("raBuscaGeralLimpar");
    if (!caixa) return;
    function aplicar(texto) {
      if (texto.trim()) raFiltros.busca = texto; else delete raFiltros.busca;
      caixa.parentNode.classList.toggle("ativo", !!texto.trim());
      // contador "MONITORAMENTO (N)" e selinho do botão de filtros
      if (window.agendarContadoresBase) window.agendarContadoresBase();
    }
    caixa.oninput = function () { aplicar(caixa.value); raConsultarDepois(); };
    caixa.onkeydown = function (e) {
      if (e.key === "Enter") { clearTimeout(raBuscaTimer); raConsultar(); }
      if (e.key === "Escape" && caixa.value) { e.stopPropagation(); caixa.value = ""; aplicar(""); raConsultar(); }
    };
    limpar.onclick = function () { caixa.value = ""; aplicar(""); raConsultar(); caixa.focus(); };
    // O campo de busca do topo do painel de filtros (base MONITORAMENTO)
    // mexe nesta mesma busca — ver ligarBuscaPainelFiltros em "CGAPE -
    // BALANÇO PAC.py" — pedido do usuário em 21/11/2026. Só guarda o
    // texto: o dash é refeito quando volta a aparecer (abrirResumoAcoes).
    window.raBuscaGeralAtual = function () { return raFiltros.busca || ""; };
    window.raDefinirBuscaGeral = function (texto) {
      texto = String(texto || "");
      caixa.value = texto;
      aplicar(texto);
    };
    // Busca geral do dash em cards (busca_dash.py, 27/12/2026): digitar no
    // campo abre os cards (os eventos não chegam aos ouvintes acima); o
    // botão FILTRAR O DASH de lá aplica a busca por aqui, e os cards usam os
    // demais filtros deste dash.
    window.raAplicarBuscaGeral = function (texto) {
      window.raDefinirBuscaGeral(texto);
      clearTimeout(raBuscaTimer);
      if (document.getElementById("ra-overlay").classList.contains("aberto")) raConsultar();
    };
    window.raFiltrosSemBusca = function () {
      var f = JSON.parse(JSON.stringify(raFiltros || {}));
      delete f.busca;
      return f;
    };
  })();
  function raSincronizarBuscaGeral() {
    var caixa = document.getElementById("raBuscaGeral");
    if (!caixa) return;
    if (document.activeElement !== caixa) caixa.value = raFiltros.busca || "";
    caixa.parentNode.classList.toggle("ativo", !!(raFiltros.busca || "").trim());
  }

  function raTabelaAtualizar(d) {
    var alvo = document.getElementById("raTabela");
    raIds = d.vazio ? [] : d.ids;
    raTab.limite = RA_PASSO;
    // com busca por coluna, a tabela fica mesmo vazia (senão some o campo
    // onde se digitou)
    if (!raIds.length && !raTemBuscaColuna()) { alvo.innerHTML = ""; return; }
    if (raBase && raBaseVersao === d.versao) { raTabelaDesenhar(); return; }
    alvo.innerHTML = '<div class="ra-msg">Carregando a lista de ações…</div>';
    if (raBasePedido === d.versao) return;
    raBasePedido = d.versao;
    api("resumo_acoes_base").then(function (b) {
      raBasePedido = null;
      if (!b.ok) { alvo.innerHTML = '<div class="ra-msg">' + esc(b.mensagem) + "</div>"; return; }
      raBase = b; raBaseVersao = b.versao;
      raTabelaDesenhar();
    }).catch(function (e) {
      raBasePedido = null;
      alvo.innerHTML = '<div class="ra-msg">Erro ao carregar as ações: ' + esc(String(e)) + "</div>";
    });
  }
  function raTabCelula(c, v, id) {
    // campos extras da CONDER (04/12/2026): links clicáveis, valor sem
    // asterisco e observações cortadas (texto inteiro na dica)
    if (c.tipo === "link") {
      var u = String(v || "").trim(), href = /^https?:\/\//i.test(u) ? u : (/^www\./i.test(u) ? "https://" + u : "");
      if (!u) return '<td class="centro">–</td>';
      if (!href) return "<td>" + esc(u) + "</td>";
      return '<td class="centro"><a class="ra-link" href="' + esc(href) + '" target="_blank" rel="noopener" title="' +
        esc(href) + '">Abrir ↗</a></td>';
    }
    if (c.tipo === "moeda") {
      return '<td class="dir">' + (v === null || v === "" || v === undefined ? "–" : raBRL.format(v)) + "</td>";
    }
    if (c.tipo === "longo") {
      var t = String(v || "");
      if (!t) return "<td>–</td>";
      return '<td class="ra-longo" title="' + esc(t) + '">' + esc(t.length > 140 ? t.slice(0, 137) + "…" : t) + "</td>";
    }
    if (c.tipo === "pct") {
      return '<td class="dir">' + (v === null || v === "" || v === undefined ? "–" :
        Number(v).toLocaleString("pt-BR", {maximumFractionDigits: 2}) + "%") + "</td>";
    }
    if (c.tipo === "valor") {
      return '<td class="dir">' + raBRL.format(v || 0) + (raBase.orc[id] ? "*" : "") + "</td>";
    }
    if (c.tipo === "data") {
      var p = v ? v.split("-") : null;
      return '<td class="centro">' + (p ? p[2] + "/" + p[1] + "/" + p[0] : "–") + "</td>";
    }
    if (c.filtro === "status") v = semNum(v);
    // clicar na Ação abre a Ficha Cadastral (pedido do usuário em 04/12/2026);
    // id = linha da ação na base, o mesmo "fi" dos cards
    if (c.rotulo === "Ação" && v) {
      return '<td><span class="ra-acao-ficha" data-fi="' + id + '" role="button" tabindex="0" ' +
        'title="Clique para ver a ficha cadastral da ação">' + esc(v) + "</span></td>";
    }
    return "<td>" + (v ? esc(v) : "–") + "</td>";
  }
  function raTabelaDesenhar() {
    var alvo = document.getElementById("raTabela");
    if (!raBase || (!raIds.length && !raTemBuscaColuna())) { alvo.innerHTML = ""; return; }
    // campo de busca da coluna em uso: volta com o foco e o cursor no lugar
    var focado = document.activeElement, focoRot = null, focoIni = 0, focoFim = 0;
    if (focado && focado.classList && focado.classList.contains("ra-col-busca") && alvo.contains(focado)) {
      focoRot = focado.dataset.rot; focoIni = focado.selectionStart; focoFim = focado.selectionEnd;
    }
    // posição de rolagem lateral da tabela: redesenhar não volta pro começo
    var wrapAntes = alvo.querySelector(".ra-tabela-wrap");
    var esqAntes = wrapAntes ? wrapAntes.scrollLeft : 0;
    var bcol = raFiltros.bcol || {};
    var cols = raBase.colunas, L = raBase.linhas;
    var ids = raIds.slice();
    if (raTab.col !== null) {
      var i = raTab.col, tipo = cols[i].tipo, dir = raTab.dir;
      ids.sort(function (a, b) {
        var x = L[a][i], y = L[b][i];
        var vx = x === "" || x === null, vy = y === "" || y === null;
        if (vx || vy) return vx === vy ? 0 : (vx ? 1 : -1);
        if (tipo === "valor" || tipo === "pct" || tipo === "moeda") return dir * (x - y);
        return dir * String(x).localeCompare(String(y), "pt-BR", {numeric: true});
      });
    }
    var cab = cols.map(function (c, i) {
      var classe = (c.tipo === "valor" || c.tipo === "pct" || c.tipo === "moeda" ? "dir" :
                    (c.tipo === "data" || c.tipo === "link" ? "centro" : "")) +
        ((c.filtro && raFiltros[c.filtro]) || (c.filtro === "municipio" && raFiltros.top30) ||
         bcol[c.rotulo] ? " ra-col-filtro" : "");
      // Campos "Buscar…" do cabeçalho removidos (pedido do usuário em
      // 24/11/2026) — a busca geral, acima, continua.
      return '<th class="' + classe + '" data-col="' + i + '" title="Ordenar">' + esc(c.rotulo) +
        (raTab.col === i ? (raTab.dir > 0 ? " ▲" : " ▼") : "") + "</th>";
    }).join("");
    var vis = ids.slice(0, raTab.limite);
    var corpo = vis.map(function (id, n) {
      return '<tr><td class="centro">' + (n + 1) + "</td>" +
        cols.map(function (c, i) { return raTabCelula(c, L[id][i], id); }).join("") + "</tr>";
    }).join("");
    var resto = ids.length - vis.length;
    alvo.innerHTML = '<div class="ra-tabela-topo"><b>AÇÕES (' + ids.length.toLocaleString("pt-BR") +
      ")</b><span>Colunas destacadas: filtros em uso. Clique no cabeçalho para ordenar.</span>" +
      '<button type="button" id="raXlsx" title="Grava em Downloads a planilha das ações filtradas">EXPORTAR EXCEL</button></div>' +
      '<div class="ra-tabela-wrap"><table class="ra-acoes"><thead><tr><th class="centro">#</th>' + cab +
      "</tr></thead><tbody>" + (corpo || '<tr><td class="ra-sem-linhas" colspan="' + (cols.length + 1) +
        '">Nenhuma ação com a busca e os filtros escolhidos.</td></tr>') + "</tbody></table></div>" +
      (resto > 0 ? '<button type="button" class="ra-mais">Mostrar mais ' + Math.min(RA_PASSO, resto) +
        " (faltam " + resto.toLocaleString("pt-BR") + ")</button>" : "");
    var wrapNovo = alvo.querySelector(".ra-tabela-wrap");
    if (wrapNovo && esqAntes) wrapNovo.scrollLeft = esqAntes;
    alvo.querySelectorAll(".ra-col-busca").forEach(function (inp) {
      inp.onclick = function (e) { e.stopPropagation(); };
      inp.onkeydown = function (e) {
        e.stopPropagation();
        if (e.key === "Enter") { clearTimeout(raBuscaTimer); raConsultar(); }
        if (e.key === "Escape" && inp.value) { inp.value = ""; raDefinirBuscaColuna(inp.dataset.rot, ""); }
      };
      inp.oninput = function () {
        inp.classList.toggle("ativo", !!inp.value.trim());
        raDefinirBuscaColuna(inp.dataset.rot, inp.value);
      };
      if (focoRot !== null && inp.dataset.rot === focoRot) {
        try { inp.focus({preventScroll: true}); } catch (e) { inp.focus(); }
        try { inp.setSelectionRange(focoIni, focoFim); } catch (e) { /* ignora */ }
      }
    });
    alvo.querySelectorAll("th[data-col]").forEach(function (th) {
      th.onclick = function () {
        var i = +th.dataset.col;
        if (raTab.col === i) raTab.dir = -raTab.dir; else { raTab.col = i; raTab.dir = 1; }
        raTabelaDesenhar();
      };
    });
    alvo.querySelectorAll(".ra-acao-ficha").forEach(function (el) {
      el.onclick = function () { raAbrirFicha(el.dataset.fi); };
      el.onkeydown = function (e) { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); raAbrirFicha(el.dataset.fi); } };
    });
    var mais = alvo.querySelector(".ra-mais");
    if (mais) mais.onclick = function () { raTab.limite += RA_PASSO; raTabelaDesenhar(); };
    document.getElementById("raXlsx").onclick = raExportar;
  }
  function raExportar() {
    var msg = document.getElementById("raMsg");
    var botao = document.getElementById("raXlsx");
    if (botao) botao.disabled = true;
    msg.textContent = "Gerando a planilha…";
    api("resumo_acoes_xlsx", raFiltros)
      .then(function (r) { msg.textContent = r.mensagem; })
      .catch(function (e) { msg.textContent = "Erro ao gerar a planilha: " + e; })
      .finally(function () { var b = document.getElementById("raXlsx"); if (b) b.disabled = false; });
  }

  // Digitando numa busca de coluna (ou mexendo na tabela), o cabeçalho da
  // tabela fica parado na tela: o que muda de altura acima dela (filtros,
  // cards, quadros) é compensado na rolagem — pedido do usuário em
  // 18/11/2026 (sem "sobressaltos" na página).
  function raMontar(d) {
    var corpoEl = document.querySelector("#ra-overlay .ra-corpo");
    var tab = document.getElementById("raTabela");
    var ancorar = corpoEl && tab && document.activeElement && tab.contains(document.activeElement);
    var topoAntes = ancorar ? tab.getBoundingClientRect().top : 0;
    try { raMontarConteudo(d); }
    finally {
      if (ancorar) corpoEl.scrollTop += tab.getBoundingClientRect().top - topoAntes;
    }
  }
  function raMontarConteudo(d) {
    var atu = document.getElementById("raAtualizado");
    if (atu) atu.textContent = d.atualizado_em ? " · atualizada em " + d.atualizado_em : "";
    raSincronizarBuscaGeral();
    raTabelaAtualizar(d);
    if (d.vazio) {
      document.getElementById("raQuadro").innerHTML =
        '<div class="ra-vazio">Nenhuma ação com os filtros escolhidos.</div>';
      return;
    }
    var linha = function (l, classeExtra) {
      var st = raStatusAlvo(l.status);
      return "<td>" + esc(semNum(l.status)) + "</td>" +
        l.celulas.map(function (c, i) { return raCelula(c, classeExtra, {st: st, ei: d.eixos[i]}); }).join("") +
        raCelula(l.total, "tot", {st: st});
    };
    document.getElementById("raQuadro").innerHTML =
      (d.aviso_cards ? '<div class="ra-aviso-cards">' + esc(d.aviso_cards) + "</div>" : "") +
      // bloco de destaque (valor grande + quantidade de ações ao lado),
      // mesmo desenho da Visão Geral do PAC — pedido de 19/11/2026
      '<div class="ra-cards ra-destaques">' +
      d.cards.map(function (c) {
        var n = c.n || 0;
        return '<div class="ra-destaque"><div><span class="ra-destaque-rot">' + esc(c.rotulo) + '</span>' +
          '<b class="ra-destaque-valor">' + esc(c.txt) + '</b></div>' +
          '<div class="ra-destaque-qtd"><span class="ra-destaque-rot">' + (n === 1 ? "AÇÃO" : "AÇÕES") + '</span>' +
          '<b class="ra-destaque-valor">' + String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ".") + '</b>' +
          '<small>' + (n === 1 ? "acompanhada" : "acompanhadas") + ' pelo Estado da Bahia</small></div></div>';
      }).join("") + "</div>" +
      (raTop30 ? '<button type="button" class="ra-top30-entrada" id="raTop30Abrir">' +
        '<span><b>30 MAIORES MUNICÍPIOS — NECESSIDADES DE INVESTIMENTO</b>' +
        '<small>Mapa e gráfico do Índice de Necessidade, leitura da carteira e cartões por município com a classificação ' +
        '(Prioridade alta · Atenção · Adequado). O dash acima e abaixo segue o recorte inteiro.</small></span>' +
        '<i>Abrir a página ›</i></button>' : "") +
      raGraficosHtml(d.graficos) +
      '<div class="ra-rolagem"><table class="ra-tab"' + raEscalaQuadro(d.eixos.length + 1) + '><thead><tr><th>Status</th>' +
      d.eixos.map(function (e) { return "<th>" + esc(e) + "</th>"; }).join("") +
      '<th class="tot">Total</th></tr></thead><tbody>' +
      d.linhas.map(function (l) { return "<tr>" + linha(l) + "</tr>"; }).join("") +
      "</tbody><tfoot><tr>" + linha(d.total, "tot") + "</tr></tfoot></table></div>" +
      raQuadroObjeto(d.quadro_objeto) +
      '<div class="ra-nota">' + esc(d.nota) + "</div>";
    raLigarGraficos(d.graficos);
    var btTop30 = document.getElementById("raTop30Abrir");
    if (btTop30) btTop30.onclick = raAbrirTop30;
  }

  // ---- Gráficos Orçamento × Investimento + mapa (pedido do usuário em
  // 19/11/2026), logo abaixo dos cards macro. Orçamento e Investimento são
  // as duas colunas da base somadas cada uma por si; o mapa usa o mesmo
  // valor dos cards (investimento, ou orçamento quando falta — "*").
  function raRs(v) {
    v = Number(v) || 0;
    if (v >= 999.95e6) return "R$ " + (v / 1e9).toFixed(2).replace(".", ",") + " BI";
    if (v >= 1e6) return "R$ " + (v / 1e6).toFixed(1).replace(".", ",") + " MI";
    if (v > 0) return "R$ " + Math.round(v / 1e3) + " mil";
    return "R$ 0";
  }
  function raQtdTxt(n) { return n === 1 ? "1 ação" : String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ".") + " ações"; }
  function raPct(a, b) { return b > 0 ? (a / b * 100).toFixed(1).replace(".", ",") + "%" : "—"; }
  var raGrafItens = [];   // itens com dica (índice em data-gi)
  // Barra empilhada = composição do valor total: investimento + orçamento
  // das ações sem investimento (pedido do usuário em 19/11/2026).
  function raPilha(i, max, escala) {
    var w = function (v) { return v > 0 ? Math.max(0.4, v / max * escala).toFixed(2) + "%" : "0"; };
    // segmentos soltos dentro da linha (flex): a % é sobre a largura da linha
    return (i.inv > 0 ? '<i class="inv" style="width:' + w(i.inv) + '"></i>' : '') +
      (i.orc > 0 ? '<i class="orc" style="width:' + w(i.orc) + '"></i>' : '');
  }
  // tipo: "eixo" | "status" | "objeto" — diz o que o clique na barra filtra
  function raBarrasPar(lista, comEixo, tipo) {
    if (!lista || !lista.length) return '<div class="ra-graf-vazio">Sem dados no recorte</div>';
    var max = Math.max.apply(null, lista.map(function (i) { return i.total; })) || 1;
    return '<div class="ra-gbar-lista">' + lista.map(function (i) {
      var gi = raGrafItens.push(i) - 1;
      var alvo = tipo === "status" ? {st: i.st} : tipo === "objeto" ? {ei: i.eixo, ob: i.nome} : {ei: i.nome};
      return '<div class="ra-gbar ra-cel-clic" tabindex="0" data-gi="' + gi + '" data-st="' + esc(alvo.st || "") +
        '" data-ei="' + esc(alvo.ei || "") + '" data-ob="' + esc(alvo.ob || "") + '">' +
        '<div class="ra-gbar-rot"><span>' + esc(i.nome) + '</span>' +
          (comEixo ? '<small>' + esc(i.eixo) + ' · ' + raQtdTxt(i.qtd) + '</small>' : '<small>' + raQtdTxt(i.qtd) + '</small>') + '</div>' +
        // maior barra = 78% da linha: sobra espaço para o valor ao lado
        '<div class="ra-gbar-linha">' + raPilha(i, max, 78) + '<em>' + raRs(i.total) +
          (i.orc > 0 ? ' <small>(' + raPct(i.orc, i.total) + ' orçam.)</small>' : '') + '</em></div>' +
        '</div>';
    }).join("") + '</div>';
  }
  function raGraficosHtml(g) {
    raGrafItens = [];
    if (!g) return "";
    var t = g.total;
    var legenda = '<span class="ra-graf-leg"><i class="inv"></i>Investimento</span>' +
                  '<span class="ra-graf-leg"><i class="orc"></i>Orçamento (ações sem investimento)</span>';
    var card = function (titulo, corpo, classe, extra) {
      return '<div class="ra-graf-card' + (classe ? " " + classe : "") + '"><div class="ra-graf-cab"><h4>' + titulo +
        '</h4><span class="ra-graf-legs">' + (extra || legenda) + '</span></div>' + corpo + '</div>';
    };
    // "Valor total" saiu daqui (já está no destaque do topo) e entrou o
    // gráfico da previsão de conclusão das obras em andamento — pedido do
    // usuário em 24/11/2026
    var totalHtml =
      '<div class="ra-graf-comp"><div class="ra-gbar-linha">' + raPilha(t, t.total || 1, 99) + '</div></div>' +
      '<div class="ra-graf-herois">' +
        '<div><span><i class="inv"></i>Investimento</span><b class="inv">' + raRs(t.inv) +
          ' <small>' + raPct(t.inv, t.total) + '</small></b><small>' + raQtdTxt(t.n_inv) + ' com valor de investimento</small></div>' +
        '<div><span><i class="orc"></i>Orçamento</span><b>' + raRs(t.orc) +
          ' <small>' + raPct(t.orc, t.total) + '</small></b><small>' + raQtdTxt(t.n_orc) + ' sem investimento, só com orçamento</small></div>' +
      '</div>' +
      '<div class="ra-graf-razao">O orçamento das ações que já têm valor de investimento não entra' +
        (t.n_sem ? ' · ' + raQtdTxt(t.n_sem) + ' sem nenhum dos dois valores' : '') + '.</div>' +
      raConclusaoHtml(g.conclusao);
    var nObj = g.n_objetos > g.objetos.length
      ? ' <small>(' + g.objetos.length + ' maiores de ' + g.n_objetos + ')</small>' : '';
    return '<div class="ra-quadro-titulo">VISÃO GRÁFICA — COMPOSIÇÃO DO VALOR TOTAL ' +
        '<small>(investimento + orçamento das ações sem investimento; passe o mouse nas barras e no mapa)</small></div>' +
      '<div class="ra-graf">' +
        card("Total do recorte", totalHtml, "ra-graf-total", '<span></span>') +
        card("Distribuição do investimento por município", '<div class="ra-mapa-slot"><div class="ra-graf-vazio">Carregando o mapa…</div></div>' +
             '<div class="ra-mapa-leg"></div>', "ra-graf-mapa", '<span></span>') +
        card("Por eixo", raBarrasPar(g.eixos, false, "eixo")) +
        card("Por status", raBarrasPar(g.status, false, "status")) +
        card("Principais objetos" + nObj, raBarrasPar(g.objetos, true, "objeto"), "ra-graf-largo") +
        raLinhaTempoCard(g.linha_tempo, card) +
      '</div>';
  }
  // ---- Linha do tempo por eixo > executor (pedido do usuário em
  // 24/11/2026): em cada linha, a MAIOR data de cada marco entre as ações
  // do recorte (Python: _ra_linha_tempo). Ponto destacado = maior prazo do
  // grupo; clique no eixo abre os executores, clique no executor abre os
  // cards das ações dele.
  // ---- Previsão de conclusão das obras em andamento (24/11/2026), dentro
  // do card Total do recorte: colunas por trimestre (Python:
  // _ra_conclusao_andamento); clique abre os cards das obras do período.
  var raConcCols = [], raConcDados = null;
  // chave 3M | 6M (como a do PAC — pedido do usuário em 25/11/2026);
  // a escolha vale até fechar o programa e sobrevive à troca de filtros
  var raConcSemestral = false;
  function raConcGrafHtml() {
    var c = raConcDados || {};
    raConcCols = (raConcSemestral && c.semestre ? c.semestre : c.colunas) || [];
    var max = Math.max.apply(null, raConcCols.map(function (x) { return x.qtd; })) || 1;
    return raConcCols.map(function (x, i) {
        var h = x.qtd ? Math.max(3, Math.round(x.qtd / max * 100)) : 0;
        return '<div class="ra-conc-col ra-conc-' + x.tipo + (x.qtd ? " ra-conc-clic" : "") + '" data-ci="' + i + '"' +
          (x.qtd ? ' tabindex="0" role="button"' : '') + '>' +
          '<div class="ra-conc-area"><span class="ra-conc-n">' + (x.qtd || "") + '</span>' +
          '<i style="height:' + h + '%"></i></div>' +
          '<div class="ra-conc-rot">' + esc(x.rot) + '<small>' + esc(x.sub) + '</small></div></div>';
      }).join("");
  }
  function raConcSub() {
    return raQtdTxt((raConcDados || {}).n).replace("ações", "obras").replace("ação", "obra") +
      ' · data de entrega da obra, ' + (raConcSemestral ? 'por semestre' : 'por trimestre') +
      ' · clique numa coluna para ver as obras';
  }
  function raConclusaoHtml(c) {
    raConcDados = c || null;
    raConcCols = (c && c.colunas) || [];
    if (!raConcCols.length) return '<div class="ra-conc"><div class="ra-conc-tit">PREVISÃO DE CONCLUSÃO · OBRAS EM ANDAMENTO</div>' +
      '<div class="ra-graf-vazio">Nenhuma obra em andamento no recorte</div></div>';
    var chave = c.semestre ? '<label class="chave-financeiro ra-conc-chave" title="3M: por trimestre. 6M: por semestre — ' +
        'vencidas, até dezembro do ano atual, 1º semestre do ano seguinte e depois disso (junto com as obras sem data).">' +
        '<input type="checkbox" class="ra-conc-semestral" role="switch" aria-label="Previsão por semestre (6M); desligada, por trimestre (3M)"' + (raConcSemestral ? ' checked' : '') + '>' +
        '<span class="chave-3m6m" aria-hidden="true"><span>3M</span><span>6M</span></span></label>' : '';
    return '<div class="ra-conc"><div class="ra-conc-tit"><span>PREVISÃO DE CONCLUSÃO · OBRAS EM ANDAMENTO ' +
      '<small class="ra-conc-sub">' + raConcSub() + '</small></span>' + chave + '</div>' +
      '<div class="ra-conc-graf">' + raConcGrafHtml() + '</div></div>';
  }
  function raLigarConclusao(raiz) {
    var chave = raiz.querySelector(".ra-conc-semestral");
    if (chave && !chave.dataset.ligada) {
      chave.dataset.ligada = "1";
      chave.addEventListener("change", function () {
        raConcSemestral = chave.checked;
        var conc = chave.closest(".ra-conc");
        conc.querySelector(".ra-conc-graf").innerHTML = raConcGrafHtml();
        conc.querySelector(".ra-conc-sub").textContent = raConcSub();
        raLigarColunasConclusao(conc);
      });
    }
    raLigarColunasConclusao(raiz);
  }
  function raLigarColunasConclusao(raiz) {
    Array.prototype.forEach.call(raiz.querySelectorAll(".ra-conc-col.ra-conc-clic"), function (el) {
      var x = raConcCols[+el.dataset.ci];
      var nome = x.tipo === "tri" ? x.rot + " " + x.sub : x.rot;
      el.addEventListener("mousemove", function (ev) {
        raDica("<b>Conclusão prevista: " + esc(nome) + "</b><div>Obras/Serviços em Andamento</div>" +
          "<ul><li><span>Obras</span><b>" + x.qtd.toLocaleString("pt-BR") + "</b></li>" +
          "<li><span>Valor total</span><b>" + raRs(x.valor) + (x.orc ? "*" : "") + "</b></li></ul>", ev);
      });
      el.addEventListener("mouseleave", function () { raDica(null); });
      var abrir = function () {
        raDica(null);
        raAbrirCards({pe: x.pe}, null, {titulo: "Conclusão prevista: " + nome,
                                        partes: ["Obras/Serviços em Andamento"]});
      };
      el.addEventListener("click", abrir);
      el.addEventListener("keydown", function (ev) {
        if (ev.key === "Enter" || ev.key === " ") { ev.preventDefault(); abrir(); }
      });
    });
  }
  var raLtItens = [], raLtMarcos = [];
  function raDataBr(iso) { var p = String(iso).split("-"); return p[2] + "/" + p[1] + "/" + p[0]; }
  function raLtFim(i) {
    var f = ""; Object.keys(i.m || {}).forEach(function (k) { if (i.m[k] > f) f = i.m[k]; }); return f;
  }
  function raLinhaTempoCard(lt, card) {
    raLtItens = [];
    if (!lt || !lt.eixos || !lt.eixos.length) return "";
    raLtMarcos = lt.marcos || [];
    var ms = function (iso) { var p = iso.split("-"); return Date.UTC(+p[0], +p[1] - 1, +p[2]); };
    var datas = [];
    lt.eixos.forEach(function (e) {
      [e].concat(e.ex || []).forEach(function (i) {
        Object.keys(i.m || {}).forEach(function (k) { datas.push(ms(i.m[k])); });
      });
    });
    var titulo = "Linha do tempo — maior prazo por eixo › executor " +
      "<small>(maior data de cada marco no recorte; clique no eixo para ver os executores)</small>";
    if (!datas.length) return card(titulo,
      '<div class="ra-graf-vazio">Nenhuma ação do recorte com data de marco preenchida</div>', "ra-graf-largo", '<span></span>');
    var hojeD = new Date(), hoje = Date.UTC(hojeD.getFullYear(), hojeD.getMonth(), hojeD.getDate());
    var a0 = new Date(Math.min.apply(null, datas.concat([hoje]))).getUTCFullYear();
    var a1 = new Date(Math.max.apply(null, datas.concat([hoje]))).getUTCFullYear() + 1;
    var ini = Date.UTC(a0, 0, 1), fim = Date.UTC(a1, 0, 1);
    var pos = function (t) { return ((t - ini) / (fim - ini) * 100).toFixed(2) + "%"; };
    var passo = a1 - a0 > 12 ? 2 : 1, anos = [];
    for (var a = a0; a <= a1; a += passo) anos.push(a);
    var grade = anos.map(function (a) { return '<i class="ra-lt-ano" style="left:' + pos(Date.UTC(a, 0, 1)) + '"></i>'; }).join("") +
      '<i class="ra-lt-hoje" style="left:' + pos(hoje) + '"></i>';
    var linha = function (i, classe, rotSub) {
      var gi = raLtItens.push(i) - 1;
      var ts = raLtMarcos.filter(function (m) { return i.m && i.m[m[0]]; })
        .map(function (m) { return ms(i.m[m[0]]); });
      var trilho = grade;
      if (ts.length) {
        var tmin = Math.min.apply(null, ts), tmax = Math.max.apply(null, ts);
        trilho += '<i class="ra-lt-barra" style="left:' + pos(tmin) + ';width:' + ((tmax - tmin) / (fim - ini) * 100).toFixed(2) + '%"></i>' +
          ts.map(function (t) {
            return '<i class="ra-lt-ponto' + (t === tmax ? " fim" : "") + '" style="left:' + pos(t) + '"></i>';
          }).join("") +
          '<span class="ra-lt-data' + ((tmax - ini) / (fim - ini) > 0.86 ? " esq" : "") + '" style="left:' + pos(tmax) + '">' +
            raDataBr(raLtFim(i)) + '</span>';
      } else {
        trilho += '<span class="ra-lt-sem">sem marcos com data</span>';
      }
      return '<div class="ra-lt-linha ra-lt-dado ' + classe + '" data-lt="' + gi + '" tabindex="0">' +
        '<div class="ra-lt-rot"><span>' + esc(i.nome) + '</span><small>' + rotSub + '</small></div>' +
        '<div class="ra-lt-trilho">' + trilho + '</div></div>';
    };
    var eixoX = '<div class="ra-lt-linha ra-lt-eixo-x"><div class="ra-lt-rot"></div><div class="ra-lt-trilho">' +
      anos.map(function (a) { return '<span class="ra-lt-ano" style="left:' + pos(Date.UTC(a, 0, 1)) + '">' + a + '</span>'; }).join("") +
      '<span class="ra-lt-hoje" style="left:' + pos(hoje) + '">HOJE</span></div></div>';
    var corpo = eixoX + lt.eixos.map(function (e) {
      var nEx = (e.ex || []).length;
      return '<div class="ra-lt-grupo">' +
        linha(e, "ra-lt-eixo", raQtdTxt(e.n) + (nEx ? " · " + nEx + (nEx === 1 ? " executor" : " executores") : "")) +
        '<div class="ra-lt-execs">' + (e.ex || []).map(function (x) {
          x.eixo = e.nome;
          // sem "ra-cel-clic": o clique geral dos quadros (que lê data-st/
          // data-ei/data-ob) abria TODAS as ações do recorte — o clique do
          // executor é só o de raLigarLinhaTempo (correção de 24/11/2026)
          return linha(x, "ra-lt-exec", raQtdTxt(x.n));
        }).join("") + '</div></div>';
    }).join("");
    var leg = '<span class="ra-graf-leg"><i class="ra-lt-leg-ponto"></i>marcos</span>' +
      '<span class="ra-graf-leg"><i class="ra-lt-leg-fim"></i>maior prazo</span>' +
      '<span class="ra-graf-leg"><i class="ra-lt-leg-hoje"></i>hoje</span>';
    return card(titulo, '<div class="ra-lt">' + corpo + '</div>', "ra-graf-largo", leg);
  }
  function raLigarLinhaTempo(raiz) {
    Array.prototype.forEach.call(raiz.querySelectorAll(".ra-lt-dado[data-lt]"), function (el) {
      var i = raLtItens[+el.dataset.lt], f = raLtFim(i);
      el.addEventListener("mousemove", function (ev) {
        raDica("<b>" + esc(i.nome) + "</b>" + (i.eixo ? "<div>" + esc(i.eixo) + "</div>" : "") +
          "<ul>" + raLtMarcos.map(function (m) {
            var d = i.m && i.m[m[0]];
            return "<li><span>" + esc(m[1]) + "</span><b>" + (d ? (d === f ? "▶ " : "") + raDataBr(d) : "—") + "</b></li>";
          }).join("") +
          "<li><span>Ações</span><b>" + raQtdTxt(i.n) + (i.com < i.n ? " (" + i.com + " com data)" : "") + "</b></li></ul>", ev);
      });
      el.addEventListener("mouseleave", function () { raDica(null); });
      if (el.classList.contains("ra-lt-eixo")) {
        el.addEventListener("click", function () { el.parentNode.classList.toggle("aberto"); });
      } else {
        el.addEventListener("click", function () { raDica(null); raAbrirCards({ei: i.eixo, ex: i.nome}); });
      }
      el.addEventListener("keydown", function (ev) {
        if (ev.key === "Enter" || ev.key === " ") { ev.preventDefault(); el.click(); }
      });
    });
  }
  var raMapaSvg = null, raMapaPedido = null, raMapaDados = {};
  // rampa sequencial (um tom, claro -> escuro) e cor de "sem ação"
  var RA_MAPA_RAMPA = ["#CFE0F1", "#9DC1E4", "#5F9AD0", "#2F6FB3", "#0B4A8A"];
  function raMapaCores() {
    var escuro = document.documentElement.getAttribute("data-tema") === "escuro";
    return { sem: escuro ? "#2A364C" : "#E7EBF0", borda: escuro ? "#141D2E" : "#FFFFFF" };
  }
  function raPintarMapa(slot, legEl, mapa) {
    raMapaDados = mapa || {};
    if (!raMapaSvg) return;
    if (raMapaSvg.parentNode !== slot) { slot.innerHTML = ""; slot.appendChild(raMapaSvg); }
    var vals = Object.keys(raMapaDados).map(function (k) { return raMapaDados[k][0]; })
      .filter(function (v) { return v > 0; }).sort(function (a, b) { return a - b; });
    // quebras por quintil dos municípios com valor (classes com ~mesma
    // quantidade de municípios); repetidas são removidas
    var quebras = [];
    for (var q = 1; q < RA_MAPA_RAMPA.length; q++) {
      var v = vals.length ? vals[Math.min(vals.length - 1, Math.floor(vals.length * q / RA_MAPA_RAMPA.length))] : 0;
      if (v > 0 && quebras.indexOf(v) === -1) quebras.push(v);
    }
    var classe = function (v) {
      var c = 0; while (c < quebras.length && v >= quebras[c]) c++;
      return Math.min(c + (RA_MAPA_RAMPA.length - 1 - quebras.length), RA_MAPA_RAMPA.length - 1);
    };
    var cores = raMapaCores();
    Array.prototype.forEach.call(raMapaSvg.querySelectorAll("path"), function (p) {
      var d = raMapaDados[p.dataset.k];
      p.setAttribute("fill", d && d[0] > 0 ? RA_MAPA_RAMPA[classe(d[0])] : cores.sem);
      p.setAttribute("stroke", cores.borda);
      p.setAttribute("stroke-width", "0.4");
    });
    var municipios = Object.keys(raMapaDados).filter(function (k) { return raMapaDados[k][0] > 0; }).length;
    var limites = [0].concat(quebras);
    var primeira = RA_MAPA_RAMPA.length - 1 - quebras.length;
    legEl.innerHTML = '<div class="ra-mapa-escala">' + limites.map(function (ini, i) {
      var fim = limites[i + 1];
      return '<span><i style="background:' + RA_MAPA_RAMPA[primeira + i] + '"></i>' +
        (fim ? (i === 0 ? "até " + raRs(fim) : raRs(ini) + " a " + raRs(fim)) : "acima de " + raRs(ini)) + '</span>';
    }).join("") + '<span><i style="background:' + cores.sem + '"></i>sem ação</span></div>' +
      '<div class="ra-mapa-nota">' + municipios + ' município(s) com valor no recorte. Cor pelo valor total ' +
      '(investimento + orçamento das ações sem investimento); classes por quintil.</div>';
  }
  function raLigarGraficos(g) {
    var raiz = document.getElementById("raQuadro");
    var slot = raiz.querySelector(".ra-mapa-slot"), legEl = raiz.querySelector(".ra-mapa-leg");
    if (slot && g) {
      if (raMapaSvg) raPintarMapa(slot, legEl, g.mapa);
      else {
        if (!raMapaPedido) raMapaPedido = api("resumo_acoes_mapa");
        raMapaPedido.then(function (r) {
          if (!r || !r.ok || !r.svg) {
            raMapaPedido = null;
            slot.innerHTML = '<div class="ra-graf-vazio">' + esc((r && r.mensagem) || "Mapa indisponível") + '</div>';
            return;
          }
          if (!raMapaSvg) {
            var caixa = document.createElement("div");
            caixa.innerHTML = r.svg;
            raMapaSvg = caixa.querySelector("svg");
            if (!raMapaSvg) return;
            raMapaSvg.setAttribute("class", "ra-mapa-svg");
            raMapaSvg.setAttribute("aria-label", "Mapa da distribuição do investimento por município");
            raMapaSvg.addEventListener("mousemove", function (ev) {
              var p = ev.target.closest("path");
              if (!p) { raDica(null); return; }
              var d = raMapaDados[p.dataset.k];
              raDica("<b>" + esc(p.dataset.n) + "</b>" + (d && d[1]
                ? "<ul><li><span>Valor total</span><b>" + raRs(d[0]) + "</b></li>" +
                  "<li><span><i class='inv'></i>Investimento</span><b>" + raRs(d[3]) + "</b></li>" +
                  "<li><span><i class='orc'></i>Orçamento (sem investimento)</span><b>" + raRs(d[4]) + "</b></li>" +
                  "<li><span>Ações</span><b>" + raQtdTxt(d[1]) + "</b></li></ul>"
                : "<div>sem ação no recorte</div>"), ev);
            });
            raMapaSvg.addEventListener("mouseleave", function () { raDica(null); });
            // clique no município: cards das ações dele no recorte
            raMapaSvg.addEventListener("click", function (ev) {
              var p = ev.target.closest("path"), d = p && raMapaDados[p.dataset.k];
              if (!d || !d[1]) return;
              raDica(null);
              raAbrirCards({mu: p.dataset.k}, p.dataset.n);
            });
          }
          var s = document.querySelector("#raQuadro .ra-mapa-slot"), l = document.querySelector("#raQuadro .ra-mapa-leg");
          // pinta com o recorte MAIS RECENTE (o filtro pode ter mudado
          // enquanto o desenho do mapa carregava)
          if (s) raPintarMapa(s, l, raUltimoMapa || g.mapa);
        }).catch(function (e) {
          raMapaPedido = null;
          slot.innerHTML = '<div class="ra-graf-vazio">Mapa indisponível: ' + esc(e) + '</div>';
        });
      }
      raUltimoMapa = g.mapa;
    }
    raLigarLinhaTempo(raiz);
    raLigarConclusao(raiz);
    Array.prototype.forEach.call(raiz.querySelectorAll(".ra-gbar[data-gi]"), function (el) {
      var i = raGrafItens[+el.dataset.gi];
      el.addEventListener("mousemove", function (ev) {
        raDica("<b>" + esc(i.nome) + "</b>" + (i.eixo ? "<div>" + esc(i.eixo) + "</div>" : "") +
          "<ul><li><span>Valor total</span><b>" + raRs(i.total) + "</b></li>" +
          "<li><span><i class='inv'></i>Investimento</span><b>" + raRs(i.inv) + " (" + raPct(i.inv, i.total) + ")</b></li>" +
          "<li><span><i class='orc'></i>Orçamento (sem investimento)</span><b>" + raRs(i.orc) + " (" + raPct(i.orc, i.total) + ")</b></li>" +
          "<li><span>Ações</span><b>" + raQtdTxt(i.qtd) + "</b></li></ul>", ev);
      });
      el.addEventListener("mouseleave", function () { raDica(null); });
    });
  }
  var raUltimoMapa = null;

  // ---- Cards das ações ao clicar numa célula dos quadros resumo, numa
  // barra dos gráficos ou num município do mapa (pedido do usuário em
  // 19/11/2026 — mesmo recurso do HTML). As ações vêm do Python
  // (resumo_acoes_cards) com o recorte atual + a célula clicada.
  var RA_ARCO = "M 11.74 56.39 A 32.06 32.06 0 1 1 64.26 56.39";
  function raGauge(v) {
    if (v == null) return '<div class="ra-oc-sem-gauge">Avanço<br>não<br>informado</div>';
    v = Math.max(0, Math.min(100, v));
    return '<svg width="76" height="76" viewBox="0 0 76 76" class="ra-oc-gauge">' +
      '<path d="' + RA_ARCO + '" fill="none" class="ra-oc-gauge-trilho" stroke-width="9.88" stroke-linecap="round" pathLength="100"></path>' +
      (v > 0.5 ? '<path d="' + RA_ARCO + '" fill="none" stroke="#2E7D32" stroke-width="9.88" stroke-linecap="round" pathLength="100" stroke-dasharray="' + v.toFixed(1) + ' 200"></path>' : '') +
      '<text x="38" y="43.8" text-anchor="middle" font-size="16" font-weight="900" fill="currentColor">' + (v >= 100 ? "100" : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace(".", ",") : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace(".", ",") : String(Math.round(v))) + '%</text></svg>';
  }
  function raCardAcao(a, C) {
    // data-fi: abre a Ficha Cadastral (window.abrirFichaMon, no painel) —
    // pedido do usuário em 22/11/2026
    // data-oi/od/oa: investimento, conclusão e avanço pra ordenar (JS_CARDS_BUSCA, 02/12/2026)
    return '<div class="ra-oc-card" data-fi="' + (a[C.fi] == null ? "" : a[C.fi]) + '"' +
      ' data-oi="' + (a[C.vn] == null ? "" : a[C.vn]) + '" data-od="' + esc(a[C.pz] || "") + '" data-oa="' + (a[C.av] == null ? "" : a[C.av]) + '" role="button" tabindex="0" title="Clique para ver a ficha cadastral da ação">' +
      '<div class="ra-oc-topo-card"><div class="ra-oc-id">' +
      '<div class="ra-oc-objeto">' + esc(a[C.nome]) + '</div>' +
      '<div class="ra-oc-mun">' + esc(a[C.mun] || "Município não informado") + '</div>' +
      (a[C.ex] ? '<div class="ra-oc-ex">' + esc(a[C.ex]) + '</div>' : '') +
      '<div class="ra-oc-chips"><span>' + esc(a[C.st]) + '</span><span>' + esc(a[C.ei]) + '</span></div>' +
      '</div>' + raGauge(a[C.av]) + '</div>' +
      (a[C.ds] ? '<div class="ra-oc-desc" title="' + esc(a[C.ds]) + '">' + esc(a[C.ds]) + '</div>' : '') +
      '<div class="ra-oc-rodape">' +
        '<div><div class="ra-oc-rot">Conclusão prevista</div><div class="ra-oc-val">' + esc(a[C.pz] || "A definir") + '</div></div>' +
        '<div><div class="ra-oc-rot">' + (a[C.orc] ? "Orçamento*" : "Investimento") + '</div><div class="ra-oc-inv">' + esc(a[C.val]) + '</div></div>' +
      '</div></div>';
  }
  function raOcJanela() {
    var f = document.getElementById("raOcFundo");
    if (f) return f;
    f = document.createElement("div");
    f.id = "raOcFundo";
    f.innerHTML = '<div class="ra-oc-janela" role="dialog" aria-modal="true">' +
      '<div class="ra-oc-cab"><div><div class="ra-oc-titulo"></div><div class="ra-oc-sub"></div></div>' +
      '<button type="button" class="ra-oc-fechar" title="Fechar (Esc)">&times;</button></div>' +
      '<div class="ra-oc-corpo"></div></div>';
    // no <body> (não dentro do #ra-overlay): o botão AÇÕES NO RECORTE do
    // painel de filtros abre esta janela com o dash fechado (24/11/2026)
    document.body.appendChild(f);
    if (window.cardsBusca) window.cardsBusca(f, {fechar: ".ra-oc-fechar", corpo: ".ra-oc-corpo", card: ".ra-oc-card"});
    document.addEventListener("keydown", function (ev) {
      // com o dash aberto, o Esc é do atalho geral do overlay
      if (ev.key !== "Escape" || !f.classList.contains("aberta")) return;
      if (document.getElementById("ra-overlay").classList.contains("aberto")) return;
      f.classList.remove("aberta");
    });
    f.addEventListener("click", function (ev) {
      if (ev.target === f || ev.target.closest(".ra-oc-fechar")) { f.classList.remove("aberta"); return; }
      var c = ev.target.closest(".ra-oc-card[data-fi]");
      if (c && c.dataset.fi !== "") raAbrirFicha(c.dataset.fi);
    });
    f.addEventListener("keydown", function (ev) {
      var c = ev.target.closest && ev.target.closest(".ra-oc-card[data-fi]");
      if (c && c.dataset.fi !== "" && (ev.key === "Enter" || ev.key === " ")) { ev.preventDefault(); raAbrirFicha(c.dataset.fi); }
    });
    // Esc: tratado no atalho geral do overlay (fecha esta janela primeiro)
    return f;
  }
  // Ficha Cadastral da ação (pedido do usuário em 22/11/2026): dados do
  // Python (resumo_acoes_ficha -> api_ficha), desenho e janela do painel
  // (window.abrirFichaMon, JS_FICHA_VISUAL)
  function raAbrirFicha(fi) {
    api("resumo_acoes_ficha", +fi).then(function (r) {
      if (r && r.ok && window.abrirFichaMon) window.abrirFichaMon(r);
      else alert((r && r.mensagem) || "Não foi possível abrir a ficha da ação.");
    }).catch(function (e) { alert("Não foi possível abrir a ficha da ação: " + e); });
  }
  window.raAbrirFichaDash = raAbrirFicha;   // cards da busca geral do dash (busca_dash.py)
  // opc (opcional): {titulo, partes: [subtítulo], filtros} — usado pelo
  // botão AÇÕES NO RECORTE do painel (window.raAbrirCardsDoRecorte)
  function raAbrirCards(alvo, nomeMunicipio, opc) {
    var f = raOcJanela();
    opc = opc || {};
    var titulo = opc.titulo || alvo.ob || nomeMunicipio || alvo.ex || alvo.ei || (alvo.st ? semNum(alvo.st) : "Todas as ações");
    // subtítulo: eixo do objeto, status (se não for o próprio título) e,
    // depois da busca, a quantidade de ações
    var partes = [];
    if (opc.partes) partes = opc.partes.slice();
    else {
      if ((alvo.ob || alvo.ex) && alvo.ei) partes.push(alvo.ei);
      if (!alvo.st) partes.push("Todos os status");
      else if (titulo !== semNum(alvo.st)) partes.push(semNum(alvo.st));
    }
    f.querySelector(".ra-oc-titulo").textContent = titulo;
    f.querySelector(".ra-oc-sub").textContent = partes.concat(["carregando…"]).join(" · ");
    f.querySelector(".ra-oc-corpo").innerHTML = '<div class="ra-oc-vazio">Buscando as ações…</div>';
    f.classList.add("aberta");
    api("resumo_acoes_cards", opc.filtros || raFiltros, alvo).then(function (r) {
      if (!r || !r.ok) {
        f.querySelector(".ra-oc-corpo").innerHTML = '<div class="ra-oc-vazio">' + esc((r && r.mensagem) || "Erro ao buscar as ações") + '</div>';
        return;
      }
      var C = {};
      (r.campos || []).forEach(function (k, i) { C[k] = i; });
      var lista = r.acoes || [];
      f.querySelector(".ra-oc-sub").textContent = partes.concat([raQtdTxt(lista.length)]).join(" · ");
      f.querySelector(".ra-oc-corpo").innerHTML = lista.map(function (a) { return raCardAcao(a, C); }).join("") ||
        '<div class="ra-oc-vazio">Nenhuma ação encontrada.</div>';
    }).catch(function (e) {
      f.querySelector(".ra-oc-corpo").innerHTML = '<div class="ra-oc-vazio">Erro ao buscar as ações: ' + esc(e) + '</div>';
    });
  }
  // Botão AÇÕES NO RECORTE do painel de filtros do MONITORAMENTO (pedido do
  // usuário em 24/11/2026): cards das ações do recorte da grade — os
  // "Código" vêm de resumo_acoes_codigos_do_recorte (mesma regra da contagem).
  window.raAbrirCardsDoRecorte = function (codigos, descricao) {
    raAbrirCards({}, null, {titulo: "Ações no recorte", filtros: {_codigos: codigos || []},
                            partes: descricao ? [descricao] : []});
  };
  (function () {
    var q = document.getElementById("raQuadro");
    if (!q) return;
    var abrir = function (el) {
      raDica(null);
      raAbrirCards({st: el.dataset.st || "", ei: el.dataset.ei || "", ob: el.dataset.ob || ""});
    };
    q.addEventListener("click", function (ev) {
      var el = ev.target.closest && ev.target.closest(".ra-cel-clic");
      if (el) abrir(el);
    });
    q.addEventListener("keydown", function (ev) {
      var el = ev.target.closest && ev.target.closest(".ra-cel-clic");
      if (el && (ev.key === "Enter" || ev.key === " ")) { ev.preventDefault(); abrir(el); }
    });
  })();

  function raDica(html, ev) {
    var d = document.getElementById("raGrafDica");
    if (!d) {
      d = document.createElement("div");
      d.id = "raGrafDica";
      document.getElementById("ra-overlay").appendChild(d);
    }
    if (!html) { d.style.display = "none"; return; }
    d.innerHTML = html;
    d.style.display = "block";
    var x = ev.clientX + 14, y = ev.clientY + 14;
    if (x + d.offsetWidth > window.innerWidth - 8) x = ev.clientX - d.offsetWidth - 14;
    if (y + d.offsetHeight > window.innerHeight - 8) y = ev.clientY - d.offsetHeight - 14;
    // tela de celular: nunca sai pela esquerda nem por cima (interface_mobile)
    x = Math.max(8, Math.min(x, window.innerWidth - d.offsetWidth - 8));
    y = Math.max(8, Math.min(y, window.innerHeight - d.offsetHeight - 8));
    d.style.left = x + "px"; d.style.top = y + "px";
  }
  // Quadro Status × Objeto: mesmo formato, com o eixo do objeto numa linha
  // de cabeçalho acima (mesma ordem de eixos do quadro Status × Eixo).
  // Fonte dos quadros maior com poucas colunas (23/11/2026) — mesma regra
  // de escala() em _montar_blocos_monitoramento (HTML).
  function raEscalaQuadro(n) {
    var k = Math.min(1.6, Math.max(1, 1 + (11 - n) * 0.07));
    return ' style="--qe:' + k.toFixed(2) + '"';
  }
  function raQuadroObjeto(q) {
    if (!q || !q.grupos || !q.grupos.length) return "";
    var inicio = {}, n = 0, colunas = [];
    q.grupos.forEach(function (g) {
      inicio[n] = true; n += g.objetos.length;
      g.objetos.forEach(function (o) { colunas.push({ei: g.eixo, ob: o}); });
    });
    var cel = function (c, i, classe, st) {
      var cl = (classe ? classe + " " : "") + (inicio[i] ? "ra-ini-grupo" : "");
      return raCelula(c, cl.trim(), {st: st, ei: colunas[i].ei, ob: colunas[i].ob});
    };
    var linha = function (l, classeExtra) {
      var st = raStatusAlvo(l.status);
      return "<td>" + esc(semNum(l.status)) + "</td>" +
        l.celulas.map(function (c, i) { return cel(c, i, classeExtra, st); }).join("") +
        raCelula(l.total, "tot ra-ini-grupo", {st: st});
    };
    return '<div class="ra-quadro-titulo">QUADRO RESUMO — STATUS × OBJETO ' +
      "<small>(objetos agrupados pelo eixo, na mesma ordem do quadro acima; role para o lado)</small></div>" +
      '<div class="ra-rolagem"><table class="ra-tab ra-tab-obj"' + raEscalaQuadro(colunas.length + 1) + '><thead><tr>' +
      '<th rowspan="2">Status</th>' +
      q.grupos.map(function (g) {
        return '<th class="ra-grupo ra-ini-grupo" colspan="' + g.objetos.length + '">' + esc(g.eixo) + "</th>";
      }).join("") +
      '<th class="tot ra-ini-grupo" rowspan="2">Total</th></tr><tr>' +
      q.grupos.map(function (g) {
        return g.objetos.map(function (o, j) {
          return '<th class="ra-obj' + (j === 0 ? " ra-ini-grupo" : "") + '">' + esc(o) + "</th>";
        }).join("");
      }).join("") +
      "</tr></thead><tbody>" +
      q.linhas.map(function (l) { return "<tr>" + linha(l) + "</tr>"; }).join("") +
      "</tbody><tfoot><tr>" + linha(q.total, "tot") + "</tr></tfoot></table></div>";
  }
  function raConsultar() {
    // Chamada depois de QUALQUER mutação de raFiltros (busca geral, buscas
    // das colunas, abrirResumoAcoes) — ponto único pra persistir em localStorage,
    // sem precisar repetir isso em cada lugar que mexe no filtro.
    raSalvarFiltros();
    var msg = document.getElementById("raMsg");
    var pedido = ++raPedido;
    var corpo = document.querySelector("#ra-overlay .ra-corpo");
    var vazio = !document.getElementById("raQuadro").children.length;
    function falhou(motivo) {
      if (vazio && window.dashFalhou) { window.dashFalhou(corpo, motivo, raConsultar); return; }
      if (window.dashCarregado) window.dashCarregado(corpo);
      msg.textContent = motivo;
    }
    msg.textContent = "";
    if (window.dashCarregando)
      window.dashCarregando(corpo, vazio, vazio ? "Carregando as ações em monitoramento…" : "Atualizando os números…");
    api("resumo_acoes", raFiltros).then(function (r) {
      if (pedido !== raPedido) return;
      if (!r.ok) { falhou(r.mensagem || "Não foi possível carregar os números."); return; }
      if (window.dashCarregado) window.dashCarregado(corpo);
      raMontar(r.dados);
    }).catch(function (e) { if (pedido === raPedido) falhou("Não foi possível carregar os números. Confira a conexão. (" + e + ")"); });
  }
  // ---- Página dedicada dos 30 maiores municípios (24/11/2026): camada
  // por cima do dash com a página de resumo_acoes.gerar_html_top30 num
  // <iframe> (desenho, mapa, cards e ficha próprios dela).
  function raTop30Camada() {
    var c = document.getElementById("raTop30Pag");
    if (c) return c;
    c = document.createElement("div");
    c.id = "raTop30Pag";
    c.innerHTML = '<div class="ra-top30-barra"><button type="button" class="ra-top30-voltar">← Voltar ao dash</button>' +
      '<b>30 MAIORES MUNICÍPIOS — NECESSIDADES DE INVESTIMENTO</b><span class="ra-top30-msg"></span>' +
      '<button type="button" class="ra-top30-pdf" title="Imprime/salva em PDF esta página">Gerar PDF</button></div>' +
      '<iframe class="ra-top30-quadro" title="30 maiores municípios — necessidades"></iframe>';
    overlay.appendChild(c);
    c.querySelector(".ra-top30-voltar").onclick = function () { c.classList.remove("aberta"); };
    c.querySelector(".ra-top30-pdf").onclick = function () {
      var w = c.querySelector("iframe").contentWindow;
      if (w) { w.focus(); w.print(); }
    };
    return c;
  }
  function raAbrirTop30() {
    var c = raTop30Camada(), msg = c.querySelector(".ra-top30-msg"), fr = c.querySelector("iframe");
    c.classList.add("aberta");
    msg.textContent = "Montando a página…";
    fr.srcdoc = "";
    api("resumo_acoes_top30_html", raFiltros).then(function (r) {
      if (!r || !r.ok) { msg.textContent = (r && r.mensagem) || "Erro ao montar a página."; return; }
      msg.textContent = "";
      fr.srcdoc = r.html;
    }).catch(function (e) { msg.textContent = "Erro ao montar a página: " + e; });
  }
  function raGerar() {
    var msg = document.getElementById("raMsg");
    var botao = document.getElementById("raGerar");
    botao.disabled = true;
    msg.textContent = "Gerando a apresentação…";
    // janela de progresso (progresso.py, 30/12/2026)
    if (window.cgapeProgresso) window.cgapeProgresso.abrir("Gerando a apresentação do Monitoramento",
      { texto: "Lendo a planilha Ações do Cronograma…" });
    var pedido = ++raPedido;
    api("resumo_acoes_pptx", raFiltros).then(function (r) {
      msg.textContent = r.mensagem;
      if (r.dados && pedido === raPedido) raMontar(r.dados);
    }).catch(function (e) { msg.textContent = "Erro ao gerar a apresentação: " + e; })
      .finally(function () {
        if (window.cgapeProgresso) window.cgapeProgresso.fechar();
        botao.disabled = false;
      });
  }
  // codigosRestricao (pedido do usuário em 20/11/2026): quando o overlay é
  // aberto pelo botão "AÇÕES EM MONITORAMENTO" do dash, chega aqui com os
  // "Código" do recorte atual da grade #grade-mon do painel (ver
  // resumo_acoes_codigos_do_recorte em "CGAPE - BALANÇO PAC.py") — o
  // overlay abre já restrito a esse recorte, e o usuário ainda pode filtrar
  // mais à vontade por cima dele, sem perdê-lo (não entra na persistência
  // entre sessões — ver raSalvarFiltros). Sem esse argumento (reabertura
  // via pywebviewready, ou outro gatilho), mantém o comportamento de
  // sempre: abre com os filtros salvos do próprio overlay.
  // opcoes.top30: chave "30 MAIORES MUNICÍPIOS" do painel de filtros
  // compartilhado — liga as seções próprias dos 30 maiores desta janela
  // (gráfico, mapa, cartões), que antes eram ligadas pela chave do popup
  // FILTROS daqui — pedido do usuário em 20/11/2026.
  // Chamada pelo painel antes de buscar o recorte: a tela já abre com o aviso.
  window.raMostrarCarregando = function () {
    if (document.getElementById("raQuadro").children.length || !window.dashCarregando) return;
    overlay.classList.add("aberto");
    overlay.setAttribute("aria-hidden", "false");
    window.dashCarregando(document.querySelector("#ra-overlay .ra-corpo"), true, "Carregando as ações em monitoramento…");
  };
  window.abrirResumoAcoes = function (codigosRestricao, opcoes) {
    if (codigosRestricao) raFiltros._codigos = codigosRestricao;
    else delete raFiltros._codigos;
    // A chave 30 MAIORES MUNICÍPIOS não mexe mais no dash (pedido do
    // usuário em 24/11/2026): o painel fica com o recorte inteiro e a
    // chave só abre a página dedicada (raAbrirTop30).
    raTop30 = !!(opcoes && opcoes.top30);
    delete raFiltros.top30;
    // opcoes.entregue: chave STATUS ENTREGUE do painel de filtros (antes
    // ficava no popup FILTROS daqui) — pedido do usuário em 20/11/2026.
    if (opcoes && opcoes.entregue) raFiltros.entregue = true;
    else delete raFiltros.entregue;
    // opcoes.descricao: texto dos filtros do painel (o recorte chega só
    // como códigos) — vai como "_descricao" pro topo/nota do dash e do
    // GERAR HTML, em vez de "Base completa." — pedido do usuário em
    // 20/11/2026. Não é salvo entre sessões (ver raTirarMovidos).
    if (opcoes && opcoes.descricao) raFiltros._descricao = opcoes.descricao;
    else delete raFiltros._descricao;
    overlay.classList.add("aberto");
    overlay.setAttribute("aria-hidden", "false");
    // Botão flutuante do painel de filtros (definido no painel): acerta a
    // altura agora que este dash está à mostra — pedido do usuário em
    // 20/11/2026.
    if (window.posicionarFabFiltros) window.posicionarFabFiltros();
    raConsultar();
  };
  // Botão FECHAR removido (pedido do usuário em 20/11/2026): esta janela é
  // agora o dash irmão do PAC, não um modal por cima dele — pra sair, a
  // chave PAC | MONITORAMENTO do cabeçalho ou "← Início". fechar() continua
  // existindo só pro Esc (ver mais abaixo, "senão fechar()"), agora voltando
  // pra base PAC pela mesma trocarBase() da chave.
  function fechar() {
    if (window.trocarBase) window.trocarBase("PAC", { tela: "dash" });
    else { overlay.classList.remove("aberto"); overlay.setAttribute("aria-hidden", "true"); }
  }
  document.getElementById("raGerar").onclick = raGerar;
  // Menu de grade (CONDER / Qualidade / Gerar apresentação): abre/fecha no
  // ícone, fecha ao escolher um item ou ao clicar fora.
  (function () {
    var menu = document.getElementById("raMenu");
    var btn = document.getElementById("raMenuBtn");
    function fecharMenu() { menu.classList.remove("aberto"); btn.setAttribute("aria-expanded", "false"); }
    btn.addEventListener("click", function (ev) {
      ev.stopPropagation();
      var abrir = !menu.classList.contains("aberto");
      menu.classList.toggle("aberto", abrir);
      btn.setAttribute("aria-expanded", abrir ? "true" : "false");
    });
    document.getElementById("raMenuLista").addEventListener("click", function (ev) {
      if (ev.target.closest("button")) fecharMenu();
    });
    document.addEventListener("click", function (ev) {
      if (!menu.contains(ev.target)) fecharMenu();
    });
    document.addEventListener("keydown", function (ev) { if (ev.key === "Escape") fecharMenu(); });
  })();
  // Sol/lua: a troca de tema é a do painel (window.alternarTema, que também
  // sincroniza o rótulo de todos os .botao-tema); depois repinta o mapa,
  // única parte deste dash com cor calculada no desenho (raMapaCores) — o
  // resto segue as variáveis CSS do tema — pedido do usuário em 21/11/2026.
  var btnRaTema = document.getElementById("raTema");
  if (btnRaTema) {
    if (window.alternarTema) {
      btnRaTema.onclick = function () {
        window.alternarTema();
        var s = document.querySelector("#raQuadro .ra-mapa-slot");
        if (s && raMapaSvg) raPintarMapa(s, document.querySelector("#raQuadro .ra-mapa-leg"), raMapaDados);
      };
      if (window.sincronizarBotoesTema) window.sincronizarBotoesTema();
    } else {
      btnRaTema.style.display = "none";
    }
  }
  // "LICITAÇÕES SIT" (01/12/2026): no desktop abre no navegador padrão
  // (abrir_link_externo, em "CGAPE - BALANÇO PAC.py"); no site, aba nova.
  document.getElementById("raLicitacoesSit").onclick = function () {
    var url = this.getAttribute("data-link");
    if (window.pywebview && window.pywebview.api && window.pywebview.api.abrir_link_externo) {
      window.pywebview.api.abrir_link_externo(url);
    } else {
      window.open(url, "_blank", "noopener");
    }
  };
  // "ATUALIZAR DA CONDER" (pedido do usuário em 17/11/2026): baixa a base
  // do serviço da CONDER e relê tudo (a tabela recarrega pela versão nova)
  document.getElementById("raConder").onclick = function () {
    var msg = document.getElementById("raMsg");
    var botao = document.getElementById("raConder");
    botao.disabled = true;
    msg.textContent = "Baixando a planilha do serviço da CONDER (leva uns 30 segundos)…";
    api("resumo_acoes_atualizar_conder").then(function (r) {
      if (!r.ok) { msg.textContent = r.mensagem; return; }
      raBase = null; raBaseVersao = null;
      raConsultar();
      setTimeout(function () { msg.textContent = r.mensagem; }, 1500);
    }).catch(function (e) {
      msg.textContent = "Erro ao atualizar pela CONDER: " + e;
    }).finally(function () { botao.disabled = false; });
  };
  // "QUALIDADE SECRETARIA" (18/11/2026; refeito em 19/12/2026): quantas ações
  // estão com a coluna Secretaria vazia na base da CONDER, por quem informa
  // e Eixo (ver api_qualidade_secretaria).
  document.getElementById("raQualidadeSecretaria").onclick = function () {
    var msg = document.getElementById("raMsg");
    api("resumo_acoes_qualidade_secretaria").then(function (r) {
      if (!r.ok) { msg.textContent = r.mensagem; return; }
      if (!r.tem_coluna) {
        window.alert("A planilha Ações do Cronograma ainda não tem a coluna Secretaria.\n\n"
          + "Use ATUALIZAR DA CONDER para baixá-la de novo com essa coluna.");
        return;
      }
      if (!r.total) { msg.textContent = "Todas as ações têm Secretaria preenchida na base."; return; }
      var linhas = r.grupos.slice(0, 15).map(function (g) {
        return "  " + g.qtd + "× " + (g.responsavel || "(sem responsável)") + " | " + (g.eixo || "(sem eixo)");
      }).join("\n");
      window.alert(r.total + " de " + r.de + " ação(ões) com a Secretaria vazia na base da CONDER"
        + " (aparecem como NÃO INFORMADA).\nResponsável pela informação | Eixo:\n" + linhas
        + (r.grupos.length > 15 ? "\n  … e mais " + (r.grupos.length - 15) + " grupo(s)." : ""));
    }).catch(function (e) { msg.textContent = "Erro ao apurar a qualidade da Secretaria: " + e; });
  };
  // irParaHome vem do próprio documento do painel (ver montar_html_painel)
  // — este overlay vive dentro dele, nunca sozinho — pedido do usuário em
  // 14/11/2026.
  var btnInicio = document.getElementById("raInicio");
  if (btnInicio && window.irParaHome) btnInicio.onclick = window.irParaHome;
  // Chave PAC | MONITORAMENTO, LIMPAR FILTROS, FILTROS e GERAR RELATÓRIO
  // deste cabeçalho: funções definidas no <script> do painel (ver "CGAPE -
  // BALANÇO PAC.py"), que já rodou antes deste HTML existir — pedido do
  // usuário em 20/11/2026 (PAC e MONITORAMENTO viram painéis irmãos).
  var raSeletorBase = document.querySelector("#ra-janela .seletor-secao.troca-base");
  if (raSeletorBase && window.configurarSeletorSecao) window.configurarSeletorSecao(raSeletorBase);
  var btnRaLimparBase = document.getElementById("raLimparBase");
  if (btnRaLimparBase) {
    btnRaLimparBase.onclick = function (ev) {
      if (window.limparFiltrosBaseAtiva) window.limparFiltrosBaseAtiva(ev && ev.shiftKey);
      if (window.mostrarDashDaBaseAtiva) window.mostrarDashDaBaseAtiva();
    };
  }
  document.getElementById("raGerencial").onclick = function () {
    if (window.monSelecionarGerencial) window.monSelecionarGerencial();
  };
  var btnRaGerarRelatorio = document.getElementById("ra-gerar-relatorio");
  if (btnRaGerarRelatorio) {
    btnRaGerarRelatorio.onclick = function () {
      if (window.gerarSaida) window.gerarSaida();
    };
  }
  // Esc neste dash. Só age quando ele é MESMO a tela à vista: desde que
  // virou o dash irmão do PAC, #ra-overlay continua "aberto" por baixo do
  // painel de filtros (#app) e de janelas do painel (Ficha Cadastral, gerar
  // relatório...) — antes, um Esc dado nelas (ex.: fechar o OUTROS PRAZOS)
  // era capturado aqui e jogava a pessoa pro dash do PAC. Ordem: janela de
  // cards das ações (pedido do usuário em 19/11/2026) > menu de grade >
  // volta pro PAC — corrigido na refatoração de 20/11/2026.
  function raEhTelaVisivel() {
    if (!overlay.classList.contains("aberto")) return false;
    var noCentro = document.elementFromPoint(window.innerWidth / 2, window.innerHeight / 2);
    return !!noCentro && overlay.contains(noCentro);
  }
  document.addEventListener("keydown", function (e) {
    if (e.key !== "Escape" || !raEhTelaVisivel()) return;
    var cardsAbertos = document.getElementById("raOcFundo");
    // Menu de grade aberto: deixa o Esc seguir até o fecharMenu() dele (que
    // também acerta o aria-expanded) em vez de sair do dash.
    if (overlay.querySelector(".ra-menu.aberto")) return;
    var pag30 = document.getElementById("raTop30Pag");
    if (cardsAbertos && cardsAbertos.classList.contains("aberta")) cardsAbertos.classList.remove("aberta");
    else if (pag30 && pag30.classList.contains("aberta")) pag30.classList.remove("aberta");
    else fechar();
    e.stopPropagation();
  }, true);
})();
</script>
"""
# busca nas janelas de cards (dash do PAC e do Monitoramento, mesma página)
HTML_JANELA += "<script>" + JS_CARDS_BUSCA + "</script>"

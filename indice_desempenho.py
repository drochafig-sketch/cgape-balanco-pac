"""Índice de Desempenho por Secretaria (medidores do relatório e do dash).
Revisão de 04/12/2026: tirado do arquivo principal, sem mudar o cálculo
(travado por tests/test_caracterizacao.py). A metodologia está comentada
logo abaixo e na página de Metodologia do relatório.
"""
from __future__ import annotations

from typing import Any

import pandas as pd

from dominio import (ORDEM_FASES, col_aviso_licitacao, col_emissao_os, col_prazo_atual,
                     col_valor_contratado)


# =====================================================
# ÍNDICE DE DESEMPENHO POR SECRETARIA (gráfico de medidor)
# =====================================================
# Metodologia (definida em conversa com o CGAPE):
# - São 6 critérios (pesos em PESOS_INDICE_DESEMPENHO, somando 100%):
#   4 dão nota a cada AÇÃO (0 a 100) e 2 são calculados uma vez por
#   secretaria. Por ação: STATUS e FASE pesam mais (30% cada) por serem o
#   retrato mais direto do andamento; CLÁUSULA SUSPENSIVA e o TEMPO do
#   ciclo aviso-de-licitação → O.S. → previsão de conclusão pesam menos
#   (10% cada). Por secretaria: a QUANTIDADE de ações (10%) — quanto mais ações
#   pra administrar, maior a dificuldade de atingir as metas, então mais
#   ações rende uma nota maior nesse critério (é um "grau de dificuldade",
#   não um "quanto pior mais ações, pior a nota"); e a PROPORÇÃO DE VALOR
#   CONTRATADO (10%) — o quanto do VALOR CONTRATADO da secretaria/executor
#   representa do investimento total DA PRÓPRIA GESTÃO (Estadual ou
#   Federal, nunca as duas somadas) — quem lida com valores menores dentro
#   da sua gestão tem menos peso nesse critério; quanto maior essa
#   proporção, melhor a nota.
# - O critério FINANCIAMENTO/OGU (proporção entre recurso reembolsável e
#   não reembolsável) foi REMOVIDO do cálculo a pedido do CGAPE. Os 10%
#   que ele ocupava foram redistribuídos entre STATUS e FASE (5% pra
#   cada), que passaram de 25% para 30% — assim a soma dos pesos continua
#   valendo exatamente 100 e a escala do medidor (0 a 100) não muda.
# - O índice de cada SECRETARIA é a média das notas das suas ações nos
#   critérios por ação, PONDERADA pelo investimento de cada uma (ações
#   maiores pesam mais), somada às notas de quantidade e de proporção de
#   valor contratado (essas duas são calculadas uma vez por secretaria,
#   não por ação).
# - A unidade avaliada MUDA conforme a gestão (ver
#   CHAVES_AGRUPAMENTO_INDICE_POR_GESTAO): na GESTÃO ESTADUAL a avaliação
#   é só por SECRETARIA (o executor não separa os medidores); na GESTÃO
#   FEDERAL continua por SECRETARIA | EXECUTOR.
# - O número final (0-100) é convertido numa categoria pra exibição no
#   medidor: Insatisfatório / Regular / Bom / Ótimo.
PESOS_INDICE_DESEMPENHO = {
    "status": 0.30,
    "fase": 0.30,
    "clausula": 0.10,
    "tempo": 0.10,
    "quantidade": 0.10,
    "proporcao_contratado": 0.10,
}

# Como cada gestão agrupa as ações pra virar um medidor: a Estadual só
# por secretaria, a Federal pela combinação secretaria + executor. Se
# alguma gestão não estiver listada aqui, cai no comportamento antigo
# (secretaria + executor).
CHAVES_AGRUPAMENTO_INDICE_POR_GESTAO = {
    "GESTÃO ESTADUAL": ["SECRETARIA_LIMPA"],
    "GESTÃO FEDERAL": ["SECRETARIA_LIMPA", "EXECUTOR"],
}

# Do pior (PARALISADA) pro melhor (INAUGURADA) — ordem informada pelo
# CGAPE. Status fora dessa lista recebem nota neutra (50).
ORDEM_STATUS_DESEMPENHO = [
    "PARALISADA",
    "NÃO HABILITADA",
    "ESTUDO",
    "CADASTRADA",
    "ELABORAÇÃO DE PROJETO",
    "ENVIADA PARA ANÁLISE",
    "EM COMPLEMENTAÇÃO",
    "COMPLEMENTADA E ENVIADA",
    "AGUARDANDO PUBLICAÇÃO",
    "HABILITADA",
    "AGUARDANDO AUTORIZO",
    "SELECIONADA",
    "À LICITAR",
    "LICITAÇÃO /CONTRATAÇÃO",
    "AGUARDANDO ORDEM DE SERVIÇO",
    "ANDAMENTO",
    "CONCLUÍDA",
    "INAUGURADA",
]
# Os 16 status "em andamento" (tudo antes de Concluída) ficam numa faixa
# mais apertada (0 a 65), enquanto CONCLUÍDA e INAUGURADA dão um salto bem
# maior (85 e 100) — pra pesar mais do que só "mais um passo à frente",
# recompensando de verdade a entrega efetiva da ação.
_STATUS_EM_ANDAMENTO_DESEMPENHO = ORDEM_STATUS_DESEMPENHO[:-2]
_MAPA_SCORE_STATUS_DESEMPENHO = {
    nome: (indice / (len(_STATUS_EM_ANDAMENTO_DESEMPENHO) - 1)) * 65
    for indice, nome in enumerate(_STATUS_EM_ANDAMENTO_DESEMPENHO)
}
_MAPA_SCORE_STATUS_DESEMPENHO["CONCLUÍDA"] = 85.0
_MAPA_SCORE_STATUS_DESEMPENHO["INAUGURADA"] = 100.0


def _score_status_desempenho(status_texto: Any) -> float:
    """Nota 0-100 do status (_MAPA_SCORE_STATUS_DESEMPENHO); desconhecido = 50."""
    return _MAPA_SCORE_STATUS_DESEMPENHO.get(str(status_texto).strip().upper(), 50.0)


# Além de já pontuarem mais alto (ver _MAPA_SCORE_STATUS_DESEMPENHO acima),
# o INVESTIMENTO de ações Concluídas e Inauguradas pesa mais na média
# ponderada da secretaria/executor — Inaugurada pesa ainda mais que
# Concluída, já que é o estágio final da entrega.
_MULTIPLICADOR_PESO_INVESTIMENTO_STATUS = {
    "CONCLUÍDA": 1.5,
    "INAUGURADA": 3.0,
}


def _multiplicador_peso_investimento_status(status_texto: Any) -> float:
    """Quanto o investimento da ação pesa a mais pelo status (Concluída 1,5; Inaugurada 3)."""
    return _MULTIPLICADOR_PESO_INVESTIMENTO_STATUS.get(str(status_texto).strip().upper(), 1.0)


def _score_fase_desempenho(fase_texto: Any) -> float:
    """Nota 0-100 pela posição em ORDEM_FASES; fase desconhecida = 50."""
    # Usa o texto já limpo da fase (não o número extraído do texto bruto,
    # que usa 999 como valor "não reconhecido" e explodiria o cálculo) —
    # ORDEM_FASES vai do pior (Selecionada) pro melhor (Concluída).
    try:
        posicao = ORDEM_FASES.index(str(fase_texto).strip().upper())
        return (posicao / (len(ORDEM_FASES) - 1)) * 100
    except (ValueError, AttributeError):
        return 50.0


def _score_clausula_desempenho(situacao_clausula_texto: Any) -> float:
    """100 sem cláusula ou retirada total, 50 retirada parcial, 0 vigente."""
    # Usa o texto já tratado (SITUACAO_CLAUSULA_SUSPENSIVA), que já
    # distingue "NÃO DEFINIDA" (sem cláusula nenhuma) de uma cláusula
    # ainda vigente — o número bruto (CLAUSULA_SUSPENSIVA_ORDEM) usa o
    # mesmo valor sentinela (999) pros dois casos, o que juntaria errado
    # "sem cláusula" (deveria ser ótimo) com "cláusula vigente" (deveria
    # ser péssimo).
    texto = str(situacao_clausula_texto).strip().upper()
    if texto in ("NÃO DEFINIDA", "", "NAN"):
        return 100.0
    if "RETIRADA TOTAL" in texto:
        return 100.0
    if "RETIRADA PARCIAL" in texto:
        return 50.0
    return 0.0


def _dias_ciclo_desempenho(aviso: Any, emissao_os: Any, prazo_atual: Any) -> int | None:
    """Dias aviso->O.S. + O.S.->previsão (trechos com datas); None se nenhum."""
    # Soma os dois trechos do ciclo (aviso→O.S. e O.S.→previsão de
    # conclusão atual) quando as datas envolvidas existem — usado depois
    # como base pra um ranking relativo entre as ações (não como valor
    # absoluto), já que nem toda ação tem as 3 datas preenchidas.
    dias = 0
    tem_dado = False
    try:
        if pd.notna(aviso) and pd.notna(emissao_os):
            d = (pd.to_datetime(emissao_os) - pd.to_datetime(aviso)).days
            if d >= 0:
                dias += d
                tem_dado = True
    except Exception:
        pass
    try:
        if pd.notna(emissao_os) and pd.notna(prazo_atual):
            d = (pd.to_datetime(prazo_atual) - pd.to_datetime(emissao_os)).days
            if d >= 0:
                dias += d
                tem_dado = True
    except Exception:
        pass
    return dias if tem_dado else None


def _categoria_indice_desempenho(indice: float) -> str:
    """Insatisfatório (<25), Regular (<50), Bom (<75) ou Ótimo."""
    if indice < 25:
        return "Insatisfatório"
    if indice < 50:
        return "Regular"
    if indice < 75:
        return "Bom"
    return "Ótimo"


def _score_quantidade_desempenho(qtd_secretaria: float, qtd_minima: float, qtd_maxima: float) -> float:
    """0 (menos ações na gestão) a 100 (mais ações); 50 se todas iguais."""
    # Quanto mais ações a secretaria tem pra administrar, maior a
    # dificuldade de atingir as metas — por isso mais ações rende nota
    # MAIOR nesse critério (não é "quantidade ruim", é "grau de
    # dificuldade"). Escala relativa: a secretaria com menos ações no
    # recorte atual fica em 0, a com mais ações fica em 100.
    if qtd_maxima <= qtd_minima:
        return 50.0
    return ((qtd_secretaria - qtd_minima) / (qtd_maxima - qtd_minima)) * 100.0


def _score_proporcao_contratado_desempenho(proporcao_secretaria: float, proporcao_minima: float,
                                           proporcao_maxima: float) -> float:
    """0 (menor proporção contratada na gestão) a 100 (maior); 50 se todas iguais."""
    # Proporção = VALOR CONTRATADO da secretaria/executor dividido pelo
    # investimento total da GESTÃO (Estadual ou Federal, nunca as duas
    # juntas). Quanto maior essa proporção, melhor a nota — escala
    # relativa dentro da própria gestão: quem tem a menor proporção fica
    # em 0, quem tem a maior fica em 100.
    if proporcao_maxima <= proporcao_minima:
        return 50.0
    return ((proporcao_secretaria - proporcao_minima) / (proporcao_maxima - proporcao_minima)) * 100.0


def calcular_indice_desempenho_secretarias(df_base: pd.DataFrame,
                                           combos_ativos: set[tuple[str, str]] | None = None,
                                           ) -> list[dict[str, Any]]:
    """Índice por gestão: [{"gestao": ..., "itens": [...]}], itens do melhor ao pior."""
    # Recebe o DataFrame já filtrado (precisa ter FASE_TEXTO, STATUS_TEXTO,
    # SITUACAO_CLAUSULA_SUSPENSIVA, SECRETARIA_LIMPA, EXECUTOR, GESTAO e a
    # coluna _INVESTIMENTO_AJUSTADO já calculadas) e devolve uma lista de
    # grupos — um por GESTÃO (Estadual, depois Federal) — cada um com os
    # itens já ORDENADOS da melhor pra pior. O que é um "item" depende da
    # gestão: na ESTADUAL é uma SECRETARIA; na FEDERAL, uma combinação
    # SECRETARIA | EXECUTOR. A avaliação nunca mistura as duas gestões: tanto o
    # ranking quanto o "grau de dificuldade" da quantidade de ações (ver
    # _score_quantidade_desempenho) são calculados SEPARADAMENTE dentro de
    # cada gestão — comparar um ministério federal com uma secretaria
    # estadual lado a lado não faria sentido.
    #
    # combos_ativos: opcional — um set de tuplas (secretaria, executor)
    # que aparecem no recorte ATUALMENTE FILTRADO do relatório (diferente
    # de df_base, que deve ser sempre a base COMPLETA, sem filtro). Serve
    # só pra marcar visualmente ("esmaecido") os itens que os filtros
    # aplicados nessa geração específica deixariam de fora — o valor do
    # índice em si nunca muda por causa disso, só o sinalizador.
    if df_base.empty:
        return []

    df_calc = df_base.copy()
    df_calc["_SCORE_STATUS"] = df_calc["STATUS_TEXTO"].apply(
        _score_status_desempenho)
    df_calc["_SCORE_FASE"] = df_calc["FASE_TEXTO"].apply(
        _score_fase_desempenho)
    df_calc["_SCORE_CLAUSULA"] = df_calc["SITUACAO_CLAUSULA_SUSPENSIVA"].apply(
        _score_clausula_desempenho)

    df_calc["_DIAS_CICLO"] = df_calc.apply(
        lambda r: _dias_ciclo_desempenho(
            r.get(col_aviso_licitacao), r.get(
                col_emissao_os), r.get(col_prazo_atual)
        ),
        axis=1,
    )
    df_calc["_SCORE_TEMPO"] = 50.0
    mascara_com_dias = df_calc["_DIAS_CICLO"].notna()
    if mascara_com_dias.sum() > 0:
        percentil_ascendente = df_calc.loc[mascara_com_dias, "_DIAS_CICLO"].rank(
            pct=True, ascending=True)
        df_calc.loc[mascara_com_dias, "_SCORE_TEMPO"] = 100.0 - \
            (percentil_ascendente * 100.0)

    pesos = PESOS_INDICE_DESEMPENHO
    df_calc["_INDICE_ACAO"] = (
        df_calc["_SCORE_STATUS"] * pesos["status"]
        + df_calc["_SCORE_FASE"] * pesos["fase"]
        + df_calc["_SCORE_CLAUSULA"] * pesos["clausula"]
        + df_calc["_SCORE_TEMPO"] * pesos["tempo"]
    )
    # Peso de investimento usado na média ponderada — o investimento de
    # ações Concluídas/Inauguradas conta mais (ver
    # _multiplicador_peso_investimento_status), então esse peso EFETIVO é
    # diferente do investimento REAL (que continua sendo o valor mostrado
    # nos cards de resumo, sem multiplicador nenhum).
    df_calc["_PESO_INVESTIMENTO_EFETIVO"] = df_calc["_INVESTIMENTO_AJUSTADO"] * df_calc[
        "STATUS_TEXTO"
    ].apply(_multiplicador_peso_investimento_status)

    # Secretarias presentes no recorte filtrado — usado pelo "esmaecido"
    # da GESTÃO ESTADUAL, onde a unidade avaliada é só a secretaria (não a
    # combinação com o executor).
    secretarias_ativas = (
        {str(sec)
         for sec, _ in combos_ativos} if combos_ativos is not None else None
    )

    grupos_resultado = []
    for gestao in ["GESTÃO ESTADUAL", "GESTÃO FEDERAL"]:
        df_gestao = df_calc[df_calc["GESTAO"] == gestao]
        if df_gestao.empty:
            continue

        # Estadual agrupa só por secretaria; Federal por secretaria +
        # executor (ver CHAVES_AGRUPAMENTO_INDICE_POR_GESTAO). Todas as
        # estatísticas relativas da gestão (mínimo/máximo de quantidade e
        # de proporção de valor contratado) usam a MESMA chave, pra que a
        # comparação seja sempre entre unidades do mesmo tipo.
        chaves_agrupamento = CHAVES_AGRUPAMENTO_INDICE_POR_GESTAO.get(
            gestao, ["SECRETARIA_LIMPA", "EXECUTOR"]
        )

        contagens = df_gestao.groupby(chaves_agrupamento).size()
        qtd_minima = float(contagens.min()) if len(contagens) else 0
        qtd_maxima = float(contagens.max()) if len(contagens) else 0

        # Proporção VALOR CONTRATADO / investimento total DA PRÓPRIA GESTÃO.
        # Antes o denominador era o PAC inteiro, as duas gestões somadas, o
        # que fazia a gestão menor ter proporções sempre pequenas: todas as
        # unidades dela ficavam comprimidas na base da escala por causa do
        # tamanho da outra gestão, e não do que elas de fato contrataram.
        # Com o total da própria gestão como denominador, a proporção passa
        # a medir o peso da unidade dentro do universo em que ela realmente
        # é comparada — o mesmo universo já usado na quantidade de ações e
        # na normalização min/max deste critério.
        investimento_total_gestao = float(
            df_gestao["_INVESTIMENTO_AJUSTADO"].sum())
        soma_contratado_por_grupo = df_gestao.groupby(
            chaves_agrupamento)[col_valor_contratado].sum()
        if investimento_total_gestao > 0:
            proporcoes_contratado = soma_contratado_por_grupo / investimento_total_gestao
        else:
            proporcoes_contratado = soma_contratado_por_grupo * 0.0
        proporcao_minima = float(proporcoes_contratado.min()) if len(
            proporcoes_contratado) else 0.0
        proporcao_maxima = float(proporcoes_contratado.max()) if len(
            proporcoes_contratado) else 0.0

        itens = []
        for chave_grupo, grupo in df_gestao.groupby(chaves_agrupamento):
            # Com uma única chave de agrupamento o pandas pode devolver o
            # valor "cru" em vez de uma tupla — normaliza os dois casos.
            if not isinstance(chave_grupo, tuple):
                chave_grupo = (chave_grupo,)
            secretaria = chave_grupo[0]
            executor = chave_grupo[1] if len(chave_grupo) > 1 else ""
            if not str(secretaria).strip():
                continue
            investimento_real = float(grupo["_INVESTIMENTO_AJUSTADO"].sum())
            peso_efetivo_total = float(
                grupo["_PESO_INVESTIMENTO_EFETIVO"].sum())
            if peso_efetivo_total > 0:
                indice_por_acao = float(
                    (grupo["_INDICE_ACAO"] * grupo["_PESO_INVESTIMENTO_EFETIVO"]
                     ).sum() / peso_efetivo_total
                )
            else:
                indice_por_acao = float(grupo["_INDICE_ACAO"].mean())
            score_quantidade = _score_quantidade_desempenho(
                len(grupo), qtd_minima, qtd_maxima)
            valor_contratado_grupo = float(grupo[col_valor_contratado].sum())
            proporcao_grupo = (
                valor_contratado_grupo /
                investimento_total_gestao if investimento_total_gestao > 0 else 0.0
            )
            score_proporcao_contratado = _score_proporcao_contratado_desempenho(
                proporcao_grupo, proporcao_minima, proporcao_maxima
            )
            indice = (
                indice_por_acao
                + (score_quantidade * pesos["quantidade"])
                + (score_proporcao_contratado * pesos["proporcao_contratado"])
            )
            indice = max(0.0, min(100.0, indice))
            # O rótulo (e a checagem do "esmaecido") acompanha o nível de
            # agrupamento da gestão: só a secretaria na Estadual, a
            # combinação com o executor na Federal.
            if str(executor).strip():
                rotulo = f"{secretaria} | {executor}"
                esmaecido = (
                    combos_ativos is not None
                    and (str(secretaria), str(executor)) not in combos_ativos
                )
            else:
                rotulo = str(secretaria)
                esmaecido = (
                    secretarias_ativas is not None and str(
                        secretaria) not in secretarias_ativas
                )
            itens.append(
                {
                    "secretaria": str(secretaria),
                    "executor": str(executor),
                    "rotulo": rotulo,
                    "indice": round(indice, 1),
                    "categoria": _categoria_indice_desempenho(indice),
                    "qtd": int(len(grupo)),
                    "investimento": investimento_real,
                    "esmaecido": esmaecido,
                    # Peças intermediárias do cálculo, guardadas para o
                    # exemplo passo a passo da página de Metodologia. Não
                    # são usadas em nenhum outro lugar do relatório: o
                    # medidor mostra só o "indice" final.
                    "detalhe_calculo": {
                        "media_status": float((grupo["_SCORE_STATUS"] * grupo["_PESO_INVESTIMENTO_EFETIVO"]).sum() / peso_efetivo_total) if peso_efetivo_total > 0 else float(grupo["_SCORE_STATUS"].mean()),
                        # Abertura da média de Status por status: quantas
                        # ações, que nota cada status vale, e quanto de peso
                        # (investimento efetivo) elas carregam. É com isso
                        # que a página de Metodologia mostra de onde saiu a
                        # média, em vez de apresentá-la como um número dado.
                        "composicao_status": [
                            {
                                "status": str(status_nome),
                                "nota": float(sub["_SCORE_STATUS"].iloc[0]),
                                "qtd": int(len(sub)),
                                "peso": float(sub["_PESO_INVESTIMENTO_EFETIVO"].sum()),
                            }
                            for status_nome, sub in grupo.groupby("STATUS_TEXTO")
                            if len(sub) > 0
                        ],
                        "peso_efetivo_total": peso_efetivo_total,
                        "media_fase": float((grupo["_SCORE_FASE"] * grupo["_PESO_INVESTIMENTO_EFETIVO"]).sum() / peso_efetivo_total) if peso_efetivo_total > 0 else float(grupo["_SCORE_FASE"].mean()),
                        "media_clausula": float((grupo["_SCORE_CLAUSULA"] * grupo["_PESO_INVESTIMENTO_EFETIVO"]).sum() / peso_efetivo_total) if peso_efetivo_total > 0 else float(grupo["_SCORE_CLAUSULA"].mean()),
                        "media_tempo": float((grupo["_SCORE_TEMPO"] * grupo["_PESO_INVESTIMENTO_EFETIVO"]).sum() / peso_efetivo_total) if peso_efetivo_total > 0 else float(grupo["_SCORE_TEMPO"].mean()),
                        "indice_por_acao": indice_por_acao,
                        "score_quantidade": score_quantidade,
                        "score_proporcao": score_proporcao_contratado,
                        "qtd_minima": qtd_minima,
                        "qtd_maxima": qtd_maxima,
                        "valor_contratado": valor_contratado_grupo,
                        "investimento_gestao": investimento_total_gestao,
                        "proporcao": proporcao_grupo,
                        "proporcao_minima": proporcao_minima,
                        "proporcao_maxima": proporcao_maxima,
                    },
                }
            )
        itens.sort(key=lambda x: x["indice"], reverse=True)
        grupos_resultado.append({"gestao": gestao, "itens": itens})

    return grupos_resultado


def _indice_desempenho_por_secretaria(grupos: list[dict[str, Any]],
                                      ) -> dict[tuple[str, str], tuple[float, str]]:
    """(gestão, secretaria) -> (índice, categoria); na Federal, média ponderada dos executores."""
    # Achata os grupos do Índice de Desempenho num mapa
    # (gestão, secretaria) -> (índice, categoria), para o cabeçalho de cada
    # secretaria no Detalhamento Analítico.
    #
    # Na Estadual a unidade avaliada já é a própria secretaria, então a
    # correspondência é direta. Na Federal a unidade é SECRETARIA |
    # EXECUTOR: a mesma secretaria tem um índice por executor, e o
    # cabeçalho do detalhamento não separa por executor. Nesse caso o
    # medidor mostra a MÉDIA dos índices dos executores, ponderada pelo
    # investimento de cada um — é um resumo, não um índice recalculado para
    # a secretaria inteira. Quem precisa ver executor por executor continua
    # tendo a página do Índice de Desempenho.
    mapa = {}
    for grupo in grupos:
        por_secretaria = {}
        for item in grupo["itens"]:
            por_secretaria.setdefault(
                str(item["secretaria"]).strip(), []).append(item)
        for secretaria, itens in por_secretaria.items():
            pesos = [max(0.0, float(item.get("investimento") or 0.0))
                     for item in itens]
            total_peso = sum(pesos)
            if total_peso > 0:
                indice = sum(i["indice"] * p for i,
                             p in zip(itens, pesos)) / total_peso
            else:
                # Todas as unidades com investimento zerado: média simples,
                # já que a ponderação não teria como distinguir uma da outra.
                indice = sum(i["indice"] for i in itens) / len(itens)
            mapa[(str(grupo["gestao"]).strip(), secretaria)] = (
                round(indice, 1),
                _categoria_indice_desempenho(indice),
            )
    return mapa

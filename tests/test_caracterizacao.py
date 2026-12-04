"""Testes de CARACTERIZAÇÃO (Lote 3 da revisão, 04/12/2026).

Travam o resultado ATUAL das funções que a refatoração tira do arquivo
principal (datas, limpeza de textos, índice de desempenho). Os valores de
referência (tests/esperado_caracterizacao.json) foram gravados pelo código
de ANTES da refatoração, com as entradas fixas de calcular() abaixo
(_baseline/gerar_caracterizacao.py) — e não podem mudar com ela.
"""
import datetime as dt
import json
import os
import unittest

import numpy as np
import pandas as pd

from tests import apoio

ARQUIVO_ESPERADO = os.path.join(os.path.dirname(__file__), "esperado_caracterizacao.json")
HOJE = dt.datetime(2026, 12, 4, 10, 0)


def _arred(x):
    if isinstance(x, float):
        return round(x, 6)
    if isinstance(x, dict):
        return {str(k): _arred(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [_arred(v) for v in x]
    return x


def calcular(pac):
    """Resultados das funções para entradas fixas (pac = módulo principal)."""
    datas = [pd.Timestamp("2026-02-10"), pd.Timestamp("2026-12-31"), pd.Timestamp("2027-06-30"),
             pd.Timestamp("2027-07-01"), pd.Timestamp("2028-03-01"), pd.Timestamp("2024-05-05"), pd.NaT, None,
             "a definir"]
    casos = {
        "trimestre": [pac.calcular_trimestre(d, HOJE) for d in datas],
        "semestre": [pac.calcular_semestre_prazo(d, HOJE) for d in datas],
        "rotulos_semestre": list(pac.rotulos_prazo_semestre(HOJE)),
        "ordenar_trimestre": [pac.ordenar_trimestre(r) for r in ["A definir", "1ºTri/26", "4ºTri/27", "2028", "xx"]],
        "formatar_prazo": [pac.formatar_prazo(d) for d in datas],
        "prazo_fase_vencido": [pac.prazo_fase_vencido(t, s, HOJE.date()) for t, s in
                               [("03/12/26", "ANDAMENTO"), ("05/12/2026", "ANDAMENTO"), ("03/12/26", "CONCLUÍDA"),
                                ("A DEFINIR", ""), ("31/02/26", ""), ("", None)]],
        "limpar_executor": [pac.limpar_executor(v) for v in ["01 - GOV BA - SEINFRA", "  CONDER ", float("nan"), "X - Y"]],
        "remover_acentos": [pac.remover_acentos(v) for v in ["Água Fria", "AÇÃO", float("nan"), 12]],
        "normalizar_item": [pac.normalizar_item(v) for v in [12.0, 12.5, "  7 ", None, np.int64(3), float("nan")]],
        "termo": [pac.classificar_termo_compromisso(v) for v in ["TC 123", "", "-", "0", "nan", float("nan"), 0, 55]],
        "ordem_clausula": [pac.extrair_ordem_clausula_suspensiva(v) for v in ["01 - Retirada Total", "x", float("nan")]],
        "tratar_clausula": [pac.tratar_clausula_suspensiva(v) for v in ["01 - Retirada Total", "", float("nan"), "Vigente", "03 -"]],
        "ordem_status": [pac.extrair_ordem_status(v) for v in ["03 - ANDAMENTO", "ANDAMENTO", float("nan")]],
        "status": [pac.limpar_texto_status(v) for v in ["03 - ANDAMENTO", "ANDAMENTO", float("nan"), "", "05 -"]],
        "sem_prefixo": [pac.sem_prefixo_numerico(v) for v in ["03 - ANDAMENTO", "", "07-X"]],
        "ordem_fase": [pac.extrair_ordem_fase(v) for v in ["F2 - LICITAÇÃO", "f 3-x", "LICITAÇÃO", float("nan")]],
        "fase": [pac.limpar_texto_fase(v) for v in ["F2 - LICITAÇÃO", "F1 - CAPTAÇÃO DE RECURSO", float("nan"), "SELECIONADA"]],
        "percentual": [pac.formatar_percentual(v) for v in [12.5, 0, 100, float("nan"), "45%", "45", ""]],
        "score_status": [pac._score_status_desempenho(s) for s in ["ANDAMENTO", "INAUGURADA", "CONCLUÍDA", "XYZ", "ESTUDO"]],
        "score_fase": [pac._score_fase_desempenho(s) for s in ["SELECIONADA", "LICITAÇÃO", "EXECUÇÃO DO OBJETO", "CONCLUÍDA", "?"]],
        "score_clausula": [pac._score_clausula_desempenho(s) for s in ["NÃO DEFINIDA", "Retirada Total", "retirada parcial", "Vigente"]],
        "dias_ciclo": [pac._dias_ciclo_desempenho(a, b, c) for a, b, c in [
            (pd.Timestamp("2026-01-01"), pd.Timestamp("2026-03-01"), pd.Timestamp("2026-12-01")),
            (pd.NaT, pd.Timestamp("2026-03-01"), pd.Timestamp("2026-12-01")),
            (pd.Timestamp("2026-05-01"), pd.Timestamp("2026-03-01"), pd.NaT), (None, None, None)]],
        "categoria": [pac._categoria_indice_desempenho(v) for v in [0, 24.9, 25, 49.9, 50, 74.9, 75, 100]],
    }
    # índice de desempenho numa base sintética pequena
    linhas = [
        ("GESTÃO ESTADUAL", "SEINFRA", "CONDER", "ANDAMENTO", "EXECUÇÃO DO OBJETO", "NÃO DEFINIDA", "2026-01-10", "2026-03-01", "2027-01-01", 5e6, 6e6),
        ("GESTÃO ESTADUAL", "SEINFRA", "DERBA", "INAUGURADA", "CONCLUÍDA", "Retirada Total", "2025-01-10", "2025-02-01", "2026-01-01", 2e6, 2e6),
        ("GESTÃO ESTADUAL", "SESAB", "SESAB", "SELECIONADA", "SELECIONADA", "Vigente", None, None, None, 0, 9e6),
        ("GESTÃO ESTADUAL", "SESAB", "SESAB", "LICITAÇÃO /CONTRATAÇÃO", "LICITAÇÃO", "Retirada Parcial", "2026-06-01", None, None, 0, 1e6),
        ("GESTÃO ESTADUAL", "SEC", "SEC", "CONCLUÍDA", "CONCLUÍDA", "NÃO DEFINIDA", "2025-03-01", "2025-05-01", "2025-12-01", 3e6, 3e6),
        ("GESTÃO FEDERAL", "MCIDADES", "CONDER", "HABILITADA", "SELECIONADA", "NÃO DEFINIDA", None, None, None, 0, 4e6),
        ("GESTÃO FEDERAL", "MCIDADES", "EMBASA", "ANDAMENTO", "EXECUÇÃO DO OBJETO", "Vigente", "2026-02-01", "2026-04-01", "2027-06-01", 7e6, 7e6),
        ("GESTÃO FEDERAL", "MSAUDE", "SESAB", "ESTUDO", "SELECIONADA", "NÃO DEFINIDA", None, None, None, 0, 0),
    ]
    ts = lambda v: pd.Timestamp(v) if v else pd.NaT  # noqa: E731
    df = pd.DataFrame([{
        "GESTAO": g, "SECRETARIA_LIMPA": s, "EXECUTOR": e, "STATUS_TEXTO": st, "FASE_TEXTO": f,
        "SITUACAO_CLAUSULA_SUSPENSIVA": cl, pac.col_aviso_licitacao: ts(a), pac.col_emissao_os: ts(o),
        pac.col_prazo_atual: ts(p), pac.col_valor_contratado: float(vc), "_INVESTIMENTO_AJUSTADO": float(inv),
    } for g, s, e, st, f, cl, a, o, p, vc, inv in linhas])
    indice = pac.calcular_indice_desempenho_secretarias(
        df, combos_ativos={("SEINFRA", "CONDER"), ("MCIDADES", "EMBASA")})
    casos["indice"] = indice
    casos["indice_por_secretaria"] = {f"{k[0]}|{k[1]}": v for k, v in
                                      pac._indice_desempenho_por_secretaria(indice).items()}
    # ida e volta pelo JSON: mesma forma do arquivo de referência (tuplas viram listas)
    return json.loads(json.dumps(_arred(casos), ensure_ascii=False, default=str))


class Caracterizacao(unittest.TestCase):
    def test_resultados_iguais_aos_de_antes_da_refatoracao(self):
        with open(ARQUIVO_ESPERADO, encoding="utf-8") as f:
            esperado = json.load(f)
        atual = calcular(apoio.pac())
        self.assertEqual(sorted(atual), sorted(esperado))
        for chave in esperado:
            with self.subTest(chave):
                self.assertEqual(atual[chave], esperado[chave])


if __name__ == "__main__":
    unittest.main()

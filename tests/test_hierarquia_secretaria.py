# -*- coding: utf-8 -*-
"""Secretaria do MONITORAMENTO: só a coluna "Secretaria" da base, vazio =
"NÃO INFORMADA" (pedido do usuário em 19/12/2026; o de-para foi abandonado)."""
import unittest

import pandas as pd

import hierarquia_secretaria as hier
import importar_cronograma


class TestSecretariaDaBase(unittest.TestCase):
    def test_usa_a_coluna_e_vazio_vira_nao_informada(self):
        df = pd.DataFrame({"Executor": ["CONDER", "SEINFRA", "CAR", "SSP"],
                           "Secretaria": ["SEADES", " seinfra ", None, ""]})
        self.assertEqual(hier.secretaria_da_base(df).tolist(),
                         ["SEADES", "SEINFRA", hier.NAO_INFORMADA, hier.NAO_INFORMADA])

    def test_ignora_o_executor(self):
        # sem de-para: Executor e Eixo não decidem mais nada
        df = pd.DataFrame({"Executor": ["SEC"], "Eixo": ["Educação"], "Secretaria": [None]})
        self.assertEqual(hier.secretaria_da_base(df).tolist(), [hier.NAO_INFORMADA])

    def test_planilha_sem_a_coluna(self):
        df = pd.DataFrame({"Executor": ["SEC", "CONDER"]})
        self.assertIsNone(hier.coluna_secretaria(df))
        self.assertEqual(hier.secretaria_da_base(df).tolist(), [hier.NAO_INFORMADA] * 2)

    def test_nunca_nan(self):
        df = pd.DataFrame({"SECRETARIA": [float("nan"), "nan", "SSP"]}, dtype=object)
        self.assertEqual(hier.secretaria_da_base(df).tolist(), [hier.NAO_INFORMADA, hier.NAO_INFORMADA, "SSP"])

    def test_importador_grava_a_coluna(self):
        cab, linhas = importar_cronograma.montar_linhas([{"SECRETARIA": "SEINFRA", "RESPONSAVEL_INFORMACAO": "COAPI_II",
                                                          "CODIGO_ITEM": 1}])
        self.assertEqual(cab[-1], "Secretaria")
        self.assertEqual(linhas[0][-1], "SEINFRA")


if __name__ == "__main__":
    unittest.main()

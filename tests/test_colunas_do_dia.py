"""Item 3 da revisão: colunas que dependem do dia acompanham a data atual.

Teste escrito antes da correção (revisão de 04/12/2026)."""
import datetime as dt
import glob
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

from tests import apoio

RAIZ = apoio.RAIZ

class ColunasDoDia(unittest.TestCase):
    def test_semestre_e_trimestre_acompanham_a_data_atual(self):
        pac = apoio.pac()
        um_ano_depois = pac.agora_bahia() + dt.timedelta(days=366)
        import relogio
        with mock.patch.object(relogio, "agora_bahia", return_value=um_ano_depois):
            filtros = {k: [] for k in ("GESTAO", "EIXO", "STATUS", "FASE", "ORGAO", "EXECUTOR", "OBJETO",
                                       "MUNICIPIO", "FONTE", "CLAUSULA_SUSPENSIVA", "TERMO_COMPROMISSO",
                                       "OBRA_NAO_INICIADA")}
            df = pac._filtrar_dataframe(filtros)
            rotulos = set(pac.rotulos_prazo_semestre())
            self.assertTrue(set(df["PRAZO_SEMESTRE"].unique()) <= rotulos,
                            (set(df["PRAZO_SEMESTRE"].unique()), rotulos))
            esperado = df[pac.col_prazo].apply(pac.calcular_trimestre)
            self.assertTrue((df["PRAZO_TRIMESTRE"] == esperado).all())
        # de volta ao dia de hoje, a base volta a ser a de hoje
        df = pac._filtrar_dataframe(filtros)
        self.assertTrue(set(df["PRAZO_SEMESTRE"].unique()) <= set(pac.rotulos_prazo_semestre()))


if __name__ == "__main__":
    unittest.main()

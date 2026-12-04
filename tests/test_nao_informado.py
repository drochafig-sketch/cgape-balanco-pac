"""Item 4 da revisão: Status/Fase em branco -> "NÃO INFORMADO" (decisão do usuário).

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

class TextoVazio(unittest.TestCase):
    def test_status_e_fase_vazios_viram_nao_informado(self):
        pac = apoio.pac()
        for vazio in (float("nan"), None, "", "   "):
            self.assertEqual(pac.limpar_texto_status(vazio), "NÃO INFORMADO", repr(vazio))
            self.assertEqual(pac.limpar_texto_fase(vazio), "NÃO INFORMADO", repr(vazio))
        # o que já funcionava continua igual
        self.assertEqual(pac.limpar_texto_status("03 - ANDAMENTO"), "ANDAMENTO")
        self.assertEqual(pac.limpar_texto_fase("F2 - LICITAÇÃO"), "LICITAÇÃO")
        self.assertEqual(pac.limpar_texto_fase("F1 - CAPTAÇÃO DE RECURSO"), "SELECIONADA")

    def test_ficha_cadastral_mantem_clausula_vazia_em_branco(self):
        # a regra "NÃO INFORMADO" vale para STATUS/FASE; a Ficha só tira o
        # número da frente da cláusula e deixa o campo vazio como está
        pac = apoio.pac()
        linha = pac.df_original.iloc[0].copy()
        linha[pac.col_clausula_suspensiva] = float("nan")
        self.assertEqual(pac._montar_dados_ficha_acao(linha)["clausula_suspensiva"], "")
        linha[pac.col_clausula_suspensiva] = "01 - Retirada Total"
        self.assertEqual(pac._montar_dados_ficha_acao(linha)["clausula_suspensiva"], "Retirada Total")


if __name__ == "__main__":
    unittest.main()

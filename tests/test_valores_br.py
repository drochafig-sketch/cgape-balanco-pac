"""Item 5 da revisão: valores no formato brasileiro (conversoes.numero_br).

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

CASOS_VALOR = [
    ("1.234", 1234.0), ("1.234.567", 1234567.0), ("R$ 1.234.567", 1234567.0),
    ("R$ 1.234,56", 1234.56), ("R$\xa012.752.146,77", 12752146.77), ("12,5", 12.5),
    ("1234.56", 1234.56), ("1.5", 1.5), (1500, 1500.0), (12.5, 12.5), (None, 0.0), ("", 0.0),
    ("abc", 0.0),
]


class ValoresFormatoBrasileiro(unittest.TestCase):
    def test_converter_valor_do_pac(self):
        pac = apoio.pac()
        for entrada, esperado in CASOS_VALOR:
            self.assertAlmostEqual(pac.converter_valor(entrada), esperado, places=6, msg=repr(entrada))

    def test_numero_do_monitoramento(self):
        import resumo_acoes
        for entrada, esperado in CASOS_VALOR:
            self.assertAlmostEqual(resumo_acoes._ra_numero(entrada), esperado, places=6, msg=repr(entrada))

    def test_valor_nao_convertido_fica_registrado_no_log(self):
        import conversoes
        with self.assertLogs("cgape", level="WARNING"):
            self.assertEqual(conversoes.numero_br("R$ doze mil"), 0.0)


if __name__ == "__main__":
    unittest.main()

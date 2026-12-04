"""Item 1 da revisão: planilha PAC ausente -> aviso amigável, não traceback.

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

class PlanilhaAusente(unittest.TestCase):
    def test_mensagem_amigavel_quando_planilha_nao_existe(self):
        pasta = tempfile.mkdtemp(prefix="cgape_sem_planilha_")
        try:
            for fonte in glob.glob(os.path.join(RAIZ, "*.ttf")):
                shutil.copy(fonte, pasta)
            amb = dict(os.environ, PAC_WEB_MODE="1", CGAPE_PASTA=pasta, PYTHONIOENCODING="utf-8")
            r = subprocess.run([sys.executable, apoio.ARQUIVO_PRINCIPAL], cwd=RAIZ, env=amb,
                               capture_output=True, text=True, encoding="utf-8", timeout=300)
        finally:
            shutil.rmtree(pasta, ignore_errors=True)
        self.assertEqual(r.returncode, 1, r.stderr[-2000:])
        self.assertIn("Planilha não encontrada", r.stderr)
        self.assertNotIn("Traceback", r.stderr)


if __name__ == "__main__":
    unittest.main()

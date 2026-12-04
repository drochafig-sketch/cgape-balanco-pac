"""Lote 2 da revisão (04/12/2026): erros que eram engolidos em silêncio
passam a ficar registrados no log "cgape", sem mudar o comportamento."""
import os
import tempfile
import unittest
from unittest import mock

from tests import apoio  # noqa: F401


class ErrosRegistrados(unittest.TestCase):
    def test_historico_do_controle_de_prazos_que_falha_fica_no_log(self):
        import controle_prazos
        with mock.patch.object(controle_prazos, "_pasta_dados", return_value=os.path.join(
                tempfile.gettempdir(), "nao", "existe", "pasta")):
            with self.assertLogs("cgape", level="WARNING"):
                controle_prazos._registrar_historico("teste", "usuario", 1, None, {"id": 1})

    def test_backup_de_usuarios_que_falha_fica_no_log(self):
        import acesso
        # nada é gravado de verdade: a cópia falha de propósito
        with mock.patch("shutil.copy2", side_effect=OSError("disco cheio")), \
             mock.patch("os.makedirs"), mock.patch("os.path.isfile", return_value=True):
            with self.assertLogs("cgape", level="WARNING"):
                acesso._backup()

    def test_log_grava_em_arquivo(self):
        import registro
        self.assertTrue(any(getattr(h, "baseFilename", "").endswith("cgape.log") for h in registro.log.handlers))


if __name__ == "__main__":
    unittest.main()

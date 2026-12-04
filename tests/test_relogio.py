"""Item 2 da revisão: "hoje" e "agora" sempre no horário da Bahia (relogio.py).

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

class HojeNaBahia(unittest.TestCase):
    def test_relogio_converte_utc_para_bahia(self):
        import relogio
        utc = dt.datetime(2026, 12, 5, 1, 30, tzinfo=dt.timezone.utc)   # 22h30 de 04/12 na Bahia
        self.assertEqual(relogio.agora_bahia(utc), dt.datetime(2026, 12, 4, 22, 30))
        self.assertEqual(relogio.hoje_bahia(utc), dt.date(2026, 12, 4))

    def test_relatorio_prazos_usa_hoje_da_bahia(self):
        import relogio
        import relatorio_prazos
        with mock.patch.object(relogio, "hoje_bahia", return_value=dt.date(2030, 1, 10)):
            linhas = relatorio_prazos.preparar([{"id": 1, "descricao": "x", "data_prazo": "2030-01-09"}])
        self.assertEqual(linhas[0]["situacao"], "1 dia de atraso")

    def test_relatorio_prazos_gerado_em_hora_da_bahia(self):
        import relogio
        import relatorio_prazos
        fixo = dt.datetime(2030, 1, 10, 22, 15)
        with mock.patch.object(relogio, "agora_bahia", return_value=fixo):
            self.assertIn("10-01-2030 22h15", relatorio_prazos.nome_arquivo("pdf"))

    def test_acesso_usa_hora_da_bahia(self):
        import relogio
        import acesso
        fixo = dt.datetime(2030, 1, 10, 22, 15)
        with mock.patch.object(relogio, "agora_bahia", return_value=fixo):
            self.assertEqual(acesso._agora(), fixo)

    def test_nenhum_modulo_usa_relogio_da_maquina_para_hoje(self):
        # Todos os módulos do programa (no modo web o servidor roda em UTC).
        # Fora: relogio.py (é onde a conta mora) e os scripts de linha de
        # comando rodados à mão/pelo vigia, que só registram a hora local.
        fora = {"relogio.py", "importar_cronograma.py", "doe_analisar.py"}
        # reserva dentro de except, caso o próprio relogio falhe
        permitido = {("CGAPE - BALANÇO PAC.py", "return date.today()")}
        achados = []
        for caminho in sorted(glob.glob(os.path.join(RAIZ, "*.py"))):
            nome = os.path.basename(caminho)
            if nome in fora:
                continue
            for n, linha in enumerate(open(caminho, encoding="utf-8"), 1):
                codigo = linha.split("#", 1)[0].strip()
                if ("datetime.now()" in codigo or "date.today()" in codigo) \
                        and (nome, codigo) not in permitido:
                    achados.append(f"{nome}:{n}")
        self.assertFalse(achados, "relógio da máquina em vez de relogio.py: " + ", ".join(achados))


if __name__ == "__main__":
    unittest.main()

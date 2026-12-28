"""ATUALIZAR DOE sem lacuna (28/12/2026): o botão olhava só os últimos 7 dias
a partir de hoje. Com o botão parado de 04/12 a 23/12, o clique de 23/12
baixou 17-23/12 e os diários de 05 a 16/12 nunca entraram. Agora, além dos
últimos 7 dias, consulta todo dia dos últimos DIAS_MAXIMO sem diário na pasta."""
import json
import os
import shutil
import tempfile
import unittest
from datetime import date, timedelta
from unittest import mock

import doe_monitor

HOJE = date(2026, 12, 28)


class TesteDoeLacuna(unittest.TestCase):
    def setUp(self):
        self.pasta = tempfile.mkdtemp(prefix="cgape_doe_")
        self.consultados = []

    def tearDown(self):
        shutil.rmtree(self.pasta, ignore_errors=True)

    def _gravar(self, dia, sup=False):
        nome = f"doe_{dia.isoformat()}{'_suplemento' if sup else ''}_completo.md"
        with open(os.path.join(self.pasta, nome), "w", encoding="utf-8") as f:
            f.write("<mark>SECRETARIA</mark>\n")

    def _periodo(self, ini, fim):
        return [ini + timedelta(n) for n in range((fim - ini).days + 1)]

    def _atualizar(self, dias=None):
        def texto(url):
            self.consultados.append(date.fromisoformat(url.rsplit("/", 1)[1]))
            return json.dumps({"itens": []})
        with mock.patch.object(doe_monitor, "pasta_doe", return_value=self.pasta), \
                mock.patch.object(doe_monitor, "_doe_texto", side_effect=texto), \
                mock.patch.object(doe_monitor, "analisar"), \
                mock.patch.object(doe_monitor, "carregar", return_value=None), \
                mock.patch.object(doe_monitor.relogio, "hoje_bahia", return_value=HOJE):
            return doe_monitor.api_atualizar(dias)

    def test_lacuna_no_meio_e_consultada(self):
        # situação real de 28/12: diários até 04/12, nada de 05 a 16/12, e de 17 a 24/12
        for d in self._periodo(date(2026, 11, 25), date(2026, 12, 4)):
            self._gravar(d)
        for d in self._periodo(date(2026, 12, 17), date(2026, 12, 24)):
            self._gravar(d)
        self._gravar(date(2026, 12, 18), sup=True)
        self._atualizar()
        self.assertEqual(self.consultados, sorted(self.consultados))
        for d in self._periodo(date(2026, 12, 5), date(2026, 12, 16)):
            self.assertIn(d, self.consultados)
        for d in self._periodo(date(2026, 12, 22), HOJE):   # últimos 7 dias, sempre
            self.assertIn(d, self.consultados)
        for d in (date(2026, 12, 4), date(2026, 12, 17), date(2026, 12, 21)):
            self.assertNotIn(d, self.consultados)

    def test_pasta_em_dia_continua_olhando_7_dias(self):
        for d in self._periodo(HOJE - timedelta(40), HOJE - timedelta(1)):
            self._gravar(d)
        self._atualizar()
        self.assertEqual(self.consultados, self._periodo(HOJE - timedelta(6), HOJE))

    def test_nunca_passa_do_teto(self):
        self._gravar(date(2026, 10, 1))
        self._atualizar()
        self.assertEqual(len(self.consultados), doe_monitor.DIAS_MAXIMO)
        self.assertEqual(self.consultados[0], HOJE - timedelta(doe_monitor.DIAS_MAXIMO - 1))

    def test_pasta_vazia_usa_7_dias(self):
        self._atualizar()
        self.assertEqual(len(self.consultados), doe_monitor.DIAS_ATUALIZAR)

    def test_dias_explicito_continua_valendo(self):
        self._gravar(date(2026, 12, 4))
        self._atualizar(dias=3)
        self.assertEqual(self.consultados, self._periodo(HOJE - timedelta(2), HOJE))


if __name__ == "__main__":
    unittest.main()

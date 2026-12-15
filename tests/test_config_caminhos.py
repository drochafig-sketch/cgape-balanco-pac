"""Lote 2 da revisão (04/12/2026): caminhos de rede centralizados em
config.py. Teste de caracterização: os caminhos usados por cada módulo
continuam EXATAMENTE os mesmos (nesta máquina, com o X: mapeado)."""
import os
import unittest
from unittest import mock

from tests import apoio  # noqa: F401  (põe a raiz do projeto no sys.path)

ANTIGOS = {
    "acesso": r"X:\COAPI\NOTAS TÉCNICAS COAPI\2024-2026\PANORAMA\2026\SISTEMA CGAPE",
    "doe": r"X:\COAPI\NOTAS TÉCNICAS COAPI\2024-2026\PANORAMA\2026\DOE",
    "prazos": r"X:\COAPI 2\2026\19. APRESENTAÇÃO GABINETE - PAUTAS REUNIÕES",
    "prisional": r"X:\COAPI 2\2026\20. SISTEMA PRISIONAL\GRÁFICOS - SISTEMA PRISIONAL",
    "seap": r"X:\COAPI 2\2026\20. SISTEMA PRISIONAL\SEAP\RELATÓRIOS  ESTATÍSTICOS",
}


class CaminhosIguais(unittest.TestCase):
    @unittest.skipUnless(os.path.isdir("X:\\"), "precisa do X: mapeado")
    def test_modulos_usam_os_mesmos_caminhos(self):
        import acesso
        import baixar_relatorio_seap
        import controle_prazos
        import doe_monitor
        import preencher_fluxo_seap
        import sistema_prisional
        self.assertEqual(acesso.PASTA_PADRAO, ANTIGOS["acesso"])
        self.assertEqual(doe_monitor.PASTA_PADRAO, ANTIGOS["doe"])
        self.assertEqual(os.path.dirname(controle_prazos.CAMINHO_ORIGEM_PADRAO), ANTIGOS["prazos"])
        self.assertEqual(sistema_prisional.PASTA_PADRAO, ANTIGOS["prisional"])
        self.assertEqual(baixar_relatorio_seap.PASTA_PADRAO, ANTIGOS["seap"])
        self.assertEqual(preencher_fluxo_seap.PASTA_PDF_PADRAO, ANTIGOS["seap"])

    def test_na_rede_troca_x_pelo_servidor_quando_x_nao_existe(self):
        import config
        existe = {r"\\tuba\Coapi\COAPI 2\pasta"}
        with mock.patch("os.path.exists", side_effect=lambda p: p in existe):
            self.assertEqual(config.na_rede(r"X:\COAPI 2\pasta"), r"\\tuba\Coapi\COAPI 2\pasta")
            # nem X: nem servidor: devolve o original (o erro aparece onde for usado)
            self.assertEqual(config.na_rede(r"X:\outra"), r"X:\outra")
            self.assertEqual(config.na_rede(r"C:\local"), r"C:\local")

    def test_na_rede_usa_o_servidor_de_onde_o_programa_foi_aberto(self):
        # VPN: sem X: e sem o nome "tuba"; o servidor só responde pelo IP (15/12/2026)
        import config
        existe = {r"\\192.0.2.1\Coapi\COAPI 2\pasta"}
        with mock.patch("os.path.exists", side_effect=lambda p: p in existe):
            for origem, esperado in (
                    (r"\\192.0.2.1\Coapi\COAPI\venv", r"\\192.0.2.1\Coapi\COAPI 2\pasta"),
                    (r"\\192.0.2.1\Outro\venv", r"X:\COAPI 2\pasta"),   # outro compartilhamento
                    (r"C:\projeto\Coapi", r"X:\COAPI 2\pasta"),
                    ("", r"X:\COAPI 2\pasta")):
                with mock.patch.dict(os.environ, {"CGAPE_PASTA": origem}):
                    self.assertEqual(config.na_rede(r"X:\COAPI 2\pasta"), esperado, origem)

    def test_grafico_de_fluxo_nao_depende_dos_dados_dos_prazos(self):
        import controle_prazos
        with mock.patch.object(controle_prazos, "_carregar", side_effect=FileNotFoundError("sem rede")):
            r = controle_prazos.api_dados(pode_editar=True, pode_prisional=True)
            self.assertFalse(r["ok"])
            self.assertTrue(r["pode_prisional"])
            self.assertFalse(controle_prazos.api_dados()["pode_prisional"])


if __name__ == "__main__":
    unittest.main()

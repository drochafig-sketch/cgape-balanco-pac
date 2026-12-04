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


if __name__ == "__main__":
    unittest.main()

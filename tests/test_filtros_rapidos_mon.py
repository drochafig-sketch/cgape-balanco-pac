# -*- coding: utf-8 -*-
"""Testes dos botões de filtro rápido por Secretaria (Executor/Objeto) no dash do Monitoramento."""
import os
import unittest

from tests import apoio  # noqa: F401
import resumo_acoes


class TesteFiltrosRapidosMonitoramento(unittest.TestCase):
    def test_html_e_css_filtros_rapidos_no_resumo_acoes(self):
        html_ra = resumo_acoes.HTML_JANELA
        for marcador in (
            'id="raFiltrosRapidosLinha"',
            'id="ra-filtros-rapidos"',
            'id="ra-secretaria-filtro"',
            'id="ra-separador-executor"',
            'id="ra-executor-filtro"',
            'id="ra-separador-objeto"',
            'id="ra-objeto-filtro"',
            ".ra-filtros-rapidos-linha",
            "#ra-filtros-rapidos .dash-secretaria-pill.ativo",
            "#ra-filtros-rapidos .dash-separador-executor",
        ):
            self.assertIn(marcador, html_ra, f"Marcador '{marcador}' ausente em resumo_acoes.HTML_JANELA")

    def test_funcoes_e_sincronizacao_no_painel_principal(self):
        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(raiz, "CGAPE - BALANÇO PAC.py"), encoding="utf-8") as f:
            src = f.read()

        for marcador in (
            "function monMontarFiltroSecretariaDash()",
            "function monMontarFiltroExecutorDash()",
            "function monMontarFiltroObjetoDash()",
            "window.monMontarFiltroSecretariaDash = monMontarFiltroSecretariaDash;",
            "#ra-overlay.topo-compacto .ra-filtros-rapidos-linha",
        ):
            self.assertIn(marcador, src, f"Trecho '{marcador}' ausente em CGAPE - BALANÇO PAC.py")

        # Deve ser chamado em monAtualizarDisponibilidade, mostrarDashDaBaseAtiva e monCarregar
        self.assertGreaterEqual(src.count("monMontarFiltroSecretariaDash();"), 3)
        self.assertIn("monMontarFiltroSecretariaDash();\n    posicionarFabFiltros();", src)


if __name__ == "__main__":
    unittest.main()

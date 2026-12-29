"""DOE em janela própria do Windows no programa de desktop (29/12/2026).

Pedido do usuário: abrir o DOE numa janela independente, para deixá-lo numa
tela secundária e continuar usando o resto do programa.
"""
import os
import unittest

import doe_monitor

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class TestDoeJanelaPropria(unittest.TestCase):
    def test_pagina_propria_abre_o_doe_sozinha(self):
        pagina = doe_monitor.pagina_janela_propria()
        self.assertTrue(pagina.lstrip().startswith("<!DOCTYPE html>"))
        self.assertIn("window.DOE_JANELA_PROPRIA = true", pagina)
        self.assertIn('id="doe-overlay"', pagina)
        self.assertIn("cgapeTemaV2", pagina)          # mesmo tema do programa
        self.assertIn("--cor-card", pagina)            # cores definidas na própria página
        self.assertIn("window.doeAbrir()", pagina)

    def test_desktop_pede_janela_propria_e_web_continua_embutido(self):
        js = doe_monitor.HTML_JANELA
        self.assertIn('api("doe_janela_abrir")', js)
        self.assertIn('api("doe_janela_fechar")', js)
        self.assertIn("window.PAC_MODO_WEB", js)

    def test_janela_propria_espera_a_ponte_do_desktop(self):
        # 29/12/2026: a janela própria pedia os dados antes do pywebview
        # existir e caía no fetch do site ("<!DOCTYPE ... is not valid JSON").
        js = doe_monitor.HTML_JANELA
        self.assertIn("window.DOE_JANELA_PROPRIA && !(window.pywebview && window.pywebview.api)", js)

    def test_api_desktop_tem_os_metodos(self):
        with open(os.path.join(RAIZ, "CGAPE - BALANÇO PAC.py"), encoding="utf-8") as f:
            fonte = f.read()
        self.assertIn("def doe_janela_abrir(self):", fonte)
        self.assertIn("def doe_janela_fechar(self):", fonte)


if __name__ == "__main__":
    unittest.main()

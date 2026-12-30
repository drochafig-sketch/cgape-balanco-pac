"""Janela dos cards mais larga e com 4 colunas em telas 16:9 — 30/12/2026.

Pedido do usuário: aumentar a largura da janela dos cards (PAC e Ações em
Monitoramento) e deixar a do Monitoramento com 4 colunas, como a do PAC.
"""
import os
import re
import unittest

import resumo_acoes

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LARGURA = "width:min(1640px, 100%)"
QUATRO = "grid-template-columns:repeat(4, minmax(0, 1fr))"


def _sem_espacos(css):
    return re.sub(r"\s*([:;,()])\s*", r"\1", css).replace(",", ", ").replace("min(", "min(")


class TestJanelaCards(unittest.TestCase):
    def test_monitoramento(self):
        css = _sem_espacos(resumo_acoes.HTML_JANELA)
        self.assertIn(".ra-oc-janela {", resumo_acoes.HTML_JANELA)
        self.assertIn(_sem_espacos(LARGURA), css)
        self.assertIn(_sem_espacos(".ra-oc-corpo { " + QUATRO), css)

    def test_pac(self):
        with open(os.path.join(RAIZ, "CGAPE - BALANÇO PAC.py"), encoding="utf-8") as f:
            css = _sem_espacos(f.read())
        self.assertIn(_sem_espacos(".cards-acoes-janela { " + LARGURA), css)
        self.assertIn(_sem_espacos(".cards-acoes-corpo { " + QUATRO), css)


if __name__ == "__main__":
    unittest.main()

# -*- coding: utf-8 -*-
"""Apresentação HTML aberta no celular (30/12/2026).

Aberto por um visualizador de arquivos do Android (endereço content://,
origem "null"), history.replaceState lança SecurityError; sem proteção, o
erro parava o script de navegação inteiro ("Parte do conteúdo não foi
carregado") e os slides ficavam sem ajuste de tamanho.
"""
import os
import re
import unittest

from tests import apoio  # noqa: F401

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FONTES_HTML = ("gerar_pptx_pac.py", "resumo_acoes.py", "relatorio_monitoramento.py",
               "controle_prazos.py", "interface_mobile.py")


class TestHtmlNoCelular(unittest.TestCase):
    def test_history_sempre_protegido(self):
        for nome in FONTES_HTML:
            caminho = os.path.join(RAIZ, nome)
            if not os.path.isfile(caminho):
                continue
            with open(caminho, encoding="utf-8") as f:
                linhas = f.read().splitlines()
            for i, linha in enumerate(linhas):
                if re.search(r"history\.(replaceState|pushState)\s*\(", linha) and "//" not in linha.split("history.")[0]:
                    trecho = " ".join(linhas[max(0, i - 2): i + 1])
                    self.assertRegex(trecho, r"try\s*\{", f"{nome}:{i + 1} sem try/catch: {linha.strip()}")

    def test_titulo_da_capa_cabe_em_tela_estreita(self):
        # Visualizador do celular com largura de ~1080 px: o título em 74 px
        # fixos, numa linha só, saía cortado ("AÇÕES EM MONITORAMEN...").
        import gerar_pptx_pac
        css = " ".join(gerar_pptx_pac.CSS_SLIDES_INSTITUCIONAIS.split())
        self.assertRegex(css, r"@media screen \{ \.capa-titulo \{ font-size:min\(74px, *[0-9.]+vw\)")


if __name__ == "__main__":
    unittest.main()

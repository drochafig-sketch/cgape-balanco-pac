# -*- coding: utf-8 -*-
"""Dash do PAC: as seções e a barra de atalhos usam ícones no lugar dos
números 01–07 (pedido do usuário em 02/01/2027)."""
import os
import re
import unittest

from tests import apoio

SECOES = {
    "secao-visao-geral": "ico-secao-visao",
    "secao-financeiro": "ico-secao-financeiro",
    "secao-clausulas": "ico-secao-clausulas",
    "secao-secretaria": "ico-secao-secretaria",
    "secao-desempenho": "ico-secao-desempenho",
    "secao-tabela-acoes": "ico-secao-tabela",
    "secao-mapa": "ico-secao-mapa",
}


class IconesDasSecoes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open(os.path.join(apoio.RAIZ, "CGAPE - BALANÇO PAC.py"), encoding="utf-8") as arq:
            cls.fonte = arq.read()

    def test_sem_numeros(self):
        self.assertIsNone(re.search(r'class="(nav|secao)-num">\s*0\d', self.fonte))

    def test_barra_de_atalhos_com_icone_e_nome(self):
        for alvo, icone in SECOES.items():
            botao = re.search(r'<button type="button" data-alvo="%s"[^>]*>(.*?)</button>' % alvo, self.fonte)
            self.assertIsNotNone(botao, alvo)
            self.assertIn('href="#%s"' % icone, botao.group(1))
            self.assertRegex(botao.group(1), r'class="nav-rotulo">[^<]+<')   # o nome continua (passar o mouse / leitor de tela)

    def test_titulos_das_secoes_com_icone(self):
        for alvo, icone in SECOES.items():
            secao = re.search(r'<section class="preview-secao" id="%s">\s*<h3[^>]*>(.*?)</h3>' % alvo, self.fonte, re.S)
            self.assertIsNotNone(secao, alvo)
            self.assertIn('href="#%s"' % icone, secao.group(1))

    def test_icones_definidos_uma_vez(self):
        for icone in SECOES.values():
            self.assertEqual(len(re.findall(r'<symbol id="%s"' % icone, self.fonte)), 1, icone)


if __name__ == "__main__":
    unittest.main()

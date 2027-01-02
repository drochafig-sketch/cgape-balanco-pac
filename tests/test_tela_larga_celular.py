# -*- coding: utf-8 -*-
"""HTML aberto no celular por um visualizador que ignora a largura do aparelho.

Relato do usuário em 02/01/2027: a Apresentação em HTML, aberta no celular
pelo visualizador do app (e não pelo Chrome), aparecia como no computador
(slide 16:9 pequeno, cards em três colunas). Esses visualizadores ignoram a
<meta name="viewport"> e desenham a página com ~980px. O HTML passa a
perceber isso (tela do aparelho estreita e janela bem mais larga) e se ajusta
sozinho com o script interface_mobile.JS_TELA_LARGA, que precisa vir no
<head>, antes de qualquer outro script e de qualquer <style>.
"""
import os
import re
import unittest

import interface_mobile

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _fonte(nome):
    with open(os.path.join(RAIZ, nome), encoding="utf-8") as f:
        return f.read()


class TestTelaLarga(unittest.TestCase):
    def test_script_existe(self):
        js = interface_mobile.JS_TELA_LARGA
        self.assertTrue(js.lstrip().startswith("<script>"))
        self.assertTrue(js.rstrip().endswith("</script>"))
        # só age quando a tela do aparelho é estreita e a janela bem mais larga
        self.assertIn("screen.width", js)
        self.assertIn("zoom", js)
        # consultas de tela do CSS e do JavaScript passam a medir o aparelho
        self.assertIn("window.matchMedia =", js)
        self.assertIn("mediaText", js)
        # vw/vh e coordenadas ficam coerentes com o zoom
        self.assertIn("getBoundingClientRect", js)
        self.assertIn("clientX", js)
        # sem comentário "//" no meio de linha com código (o HTML é compactado)
        for linha in js.splitlines():
            codigo = linha.strip()
            if "//" in codigo and not codigo.startswith("//"):
                self.assertRegex(codigo, r"'[^']*//|\"[^\"]*//", linha)

    def test_no_head_dos_htmls(self):
        for arq in ("gerar_pptx_pac.py", "resumo_acoes.py", "relatorio_prazos.py"):
            with self.subTest(arq=arq):
                fonte = _fonte(arq)
                m = re.search(r'<meta name="viewport"[^\n]*\n(?:<meta[^\n]*\n)*(.*)\n', fonte)
                self.assertIsNotNone(m)
                self.assertIn("interface_mobile.JS_TELA_LARGA", m.group(1))


class TestMonAvulsoNoCelular(unittest.TestCase):
    """HTML avulso das Ações em Monitoramento no celular (02/01/2027): o
    "R$ 53,64 BI*" e a nota de rodapé passavam da borda, e o botão de filtros
    cobria o começo do "Base completa." — como já era feito na Apresentação."""

    def test_regras_do_celular(self):
        import resumo_acoes as ra
        css = ra.CSS_MON_AVULSO_CELULAR
        m = re.search(r"@media screen and \(max-width:768px\)\{(.*)\}", css, re.S)
        self.assertIsNotNone(m)
        for regra in (".destaque-valor{font-size:clamp(", ".card-nota{padding-left:0;overflow-wrap:anywhere",
                      ".ra-recorte>.filtros{padding-left:"):
            self.assertIn(regra, m.group(1))

    def test_so_no_html_avulso(self):
        fonte = _fonte("resumo_acoes.py")
        self.assertEqual(fonte.count("{CSS_MON_AVULSO_CELULAR}"), 1)
        self.assertRegex(fonte, r"\{CSS_CONC_HTML\}[^\n]*\{CSS_MON_AVULSO_CELULAR\}")


if __name__ == "__main__":
    unittest.main()

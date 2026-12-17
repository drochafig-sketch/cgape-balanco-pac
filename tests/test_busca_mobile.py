# -*- coding: utf-8 -*-
"""Testes para garantir que o campo de busca mobile não perca o foco ao abrir o teclado."""
import os
import unittest

from tests import apoio  # noqa: F401
import interface_mobile
import relatorio_prazos


class TesteBuscaMobile(unittest.TestCase):
    def test_media_queries_impedem_inversao_com_teclado(self):
        self.assertIn("min-width: 541px", interface_mobile.MEDIA_PAISAGEM)
        self.assertIn("max-width: 540px", interface_mobile.MEDIA_RETRATO)
        self.assertIn("min-width: 541px", interface_mobile.MEDIA_MOBILE)

        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(raiz, "relatorio_prazos.py"), encoding="utf-8") as f:
            src_prz = f.read()
        self.assertIn("@media screen and (orientation:landscape) and (max-height:540px) and (min-width:541px)", src_prz)
        self.assertIn("@media screen and (max-width:540px), screen and (max-width:768px) and (orientation:portrait)", src_prz)

    def test_viewports_e_protecao_foco(self):
        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        for nome in ("gerar_pptx_pac.py", "relatorio_prazos.py", "CGAPE - BALANÇO PAC.py"):
            with open(os.path.join(raiz, nome), encoding="utf-8") as f:
                conteudo = f.read()
            self.assertIn(
                "interactive-widget=resizes-visual",
                conteudo,
                f"Meta viewport sem interactive-widget=resizes-visual em {nome}",
            )

        self.assertIn("body > .bg-campo:not(:focus-within) { display:none; }", interface_mobile.CSS_BUSCA_HTML)
        self.assertIn("if (document.activeElement === entrada)", interface_mobile.JS_BUSCA_HTML)

    def test_playwright_teclado_virtual_mantem_foco_e_digitacao(self):
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("playwright não instalado")

        html_apresentacao = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover, interactive-widget=resizes-visual">
<style>
.slide {{ display: none; position: fixed; }}
.slide.ativo {{ display: block; }}
{interface_mobile.CSS_BUSCA_HTML}
{interface_mobile.CSS_APRESENTACAO}
</style>
</head>
<body>
<div class="slide ativo">
  <div class="cabecalho">
    <div class="titulo-linha"><span class="titulo">PAC BAHIA</span></div>
  </div>
</div>
<script type="application/json" id="oc-dados">{{"campos":["o","mu","ex","ds","av","dt","inv","v","fi","st","g","se"],"acoes":[["Rodovia Bahia","Salvador","SEINFRA","Duplicação",50,"2026","R$ 100 MI",100000000,1,"Em execução","estadual","SEINFRA"]]}}</script>
<script type="application/json" id="cl-fichas-dados">{{"fichas":{{"1":["Bahia","Salvador"]}}}}</script>
{interface_mobile.HTML_BUSCA_HTML}
<script>
{interface_mobile.JS_BUSCA_HTML}
</script>
</body>
</html>"""

        itens_prz = [{
            "id": "1",
            "descricao": "Obra estratégica Bahia",
            "projeto": "PAC",
            "ministerio": "SEINFRA",
            "eixo": "Logística",
            "status": "Em andamento",
            "responsavel": "CGAPE",
            "observacoes": "Teste mobile",
            "fonte": "Sistema",
            "data_prazo": "2026-12-30",
            "investimento": 1000000,
        }]
        html_prazos_bytes, _, _ = relatorio_prazos.montar(itens_prz, "html", "Teste", "17/12/2026")
        html_prazos = html_prazos_bytes.decode("utf-8")

        with sync_playwright() as p:
            browser = p.chromium.launch()
            try:
                for nome_teste, conteudo_html, id_campo in (
                    ("apresentacao", html_apresentacao, "bg-entrada"),
                    ("relatorio_prazos", html_prazos, "busca"),
                ):
                    page = browser.new_page(viewport={"width": 390, "height": 844})
                    page.set_content(conteudo_html)
                    page.locator(f"#{id_campo}").click()
                    # Simula a abertura do teclado virtual no Android (390x340: width > height e height <= 540)
                    page.set_viewport_size({"width": 390, "height": 340})
                    page.keyboard.type("bahia")
                    page.wait_for_timeout(300)

                    estado = page.evaluate(f"""() => {{
                        var el = document.getElementById("{id_campo}");
                        var st = getComputedStyle(el);
                        var ativo = document.activeElement ? document.activeElement.id : "";
                        var wrap = el.closest(".bg-campo") || el;
                        return {{
                            ativo: ativo,
                            valor: el.value,
                            display: st.display,
                            wrapDisplay: getComputedStyle(wrap).display,
                            wrapPosition: getComputedStyle(wrap).position
                        }};
                    }}""")
                    self.assertEqual(estado["ativo"], id_campo, f"{nome_teste}: perdeu foco ({estado})")
                    self.assertEqual(estado["valor"], "bahia", f"{nome_teste}: valor não digitado ({estado})")
                    self.assertNotEqual(estado["display"], "none", f"{nome_teste}: input ficou oculto")
                    self.assertNotEqual(estado["wrapDisplay"], "none", f"{nome_teste}: wrapper ficou oculto")
                    self.assertEqual(estado["wrapPosition"], "fixed", f"{nome_teste}: deixou de ser fixed ({estado})")
                    page.close()
            finally:
                browser.close()


if __name__ == "__main__":
    unittest.main()

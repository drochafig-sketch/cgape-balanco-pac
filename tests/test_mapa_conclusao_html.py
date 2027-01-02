# -*- coding: utf-8 -*-
"""HTML das Ações em Monitoramento: mapa da distribuição do investimento por
município ao lado da previsão de conclusão (16:9) e abaixo dela no celular
(pedido do usuário em 02/01/2027)."""
import json
import re
import unittest

from tests import apoio  # noqa: F401
import resumo_acoes as ra


class MapaAoLadoDaConclusao(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        caminho = ra.caminho_planilha()
        if not caminho:
            raise unittest.SkipTest("sem a planilha Ações do Cronograma")
        cls.base = ra._ra_base(caminho)

    def test_mesmo_mapa_do_dash(self):
        df = self.base.head(400)
        eixos = list(dict.fromkeys(df["_eixo"]))
        self.assertEqual(ra._ra_mapa_municipios(df), ra._ra_graficos(df, eixos)["mapa"])
        self.assertTrue(ra._ra_mapa_municipios(df))

    def test_cores_por_quintil_e_legenda(self):
        mapa = {f"m{i}": [float(i) * 1e6, 1, False, float(i) * 1e6, 0.0] for i in range(1, 11)}
        mapa["zero"] = [0.0, 2, False, 0.0, 0.0]
        cores, legenda = ra._ra_mapa_classes(mapa)
        self.assertEqual(cores["m1"], ra.RA_MAPA_RAMPA[0])
        self.assertEqual(cores["m10"], ra.RA_MAPA_RAMPA[-1])
        self.assertEqual(cores["zero"], ra.RA_MAPA_SEM_ACAO)
        self.assertEqual(legenda[-1], (ra.RA_MAPA_SEM_ACAO, "sem ação"))
        self.assertTrue(legenda[0][1].startswith("até R$"))
        self.assertTrue(legenda[-2][1].startswith("acima de R$"))

    def test_secao_do_mapa(self):
        mapa = ra._ra_mapa_municipios(self.base)
        html = ra._html_mapa_conclusao(mapa, "Saúde", "SESAB", "")
        self.assertIn("DISTRIBUIÇÃO DO INVESTIMENTO POR MUNICÍPIO", html)
        self.assertIn('data-fe="Saúde" data-fx="SESAB" data-fo=""', html)
        dados = json.loads(re.search(r'class="ra-cm-dados">(.*?)</script>', html).group(1))
        self.assertEqual(set(dados), set(mapa))
        k, v = next(iter(dados.items()))
        self.assertRegex(v[0], r"^#[0-9A-F]{6}$")
        self.assertEqual(ra._html_mapa_conclusao({}), "")

    def test_cards_com_a_chave_do_mapa(self):
        d = ra._dados_cards_acoes(self.base.head(50))
        self.assertEqual(d["campos"][-1], "mk")
        mapa = ra._ra_mapa_municipios(self.base.head(50))
        chaves = {a[-1] for a in d["acoes"]} - {""}
        self.assertTrue(chaves)
        self.assertLessEqual(chaves, set(mapa))

    def test_lado_a_lado_e_abaixo_no_celular(self):
        css = ra.CSS_CONC_HTML
        self.assertIn(".ra-conc-duo{display:grid;grid-template-columns:minmax(0,1.6fr) minmax(0,1fr)", css)
        self.assertRegex(css, r"@media \(max-width:900px\)\{\.ra-conc-duo\{grid-template-columns:1fr\}\}")
        with open(ra.__file__, encoding="utf-8") as f:
            fonte = f.read()
        self.assertIn('bloco_total += f\'<div class="ra-conc-duo">{conc_html}{mapa_html}</div>\'', fonte)
        self.assertIn("ligarMapaConc(raiz);", fonte)
        self.assertIn('closest(".ra-cm-svg path.com-acao")', fonte)

    def test_rotulos_do_grafico_no_celular(self):
        # HTML avulso no celular: as colunas encolhiam até os rótulos se
        # encostarem ("Vencidas" x "1º tri"); agora o gráfico rola para o lado,
        # como na Apresentação (pedido do usuário em 02/01/2027)
        css = ra.CSS_CONC_HTML
        m = re.search(r"@media screen and \(max-width:768px\)\{(.*?)\}\n", css)
        self.assertIsNotNone(m)
        self.assertIn(".ra-conc-graf{overflow-x:auto", m.group(1))
        self.assertIn(".ra-conc-col{flex:1 0 58px", m.group(1))


if __name__ == "__main__":
    unittest.main()

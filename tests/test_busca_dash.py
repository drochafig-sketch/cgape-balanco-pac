# -*- coding: utf-8 -*-
"""Busca geral dos dashes em cards, como no HTML (busca_dash.py, 27/12/2026)."""
import os
import unittest

from tests import apoio


def _pac_filtros(**extra):
    """Filtros do dash do PAC vazios (mesmas chaves de montarFiltrosAtuais)."""
    chaves = ("GESTAO", "EIXO", "STATUS", "FASE", "ORGAO", "EXECUTOR", "OBJETO", "MUNICIPIO", "FONTE",
              "CLAUSULA_SUSPENSIVA", "TERMO_COMPROMISSO", "OBRA_NAO_INICIADA")
    f = {k: [] for k in chaves}
    f.update(extra)
    return f


class BuscaDoMonitoramento(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import resumo_acoes
        cls.ra = resumo_acoes
        cls.caminho = resumo_acoes.caminho_planilha()
        if not cls.caminho:
            raise unittest.SkipTest("sem a planilha Ações do Cronograma")
        cls.base = resumo_acoes._ra_base(cls.caminho)

    def _ids_do_dash(self, filtros):
        return set(self.ra.resumo_acoes_dados(self.caminho, filtros)["ids"])

    def test_mesmas_acoes_que_o_dash(self):
        b = self.base
        status = [s for s in b["_f_status"].dropna().unique()][:2]
        eixo = b["_f_eixo"].dropna().value_counts().index[0] if "_f_eixo" in b.columns else None
        casos = [{}, {"busca": "salvador"}, {"busca": "escola feira"}, {"status": status},
                 {"busca": "creche", "status": status}, {"entregue": True, "status": status},
                 {"top30": True}, {"d_entrega": {"de": "2026-01-01", "ate": "2027-12-31"}},
                 {"bcol": {"Município": "salvador"}}]
        if eixo:
            casos.append({"eixo": [eixo], "busca": "obra"})
        for f in casos:
            with self.subTest(filtros=f):
                self.assertEqual(set(int(i) for i in self.ra._ra_linhas_do_recorte(self.caminho, f).index),
                                 self._ids_do_dash(f))

    def test_cards_da_busca(self):
        r = self.ra.api_busca_dash({"busca": "salvador"}, 7)
        self.assertTrue(r["ok"], r)
        self.assertEqual(r["n"], len(self._ids_do_dash({"busca": "salvador"})))
        self.assertLessEqual(len(r["acoes"]), 7)
        valores = [a[r["campos"].index("vn")] for a in r["acoes"]]
        self.assertEqual(valores, sorted(valores, reverse=True))
        self.assertGreater(r["total"], 0)
        vazia = self.ra.api_busca_dash({"busca": "zzqxw palavra que nao existe"}, 60)
        self.assertEqual((vazia["n"], vazia["acoes"], vazia["total"]), (0, [], 0))


class BuscaDoPac(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pac = apoio.pac()

    def test_cards_da_busca(self):
        f = _pac_filtros(BUSCA="salvador")
        r = self.pac._api_busca_dash_pac(f, 5)
        self.assertTrue(r["ok"], r)
        self.assertEqual(r["n"], len(self.pac._filtrar_dataframe(f)))
        self.assertLessEqual(len(r["acoes"]), 5)
        self.assertEqual([a["v"] for a in r["acoes"]], sorted((a["v"] for a in r["acoes"]), reverse=True))
        for a in r["acoes"]:
            self.assertIn("ficha", a)
            self.assertIn("st", a)
            self.assertNotEqual(a["st"], "nan")
        # a página dos 5 primeiros são os 5 maiores da busca inteira
        todos = self.pac._api_busca_dash_pac(f, 3000)
        self.assertEqual([a["v"] for a in r["acoes"]], [a["v"] for a in todos["acoes"][:5]])
        self.assertAlmostEqual(r["total"], sum(a["v"] for a in todos["acoes"]), places=0)

    def test_limite_invalido_vira_60(self):
        self.assertEqual(self.pac._limite_busca_dash("x"), 60)
        self.assertEqual(self.pac._limite_busca_dash(0), 60)
        self.assertEqual(self.pac._limite_busca_dash(10 ** 9), 3000)


class PaginaDoDash(unittest.TestCase):
    def test_rotas_exigem_acesso(self):
        import servidor_web as sw
        rotas = {r.rule: sw.app.view_functions[r.endpoint] for r in sw.app.url_map.iter_rules()}
        self.assertEqual(rotas["/api/busca_dash_pac"]._cgape_acesso, "PAC")
        self.assertEqual(rotas["/api/busca_dash_mon"]._cgape_acesso, sw.PAC_MON)

    def test_ganchos_nos_tres_dashes(self):
        import busca_dash
        import controle_prazos
        import resumo_acoes
        raiz = apoio.RAIZ
        with open(os.path.join(raiz, "CGAPE - BALANÇO PAC.py"), encoding="utf-8") as arq:
            principal = arq.read()
        for trecho in ("window.pacAplicarBusca", "window.abrirFichaLivre", "busca_dash.CSS + busca_dash.JS"):
            self.assertIn(trecho, principal)
        for trecho in ("window.raAplicarBuscaGeral", "window.raFiltrosSemBusca", "window.raAbrirFichaDash"):
            self.assertIn(trecho, resumo_acoes.HTML_JANELA + open(resumo_acoes.__file__, encoding="utf-8").read())
        # a ficha dos PRAZOS aberta pela busca edita/exclui/compartilha como o painel do dash
        for trecho in ("window.przBuscaGeral", "window.przFichaHtml", "window.przTemFiltros", ".prz-ficha-solta",
                       "window.przAbrirFichaBusca", "fichaConteudo(d, true)", "abrirForm(d, true)", "excluir(d, true)",
                       ".prz-form-fundo.prz-solto", "window.buscaDashAtualizar"):
            self.assertIn(trecho, open(controle_prazos.__file__, encoding="utf-8").read())
        # os três campos dos dashes e o botão de aplicar como filtro
        for trecho in ('"dash-busca-geral-campo"', '"raBuscaGeral"', '"przBuscaGeral"', "FILTRAR O DASH", "stopImmediatePropagation",
                       "window.przAbrirFichaBusca(x.id)", "window.buscaDashAtualizar = ", ".prz-form-fundo.aberto"):
            self.assertIn(trecho, busca_dash.JS)
        self.assertNotIn("__RETRATO__", busca_dash.JS)
        self.assertNotIn("@MOBILE", busca_dash.CSS)


if __name__ == "__main__":
    unittest.main()

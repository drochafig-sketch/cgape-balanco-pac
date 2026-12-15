"""Página CONTROLE DE PRAZOS da Apresentação HTML (15/12/2026): só aparece e só
leva dados para quem tem a seção PRZ; Organograma e Fluxo saíram do HTML."""
import unittest
from unittest import mock

from tests.apoio import pac

ITENS = [{"id": 1, "descricao": "Ação de teste </script><b>x", "ministerio": "SEINFRA", "data_prazo": "2020-01-10",
          "responsavel": "Equipe", "observacoes": "ver https://exemplo.org/a."},
         {"id": 2, "descricao": "Outra ação", "data_prazo": ""}]


class ApresentacaoPrazos(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pac = pac()
        cls.df = cls.pac.df_original.head(6)

    def _sessao(self, *secoes):
        return mock.patch.object(self.pac, "_sessao_atual", lambda: {"usuario": "t", "secoes": list(secoes)})

    def _html(self, secoes, *liberadas, filtros=None):
        cp = self.pac._modulo_controle_prazos()
        with self._sessao(*liberadas), \
                mock.patch.object(cp, "_carregar", lambda: ({"itens": ITENS}, "", "", False)), \
                mock.patch.object(self.pac, "_df_analise_financeira", lambda f: self.df):
            return self.pac._construir_html_analise_financeira_bytes(filtros, secoes).decode("utf-8")

    def _catalogo(self, formato, *liberadas):
        with self._sessao(*liberadas), mock.patch.object(self.pac, "_df_analise_financeira", lambda f: self.df):
            r = self.pac._api_listar_slides_apresentacao(None, formato)
        self.assertTrue(r["ok"])
        return {s["chave"] for s in r["secoes"]}

    def test_catalogo(self):
        html = self._catalogo("html", "PAC", "MON", "PRZ")
        self.assertIn("PRAZOS", html)
        self.assertFalse({"ORGANOGRAMA", "FLUXO_TRABALHO"} & html)
        self.assertNotIn("PRAZOS", self._catalogo("html", "PAC", "MON"))
        pptx = self._catalogo("pptx", "PAC", "MON", "PRZ")
        self.assertNotIn("PRAZOS", pptx)
        self.assertLessEqual({"ORGANOGRAMA", "FLUXO_TRABALHO"}, pptx)

    def test_com_acesso(self):
        h = self._html(["CAPA", "PRAZOS"], "PAC", "PRZ")
        self.assertIn('id="slide-prazos"', h)
        self.assertIn('id="pz-dados"', h)
        self.assertNotIn("teste </script>", h)   # dado não fecha a tag

    def test_sem_acesso_pedindo_a_pagina_direto(self):
        # a rota atende quem só tem PAC/MON: pedir PRAZOS à mão não traz nada
        h = self._html(["CAPA", "PRAZOS", "ORGANOGRAMA", "FLUXO_TRABALHO"], "PAC", "MON")
        for proibido in ('id="slide-prazos"', 'id="pz-dados"', "Outra ação", "ORGANOGRAMA DA CGAPE", "FLUXO DE TRABALHO"):
            self.assertNotIn(proibido, h)

    def test_pagina_nao_escolhida_nao_leva_dados(self):
        self.assertNotIn("Outra ação", self._html(["CAPA"], "PAC", "PRZ"))

    def test_recorte_da_tela(self):
        h = self._html(["CAPA", "PRAZOS"], "PAC", "PRZ", filtros={"PRAZOS": {"ids": ["2"], "recorte": "busca: \"outra\""}})
        self.assertIn("Outra ação", h)
        self.assertNotIn("Ação de teste", h)


if __name__ == "__main__":
    unittest.main()

"""Tempo de abertura dos dashes (21/12/2026): respostas guardadas, bases
prontas no computador, agrupamentos numa passada só e PDF da ficha no HTML."""
import json
import os
import tempfile
import threading
import time
import unittest
from unittest import mock

import pandas as pd

from tests import apoio


class CacheDeRespostas(unittest.TestCase):
    def setUp(self):
        import cache_respostas
        self.cache = cache_respostas.CacheRespostas(limite_bytes=200)
        self.contas = 0

    def _conta(self, resultado=None):
        self.contas += 1
        return resultado or {"ok": True, "n": self.contas}

    def test_mesmo_recorte_calcula_uma_vez_so_e_versao_nova_refaz(self):
        t1 = self.cache.texto("pac", 1, {"EIXO": ["A"]}, self._conta)
        self.assertEqual(t1, self.cache.texto("pac", 1, {"EIXO": ["A"]}, self._conta))
        self.assertEqual(self.contas, 1)
        self.cache.texto("pac", 1, {"EIXO": ["B"]}, self._conta)      # outro recorte
        self.cache.texto("mon", 1, {"EIXO": ["A"]}, self._conta)      # outro dash
        self.assertEqual(json.loads(self.cache.texto("pac", 2, {"EIXO": ["A"]}, self._conta))["n"], 4)

    def test_erro_nao_fica_guardado(self):
        self.cache.texto("pac", 1, {}, lambda: self._conta({"ok": False, "erro": "x"}))
        self.assertTrue(json.loads(self.cache.texto("pac", 1, {}, self._conta))["ok"])
        with self.assertRaises(ZeroDivisionError):
            self.cache.texto("pac", 9, {}, lambda: 1 / 0)
        self.assertTrue(json.loads(self.cache.texto("pac", 9, {}, self._conta))["ok"])

    def test_limite_de_memoria_tira_o_mais_antigo(self):
        for i in range(20):
            self.cache.texto("pac", 1, i, self._conta)
        self.assertLessEqual(self.cache._bytes, 200)
        self.assertEqual(self.cache._bytes, sum(len(t) for _, t in self.cache._itens.values()))
        self.cache.texto("pac", 1, 0, self._conta)
        self.assertEqual(self.contas, 21)

    def test_pedidos_juntos_esperam_a_mesma_conta(self):
        def lenta():
            time.sleep(.15)
            return self._conta()
        saidas = []
        ts = [threading.Thread(target=lambda: saidas.append(self.cache.texto("pac", 1, {}, lenta))) for _ in range(5)]
        [t.start() for t in ts]
        [t.join() for t in ts]
        self.assertEqual((self.contas, len(set(saidas)), len(saidas)), (1, 1, 5))
        self.assertEqual(self.cache._calculando, {})


class Agrupamentos(unittest.TestCase):
    def test_igual_ao_filtro_coluna_por_coluna(self):
        import agrupamentos
        df = pd.DataFrame({"f": ["A", "B", "A", None, "B", "A"], "o": ["x", "x", "y", "x", "z", "x"],
                           "v": [1.0, 5.0, 3.0, 9.0, 7.0, 1.5], "av": [10, None, 20, 5, None, 30]})
        r = agrupamentos.objetos_por(df, "f", "o", "v")
        self.assertEqual(set(r), {"A", "B"})
        for f, itens in r.items():
            esperado = (df[df["f"] == f].groupby("o").agg(QTD=("o", "count"), VALOR=("v", "sum")).reset_index()
                        .sort_values("VALOR", ascending=False))
            self.assertEqual([(i["objeto"], i["qtd"], i["valor"]) for i in itens],
                             list(esperado.itertuples(index=False, name=None)))
        self.assertEqual(agrupamentos.avancos_por(df, "f", "av"), {"A": {"av": 20.0, "nav": 3}, "B": {"av": None, "nav": 0}})
        self.assertEqual(agrupamentos.objetos_por(df.iloc[0:0], "f", "o", "v"), {})


class RedeForaDoAr(unittest.TestCase):
    def test_nao_procura_o_servidor_a_cada_clique(self):
        import config
        config._SEM_REDE.clear()
        self.addCleanup(config._SEM_REDE.clear)
        with mock.patch("os.path.exists", return_value=False) as existe:
            config.na_rede(r"X:\pasta de teste")
            antes = existe.call_count
            config.na_rede(r"X:\pasta de teste")
            self.assertEqual(existe.call_count, antes + 1)   # só o próprio X:
        with mock.patch("os.path.exists", return_value=True):   # a rede voltou
            self.assertEqual(config.na_rede(r"X:\pasta de teste"), r"X:\pasta de teste")


class BaseGuardadaNoComputador(unittest.TestCase):
    def test_vale_so_para_a_mesma_planilha_e_o_mesmo_programa(self):
        import cache_bases
        with tempfile.TemporaryDirectory() as pasta:
            planilha = os.path.join(pasta, "p.xlsx")
            with open(planilha, "wb") as f:
                f.write(b"um")
            amb = {k: v for k, v in os.environ.items() if k not in ("RENDER", "CGAPE_SEM_BASE_LOCAL")}
            with mock.patch.dict(os.environ, {**amb, "LOCALAPPDATA": pasta}, clear=True):
                self.assertIsNone(cache_bases.pronta("mon", planilha))
                cache_bases.guardar_local("mon", planilha, {"a": 1})
                self.assertEqual(cache_bases.pronta("mon", planilha), {"a": 1})
                self.assertEqual(os.listdir(os.path.join(pasta, "CGAPE", "bases")), ["mon.pkl"])
                with mock.patch.object(cache_bases, "_versao_programa", return_value="outra"):
                    self.assertIsNone(cache_bases.pronta("mon", planilha))
                with open(planilha, "wb") as f:
                    f.write(b"dois")
                self.assertIsNone(cache_bases.pronta("mon", planilha))


class RespostasDosDashes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pac = apoio.pac()

    def test_recorte_ignora_ordem_e_opcoes_de_relatorio(self):
        r = self.pac._recorte_pac
        self.assertEqual(r({"EIXO": ["B", "A"], "FASE": [], "COLUNAS_DETALHAMENTO": ["X"], "FINANCEIRO_DETALHADO": True}),
                         r({"EIXO": ["A", "B"]}))
        self.assertEqual(r(self.pac._filtros_pac_vazios()), {})
        self.assertNotEqual(r({"BUSCA": "ponte"}), r({}))
        self.assertNotEqual(r({"EIXO": ["A"]}), r({"FASE": ["A"]}))

    def test_resposta_guardada_igual_a_calculada(self):
        vazios = self.pac._filtros_pac_vazios()
        direta = json.loads(json.dumps(self.pac._calcular_pre_visualizar(vazios)))
        self.assertEqual(self.pac._api_pre_visualizar(vazios), direta)
        with mock.patch.object(self.pac, "_calcular_pre_visualizar", side_effect=AssertionError("recalculou")):
            self.assertEqual(self.pac._api_pre_visualizar({**vazios, "FINANCEIRO_DETALHADO": True}), direta)

    def test_monitoramento_ordem_dos_codigos_nao_recalcula(self):
        ra = self.pac._modulo_resumo_acoes()
        codigos = self.pac._api_resumo_acoes_codigos_do_recorte({})["codigos"][:40]
        um = ra.api_dados({"_codigos": codigos})
        self.assertTrue(um["ok"])
        with mock.patch.object(ra, "_calcular_dados", side_effect=AssertionError("recalculou")):
            self.assertEqual(ra.api_dados({"_codigos": codigos[::-1]}), um)

    def test_indice_de_desempenho_marca_o_recorte(self):
        pac = self.pac
        df = pac.df_original[pac.df_original["SECRETARIA_LIMPA"] == pac.df_original["SECRETARIA_LIMPA"].iloc[0]]
        esperado = pac.calcular_indice_desempenho_secretarias(
            pac.df_original.assign(_INVESTIMENTO_AJUSTADO=pac._serie_investimento_ajustado(pac.df_original)),
            combos_ativos=set(zip(df["SECRETARIA_LIMPA"].astype(str), df["EXECUTOR"].astype(str))))
        self.assertEqual(pac._desempenho_do_recorte(df), esperado)

    def test_monitoramento_aberto_direto_nao_pede_o_pac(self):
        pac = self.pac
        with mock.patch.object(pac, "_sessao_atual", return_value={"secoes": ["PAC", "MON"], "permissoes": {}}):
            self.assertIn("window._adiarDashPac = true;", pac.montar_html_painel(pac.df_original, abrir_monitoramento=True))
            pagina = pac.montar_html_painel(pac.df_original)
        self.assertIn("window._adiarDashPac = false;", pagina)
        self.assertIn("window.dashCarregando = function", pagina)
        for marca in ("__JS_CARREGAMENTO__", "__CSS_CARREGAMENTO__", "__ADIAR_DASH_PAC__"):
            self.assertNotIn(marca, pagina)


class FichaPdf(unittest.TestCase):
    def test_modulo_completo_e_depois_do_css_de_impressao(self):
        import ficha_pdf
        self.assertNotIn("__", ficha_pdf.CSS)
        for f in ("#cl-ficha-fundo", "#ra-ficha-fundo", "#pz-ficha-fundo"):
            self.assertIn(f"body > {f}.ficha-impressa", ficha_pdf.CSS)
        with open(os.path.join(apoio.RAIZ, "gerar_pptx_pac.py"), encoding="utf-8") as f:
            fonte = f.read()
        self.assertIn("{CSS_IMPRESSAO}{ficha_pdf.CSS}</style>", fonte)
        self.assertIn("<script>{ficha_pdf.JS}</script>", fonte)


if __name__ == "__main__":
    unittest.main()

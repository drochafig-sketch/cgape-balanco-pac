# -*- coding: utf-8 -*-
"""Indicação de progresso na geração dos relatórios (30/12/2026)."""
import inspect
import unittest

from tests import apoio  # noqa: F401
import progresso


class TestProgresso(unittest.TestCase):
    def setUp(self):
        progresso.concluir()

    def test_sem_geracao(self):
        self.assertFalse(progresso.ler()["ativo"])

    def test_etapas_e_percentual(self):
        progresso.iniciar("Relatório PDF", total=4)
        progresso.etapa("Capa")
        progresso.etapa("Painel geral")
        e = progresso.ler()
        self.assertTrue(e["ativo"])
        self.assertEqual(e["titulo"], "Relatório PDF")
        self.assertEqual(e["texto"], "Painel geral")
        self.assertEqual((e["feito"], e["total"]), (2, 4))
        self.assertEqual(e["percentual"], 50)
        self.assertGreaterEqual(e["segundos"], 0)

    def test_nao_passa_de_100_e_sem_total_nao_tem_percentual(self):
        progresso.iniciar("X", total=1)
        progresso.etapa("a"); progresso.etapa("b")
        self.assertEqual(progresso.ler()["percentual"], 100)
        progresso.iniciar("Y")
        progresso.etapa("a")
        self.assertIsNone(progresso.ler()["percentual"])

    def test_pagina_e_texto_sem_avancar(self):
        progresso.iniciar("PDF", total=3)
        progresso.etapa("Montando as páginas", avancar=False)
        progresso.pagina(7)
        e = progresso.ler()
        self.assertEqual((e["feito"], e["pagina"], e["texto"]), (0, 7, "Montando as páginas"))

    def test_concluir(self):
        progresso.iniciar("X", total=2)
        progresso.concluir()
        self.assertFalse(progresso.ler()["ativo"])

    def test_com_progresso_conclui_mesmo_com_erro(self):
        with self.assertRaises(RuntimeError):
            with progresso.acompanhar("X", total=2):
                progresso.etapa("a")
                raise RuntimeError("falhou")
        self.assertFalse(progresso.ler()["ativo"])


class TestGanchos(unittest.TestCase):
    """Os geradores avisam o progresso e o painel mostra a janela."""

    def test_geradores_chamam_progresso(self):
        import gerar_pptx_pac
        self.assertIn("progresso.", inspect.getsource(gerar_pptx_pac.montar_apresentacao))
        self.assertIn("progresso.", inspect.getsource(gerar_pptx_pac.montar_html_apresentacao))

    def test_pdf_do_pac_e_janela(self):
        with open(apoio.ARQUIVO_PRINCIPAL, encoding="utf-8") as f:
            fonte = f.read()
        inicio = fonte.index("def _gerar_pdf(")
        corpo_pdf = fonte[inicio:fonte.index("\ndef ", inicio + 10)]
        self.assertIn("progresso.", corpo_pdf)
        self.assertIn("def progresso_geracao(self", fonte)
        self.assertIn("cgapeProgresso", fonte)

    def test_controle_de_prazos_usa_a_janela(self):
        import controle_prazos
        self.assertIn("cgapeProgresso", controle_prazos.HTML_JANELA if hasattr(controle_prazos, "HTML_JANELA") else "")

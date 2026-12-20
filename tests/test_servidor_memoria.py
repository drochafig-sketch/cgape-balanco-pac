# -*- coding: utf-8 -*-
"""O site no plano gratuito do Render (512 MB): um processo só, com threads.

Em 19/12/2026 o MONITORAMENTO respondia "Failed to fetch": eram 2 processos,
cada um com todas as planilhas na memória.
"""
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

from tests import apoio
import cache_bases
import resumo_acoes
from tests.test_seguranca_web import BaseWeb


class TesteConfiguracaoRender(unittest.TestCase):
    def test_um_processo_com_threads(self):
        with open(os.path.join(apoio.RAIZ, "render.yaml"), encoding="utf-8") as f:
            comando = re.search(r"^\s*startCommand:\s*(.+)$", f.read(), re.M).group(1)
        self.assertIn("--workers 1 ", comando + " ")
        self.assertIn("--worker-class gthread", comando)


class TesteBaseLidaUmaVez(unittest.TestCase):
    def test_pedidos_simultaneos_leem_a_planilha_uma_vez(self):
        leituras = []
        original = resumo_acoes.pd.read_excel

        def ler(*a, **k):
            leituras.append(1)
            time.sleep(0.05)
            return original(*a, **k)

        caminho = os.path.join(apoio.RAIZ, resumo_acoes.RA_PLANILHA)
        resultados = []
        with mock.patch.object(resumo_acoes, "_ra_cache", None), \
                mock.patch.object(resumo_acoes.pd, "read_excel", side_effect=ler):
            ts = [threading.Thread(target=lambda: resultados.append(resumo_acoes._ra_base(caminho))) for _ in range(4)]
            for t in ts:
                t.start()
            for t in ts:
                t.join()
        self.assertEqual(len(leituras), 1)
        self.assertEqual(len(resultados), 4)
        self.assertTrue(all(r is resultados[0] for r in resultados))


class TesteBasesProntas(unittest.TestCase):
    def test_so_no_render_e_so_com_a_mesma_planilha(self):
        with tempfile.TemporaryDirectory() as pasta, \
                mock.patch.object(cache_bases, "PASTA", os.path.join(pasta, "c")), \
                mock.patch.dict(os.environ, {"RENDER": "true"}):
            planilha = os.path.join(pasta, "p.xlsx")
            with open(planilha, "wb") as f:
                f.write(b"versao 1")
            self.assertIsNone(cache_bases.pronta("x", planilha))
            cache_bases.guardar("x", planilha, {"a": 1})
            self.assertEqual(cache_bases.pronta("x", planilha), {"a": 1})
            with mock.patch.dict(os.environ, {"RENDER": ""}):
                self.assertIsNone(cache_bases.pronta("x", planilha))
            with open(planilha, "wb") as f:
                f.write(b"versao 2")
            self.assertIsNone(cache_bases.pronta("x", planilha))


class TesteUmArquivoPorVez(unittest.TestCase):
    def test_geracao_de_arquivos_nao_se_mistura(self):
        apoio.pac()
        import servidor_web
        juntos, maximo = [0], [0]

        def gerar():
            juntos[0] += 1
            maximo[0] = max(maximo[0], juntos[0])
            time.sleep(0.03)
            juntos[0] -= 1

        ts = [threading.Thread(target=servidor_web._chamar, args=(gerar, [], True)) for _ in range(4)]
        for t in ts:
            t.start()
        for t in ts:
            t.join()
        self.assertEqual(maximo[0], 1)

    def test_rotas_com_trava_existem(self):
        pac = apoio.pac()
        import servidor_web
        for nome in servidor_web._GERAM_ARQUIVO:
            self.assertTrue(callable(getattr(pac, nome, None)), nome)


class TesteSemThreadAntesDaCopia(unittest.TestCase):
    """O Render carrega o site e depois duplica o processo (--preload)."""
    CODIGO = """
import threading, runpy, time
import servidor_web as sw
assert threading.active_count() == 1, threading.enumerate()
for trava in (sw._TRAVA_RESPOSTAS, sw._TRAVA_ARQUIVOS):
    assert not trava.locked()
sw.cache_bases.disponivel = lambda: True
runpy.run_path("gunicorn.conf.py")["post_worker_init"](None)
assert threading.active_count() == 2
fim = time.time() + 120
while threading.active_count() > 1 and time.time() < fim:
    time.sleep(0.2)
assert len(sw._RESPOSTAS_PRONTAS) == 2, sw._RESPOSTAS_PRONTAS.keys()
print("TUDO CERTO")
"""

    def test_importar_nao_abre_thread_e_o_gancho_pre_carrega(self):
        with tempfile.TemporaryDirectory() as pasta:
            r = subprocess.run([sys.executable, "-c", self.CODIGO], cwd=apoio.RAIZ, capture_output=True,
                               text=True, encoding="utf-8", errors="replace", timeout=300,
                               env={**os.environ, "RENDER": "true", "PAC_WEB_MODE": "1", "PYTHONUTF8": "1",
                                    "CGAPE_SECRET_KEY": "x" * 40, "LOCALAPPDATA": pasta,
                                    "CGAPE_SISTEMA_PASTA": pasta})
        self.assertIn("TUDO CERTO", r.stdout, r.stderr[-1500:])


class TesteConferirPartida(BaseWeb):
    def test_nao_sobe_se_o_monitoramento_nao_carregar(self):
        self.sw._conferir_partida()
        with mock.patch.object(self.pac, "_modulo_resumo_acoes", side_effect=ImportError("x")):
            with self.assertRaises(ImportError):
                self.sw._conferir_partida()
        with mock.patch.object(self.pac, "montar_html_painel", return_value="<html>"):
            with self.assertRaises(RuntimeError):
                self.sw._conferir_partida()


class TesteRespostaPronta(BaseWeb):
    def test_continua_conferindo_a_permissao(self):
        rotas = ("mon_dados_painel", "resumo_acoes_base")
        for rota in rotas:
            self.assertEqual(self.post(rota).status_code, 401)
        self.assertTrue(self.post("acesso_livre").get_json()["ok"])
        for rota in rotas:
            primeira = self.post(rota)
            self.assertTrue(primeira.get_json()["ok"], primeira.get_data(as_text=True)[:300])
            self.assertEqual(primeira.data, self.post(rota).data)
        self.post("sair")
        for rota in rotas:
            self.assertEqual(self.post(rota).status_code, 401)


if __name__ == "__main__":
    unittest.main()

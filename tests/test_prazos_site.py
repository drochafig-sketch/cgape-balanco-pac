# -*- coding: utf-8 -*-
"""Controle de Prazos no site (Render): cópia só para consulta, só com login."""
import datetime as dt
import json
import os
from unittest import mock

import controle_prazos as cp
import gerar_prazos_web
from tests.test_seguranca_web import SENHA_ADMIN, BaseWeb

CADASTRO = {"revisao": 7, "alterado_por": "Fulana", "itens": [
    {"id": "1", "ministerio": "ORGAO X", "eixo": "E", "projeto": "P", "descricao": "Ação de teste",
     "data_prazo": "2026-12-31", "status": "Em andamento", "responsavel": "R", "criado_por": "Fulana",
     "ultima_atualizacao": "15/12/2026 10:00"}]}


class TestePrazosNoSite(BaseWeb):
    def setUp(self):
        super().setUp()
        self.web = os.path.join(self.pasta, "prazos_web.json")
        with open(self.web, "w", encoding="utf-8") as f:
            json.dump(gerar_prazos_web.montar(CADASTRO, dt.datetime(2026, 12, 18, 19, 6)), f)
        p = mock.patch.dict(os.environ, {
            "PAC_WEB_MODE": "1", "CGAPE_PRAZOS_WEB_ARQUIVO": self.web,
            "CGAPE_PRAZOS_DADOS": os.path.join(self.pasta, "rede_fora", "dados.json")})
        p.start()
        self.addCleanup(p.stop)

    def test_so_com_login(self):
        self.assertEqual(self.post("prazos_dados").status_code, 401)
        self.post("acesso_livre")
        for rota in ("prazos_dados", "prazos_assinatura", "prazos_exportar_excel"):
            r = self.post(rota)
            self.assertIn(r.status_code, (401, 403), rota)
            self.assertNotIn("teste", r.get_data(as_text=True))

    def test_com_login_consulta_e_nao_altera(self):
        self.entrar("gestor.admin", SENHA_ADMIN)
        r = self.post("prazos_dados").get_json()
        self.assertTrue(r["ok"], r)
        self.assertEqual([i["descricao"] for i in r["itens"]], ["Ação de teste"])
        self.assertEqual(r["atualizado_em"], "18/12/2026 às 19h06min")
        self.assertFalse(r["pode_editar"])
        self.assertEqual(self.post("prazos_assinatura").get_json()["assinatura"], 7)
        with open(self.web, "rb") as f:
            antes = f.read()
        self.assertFalse(self.post("prazos_salvar", [{"id": "1", "descricao": "Outra", "status": "OK"}, 7]).get_json()["ok"])
        self.assertFalse(self.post("prazos_excluir", ["1", 7]).get_json()["ok"])
        with open(self.web, "rb") as f:
            self.assertEqual(f.read(), antes)
        self.assertEqual(self.post("prazos_exportar_excel").status_code, 200)
        self.assertEqual(self.post("prazos_relatorio", ["html", ["1"], ""]).status_code, 200)

    def test_data_e_campos_da_copia(self):
        self.assertEqual(cp.data_atualizacao_base(), dt.datetime(2026, 12, 18, 19, 6))
        self.assertEqual(cp.itens_do_recorte()[1], "18/12/2026 às 19h06")
        with open(self.web, encoding="utf-8") as f:
            self.assertNotIn("Fulana", f.read())

    def test_programa_ignora_o_arquivo_do_site(self):
        with mock.patch.dict(os.environ, {"PAC_WEB_MODE": ""}):
            self.assertEqual(cp.caminho_web(), "")

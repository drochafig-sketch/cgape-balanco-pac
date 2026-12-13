# -*- coding: utf-8 -*-
"""Testes automatizados do Painel de Gestão do Administrador (11/12/2026)."""
import io
import json
import os
import tempfile
import unittest
from unittest import mock

import openpyxl

from tests import apoio  # noqa: F401
import acesso
import painel_admin


class TestePainelAdmin(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.pasta = self.tmp.name
        self.patch_env = mock.patch.dict(os.environ, {"CGAPE_SISTEMA_PASTA": self.pasta})
        self.patch_env.start()
        # Cria arquivo inicial com 1 administrador
        caminho = os.path.join(self.pasta, "usuarios.json")
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump({"revisao": 1, "usuarios": {}}, f)
        acesso.criar_usuario(
            "gestor.admin", "Gestor Admin", "Chave#2026x",
            secoes=["PAC", "MON", "PRZ", "DOE"], perfil="admin",
            exigir_troca=False,
        )

    def tearDown(self):
        self.patch_env.stop()
        self.tmp.cleanup()

    def test_acesso_exclusivo_bloqueia_nao_admin(self):
        sessao_livre = acesso.sessao_livre()
        sessao_comum = {"usuario": "joao.silva", "nome": "João", "perfil": "usuario", "secoes": ["PAC", "MON"]}
        for s in (None, {}, sessao_livre, sessao_comum):
            r = painel_admin.api_dados(s, self.pasta)
            self.assertFalse(r["ok"])
            r2 = painel_admin.api_criar_usuario(s, {"usuario": "x.y", "nome": "X", "senha": "123456"})
            self.assertFalse(r2["ok"])

    def test_crud_completo_permissoes_politicas_e_relatorios(self):
        login_adm = acesso.entrar("gestor.admin", "Chave#2026x")
        self.assertTrue(login_adm["ok"])
        sessao_adm = login_adm["sessao"]
        self.assertTrue(acesso.eh_admin(sessao_adm))

        # 1. Criar usuário com permissões granulares customizadas
        r_cria = painel_admin.api_criar_usuario(sessao_adm, {
            "usuario": "maria.souza",
            "nome": "Maria Souza",
            "cargo": "Assessora Técnica",
            "perfil": "usuario",
            "secoes": ["PAC", "PRZ", "DOE"],
            "permissoes": {"editar_prazos": True, "alerta_doe": True, "sistema_prisional": False},
            "senha": "Prov@2026",
            "exigir_troca": True,
            "dias_validade": 10,
        })
        self.assertTrue(r_cria["ok"], r_cria)

        # Primeiro login exige troca
        r_ent = acesso.entrar("maria.souza", "Prov@2026")
        self.assertFalse(r_ent["ok"])
        self.assertTrue(r_ent.get("trocar_senha"))

        # Troca de senha válida
        r_tr = acesso.trocar_senha("maria.souza", "Prov@2026", "Forte#2026", "Forte#2026")
        self.assertTrue(r_tr["ok"], r_tr)
        sess_maria = r_tr["sessao"]
        self.assertTrue(acesso.pode_editar_prazos(sess_maria))
        self.assertTrue(acesso.pode_alerta_doe(sess_maria))
        self.assertFalse(acesso.pode_sistema_prisional(sess_maria))

        # 2. Renomear login e atualizar permissões
        r_alt = painel_admin.api_alterar_usuario(sessao_adm, {
            "usuario": "maria.souza",
            "novo_usuario": "maria.oliveira",
            "nome": "Maria Oliveira",
            "secoes": ["PAC", "MON"],
            "permissoes": {"editar_prazos": False, "alerta_doe": False, "sistema_prisional": False},
        })
        self.assertTrue(r_alt["ok"], r_alt)
        self.assertEqual(r_alt["usuario"], "maria.oliveira")

        # 3. Proteção contra auto-bloqueio/exclusão do próprio admin
        r_auto_desat = painel_admin.api_alterar_usuario(sessao_adm, {"usuario": "gestor.admin", "ativo": False})
        self.assertFalse(r_auto_desat["ok"])
        r_auto_excl = painel_admin.api_excluir_usuario(sessao_adm, "gestor.admin")
        self.assertFalse(r_auto_excl["ok"])

        # 4. Salvar políticas globais
        r_pol = painel_admin.api_salvar_politicas(sessao_adm, {
            "dias_provisoria": 14,
            "max_tentativas": 4,
            "minutos_bloqueio": 20,
            "tamanho_minimo": 9,
            "secoes_livre": ["PAC"],
        })
        self.assertTrue(r_pol["ok"], r_pol)
        self.assertEqual(acesso.sessao_livre()["secoes"], ["PAC"])

        # 5. Dados consolidados e trilha de auditoria
        snap = painel_admin.api_dados(sessao_adm, self.pasta)
        self.assertTrue(snap["ok"])
        self.assertEqual(snap["resumo"]["total_usuarios"], 2)
        tipos_ev = {e["tipo"] for e in snap["eventos"]}
        self.assertIn("login_ok", tipos_ev)
        self.assertIn("usuario_criado", tipos_ev)
        self.assertIn("usuario_alterado", tipos_ev)
        self.assertIn("politica_alterada", tipos_ev)

        # 6. Exportação de relatórios HTML e Excel
        html_bytes, nome_html = painel_admin.gerar_relatorio_html_bytes(sessao_adm, self.pasta)
        self.assertTrue(nome_html.endswith(".html"))
        self.assertIn("Maria Oliveira", html_bytes.decode("utf-8"))

        xlsx_bytes, nome_xlsx = painel_admin.gerar_relatorio_xlsx_bytes(sessao_adm, self.pasta)
        self.assertTrue(nome_xlsx.endswith(".xlsx"))
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True)
        self.assertEqual(wb.sheetnames, ["Usuarios_e_Permissoes", "Acessos_e_Edicoes", "Logs_Sistema"])
        wb.close()

        # 7. Excluir segundo usuário
        r_ex = painel_admin.api_excluir_usuario(sessao_adm, "maria.oliveira")
        self.assertTrue(r_ex["ok"], r_ex)
        self.assertEqual(len(acesso.listar_usuarios()), 1)


if __name__ == "__main__":
    unittest.main()

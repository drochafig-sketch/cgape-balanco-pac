# -*- coding: utf-8 -*-
"""Login no site (Render): contas num arquivo só leitura, sem a pasta da rede."""
import json
import os
import unittest
from unittest import mock

from tests import apoio  # noqa: F401
import acesso
import gerar_usuarios_web
from tests.test_seguranca_acesso import SENHA_ADMIN, SENHA_MARIA, BaseCadastro


class TesteLoginSite(BaseCadastro):
    def setUp(self):
        super().setUp()
        self.web = os.path.join(self.pasta, "segredo_web.json")
        self.saida = gerar_usuarios_web.montar(self.ler(), ["gestor.admin", "maria.souza"], {})
        with open(self.web, "w", encoding="utf-8") as f:
            json.dump(self.saida, f)
        p = mock.patch.dict(os.environ, {
            "PAC_WEB_MODE": "1", "CGAPE_USUARIOS_WEB_ARQUIVO": self.web,
            "CGAPE_SISTEMA_PASTA": os.path.join(self.pasta, "rede_fora_do_ar"),
            "LOCALAPPDATA": os.path.join(self.pasta, "servidor")})
        p.start()
        self.addCleanup(p.stop)
        acesso._invalidar_cache()

    def test_entra_com_a_mesma_senha_e_sem_perfil_admin(self):
        r = acesso.entrar("gestor.admin", SENHA_ADMIN)
        self.assertTrue(r["ok"])
        self.assertFalse(acesso.eh_admin(r["sessao"]))
        self.assertEqual(acesso.sessao_usuario("maria.souza")["secoes"], ["PAC", "MON", "PRZ"])
        self.assertFalse(acesso.trocar_senha("maria.souza", SENHA_MARIA, "Nova#2026b", "Nova#2026b")["ok"])

    def test_bloqueia_por_tentativas_mesmo_so_leitura(self):
        for _ in range(acesso.MAX_TENTATIVAS):
            self.assertFalse(acesso.entrar("maria.souza", "errada")["ok"])
        self.assertFalse(acesso.entrar("maria.souza", SENHA_MARIA)["ok"])
        self.assertTrue(acesso.entrar("gestor.admin", SENHA_ADMIN)["ok"])   # só a conta atacada
        futuro = acesso._agora() + acesso.dt.timedelta(minutes=acesso.MINUTOS_BLOQUEIO + 1)
        with mock.patch.object(acesso, "_agora", return_value=futuro):
            self.assertTrue(acesso.entrar("maria.souza", SENHA_MARIA)["ok"])

    def test_acerto_zera_as_tentativas(self):
        for _ in range(3):
            for _ in range(acesso.MAX_TENTATIVAS - 1):
                acesso.entrar("maria.souza", "errada")
            self.assertTrue(acesso.entrar("maria.souza", SENHA_MARIA)["ok"])

    def test_sem_como_contar_tentativas_o_site_recusa(self):
        with mock.patch.object(acesso, "_gravar_json_atomico", side_effect=OSError("disco")):
            self.assertFalse(acesso.entrar("maria.souza", SENHA_MARIA)["ok"])

    def test_arquivo_do_site_ignorado_no_programa(self):
        with mock.patch.dict(os.environ, {"PAC_WEB_MODE": ""}):
            self.assertFalse(acesso.entrar("maria.souza", SENHA_MARIA)["ok"])


class TesteGerarArquivo(BaseCadastro):
    def test_leva_so_o_necessario(self):
        saida = gerar_usuarios_web.montar(self.ler(), ["maria.souza"], {})
        self.assertEqual(list(saida["usuarios"]), ["maria.souza"])
        self.assertLessEqual(set(saida["usuarios"]["maria.souza"]),
                             set(gerar_usuarios_web.CAMPOS) | {"perfil", "permissoes", "ativo"})

    def test_leva_o_email(self):
        acesso.alterar_usuario("maria.souza", email="maria.souza@exemplo.gov.br", por="gestor.admin")
        saida = gerar_usuarios_web.montar(self.ler(), ["maria.souza", "gestor.admin"], {})
        self.assertEqual(saida["usuarios"]["maria.souza"]["email"], "maria.souza@exemplo.gov.br")
        self.assertEqual(saida["usuarios"]["gestor.admin"].get("email", ""), "")

    def test_recusa_conta_exposta_provisoria_inativa_ou_inexistente(self):
        dados = self.ler()
        exposto = {"maria.souza": [{"hash": dados["usuarios"]["maria.souza"]["hash"]}]}
        with self.assertRaisesRegex(ValueError, "exposta"):
            gerar_usuarios_web.montar(dados, ["maria.souza"], exposto)
        with self.assertRaisesRegex(ValueError, "não existe"):
            gerar_usuarios_web.montar(dados, ["ninguem"], {})
        for campo, valor in (("trocar_senha", True), ("ativo", False)):
            alterado = self.ler()
            alterado["usuarios"]["maria.souza"][campo] = valor
            with self.assertRaises(ValueError):
                gerar_usuarios_web.montar(alterado, ["maria.souza"], {})


if __name__ == "__main__":
    unittest.main()

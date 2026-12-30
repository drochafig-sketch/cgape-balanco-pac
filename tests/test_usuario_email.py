# -*- coding: utf-8 -*-
"""Campo de e-mail no cadastro de usuários (30/12/2026).

Os e-mails ficam só no usuarios.json, fora do Git; aqui só nomes fictícios.
"""
from tests import apoio  # noqa: F401
from tests.test_seguranca_acesso import BaseCadastro, SENHA_MARIA
import acesso
import painel_admin


def _sessao_admin():
    return {"usuario": "gestor.admin", "perfil": "admin", "secoes": list(acesso.SECOES_TODAS)}


class TestEmailUsuario(BaseCadastro):
    def _usuario(self, login):
        return next(u for u in acesso.listar_usuarios() if u["usuario"] == login)

    def test_criar_com_email_e_listar(self):
        acesso.criar_usuario("joao.silva", "João", SENHA_MARIA, exigir_troca=False,
                             email="  Joao.Silva@Exemplo.gov.br ")
        self.assertEqual(self._usuario("joao.silva")["email"], "joao.silva@exemplo.gov.br")

    def test_sem_email_lista_vazio(self):
        self.assertEqual(self._usuario("maria.souza")["email"], "")

    def test_alterar_email(self):
        acesso.alterar_usuario("maria.souza", email="maria.souza@exemplo.gov.br", por="gestor.admin")
        self.assertEqual(self._usuario("maria.souza")["email"], "maria.souza@exemplo.gov.br")
        acesso.alterar_usuario("maria.souza", email="", por="gestor.admin")
        self.assertEqual(self._usuario("maria.souza")["email"], "")

    def test_email_invalido_recusado(self):
        for ruim in ("maria", "maria@", "@exemplo.gov.br", "maria souza@exemplo.gov.br", "a@b"):
            with self.assertRaises(ValueError, msg=ruim):
                acesso.alterar_usuario("maria.souza", email=ruim, por="gestor.admin")

    def test_email_nao_vai_para_o_log_de_auditoria(self):
        acesso.alterar_usuario("maria.souza", email="maria.souza@exemplo.gov.br", por="gestor.admin")
        eventos = acesso.ler_eventos_auditoria(limite=50)
        self.assertTrue(any("e-mail atualizado" in str(e.get("detalhe") or "") for e in eventos))
        for e in eventos:
            self.assertNotIn("@exemplo.gov.br", str(e.get("detalhe") or ""))

    def test_api_do_painel_passa_o_email(self):
        r = painel_admin.api_alterar_usuario(_sessao_admin(), {"usuario": "maria.souza",
                                                               "email": "maria.souza@exemplo.gov.br"})
        self.assertTrue(r.get("ok"), r)
        self.assertEqual(self._usuario("maria.souza")["email"], "maria.souza@exemplo.gov.br")

    def test_formulario_tem_campo_de_email(self):
        html = painel_admin.html_painel() if hasattr(painel_admin, "html_painel") else ""
        if not html:
            import inspect
            html = inspect.getsource(painel_admin)
        self.assertIn('id="usrEmail"', html)
        self.assertIn('type="email"', html)

# -*- coding: utf-8 -*-
"""Testes de conformidade: ausência de logins hardcoded, LGPD, rotas legais, API auth e acessibilidade."""
import hashlib
import json
import os
import re
import tempfile
import unittest
from unittest import mock

from tests import apoio  # noqa: F401
import acesso
import controle_prazos
import doe_monitor
import identidade_visual as iv
import paginas_legais
import painel_admin


class TesteAuditoriaLgpdAcessibilidade(unittest.TestCase):
    def test_sem_logins_nominais_hardcoded_no_codigo(self):
        pasta_raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        proibidos = ("EDITORES_PRAZOS", "ACESSO_ALERTA_DOE")
        # Logins reais que já estiveram no código: guardados só como SHA-256
        # (16 primeiros dígitos), para o teste não republicar os nomes no
        # repositório público.
        logins_proibidos = {"90b2e4316532a88f", "f975e81afdad5f5b", "fe2b7b06c74d9293"}
        for nome_arq in ("acesso.py", "controle_prazos.py", "painel_admin.py", "paginas_legais.py"):
            with open(os.path.join(pasta_raiz, nome_arq), encoding="utf-8") as f:
                conteudo = f.read()
            for termo in proibidos:
                self.assertNotIn(termo, conteudo, f"Termo hardcoded residual '{termo}' encontrado em {nome_arq}")
            for login in set(re.findall(r"[a-z]{2,}\.[a-z]{2,}", conteudo.lower())):
                self.assertNotIn(hashlib.sha256(login.encode()).hexdigest()[:16], logins_proibidos,
                                 f"Login nominal hardcoded encontrado em {nome_arq}")

    def test_paginas_e_modais_legais_estruturados(self):
        for aba in ("privacidade", "termos", "cookies"):
            html_pag = paginas_legais.montar_pagina_legal_html(aba)
            self.assertIn("<header", html_pag)
            self.assertIn("<main", html_pag)
            self.assertIn("<footer", html_pag)
            self.assertIn("<h1", html_pag)
            self.assertIn("LGPD", html_pag)
            self.assertIn("[PREENCHER:", html_pag)

        bloco = paginas_legais.bloco_rodape_e_modais_legais(modo_web=True)
        self.assertIn('id="cgapeCookieBanner"', bloco)
        self.assertIn('id="cgapeModalLegal"', bloco)
        self.assertIn('role="dialog"', bloco)
        self.assertIn('aria-modal="true"', bloco)

    def test_politica_acesso_livre_desativavel(self):
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.dict(os.environ, {"CGAPE_SISTEMA_PASTA": tmp}):
                with open(os.path.join(tmp, "usuarios.json"), "w", encoding="utf-8") as f:
                    json.dump({"revisao": 1, "usuarios": {}}, f)
                self.assertTrue(acesso.acesso_livre_permitido())
                acesso.salvar_politicas({"acesso_livre_ativo": False, "secoes_livre": []}, por="admin")
                self.assertFalse(acesso.acesso_livre_permitido())
                self.assertEqual(acesso.sessao_livre()["secoes"], [])

    def test_privilegio_minimo_e_acessibilidade_modais(self):
        # PRZ e DOE não podem vir marcados por padrão no HTML de criação de usuário
        self.assertRegex(painel_admin.HTML_JANELA, r'name="usrSec" value="PRZ"(?! checked)>')
        self.assertRegex(painel_admin.HTML_JANELA, r'name="usrSec" value="DOE"(?! checked)>')
        self.assertIn('role="tablist"', painel_admin.HTML_JANELA)
        self.assertIn('aria-modal="true"', painel_admin.HTML_JANELA)
        self.assertIn('aria-modal="true"', doe_monitor.HTML_JANELA)
        self.assertIn('id="przObsLgpdDica"', controle_prazos.HTML_JANELA)

    def test_contraste_wcag_aa_tokens_ajustados(self):
        def lum(hex6):
            r, g, b = [int(hex6[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
            r, g, b = [(c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4) for c in (r, g, b)]
            return 0.2126 * r + 0.7152 * g + 0.0722 * b

        def contraste(fg, bg):
            l1, l2 = sorted((lum(fg), lum(bg)), reverse=True)
            return (l1 + 0.05) / (l2 + 0.05)

        self.assertGreaterEqual(contraste(iv.LARANJA_TEXTO, iv.BRANCO), 4.5)
        self.assertGreaterEqual(contraste(iv.COR_NAO_DISCRIMINADO, iv.BRANCO), 4.5)
        self.assertGreaterEqual(contraste(iv.VERMELHO, iv.BRANCO), 4.5)
        self.assertNotIn("#D64545", doe_monitor.HTML_JANELA)

    def test_servidor_web_rotas_legais_cookies_e_guarda_api(self):
        import servidor_web
        self.assertTrue(servidor_web.app.config["SESSION_COOKIE_HTTPONLY"])
        self.assertEqual(servidor_web.app.config["SESSION_COOKIE_SAMESITE"], "Lax")

        with servidor_web.app.test_client() as cli:
            for rota in ("/privacidade", "/termos", "/cookies", "/reembolso"):
                resp = cli.get(rota)
                self.assertEqual(resp.status_code, 200, rota)
                self.assertIn("CGAPE", resp.get_data(as_text=True))

            # Sem sessão autenticada, endpoints de dados devem retornar 401
            for rota_api in ("/api/pre_visualizar", "/api/mon_dados_painel", "/api/resumo_acoes"):
                r_unauth = cli.post(rota_api, data="[]", content_type="application/json")
                self.assertEqual(r_unauth.status_code, 401, rota_api)

            # Tela inicial sem sessão exibe Login com landmarks, opção desmarcada de lembrar e links LGPD
            r_home = cli.get("/")
            html_login = r_home.get_data(as_text=True)
            self.assertIn('id="login-lembrar"', html_login)
            self.assertNotRegex(html_login, r'id="login-lembrar"[^>]*checked')
            self.assertIn("/privacidade", html_login)
            self.assertIn("/termos", html_login)


if __name__ == "__main__":
    unittest.main()

# -*- coding: utf-8 -*-
"""Testes das correções da auditoria de segurança de 13/12/2026 no servidor
web (servidor_web.py) e na sessão web (arquivo principal).

Carrega o arquivo principal (lento, ~1 min) uma vez, como o servidor real.
IDs dos achados: ver o relatório "Relatório de auditoria de segurança — CGAPE".
"""
import json
import os
import re
import tempfile
import time
import unittest
from unittest import mock

from tests import apoio  # noqa: F401  (coloca a raiz do projeto no sys.path)
import acesso
import painel_admin

SENHA_ADMIN = "Chave#2026x"
SENHA_ADMIN2 = "Outra#2026y"
SENHA_MARIA = "Forte#2026a"
CHAVES_PERMITIDAS_NO_COOKIE = {"emitido", "ultimo", "usuario", "versao", "livre"}


class BaseWeb(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import servidor_web
        cls.sw = servidor_web
        cls.app = servidor_web.app
        cls.pac = servidor_web.pac

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.pasta = self.tmp.name
        self.patch_env = mock.patch.dict(os.environ, {
            "CGAPE_SISTEMA_PASTA": self.pasta,
            "LOCALAPPDATA": os.path.join(self.pasta, "local"),
        })
        self.patch_env.start()
        os.environ.pop("CGAPE_CHAVE_INTEGRIDADE", None)
        os.environ.pop("CGAPE_CHAVE_INTEGRIDADE_ARQUIVO", None)
        acesso._invalidar_cache()
        with open(os.path.join(self.pasta, "usuarios.json"), "w", encoding="utf-8") as f:
            json.dump({"revisao": 1, "usuarios": {}}, f)
        acesso.criar_usuario("gestor.admin", "Gestor", SENHA_ADMIN, secoes=list(acesso.SECOES_TODAS),
                             perfil="admin", exigir_troca=False)
        acesso.criar_usuario("outro.admin", "Outro", SENHA_ADMIN2, secoes=list(acesso.SECOES_TODAS),
                             perfil="admin", exigir_troca=False)
        acesso.criar_usuario("maria.souza", "Maria", SENHA_MARIA, secoes=["PAC", "MON"], exigir_troca=False)
        self.sw._LIMITADOR.zerar()
        self.cli = self.app.test_client()

    def tearDown(self):
        self.sw._LIMITADOR.zerar()
        acesso._invalidar_cache()
        self.patch_env.stop()
        self.tmp.cleanup()

    # -- auxiliares --
    def post(self, nome, args=None, cli=None, **kw):
        return (cli or self.cli).post("/api/" + nome, json=[] if args is None else args, **kw)

    def entrar(self, usuario, senha, cli=None):
        r = self.post("login", [usuario, senha], cli=cli)
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        self.assertTrue(r.get_json()["ok"], r.get_json())
        return r

    def conteudo_cookie(self, cli=None):
        cookie = (cli or self.cli).get_cookie(self.app.config["SESSION_COOKIE_NAME"])
        self.assertIsNotNone(cookie)
        return self.app.session_interface.get_signing_serializer(self.app).loads(cookie.value)

    def eventos(self):
        return acesso.ler_eventos_auditoria(limite=5000)


class TesteSessao(BaseWeb):
    """A2: cookie mínimo, revalidado no cadastro a cada requisição, com prazo."""

    def test_cookie_guarda_so_identificacao(self):
        self.entrar("maria.souza", SENHA_MARIA)
        conteudo = self.conteudo_cookie()
        self.assertEqual(set(conteudo) - {"_permanent"}, {"cgape_sessao"})   # _permanent: marca do Flask
        self.assertTrue(conteudo.get("_permanent"))
        self.assertLessEqual(set(conteudo["cgape_sessao"]), CHAVES_PERMITIDAS_NO_COOKIE)
        self.assertNotIn("secoes", json.dumps(conteudo))
        self.assertNotIn("perfil", json.dumps(conteudo))

    def test_admin_desativado_perde_acesso_na_requisicao_seguinte(self):
        self.entrar("gestor.admin", SENHA_ADMIN)
        r = self.post("admin_dados")
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.get_json()["ok"])
        acesso.alterar_usuario("gestor.admin", ativo=False, por="outro.admin")
        r = self.post("admin_dados")
        self.assertEqual(r.status_code, 403)
        self.assertIn("acesso_admin_negado", {e["tipo"] for e in self.eventos()})

    def test_admin_rebaixado_perde_acesso(self):
        self.entrar("gestor.admin", SENHA_ADMIN)
        acesso.alterar_usuario("gestor.admin", perfil="usuario", por="outro.admin")
        self.assertEqual(self.post("admin_dados").status_code, 403)

    def test_cookie_forjado_com_perfil_admin_nao_vale(self):
        # mesmo um cookie que trouxesse "perfil": "admin" é ignorado: a sessão
        # vem do cadastro
        with self.app.test_request_context("/api/admin_dados"):
            from flask import session
            session["cgape_sessao"] = {"emitido": time.time(), "ultimo": time.time(), "usuario": "maria.souza",
                                       "versao": acesso.sessao_usuario("maria.souza")["versao"],
                                       "perfil": "admin", "secoes": ["PAC", "MON", "PRZ", "DOE"]}
            s = self.pac._sessao_web_resolvida(session)
        self.assertEqual(s["perfil"], "usuario")
        self.assertEqual(s["secoes"], ["PAC", "MON"])

    def _resolver(self, **campos):
        v = acesso.sessao_usuario("maria.souza")["versao"]
        agora = time.time()
        bruto = {"emitido": agora, "ultimo": agora, "usuario": "maria.souza", "versao": v}
        bruto.update(campos)
        sessao = {"cgape_sessao": bruto}
        return self.pac._sessao_web_resolvida(sessao), sessao

    def test_prazos_da_sessao(self):
        agora = time.time()
        s, _ = self._resolver()
        self.assertEqual(s["usuario"], "maria.souza")
        # 8 h desde o login
        s, guardado = self._resolver(emitido=agora - self.pac.SESSAO_VALIDADE_MAXIMA_S - 5, ultimo=agora)
        self.assertEqual(s, {})
        self.assertNotIn("cgape_sessao", guardado)
        # 30 min parada
        s, _ = self._resolver(emitido=agora - 3600, ultimo=agora - self.pac.SESSAO_OCIOSA_S - 5)
        self.assertEqual(s, {})
        # emitida "no futuro" (relógio adulterado)
        s, _ = self._resolver(emitido=agora + 3600)
        self.assertEqual(s, {})
        # uso renova o "último uso"
        s, guardado = self._resolver(ultimo=agora - 600)
        self.assertTrue(s)
        self.assertGreater(guardado["cgape_sessao"]["ultimo"], agora - 5)

    def test_versao_trocada_derruba_sessao(self):
        s, _ = self._resolver()
        self.assertTrue(s)
        acesso.alterar_usuario("maria.souza", secoes=["PAC"], por="gestor.admin")
        s, _ = self._resolver(versao=s["versao"])
        self.assertEqual(s, {})
        s, _ = self._resolver()   # cookie novo (novo login) com a versão atual
        self.assertEqual(s["secoes"], ["PAC"])

    def test_acesso_livre_segue_politica_atual(self):
        r = self.post("acesso_livre")
        self.assertTrue(r.get_json()["ok"])
        acesso.salvar_politicas({"acesso_livre_ativo": False}, por="gestor.admin")
        with self.app.test_request_context("/"):
            from flask import session
            session["cgape_sessao"] = {"emitido": time.time(), "ultimo": time.time(), "livre": True}
            self.assertEqual(self.pac._sessao_web_resolvida(session).get("secoes"), [])

    def test_sair_limpa_o_cookie(self):
        self.entrar("maria.souza", SENHA_MARIA)
        self.post("sair")
        cookie = self.cli.get_cookie(self.app.config["SESSION_COOKIE_NAME"])
        if cookie is not None and cookie.value:
            self.assertNotIn("cgape_sessao", self.conteudo_cookie())


class TesteCanalSeguro(BaseWeb):
    """A3: senha só trafega por HTTPS (ou na própria máquina)."""

    def test_login_pela_rede_sem_https_recusado(self):
        rede = {"REMOTE_ADDR": "10.0.0.5"}
        for nome, args in (("login", ["maria.souza", SENHA_MARIA]),
                           ("trocar_senha", ["maria.souza", SENHA_MARIA, "Nova#2026b", "Nova#2026b"])):
            r = self.post(nome, args, environ_base=rede)
            self.assertEqual(r.status_code, 403, nome)
            self.assertIn("HTTPS", r.get_json()["mensagem"])
        # a senha nem chegou a ser conferida
        self.assertNotIn("login_ok", {e["tipo"] for e in self.eventos()})
        # Acesso Livre (sem senha) continua funcionando pela rede
        self.assertTrue(self.post("acesso_livre", environ_base=rede).get_json()["ok"])

    def test_login_por_https_pela_rede_aceito(self):
        r = self.post("login", ["maria.souza", SENHA_MARIA], environ_base={"REMOTE_ADDR": "10.0.0.5"},
                      base_url="https://cgape.exemplo")
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.get_json()["ok"])
        self.assertIn("max-age", r.headers.get("Strict-Transport-Security", ""))

    def test_cookie_secure_httponly_samesite(self):
        with mock.patch.dict(self.app.config, {"SESSION_COOKIE_SECURE": True}):
            r = self.post("login", ["maria.souza", SENHA_MARIA], base_url="https://localhost")
        cab = r.headers.get("Set-Cookie", "")
        self.assertIn("Secure", cab)
        self.assertIn("HttpOnly", cab)
        self.assertIn("SameSite=Lax", cab)
        self.assertIn("Expires=", cab)   # sessão permanente: o cookie tem validade (8 h)
        self.assertEqual(self.app.permanent_session_lifetime.total_seconds(), self.pac.SESSAO_VALIDADE_MAXIMA_S)


class TesteLimites(BaseWeb):
    """M1: limite de tentativas por IP."""

    def test_limite_de_login(self):
        with mock.patch.dict(self.sw.LIMITES, {"login": (3, 60)}):
            for _ in range(3):
                self.assertEqual(self.post("login", ["ninguem.aqui", "x"]).status_code, 200)
            r = self.post("login", ["maria.souza", SENHA_MARIA])
        self.assertEqual(r.status_code, 429)
        self.assertTrue(int(r.headers["Retry-After"]) >= 1)
        self.assertFalse(r.get_json()["ok"])
        self.assertIn("limite_requisicoes", {e["tipo"] for e in self.eventos()})
        # outro IP não é afetado
        with mock.patch.dict(self.sw.LIMITES, {"login": (3, 60)}):
            self.assertEqual(self.post("login", ["maria.souza", SENHA_MARIA],
                                       environ_base={"REMOTE_ADDR": "127.0.0.2"}).status_code, 200)

    def test_limite_geral(self):
        with mock.patch.dict(self.sw.LIMITES, {"geral": (2, 60)}):
            self.post("sair")
            self.post("sair")
            self.assertEqual(self.post("sair").status_code, 429)

    def test_x_forwarded_for_ignorado_sem_proxy(self):
        # B1: sem proxy confiável o cabeçalho não muda o IP (nem fura o limite)
        with mock.patch.dict(self.sw.LIMITES, {"login": (2, 60)}):
            for i in range(2):
                self.post("login", ["ninguem.aqui", "x"], headers={"X-Forwarded-For": f"1.2.3.{i}"})
            r = self.post("login", ["ninguem.aqui", "x"], headers={"X-Forwarded-For": "9.9.9.9"})
        self.assertEqual(r.status_code, 429)
        origens = {e.get("origem") for e in self.eventos() if e["tipo"] == "login_recusado"}
        self.assertNotIn("1.2.3.0", origens)
        self.assertIn("127.0.0.1", origens)


class TesteRequisicoes(BaseWeb):
    """M4 (CSRF), M7 (validação e erros), B8 (autorização declarada)."""

    def test_post_sem_json_recusado(self):
        r = self.cli.post("/api/acesso_livre", data="[]", content_type="text/plain")
        self.assertEqual(r.status_code, 415)
        r = self.cli.post("/api/login", data={"a": "b"})   # formulário HTML
        self.assertEqual(r.status_code, 415)

    def test_origem_de_outro_site_recusada(self):
        r = self.post("acesso_livre", headers={"Origin": "https://site-malicioso.exemplo"})
        self.assertEqual(r.status_code, 403)
        r = self.post("acesso_livre", headers={"Origin": "null"})
        self.assertEqual(r.status_code, 403)
        r = self.post("acesso_livre", headers={"Referer": "https://site-malicioso.exemplo/pagina"})
        self.assertEqual(r.status_code, 403)
        r = self.post("acesso_livre", headers={"Origin": "http://localhost"})
        self.assertEqual(r.status_code, 200)

    def test_corpo_invalido(self):
        casos = [
            ("acesso_livre", {"a": 1}),                 # não é lista
            ("acesso_livre", [1]),                      # argumento demais
            ("login", ["a", "b", "c"]),                 # argumento demais
            ("login", [["lista"], "senha"]),            # tipo errado
            ("login", [True, "senha"]),                 # booleano onde vai texto
        ]
        for nome, corpo in casos:
            r = self.post(nome, corpo)
            self.assertEqual(r.status_code, 400, (nome, corpo))
            self.assertFalse(r.get_json()["ok"])
        r = self.cli.post("/api/acesso_livre", data="[1,", content_type="application/json")
        self.assertEqual(r.status_code, 400)

    def test_corpo_grande_demais(self):
        r = self.cli.post("/api/login", data=b'["' + b"a" * (3 * 1024 * 1024) + b'"]',
                          content_type="application/json")
        self.assertEqual(r.status_code, 413)
        self.assertFalse(r.get_json()["ok"])

    def test_erro_interno_sem_detalhe(self):
        with mock.patch.object(self.pac.acesso, "acesso_livre_permitido",
                               side_effect=RuntimeError(r"segredo em C:\pasta\interna")):
            r = self.post("acesso_livre")
        self.assertEqual(r.status_code, 500)
        corpo = r.get_data(as_text=True)
        self.assertNotIn("segredo", corpo)
        self.assertNotIn("Traceback", corpo)
        self.assertIn("mensagem", r.get_json())

    def test_rotas_sem_sessao(self):
        self.assertEqual(self.post("admin_dados").status_code, 403)
        self.assertEqual(self.post("admin_criar_usuario", [{"usuario": "x.y"}]).status_code, 403)
        self.assertEqual(self.post("prazos_dados").status_code, 401)
        self.assertEqual(self.post("doe_atualizar", [5]).status_code, 401)
        # usuária comum (PAC/MON) não chega às rotas de administração
        self.entrar("maria.souza", SENHA_MARIA)
        self.assertEqual(self.post("admin_dados").status_code, 403)
        self.assertEqual(self.post("resumo_acoes_abrir_de_para").status_code, 403)
        self.assertEqual(self.post("prazos_dados").status_code, 401)

    def test_toda_rota_api_declara_acesso(self):
        publicas = set()
        for regra in self.app.url_map.iter_rules():
            if not regra.rule.startswith("/api/"):
                continue
            view = self.app.view_functions[regra.endpoint]
            self.assertTrue(hasattr(view, "_cgape_acesso"), regra.rule)
            if view._cgape_acesso == self.sw.PUBLICO:
                publicas.add(regra.rule)
            if regra.rule.startswith("/api/admin_"):
                self.assertEqual(view._cgape_acesso, self.sw.ADMIN, regra.rule)
        self.assertEqual(publicas, {"/api/login", "/api/trocar_senha", "/api/acesso_livre", "/api/sair"})


class TesteCabecalhosEConfiguracao(BaseWeb):
    def test_cabecalhos_de_seguranca(self):
        # M5
        r = self.cli.get("/saude")
        h = r.headers
        self.assertEqual(h["X-Content-Type-Options"], "nosniff")
        self.assertEqual(h["X-Frame-Options"], "SAMEORIGIN")
        self.assertEqual(h["Referrer-Policy"], "same-origin")
        self.assertIn("frame-ancestors 'self'", h["Content-Security-Policy"])
        self.assertIn("object-src 'none'", h["Content-Security-Policy"])
        self.assertIn("default-src 'self'", h["Content-Security-Policy-Report-Only"])
        self.assertNotIn("Strict-Transport-Security", h)   # só em HTTPS
        self.assertEqual(self.post("sair").headers["Cache-Control"], "no-store")

    def test_saude_minima(self):
        # B7
        self.assertEqual(self.cli.get("/saude").get_json(), {"ok": True})

    def test_chave_secreta(self):
        # M3
        sem = {k: v for k, v in os.environ.items() if k != "CGAPE_SECRET_KEY"}
        with mock.patch.dict(os.environ, sem, clear=True), mock.patch.object(self.sw, "PRODUCAO", True):
            with self.assertRaises(RuntimeError):
                self.sw._chave_secreta()
        with mock.patch.dict(os.environ, {"CGAPE_SECRET_KEY": "curta"}):
            with self.assertRaises(RuntimeError):
                self.sw._chave_secreta()
        with mock.patch.dict(os.environ, {"CGAPE_SECRET_KEY": "k" * 40}), \
                mock.patch.object(self.sw, "PRODUCAO", True):
            self.assertEqual(self.sw._chave_secreta(), "k" * 40)
        with mock.patch.dict(os.environ, sem, clear=True), mock.patch.object(self.sw, "PRODUCAO", False):
            self.assertEqual(len(self.sw._chave_secreta()), 32)   # aleatória, só fora de produção
        self.assertEqual(self.app.config["MAX_CONTENT_LENGTH"], 2 * 1024 * 1024)

    def test_render_yaml_gera_chave(self):
        with open(os.path.join(apoio.RAIZ, "render.yaml"), encoding="utf-8") as f:
            texto = f.read()
        self.assertRegex(texto, r"key:\s*CGAPE_SECRET_KEY\s*\n\s*generateValue:\s*true")


class TesteFrontEnd(BaseWeb):
    """B2 (links), B3 (onclick com dado do usuário), escapes de aspas."""

    def test_link_so_http(self):
        f = self.pac._link_http_ou_vazio
        for ruim in ("javascript:alert(1)", " JaVaScRiPt:alert(1)", "data:text/html,x", "vbscript:x", "//evil"):
            self.assertEqual(f(ruim), "", ruim)
        self.assertEqual(f("https://www.ba.gov.br/x"), "https://www.ba.gov.br/x")

    def test_painel_admin_sem_onclick_com_login(self):
        with open(painel_admin.__file__, encoding="utf-8") as f:
            codigo = f.read()
        # botões por usuário (login no argumento) usam data-acao/data-usuario
        self.assertNotRegex(codigo, r"""onclick=\\?["']adm(AbrirEditar|AbrirSenha|Desbloquear|Excluir)\(""")
        self.assertIn("data-acao", codigo)

    def test_funcoes_esc_escapam_aspas(self):
        # escapes feitos com textContent/innerHTML não escapam aspas, e o
        # resultado é usado dentro de href="..." (achado novo da correção)
        arquivos = [os.path.join(apoio.RAIZ, n) for n in
                    ("painel_admin.py", "gerar_pptx_pac.py", "resumo_acoes.py", "CGAPE - BALANÇO PAC.py")]
        for caminho in arquivos:
            with open(caminho, encoding="utf-8") as f:
                codigo = f.read()
            for m in re.finditer(r"function\s+(esc\w*|_escCards|escaparHtmlFicha)\s*\([^)]*\)\s*\{(.{0,600}?)\n\s*\}",
                                 codigo, re.S):
                corpo = m.group(2)
                if "innerHTML" in corpo or "&amp;" in corpo:
                    self.assertTrue("&quot;" in corpo or "&#34;" in corpo or "\\x22" in corpo,
                                    f"{os.path.basename(caminho)}: {m.group(1)} não escapa aspas")


if __name__ == "__main__":
    unittest.main()

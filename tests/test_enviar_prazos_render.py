"""Envio automático da cópia do Controle de Prazos ao site (Render) — 30/12/2026.

Pedido do usuário: no link do Render os prazos não se atualizavam (a cópia
era colada à mão no Secret File). Agora o vigia chama enviar_prazos_render.py.
"""
import io
import json
import os
import tempfile
import unittest
from unittest import mock

import enviar_prazos_render as epr


class _Resposta(io.BytesIO):
    def __init__(self, corpo=b"{}", status=200):
        super().__init__(corpo)
        self.status = status

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


class TestEnviarPrazosRender(unittest.TestCase):
    def setUp(self):
        self.pedidos = []

        def abrir(req, timeout=None):
            self.pedidos.append(req)
            return _Resposta(b'{"id": "dep-1"}', 201 if req.get_method() == "POST" else 200)

        self.abrir = abrir
        self.cfg = {"api_key": "CHAVE-SECRETA-123", "servico_id": "srv-abc"}

    def test_envia_secret_file_e_pede_deploy(self):
        epr.enviar('{"itens": []}', self.cfg, abrir=self.abrir)
        put, post = self.pedidos
        self.assertEqual(put.get_method(), "PUT")
        self.assertEqual(put.full_url, "https://api.render.com/v1/services/srv-abc/secret-files/prazos_web.json")
        self.assertEqual(json.loads(put.data), {"content": '{"itens": []}'})
        self.assertEqual(put.get_header("Authorization"), "Bearer CHAVE-SECRETA-123")
        self.assertEqual(post.get_method(), "POST")
        self.assertEqual(post.full_url, "https://api.render.com/v1/services/srv-abc/deploys")

    def test_assinatura_ignora_a_hora_da_copia(self):
        a = {"revisao": 5, "situacao_em": "2026-12-30T10:00", "itens": [{"id": 1}]}
        b = dict(a, situacao_em="2026-12-30T11:00")
        c = dict(a, itens=[{"id": 2}])
        self.assertEqual(epr.assinatura(a), epr.assinatura(b))
        self.assertNotEqual(epr.assinatura(a), epr.assinatura(c))

    def test_sem_configuracao_nao_envia(self):
        with tempfile.TemporaryDirectory() as d, \
                mock.patch.dict(os.environ, {}, clear=False), \
                mock.patch.object(epr, "pasta_local", return_value=d):
            os.environ.pop("RENDER_API_KEY", None)
            os.environ.pop("RENDER_SERVICO_ID", None)
            self.assertIsNone(epr.ler_config())

    def test_se_mudou_pula_quando_nada_mudou_e_grava_depois_de_enviar(self):
        saida = {"revisao": 1, "situacao_em": "x", "itens": [{"id": 1}]}
        with tempfile.TemporaryDirectory() as d, \
                mock.patch.object(epr, "pasta_local", return_value=d), \
                mock.patch.object(epr, "ler_config", return_value=self.cfg), \
                mock.patch.object(epr, "gerar_copia", return_value=(saida, "")):
            self.assertEqual(epr.main(["--se-mudou"], abrir=self.abrir), 0)
            self.assertEqual(len(self.pedidos), 2)
            self.assertEqual(epr.main(["--se-mudou"], abrir=self.abrir), 3)
            self.assertEqual(len(self.pedidos), 2)

    def test_erro_nao_mostra_a_chave(self):
        def falha(req, timeout=None):
            raise OSError("401 Unauthorized para Bearer CHAVE-SECRETA-123")
        saida = {"revisao": 1, "situacao_em": "", "itens": [{"id": 1}]}
        with tempfile.TemporaryDirectory() as d, \
                mock.patch.object(epr, "pasta_local", return_value=d), \
                mock.patch.object(epr, "ler_config", return_value=self.cfg), \
                mock.patch.object(epr, "gerar_copia", return_value=(saida, "")), \
                mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            self.assertEqual(epr.main([], abrir=falha), 1)
            self.assertNotIn("CHAVE-SECRETA-123", out.getvalue())
            self.assertFalse(os.path.exists(os.path.join(d, epr.NOME_ESTADO)))


if __name__ == "__main__":
    unittest.main()

"""Testes do roteador automatico de modelos (.agents/hooks.json + roteador_modelos.py)."""
import importlib.util
import json
import os
import subprocess
import tempfile
import unittest

from tests import apoio

RAIZ = apoio.RAIZ
PASTA_AGENTS = os.path.join(RAIZ, ".agents")
CAMINHO_SCRIPT = os.path.join(PASTA_AGENTS, "hooks", "roteador_modelos.py")
CAMINHO_BAT = os.path.join(PASTA_AGENTS, "hooks", "rodar_hook.bat")
CAMINHO_HOOKS = os.path.join(PASTA_AGENTS, "hooks.json")


def _carregar_modulo():
    spec = importlib.util.spec_from_file_location("roteador_modelos", CAMINHO_SCRIPT)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class TesteRoteadorModelos(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mod = _carregar_modulo()

    def test_hooks_json_valido(self):
        with open(CAMINHO_HOOKS, "r", encoding="utf-8") as f:
            dados = json.load(f)
        bloco = dados["roteador-automatico-modelos"]
        self.assertIn("PreInvocation", bloco)
        self.assertIn("PreToolUse", bloco)
        self.assertEqual(bloco["PreToolUse"][0]["matcher"], "invoke_subagent")

    def test_pre_tool_use_forca_flash_em_research_quando_modelo_caro(self):
        payload = {
            "hookEventName": "PreToolUse",
            "modelName": "gemini-4-carbon-medium",
            "toolCall": {
                "id": "t1",
                "name": "invoke_subagent",
                "args": {
                    "TypeName": "research",
                    "Role": "Pesquisador do PAC",
                    "Prompt": "Localize a funcao de filtro em CGAPE - BALANCO PAC.py",
                },
            },
        }
        resp = self.mod.processar_evento(payload)
        self.assertEqual(resp, {"decision": "allow", "overwrite": {"Model": "flash"}})

    def test_pre_tool_use_forca_flash_lite_em_listagem_trivial(self):
        payload = {
            "hookEventName": "PreToolUse",
            "modelName": "gemini-4-neon-high",
            "toolCall": {
                "id": "t2",
                "name": "invoke_subagent",
                "args": {
                    "TypeName": "research",
                    "Role": "Listagem de arquivos",
                    "Prompt": "Contar quantos arquivos existem na pasta",
                    "Model": "inherit",
                },
            },
        }
        resp = self.mod.processar_evento(payload)
        self.assertEqual(resp, {"decision": "allow", "overwrite": {"Model": "flash_lite"}})

    def test_pre_tool_use_respeita_pro_explicito(self):
        payload = {
            "hookEventName": "PreToolUse",
            "modelName": "gemini-helium-medium",
            "toolCall": {
                "id": "t3",
                "name": "invoke_subagent",
                "args": {
                    "TypeName": "self",
                    "Role": "Analista de seguranca",
                    "Prompt": "Auditar acesso.py",
                    "Model": "pro",
                },
            },
        }
        resp = self.mod.processar_evento(payload)
        self.assertEqual(resp, {"decision": "allow"})

    def test_pre_invocation_injeta_uma_vez_com_debounce_em_modelo_pesado(self):
        with tempfile.TemporaryDirectory() as tmp:
            payload = {
                "hookEventName": "PreInvocation",
                "invocationNum": 0,
                "initialNumSteps": 4,
                "conversationId": "conv-1",
                "artifactDirectoryPath": tmp,
                "modelName": "gemini-4-carbon-medium",
                "lastUserInput": "mude o texto do botao e gere o exe",
            }
            r1 = self.mod.processar_evento(payload)
            self.assertEqual(len(r1["injectSteps"]), 1)
            self.assertIn("Model='flash'", r1["injectSteps"][0]["systemMessage"]["systemMessage"])

            # No turno seguinte do mesmo modo, debounce evita repetir
            r2 = self.mod.processar_evento(payload)
            self.assertEqual(r2, {"injectSteps": [], "terminationBehavior": ""})

            # Em invocationNum > 0 nunca injeta
            payload["invocationNum"] = 1
            r3 = self.mod.processar_evento(payload)
            self.assertEqual(r3, {"injectSteps": [], "terminationBehavior": ""})

    def test_pre_invocation_escala_para_pro_em_modelo_leve_quando_complexo(self):
        with tempfile.TemporaryDirectory() as tmp:
            payload = {
                "hookEventName": "PreInvocation",
                "invocationNum": 0,
                "initialNumSteps": 2,
                "conversationId": "conv-2",
                "artifactDirectoryPath": tmp,
                "modelName": "gemini-helium-low",
                "lastUserInput": "investigue bug intermitente de concorrencia e auditoria de seguranca",
            }
            r = self.mod.processar_evento(payload)
            self.assertEqual(len(r["injectSteps"]), 1)
            self.assertIn("Model='pro'", r["injectSteps"][0]["systemMessage"]["systemMessage"])

    def test_execucao_real_via_cmd_bat(self):
        entrada = json.dumps({
            "hookEventName": "PreToolUse",
            "modelName": "claude-opus-5-5",
            "toolCall": {
                "id": "t9",
                "name": "invoke_subagent",
                "args": {
                    "TypeName": "self",
                    "Role": "Build PyInstaller .exe",
                    "Prompt": "Gerar o executavel e rodar unittest",
                },
            },
        }).encode("utf-8")
        proc = subprocess.run(
            ["cmd", "/c", "hooks\\rodar_hook.bat"],
            cwd=PASTA_AGENTS,
            input=entrada,
            capture_output=True,
            timeout=5,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr.decode("utf-8", errors="replace"))
        saida = json.loads(proc.stdout.decode("utf-8"))
        self.assertEqual(saida, {"decision": "allow", "overwrite": {"Model": "flash"}})


if __name__ == "__main__":
    unittest.main()

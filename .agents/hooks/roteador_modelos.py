"""Hook automatico de roteamento de modelos para economizar creditos no Antigravity.

Atua silenciosamente em dois momentos (sem exigir que o usuario pergunte nada):
1) PreInvocation (invocationNum == 0): analisa o modelo ativo na janela e o
   pedido do usuario, injetando instrucoes automaticas para delegar tarefas
   mecanicas/buscas a subagentes leves ('flash'/'flash_lite') quando o modelo
   principal for caro, ou escalar para subagente 'pro' quando o modelo
   principal for leve e a tarefa for de alta complexidade.
2) PreToolUse (invoke_subagent): garante que subagentes de pesquisa ('research')
   ou execucao operacional nao herdem modelos caros por omissao ('inherit'),
   reescrevendo Model para 'flash' ou 'flash_lite' automaticamente.
"""
import json
import os
import sys
import unicodedata


MODELOS_PESADOS = ("carbon", "neon", "opus", "sonnet", "argon")
MODELOS_LEVES = ("helium", "hydrogen", "flash")

TERMOS_ALTA_COMPLEXIDADE = (
    "concorrencia",
    "race condition",
    "intermitente",
    "travando",
    "arquitetura",
    "seguranca",
    "auditoria",
    "corromp",
    "falhou duas vezes",
    "nao funciona de jeito nenhum",
    "deadlock",
)

TERMOS_TRIVIAIS_PESQUISA = (
    "listar",
    "listagem",
    "contar",
    "contagem",
    "inventario",
    "checar arquivo",
)

TERMOS_OPERACIONAIS_SUBAGENTE = (
    "build",
    "pyinstaller",
    "empacot",
    ".exe",
    "unit test",
    "unittest",
    "rodar testes",
    "execucao de testes",
    "git ",
    "commit",
    "css",
    "rotulo",
    "busca",
    "leitura",
    "mecanica",
)


def _normalizar(texto: str) -> str:
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(texto))
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return sem_acento.lower()


def _classificar_modelo_principal(model_name: str) -> str:
    m = _normalizar(model_name)
    if not m or "orchestrator" in m:
        return "orquestrador"
    if any(p in m for p in MODELOS_PESADOS):
        return "pesado"
    if any(p in m for p in MODELOS_LEVES):
        return "leve"
    if "pro" in m and "flash" not in m:
        return "pesado"
    return "neutro"


def _ler_estado(artifact_dir: str) -> dict:
    if not artifact_dir:
        return {}
    caminho = os.path.join(artifact_dir, "scratch", ".roteador_modelos.json")
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            dados = json.load(f)
            return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _salvar_estado(artifact_dir: str, estado: dict) -> None:
    if not artifact_dir:
        return
    pasta = os.path.join(artifact_dir, "scratch")
    caminho = os.path.join(pasta, ".roteador_modelos.json")
    try:
        os.makedirs(pasta, exist_ok=True)
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(estado, f, ensure_ascii=False)
    except Exception:
        pass


def tratar_pre_tool_use(payload: dict) -> dict:
    tool_call = payload.get("toolCall") or {}
    if tool_call.get("name") != "invoke_subagent":
        return {"decision": "allow"}

    args = tool_call.get("args") or {}
    modelo_sub = _normalizar(args.get("Model") or "")

    # Respeita escolha explicita ja otimizada pelo agente
    if modelo_sub in ("flash_lite", "flash", "pro"):
        return {"decision": "allow"}

    perfil_principal = _classificar_modelo_principal(payload.get("modelName") or "")
    type_name = _normalizar(args.get("TypeName") or "")
    role_e_prompt = _normalizar(f"{args.get('Role', '')} {args.get('Prompt', '')[:240]}")

    if type_name == "research":
        if any(t in role_e_prompt for t in TERMOS_TRIVIAIS_PESQUISA):
            return {"decision": "allow", "overwrite": {"Model": "flash_lite"}}
        if perfil_principal in ("pesado", "neutro", "orquestrador"):
            return {"decision": "allow", "overwrite": {"Model": "flash"}}

    if type_name == "self" and perfil_principal == "pesado":
        if any(t in role_e_prompt for t in TERMOS_OPERACIONAIS_SUBAGENTE):
            return {"decision": "allow", "overwrite": {"Model": "flash"}}

    return {"decision": "allow"}


def tratar_pre_invocation(payload: dict) -> dict:
    vazio = {"injectSteps": [], "terminationBehavior": ""}
    if payload.get("invocationNum", 0) != 0:
        return vazio

    model_name = payload.get("modelName") or "auto"
    perfil = _classificar_modelo_principal(model_name)
    entrada = _normalizar(payload.get("lastUserInput") or "")
    num_steps = int(payload.get("initialNumSteps") or 0)
    conv_id = payload.get("conversationId") or "default"
    artifact_dir = payload.get("artifactDirectoryPath") or ""

    alta_comp = any(t in entrada for t in TERMOS_ALTA_COMPLEXIDADE)

    mensagens = []
    chave_modo = f"{perfil}:{'complexa' if alta_comp else 'padrao'}"

    estado = _ler_estado(artifact_dir)
    estado_conv = estado.get(conv_id) if isinstance(estado.get(conv_id), dict) else {}

    if estado_conv.get("ultimoModo") != chave_modo:
        if perfil == "pesado" and not alta_comp:
            mensagens.append(
                f"ROTEADOR AUTOMATICO DE MODELOS ATIVO (janela atual: {model_name}). "
                "Gerencie o custo de forma 100% automatica, sem pedir ao usuario para trocar modelo: "
                "(1) Nao leia arquivos grandes inteiros neste contexto — delegue varreduras e buscas a "
                "invoke_subagent(TypeName='research', Model='flash'); "
                "(2) Para tarefas mecanicas, baterias de testes ou empacotamento do .exe, planeje em 1 passo "
                "curto e delegue a execucao completa a invoke_subagent(TypeName='self', Model='flash'); "
                "(3) Agrupe chamadas de ferramentas independentes no mesmo turno."
            )
            estado_conv["ultimoModo"] = chave_modo
        elif perfil == "leve" and alta_comp:
            mensagens.append(
                f"ROTEADOR AUTOMATICO DE MODELOS ATIVO (janela atual: {model_name}). "
                "Tarefa de alta complexidade detectada em modelo economico. Se envolver logica critica em "
                "multiplos arquivos, seguranca ou bug dificil, delegue automaticamente o diagnostico/correcao "
                "central a invoke_subagent(TypeName='self', Model='pro') e rode testes/build localmente."
            )
            estado_conv["ultimoModo"] = chave_modo

    faixa_longa = 100 if num_steps >= 100 else (50 if num_steps >= 50 else 0)
    if faixa_longa and estado_conv.get("avisoContexto", 0) < faixa_longa:
        mensagens.append(
            f"HIGIENE AUTOMATICA DE CONTEXTO ({num_steps} passos acumulados): "
            "Priorize delegar leituras e execucoes longas a subagentes com Model='flash' para nao inflar "
            "ainda mais este historico."
        )
        estado_conv["avisoContexto"] = faixa_longa

    if not mensagens:
        return vazio

    estado[conv_id] = estado_conv
    _salvar_estado(artifact_dir, estado)

    return {
        "injectSteps": [
            {"systemMessage": {"systemMessage": " ".join(mensagens)}}
        ],
        "terminationBehavior": "",
    }


def processar_evento(payload: dict) -> dict:
    evento = payload.get("hookEventName") or ""
    if evento == "PreToolUse":
        return tratar_pre_tool_use(payload)
    if evento == "PreInvocation":
        return tratar_pre_invocation(payload)
    return {}


def main() -> int:
    bruto = sys.stdin.buffer.read().decode("utf-8", errors="replace").strip()
    if not bruto:
        sys.stdout.buffer.write(b"{}\n")
        return 0
    try:
        payload = json.loads(bruto)
    except Exception:
        sys.stdout.buffer.write(b"{}\n")
        return 0

    resposta = processar_evento(payload if isinstance(payload, dict) else {})
    saida = json.dumps(resposta, ensure_ascii=False) + "\n"
    sys.stdout.buffer.write(saida.encode("utf-8"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

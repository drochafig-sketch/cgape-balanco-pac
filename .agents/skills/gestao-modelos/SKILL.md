---
name: gestao-modelos
description: >-
  Protocolo automático de roteamento de modelos e economia de créditos no
  Antigravity. Referência complementar para delegação automática via subagentes
  (flash_lite, flash, pro), hooks em .agents/hooks.json e comparação entre
  Gemini Helium, Hydrogen, Carbon, Neon, Orchestrator e Claude Sonnet/Opus.
---

# Roteamento Automático de Modelos e Economia de Créditos

A gestão de modelos neste projeto opera **automaticamente** em toda conversa (via `AGENTS.md` + `.agents/hooks.json`), sem exigir que o usuário pergunte qual modelo usar.

---

## 1. Como o Roteamento Automático Funciona nos Bastidores

1. **Se a janela estiver em modelo pesado (`Carbon`, `Neon`, `Claude Sonnet/Opus`):**
   - O hook `PreInvocation` detecta o modelo de alto custo automaticamente no início do turno.
   - Leituras de arquivos grandes (`CGAPE - BALANÇO PAC.py`), buscas no código e logs vão automaticamente para `invoke_subagent(TypeName="research", Model="flash")` (ou `"flash_lite"` para listagens triviais).
   - Tarefas mecânicas, execução de `unittest`, empacotamento do `.exe` no PyInstaller e operações Git são planejadas em 1 passo curto e delegadas para `invoke_subagent(TypeName="self", Model="flash")`.
   - O hook `PreToolUse` intercepta `invoke_subagent` e impede que subagentes de pesquisa/execução operacional herdem modelos caros por omissão (`inherit` → `flash`).

2. **Se a janela estiver em modelo econômico (`Helium`, `Hydrogen`):**
   - Tarefas rotineiras rodam direto no modelo leve com custo mínimo.
   - Quando o pedido envolve alta complexidade (segurança, concorrência, arquitetura, bug difícil), o hook `PreInvocation` orienta a escalar automaticamente o núcleo crítico para `invoke_subagent(TypeName="self", Model="pro")`, mantendo testes e build localmente.

3. **Se a janela estiver em `Orchestrator` (configuração ideal de 1 clique):**
   - O próprio Antigravity já divide cada turno entre o Planner (`Neon`/`Carbon`) em leitura e o Executor (`Helium`) na implementação, somando-se à proteção automática de subagentes (`PreToolUse`).

---

## 2. Matriz de Referência (Caso precise consultar cotas e limites)

| Perfil da Tarefa | Execução Automática via Subagente | Modelo Ideal no Seletor Fixo | Observação de Créditos |
| :--- | :--- | :--- | :--- |
| **Checagens triviais / inventário** | `Model: "flash_lite"` | `Orchestrator` ou `Helium (Low)` | Consumo mínimo. |
| **Buscas, HTML/CSS, testes, `.exe`, Git** | `Model: "flash"` | `Orchestrator` ou `Helium (Medium)` | Evita queimar cota principal lendo arquivos enormes ou aguardando builds. |
| **Features e bugs do dia a dia** | Planejamento local + execução `flash` | `Orchestrator` | Melhor equilíbrio custo-benefício em 100% das sessões. |
| **Segurança, concorrência, bug severo** | Escalonamento automático p/ `Model: "pro"` | `Orchestrator` ou `Carbon`/`Neon` | Claude Sonnet/Opus usa cota separada em planos Pro/Ultra pessoais e PAYG direto em Workspace. |

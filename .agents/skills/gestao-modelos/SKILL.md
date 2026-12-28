---
name: gestao-modelos
description: >-
  Guia e protocolo prático para escolher o modelo ideal do Antigravity (Gemini
  Helium, Hydrogen, Carbon, Neon, Orchestrator, Claude Sonnet/Opus) e o nível
  de raciocínio (Low, Medium, High, Extra) para cada tarefa, com foco em
  economizar créditos e preservar a cota de 5 horas e semanal. Use esta skill
  sempre que o usuário perguntar qual modelo usar, quiser economizar créditos
  ou cota, planejar uma sequência de tarefas por custo-benefício, ou pedir
  orientação sobre subagentes e modos autônomos (/plan, /goal, /swarm, /boost).
---

# Gestão de Modelos e Economia de Créditos

Esta skill define **qual modelo e nível de esforço usar em cada tipo de tarefa** e **como o próprio agente deve agir** para reduzir o consumo de cota e de créditos pagos (AI Credits / PAYG).

---

## 1. Resposta Rápida (Quando o usuário perguntar "Qual modelo uso?")

Sempre que o usuário descrever uma tarefa e perguntar qual modelo selecionar, responda de forma direta em até 4 linhas:

1. **Modelo + Nível recomendado:** ex.: `Orchestrator (Planner: Neon High | Executor: Helium Medium)` ou `Gemini Helium (Low)`.
2. **Motivo econômico:** 1 frase explicando por que essa escolha entrega o resultado gastando menos créditos.
3. **Como preparar o prompt:** se vale rodar `/plan` antes, abrir conversa nova ou usar `/compact`.
4. **Plano B (se a cota estiver no fim):** alternativa mais leve ou de outra piscina de cota.

---

## 2. Matriz de Escolha de Modelo por Tarefa

| Faixa | Modelo + Esforço Recomendado | Quando Usar (Geral) | Exemplos no Projeto (CGAPE / Python / Web) | Impacto em Cota / Créditos |
| :--- | :--- | :--- | :--- | :--- |
| **1. Econômica (Execução direta)** | **Gemini Helium (`Low` ou `Medium`)** *(ou Gemini Hydrogen)* | Tarefas claras, mecânicas, de 1 arquivo, comandos de terminal, buscas rápidas ou textos simples. | Ajustar rótulo/cor HTML-CSS, rodar `unittest`, gerar `.exe` no PyInstaller, `git status/fetch/commit`, ler `cgape.log`, criar teste unitário simples. | **Mínimo.** Maior folga de cota. *(Atenção: o padrão do Helium é `High`; reduza para `Low` ou `Medium` em tarefas simples!)* |
| **2. Dia a Dia (Melhor Custo-Benefício)** | **Orchestrator** *(Planner: `Neon` ou `Carbon` \| Executor: `Helium`)* | **80% do trabalho de código:** features novas, bugs em múltiplos arquivos, refatorações com bateria de testes. | Alterar regra no `CGAPE - BALANÇO PAC.py` + atualizar painel HTML + criar e rodar teste em `tests/`, mexer em `resumo_acoes.py` ou `gerar_pptx_pac.py`. | **Baixo a Moderado.** O modelo caro só planeja/revisa em leitura; o `Helium` faz as buscas, edições e testes pesados gastando muito menos tokens. |
| **3. Análise Fria (Poucos turnos)** | **Gemini Carbon (`Medium`)** ou **Gemini Neon (`Medium` / `High`)** | Conversas curtas (1 a 4 mensagens) onde cada passo exige raciocínio profundo, sem dezenas de edições braçais. | Revisão de segurança (`acesso.py`, `seguranca.py`), desenhar lógica complexa de datas/avanço de obra/índice de desempenho, diagnosticar causa-raiz de bug sutil. | **Moderado a Alto** se a conversa ficar longa. Ideal para diagnosticar/planejar e depois trocar para `Helium` ou `Orchestrator` na execução. |
| **4. Artilharia Pesada (Cirúrgico)** | **Gemini Carbon (`High`)**, **Gemini Neon (`Extra`)**, **Claude Sonnet 5.5** ou **Claude Opus 5.5** | Somente quando `Orchestrator` falhar 2 vezes, bugs severos de concorrência/encoding ou arquitetura crítica do zero. | Condição de corrida em `VIGIAR_GITHUB.ps1`, travamento obscuro do PyInstaller/pywebview, refatoração estrutural crítica. | **Muito Alto.** Usar somente com escopo fechado e em conversa limpa (pouco histórico). |

---

## 3. Regras Críticas sobre Cotas, Níveis de Esforço e Claude

1. **Nível de pensamento (`Thinking Level`) queima créditos:**
   - Os tokens internos de raciocínio entram na conta de uso.
   - `Gemini Neon` e `Gemini Helium` vêm por padrão em **`High`**.
   - Use **`Low`** para tarefas triviais, **`Medium`** para código rotineiro, **`High`** para problemas com várias restrições, e reserve **`Extra` (`xhigh`)** apenas para impasses reais.
2. **Atenção redobrada com Claude Sonnet 5.5 / Claude Opus 5.5 (Modelos Parceiros):**
   - **Planos pessoais (Google AI Pro / Ultra):** usam uma **piscina de cota separada** da família Gemini. Servem como "reserva estratégica" quando a janela de 5h do Gemini está acabando, mas esgotam muito mais rápido (especialmente o Opus).
   - **Planos Google Workspace / Team / PAYG:** modelos de terceiros **não possuem franquia gratuita** — consomem diretamente os créditos pré-pagos da organização a preço de API desde o primeiro token.
3. **Trava contra gasto involuntário de créditos extras (`AI Credit Overages`):**
   - Para não gastar saldo de créditos comprados após atingir 100% da franquia de 5h, desligue **Enable AI credit overages** em `Settings > Usage` (ou `/settings` → `Use AI Credits: off` na CLI). Assim o Antigravity apenas aguarda a renovação gratuita de 5h.

---

## 4. Protocolo Operacional do Agente (Obrigatório quando ativa)

Quando esta skill estiver carregada na conversa, o próprio agente deve aplicar estas práticas para poupar os créditos do usuário:

1. **Delegar pesquisas pesadas a subagentes baratos (`invoke_subagent`):**
   - Ao precisar vasculhar muitos arquivos ou ler trechos de arquivos enormes (como `CGAPE - BALANÇO PAC.py`) apenas para localizar linhas/funções, delegue ao subagente `research` passando explicitamente:
     - `Model: "flash_lite"` para listagens, contagens, checagens simples ou triagem rápida.
     - `Model: "flash"` para busca no código, leitura de logs e resumo de contexto.
   - Isso evita despejar milhares de linhas na janela de contexto principal (que pode estar rodando em um modelo caro) e evita herdar (`inherit`) um modelo pesado sem necessidade.
2. **Agrupar chamadas de ferramentas no mesmo turno (Batching):**
   - Cada turno adicional reenvia **todo o histórico da conversa**. Faça todas as leituras (`read_file`), buscas e edições (`edit_file`) independentes em paralelo no mesmo turno, e encadeie validações no terminal em um único comando.
3. **Avisar em 1 linha quando houver desperdício claro:**
   - Se a conversa já estiver muito longa: sugira usar `/compact` ou abrir uma nova conversa antes da próxima tarefa.
   - Se o usuário estiver prestes a rodar `/goal`, `/boost` ou `/swarm`: lembre-o de validar o escopo com `/plan` primeiro e conferir a barra em `Settings > Usage` (`/usage`).
   - Em sessões `/swarm`, atribua sempre `Gemini Helium` aos workers de implementação/busca e reserve `Neon`/`Carbon` apenas ao coordenador ou revisor.

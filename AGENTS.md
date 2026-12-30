# Instruções para assistentes de IA (Claude, Antigravity e outros)

Este arquivo vale para qualquer assistente que trabalhe neste projeto.
Responda sempre em **português**.

## O projeto

**CGAPE - BALANÇO PAC**: painel de acompanhamento das ações do PAC e do
Monitoramento. Roda de dois jeitos:

- **Programa de desktop** (`CGAPE - BALANCO PAC.exe`, pywebview), que é o
  uso principal;
- **site** (`servidor_web.py`, Flask; ver `DEPLOY_WEB.md`).

Arquivos principais:

| Arquivo | O que faz |
|---|---|
| `CGAPE - BALANÇO PAC.py` | Programa principal: lê a planilha PAC, monta o dash e as APIs (arquivo grande) |
| `gerar_pptx_pac.py` | Apresentação CGAPE (PPTX e HTML) |
| `resumo_acoes.py`, `relatorio_monitoramento.py`, `hierarquia_secretaria.py` | Monitoramento (base "Ações do Cronograma.xlsx", vinda do INFORMS/CONDER) |
| `controle_prazos.py` | Controle de Prazos |
| `doe_monitor.py`, `doe_analisar.py` | Diário Oficial (DOE) |
| `acesso.py`, `seguranca.py`, `painel_admin.py` | Login, permissões, auditoria |
| `dominio.py`, `datas.py`, `conversoes.py`, `indice_desempenho.py` | Colunas da planilha, datas, limpeza de textos, Índice de Desempenho |
| `relogio.py`, `config.py`, `registro.py` | Hora da Bahia, caminhos de rede, log |
| `importar_cronograma.py` | Baixa a base do Monitoramento do serviço da CONDER |

## Ambiente

- Python do projeto: `.venv\Scripts\python.exe` (Python 3.15). **Não** use o
  `Scripts\python.exe` da raiz, que aponta para um Python que não existe mais.
- **Não instale dependências novas sem perguntar ao usuário.**
- Testes (unittest, sem instalar nada):

  ```
  .venv\Scripts\python.exe -m unittest discover -s tests -t .
  ```

  Os testes do modo web precisam do Flask (`requirements-web.txt`). Ele não
  está instalado na `.venv` local, então esses testes falham aqui; isso é
  esperado.

## Regras do projeto (decisões do usuário)

1. **O repositório no GitHub é PÚBLICO.** Nunca ponha no código, nos commits
   ou em arquivos versionados: senhas, nomes de pessoas, e-mails, CPF ou
   listas de alerta. Senhas ficam só como hash PBKDF2 com sal (`acesso.py`).
   Usuários e alertas do DOE ficam em arquivos **fora do Git**, na pasta de
   rede.
2. **"Hoje" e "agora" são sempre no horário da Bahia**: use
   `relogio.hoje_bahia()` e `relogio.agora_bahia()`, nunca
   `datetime.now()` ou `date.today()`. Um teste (`tests/test_relogio.py`)
   barra isso.
3. **Planilhas:** a planilha PAC oficial vem da pasta "2026" e é copiada
   pelo vigia. Não a "restaure" a partir do Git. Não apague planilhas de
   entrada nem saídas existentes. Não commite à mão
   "Ações do Cronograma.xlsx" (o GitHub Actions cuida dela; o vigia é a
   reserva).
4. **Não invente regra de negócio.** Se não souber se algo é bug ou
   intenção (ex.: um filtro que esconde ações), pergunte ao usuário.
5. Status/Fase em branco aparecem como **"NÃO INFORMADO"**. Secretaria
   vazia no Monitoramento aparece como **"NÃO INFORMADA"**.
6. **Avanço da obra (%)**: a coluna mistura formato número e formato %.
   A leitura usa o formato da célula (`_normalizar_avanco_pelo_formato`).
   Não volte à regra antiga "valor < 1 → ×100".
7. **Não reintroduza o MAPA MENTAL do PAC**, que foi removido a pedido do
   usuário. O mapa mental do Controle de Prazos é outro e continua.
8. Nomes internos de funções e rotas continuam os mesmos quando um nome
   visível muda (ex.: "Ações em Monitoramento" usa `resumo_acoes.py`).

## Fluxo de trabalho

- **Um assistente de cada vez** na mesma tarefa e no mesmo arquivo. Antes
  de começar, rode `git status` e `git diff` para ver se outro assistente
  deixou mudanças pela metade.
- **Sempre `git fetch` antes de commitar ou enviar.** O usuário também
  trabalha de outra máquina, e o vigia (`VIGIAR_GITHUB.ps1`) faz commits e
  push automáticos das planilhas no `master`.
- **Teste antes de corrigir:** para um bug, escreva primeiro um teste em
  `tests/` que falhe, depois corrija. Rode os testes antes de gerar o .exe.
- Commits pequenos, um por assunto, com mensagem em português.
- Ao mudar código, o usuário quer o **.exe atualizado e o GitHub
  atualizado** ("atualize o html" também quer dizer gerar o .exe).

## Gerar o .exe

1. Confira que o programa está **fechado** e que **não há outro PyInstaller
   rodando** (o vigia também gera o .exe sozinho). Dois builds ao mesmo
   tempo corrompem o .exe.
2. `.venv\Scripts\python.exe -m PyInstaller --noconfirm "CGAPE - BALANCO PAC.spec"`
   (leva cerca de 10 minutos). Módulo novo importado só dentro de função
   precisa entrar em `hiddenimports` no `.spec`.
3. Abra o `dist\CGAPE - BALANCO PAC.exe` e espere uns 25 segundos para ver
   se ele fica aberto. Só então copie para a raiz. Logo após o build ele às
   vezes fecha nas primeiras tentativas (antivírus); repita antes de
   concluir que quebrou.
4. Ao testar pelo terminal, remova a variável `PYTHONIOENCODING`, que faz
   o .exe fechar com código 1.

Planilhas, imagens e a pasta "APRESENTAÇÃO - CGAPE" são lidas ao lado do
.exe; trocar só esses arquivos não exige gerar o .exe de novo.

## Automações (30/12/2026)

- **Na nuvem (GitHub Actions, não dependem de computador ligado):**
  `.github/workflows/cronograma.yml` (Ações do Cronograma, a cada hora) e
  `.github/workflows/exe.yml` (testes + .exe a cada mudança de código, na
  release "exe-atual").
- **No vigia (`VIGIAR_GITHUB.ps1`)**, porque usam as pastas de rede X: e S:
  (planilha PAC, Controle de Prazos → Render, SEAP, espelho COAHS). Pode
  rodar em vários PCs da rede: só um trabalha por vez e outro assume em até
  15 min se ele desligar. O vigia baixa o .exe da nuvem e só gera localmente
  se a nuvem falhar por 45 min.

## Onde olhar quando algo der errado

O log fica em `%LOCALAPPDATA%\CGAPE\cgape.log`.

## Economia automática de créditos (roteamento de modelos)

Faça a gestão de modelos de forma **100% automática**, sem esperar o usuário perguntar qual modelo usar:

1. **Triagem silenciosa a cada pedido:** classifique a complexidade da tarefa imediatamente e delegue o trabalho pesado para o subagente do porte certo (`invoke_subagent`):
   - **Checagens rápidas / listagens / contagens** → `Model="flash_lite"`.
   - **Buscas em arquivos grandes (`CGAPE - BALANÇO PAC.py`), leitura de logs, edições diretas/mecânicas, execução de `unittest`, build do `.exe` (PyInstaller) e Git** → delegue automaticamente a `research` (leitura) ou `self` (edição/comandos) com **`Model="flash"`**, poupando modelos principais caros.
   - **Lógica crítica / segurança / bugs complexos** → se a conversa principal estiver em modelo leve (`Helium`/`Hydrogen`), escale automaticamente o núcleo difícil para `invoke_subagent(TypeName="self", Model="pro")` e mantenha testes e build localmente.
2. **Menos turnos = menos créditos:** agrupe leituras, buscas e edições independentes no mesmo turno e encadeie comandos relacionados no terminal.


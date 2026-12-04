# Relatório da revisão — correção de bugs e refatoração (04/12/2026)

Branch `revisao/bugs-refatoracao`, a partir do `master` de 04/12/2026. Nada
desta branch foi para o `master` nem para o `.exe` em uso: isso depende de
aprovação.

## Resumo

- **Não havia bug errando números hoje.** Os achados eram riscos: situações
  que não acontecem nos dados atuais, mas que quebrariam o programa ou
  sumiriam com valores se acontecessem. Todos os de gravidade Alta e Média
  foram corrigidos, cada um com um teste escrito antes da correção, que
  falhava com o código antigo.
- **Saídas iguais.** Com a mesma planilha, o código da branch gera as
  mesmas saídas que o código de antes. A comparação cobre 12 arquivos de
  dados, o HTML da Apresentação, o PPTX e o PDF (detalhes em
  [Verificação](#verificação)).
- **Arquivo principal menor.** Caiu de 22.031 para 21.343 linhas. Colunas,
  datas, limpeza de textos e o Índice de Desempenho ficam agora em módulos
  próprios, com testes.
- **Testes.** O projeto passou a ter 18 testes automáticos (`tests/`).

## Como rodar os testes

Na pasta do projeto, com o Python do `.venv`:

```
.venv\Scripts\python.exe -m unittest discover -s tests -t .
```

Não precisa instalar nada: os testes usam o `unittest`, que já vem com o
Python. Leva cerca de 15 segundos e termina com `OK`.

## Decisões tomadas por você durante a revisão

| Pergunta | Decisão |
|---|---|
| Status/Fase em branco na planilha | Aparece como **"NÃO INFORMADO"** (antes virava o texto "nan") |
| Grupos com investimento zero nos gráficos de Fase e Termo de Compromisso | Continuam **ocultos** (é intencional, não mudou) |
| Ferramentas pytest/ruff | Ainda não decidido. **Nada foi instalado** |
| Tamanho da refatoração | **Conservadora:** mesmos nomes, mesmo comportamento |
| "Hoje" do sistema | Sempre no **horário da Bahia**, também no servidor web |

## Achados e o que foi feito

| # | Gravidade | Achado | O que foi feito | Commit |
|---|---|---|---|---|
| 1 | Alta | Sem a planilha PAC, o programa fechava sem mensagem: o erro acontecia antes do aviso "Planilha não encontrada" | O aviso amigável aparece | `1737102` |
| 2 | Média | Prazos, DOE e login usavam o relógio da máquina. No servidor web (UTC), entre 21h e 0h, o "vence hoje" e os atrasos erravam por 1 dia | `relogio.py`: um só "hoje/agora", no horário da Bahia. Depois foi estendido aos nomes de arquivo exportados e aos carimbos do Monitoramento, Sistema Prisional e Apresentação | `c3def3a`, `5bce07d` |
| 3 | Média | Trimestre, semestre e Obra Não Iniciada usavam o dia em que a planilha foi aberta. Com o programa aberto de um dia para o outro, ficavam desatualizados | Essas colunas são recalculadas quando a data muda | `67d46c6` |
| 4 | Média | Status/Fase em branco viravam "nan" nos filtros e gráficos | Viram "NÃO INFORMADO" (decisão sua). A Ficha Cadastral continua mostrando a cláusula como antes | `a03e92a` |
| 5 | Média | "1.234" era lido como 1,234 e "1.234.567" virava **0 sem aviso** (PAC e Monitoramento) | `conversoes.numero_br`: um leitor só, que entende o milhar com ponto. O que não for número vai para o log | `e462929` |
| 6 | Baixa | Gráficos de Fase/Termo escondem grupos com investimento 0 | **Mantido** (decisão sua: é intencional) | — |
| 7 | Baixa | Falha na leitura dos hiperlinks da planilha passava em silêncio | Vai para o log. O modo `read_only` não lê hiperlinks, então a abertura ficou como estava | `64f55d0` |
| 8 | Baixa | `except: pass` escondendo erros no login, nos Prazos, no Sistema Prisional, no DOE e nos logos do PDF | Cada um registra no log. O comportamento não mudou | `64f55d0` |
| 9 | Baixa | Caminhos de rede repetidos em 6 arquivos | Centralizados em `config.py` (mesmos valores) | `d6ea8c2` |
| 10 | Baixa | Primeira versão do Índice de Desempenho, sem uso e com pesos diferentes dos atuais | Removida. O comentário da metodologia foi corrigido ("6 critérios: 4 por ação, 2 por secretaria") | `1952e83` e o commit deste relatório |
| 11 | Baixa | Imports sem uso | Removidos (`sistema_prisional`, e os que sobraram da extração no principal) | `1952e83` |
| 12 | Média | Arquivo principal grande, `print` como log, sem type hints | Ver [Refatoração](#refatoração) | vários |
| 13 | Média | Sem testes | 18 testes | vários |

### O que ficou de fora de propósito

- **Os dois blocos `if False and` do Controle de Qualidade continuam.** São
  o aviso "Valor Contratado não bate com o detalhamento", desligado em
  24/11 a seu pedido. O comentário diz que ficaram "para referência".
  Removo se você preferir.
- **Os scripts de linha de comando seguem com `print` e o relógio da
  máquina:** `importar_cronograma`, `doe_analisar`, `baixar_relatorio_seap`
  e `gerar_pptx_pac` rodado direto. Ali o `print` é a resposta para quem
  roda o script, e o vigia lê a saída do `importar_cronograma`.
- **O arquivo principal continua lendo a planilha ao ser importado**, e o
  HTML/JS continua dentro de strings Python. Mudar isso é uma reforma
  grande, fora do escopo "conservador".

## Refatoração

Tudo foi tirado do arquivo principal **com os mesmos nomes**: ele importa
de volta, então `pac.col_status`, `pac.calcular_trimestre` etc. continuam
valendo para a Apresentação e o Monitoramento.

| Módulo | Conteúdo |
|---|---|
| `dominio.py` | Nomes das colunas da planilha (`col_*`), colunas AJUSTADO/CONTRATADO e `ORDEM_FASES` |
| `datas.py` | Trimestre, semestre, prazo vencido e formatação de datas |
| `conversoes.py` | `numero_br` e a limpeza de textos (executor, status, fase, cláusula, TC, item) |
| `indice_desempenho.py` | Índice de Desempenho por Secretaria, com a metodologia comentada |
| `relogio.py` | "Hoje" e "agora" no horário da Bahia |
| `config.py` | Caminhos de rede |
| `registro.py` | Log `cgape`, gravado em `%LOCALAPPDATA%\CGAPE\cgape.log` (até 3 arquivos de 1 MB) |

- **Type hints e docstrings** nos módulos novos.
- **Mensagens de diagnóstico** (formato do Avanço não lido, coluna de link
  não encontrada, matéria do DOE não lida etc.) passaram de `print` para o
  log. Se algo parecer estranho, o primeiro lugar para olhar é o
  `cgape.log`.

Antes de mexer, os **testes de caracterização**
(`tests/test_caracterizacao.py`) gravaram o resultado das funções movidas
com entradas fixas, inclusive o Índice de Desempenho numa base sintética.
Eles continuam idênticos depois da refatoração.

## Verificação

- **Testes:** 18 de 18 passam.
- **Comparação de saídas:** rodei o código de antes (`master`) e o da
  branch com a mesma planilha.
  - Os 12 arquivos de dados (totais, dash, Controle de Qualidade,
    Monitoramento, Prazos, fichas) e o HTML da Apresentação são idênticos.
  - No PPTX, o conteúdo é idêntico; muda só o carimbo de hora do zip.
  - No PDF, mudam só a data de criação e o identificador interno, que é
    calculado a partir dela.
  - Números de conferência: 494 ações, investimento ajustado de
    R$ 20.429.145.136,12.
  - Status/Fase em branco e valores "1.234.567" não aparecem na planilha
    atual. Por isso as correções 4 e 5 não mudam nada hoje: elas protegem
    contra o caso futuro.
- **Build do .exe:** gerado a partir da branch numa pasta separada (não
  substituiu o `.exe` em uso). Os módulos novos entraram no pacote. Abriu
  e ficou aberto, e o log foi gravado.
- **Lint (ruff/mypy):** não rodou, porque não estão instalados e a
  instalação depende da sua decisão. No lugar, rodei duas verificações
  feitas só com o Python: nomes indefinidos e imports sem uso. Ambas estão
  limpas em todos os arquivos.

## Próximos passos (dependem de você)

1. Aprovar a branch, para ela ir para o `master`, o `.exe` ser gerado e o
   GitHub ser atualizado.
2. Decidir se os blocos `if False and` ficam ou saem.
3. Decidir sobre o ruff: é só um verificador de código, não muda o
   programa e não entra no `.exe`.

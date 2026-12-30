# Publicar o painel PAC na web (Render)

Isto é sobre uma coisa diferente do `MIGRACAO.md`: aquele é sobre levar o
app **desktop** (.exe) para outro computador. Este aqui é sobre publicar o
mesmo painel como um **link que abre no navegador**, sem instalar nada —
via `servidor_web.py`, hospedado gratuitamente no [Render](https://render.com).

## O que roda onde

| Arquivo | Papel |
|---|---|
| `CGAPE - BALANÇO PAC.py` | Toda a lógica de negócio (planilha, filtros, PDF). Roda igual nos dois modos. |
| `servidor_web.py` | Único arquivo novo: importa o `.py` acima e expõe o painel por HTTP. |
| `requirements-web.txt` | Dependências só do servidor (Flask/gunicorn + pandas/reportlab/etc., **sem** pywebview/pyinstaller). |
| `render.yaml` | Configuração do serviço, lida automaticamente pelo Render ("Blueprint"). |

## Publicar pela primeira vez

1. Entre em [render.com](https://render.com) e crie uma conta (dá para
   usar login do GitHub direto).
2. **New +** → **Blueprint**.
3. Autorize o Render a acessar o repositório
   `drochafig-sketch/cgape-balanco-pac` (ele já está público no GitHub).
4. O Render lê o `render.yaml` sozinho e mostra o serviço
   `pac-balanco-painel` pronto — confirme e clique em **Apply**.
5. O primeiro build demora alguns minutos (instala pandas/reportlab do
   zero). Acompanhe o log; ao final ele mostra a URL pública
   (algo como `https://pac-balanco-painel.onrender.com`).
6. Abra a URL, aplique um filtro e clique em "Gerar Relatório" — se o PDF
   abrir numa nova aba, está tudo certo.

## Atualizações depois

Qualquer `git push` para o branch `master` faz o Render rebuildar e
publicar sozinho (deploy automático já vem ligado por padrão no Blueprint).
Não precisa repetir os passos acima.

## Variáveis de ambiente

Já vêm definidas no `render.yaml`, não precisa mexer:

- `PAC_WEB_MODE=1` — liga os pontos do código que só fazem sentido no
  servidor (não chamar `os.startfile`, não abrir diálogo do tkinter em erro
  fatal de inicialização — ver `MODO_WEB` no topo do `.py` original).
- `PYTHON_VERSION=3.12.10` — trava a mesma versão usada na máquina que gera
  o relatório hoje (ver `_EXPORTADO/AMBIENTE_PYTHON.txt`), pelo mesmo motivo
  que o `MIGRACAO.md` já explica: versão diferente de Python/biblioteca
  pode mudar o relatório visualmente.

## Avisos conhecidos

- **Fonte DIN ausente.** `DIN.ttf`/`DIN-Bold.ttf` (usada nos números de
  destaque dos cards) não está versionada neste repositório — só Calibri e
  Bahnschrift estão. Sem ela, o PDF web (e o `.exe` também, se a fonte
  faltar na pasta) cai para Calibri em negrito no lugar da DIN. Isso já
  acontecia no desktop antes desta mudança; não é uma regressão. Se quiser
  o visual idêntico ao gerado localmente, é preciso adicionar os `.ttf` ao
  repositório (avalie antes se a fonte pode ser redistribuída).
- **Plano gratuito "dorme".** Sem acesso por 15 minutos, o Render desliga a
  instância; o próximo acesso demora uns 30–50s para "acordar" o serviço,
  antes do painel abrir. Normal do plano free, não é um bug.
- **Cada requisição de PDF gera um arquivo temporário no servidor** (em
  `/tmp`, apagado logo em seguida) — normal, é assim que o servidor entrega
  os bytes do PDF pro navegador baixar/abrir.

## Testar localmente antes de publicar

```
pip install -r requirements-web.txt
```
PowerShell (o `PYTHONUTF8=1` evita o mesmo `UnicodeEncodeError` de acento
que o `.vscode/launch.json` já contorna no modo desktop — só é preciso no
Windows; no Render/Linux o padrão já é UTF-8):
```
$env:PAC_WEB_MODE = "1"
$env:PYTHONUTF8 = "1"
python servidor_web.py
```
Bash/Git Bash:
```
PAC_WEB_MODE=1 PYTHONUTF8=1 python servidor_web.py
```
Depois abra `http://localhost:5000` num navegador comum. `http://localhost:5000/saude`
devolve só `{"ok": true}` quando o servidor está de pé (desde 13/12/2026 sem
números da base nem datas, que não precisam ficar públicos).

Rodando assim, na própria máquina (`localhost`), o login funciona sem HTTPS.

## Segurança

Revisão de 13/12/2026 (auditoria de segurança). O que o servidor faz e o que
precisa estar configurado:

| Variável | Onde | Para quê |
|---|---|---|
| `CGAPE_SECRET_KEY` | Render (gerada pelo `render.yaml`) e rede local com HTTPS | Assina o cookie da sessão. **Obrigatória em produção** (mínimo 32 caracteres) — sem ela o servidor não sobe. Trocar a chave desconecta todo mundo. |
| `CGAPE_PROXIES` | Render (`1`) | Quantos proxies confiáveis ficam na frente do app (o IP real do cliente e o "https" vêm deles). Se houver mais uma camada (ex.: Cloudflare na frente do Render), use `2`. Sem proxy: `0` (os cabeçalhos `X-Forwarded-*` são ignorados). |
| `CGAPE_HTTPS=1` | Rede local, atrás de um proxy HTTPS | Liga o cookie `Secure`, confia no proxy e faz o servidor escutar só em `127.0.0.1`. |
| `CGAPE_CHAVE_INTEGRIDADE` (ou `CGAPE_CHAVE_INTEGRIDADE_ARQUIVO`) | Todas as máquinas que fazem login | Opcional. Assina o `usuarios.json` (HMAC): edição manual do arquivo na pasta da rede passa a ser recusada. |
| `CGAPE_HOST` | Opcional | Endereço em que o servidor escuta (padrão `0.0.0.0`; `127.0.0.1` com `CGAPE_HTTPS=1`). |

O que mudou para quem usa:

- **Sessão**: dura no máximo 8 h e cai depois de 30 min sem uso. O cookie só
  guarda o login; perfil e seções são relidos do cadastro a cada clique, então
  desativar, rebaixar ou trocar a senha de alguém vale na hora.
- **Login pela rede sem HTTPS fica desativado** (a senha trafegaria aberta).
  Sem HTTPS, quem acessa pela rede usa o Acesso Livre; o programa no
  computador e o acesso em `localhost` continuam com login normal.
- **Bloqueio por tentativas** vale para o login *e* para a troca de senha
  (5 erros → 15 min, ajustável no Painel do Administrador). Além disso, cada
  IP tem limite de requisições (login: 10/min; troca de senha: 5/min).
- **Senhas**: PBKDF2 com 600.000 iterações (as antigas são refeitas no
  próximo login); as últimas 5 senhas e as senhas que vazaram não podem ser
  reutilizadas; senha definitiva escolhida pelo administrador segue a mesma
  política da senha pessoal.
- Requisições `POST` só são aceitas em JSON e vindas do próprio site
  (proteção contra CSRF); corpo máximo de 2 MB; erros internos não mostram
  detalhes ao navegador (ficam no log).

### Login no site (Render)

O Render não enxerga a pasta da rede, e o `usuarios.json` não pode ir para o
GitHub (público). As contas que podem entrar no site vão num Secret File:

1. Gere o arquivo só com as contas necessárias:
   `python gerar_usuarios_web.py nome.sobrenome [outro.login]`
   (fica em `%LOCALAPPDATA%\CGAPE\usuarios_web.json`, fora do projeto).
2. No Render: serviço `pac-balanco-painel` → **Environment** → **Secret Files**
   → **Add Secret File**. Nome: `usuarios_web.json`; conteúdo: o do arquivo.
   Salve e deixe o Render refazer o deploy.
3. Apague o arquivo local.

Login e senha são os mesmos do programa, mas é uma **cópia**: trocar a senha,
desativar ou excluir alguém no programa só vale no site depois de repetir os
passos. No site a conta entra sem perfil de administrador e não troca senha.
O script recusa conta inativa, com senha provisória ou com senha exposta.

### Controle de Prazos no site (Render)

Os dados do Controle de Prazos ficam na pasta da rede e não podem ir para o
GitHub (público). O site mostra uma **cópia só para consulta**, visível apenas
para quem entra com login:

1. Com o programa atualizado na rede: `python gerar_prazos_web.py`
   (gera `%LOCALAPPDATA%\CGAPE\prazos_web.json`, fora do projeto, e informa a
   data dos dados).
2. No Render: **Environment** → **Secret Files** → arquivo `prazos_web.json`
   com esse conteúdo. Salve e publique.
3. Apague o arquivo local.

**Envio automático (30/12/2026):** o vigia (`VIGIAR_GITHUB.ps1`) roda
`enviar_prazos_render.py --se-mudou` a cada 10 minutos. Quando o cadastro
muda, o script grava o Secret File `prazos_web.json` pela API do Render e pede
um deploy novo. Para ligar, na máquina do vigia:

1. No Render: **Account Settings** → **API Keys** → **Create API Key**.
2. Crie `%LOCALAPPDATA%\CGAPE\render_api.json` (fora do projeto e do Git):
   `{"api_key": "rnd_...", "servico_id": ""}`
3. `python enviar_prazos_render.py --listar` mostra os serviços; ponha o id
   do site em `servico_id`.
4. `python enviar_prazos_render.py` envia agora, para conferir.

A chave dá acesso à conta do Render: não a ponha no projeto nem a envie a
ninguém. Cada máquina que roda o vigia precisa do próprio arquivo; sem ele, o
vigia só registra no log que o envio não está configurado.

### Senhas que estavam no histórico do git

Versões antigas do `acesso.py` tinham hashes de senha de algumas contas, e o
repositório é público. O script abaixo lê esses hashes do histórico, mostra
quais contas ainda usam a senha exposta e, com `--aplicar`, registra cada um
como senha proibida e exige troca no próximo login:

```
python revogar_senhas_expostas.py            # só mostra, não grava nada
python revogar_senhas_expostas.py --aplicar  # grava no usuarios.json
```

Rodar numa máquina com acesso à pasta do cadastro (X:). Apagar os hashes do
histórico público (reescrever o histórico do git) não substitui a troca das
senhas: cópias do repositório podem já existir.

### Assinatura do cadastro (opcional)

1. Gere uma chave longa (ex.: `python -c "import secrets; print(secrets.token_urlsafe(48))"`)
   e grave-a num arquivo **fora** da pasta compartilhada e fora do git, em cada
   máquina que faz login; aponte `CGAPE_CHAVE_INTEGRIDADE_ARQUIVO` para ele.
2. Numa dessas máquinas, assine o cadastro atual: `python acesso.py --assinar`.
3. A partir daí, máquina sem a chave não consegue gravar (login, troca de
   senha); arquivo editado à mão é recusado e o evento `integridade_violada`
   aparece no Painel do Administrador.

Independente disso, peça à TI que a pasta `X:\...\SISTEMA CGAPE` tenha
permissão de escrita só para quem precisa.

## HTTPS na rede local

`COMPARTILHAR_NA_REDE.bat` publica o painel na rede por HTTP simples; assim o
login pela rede fica desativado. Para liberar o login, ponha um proxy HTTPS
na frente. Exemplo com o [Caddy](https://caddyserver.com) (um executável só),
na mesma máquina do servidor:

`Caddyfile`:
```
https://NOME-DA-MAQUINA {
    tls internal
    reverse_proxy 127.0.0.1:5000
}
```

E, no `COMPARTILHAR_NA_REDE.bat`, tire o `REM` das linhas:
```
set CGAPE_HTTPS=1
set CGAPE_SECRET_KEY=<chave longa, a mesma a cada reinício>
```

Com `tls internal` o Caddy cria um certificado próprio; cada computador que
for acessar precisa confiar na autoridade dele (`caddy trust`, ou a TI
distribui o certificado). Se a TI tiver um certificado da instituição, use-o
no lugar do `tls internal`.

## Testes de segurança

```
$env:PYTHONUTF8 = "1"
python -m unittest discover -s tests -t .
```

`tests/test_seguranca_acesso.py` (rápido) e `tests/test_seguranca_web.py`
(carrega o painel, ~1 min) conferem cada correção da auditoria.

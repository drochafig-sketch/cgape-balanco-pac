"""Servidor web do painel PAC — abre no navegador, sem instalar nada.

Serve o MESMO painel de filtros HTML/CSS/JS que o app desktop
("CGAPE - BALANÇO PAC.py") já usa, só que por HTTP em vez de numa janela
nativa (pywebview). Toda a lógica de negócio (ETL da planilha, filtros,
geração de PDF) continua morando no arquivo original — este servidor só
importa esse arquivo como módulo e expõe as mesmas operações da ponte
"APIFiltros" como rotas Flask.

Rodar localmente:
    PAC_WEB_MODE=1 python servidor_web.py
    (no Windows/PowerShell: $env:PAC_WEB_MODE=1; python servidor_web.py)
    depois abrir http://localhost:5000

Em produção (Render, ver render.yaml): gunicorn servidor_web:app

Segurança (auditoria de 13/12/2026 — ver DEPLOY_WEB.md, seção "Segurança"):
- toda rota /api/* declara quem pode chamá-la (negado por padrão, achado B8);
- login e troca de senha só por HTTPS ou na própria máquina (achado A3);
- limite de requisições por IP (M1), POST só com JSON e do próprio site (M4),
  cabeçalhos de segurança (M5), teto de tamanho e validação das entradas,
  erro interno sem detalhe para o cliente (M7);
- chave da sessão obrigatória em produção (M3); sessão curta e reconferida no
  cadastro a cada requisição (A2, ver _sessao_atual no arquivo principal).
"""

import importlib.util
import inspect
import ipaddress
import os
import re
import sys
import threading
from datetime import timedelta
from urllib.parse import urlsplit

# Precisa ser definida ANTES de importar o arquivo original: ele lê
# PAC_WEB_MODE == "1" uma única vez, na primeira linha executada do módulo,
# pra decidir se pode chamar os.startfile() (só faz sentido numa máquina
# desktop) ou mostrar diálogos do tkinter em erros fatais de inicialização.
os.environ.setdefault("PAC_WEB_MODE", "1")
# Também antes do import: a biblioteca de álgebra do numpy reserva memória para
# cada núcleo da máquina (mais de 200 MB num PC comum). O painel não faz conta
# que use isso, e o plano gratuito do Render tem 512 MB (19/12/2026).
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

from flask import Flask, Response, jsonify, request
from werkzeug.middleware.proxy_fix import ProxyFix

import cache_bases
import paginas_legais
import seguranca
from registro import log

PASTA_BASE = os.path.dirname(os.path.abspath(__file__))
CAMINHO_SCRIPT_ORIGINAL = os.path.join(PASTA_BASE, "CGAPE - BALANÇO PAC.py")

# O nome do arquivo original tem espaço e acento — não dá para usar
# "import" normal. importlib.util carrega qualquer caminho de arquivo como
# módulo Python. Isso executa o arquivo inteiro (inclusive o carregamento e
# o ETL da planilha, que roda no nível do módulo) uma única vez, na
# inicialização do servidor — todas as requisições depois reaproveitam o
# mesmo `pac.df_original` já pronto em memória, sem reler a planilha a cada
# clique.
_spec = importlib.util.spec_from_file_location("cgape_balanco_pac", CAMINHO_SCRIPT_ORIGINAL)
pac = importlib.util.module_from_spec(_spec)
sys.modules[_spec.name] = pac
_spec.loader.exec_module(pac)

# ------------------------------------------------------------ ambiente ----
EM_RENDER = bool(os.environ.get("RENDER"))
# CGAPE_HTTPS=1: o servidor está atrás de um proxy que faz o HTTPS (Caddy,
# IIS, nginx...) — ver DEPLOY_WEB.md. Liga o cookie "Secure", confia no
# X-Forwarded-For/Proto do proxy e, na rede local, escuta só em 127.0.0.1.
HTTPS_POR_PROXY = os.environ.get("CGAPE_HTTPS") == "1"
PRODUCAO = EM_RENDER or HTTPS_POR_PROXY or os.environ.get("CGAPE_PRODUCAO") == "1"
COOKIE_SEGURO = EM_RENDER or HTTPS_POR_PROXY or os.environ.get("CGAPE_COOKIE_SECURE") == "1"


def _chave_secreta():
    """Chave que assina o cookie da sessão (achado M3). Em produção é
    obrigatória e igual em todos os processos (o render.yaml gera uma);
    sem ela, cada worker do gunicorn assinaria com uma chave diferente."""
    chave = os.environ.get("CGAPE_SECRET_KEY") or ""
    if chave:
        if len(chave) < 32:
            raise RuntimeError("CGAPE_SECRET_KEY precisa ter pelo menos 32 caracteres.")
        return chave
    if PRODUCAO:
        raise RuntimeError("Defina CGAPE_SECRET_KEY (no Render, o render.yaml já gera uma) "
                           "antes de subir o servidor em produção.")
    log.warning("CGAPE_SECRET_KEY não definida: chave aleatória deste processo "
                "(cada reinício do servidor pede o login de novo).")
    return os.urandom(32)


app = Flask(__name__)
app.secret_key = _chave_secreta()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=COOKIE_SEGURO,
    # cookie e assinatura valem no máximo 8 h (a inatividade de 30 min é
    # conferida em _sessao_atual, no arquivo principal)
    PERMANENT_SESSION_LIFETIME=timedelta(seconds=pac.SESSAO_VALIDADE_MAXIMA_S),
    SESSION_REFRESH_EACH_REQUEST=False,
    MAX_CONTENT_LENGTH=2 * 1024 * 1024,   # nenhuma tela manda mais que isso
)

# Proxy confiável (Render, ou o proxy HTTPS da rede): o IP real do cliente e o
# "https" vêm dos cabeçalhos X-Forwarded-* que ELE acrescenta. Sem proxy, esses
# cabeçalhos são ignorados (o cliente poderia forjá-los — achado B1).
_N_PROXIES = int(os.environ.get("CGAPE_PROXIES") or (1 if (EM_RENDER or HTTPS_POR_PROXY) else 0))
if _N_PROXIES > 0:
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=_N_PROXIES, x_proto=_N_PROXIES)


# ---------------------------------------------------------- respostas ----
def _erro_json(mensagem, status):
    # As telas leem sempre o JSON (com "mensagem" ou "erro"), seja qual for o status.
    return jsonify({"ok": False, "mensagem": mensagem, "erro": mensagem}), status


_ERRO_INTERNO = ("Erro interno ao processar a solicitação. "
                 "O detalhe foi registrado no log do servidor.")


@app.errorhandler(413)
def _muito_grande(_erro):
    return _erro_json("Requisição grande demais.", 413)


# ------------------------------------------------- páginas (GET) ----------
@app.route("/")
def home():
    # Tela inicial (pedido do usuário em 14/11/2026) — os dois cartões
    # levam pra /pac e /monitoramento (ver montar_html_home: no navegador
    # comum, sem window.pywebview, o clique navega direto pra essas
    # rotas).
    return pac.montar_html_home()


@app.route("/pac")
def painel():
    # Mesmo HTML/CSS/JS do painel desktop — o helper JS embutido nele
    # (chamarAPI/baixarPDF, ver montar_html_painel) detecta sozinho que não
    # existe "window.pywebview" aqui e passa a falar com as rotas /api/*
    # abaixo em vez da ponte nativa. "← Início" (no cabeçalho) volta pra "/".
    if not pac._sessao_atual().get("secoes"):
        return pac.montar_html_login()
    return pac.montar_html_painel(pac.df_original)


@app.route("/monitoramento")
def monitoramento():
    # Mesmo HTML do painel, só que com o overlay de Ações em Monitoramento
    # (resumo_acoes.py) já aberto direto — ver abrir_monitoramento em
    # montar_html_painel. Pedido do usuário em 14/11/2026 (tela HOME).
    if not pac._sessao_atual().get("secoes"):
        return pac.montar_html_login()
    return pac.montar_html_painel(pac.df_original, abrir_monitoramento=True)


@app.route("/prazos")
def prazos():
    # Terceira seção, CONTROLE DE PRAZOS (controle_prazos.py) — 25/11/2026;
    # só com login (acesso.py).
    if not pac._secao_liberada("PRZ"):
        return pac.montar_html_home()
    return pac.montar_html_painel(pac.df_original, abrir_prazos=True)


@app.route("/doe")
def doe():
    # Diário Oficial do Estado (doe_monitor.py) — 26/11/2026; só com login.
    if not pac._secao_liberada("DOE"):
        return pac.montar_html_home()
    return pac.montar_html_painel(pac.df_original, abrir_doe=True)


@app.route("/admin")
def admin():
    # Painel de Gestão do Administrador (painel_admin.py) — 11/12/2026;
    # exclusivo para perfil "admin".
    if not pac.acesso.eh_admin(pac._sessao_atual()):
        return pac.montar_html_home()
    return pac.montar_html_home(abrir_admin=True)


@app.route("/privacidade")
def privacidade():
    return paginas_legais.montar_pagina_legal_html("privacidade")


@app.route("/termos")
def termos():
    return paginas_legais.montar_pagina_legal_html("termos")


@app.route("/cookies")
def cookies():
    return paginas_legais.montar_pagina_legal_html("cookies")


@app.route("/reembolso")
def reembolso():
    # Sistema governamental público gratuito (sem cobrança ou checkout):
    # direciona para a cláusula expressa de gratuidade nos Termos de Uso.
    return paginas_legais.montar_pagina_legal_html("termos")


@app.route("/saude")
def saude():
    # Checagem "o servidor está de pé" (healthcheck do Render). Sem números
    # da base nem datas (achado B7).
    return jsonify({"ok": True})


# --------------------------------------------- proteções de toda rota ----
_LIMITADOR = seguranca.LimitadorTaxa()

# (limite, janela em segundos) por IP. "geral" vale para toda rota /api/*.
LIMITES = {
    "geral": (300, 60),
    "login": (10, 60),
    "trocar_senha": (5, 60),
    "acesso_livre": (30, 60),
    "arquivo": (12, 60),
    "doe_atualizar": (3, 300),
    "admin_escrita": (30, 60),
}
GRUPO_DA_ROTA = {
    "login": "login",
    "trocar_senha": "trocar_senha",
    "acesso_livre": "acesso_livre",
    "doe_atualizar": "doe_atualizar",
}
for _n in ("escolher_local_e_gerar", "exportar_ficha_pdf", "gerar_pptx_analise_financeira",
           "visualizar_html_analise_financeira", "prazos_relatorio", "prazos_exportar_excel",
           "admin_relatorio_html", "admin_relatorio_xlsx", "resumo_acoes_html",
           "resumo_acoes_top30_html"):
    GRUPO_DA_ROTA[_n] = "arquivo"
for _n in ("admin_criar_usuario", "admin_alterar_usuario", "admin_redefinir_senha",
           "admin_desbloquear", "admin_excluir_usuario", "admin_salvar_politicas"):
    GRUPO_DA_ROTA[_n] = "admin_escrita"


def _ip_cliente():
    return request.remote_addr or "desconhecido"


def _canal_seguro():
    """HTTPS (direto ou informado pelo proxy confiável) ou a própria máquina."""
    if request.is_secure:
        return True
    try:
        return ipaddress.ip_address(request.remote_addr or "").is_loopback
    except ValueError:
        return False


def _mesma_origem():
    """Origin (ou Referer) do pedido aponta para este mesmo site? Sem os dois
    cabeçalhos (cliente que não é navegador) não há risco de CSRF."""
    origem = request.headers.get("Origin") or request.headers.get("Referer")
    if not origem:
        return True
    if origem == "null":
        return False
    return urlsplit(origem).netloc.lower() == (request.host or "").lower()


@app.before_request
def _proteger_api():
    if not request.path.startswith("/api/"):
        return None
    nome = request.path[len("/api/"):]
    ip = _ip_cliente()
    for grupo in ("geral", GRUPO_DA_ROTA.get(nome)):
        if not grupo:
            continue
        limite, janela = LIMITES[grupo]
        permitido, espera = _LIMITADOR.permitir(f"{grupo}|{ip}", limite, janela)
        if not permitido:
            if grupo in ("login", "trocar_senha"):
                pac.acesso.registrar_evento("limite_requisicoes", categoria="seguranca",
                                            detalhe=f"Limite de '{grupo}' atingido pelo IP {ip}")
            resp, status = _erro_json(f"Muitas solicitações seguidas. Tente de novo em {espera} s.", 429)
            resp.headers["Retry-After"] = str(espera)
            return resp, status
    if request.method == "POST":
        # Só JSON (o navegador não manda "application/json" de outro site sem
        # pedir permissão antes) e só do próprio site (achado M4).
        if request.mimetype != "application/json":
            return _erro_json("Formato de requisição não aceito.", 415)
        if not _mesma_origem():
            return _erro_json("Requisição de outro site recusada.", 403)
    return None


CSP_APLICADA = "frame-ancestors 'self'; base-uri 'self'; object-src 'none'; form-action 'self'"
# Política completa em modo "relatório" (o navegador só avisa no console): as
# telas usam muito script e estilo embutidos; quando estiver limpa, pode
# virar a política aplicada.
CSP_RELATORIO = ("default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
                 "img-src 'self' data: blob: https:; font-src 'self' data:; connect-src 'self'; "
                 "frame-src 'self' blob:; frame-ancestors 'self'; base-uri 'self'; object-src 'none'; "
                 "form-action 'self'")


@app.after_request
def _cabecalhos_seguranca(resp):
    # Achado M5.
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    resp.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
    resp.headers.setdefault("Content-Security-Policy", CSP_APLICADA)
    resp.headers.setdefault("Content-Security-Policy-Report-Only", CSP_RELATORIO)
    if request.is_secure:
        resp.headers.setdefault("Strict-Transport-Security", "max-age=31536000")
    if request.path.startswith("/api/"):
        resp.headers.setdefault("Cache-Control", "no-store")
    return resp


# ------------------------------------------------ argumentos (achado M7) --
class ArgumentosInvalidos(ValueError):
    pass


_NUM = (int, float)
# Tipos aceitos, por posição, nas rotas que gravam ou autenticam (None = qualquer).
TIPOS_ARGUMENTOS = {
    "_api_login": (str, str),
    "_api_trocar_senha": (str, str, str, str),
    "_api_acesso_livre": (),
    "_api_sair": (),
    "_api_admin_criar_usuario": (dict,),
    "_api_admin_alterar_usuario": (dict,),
    "_api_admin_redefinir_senha": (dict,),
    "_api_admin_salvar_politicas": (dict,),
    "_api_admin_desbloquear": (str,),
    "_api_admin_excluir_usuario": (str,),
    "_api_doe_atualizar": ((int, str),),
    "_api_prazos_salvar": (dict, int),
    "_api_prazos_excluir": ((str, int), int),
    "_api_prazos_relatorio": (str, list, str),
    "_api_qr_links": (list,),
    "_api_buscar_ficha_por_item": ((str, int, float),),
    "_api_exportar_ficha_pdf_bytes": ((str, int, float),),
}


def _aridade_maxima(funcao):
    total = 0
    for p in inspect.signature(funcao).parameters.values():
        if p.kind == p.VAR_POSITIONAL:
            return 64
        if p.kind in (p.POSITIONAL_ONLY, p.POSITIONAL_OR_KEYWORD):
            total += 1
    return total


def _argumentos_da_requisicao(funcao):
    # O JS do painel sempre manda a lista de argumentos como um array JSON
    # no corpo do POST (ver chamarAPI/baixarPDF no HTML) — corresponde 1:1
    # aos argumentos posicionais que cada método de APIFiltros já recebia
    # no modo desktop. Agora conferido: lista, tamanho, aninhamento, número
    # de argumentos e, nas rotas sensíveis, o tipo de cada um.
    if not request.get_data(cache=True):
        corpo = []
    else:
        corpo = request.get_json(silent=True)
        if corpo is None:
            raise ArgumentosInvalidos("corpo da requisição não é JSON válido")
    if not isinstance(corpo, list):
        raise ArgumentosInvalidos("o corpo precisa ser uma lista JSON de argumentos")
    try:
        seguranca.validar_estrutura_json(corpo)
    except seguranca.EstruturaInvalida as exc:
        raise ArgumentosInvalidos(str(exc)) from exc
    if len(corpo) > _aridade_maxima(funcao):
        raise ArgumentosInvalidos("argumentos demais para esta operação")
    tipos = TIPOS_ARGUMENTOS.get(funcao.__name__)
    if tipos is not None:
        if len(corpo) > len(tipos):
            raise ArgumentosInvalidos("argumentos demais para esta operação")
        for valor, tipo in zip(corpo, tipos):
            if valor is not None and tipo is not None and (
                    not isinstance(valor, tipo) or (isinstance(valor, bool) and bool not in _como_tupla(tipo))):
                raise ArgumentosInvalidos("argumento com tipo inesperado")
    return corpo


def _como_tupla(tipo):
    return tipo if isinstance(tipo, tuple) else (tipo,)


# ----------------------------------------------- autorização (achado B8) --
PUBLICO = "publico"
ADMIN = "admin"
PAC_MON = ("PAC", "MON")


def _autorizacao(acesso_exigido):
    """None se pode; senão (mensagem, status)."""
    if acesso_exigido == PUBLICO:
        return None
    sessao = pac._sessao_atual()
    if acesso_exigido == ADMIN:
        if pac.acesso.eh_admin(sessao):
            return None
        pac.acesso.registrar_evento(
            "acesso_admin_negado", usuario=str(sessao.get("usuario") or "anonimo"), categoria="seguranca",
            detalhe=f"Chamada recusada à rota administrativa {request.path}")
        return "Acesso restrito ao administrador.", 403
    secoes = (acesso_exigido,) if isinstance(acesso_exigido, str) else tuple(acesso_exigido)
    if not secoes or not any(pac._secao_liberada(s) for s in secoes):
        return "Sessão não autenticada ou sem acesso a esta seção. Faça login para continuar.", 401
    return None


def _nome_arquivo_seguro(nome):
    return re.sub(r'[\r\n"\\]', "", str(nome or "arquivo"))[:180] or "arquivo"


_LOGIN_SEM_HTTPS = ("O login pela rede está desativado porque este servidor não usa HTTPS — a senha "
                    "trafegaria sem proteção. Use o ACESSO LIVRE ou o programa no computador; o "
                    "responsável pode ativar o HTTPS (ver DEPLOY_WEB.md).")


# Um arquivo por vez (19/12/2026): a geração de PDF/PPTX guarda os filtros do
# relatório em variáveis do módulo (ex.: TEXTO_FILTROS_RODAPE). Com o servidor
# em threads, dois pedidos juntos poderiam trocar os filtros um do outro — e
# somariam a memória dos dois.
_TRAVA_ARQUIVOS = threading.Lock()
_GERAM_ARQUIVO = {"_api_resumo_acoes_pptx", "_api_resumo_acoes_xlsx", "_api_resumo_acoes_html",
                  "_api_resumo_acoes_top30_html", "_api_tabela_dash_xlsx", "_api_iniciar_geracao",
                  "_api_listar_paginas_relatorio", "_api_listar_slides_apresentacao"}


def _chamar(funcao, args, gera_arquivo):
    if gera_arquivo or funcao.__name__ in _GERAM_ARQUIVO:
        with _TRAVA_ARQUIVOS:
            return funcao(*args)
    return funcao(*args)


def _executar(funcao, acesso_exigido, exigir_canal_seguro, gera_arquivo=False):
    """(resultado, None) ou (None, resposta de erro)."""
    if exigir_canal_seguro and not _canal_seguro():
        return None, _erro_json(_LOGIN_SEM_HTTPS, 403)
    negado = _autorizacao(acesso_exigido)
    if negado:
        return None, _erro_json(*negado)
    try:
        args = _argumentos_da_requisicao(funcao)
    except ArgumentosInvalidos as exc:
        return None, _erro_json(f"Requisição inválida: {exc}.", 400)
    try:
        return _chamar(funcao, args, gera_arquivo), None
    except Exception:
        log.exception("Erro na rota %s", request.path)
        return None, _erro_json(_ERRO_INTERNO, 500)


def _rota_json(funcao, acesso_exigido, exigir_canal_seguro=False):
    # Empacota uma função _api_* (já devolve um dict JSON-serializável) como
    # rota Flask. "acesso_exigido" é obrigatório: PUBLICO, ADMIN ou a(s)
    # seção(ões) que liberam a rota.
    def rota():
        resultado, erro = _executar(funcao, acesso_exigido, exigir_canal_seguro)
        return erro if erro else jsonify(resultado)

    rota.__name__ = f"rota_{funcao.__name__}"
    rota._cgape_acesso = acesso_exigido
    return rota


def _rota_texto(funcao_texto, funcao, acesso_exigido):
    """Como _rota_json, para as respostas que já saem prontas em texto JSON
    (cache_respostas.py). "funcao" só serve para conferir os argumentos."""
    def rota():
        negado = _autorizacao(acesso_exigido)
        if negado:
            return _erro_json(*negado)
        try:
            args = _argumentos_da_requisicao(funcao)
        except ArgumentosInvalidos as exc:
            return _erro_json(f"Requisição inválida: {exc}.", 400)
        try:
            return Response(funcao_texto(*args), mimetype="application/json")
        except Exception:
            log.exception("Erro na rota %s", request.path)
            return _erro_json(_ERRO_INTERNO, 500)

    rota.__name__ = f"rota_{funcao.__name__}"
    rota._cgape_acesso = acesso_exigido
    return rota


# As duas bases inteiras do MONITORAMENTO (~7 MB de JSON, sem argumentos e
# iguais para todo mundo): a resposta fica pronta na memória em vez de ser
# remontada a cada pessoa (19/12/2026). Vale enquanto a planilha e o dia forem
# os mesmos; a permissão é conferida em todo pedido.
_RESPOSTAS_PRONTAS = {}
_TRAVA_RESPOSTAS = threading.Lock()


def _corpo_pronto(funcao):
    """O JSON da resposta, em bytes. Precisa do contexto do app."""
    caminho = pac._modulo_resumo_acoes().caminho_planilha()
    versao = (os.path.getmtime(caminho) if caminho else None, pac.agora_bahia().date())
    with _TRAVA_RESPOSTAS:
        guardado = _RESPOSTAS_PRONTAS.get(funcao.__name__)
        if guardado and guardado[0] == versao:
            return guardado[1]
        resultado = funcao()
        corpo = jsonify(resultado).get_data()
        if resultado.get("ok"):
            _RESPOSTAS_PRONTAS[funcao.__name__] = (versao, corpo)
        return corpo


def _rota_json_pronta(funcao, acesso_exigido):
    def rota():
        negado = _autorizacao(acesso_exigido)
        if negado:
            return _erro_json(*negado)
        try:
            _argumentos_da_requisicao(funcao)
            return Response(_corpo_pronto(funcao), mimetype="application/json")
        except ArgumentosInvalidos as exc:
            return _erro_json(f"Requisição inválida: {exc}.", 400)
        except Exception:
            log.exception("Erro na rota %s", request.path)
            return _erro_json(_ERRO_INTERNO, 500)

    rota.__name__ = f"rota_{funcao.__name__}"
    rota._cgape_acesso = acesso_exigido
    return rota


def _rota_binario(funcao, mimetype, acesso_exigido, disposicao="inline"):
    # Mesma ideia de _rota_json, mas para operações que geram um arquivo
    # binário pronto pra baixar/abrir (PDF, PPTX, XLSX, HTML). mimetype=None:
    # o tipo vem na própria resposta (GERAR RELATÓRIO do Controle de Prazos).
    def rota():
        resultado, erro = _executar(funcao, acesso_exigido, False, gera_arquivo=True)
        if erro:
            return erro
        if not resultado.get("ok"):
            return jsonify(resultado)
        tipo = mimetype or resultado.get("mimetype") or "application/octet-stream"
        resposta = Response(resultado["conteudo"], mimetype=tipo)
        nome_arquivo = _nome_arquivo_seguro(resultado.get("nome_arquivo"))
        resposta.headers["Content-Disposition"] = f'{disposicao}; filename="{nome_arquivo}"'
        return resposta

    rota.__name__ = f"rota_{funcao.__name__}"
    rota._cgape_acesso = acesso_exigido
    return rota


def _api(nome, view):
    app.add_url_rule("/api/" + nome, endpoint="api_" + nome, view_func=view, methods=["POST"])


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

# PAC / MONITORAMENTO
_api("pre_visualizar", _rota_texto(pac.texto_pre_visualizar, pac._api_pre_visualizar, "PAC"))
_api("resumo_acoes", _rota_texto(lambda filtros=None: pac._modulo_resumo_acoes().texto_dados(filtros),
                                 pac._api_resumo_acoes, PAC_MON))
_api("tabela_dash_xlsx", _rota_json(pac._api_tabela_dash_xlsx, "PAC"))
_api("cards_acoes", _rota_json(pac._api_cards_acoes, "PAC"))
_api("cards_panorama", _rota_json(pac._api_cards_panorama, "PAC"))
# Busca geral do dash em cards (busca_dash.py) — 27/12/2026
_api("busca_dash_pac", _rota_json(pac._api_busca_dash_pac, "PAC"))
_api("busca_dash_mon", _rota_json(pac._api_busca_dash_mon, PAC_MON))
_api("mon_dados_painel", _rota_json_pronta(pac._api_mon_dados_painel, "MON"))
_api("resumo_acoes_base", _rota_json_pronta(pac._api_resumo_acoes_base, PAC_MON))
# Janela "Resumo das ações prioritárias e PAC" do dash (resumo_acoes.py).
for _nome_ra in ("resumo_acoes_pptx",
                 "resumo_acoes_xlsx", "resumo_acoes_html", "resumo_acoes_atualizar_conder",
                 "resumo_acoes_qualidade_secretaria",
                 "resumo_acoes_mapa", "resumo_acoes_cards", "resumo_acoes_codigos_do_recorte",
                 "resumo_acoes_ficha", "resumo_acoes_top30_html"):
    _api(_nome_ra, _rota_json(getattr(pac, "_api_" + _nome_ra), PAC_MON))
for _nome in ("iniciar_geracao", "aviso_qualidade", "listar_paginas_relatorio", "buscar_ficha_acao",
              "buscar_ficha_por_item", "qr_links", "listar_slides_apresentacao"):
    _api(_nome, _rota_json(getattr(pac, "_api_" + _nome), PAC_MON))
_api("escolher_local_e_gerar", _rota_binario(pac._api_gerar_pdf_bytes, "application/pdf", PAC_MON))
_api("exportar_ficha_pdf", _rota_binario(pac._api_exportar_ficha_pdf_bytes, "application/pdf", PAC_MON))
_api("gerar_pptx_analise_financeira",
     _rota_binario(pac._api_gerar_pptx_analise_financeira_bytes, PPTX, PAC_MON, disposicao="attachment"))
_api("visualizar_html_analise_financeira",
     _rota_binario(pac._api_gerar_html_analise_financeira_bytes, "text/html", PAC_MON))

# Login e sessão — públicos; login e troca de senha só por canal seguro.
_api("login", _rota_json(pac._api_login, PUBLICO, exigir_canal_seguro=True))
_api("trocar_senha", _rota_json(pac._api_trocar_senha, PUBLICO, exigir_canal_seguro=True))
_api("acesso_livre", _rota_json(pac._api_acesso_livre, PUBLICO))
_api("sair", _rota_json(pac._api_sair, PUBLICO))

# Controle de Prazos (controle_prazos.py) — 25/11/2026
for _nome in ("prazos_dados", "prazos_assinatura", "prazos_salvar", "prazos_excluir"):
    _api(_nome, _rota_json(getattr(pac, "_api_" + _nome), "PRZ"))
_api("prazos_exportar_excel", _rota_binario(pac._api_prazos_exportar_excel, XLSX, "PRZ", disposicao="attachment"))
# GERAR RELATÓRIO do Controle de Prazos (26/11/2026): o tipo do arquivo
# (HTML/PDF/PPTX) depende do formato pedido, então vem na própria resposta.
_api("prazos_relatorio", _rota_binario(pac._api_prazos_relatorio, None, "PRZ", disposicao="attachment"))

# Diário Oficial (DOE, doe_monitor.py) — 26/11/2026
for _nome in ("doe_dados", "doe_atualizar", "doe_cruzamento"):
    _api(_nome, _rota_json(getattr(pac, "_api_" + _nome), "DOE"))

# Painel de Gestão do Administrador (painel_admin.py) — 11/12/2026
for _nome in ("admin_dados", "admin_criar_usuario", "admin_alterar_usuario", "admin_redefinir_senha",
              "admin_desbloquear", "admin_excluir_usuario", "admin_salvar_politicas"):
    _api(_nome, _rota_json(getattr(pac, "_api_" + _nome), ADMIN))
_api("admin_relatorio_html", _rota_binario(pac._api_admin_relatorio_html, "text/html", ADMIN, disposicao="attachment"))
_api("admin_relatorio_xlsx", _rota_binario(pac._api_admin_relatorio_xlsx, XLSX, ADMIN, disposicao="attachment"))


def _pre_carregar_monitoramento():
    """Prepara os dois dashes e as bases do MONITORAMENTO em segundo plano
    assim que o site sobe: a primeira conta é lenta na CPU do plano gratuito, e
    assim ninguém espera por ela com a tela aberta."""
    pac.aquecer_dashes()
    try:
        with app.app_context():
            _corpo_pronto(pac._api_mon_dados_painel)
            _corpo_pronto(pac._api_resumo_acoes_base)
    except Exception:
        log.exception("Pré-carga do MONITORAMENTO falhou (será lido no primeiro acesso)")


def _conferir_partida():
    """Carrega os módulos do MONITORAMENTO e monta as duas telas principais
    antes de atender. Se algo falhar, o servidor não sobe: o Render mantém no
    ar a versão anterior, em vez de publicar uma que responde erro 500
    (aconteceu em 19/12/2026)."""
    from flask import g
    pac._modulo_monitoramento()
    pac._modulo_resumo_acoes()
    with app.test_request_context("/"):
        g.cgape_sessao = pac.acesso.sessao_livre()
        pac.montar_html_home()
        if 'id="ra-overlay"' not in pac.montar_html_painel(pac.df_original):
            raise RuntimeError("A janela do MONITORAMENTO não foi montada.")


if EM_RENDER:
    _conferir_partida()


def iniciar_pre_carga():
    """Chamada pelo gunicorn.conf.py dentro do processo que atende. NÃO abra
    threads ao importar este arquivo (ver gunicorn.conf.py). Sem as bases
    prontas do deploy não adianta: ler as planilhas aqui ocuparia o servidor."""
    if EM_RENDER and cache_bases.disponivel():
        threading.Thread(target=_pre_carregar_monitoramento, daemon=True).start()


def _servir():
    """Uso local / rede local. Em produção no Render quem sobe o app é o
    gunicorn (ver render.yaml), não esta função."""
    porta = int(os.environ.get("PORT", "5000"))
    # Atrás de um proxy HTTPS na mesma máquina, escuta só em 127.0.0.1: todo
    # acesso da rede passa pelo HTTPS do proxy.
    host = os.environ.get("CGAPE_HOST") or ("127.0.0.1" if HTTPS_POR_PROXY else "0.0.0.0")
    if not HTTPS_POR_PROXY:
        log.warning("Servidor sem HTTPS: o login pela rede fica desativado (só ACESSO LIVRE). "
                    "Para liberar, ver DEPLOY_WEB.md, seção \"HTTPS na rede local\".")
    try:
        from waitress import serve
    except ImportError:
        log.warning("Pacote 'waitress' não instalado: usando o servidor de desenvolvimento do Flask "
                    "(pip install -r requirements-web.txt).")
        app.run(host=host, port=porta, debug=False)
        return
    print(f"Servidor no ar em http://{'localhost' if host in ('0.0.0.0', '127.0.0.1') else host}:{porta}")
    serve(app, host=host, port=porta, threads=8)


if __name__ == "__main__":
    _servir()

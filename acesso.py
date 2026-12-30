"""Login, permissões, políticas de credenciais e auditoria de acessos do CGAPE.

Histórico: login criado em 25/11/2026 (usuários e hashes escritos aqui);
desde 27/11/2026 (etapa 1 da "gestão de senhas", pedido do usuário) o
cadastro fica FORA do código e do GitHub público, num arquivo da rede:

    X:\\COAPI\\NOTAS TÉCNICAS COAPI\\2024-2026\\PANORAMA\\2026\\SISTEMA CGAPE\\usuarios.json

(variável de ambiente CGAPE_SISTEMA_PASTA troca a pasta, para testes; fora da
rede X:, usa a pasta irmã ..\\SISTEMA CGAPE quando existente), com trava entre
máquinas, gravação atômica, número de revisão e backups — o mesmo esquema do
Controle de Prazos. Uma cópia de reserva só para leitura fica em
%LOCALAPPDATA%\\CGAPE (login fora da rede; sem troca de senha).

Em 11/12/2026 (Painel de Gestão do Administrador): acrescentadas permissões
granulares por usuário (com fallback automático pros padrões históricos),
customização das políticas de credenciais/bloqueio/acesso livre, renomeação e
exclusão segura de usuários e trilha de auditoria JSONL de acessos e ações.

Em 13/12/2026 (auditoria de segurança): a troca de senha passou a respeitar o
bloqueio por tentativas; cada conta tem um "versao_sessao" que invalida as
sessões web abertas quando a senha, o perfil, as seções ou o status mudam;
histórico de senhas (sem repetir as últimas nem as expostas); PBKDF2 com
600.000 iterações (re-hash no login); senha fixa definida pelo administrador
segue a política; mensagem de recusa única (não revela quem existe); trilha de
auditoria com texto limpo e rodízio de arquivo; e assinatura HMAC opcional do
usuarios.json (variável CGAPE_CHAVE_INTEGRIDADE).
"""
from __future__ import annotations

import copy
import datetime as dt
import hashlib
import hmac
import json
import os
import re
import shutil
import socket
import sys
import tempfile
import threading
import time

import config
import relogio
import seguranca
from registro import log

ITERACOES = 600_000          # OWASP 2023 para PBKDF2-HMAC-SHA256 (era 310.000)
MAX_HISTORICO_SENHAS = 5     # senhas anteriores que não podem ser repetidas
MAX_BYTES_AUDITORIA = 5 * 1024 * 1024
MAX_ARQUIVOS_AUDITORIA = 3   # auditoria_acessos.jsonl.1 .. .3
CAMPO_ASSINATURA = "assinatura_hmac"
MENSAGEM_RECUSA = ("Usuário ou senha incorretos. Após várias tentativas erradas, "
                   "o acesso fica bloqueado por alguns minutos.")
SECOES_TODAS = ("PAC", "MON", "PRZ", "DOE")
SECOES_LIVRE = ("PAC", "MON")
PERFIS = ("admin", "usuario")

PASTA_PADRAO = config.na_rede(config.PASTA_SISTEMA_CGAPE)   # caminhos em config.py (04/12/2026)
PASTA_IRMA_LOCAL = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "SISTEMA CGAPE"))
NOME_ARQUIVO = "usuarios.json"
NOME_BACKUPS = "backups usuarios"
NOME_AUDITORIA = "auditoria_acessos.jsonl"
MAX_BACKUPS = 100
MAX_LINHAS_AUDITORIA = 5000

DIAS_PROVISORIA = 7
MAX_TENTATIVAS = 5
MINUTOS_BLOQUEIO = 15
TAMANHO_MINIMO = 8

# As permissões granulares por usuário ("editar_prazos", "alerta_doe",
# "sistema_prisional") ficam gravadas exclusivamente em SISTEMA CGAPE\usuarios.json
# (fora do código-fonte e do repositório público). Para contas novas sem
# dicionário explícito, o padrão segue apenas o perfil ("admin" vs. "usuario").
PERMISSOES_TODAS = ("editar_prazos", "alerta_doe", "sistema_prisional")


def _permissoes_padrao_legado(chave: str, perfil: str = "usuario") -> dict[str, bool]:
    _ = chave
    eh_adm = (perfil == "admin")
    return {
        "editar_prazos": eh_adm,
        "alerta_doe": eh_adm,
        "sistema_prisional": False,
    }


def permissoes_de_registro(chave: str, reg: dict | None) -> dict[str, bool]:
    r = reg or {}
    padrao = _permissoes_padrao_legado(chave, r.get("perfil") or "usuario")
    salvas = r.get("permissoes")
    if not isinstance(salvas, dict):
        return padrao
    return {k: bool(salvas.get(k, padrao[k])) for k in PERMISSOES_TODAS}


def pode_editar_prazos(sessao) -> bool:
    s = sessao or {}
    u = str(s.get("usuario") or "").lower()
    if not u:
        return False
    perms = s.get("permissoes")
    if isinstance(perms, dict) and "editar_prazos" in perms:
        return bool(perms["editar_prazos"])
    return eh_admin(s)


def pode_sistema_prisional(sessao) -> bool:
    s = sessao or {}
    if "PRZ" not in (s.get("secoes") or []):
        return False
    u = str(s.get("usuario") or "").lower()
    if not u:
        return False
    perms = s.get("permissoes")
    if isinstance(perms, dict) and "sistema_prisional" in perms:
        return bool(perms["sistema_prisional"])
    return False


def pode_alerta_doe(sessao) -> bool:
    s = sessao or {}
    if "DOE" not in (s.get("secoes") or []):
        return False
    u = str(s.get("usuario") or "").lower()
    if not u:
        return False
    perms = s.get("permissoes")
    if isinstance(perms, dict) and "alerta_doe" in perms:
        return bool(perms["alerta_doe"])
    return eh_admin(s)


def eh_admin(sessao) -> bool:
    return (sessao or {}).get("perfil") == "admin" and bool((sessao or {}).get("secoes"))


# ------------------------------------------------------------ arquivos ----
def pasta_sistema() -> str:
    env = os.environ.get("CGAPE_SISTEMA_PASTA")
    if env:
        return env
    rede = config.na_rede(config.PASTA_SISTEMA_CGAPE)
    if os.path.isdir(rede):
        return rede
    if os.path.isdir(PASTA_IRMA_LOCAL):
        return PASTA_IRMA_LOCAL
    return PASTA_PADRAO


def info_armazenamento() -> dict:
    """Diagnóstico de onde o cadastro de usuários está sendo lido/gravado."""
    env = os.environ.get("CGAPE_SISTEMA_PASTA")
    rede = config.na_rede(config.PASTA_SISTEMA_CGAPE)
    pasta = pasta_sistema()
    arq = os.path.join(pasta, NOME_ARQUIVO)
    gravavel = os.path.isfile(arq)
    if env:
        origem = "Pasta de teste (CGAPE_SISTEMA_PASTA)"
    elif os.path.isdir(rede) and os.path.normcase(pasta) == os.path.normcase(rede):
        origem = "Rede principal (X: / servidor)"
    elif os.path.isdir(PASTA_IRMA_LOCAL) and os.path.normcase(pasta) == os.path.normcase(PASTA_IRMA_LOCAL):
        origem = "Pasta sincronizada local (SISTEMA CGAPE)"
    elif os.path.isfile(caminho_reserva()):
        origem = "Cópia local de reserva (somente leitura)"
    else:
        origem = "Indisponível"
    pasta_bkp = os.path.join(pasta, NOME_BACKUPS)
    qtd_backups = 0
    if os.path.isdir(pasta_bkp):
        try:
            qtd_backups = sum(1 for f in os.listdir(pasta_bkp) if f.startswith("usuarios_"))
        except OSError:
            pass
    return {
        "origem": origem,
        "caminho": arq if gravavel else (caminho_reserva() if os.path.isfile(caminho_reserva()) else arq),
        "gravavel": gravavel,
        "backups": qtd_backups,
    }


def caminho_usuarios() -> str:
    return os.path.join(pasta_sistema(), NOME_ARQUIVO)


def caminho_reserva() -> str:
    pasta = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "CGAPE")
    nome = "usuarios_reserva.json" if not os.environ.get("CGAPE_SISTEMA_PASTA") else "usuarios_reserva_teste.json"
    return os.path.join(pasta, nome)


# Cadastro do site (19/12/2026): o Render não enxerga a pasta da rede e o
# repositório é público. As contas escolhidas vão num "Secret File" do Render,
# gerado por gerar_usuarios_web.py — só leitura: senha, perfil e seções
# continuam sendo alterados no cadastro da rede.
ARQUIVO_WEB_PADRAO = "/etc/secrets/usuarios_web.json"


def caminho_web() -> str:
    """Arquivo de contas do site; vazio fora do modo web."""
    if os.environ.get("PAC_WEB_MODE") != "1":
        return ""
    return os.environ.get("CGAPE_USUARIOS_WEB_ARQUIVO") or ARQUIVO_WEB_PADRAO


def caminho_bloqueios() -> str:
    """Tentativas de senha quando o cadastro é só leitura (site ou fora da rede)."""
    return os.path.join(os.path.dirname(caminho_reserva()), "bloqueios_somente_leitura.json")


def caminho_auditoria_local() -> str:
    pasta = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "CGAPE")
    nome = "auditoria_acessos.jsonl" if not os.environ.get("CGAPE_SISTEMA_PASTA") else "auditoria_acessos_teste.jsonl"
    return os.path.join(pasta, nome)


def caminho_auditoria_rede() -> str:
    return os.path.join(pasta_sistema(), NOME_AUDITORIA)


def _agora():
    # horário da Bahia também no servidor web (UTC) — revisão de 04/12/2026
    return relogio.agora_bahia()


def _iso(d):
    return d.isoformat(timespec="seconds")


def _de_iso(t):
    try:
        return dt.datetime.fromisoformat(t) if t else None
    except (TypeError, ValueError):
        return None


def _ler_json(caminho):
    with open(caminho, encoding="utf-8") as f:
        return json.load(f)


# ------------------------------------------- integridade (achado M8) ------
# Com CGAPE_CHAVE_INTEGRIDADE (ou CGAPE_CHAVE_INTEGRIDADE_ARQUIVO, caminho de
# um arquivo com a chave) definida, o usuarios.json é assinado com HMAC-SHA256
# a cada gravação e recusado na leitura se a assinatura não conferir — quem
# editar o arquivo à mão na pasta da rede (ex.: trocar o próprio perfil para
# "admin") deixa de ser aceito. A chave precisa estar em TODAS as máquinas
# onde alguém faz login (o login também grava no arquivo). Sem a chave, o
# comportamento é o de antes. Para assinar o arquivo atual uma primeira vez:
#     python acesso.py --assinar
def _chave_integridade() -> bytes | None:
    valor = os.environ.get("CGAPE_CHAVE_INTEGRIDADE") or ""
    arquivo = os.environ.get("CGAPE_CHAVE_INTEGRIDADE_ARQUIVO")
    if not valor and arquivo:
        try:
            with open(arquivo, encoding="utf-8") as f:
                valor = f.read().strip()
        except OSError as exc:
            log.error("Chave de integridade não lida (%s): %s", arquivo, exc)
    return valor.encode("utf-8") if valor else None


def _assinatura(dados: dict, chave: bytes) -> str:
    corpo = {k: v for k, v in dados.items() if k != CAMPO_ASSINATURA}
    canonico = json.dumps(corpo, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return hmac.new(chave, canonico, hashlib.sha256).hexdigest()


def _assinar(dados: dict) -> None:
    chave = _chave_integridade()
    if chave:
        dados[CAMPO_ASSINATURA] = _assinatura(dados, chave)
    else:
        # Sem a chave não há como produzir uma assinatura válida: não deixa
        # uma assinatura antiga (que deixaria de conferir) no arquivo.
        dados.pop(CAMPO_ASSINATURA, None)


def _integridade_ok(dados, origem: str) -> bool:
    chave = _chave_integridade()
    if not chave:
        return True
    assinatura = dados.get(CAMPO_ASSINATURA) if isinstance(dados, dict) else None
    if isinstance(assinatura, str) and hmac.compare_digest(assinatura, _assinatura(dados, chave)):
        return True
    log.error("Cadastro de usuários com assinatura ausente ou inválida (%s) — arquivo recusado", origem)
    registrar_evento("integridade_violada", categoria="seguranca",
                     detalhe=f"Assinatura do cadastro de usuários não confere ({origem})")
    return False


def _gravar_json_atomico(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".usuarios_", suffix=".tmp", dir=os.path.dirname(caminho))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=1)
        os.replace(tmp, caminho)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _espelhar_reserva(dados):
    try:
        _gravar_json_atomico(caminho_reserva(), dados)
    except OSError as exc:
        log.warning("Cópia de reserva dos usuários não gravada: %s", exc)


def _backup():
    origem = caminho_usuarios()
    if not os.path.isfile(origem):
        return
    pasta = os.path.join(pasta_sistema(), NOME_BACKUPS)
    try:
        os.makedirs(pasta, exist_ok=True)
        shutil.copy2(origem, os.path.join(pasta, f"usuarios_{_agora():%Y%m%d_%H%M%S_%f}.json"))
        antigos = sorted(f for f in os.listdir(pasta) if f.startswith("usuarios_"))
        for f in antigos[:-MAX_BACKUPS]:
            os.remove(os.path.join(pasta, f))
    except OSError as exc:
        log.warning("Backup do arquivo de usuários não gravado: %s", exc)


class _Trava:
    """Trava entre máquinas (arquivo .lock exclusivo; expira em 30 s)."""
    def __init__(self, espera=10.0, arquivo=None):
        self.caminho = (arquivo or caminho_usuarios()) + ".lock"
        self.espera = espera
        self.fd = None

    def __enter__(self):
        limite = time.time() + self.espera
        while True:
            try:
                self.fd = os.open(self.caminho, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(self.fd, str(os.getpid()).encode())
                return self
            except FileExistsError:
                try:
                    idade = time.time() - os.path.getmtime(self.caminho)
                except OSError:
                    idade = 0
                if idade > 30:
                    try:
                        os.remove(self.caminho)
                    except OSError:
                        pass
                    continue
                if time.time() > limite:
                    raise TimeoutError("o cadastro de usuários está sendo gravado em outra máquina — tente de novo")
                time.sleep(0.2)

    def __exit__(self, *exc):
        try:
            os.close(self.fd)
        finally:
            try:
                os.remove(self.caminho)
            except OSError:
                pass


# Cache da leitura (13/12/2026): desde a auditoria de segurança a sessão web
# é reconferida no cadastro a cada requisição (achado A2). A leitura só é
# refeita quando o arquivo muda (data/tamanho), quando esta máquina grava, ou
# depois de CACHE_SEGUNDOS — e a cópia de reserva só é regravada quando o
# conteúdo muda (antes era regravada a cada leitura).
CACHE_SEGUNDOS = 30.0
_cache_lock = threading.Lock()
_cache = {"assinatura": None, "quando": 0.0, "dados": None}


def _invalidar_cache():
    with _cache_lock:
        _cache["assinatura"] = None
        _cache["dados"] = None


def _carregar():
    """(dados, gravavel). Rede/pasta principal primeiro; sem ela, o arquivo de
    contas do site (modo web) ou a cópia de reserva — os dois só leitura."""
    principal = caminho_usuarios()
    try:
        st = os.stat(principal)
    except OSError:
        st = None
    if st is not None and os.path.isfile(principal):
        marca = (principal, st.st_mtime_ns, st.st_size, _chave_integridade())
        with _cache_lock:
            if (_cache["assinatura"] == marca and _cache["dados"] is not None
                    and time.monotonic() - _cache["quando"] < CACHE_SEGUNDOS):
                return copy.deepcopy(_cache["dados"]), True
        try:
            dados = _ler_json(principal)
            if not _integridade_ok(dados, principal):
                raise ValueError("assinatura de integridade inválida")
            _espelhar_reserva(dados)
            with _cache_lock:
                _cache.update(assinatura=marca, quando=time.monotonic(), dados=copy.deepcopy(dados))
            return dados, True
        except (OSError, ValueError) as exc:
            log.warning("Arquivo de usuários ilegível (%s): %s — usando a cópia de reserva", principal, exc)
    web = caminho_web()
    if web and os.path.isfile(web):
        try:
            dados = _ler_json(web)
            if isinstance(dados, dict) and _integridade_ok(dados, web):
                return dados, False
        except (OSError, ValueError) as exc:
            log.error("Arquivo de contas do site ilegível (%s): %s", web, exc)
        return None, False
    reserva = caminho_reserva()
    if os.path.isfile(reserva):
        try:
            dados = _ler_json(reserva)
            if _integridade_ok(dados, reserva):
                return dados, False
        except (OSError, ValueError) as exc:
            log.warning("Cópia de reserva dos usuários ilegível (%s): %s", reserva, exc)
    return None, False


def _alterar_raiz(funcao, fazer_backup=True):
    """Aplica funcao(dados_completos) -> resultado sob a trava e grava."""
    if not os.path.isfile(caminho_usuarios()):
        raise OSError("cadastro de usuários inacessível (pasta da rede fora do ar)")
    with _Trava():
        _invalidar_cache()
        dados = _ler_json(caminho_usuarios())
        if not _integridade_ok(dados, caminho_usuarios()):
            raise OSError("cadastro de usuários com assinatura de integridade inválida — "
                          "nenhuma alteração foi gravada")
        dados.setdefault("usuarios", {})
        resultado = funcao(dados)
        if fazer_backup:
            _backup()
            dados["revisao"] = int(dados.get("revisao") or 0) + 1
            dados["alterado_em"] = _agora().strftime("%d/%m/%Y %H:%M")
        _assinar(dados)
        _gravar_json_atomico(caminho_usuarios(), dados)
        _espelhar_reserva(dados)
        _invalidar_cache()
    return resultado


def _alterar(funcao, fazer_backup=True):
    """Aplica funcao(usuarios) -> resultado sob a trava e grava (com backup)."""
    return _alterar_raiz(lambda dados: funcao(dados.setdefault("usuarios", {})), fazer_backup=fazer_backup)


# ---------------------------------------------- auditoria de eventos ------
def _modo_execucao() -> str:
    return "Web" if os.environ.get("PAC_WEB_MODE") == "1" else "Desktop"


def _origem_execucao() -> str:
    if os.environ.get("PAC_WEB_MODE") == "1":
        try:
            from flask import has_request_context, request
            if has_request_context():
                # remote_addr já é o IP real quando há proxy confiável
                # (ProxyFix em servidor_web.py); X-Forwarded-For direto do
                # cliente não é usado, pois pode ser forjado (achado B1).
                return seguranca.texto_para_log(request.remote_addr or "", 64) or "web"
        except Exception:
            pass
        return "web"
    try:
        return socket.gethostname()
    except Exception:
        return "desktop"


def registrar_evento(
    tipo: str,
    usuario: str = "",
    detalhe: str = "",
    alvo: str = "",
    categoria: str = "acesso",
    extra: dict | None = None,
) -> None:
    """Registra evento estruturado na trilha de auditoria (rede + reserva local).
    Texto vindo do usuário (ex.: o login digitado numa tentativa recusada) é
    limpo e encurtado (seguranca.texto_para_log)."""
    evento = {
        "quando": _iso(_agora()),
        "categoria": seguranca.texto_para_log(categoria, 40),
        "tipo": seguranca.texto_para_log(tipo, 60),
        "usuario": seguranca.texto_para_log(usuario, 80).lower(),
        "alvo": seguranca.texto_para_log(alvo, 120),
        "modo": _modo_execucao(),
        "origem": _origem_execucao(),
        "detalhe": seguranca.texto_para_log(detalhe, 1000),
    }
    if extra:
        evento["extra"] = extra
    linha = json.dumps(evento, ensure_ascii=False) + "\n"
    gravou_rede = False
    try:
        pasta_sis = pasta_sistema()
        if os.path.isdir(pasta_sis):
            _anexar_com_rodizio(os.path.join(pasta_sis, NOME_AUDITORIA), linha)
            gravou_rede = True
    except OSError:
        pass
    try:
        arq_loc = caminho_auditoria_local()
        os.makedirs(os.path.dirname(arq_loc), exist_ok=True)
        _anexar_com_rodizio(arq_loc, linha)
    except OSError as exc:
        if not gravou_rede:
            log.warning("Auditoria de acesso não gravada (%s): %s", tipo, exc)


def _anexar_com_rodizio(caminho: str, linha: str) -> None:
    """Acrescenta a linha; passando de MAX_BYTES_AUDITORIA, o arquivo vira
    .1 (o .1 vira .2, ...), guardando no máximo MAX_ARQUIVOS_AUDITORIA antigos —
    a trilha não cresce sem limite com tentativas automáticas (achado M1)."""
    try:
        if os.path.getsize(caminho) > MAX_BYTES_AUDITORIA:
            for n in range(MAX_ARQUIVOS_AUDITORIA - 1, 0, -1):
                antigo = f"{caminho}.{n}"
                if os.path.exists(antigo):
                    os.replace(antigo, f"{caminho}.{n + 1}")
            os.replace(caminho, f"{caminho}.1")
    except OSError:
        pass
    with open(caminho, "a", encoding="utf-8") as f:
        f.write(linha)


def ler_eventos_auditoria(limite: int = 1000) -> list[dict]:
    """Lê e mescla eventos da trilha de auditoria (rede + máquina local, sem duplicar)."""
    vistos: set[tuple] = set()
    eventos: list[dict] = []
    for caminho in (caminho_auditoria_rede(), caminho_auditoria_local()):
        if not os.path.isfile(caminho):
            continue
        try:
            with open(caminho, encoding="utf-8", errors="replace") as f:
                linhas = f.readlines()[-MAX_LINHAS_AUDITORIA:]
            for lin in linhas:
                lin = lin.strip()
                if not lin:
                    continue
                try:
                    ev = json.loads(lin)
                except ValueError:
                    continue
                chave = (ev.get("quando"), ev.get("tipo"), ev.get("usuario"), ev.get("alvo"), ev.get("detalhe"))
                if chave not in vistos:
                    vistos.add(chave)
                    eventos.append(ev)
        except OSError:
            continue
    eventos.sort(key=lambda e: str(e.get("quando") or ""), reverse=True)
    return eventos[:limite]


# ------------------------------------------- políticas de segurança -------
def politicas_padrao() -> dict:
    return {
        "dias_provisoria": DIAS_PROVISORIA,
        "max_tentativas": MAX_TENTATIVAS,
        "minutos_bloqueio": MINUTOS_BLOQUEIO,
        "tamanho_minimo": TAMANHO_MINIMO,
        "exigir_letra": True,
        "exigir_numero": True,
        "exigir_especial": True,
        "bloquear_nome_usuario": True,
        "acesso_livre_ativo": True,
        "secoes_livre": list(SECOES_LIVRE),
    }


def obter_politicas(dados: dict | None = None) -> dict:
    if dados is None:
        dados, _ = _carregar()
    cfg = ((dados or {}).get("config_seguranca")) or {}
    base = politicas_padrao()
    if not isinstance(cfg, dict):
        return base
    saida = dict(base)
    for ch, mn, mx in (
        ("dias_provisoria", 1, 90),
        ("max_tentativas", 3, 20),
        ("minutos_bloqueio", 1, 240),
        ("tamanho_minimo", 6, 32),
    ):
        if ch in cfg:
            try:
                saida[ch] = max(mn, min(mx, int(cfg[ch])))
            except (TypeError, ValueError):
                pass
    for ch_b in ("exigir_letra", "exigir_numero", "exigir_especial", "bloquear_nome_usuario", "acesso_livre_ativo"):
        if ch_b in cfg:
            saida[ch_b] = bool(cfg[ch_b])
    if "secoes_livre" in cfg and isinstance(cfg["secoes_livre"], list):
        livres = [str(s).upper() for s in cfg["secoes_livre"] if str(s).upper() in SECOES_TODAS]
        saida["secoes_livre"] = livres
    return saida


def acesso_livre_permitido(dados: dict | None = None) -> bool:
    pol = obter_politicas(dados)
    return bool(pol.get("acesso_livre_ativo", True) and pol.get("secoes_livre"))


def salvar_politicas(novas: dict, por: str = "admin") -> dict:
    """Salva configurações globais de credenciais/bloqueio/acesso livre."""
    if not isinstance(novas, dict):
        raise ValueError("configurações inválidas")

    def aplicar(dados):
        atuais = obter_politicas(dados)
        mescladas = {**atuais, **novas}
        limpas = obter_politicas({"config_seguranca": mescladas})
        dados["config_seguranca"] = limpas
        return limpas

    res = _alterar_raiz(aplicar, fazer_backup=True)
    registrar_evento(
        "politica_alterada",
        usuario=por,
        categoria="admin",
        detalhe=(f"Provisória={res['dias_provisoria']}d, Máx.Tentativas={res['max_tentativas']}, "
                 f"Bloqueio={res['minutos_bloqueio']}min, Mín.Senha={res['tamanho_minimo']} carac., "
                 f"Livre={','.join(res['secoes_livre'])}"),
    )
    return res


# --------------------------------------------------------------- senha ----
def _hash(senha: str, sal_hex: str, iteracoes: int = ITERACOES) -> str:
    return hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), bytes.fromhex(sal_hex), iteracoes).hex()


def _novo_hash(senha):
    sal = os.urandom(16).hex()
    return {"sal": sal, "hash": _hash(senha, sal), "iteracoes": ITERACOES}


ITERACOES_LEGADO = 310_000   # registros gravados antes de existir o campo "iteracoes"


def _iteracoes_de(registro) -> int:
    try:
        n = int(registro.get("iteracoes") or ITERACOES_LEGADO)
    except (TypeError, ValueError):
        n = ITERACOES_LEGADO
    return max(1_000, min(n, 5_000_000))


def _confere(registro, senha) -> bool:
    try:
        esperado = registro["hash"]
        calculado = _hash(str(senha), registro["sal"], _iteracoes_de(registro))
    except (KeyError, ValueError, TypeError, AttributeError):
        return False
    return hmac.compare_digest(calculado, esperado)


def _precisa_rehash(registro) -> bool:
    return _iteracoes_de(registro) < ITERACOES


def _senha_repetida(registro, nova) -> bool:
    """A senha nova já foi usada (histórico) ou está entre as expostas?"""
    return any(isinstance(h, dict) and _confere(h, nova) for h in (registro.get("historico_senhas") or []))


def _acrescentar_historico(registro, item: dict, exposta: bool = False) -> bool:
    """Guarda {sal, hash, iteracoes} no histórico (as expostas nunca saem;
    das demais, ficam as MAX_HISTORICO_SENHAS mais recentes). True se mudou."""
    if not item.get("sal") or not item.get("hash"):
        return False
    historico = [h for h in (registro.get("historico_senhas") or []) if isinstance(h, dict)]
    for h in historico:
        if h.get("sal") == item["sal"] and h.get("hash") == item["hash"]:
            if exposta and not h.get("exposta"):
                h["exposta"] = True
                registro["historico_senhas"] = historico
                return True
            return False
    novo = {"sal": item["sal"], "hash": item["hash"], "iteracoes": _iteracoes_de(item)}
    if exposta:
        novo["exposta"] = True
    historico.append(novo)
    expostas = [h for h in historico if h.get("exposta")]
    comuns = [h for h in historico if not h.get("exposta")][-MAX_HISTORICO_SENHAS:]
    registro["historico_senhas"] = expostas + comuns
    return True


def _empilhar_senha_atual(registro) -> None:
    _acrescentar_historico(registro, {"sal": registro.get("sal"), "hash": registro.get("hash"),
                                      "iteracoes": _iteracoes_de(registro)})


def _nova_versao_sessao(registro) -> None:
    # Sessões web guardam a versão do cadastro; mudou aqui, elas caem na
    # próxima requisição (achado A2).
    registro["versao_sessao"] = int(registro.get("versao_sessao") or 0) + 1


def problemas_senha(nova, usuario="", atual=None, politicas: dict | None = None):
    """Lista de regras não atendidas (vazia = senha aceita)."""
    pol = politicas or obter_politicas()
    tam_min = int(pol.get("tamanho_minimo") or TAMANHO_MINIMO)
    nova = str(nova or "")
    erros = []
    if len(nova) < tam_min:
        erros.append(f"ter pelo menos {tam_min} caracteres")
    if pol.get("exigir_letra", True) and not re.search(r"[^\W\d_]", nova):
        erros.append("ter pelo menos uma letra")
    if pol.get("exigir_numero", True) and not re.search(r"\d", nova):
        erros.append("ter pelo menos um número")
    if pol.get("exigir_especial", True) and not re.search(r"[^\w\s]|_", nova):
        erros.append("ter pelo menos um caractere especial (ex.: @ # $ % & * ! ?)")
    if re.search(r"\s", nova):
        erros.append("não ter espaços")
    if pol.get("bloquear_nome_usuario", True):
        u = str(usuario or "").lower()
        partes = [p for p in re.split(r"[._\-]", u) if len(p) >= 4]
        if u and (u in nova.lower() or any(p in nova.lower() for p in partes)):
            erros.append("não conter o seu nome de usuário")
    if atual is not None and nova == atual:
        erros.append("ser diferente da senha atual")
    return erros


# ------------------------------------------------------------- sessões ----
def _sessao_de(chave, reg, liberar=True):
    return {
        "usuario": chave,
        "nome": reg.get("nome") or chave,
        "perfil": reg.get("perfil") or "usuario",
        "secoes": [s for s in (reg.get("secoes") or SECOES_TODAS) if s in SECOES_TODAS] if liberar else [],
        "permissoes": permissoes_de_registro(chave, reg) if liberar else {},
        "versao": int(reg.get("versao_sessao") or 0),
    }


def _login_digitado(usuario) -> str:
    # O login vem do formulário: sem caracteres de controle e com teto de
    # tamanho (os logins válidos têm no máximo 41 caracteres).
    return seguranca.texto_para_log(usuario, 64).lower()


def sessao_usuario(chave):
    """Sessão de um usuário já autenticado, montada do cadastro ATUAL
    (relançamento do programa e reconferência da sessão web a cada
    requisição). Senha pendente de troca -> sem seções; inativo, excluído ou
    cadastro inacessível -> None."""
    chave = str(chave or "").strip().lower()
    dados, _g = _carregar()
    reg = ((dados or {}).get("usuarios") or {}).get(chave)
    if not reg or not reg.get("ativo", True):
        return None
    return _sessao_de(chave, reg, liberar=not reg.get("trocar_senha"))


def sessao_livre():
    pol = obter_politicas()
    if not pol.get("acesso_livre_ativo", True):
        secoes = []
    else:
        secoes = list(pol["secoes_livre"]) if "secoes_livre" in pol else list(SECOES_LIVRE)
    return {"usuario": "", "nome": "Acesso livre", "perfil": "", "secoes": secoes, "permissoes": {}}


def entrar(usuario, senha):
    """Login. Devolve dict:
      {"ok": True, "sessao": {...}}                          -> entra
      {"ok": False, "trocar_senha": True, "usuario", "nome"} -> senha certa, mas provisória
      {"ok": False, "mensagem": "..."}                       -> recusado
    """
    chave = _login_digitado(usuario)
    dados, gravavel = _carregar()
    if dados is None:
        _hash(str(senha or "x"), "00" * 16)
        registrar_evento("login_erro_rede", usuario=chave, detalhe="Cadastro de usuários inacessível")
        return {"ok": False, "mensagem": "Cadastro de usuários inacessível (pasta da rede fora do ar). "
                                         "Use o ACESSO LIVRE ou tente de novo dentro da rede."}
    pol = obter_politicas(dados)

    reg = (dados.get("usuarios") or {}).get(chave)
    if not reg or not senha or not reg.get("ativo", True):
        _hash(str(senha or "x"), "00" * 16)   # mesmo custo: não revela quem existe
        mot = "conta inativa" if (reg and not reg.get("ativo", True)) else "usuário inexistente ou senha vazia"
        registrar_evento("login_recusado", usuario=chave, detalhe=f"Tentativa recusada ({mot})")
        return {"ok": False, "mensagem": MENSAGEM_RECUSA}
    if _conferir_com_bloqueio(chave, reg, senha, gravavel, pol, "login") is not None:
        # Mesma mensagem para senha errada, conta bloqueada e usuário
        # inexistente: a resposta não revela quais logins existem (achado B6).
        return {"ok": False, "mensagem": MENSAGEM_RECUSA}
    # senha certa
    if reg.get("trocar_senha"):
        expira = _de_iso(reg.get("provisoria_expira_em"))
        if expira and expira < _agora():
            registrar_evento("login_provisoria_expirada", usuario=chave, detalhe="Senha provisória expirada")
            return {"ok": False, "mensagem": "Sua senha provisória expirou. Peça ao administrador uma nova."}
        if not gravavel:
            return {"ok": False, "mensagem": "Você precisa definir uma senha nova, e isso só é possível dentro "
                                             "da rede (pasta X:). Conecte-se e tente de novo."}
        registrar_evento("login_provisoria", usuario=chave, detalhe="Autenticado com senha provisória (aguardando troca)")
        return {"ok": False, "trocar_senha": True, "usuario": chave, "nome": reg.get("nome") or chave}
    sess = _sessao_de(chave, reg)
    if gravavel:
        try:
            def registra_login(us):
                r = us[chave]
                r["tentativas_falhas"] = 0
                r.pop("bloqueado_ate", None)
                r["ultimo_login"] = _iso(_agora())
                r["total_logins"] = int(r.get("total_logins") or 0) + 1
                if _precisa_rehash(r) and _confere(r, senha):
                    # hash antigo (310.000 iterações): refeito com ITERACOES,
                    # agora que a senha está em mãos (achado B4)
                    r.update(_novo_hash(senha))
            _alterar(registra_login, fazer_backup=False)
        except (OSError, TimeoutError, ValueError, KeyError) as exc:
            log.warning("Registro de último login não gravado: %s", exc)
    registrar_evento("login_ok", usuario=chave, detalhe=f"Login realizado ({sess['nome']} · perfil {sess['perfil']})")
    return {"ok": True, "sessao": sess}


def _contar_tentativa(chave, max_tent, min_bloq) -> str:
    """Bloqueio por tentativas com o cadastro só leitura, num arquivo local
    dividido pelos processos do servidor. Conta ANTES de conferir a senha, para
    tentativas simultâneas não passarem do limite. "" = pode conferir;
    "ultima" = pode, mas errar bloqueia; "bloqueado" = recusar."""
    caminho = caminho_bloqueios()
    try:
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        with _Trava(arquivo=caminho):
            contas = _ler_json(caminho) if os.path.isfile(caminho) else {}
            r = contas.get(chave) or {}
            ate = _de_iso(r.get("bloqueado_ate"))
            if ate and ate > _agora():
                return "bloqueado"
            n = 1 if ate else int(r.get("tentativas") or 0) + 1
            ultima = n >= max_tent
            contas[chave] = ({"bloqueado_ate": _iso(_agora() + dt.timedelta(minutes=min_bloq))}
                             if ultima else {"tentativas": n})
            _gravar_json_atomico(caminho, contas)
            return "ultima" if ultima else ""
    except (OSError, TimeoutError, ValueError, TypeError, AttributeError) as exc:
        log.warning("Bloqueio por tentativas não gravado: %s", exc)
        # no site público, sem como contar tentativas não se confere senha
        return "bloqueado" if os.environ.get("PAC_WEB_MODE") == "1" else ""


def _zerar_tentativas(chave) -> None:
    caminho = caminho_bloqueios()
    try:
        with _Trava(arquivo=caminho):
            contas = _ler_json(caminho)
            if contas.pop(chave, None) is not None:
                _gravar_json_atomico(caminho, contas)
    except (OSError, TimeoutError, ValueError) as exc:
        log.warning("Tentativas de senha não zeradas: %s", exc)


def _conferir_com_bloqueio(chave, reg, senha, gravavel, pol, contexto):
    """Confere a senha respeitando e alimentando o bloqueio por tentativas.
    Usada pelo login E pela troca de senha (achado A1: antes a troca conferia
    a senha atual sem bloqueio nenhum). None = senha certa; senão o motivo
    ("bloqueado", "bloqueou" ou "incorreta")."""
    max_tent = int(pol.get("max_tentativas") or MAX_TENTATIVAS)
    min_bloq = int(pol.get("minutos_bloqueio") or MINUTOS_BLOQUEIO)
    bloqueio = _de_iso(reg.get("bloqueado_ate"))
    if bloqueio and bloqueio > _agora():
        _hash(str(senha or "x"), "00" * 16)   # mesmo custo de uma conferência
        minutos = max(1, int((bloqueio - _agora()).total_seconds() // 60) + 1)
        registrar_evento(f"{contexto}_bloqueado", usuario=chave, categoria="seguranca",
                         detalhe=f"Tentativa com a conta bloqueada ({minutos} min restantes)")
        return "bloqueado"
    local = "" if gravavel else _contar_tentativa(chave, max_tent, min_bloq)
    if local == "bloqueado":
        _hash(str(senha or "x"), "00" * 16)
        registrar_evento(f"{contexto}_bloqueado", usuario=chave, categoria="seguranca",
                         detalhe="Tentativa com a conta bloqueada")
        return "bloqueado"
    if _confere(reg, senha):
        if not gravavel:
            _zerar_tentativas(chave)
        return None
    if local == "ultima":
        registrar_evento("conta_bloqueada", usuario=chave, categoria="seguranca",
                         detalhe=f"Bloqueado por {min_bloq} min após {max_tent} tentativas falhas ({contexto})")
        return "bloqueou"
    if gravavel:
        try:
            def falha(us):
                r = us[chave]
                r["tentativas_falhas"] = int(r.get("tentativas_falhas") or 0) + 1
                if r["tentativas_falhas"] >= max_tent:
                    r["bloqueado_ate"] = _iso(_agora() + dt.timedelta(minutes=min_bloq))
                    r["tentativas_falhas"] = 0
                    return True
                return False
            if _alterar(falha, fazer_backup=False):
                registrar_evento("conta_bloqueada", usuario=chave, categoria="seguranca",
                                 detalhe=f"Bloqueado por {min_bloq} min após {max_tent} tentativas falhas ({contexto})")
                return "bloqueou"
        except (OSError, TimeoutError, ValueError, KeyError) as exc:
            log.warning("Tentativa de senha errada não registrada (bloqueio por tentativas): %s", exc)
    if contexto == "login":
        registrar_evento("login_senha_incorreta", usuario=chave, detalhe="Senha incorreta")
    else:
        registrar_evento("troca_senha_falha", usuario=chave, detalhe="Senha atual incorreta na tentativa de troca")
    return "incorreta"


def autenticar(usuario, senha):
    """Compatibilidade: sessão ou None (senha provisória conta como None)."""
    r = entrar(usuario, senha)
    return r.get("sessao") if r.get("ok") else None


def trocar_senha(usuario, atual, nova, confirmacao):
    """Troca obrigatória (senha provisória) ou voluntária. Confere a senha
    atual de novo no servidor, com o MESMO bloqueio por tentativas do login.
    Devolve {"ok", "mensagem", "sessao"?}."""
    chave = _login_digitado(usuario)
    if str(nova or "") != str(confirmacao or ""):
        return {"ok": False, "mensagem": "A confirmação não é igual à senha nova."}
    dados, gravavel = _carregar()
    if not gravavel:
        # antes de olhar o usuário: a resposta não depende de ele existir
        return {"ok": False, "mensagem": "Troca de senha indisponível fora da rede (pasta X:)."}
    reg = ((dados or {}).get("usuarios") or {}).get(chave)
    if not reg or not reg.get("ativo", True) or not atual:
        _hash(str(atual or "x"), "00" * 16)
        registrar_evento("troca_senha_falha", usuario=chave,
                         detalhe="Tentativa de troca recusada (usuário inexistente/inativo ou senha atual vazia)")
        return {"ok": False, "mensagem": MENSAGEM_RECUSA}
    pol = obter_politicas(dados)
    if _conferir_com_bloqueio(chave, reg, atual, gravavel, pol, "troca_senha") is not None:
        return {"ok": False, "mensagem": MENSAGEM_RECUSA}
    if reg.get("trocar_senha"):
        expira = _de_iso(reg.get("provisoria_expira_em"))
        if expira and expira < _agora():
            return {"ok": False, "mensagem": "Sua senha provisória expirou. Peça ao administrador uma nova."}
    erros = problemas_senha(nova, chave, atual, politicas=pol)
    if not erros and _senha_repetida(reg, nova):
        erros.append("ser diferente das senhas usadas anteriormente")
    if erros:
        return {"ok": False, "mensagem": "A senha nova precisa " + "; ".join(erros) + "."}

    def aplicar(us):
        r = us[chave]
        _empilhar_senha_atual(r)
        r.update(_novo_hash(nova))
        _nova_versao_sessao(r)
        r["trocar_senha"] = False
        r.pop("provisoria_expira_em", None)
        r["senha_alterada_em"] = _iso(_agora())
        r["tentativas_falhas"] = 0
        r.pop("bloqueado_ate", None)
        r["ultimo_login"] = _iso(_agora())
        r["total_logins"] = int(r.get("total_logins") or 0) + 1
        return dict(r)
    try:
        novo = _alterar(aplicar)
    except (OSError, TimeoutError, ValueError) as exc:
        return {"ok": False, "mensagem": f"Não foi possível gravar a senha: {exc}"}
    registrar_evento("senha_alterada", usuario=chave, detalhe="Usuário definiu nova senha pessoal")
    return {"ok": True, "mensagem": "Senha alterada.", "sessao": _sessao_de(chave, novo)}


# ------------------------------------------------- administração (painel) ----
def _validar_secoes(secoes):
    secoes = [str(s).upper() for s in (secoes or SECOES_TODAS)]
    ruins = [s for s in secoes if s not in SECOES_TODAS]
    if ruins:
        raise ValueError(f"seção desconhecida: {', '.join(ruins)} (use {', '.join(SECOES_TODAS)})")
    # preserva a ordem canônica de SECOES_TODAS sem duplicatas
    return [s for s in SECOES_TODAS if s in secoes]


def _validar_login(chave: str) -> str:
    chave = str(chave or "").strip().lower()
    if not re.fullmatch(r"[a-z0-9][a-z0-9._-]{2,40}", chave):
        raise ValueError("identificador de usuário inválido (use letras minúsculas, números, ponto, hífen ou sublinhado, 3 a 41 caracteres)")
    return chave


def _validar_email(email) -> str:
    """E-mail opcional do usuário: vazio é aceito; senão, formato simples
    nome@dominio.tld, guardado em minúsculas."""
    texto = str(email or "").strip().lower()
    if not texto:
        return ""
    if len(texto) > 120 or not re.fullmatch(r"[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)*\.[a-z]{2,}", texto):
        raise ValueError("e-mail inválido (use o formato nome@dominio.gov.br)")
    return texto


TAMANHO_MINIMO_PROVISORIA = 8


def _validar_senha_definida_pelo_admin(senha, chave, exigir_troca) -> None:
    """Senha provisória (troca obrigatória no 1º login): mínimo de 8
    caracteres, sem espaços. Senha definitiva escolhida pelo administrador:
    a MESMA política das senhas pessoais (achado B5)."""
    senha = str(senha or "")
    if exigir_troca:
        if len(senha) < TAMANHO_MINIMO_PROVISORIA:
            raise ValueError(f"senha provisória muito curta (mínimo {TAMANHO_MINIMO_PROVISORIA} caracteres)")
        if re.search(r"\s", senha):
            raise ValueError("a senha provisória não pode ter espaços")
        return
    erros = problemas_senha(senha, chave)
    if erros:
        raise ValueError("a senha definitiva precisa " + "; ".join(erros))


def _normalizar_permissoes(perms, chave: str, perfil: str) -> dict[str, bool]:
    base = _permissoes_padrao_legado(chave, perfil)
    if not isinstance(perms, dict):
        return base
    return {k: bool(perms.get(k, base[k])) for k in PERMISSOES_TODAS}


def criar_usuario(
    usuario,
    nome,
    senha_provisoria,
    secoes=None,
    perfil="usuario",
    por="admin",
    permissoes=None,
    cargo="",
    observacao="",
    exigir_troca=True,
    dias_validade=None,
    email="",
):
    chave = _validar_login(usuario)
    email = _validar_email(email)
    if perfil not in PERFIS:
        raise ValueError("perfil inválido")
    _validar_senha_definida_pelo_admin(senha_provisoria, chave, exigir_troca)
    secoes = _validar_secoes(secoes)

    def aplicar(dados):
        us = dados.setdefault("usuarios", {})
        if chave in us:
            raise ValueError(f"o usuário '{chave}' já existe")
        pol = obter_politicas(dados)
        dias = int(dias_validade) if dias_validade is not None else int(pol.get("dias_provisoria") or DIAS_PROVISORIA)
        dias = max(1, min(90, dias))
        perms = _normalizar_permissoes(permissoes, chave, perfil)
        reg = {
            "nome": str(nome or chave).strip() or chave,
            "perfil": perfil,
            "secoes": secoes,
            "permissoes": perms,
            "cargo": str(cargo or "").strip(),
            "email": email,
            "observacao": str(observacao or "").strip(),
            "ativo": True,
            **_novo_hash(senha_provisoria),
            "trocar_senha": bool(exigir_troca),
            "tentativas_falhas": 0,
            "criado_em": _iso(_agora()),
            "criado_por": por,
        }
        if exigir_troca:
            reg["provisoria_expira_em"] = _iso(_agora() + dt.timedelta(days=dias))
        else:
            reg["senha_alterada_em"] = _iso(_agora())
        us[chave] = reg
        return chave

    res = _alterar_raiz(aplicar)
    registrar_evento(
        "usuario_criado",
        usuario=por,
        alvo=chave,
        categoria="admin",
        detalhe=f"Novo usuário '{chave}' ({nome}) criado · perfil={perfil} · seções={','.join(secoes)}",
    )
    return res


def redefinir_senha(usuario, senha_provisoria, por="admin", exigir_troca=True, dias_validade=None):
    """Define nova senha pelo administrador (provisória c/ troca obrigatória por padrão, ou fixa) e desbloqueia."""
    chave = str(usuario or "").strip().lower()
    _validar_senha_definida_pelo_admin(senha_provisoria, chave, exigir_troca)

    def aplicar(dados):
        us = dados.setdefault("usuarios", {})
        if chave not in us:
            raise ValueError("usuário não encontrado")
        pol = obter_politicas(dados)
        dias = int(dias_validade) if dias_validade is not None else int(pol.get("dias_provisoria") or DIAS_PROVISORIA)
        dias = max(1, min(90, dias))
        r = us[chave]
        _empilhar_senha_atual(r)            # a pessoa não volta à senha anterior
        r.update(_novo_hash(senha_provisoria))
        _nova_versao_sessao(r)              # sessões abertas caem (achado A2)
        r["trocar_senha"] = bool(exigir_troca)
        if exigir_troca:
            r["provisoria_expira_em"] = _iso(_agora() + dt.timedelta(days=dias))
        else:
            r.pop("provisoria_expira_em", None)
            r["senha_alterada_em"] = _iso(_agora())
        r["tentativas_falhas"] = 0
        r.pop("bloqueado_ate", None)
        r["redefinida_em"] = _iso(_agora())
        r["redefinida_por"] = por
        return chave

    res = _alterar_raiz(aplicar)
    modo_s = "provisória (troca no próximo login)" if exigir_troca else "definitiva"
    registrar_evento("senha_redefinida", usuario=por, alvo=chave, categoria="admin", detalhe=f"Senha de '{chave}' redefinida ({modo_s})")
    return res


def alterar_usuario(
    usuario,
    nome=None,
    secoes=None,
    perfil=None,
    ativo=None,
    por="admin",
    permissoes=None,
    cargo=None,
    observacao=None,
    novo_usuario=None,
    forcar_troca_senha=None,
    email=None,
):
    chave = str(usuario or "").strip().lower()
    email = _validar_email(email) if email is not None else None
    ator = str(por or "").strip().lower()
    nova_chave = _validar_login(novo_usuario) if (novo_usuario and str(novo_usuario).strip().lower() != chave) else None

    if chave == ator:
        if ativo is False:
            raise ValueError("você não pode desativar o seu próprio usuário administrador")
        if perfil is not None and perfil != "admin":
            raise ValueError("você não pode remover o perfil de administrador da sua própria conta")

    def aplicar(dados):
        us = dados.setdefault("usuarios", {})
        if chave not in us:
            raise ValueError("usuário não encontrado")
        if nova_chave and nova_chave in us:
            raise ValueError(f"já existe um usuário com o login '{nova_chave}'")
        r = us[chave]
        mudancas = []
        if nome is not None and str(nome).strip() != (r.get("nome") or ""):
            r["nome"] = str(nome).strip() or (nova_chave or chave)
            mudancas.append(f"nome='{r['nome']}'")
        if perfil is not None:
            if perfil not in PERFIS:
                raise ValueError("perfil inválido")
            if r.get("perfil") != perfil:
                # Garante que continue existindo pelo menos 1 admin ativo
                if r.get("perfil") == "admin" and perfil != "admin":
                    outros_admins = [k for k, v in us.items() if k != chave and v.get("perfil") == "admin" and v.get("ativo", True)]
                    if not outros_admins:
                        raise ValueError("o sistema precisa manter pelo menos um administrador ativo")
                r["perfil"] = perfil
                mudancas.append(f"perfil={perfil}")
        if secoes is not None:
            sec_val = _validar_secoes(secoes)
            if not sec_val:
                raise ValueError("selecione pelo menos uma seção")
            if r.get("secoes") != sec_val:
                r["secoes"] = sec_val
                mudancas.append(f"seções={','.join(sec_val)}")
        if permissoes is not None and isinstance(permissoes, dict):
            atuais_p = permissoes_de_registro(chave, r)
            novas_p = {k: bool(permissoes.get(k, atuais_p[k])) for k in PERMISSOES_TODAS}
            if novas_p != atuais_p or "permissoes" not in r:
                r["permissoes"] = novas_p
                ativas_p = [k for k, v in novas_p.items() if v]
                mudancas.append(f"permissões={','.join(ativas_p) or 'nenhuma'}")
        if ativo is not None and bool(ativo) != bool(r.get("ativo", True)):
            if not bool(ativo) and r.get("perfil") == "admin":
                outros_admins = [k for k, v in us.items() if k != chave and v.get("perfil") == "admin" and v.get("ativo", True)]
                if not outros_admins:
                    raise ValueError("não é possível desativar o único administrador ativo")
            r["ativo"] = bool(ativo)
            mudancas.append("ativado" if r["ativo"] else "desativado")
        if cargo is not None and str(cargo).strip() != str(r.get("cargo") or ""):
            r["cargo"] = str(cargo).strip()
            mudancas.append("cargo atualizado")
        if email is not None and email != str(r.get("email") or ""):
            r["email"] = email
            mudancas.append("e-mail atualizado")
        if observacao is not None and str(observacao).strip() != str(r.get("observacao") or ""):
            r["observacao"] = str(observacao).strip()
            mudancas.append("observação atualizada")
        if forcar_troca_senha is not None and bool(forcar_troca_senha) != bool(r.get("trocar_senha")):
            r["trocar_senha"] = bool(forcar_troca_senha)
            if r["trocar_senha"]:
                pol = obter_politicas(dados)
                r["provisoria_expira_em"] = _iso(_agora() + dt.timedelta(days=int(pol.get("dias_provisoria") or DIAS_PROVISORIA)))
                mudancas.append("troca obrigatória ativada")
            else:
                r.pop("provisoria_expira_em", None)
                mudancas.append("troca obrigatória desmarcada")
        destino_chave = chave
        if nova_chave:
            us[nova_chave] = us.pop(chave)
            destino_chave = nova_chave
            mudancas.append(f"login renomeado '{chave}' -> '{nova_chave}'")
        # Mudou o que a sessão autoriza (perfil, seções, permissões, status,
        # troca obrigatória ou login): sessões web abertas caem (achado A2).
        sensiveis = ("perfil=", "seções=", "permissões=", "ativado", "desativado", "troca obrigatória", "login renomeado")
        if any(m.startswith(sensiveis) for m in mudancas):
            _nova_versao_sessao(r)
        r["alterado_em"] = _iso(_agora())
        r["alterado_por"] = por
        return destino_chave, mudancas

    destino, muds = _alterar_raiz(aplicar)
    registrar_evento(
        "usuario_alterado",
        usuario=por,
        alvo=destino,
        categoria="admin",
        detalhe=f"Usuário '{destino}' atualizado: {'; '.join(muds) if muds else 'dados confirmados'}",
    )
    return destino


def desbloquear(usuario, por="admin"):
    chave = str(usuario or "").strip().lower()

    def aplicar(us):
        if chave not in us:
            raise ValueError("usuário não encontrado")
        us[chave]["tentativas_falhas"] = 0
        us[chave].pop("bloqueado_ate", None)
        return chave

    res = _alterar(aplicar)
    registrar_evento("usuario_desbloqueado", usuario=por, alvo=chave, categoria="admin", detalhe=f"Conta '{chave}' desbloqueada")
    return res


def excluir_usuario(usuario, por="admin"):
    chave = str(usuario or "").strip().lower()
    ator = str(por or "").strip().lower()
    if chave == ator:
        raise ValueError("você não pode excluir a sua própria conta de administrador")

    def aplicar(us):
        if chave not in us:
            raise ValueError("usuário não encontrado")
        reg = us[chave]
        if reg.get("perfil") == "admin":
            outros_admins = [k for k, v in us.items() if k != chave and v.get("perfil") == "admin" and v.get("ativo", True)]
            if not outros_admins:
                raise ValueError("não é possível excluir o único administrador ativo")
        removido = us.pop(chave)
        return removido.get("nome") or chave

    nome_rem = _alterar(aplicar)
    registrar_evento("usuario_excluido", usuario=por, alvo=chave, categoria="admin", detalhe=f"Usuário '{chave}' ({nome_rem}) excluído")
    return chave


def listar_usuarios():
    """Resumo completo SEM hash/sal (para telas e administração)."""
    dados, _g = _carregar()
    agora = _agora()
    saida = []
    for chave, r in sorted(((dados or {}).get("usuarios") or {}).items()):
        bloq_ate = _de_iso(r.get("bloqueado_ate"))
        exp_ate = _de_iso(r.get("provisoria_expira_em"))
        bloqueado_ativo = bool(bloq_ate and bloq_ate > agora)
        provisoria_expirada = bool(r.get("trocar_senha") and exp_ate and exp_ate < agora)
        saida.append({
            "usuario": chave,
            "nome": r.get("nome") or chave,
            "perfil": r.get("perfil") or "usuario",
            "cargo": r.get("cargo") or "",
            "email": r.get("email") or "",
            "observacao": r.get("observacao") or "",
            "secoes": [s for s in (r.get("secoes") or SECOES_TODAS) if s in SECOES_TODAS],
            "permissoes": permissoes_de_registro(chave, r),
            "ativo": bool(r.get("ativo", True)),
            "trocar_senha": bool(r.get("trocar_senha")),
            "provisoria_expira_em": r.get("provisoria_expira_em"),
            "provisoria_expirada": provisoria_expirada,
            "bloqueado_ate": r.get("bloqueado_ate"),
            "bloqueado_ativo": bloqueado_ativo,
            "tentativas_falhas": int(r.get("tentativas_falhas") or 0),
            "ultimo_login": r.get("ultimo_login"),
            "total_logins": int(r.get("total_logins") or (1 if r.get("ultimo_login") else 0)),
            "senha_alterada_em": r.get("senha_alterada_em"),
            "criado_em": r.get("criado_em"),
            "criado_por": r.get("criado_por") or "",
            "alterado_em": r.get("alterado_em"),
            "alterado_por": r.get("alterado_por") or "",
            "redefinida_em": r.get("redefinida_em"),
            "redefinida_por": r.get("redefinida_por") or "",
        })
    return saida


# ------------------------------------------- senhas expostas (achado A4) ----
def marcar_senha_exposta(usuario, sal_hex, hash_hex, iteracoes, por="seguranca", forcar_troca=True) -> dict:
    """Registra um hash que vazou (ex.: no histórico público do git) como
    senha proibida para a conta e, por padrão, exige troca de senha no
    próximo login (a pessoa entra com a senha atual e define uma nova, que
    não pode ser a exposta). Devolve {"usuario", "historico", "troca"}."""
    chave = str(usuario or "").strip().lower()
    item = {"sal": str(sal_hex or ""), "hash": str(hash_hex or ""), "iteracoes": int(iteracoes or ITERACOES_LEGADO)}
    if not re.fullmatch(r"[0-9a-f]{32}", item["sal"]) or not re.fullmatch(r"[0-9a-f]{64}", item["hash"]):
        raise ValueError("sal/hash em formato inesperado")

    def aplicar(dados):
        us = dados.setdefault("usuarios", {})
        if chave not in us:
            raise ValueError("usuário não encontrado")
        r = us[chave]
        mudou_hist = _acrescentar_historico(r, item, exposta=True)
        mesma_senha = r.get("sal") == item["sal"] and r.get("hash") == item["hash"]
        troca = False
        if (forcar_troca or mesma_senha) and not r.get("trocar_senha"):
            pol = obter_politicas(dados)
            r["trocar_senha"] = True
            r["provisoria_expira_em"] = _iso(_agora() + dt.timedelta(days=int(pol.get("dias_provisoria") or DIAS_PROVISORIA)))
            _nova_versao_sessao(r)
            troca = True
        return {"usuario": chave, "historico": mudou_hist, "troca": troca, "mesma_senha": mesma_senha}

    res = _alterar_raiz(aplicar)
    registrar_evento("senha_exposta_bloqueada", usuario=por, alvo=chave, categoria="seguranca",
                     detalhe=("Hash exposto registrado como senha proibida"
                              + ("; troca de senha exigida no próximo login" if res["troca"] else "")))
    return res


def assinar_cadastro() -> str:
    """Assina (HMAC) o usuarios.json atual com a chave de integridade."""
    if not _chave_integridade():
        raise RuntimeError("defina CGAPE_CHAVE_INTEGRIDADE (ou CGAPE_CHAVE_INTEGRIDADE_ARQUIVO) antes de assinar")
    caminho = caminho_usuarios()
    if not os.path.isfile(caminho):
        raise OSError(f"cadastro não encontrado: {caminho}")
    with _Trava():
        dados = _ler_json(caminho)
        _backup()
        _assinar(dados)
        _gravar_json_atomico(caminho, dados)
        _espelhar_reserva(dados)
        _invalidar_cache()
    registrar_evento("cadastro_assinado", categoria="seguranca", detalhe="Cadastro de usuários assinado (HMAC)")
    return caminho


if __name__ == "__main__":
    if sys.argv[1:] == ["--assinar"]:
        print("Cadastro assinado:", assinar_cadastro())
    else:
        print("Uso: python acesso.py --assinar   (com CGAPE_CHAVE_INTEGRIDADE definida)")

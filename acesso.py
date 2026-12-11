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
"""
from __future__ import annotations

import datetime as dt
import hashlib
import hmac
import json
import os
import re
import shutil
import socket
import tempfile
import time

import config
import relogio
from registro import log

ITERACOES = 310_000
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

# Padrões históricos para registros antigos que ainda não têm a chave
# "permissoes" gravada no JSON:
# - Quem pode criar/editar/excluir ações do CONTROLE DE PRAZOS (25/11/2026):
#   Silvana e Diego.
EDITORES_PRAZOS = ("silvana.silva", "diego.figueiredo")
# - Gerador de gráficos do SISTEMA PRISIONAL (sistema_prisional.py, 27/11/2026):
#   Silvana e Diego.
ACESSO_SISTEMA_PRISIONAL = ("silvana.silva", "diego.figueiredo")
# - Alerta de nomes no painel do DOE (doe_monitor.py, 03/12/2026):
#   Diego e Henrique.
ACESSO_ALERTA_DOE = ("diego.figueiredo", "henrique.santana")

PERMISSOES_TODAS = ("editar_prazos", "alerta_doe", "sistema_prisional")


def _permissoes_padrao_legado(chave: str, perfil: str = "usuario") -> dict[str, bool]:
    u = str(chave or "").strip().lower()
    eh_adm = (perfil == "admin")
    return {
        "editar_prazos": eh_adm or (u in EDITORES_PRAZOS),
        "alerta_doe": eh_adm or (u in ACESSO_ALERTA_DOE),
        "sistema_prisional": u in ACESSO_SISTEMA_PRISIONAL,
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
    return eh_admin(s) or (u in EDITORES_PRAZOS)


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
    return u in ACESSO_SISTEMA_PRISIONAL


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
    return eh_admin(s) or (u in ACESSO_ALERTA_DOE)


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
    def __init__(self, espera=10.0):
        self.caminho = caminho_usuarios() + ".lock"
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


def _carregar():
    """(dados, gravavel). Rede/pasta principal primeiro; sem ela, cópia de reserva (só leitura)."""
    principal = caminho_usuarios()
    if os.path.isfile(principal):
        try:
            dados = _ler_json(principal)
            _espelhar_reserva(dados)
            return dados, True
        except (OSError, ValueError) as exc:
            log.warning("Arquivo de usuários ilegível (%s): %s — usando a cópia de reserva", principal, exc)
    reserva = caminho_reserva()
    if os.path.isfile(reserva):
        try:
            return _ler_json(reserva), False
        except (OSError, ValueError) as exc:
            log.warning("Cópia de reserva dos usuários ilegível (%s): %s", reserva, exc)
    return None, False


def _alterar_raiz(funcao, fazer_backup=True):
    """Aplica funcao(dados_completos) -> resultado sob a trava e grava."""
    if not os.path.isfile(caminho_usuarios()):
        raise OSError("cadastro de usuários inacessível (pasta da rede fora do ar)")
    with _Trava():
        dados = _ler_json(caminho_usuarios())
        dados.setdefault("usuarios", {})
        resultado = funcao(dados)
        if fazer_backup:
            _backup()
            dados["revisao"] = int(dados.get("revisao") or 0) + 1
            dados["alterado_em"] = _agora().strftime("%d/%m/%Y %H:%M")
        _gravar_json_atomico(caminho_usuarios(), dados)
        _espelhar_reserva(dados)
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
                ip = (request.headers.get("X-Forwarded-For") or request.remote_addr or "").split(",")[0].strip()
                return ip or "web"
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
    """Registra evento estruturado na trilha de auditoria (rede + reserva local)."""
    evento = {
        "quando": _iso(_agora()),
        "categoria": categoria,
        "tipo": str(tipo or ""),
        "usuario": str(usuario or "").strip().lower(),
        "alvo": str(alvo or "").strip(),
        "modo": _modo_execucao(),
        "origem": _origem_execucao(),
        "detalhe": str(detalhe or "").strip(),
    }
    if extra:
        evento["extra"] = extra
    linha = json.dumps(evento, ensure_ascii=False) + "\n"
    gravou_rede = False
    try:
        pasta_sis = pasta_sistema()
        if os.path.isdir(pasta_sis):
            arq_rede = os.path.join(pasta_sis, NOME_AUDITORIA)
            with open(arq_rede, "a", encoding="utf-8") as f:
                f.write(linha)
            gravou_rede = True
    except OSError:
        pass
    try:
        arq_loc = caminho_auditoria_local()
        os.makedirs(os.path.dirname(arq_loc), exist_ok=True)
        with open(arq_loc, "a", encoding="utf-8") as f:
            f.write(linha)
    except OSError as exc:
        if not gravou_rede:
            log.warning("Auditoria de acesso não gravada (%s): %s", tipo, exc)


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
    for ch_b in ("exigir_letra", "exigir_numero", "exigir_especial", "bloquear_nome_usuario"):
        if ch_b in cfg:
            saida[ch_b] = bool(cfg[ch_b])
    if "secoes_livre" in cfg and isinstance(cfg["secoes_livre"], list):
        livres = [str(s).upper() for s in cfg["secoes_livre"] if str(s).upper() in SECOES_TODAS]
        if livres:
            saida["secoes_livre"] = livres
    return saida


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


def _confere(registro, senha) -> bool:
    try:
        esperado = registro["hash"]
        calculado = _hash(str(senha), registro["sal"], int(registro.get("iteracoes") or ITERACOES))
    except (KeyError, ValueError, TypeError):
        return False
    return hmac.compare_digest(calculado, esperado)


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
    }


def sessao_usuario(chave):
    """Sessão de um usuário já autenticado (relançamento do programa).
    Senha pendente de troca ou usuário inativo -> sem seções."""
    chave = str(chave or "").strip().lower()
    dados, _g = _carregar()
    reg = ((dados or {}).get("usuarios") or {}).get(chave)
    if not reg or not reg.get("ativo", True):
        return None
    return _sessao_de(chave, reg, liberar=not reg.get("trocar_senha"))


def sessao_livre():
    pol = obter_politicas()
    return {"usuario": "", "nome": "Acesso livre", "perfil": "", "secoes": list(pol.get("secoes_livre") or SECOES_LIVRE), "permissoes": {}}


def entrar(usuario, senha):
    """Login. Devolve dict:
      {"ok": True, "sessao": {...}}                          -> entra
      {"ok": False, "trocar_senha": True, "usuario", "nome"} -> senha certa, mas provisória
      {"ok": False, "mensagem": "..."}                       -> recusado
    """
    chave = str(usuario or "").strip().lower()
    dados, gravavel = _carregar()
    if dados is None:
        _hash(str(senha or "x"), "00" * 16)
        registrar_evento("login_erro_rede", usuario=chave, detalhe="Cadastro de usuários inacessível")
        return {"ok": False, "mensagem": "Cadastro de usuários inacessível (pasta da rede fora do ar). "
                                         "Use o ACESSO LIVRE ou tente de novo dentro da rede."}
    pol = obter_politicas(dados)
    max_tent = int(pol.get("max_tentativas") or MAX_TENTATIVAS)
    min_bloq = int(pol.get("minutos_bloqueio") or MINUTOS_BLOQUEIO)

    reg = (dados.get("usuarios") or {}).get(chave)
    if not reg or not senha or not reg.get("ativo", True):
        _hash(str(senha or "x"), "00" * 16)   # mesmo custo: não revela quem existe
        mot = "conta inativa" if (reg and not reg.get("ativo", True)) else "usuário inexistente ou senha vazia"
        registrar_evento("login_recusado", usuario=chave, detalhe=f"Tentativa recusada ({mot})")
        return {"ok": False, "mensagem": "Usuário ou senha incorretos."}
    bloqueio = _de_iso(reg.get("bloqueado_ate"))
    if bloqueio and bloqueio > _agora():
        minutos = max(1, int((bloqueio - _agora()).total_seconds() // 60) + 1)
        registrar_evento("login_bloqueado", usuario=chave, detalhe=f"Conta bloqueada ({minutos} min restantes)")
        return {"ok": False, "mensagem": f"Acesso bloqueado por excesso de tentativas. Tente de novo em {minutos} min "
                                         "ou peça ao administrador para desbloquear."}
    if not _confere(reg, senha):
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
                    registrar_evento("conta_bloqueada", usuario=chave, detalhe=f"Bloqueado por {min_bloq} min após {max_tent} tentativas falhas")
                    return {"ok": False, "mensagem": f"Senha incorreta {max_tent} vezes seguidas: acesso "
                                                     f"bloqueado por {min_bloq} minutos."}
            except (OSError, TimeoutError, ValueError) as exc:
                log.warning("Tentativa de senha errada não registrada (bloqueio por tentativas): %s", exc)
        registrar_evento("login_senha_incorreta", usuario=chave, detalhe="Senha incorreta")
        return {"ok": False, "mensagem": "Usuário ou senha incorretos."}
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
    if gravavel:
        try:
            def registra_login(us):
                us[chave]["tentativas_falhas"] = 0
                us[chave].pop("bloqueado_ate", None)
                us[chave]["ultimo_login"] = _iso(_agora())
                us[chave]["total_logins"] = int(us[chave].get("total_logins") or 0) + 1
            _alterar(registra_login, fazer_backup=False)
        except (OSError, TimeoutError, ValueError) as exc:
            log.warning("Registro de último login não gravado: %s", exc)
    sess = _sessao_de(chave, reg)
    registrar_evento("login_ok", usuario=chave, detalhe=f"Login realizado ({sess['nome']} · perfil {sess['perfil']})")
    return {"ok": True, "sessao": sess}


def autenticar(usuario, senha):
    """Compatibilidade: sessão ou None (senha provisória conta como None)."""
    r = entrar(usuario, senha)
    return r.get("sessao") if r.get("ok") else None


def trocar_senha(usuario, atual, nova, confirmacao):
    """Troca obrigatória (senha provisória) ou voluntária. Confere a senha
    atual de novo no servidor. Devolve {"ok", "mensagem", "sessao"?}."""
    chave = str(usuario or "").strip().lower()
    if str(nova or "") != str(confirmacao or ""):
        return {"ok": False, "mensagem": "A confirmação não é igual à senha nova."}
    dados, gravavel = _carregar()
    reg = ((dados or {}).get("usuarios") or {}).get(chave)
    if not reg or not reg.get("ativo", True) or not _confere(reg, atual):
        _hash(str(atual or "x"), "00" * 16)
        registrar_evento("troca_senha_falha", usuario=chave, detalhe="Senha atual incorreta na tentativa de troca")
        return {"ok": False, "mensagem": "Usuário ou senha atual incorretos."}
    if not gravavel:
        return {"ok": False, "mensagem": "Troca de senha indisponível fora da rede (pasta X:)."}
    if reg.get("trocar_senha"):
        expira = _de_iso(reg.get("provisoria_expira_em"))
        if expira and expira < _agora():
            return {"ok": False, "mensagem": "Sua senha provisória expirou. Peça ao administrador uma nova."}
    pol = obter_politicas(dados)
    erros = problemas_senha(nova, chave, atual, politicas=pol)
    if erros:
        return {"ok": False, "mensagem": "A senha nova precisa " + "; ".join(erros) + "."}

    def aplicar(us):
        r = us[chave]
        r.update(_novo_hash(nova))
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


# ------------------------------------------------- administração (Diego) ----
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
):
    chave = _validar_login(usuario)
    if perfil not in PERFIS:
        raise ValueError("perfil inválido")
    if not senha_provisoria or len(str(senha_provisoria)) < 6:
        raise ValueError("senha inicial muito curta (mínimo 6 caracteres)")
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
    if not senha_provisoria or len(str(senha_provisoria)) < 6:
        raise ValueError("senha muito curta (mínimo 6 caracteres)")

    def aplicar(dados):
        us = dados.setdefault("usuarios", {})
        if chave not in us:
            raise ValueError("usuário não encontrado")
        pol = obter_politicas(dados)
        dias = int(dias_validade) if dias_validade is not None else int(pol.get("dias_provisoria") or DIAS_PROVISORIA)
        dias = max(1, min(90, dias))
        r = us[chave]
        r.update(_novo_hash(senha_provisoria))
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
):
    chave = str(usuario or "").strip().lower()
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

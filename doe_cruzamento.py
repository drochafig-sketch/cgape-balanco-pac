"""Cruzamento do DOE com as bases do CGAPE — pedido do usuário em 29/12/2026.

Liga os atos de "Licitações e contratos" do Diário Oficial (doe_dados.json)
às ações das bases que o usuário pode ver: planilha PAC, Monitoramento
("Ações do Cronograma.xlsx", vinda do INFORMS) e Controle de Prazos.

Regras (decididas com o usuário: ligações seguras + prováveis, marcadas):

  - CONFIRMADO: o mesmo número de processo SEI no ato e na ação (coluna
    "Processo SEI" ou qualquer texto da ação, como Observações).
  - PROVÁVEL, por contrato: o mesmo número de contrato (ex.: 015/2019, ou
    151-CT222-2026 no formato da SEINFRA) E o
    órgão compatível (sigla do executor/secretaria da ação no ato) E a
    empresa da ação citada no ato (ação sem empresa: o município). O mesmo
    número se repete entre unidades de um órgão. Num contrato com várias
    obras, se o ato cita o município de alguma, fica só com essas.
  - PROVÁVEL, por empresa: a mesma empresa contratada (nome igual, sem
    acento/pontuação; num consórcio, cada empresa) E o órgão compatível E
    o município da ação citado no ato; se os dois lados têm número de
    contrato, eles precisam ser iguais.

Uma ação de base é um dicionário (ver `acao`): base, id, titulo, municipio,
executor, secretaria, empresa, contratos, seis e textos. As funções que
montam essas ações a partir de cada base ficam no fim do arquivo.
"""
from __future__ import annotations

import re
import unicodedata

SEI = re.compile(r"\d{3}\.\d{3,5}\.?\d{4}\.\d{7}-\d{2}")
CONTRATO_DOE = re.compile(
    r"(?i)\bCONTRATO\b[^0-9]{0,40}?(?:N[º°o.]*\s*)?(\d{1,4})\s*/\s*(\d{2,4})\b")
CONTRATO_BASE = re.compile(r"(\d{1,4})\s*/\s*(\d{2,4})")
# formato da SEINFRA (29/12/2026): "151-CT222-2026/SEINFRA" no DOE e
# "151-CT222-2026*" na base, também com "/", travessão ou espaços
CONTRATO_CT = re.compile(r"(?<!\d)(\d{1,4})\s*[-–]\s*CT\s*(\d{1,4})\s*[-/–]\s*(\d{4}|\d{2})(?!\d)", re.I)
SUFIXOS_EMPRESA = re.compile(r"\b(LTDA|EIRELI|S A|SA|ME|EPP|CIA|COMPANHIA|SOCIEDADE ANONIMA)\b")
SIGLA = re.compile(r"\(([A-Z][A-Z0-9/\-]{1,14})\)")
MIN_EMPRESA = 8     # nome da empresa (sem sufixos) com menos letras não liga
OBJETO_MAX = 600
CONFIRMADO, PROVAVEL = "Confirmado", "Provável"
# palavras que aparecem nos campos de executor/secretaria e não são sigla de órgão
SIGLAS_GENERICAS = {"CONV", "PREF", "GOV", "ESTADO", "FEDERAL", "GESTAO", "OUTROS", "NAO", "INFORMADO",
                    "INFORMADA", "SEM", "INFO", "PPP", "RURAL", "CONVENIO", "MUNICIPAL", "PREFEITURA",
                    "SECRETARIA", "DAS", "DOS", "PARA", "BAHIA"}


def norm(s) -> str:
    """Maiúsculas, sem acento e sem pontuação, com espaços simples."""
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^A-Z0-9]+", " ", s.upper()).split())


def chave_sei(s) -> str:
    return re.sub(r"\D", "", str(s or ""))


def seis_em(texto) -> set:
    return {chave_sei(m) for m in SEI.findall(str(texto or ""))}


def _ano4(a: str) -> str:
    return a if len(a) == 4 else ("20" + a if len(a) == 2 else a)


def chave_contrato(numero: str, ano: str) -> str:
    return f"{int(numero)}/{_ano4(ano)}"


def _contratos_ct(texto):
    """(chaves no formato da SEINFRA, texto sem esses trechos) — o número do
    meio ("CT157/2025") não pode virar um contrato à parte."""
    chaves = {f"{int(n)}-CT{int(ct)}/{_ano4(a)}" for n, ct, a in CONTRATO_CT.findall(texto)}
    return chaves, CONTRATO_CT.sub(" ", texto)


def contratos_base(texto) -> set:
    chaves, resto = _contratos_ct(str(texto or ""))
    return chaves | {chave_contrato(n, a) for n, a in CONTRATO_BASE.findall(resto)}


def contratos_doe(texto) -> set:
    chaves, resto = _contratos_ct(str(texto or ""))
    return chaves | {chave_contrato(n, a) for n, a in CONTRATO_DOE.findall(resto)}


def chave_empresa(nome) -> str:
    k = " ".join(SUFIXOS_EMPRESA.sub(" ", norm(nome)).split())
    return k if len(k.replace(" ", "")) >= MIN_EMPRESA else ""


def chaves_empresa(nome) -> set:
    """O nome inteiro e, num consórcio, cada empresa ("A Ltda / B Ltda")."""
    inteiro = chave_empresa(nome)
    partes = re.split(r"[/;()]|\s+-\s+", str(nome or ""))
    # cada parte precisa ter 2 palavras ou mais: "Construções" sozinha não é empresa
    return {k for k in map(chave_empresa, partes) if len(k.split()) >= 2 and not k.startswith("CONSORCIO")} | (
        {inteiro} - {""})


def siglas(*textos) -> set:
    """Siglas de órgão de um texto como "CONV/PREF/SESAB" ou "SEINFRA"."""
    out = set()
    for t in textos:
        for p in norm(t).split():
            if 3 <= len(p) <= 10 and p not in SIGLAS_GENERICAS and not p.isdigit():
                out.add(p)
    return out


def acao(base, id_, titulo, municipio="", executor="", secretaria="", empresa="",
         contratos=(), seis=(), textos=(), orgaos_extras=()) -> dict:
    texto = " ".join(str(t) for t in textos if t)
    return {
        "base": base, "id": str(id_), "titulo": str(titulo or "").strip(),
        "municipio": str(municipio or "").strip(), "executor": str(executor or "").strip(),
        "secretaria": str(secretaria or "").strip(), "empresa": str(empresa or "").strip(),
        "_contratos": set(contratos), "_seis": {chave_sei(s) for s in seis if chave_sei(s)} | seis_em(texto),
        "_empresas": chaves_empresa(empresa), "_siglas": siglas(executor, secretaria, *orgaos_extras),
        "_mun": norm(municipio) if len(norm(municipio)) >= 4 else "",
    }


def _orgao_compativel(a, siglas_ato, texto_ato_norm) -> bool:
    for s in a["_siglas"]:
        if s in siglas_ato or re.search(r"\b" + re.escape(s) + r"\b", texto_ato_norm):
            return True
    return False


def _cita(chaves, texto_norm) -> bool:
    return any(re.search(r"\b" + re.escape(k) + r"\b", texto_norm) for k in chaves if k)


def cruzar(diarios, acoes) -> list[dict]:
    """Ligações entre os atos de licitações/contratos dos `diarios` (formato
    do doe_dados.json) e as `acoes`. Uma linha por (ato, ação)."""
    por_sei, por_ct, por_emp = {}, {}, {}
    for a in acoes:
        for k in a["_seis"]:
            por_sei.setdefault(k, []).append(a)
        for k in a["_contratos"]:
            por_ct.setdefault(k, []).append(a)
        for k in a["_empresas"]:
            por_emp.setdefault(k, []).append(a)
    out = []
    for d in diarios:
        for ato in d.get("licitacoes", []):
            texto = " ".join(str(ato.get(c) or "") for c in ("tipo", "sei", "objeto", "empresa"))
            tn = norm(texto)
            sig = {norm(s) for s in SIGLA.findall(str(ato.get("secretaria") or ""))}
            ligadas = {}   # chave da ação -> (nível, motivo)

            def liga(a, nivel, motivo):
                k = (a["base"], a["id"])
                if k not in ligadas or (ligadas[k][0] == PROVAVEL and nivel == CONFIRMADO):
                    ligadas[k] = (nivel, motivo, a)

            for k in seis_em(texto):
                for a in por_sei.get(k, []):
                    liga(a, CONFIRMADO, "Processo SEI " + _sei_fmt(k))
            cts = contratos_doe(texto)
            for k in cts:
                # o mesmo número se repete entre unidades do mesmo órgão: a
                # empresa ou o município da ação também têm de aparecer
                cand = []
                for a in por_ct.get(k, []):
                    if not _orgao_compativel(a, sig, tn):
                        continue
                    # com empresa cadastrada na ação, ela tem de estar no ato
                    # ("Salvador" sozinho aparece em quase toda assinatura)
                    no_mun = bool(a["_mun"]) and _cita({a["_mun"]}, tn)
                    if _cita(a["_empresas"], tn) if a["_empresas"] else no_mun:
                        cand.append((a, no_mun))
                # um contrato com várias obras: se o ato cita o município de
                # alguma, fica só com essas
                if any(m for _, m in cand):
                    cand = [(a, m) for a, m in cand if m]
                for a, m in cand:
                    liga(a, PROVAVEL, f"Contrato nº {k}, órgão e " + ("empresa" if a["_empresas"] else "município"))
            ke = chaves_empresa(ato.get("empresa")) if ato.get("empresa") not in (None, "", "—") else set()
            vistas = set()
            for a in (a for k in ke for a in por_emp.get(k, [])):
                if id(a) in vistas:
                    continue
                vistas.add(id(a))
                # a mesma empresa tem vários contratos no mesmo órgão: só liga
                # se o ato cita o município da ação e o contrato não diverge
                if not _orgao_compativel(a, sig, tn):
                    continue
                if a["_contratos"] and cts and not (a["_contratos"] & cts):
                    continue
                if a["_mun"] and not _cita({a["_mun"]}, tn):
                    continue
                liga(a, PROVAVEL, "Empresa, órgão e município" if a["_mun"] else "Empresa e órgão")
            for nivel, motivo, a in ligadas.values():
                obj = str(ato.get("objeto") or "")
                out.append({
                    "data": d.get("data"), "suplemento": bool(d.get("suplemento")),
                    "secretaria": ato.get("secretaria") or "", "tipo": ato.get("tipo") or "",
                    "sei": ato.get("sei") or "", "empresa": ato.get("empresa") or "",
                    "valor": ato.get("valor") or "", "objeto": obj if len(obj) <= OBJETO_MAX else obj[:OBJETO_MAX] + "…",
                    "nivel": nivel, "motivo": motivo, "base": a["base"], "acao_id": a["id"],
                    "acao": a["titulo"], "municipio": a["municipio"], "executor": a["executor"] or a["secretaria"],
                    "empresa_base": a["empresa"],
                })
    out.sort(key=lambda r: (r["data"] or "", r["nivel"] == CONFIRMADO), reverse=True)
    return out


def _sei_fmt(k: str) -> str:
    """Devolve o SEI só com dígitos no formato 000.0000.0000.0000000-00 (o
    meio tem 3 a 5 dígitos)."""
    if len(k) < 17:
        return k
    return f"{k[:3]}.{k[3:-13]}.{k[-13:-9]}.{k[-9:-2]}-{k[-2:]}"


# ---------------------------------------------------------------- bases

def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)   # ITEM 254.0 do pandas -> "254"
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def ler_de_para(caminho) -> dict:
    """DE-PARA SECRETARIA EXECUTOR.xlsx: (executor, eixo) -> secretaria. Aqui
    só ajuda a reconhecer o órgão no ato (CONDER aparece no DOE como SEDUR,
    CERB como SIHS...); não muda a Secretaria mostrada no Monitoramento."""
    import pandas as pd
    try:
        df = pd.read_excel(caminho, dtype=str)
    except (OSError, ValueError):
        return {}
    return {(norm(r.get("EXECUTOR")), norm(r.get("EIXO"))): _txt(r.get("SECRETARIA"))
            for r in df.to_dict("records") if _txt(r.get("SECRETARIA"))}


def acoes_monitoramento(caminho, de_para=None) -> list[dict]:
    """Ações do Cronograma.xlsx (aba Dados)."""
    import pandas as pd
    df = pd.read_excel(caminho, sheet_name="Dados", dtype=str)
    col = lambda nome: df[nome] if nome in df.columns else pd.Series([""] * len(df), index=df.index)
    out = []
    for i in df.index:
        g = lambda nome: _txt(col(nome)[i])
        extra = (de_para or {}).get((norm(g("Executor")), norm(g("Eixo"))), "")
        out.append(acao("Monitoramento", g("Código") or i, g("Ação"), g("Município"), g("Executor"),
                        g("Secretaria"), g("Contratada"), contratos_base(g("Número do Contrato")),
                        [g("Processo SEI")], [g("Processo SEI"), g("Observações")], [extra]))
    return out


def acoes_pac(df, colunas) -> list[dict]:
    """Planilha PAC já carregada pelo programa. `colunas`: dict com as chaves
    id, titulo, municipio, executor, secretaria, empresa (nomes de coluna)
    e textos (lista de colunas onde procurar SEI)."""
    out = []
    pega = lambda linha, c: _txt(linha.get(c)) if c else ""
    for i, linha in df.iterrows():
        textos = [pega(linha, c) for c in colunas.get("textos", [])]
        out.append(acao("PAC", pega(linha, colunas.get("id")) or i, pega(linha, colunas.get("titulo")),
                        pega(linha, colunas.get("municipio")), pega(linha, colunas.get("executor")),
                        pega(linha, colunas.get("secretaria")), pega(linha, colunas.get("empresa")),
                        (), (), textos))
    return out


def acoes_prazos(itens) -> list[dict]:
    """Itens do cadastro do Controle de Prazos (SEI citado nos textos)."""
    out = []
    for r in itens:
        titulo = _txt(r.get("descricao"))
        if _txt(r.get("projeto")):
            titulo = _txt(r.get("projeto")) + " — " + titulo
        out.append(acao("Controle de Prazos", r.get("id", ""), titulo, "", _txt(r.get("responsavel")),
                        _txt(r.get("ministerio")), "", (), (),
                        [r.get("descricao"), r.get("observacoes"), r.get("fonte"), r.get("projeto")]))
    return out

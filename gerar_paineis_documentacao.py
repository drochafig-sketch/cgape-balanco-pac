# -*- coding: utf-8 -*-
"""Geração e atualização automática dos painéis HTML de documentação CGAPE:
  1. INFOGRAFICO_ARQUITETURA_CGAPE.html (visão simples e objetiva c/ fluxograma;
     NUNCA expõe informações sensíveis do módulo prisional/SEAP);
  2. ANALISE_COMPARATIVA_PAC_X_MONITORAMENTO.html (cruzamento dinâmico integral
     entre a planilha Panorama PAC e a base Ações do Cronograma / INFORMS).

Recalcula todos os números dinamicamente a partir das planilhas reais sempre
que houver alteração nas bases (.xlsx) ou nos módulos (.py), sem regravar à toa
quando nada mudou (assinatura em %LOCALAPPDATA%\\CGAPE\\paineis_doc.assinatura).
"""
from __future__ import annotations

import collections
import datetime as dt
import json
import math
import os
import re
import sys
import tempfile
import unicodedata

import numpy as np
import pandas as pd

import identidade_visual as iv
import registro
import relogio

ARQ_INFOGRAFICO = "INFOGRAFICO_ARQUITETURA_CGAPE.html"
ARQ_COMPARATIVO = "ANALISE_COMPARATIVA_PAC_X_MONITORAMENTO.html"
ARQ_PAC = "PANORAMA - PAC ORIGINAL - PAC SELEÇÕES - 2026.xlsx"
ARQ_MON = "Ações do Cronograma.xlsx"

APELIDOS_MUN = {
    "SANTA TEREZINHA": "SANTA TERESINHA",
    "MUQUEM DO SAO FRANCISCO": "MUQUEM DE SAO FRANCISCO",
    "CAMACA": "CAMACAN",
    "LTIUBA": "ITIUBA",
}

STOP = {
    "DE", "DA", "DO", "DAS", "DOS", "EM", "NO", "NA", "NOS", "NAS", "PARA", "COM", "POR", "AO", "AOS", "AS", "OS", "UM", "UMA", "E", "OU", "A", "O",
    "CONSTRUCAO", "IMPLANTACAO", "EXECUCAO", "AMPLIACAO", "REFORMA", "ADEQUACAO", "ELABORACAO", "PROJETO", "PROJETOS", "BASICO", "EXECUTIVO",
    "OBRA", "OBRAS", "SERVICOS", "MUNICIPIO", "ESTADO", "BAHIA", "BA", "BR", "BAIRRO", "CONTENCAO", "ENCOSTA", "ENCOSTAS",
    "UNIDADE", "UNIDADES", "SISTEMA", "SIST", "SIMPLI", "SIMPLIFICADO", "ABASTECIMENTO", "ABAST", "AGUA", "ESGOTAMENTO", "SANITARIO",
    "PAC", "SELECOES", "NOVO", "PREVENCAO", "DESASTRES", "NATURAIS", "EMERGENCIAL", "GOVERNO", "ESTADUAL", "FEDERAL",
    "RUA", "RUAS", "TRAVESSA", "TV", "AV", "AVENIDA", "LADEIRA", "PRACA", "ALTO", "BAIXA", "VILA", "PARQUE", "JARDIM", "CENTRO",
    "PDE", "COMPLEMENTAR", "LOTE", "GRUPO", "ETAPA", "TRECHO", "FASE", "KM", "EXTENSAO", "ENTRONC", "ACESSO", "RODOVIA", "DUPLICACAO", "RESTAURACAO",
    "LOCALIDADE", "LOCALIDADES", "POVOADO", "DISTRITO", "SEDE", "MUNICIPAL", "INTEGRADO", "CONVENCIONAL", "SIAA", "SSAA", "SAA", "SES",
    "URBANA", "URBANO", "RURAL", "INTEGRADA", "HUMANIZADA", "TERRITORIO", "HABITACIONAL", "HABITACIONAIS", "RESIDENCIAL", "CONJUNTO",
    "SAO", "SANTA", "SANTO", "NOSSA", "SENHORA", "BOM", "BOA", "VISTA", "NOVA",
}

RE_UUID = re.compile(r"([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})", re.I)
RE_SEI = re.compile(r"\d{3}\.\d{4}\.\d{4}\.\d{7}-\d{2}")
RE_POLO = re.compile(r"polo\.[a-z.]+\.gov\.br/#/contrato/(\d+)", re.I)
RE_PDE = re.compile(r"\bPDE\s*[-–:]?\s*0*(\d+(?:\.\d+)?)\b", re.I)
RE_FIOL_LOT = re.compile(r"\b0?([567]F[A-D]?)\b", re.I)


def _pasta_padrao() -> str:
    if os.path.isdir(os.environ.get("CGAPE_PASTA") or ""):
        return os.environ["CGAPE_PASTA"]
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _caminho_assinatura() -> str:
    pasta = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "CGAPE")
    return os.path.join(pasta, "paineis_doc.assinatura")


def _calcular_assinatura(pasta_base: str) -> str:
    alvos = [
        ARQ_PAC, ARQ_MON, "gerar_paineis_documentacao.py", "identidade_visual.py",
        "CGAPE - BALANÇO PAC.py", "resumo_acoes.py", "controle_prazos.py",
        "doe_monitor.py", "painel_admin.py", "acesso.py",
    ]
    partes = []
    for nome in alvos:
        cam = os.path.join(pasta_base, nome)
        if os.path.isfile(cam):
            try:
                st = os.stat(cam)
                partes.append(f"{nome}:{int(st.st_mtime)}:{st.st_size}")
            except OSError:
                partes.append(f"{nome}:erro")
    return "|".join(partes)


def _gravar_atomico(caminho: str, texto: str) -> None:
    pasta = os.path.dirname(os.path.abspath(caminho))
    fd, tmp = tempfile.mkstemp(prefix=".doc_", suffix=".html", dir=pasta)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(texto)
        os.replace(tmp, caminho)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def _sval(v) -> str:
    if v is None or (isinstance(v, float) and math.isnan(v)) or pd.isna(v):
        return ""
    s = str(v).strip()
    return "" if s.upper() == "NAN" else s


def _norm_acc(v) -> str:
    s = _sval(v)
    if not s:
        return ""
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().upper()


def _norm_mun(v) -> str:
    s = _norm_acc(v).replace("'", "").replace("’", "").replace("`", "")
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return APELIDOS_MUN.get(s, s)


def _parse_money(v) -> float:
    s = _sval(v)
    if not s:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = s.replace("R$", "").replace("\xa0", "").replace(" ", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0


def _tokens(s: str, mun_norm: str = "") -> set[str]:
    s = re.sub(r"[^A-Z0-9 ]", " ", _norm_acc(s))
    mw = set(mun_norm.split()) if mun_norm else set()
    return {w for w in s.split() if len(w) >= 3 and w not in STOP and w not in mw and not w.isdigit()}


def _pac_fam(obj) -> str:
    o = _norm_acc(obj)
    if "AEROPORTO" in o: return "AEROPORTO"
    if o in ("ADUTORA DA FE", "SIAA RURAL", "SIAA URBANO"): return "AGUA"
    if o == "BARRAGEM": return "BARRAGEM"
    if o == "CANAL DO SERTAO": return "CANAL"
    if o == "SES": return "ESGOTO"
    if o == "RESIDUOS SOLIDOS": return "RESIDUOS"
    if o in ("CER", "CENTRO DE PARTO", "HOSPITAL", "MATERNIDADE", "POLICLINICA"): return "SAUDE"
    if o == "CEU DA CULTURA": return "CEU"
    if o == "PATRIMONIO HISTORICO": return "PATRIMONIO"
    if o == "CONVIVE": return "CONVIVE"
    if o == "DRENAGEM URBANA": return "DRENAGEM"
    if o == "ENCOSTA": return "ENCOSTA"
    if o == "MCMV": return "MCMV"
    if o == "PERIFERIA VIVA": return "PERIFERIA"
    if o == "REGULARIZACAO FUNDIARIA": return "REG_FUND"
    if o == "UNIDADE ESCOLAR": return "EDUCACAO"
    if o in ("ESTRADA / RODOVIA", "IMPLANTACAO DE VIA"): return "RODOVIA"
    if o == "FERROVIA (FIOL)": return "FERROVIA"
    if o == "METRO": return "METRO"
    if o == "VEICULO SOBRE TRILHOS": return "VLT"
    if "ONIBUS" in o: return "FROTA"
    return o


def _mon_fams(obj, eixo, acao) -> set[str]:
    o, e, a = _norm_acc(obj), _norm_acc(eixo), _norm_acc(acao)
    fams = set()
    if "AEROPORTO" in o or "AEROPORTO" in a: fams.add("AEROPORTO")
    if any(k in o for k in ("ABASTECIMENTO DE AGUA", "ADUTORA", "SISTEMA SIMPLIFICADO", "POCO")): fams.add("AGUA")
    if "BARRAGEM" in o or "BARRAGEM" in a: fams.add("BARRAGEM")
    if "CANAL DO SERTAO" in o or "CANAL DO SERTAO" in a: fams.add("CANAL")
    if "ESGOTAMENTO" in o: fams.add("ESGOTO")
    if "RESIDUO" in o: fams.add("RESIDUOS")
    if e == "SAUDE": fams.add("SAUDE")
    if "CEU DA CULTURA" in o or "CEU DA CULTURA" in a: fams.add("CEU")
    if "PATRIMONIO" in o or (e == "TURISMO E CULTURA" and "CEU" not in o): fams.add("PATRIMONIO")
    if "CONVIVE" in o or "CONVIVE" in a: fams.add("CONVIVE")
    if "DRENAGEM" in o or "DRENAGEM" in a: fams.add("DRENAGEM")
    if "ENCOSTA" in o or "ENCOSTA" in a: fams.add("ENCOSTA")
    if o == "PREVENCAO A DESASTRES NATURAIS": fams |= {"DRENAGEM", "ENCOSTA", "PERIFERIA"}
    if "MINHA CASA" in o or "MCMV" in o or "HABITAC" in o or e == "HABITACAO": fams |= {"MCMV", "PERIFERIA", "REG_FUND"}
    if "URBANIZACAO INTEGRADA" in o or "PERIFERIA" in a: fams.add("PERIFERIA")
    if "REGULARIZACAO FUNDIARIA" in o: fams.add("REG_FUND")
    if e == "EDUCACAO" or "ESCOLA" in o: fams.add("EDUCACAO")
    if ("RODOVIA" in o or "VIARIA" in o or "PONTE" in o) and "AEROPORTO" not in a: fams.add("RODOVIA")
    if "FERROVI" in o or "FIOL" in a: fams.add("FERROVIA")
    if "METROVI" in o or "METRO" in a: fams.add("METRO")
    if "VLT" in o or "VLT" in a: fams.add("VLT")
    if "FROTA" in o or "ONIBUS" in a: fams.add("FROTA")
    return fams


def _carregar_e_conciliar(pasta_base: str) -> dict:
    cam_pac = os.path.join(pasta_base, ARQ_PAC)
    cam_mon = os.path.join(pasta_base, ARQ_MON)

    df_t = pd.read_excel(cam_pac, sheet_name=0, header=None, nrows=20)
    hdr = 4
    for i in range(len(df_t)):
        ru = df_t.iloc[i].astype(str).str.upper()
        if any(ru.str.contains(a, case=False).any() for a in ("EIXO", "OBJETO", "ITEM", "SECRETARIA")):
            hdr = i
            break
    df_pac = pd.read_excel(cam_pac, sheet_name=0, header=hdr)
    df_pac.columns = [_norm_acc(c) for c in df_pac.columns]
    df_pac = df_pac[df_pac["OBJETO"].notna() & (df_pac["OBJETO"].astype(str).str.strip() != "")].copy().reset_index(drop=True)

    df_mon = pd.read_excel(cam_mon, dtype=object)
    df_mon = df_mon[df_mon["Eixo"].notna() & df_mon["Status"].notna()].copy().reset_index(drop=True)

    # Municípios oficiais da Bahia p/ detectar erro de grafia automaticamente
    muns_oficiais = set()
    cam_geo = os.path.join(pasta_base, "municipios_bahia.geojson")
    if os.path.isfile(cam_geo):
        try:
            gj = json.load(open(cam_geo, encoding="utf-8"))
            for ft in gj.get("features", []):
                pr = ft.get("properties") or {}
                for k in ("NM_MUN", "NOME", "name", "municipio"):
                    if pr.get(k):
                        muns_oficiais.add(_norm_acc(pr[k]).replace("'", "").replace("’", ""))
        except Exception:
            pass

    pac_recs = []
    for i, r in enumerate(df_pac.to_dict("records")):
        all_s = " | ".join(_sval(v) for v in r.values() if _sval(v))
        txt = f"{_sval(r.get('DESCRICAO'))} {_sval(r.get('DET. DO PROJETO - PAC'))}"
        mun = _norm_mun(r.get("MUNICIPIO"))
        m_u = RE_UUID.search(_sval(r.get("LINK_MONITORA")))
        m_p = RE_POLO.search(_sval(r.get("LINK_POLO")))
        m_pde = RE_PDE.search(txt)
        m_fl = RE_FIOL_LOT.search(txt)
        loc = _sval(r.get("LINK_LOCALIZACAO")).split("?")[0].strip()
        if not loc.startswith("http"): loc = ""
        pac_recs.append({
            "idx": i,
            "item": int(float(r["ITEM"])) if pd.notna(r["ITEM"]) else i + 1,
            "pac_tipo": _sval(r.get("PAC")),
            "gestao": "FEDERAL" if "FEDERAL" in _norm_acc(r.get("SECRETARIA/ ORGAO")) else "ESTADUAL",
            "sec": _sval(r.get("SECRETARIA/ ORGAO")),
            "exec": re.sub(r"^\d+\s*-\s*GOV\.\s*(ESTADO|FEDERAL)\s*-\s*", "", _norm_acc(r.get("ORGAO EXECUTOR"))).strip(),
            "mun_raw": _sval(r.get("MUNICIPIO")),
            "mun": mun,
            "fase": _sval(r.get("FASE")),
            "status": _sval(r.get("STATUS")),
            "obj": _sval(r.get("OBJETO")),
            "fam": _pac_fam(r.get("OBJETO")),
            "desc": _sval(r.get("DESCRICAO")),
            "inv": _parse_money(r.get("INVESTIMENTO TOTAL")),
            "vc": _parse_money(r.get("VALOR CONTRATADO")),
            "uuid": m_u.group(1).lower() if m_u else "",
            "polo": m_p.group(1) if m_p else "",
            "loc": loc,
            "seis": set(RE_SEI.findall(all_s)),
            "pde": m_pde.group(1) if m_pde else "",
            "fiol_lot": m_fl.group(1).upper() if m_fl else "",
            "toks": _tokens(txt, mun),
            "emp": _tokens(r.get("EMPRESA CONTRATADA")),
        })

    mon_recs = []
    for j, r in enumerate(df_mon.to_dict("records")):
        all_s = " | ".join(_sval(v) for v in r.values() if _sval(v))
        txt = f"{_sval(r.get('Ação'))} {_sval(r.get('Detalhamento Escopo'))} {_sval(r.get('Endereço'))}"
        mun_raw = _sval(r.get("Município"))
        mun = _norm_mun(mun_raw)
        mun_sem_apelido = _norm_acc(mun_raw).replace("'", "").replace("’", "")
        m_u = RE_UUID.search(_sval(r.get("Link Monitora Bahia")))
        m_p = RE_POLO.search(_sval(r.get("Link POLO")))
        m_pde = RE_PDE.search(txt)
        m_fl = RE_FIOL_LOT.search(txt)
        loc = _sval(r.get("Link de Localização")).split("?")[0].strip()
        if not loc.startswith("http"): loc = ""
        prog = _sval(r.get("Programa de Transferência de Recursos"))
        inv = _parse_money(r.get("Valor de Investimento"))
        orc = _parse_money(r.get("Valor do Orçamento"))
        val_painel = orc if (inv == 0 and orc > 0) else inv
        # Detecta lotes FIOL ativos sem tag PAC caso existam no PAC
        eh_fiol_pac_sem_tag = (not prog and bool(m_fl) and "14 -" not in _sval(r.get("Status")) and m_fl.group(1).upper() in {p["fiol_lot"] for p in pac_recs if p["fiol_lot"]})
        erro_mun = bool(muns_oficiais and mun_sem_apelido and mun_sem_apelido not in muns_oficiais and "/" not in mun_sem_apelido and "DIVERSOS" not in mun_sem_apelido and "ESTADO" not in mun_sem_apelido)
        mon_recs.append({
            "idx": j,
            "cod": _sval(r.get("Código")),
            "resp": _sval(r.get("Responsável Informação")),
            "exec": _norm_acc(r.get("Executor")),
            "mun_raw": mun_raw,
            "mun": mun,
            "eixo": _sval(r.get("Eixo")),
            "obj": _sval(r.get("Objeto")),
            "fams": _mon_fams(r.get("Objeto"), r.get("Eixo"), r.get("Ação")),
            "status": _sval(r.get("Status")),
            "prog": prog,
            "prog_pac": ("PAC" in prog.upper()) or eh_fiol_pac_sem_tag,
            "sem_tag_pac": eh_fiol_pac_sem_tag,
            "erro_mun": erro_mun,
            "acao": _sval(r.get("Ação")),
            "det": _sval(r.get("Detalhamento Escopo")),
            "inv": inv,
            "orc": orc,
            "val_painel": val_painel,
            "uuid": m_u.group(1).lower() if m_u else "",
            "polo": m_p.group(1) if m_p else "",
            "loc": loc,
            "seis": set(RE_SEI.findall(all_s)),
            "pde": m_pde.group(1) if m_pde else "",
            "fiol_lot": m_fl.group(1).upper() if m_fl else "",
            "toks": _tokens(txt, mun),
            "emp": _tokens(r.get("Contratada")),
        })

    mon_pac_univ = [m for m in mon_recs if m["prog_pac"]]

    def mun_match(m1, m2):
        if not m1 or not m2: return "UNKNOWN"
        if m1 == m2: return "EXACT"
        if m1 in m2 or m2 in m1: return "PARTIAL"
        if any(k in m1 for k in ("DIVERSOS", "ESTADO", "BAHIA", "RMS", "VARIOS", "REGIAO")) or any(k in m2 for k in ("DIVERSOS", "ESTADO", "BAHIA", "RMS", "VARIOS", "REGIAO")):
            return "REGIONAL"
        return "NO"

    def score(p, m):
        if p["uuid"] and p["uuid"] == m["uuid"]:
            return 200.0, "UUID Monitora Bahia"
        if p["fam"] not in m["fams"]:
            return 0.0, ""
        if p["fam"] == "FERROVIA" and p["fiol_lot"] and m["fiol_lot"]:
            return (190.0, f"Lote FIOL ({p['fiol_lot']})") if p["fiol_lot"] == m["fiol_lot"] else (0.0, "")
        ct = p["toks"] & m["toks"]
        mm = mun_match(p["mun"], m["mun"])
        if mm == "NO":
            if ct and p["fam"] in ("BARRAGEM", "AGUA", "CANAL", "FERROVIA", "VLT", "METRO", "FROTA"):
                mm = "CROSS_REGIONAL"
            else:
                return 0.0, ""
        if p["fam"] == "ENCOSTA":
            if p["pde"] and m["pde"] and p["pde"] != m["pde"]:
                return 0.0, ""
            if not p["pde"] and not ct and not (p["loc"] and p["loc"] == m["loc"]):
                return 0.0, ""
        sc = 50.0 + (20.0 if mm == "EXACT" else 10.0)
        mot = []
        if p["pde"] and p["pde"] == m["pde"]: sc += 45.0; mot.append(f"PDE {p['pde']}")
        if p["loc"] and p["loc"] == m["loc"]: sc += 30.0; mot.append("Link Mapa")
        if p["polo"] and p["polo"] == m["polo"]: sc += 25.0; mot.append("Link POLO")
        if p["seis"] and m["seis"] and (p["seis"] & m["seis"]): sc += 35.0; mot.append("SEI")
        if p["fam"] in ("CEU", "CONVIVE", "REG_FUND", "CANAL", "FROTA", "METRO", "VLT", "FERROVIA"): sc += 18.0
        if ct:
            sc += 25.0 * (len(ct) / len(p["toks"] | m["toks"])) + 25.0 * (len(ct) / min(len(p["toks"]), len(m["toks"])))
            mot.append("Escopo/Local")
        if p["emp"] and m["emp"] and (p["emp"] & m["emp"]): sc += 15.0; mot.append("Empresa")
        p_vals = [v for v in (p["inv"], p["vc"]) if v > 0]
        m_vals = [v for v in (m["inv"], m["orc"]) if v > 0]
        rel = min((abs(pv - mv) / max(pv, mv) for pv in p_vals for mv in m_vals), default=999.0)
        if rel < 0.005: sc += 25.0; mot.append("Valor Exato")
        elif rel < 0.05: sc += 12.0
        if "F01" not in p["fase"] and "14 -" not in m["status"]: sc += 10.0
        if "14 -" in m["status"]: sc -= 18.0
        return sc, (", ".join(mot[:3]) if mot else "Município + Objeto")

    edges = []
    for p in pac_recs:
        for m in mon_pac_univ:
            sc, mot = score(p, m)
            if sc >= 70.0:
                edges.append((sc, p["idx"], m["idx"], mot))
    edges.sort(reverse=True, key=lambda x: x[0])

    mpac, mmon = {}, {}
    for sc, pi, mj, mot in edges:
        if pi not in mpac and mj not in mmon:
            mpac[pi] = (mj, sc, mot)
            mmon[mj] = (pi, sc, mot)

    # Etapas unificadas da mesma obra (ex.: Adutora da Fé 1ª e 2ª Etapas)
    for sc, pi, mj, mot in edges:
        if pi not in mpac and sc >= 115.0 and "F01" not in pac_recs[pi]["fase"]:
            mpac[pi] = (mj, sc, "Etapas unificadas no Monitoramento")

    # Detectar duplicatas ativas dentro do universo PAC do MON
    assinaturas_mon = collections.Counter(
        (_norm_acc(m["acao"])[:45], m["mun"], m["exec"])
        for m in mon_pac_univ if "14 -" not in m["status"]
    )

    pac_rows = []
    for p in pac_recs:
        if p["idx"] in mpac:
            mj, _sc, mot = mpac[p["idx"]]
            m = mon_recs[mj]
            defas = ("F01" in p["fase"]) and any(k in m["status"] for k in ("01 -", "02 -", "03 -", "04 -", "09 -", "10 -"))
            pac_rows.append({
                "item": p["item"], "pac": p["pac_tipo"], "gestao": p["gestao"], "sec": p["sec"], "exec": p["exec"],
                "mun": p["mun_raw"], "obj": p["obj"], "desc": p["desc"], "fase": p["fase"], "status": p["status"],
                "inv": round(p["inv"], 2), "situacao": "PRESENTE", "mon_cod": m["cod"], "mon_status": m["status"],
                "mon_prog": m["prog"] or "(em branco)", "motivo": mot, "defasagem_f01": defas,
            })
        else:
            mot_aus = "Rodovia Federal (DNIT)" if (p["gestao"] == "FEDERAL" and "F01" not in p["fase"]) else (
                "Federal em Captação/Estudo" if p["gestao"] == "FEDERAL" else "Estadual em F01 - Captação"
            )
            pac_rows.append({
                "item": p["item"], "pac": p["pac_tipo"], "gestao": p["gestao"], "sec": p["sec"], "exec": p["exec"],
                "mun": p["mun_raw"], "obj": p["obj"], "desc": p["desc"], "fase": p["fase"], "status": p["status"],
                "inv": round(p["inv"], 2), "situacao": "AUSENTE", "mon_cod": "—", "mon_status": "—",
                "mon_prog": "—", "motivo": mot_aus, "defasagem_f01": False,
            })

    mon_pac_rows = []
    for m in mon_pac_univ:
        chave_dup = (_norm_acc(m["acao"])[:45], m["mun"], m["exec"])
        eh_dup = (assinaturas_mon[chave_dup] > 1 and m["idx"] not in mmon)
        if m["idx"] in mmon:
            pi, _sc, _mot = mmon[m["idx"]]
            p = pac_recs[pi]
            cat = "Sem tag PAC no INFORMS" if m["sem_tag_pac"] else "Vinculada ao Panorama PAC"
            pac_ref = f"ITEM {p['item']} ({p['fase'][:3]})"
        else:
            if "14 -" in m["status"]:
                cat = "Obra Cancelada (só no MON)"
            elif eh_dup:
                cat = "Duplicata interna no MON"
            else:
                cat = "Contrato/Etapa desdobrada ou PAC I/II"
            pac_ref = "Sem linha 1:1 ativa"
        mon_pac_rows.append({
            "cod": m["cod"], "resp": m["resp"], "exec": m["exec"], "mun": m["mun_raw"], "eixo": m["eixo"],
            "obj": m["obj"], "acao": m["acao"], "det": m["det"][:140], "status": m["status"],
            "prog": m["prog"] or "(em branco)", "val": round(m["val_painel"], 2),
            "cat": cat, "pac_ref": pac_ref, "alerta_mun": m["erro_mun"],
        })

    # Conciliação dinâmica por família/setor
    definicoes_setores = [
        ("Saúde (SESAB) — Hospitais, Maternidades, Policlínicas, CER, CPN", {"SAUDE"}),
        ("Educação (SEC) — Unidades Escolares", {"EDUCACAO"}),
        ("Segurança / Social — Centro Comunitário CONVIVE", {"CONVIVE"}),
        ("Habitação — Minha Casa Minha Vida (MCMV)", {"MCMV"}),
        ("Regularização Fundiária", {"REG_FUND"}),
        ("Mobilidade — Renovação de Frota (Ônibus)", {"FROTA"}),
        ("Aeroportos", {"AEROPORTO"}),
        ("Barragens", {"BARRAGEM"}),
        ("Cultura — CEU da Cultura", {"CEU"}),
        ("Cultura — Patrimônio Histórico", {"PATRIMONIO"}),
        ("Mobilidade — Metrô e VLT (CTB)", {"METRO", "VLT"}),
        ("Infraestrutura — Ferrovia FIOL", {"FERROVIA"}),
        ("Desastres, Urbano e Resíduos (Encostas, Drenagem, Periferia Viva)", {"ENCOSTA", "DRENAGEM", "PERIFERIA", "RESIDUOS"}),
        ("Saneamento e Água (SES, SIAA Urbano/Rural, Adutora, Canal)", {"ESGOTO", "AGUA", "CANAL"}),
        ("Rodovias e Implantação de Vias", {"RODOVIA"}),
    ]
    setores_out = []
    for rotulo, fams_set in definicoes_setores:
        ps = [p for p in pac_recs if p["fam"] in fams_set]
        # Atribui cada registro MON PAC à família primária correspondente
        ms = [m for m in mon_pac_univ if (m["fams"] & fams_set) and not (fams_set == {"MCMV"} and "PERIFERIA" in m["fams"] and "MINHA CASA" not in _norm_acc(m["obj"])) and not (fams_set == {"REG_FUND"} and "REGULARIZACAO" not in _norm_acc(m["obj"]))]
        aus_f01 = sum(1 for p in ps if p["idx"] not in mpac and "F01" in p["fase"])
        aus_outros = sum(1 for p in ps if p["idx"] not in mpac and "F01" not in p["fase"])
        canc_mon = sum(1 for m in ms if "14 -" in m["status"])
        sem_tag = sum(1 for m in ms if m["sem_tag_pac"])
        if len(ps) == len(ms) and aus_f01 == 0 and aus_outros == 0 and canc_mon == 0:
            st = "ok"
            nota = f"100% conciliado ({len(ps)} = {len(ms)})"
        else:
            partes_n = []
            if aus_f01: partes_n.append(f"{aus_f01} em F01 - Captação no PAC ainda fora do MON")
            if aus_outros: partes_n.append(f"{aus_outros} fora de F01 ausentes no MON (DNIT)")
            if canc_mon: partes_n.append(f"{canc_mon} cancelada(s) mantida(s) no MON")
            if sem_tag: partes_n.append(f"{sem_tag} sem tag PAC no INFORMS")
            st = "warn" if (canc_mon or sem_tag or aus_outros) else "info"
            nota = "; ".join(partes_n) or "Diferença por desdobramento de etapas/contratos"
        setores_out.append({"setor": rotulo, "pac": len(ps), "mon": len(ms), "status": st, "nota": nota})

    # Resumo dinâmico por Fase x Gestão
    est_ativas = [p for p in pac_recs if p["gestao"] == "ESTADUAL" and "F01" not in p["fase"]]
    fed_ativas = [p for p in pac_recs if p["gestao"] == "FEDERAL" and "F01" not in p["fase"]]
    f01_todas = [p for p in pac_recs if "F01" in p["fase"]]

    resumo_fases = [
        {"g": "Gestão Estadual — F02 Licitação, F03 Execução e F04 Concluídas", "tot": len(est_ativas), "pres": sum(1 for p in est_ativas if p["idx"] in mpac), "cor": "#2E7D32"},
        {"g": "Gestão Federal — F02 Licitação, F03 Execução e F04 Concluídas", "tot": len(fed_ativas), "pres": sum(1 for p in fed_ativas if p["idx"] in mpac), "cor": "#0B5CAD"},
        {"g": "Fase F01 — Captação de Recurso / Selecionada (Estadual + Federal)", "tot": len(f01_todas), "pres": sum(1 for p in f01_todas if p["idx"] in mpac), "cor": "#E68A00"},
        {"g": "TOTAL GERAL — PANORAMA PAC", "tot": len(pac_recs), "pres": len(mpac), "cor": "#4FA3E0", "bold": True},
    ]

    resp_tot = collections.Counter(m["resp"] for m in mon_recs)
    resp_pac = collections.Counter(m["resp"] for m in mon_pac_univ)
    resp_val_tot = collections.defaultdict(float)
    resp_val_pac = collections.defaultdict(float)
    for m in mon_recs: resp_val_tot[m["resp"]] += m["val_painel"]
    for m in mon_pac_univ: resp_val_pac[m["resp"]] += m["val_painel"]
    by_resp = [
        {
            "resp": rn, "tot": resp_tot[rn], "pac": resp_pac[rn],
            "sem_pac": resp_tot[rn] - resp_pac[rn],
            "val_tot": round(resp_val_tot[rn], 2), "val_pac": round(resp_val_pac[rn], 2),
        }
        for rn in sorted(resp_tot.keys(), key=lambda k: -resp_pac[k])
    ]

    return {
        "gerado_em": relogio.agora_bahia().strftime("%d/%m/%Y às %H:%M"),
        "pac_total": len(pac_recs),
        "pac_selecoes": sum(1 for p in pac_recs if "SELE" in _norm_acc(p["pac_tipo"])),
        "pac_original": sum(1 for p in pac_recs if "ORIG" in _norm_acc(p["pac_tipo"])),
        "pac_presentes": len(mpac),
        "pac_ausentes": len(pac_recs) - len(mpac),
        "pac_inv_total": round(sum(p["inv"] for p in pac_recs), 2),
        "mon_total": len(mon_recs),
        "mon_val_total": round(sum(m["val_painel"] for m in mon_recs), 2),
        "mon_pac_count": len(mon_pac_univ),
        "mon_pac_vinculados": len(mmon),
        "mon_pac_extras": len(mon_pac_univ) - len(mmon),
        "mon_pac_val": round(sum(m["val_painel"] for m in mon_pac_univ), 2),
        "defasagem_f01": sum(1 for r in pac_rows if r["defasagem_f01"]),
        "sem_tag_count": sum(1 for r in mon_pac_rows if r["cat"] == "Sem tag PAC no INFORMS"),
        "canceladas_count": sum(1 for r in mon_pac_rows if "Cancelada" in r["cat"]),
        "erros_mun_count": sum(1 for r in mon_pac_rows if r["alerta_mun"]),
        "resumo_fases": resumo_fases,
        "setores": setores_out,
        "pac_rows": pac_rows,
        "mon_pac_rows": mon_pac_rows,
        "by_resp": by_resp,
    }


def montar_html_infografico(dados: dict, logo_gov: str, logo_pac: str) -> str:
    n_pac = f"{dados['pac_total']:,}".replace(",", ".")
    n_mon = f"{dados['mon_total']:,}".replace(",", ".")
    gerado = dados["gerado_em"]
    html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>CGAPE — Visão Geral do Sistema</title>
<style>
{iv.CSS_TOKENS}
* {{ box-sizing: border-box; }}
body {{ margin: 0; padding: 0; font-family: var(--ivp-fonte); background: #081325; color: #E8EEF7; transition: background .2s, color .2s; }}
body.claro {{ background: #F3F6FA; color: #162235; }}
header.topo {{ background: linear-gradient(135deg, #071224 0%, #0B1F3F 60%, #12315E 100%); border-bottom: 2px solid rgba(79,163,224,.28); padding: 16px 32px; box-shadow: 0 6px 24px rgba(0,0,0,.3); }}
.topo-wrap {{ max-width: 1440px; margin: 0 auto; display: flex; align-items: center; justify-content: space-between; gap: 18px; flex-wrap: wrap; }}
.topo-esq {{ display: flex; align-items: center; gap: 16px; }}
.topo-logos {{ display: flex; align-items: center; gap: 12px; }}
.topo-logos img {{ height: 40px; width: auto; object-fit: contain; }}
.topo-kicker {{ font-size: 11px; font-weight: 800; color: #67B8F7; letter-spacing: .9px; text-transform: uppercase; }}
.topo-titulo {{ font-size: 23px; font-weight: 800; color: #FFFFFF; margin: 2px 0; }}
.topo-sub {{ font-size: 12.5px; color: #B4C7E0; }}
.topo-acoes {{ display: flex; gap: 8px; }}
.btn-topo {{ background: rgba(255,255,255,.1); color: #FFF; border: 1px solid rgba(255,255,255,.22); border-radius: 8px; padding: 7px 13px; font-size: 12px; font-weight: 700; cursor: pointer; }}
.btn-topo:hover {{ background: rgba(79,163,224,.28); border-color: #67B8F7; }}
main.container {{ max-width: 1440px; margin: 0 auto; padding: 22px 28px 44px; }}
.barra-trilha {{ display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; background: #0F203B; border: 1px solid rgba(255,255,255,.1); border-radius: 12px; padding: 10px 16px; margin-bottom: 18px; }}
body.claro .barra-trilha {{ background: #FFFFFF; border-color: #D8E0EA; }}
.trilha-rot {{ font-size: 12px; font-weight: 800; text-transform: uppercase; letter-spacing: .5px; color: #8FB8E8; }}
body.claro .trilha-rot {{ color: #0B1F3F; }}
.trilha-botoes {{ display: flex; gap: 7px; flex-wrap: wrap; }}
.chip-trilha {{ border: 1.5px solid rgba(255,255,255,.16); background: rgba(255,255,255,.05); color: #D4E1F2; padding: 6px 13px; border-radius: 999px; font-size: 12px; font-weight: 800; cursor: pointer; transition: all .15s; }}
body.claro .chip-trilha {{ background: #F1F5F9; color: #334155; border-color: #CBD5E1; }}
.chip-trilha.ativo {{ background: var(--cor-chip, #0B5CAD); color: #FFF; border-color: transparent; }}
.fluxo-quadro {{ background: #0D1C34; border: 1px solid rgba(255,255,255,.12); border-radius: 16px; padding: 20px; margin-bottom: 22px; }}
body.claro .fluxo-quadro {{ background: #FFFFFF; border-color: #D5DEE8; box-shadow: 0 4px 16px rgba(11,31,63,.06); }}
.fluxo-grid {{ display: grid; grid-template-columns: 1fr 34px 1fr 34px 1fr 34px 1fr; align-items: stretch; }}
@media (max-width: 1120px) {{ .fluxo-grid {{ grid-template-columns: 1fr; gap: 10px; }} .fluxo-seta {{ transform: rotate(90deg); height: 28px; }} }}
.etapa-col {{ background: rgba(255,255,255,.03); border: 1px solid rgba(255,255,255,.09); border-radius: 13px; padding: 13px; display: flex; flex-direction: column; gap: 9px; }}
body.claro .etapa-col {{ background: #F8FAFC; border-color: #DCE4EE; }}
.etapa-cab {{ padding: 9px 12px; border-radius: 9px; color: #FFF; font-weight: 800; display: flex; align-items: center; justify-content: space-between; }}
.etapa-cab span {{ font-size: 10px; opacity: .88; text-transform: uppercase; letter-spacing: .7px; display: block; }}
.etapa-cab strong {{ font-size: 14px; }}
.no-fluxo {{ background: #132747; border: 1px solid rgba(255,255,255,.1); border-left: 4px solid var(--cor, #4FA3E0); border-radius: 9px; padding: 10px 12px; transition: opacity .2s, transform .15s; }}
body.claro .no-fluxo {{ background: #FFFFFF; border-color: #E2E8F0; border-left: 4px solid var(--cor, #0B5CAD); }}
.no-fluxo.apagado {{ opacity: .2; filter: grayscale(.6); }}
.no-fluxo.destacado {{ box-shadow: 0 0 0 2px var(--cor, #4FA3E0); }}
.no-tit {{ font-size: 13px; font-weight: 800; display: flex; align-items: center; justify-content: space-between; gap: 6px; }}
.no-desc {{ font-size: 12px; color: #B4C6DC; margin-top: 3px; line-height: 1.38; }}
body.claro .no-desc {{ color: #4A5568; }}
.pilula {{ font-size: 10px; font-weight: 800; padding: 2px 7px; border-radius: 999px; background: rgba(255,255,255,.12); color: #FFF; white-space: nowrap; }}
body.claro .pilula {{ background: #E8EEF5; color: #0B1F3F; }}
.fluxo-seta {{ display: flex; align-items: center; justify-content: center; color: #4FA3E0; font-size: 22px; font-weight: 900; }}
body.claro .fluxo-seta {{ color: #0B5CAD; }}
.faixa-auto {{ margin-top: 14px; padding: 10px 15px; border-radius: 10px; background: rgba(47,127,146,.18); border: 1px dashed rgba(79,163,224,.4); font-size: 12.5px; text-align: center; }}
body.claro .faixa-auto {{ background: #EBF5FF; border-color: #63A4E8; color: #0B1F3F; }}
.grade-resumo {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; }}
@media (max-width: 1120px) {{ .grade-resumo {{ grid-template-columns: repeat(2, 1fr); }} }}
@media (max-width: 640px) {{ .grade-resumo {{ grid-template-columns: 1fr; }} }}
.card-simples {{ background: #0F203B; border: 1px solid rgba(255,255,255,.1); border-top: 4px solid var(--c, #0B5CAD); border-radius: 13px; padding: 16px 18px; }}
body.claro .card-simples {{ background: #FFFFFF; border-color: #D5DEE8; border-top: 4px solid var(--c, #0B5CAD); box-shadow: 0 2px 10px rgba(11,31,63,.05); }}
.card-simples h3 {{ margin: 0 0 10px; font-size: 14.5px; font-weight: 800; }}
.card-simples ul {{ margin: 0; padding-left: 17px; font-size: 12.5px; line-height: 1.55; color: #CFDCEB; }}
body.claro .card-simples ul {{ color: #334155; }}
.card-simples li {{ margin-bottom: 6px; }}
.fmt-badges {{ display: inline-flex; gap: 4px; flex-wrap: wrap; margin-top: 3px; }}
.fmt {{ font-size: 10px; font-weight: 800; padding: 1px 6px; border-radius: 4px; background: rgba(255,255,255,.12); }}
body.claro .fmt {{ background: #E2E8F0; color: #0B1F3F; }}
footer.rodape {{ text-align: center; font-size: 11.5px; opacity: .65; margin-top: 18px; }}
@media print {{ body {{ background: #FFFFFF !important; color: #162235 !important; }} .topo-acoes, .barra-trilha {{ display: none !important; }} }}
</style>
</head>
<body>
<header class="topo">
  <div class="topo-wrap">
    <div class="topo-esq">
      <div class="topo-logos">
        {"<img src='" + logo_gov + "' alt='Governo da Bahia'>" if logo_gov else ""}
        {"<img src='" + logo_pac + "' alt='Novo PAC'>" if logo_pac else ""}
      </div>
      <div>
        <div class="topo-kicker">Casa Civil · CGAPE</div>
        <h1 class="topo-titulo">Como Funciona o Sistema CGAPE</h1>
        <div class="topo-sub">Fluxo integrado: Bases de Dados ➔ Tratamento ➔ Painel Digital ➔ Relatórios Executivos · Atualizado em {gerado}</div>
      </div>
    </div>
    <div class="topo-acoes">
      <button class="btn-topo" id="btnTema" onclick="alternarTema()">☀ Tema Claro</button>
      <button class="btn-topo" onclick="window.print()">🖨 Imprimir / PDF</button>
    </div>
  </div>
</header>
<main class="container">
  <div class="barra-trilha">
    <div class="trilha-rot">Destacar módulo no fluxograma:</div>
    <div class="trilha-botoes" id="botoesTrilha">
      <button class="chip-trilha ativo" style="--cor-chip:#0B5CAD" data-mod="TODOS" onclick="filtrarFluxo('TODOS')">Todos</button>
      <button class="chip-trilha" style="--cor-chip:#0B5CAD" data-mod="PAC" onclick="filtrarFluxo('PAC')">Balanço PAC</button>
      <button class="chip-trilha" style="--cor-chip:#2F7F92" data-mod="MON" onclick="filtrarFluxo('MON')">Ações em Monitoramento</button>
      <button class="chip-trilha" style="--cor-chip:#C62828" data-mod="PRZ" onclick="filtrarFluxo('PRZ')">Controle de Prazos</button>
      <button class="chip-trilha" style="--cor-chip:#E68A00" data-mod="DOE" onclick="filtrarFluxo('DOE')">Diário Oficial (DOE)</button>
      <button class="chip-trilha" style="--cor-chip:#3B8EEA" data-mod="ADM" onclick="filtrarFluxo('ADM')">Gestão Admin</button>
    </div>
  </div>

  <section class="fluxo-quadro">
    <div class="fluxo-grid">
      <div class="etapa-col">
        <div class="etapa-cab" style="background:#0B5CAD"><div><span>Passo 1</span><strong>Bases de Dados</strong></div><span>🗄️</span></div>
        <div class="no-fluxo" data-mods="PAC" style="--cor:#0B5CAD">
          <div class="no-tit"><span>Planilha Panorama PAC</span><span class="pilula">{n_pac} ações</span></div>
          <div class="no-desc">Base gerencial do PAC Original e PAC Seleções atualizada pela equipe CGAPE.</div>
        </div>
        <div class="no-fluxo" data-mods="MON" style="--cor:#2F7F92">
          <div class="no-tit"><span>Base INFORMS / CONDER</span><span class="pilula">{n_mon} ações</span></div>
          <div class="no-desc">Obras estratégicas do Estado importadas automaticamente a cada hora.</div>
        </div>
        <div class="no-fluxo" data-mods="PRZ" style="--cor:#C62828">
          <div class="no-tit"><span>Cadastro de Prazos</span><span class="pilula">Em tela</span></div>
          <div class="no-desc">Demandas e entregas prioritárias alimentadas diretamente no sistema.</div>
        </div>
        <div class="no-fluxo" data-mods="DOE,ADM" style="--cor:#E68A00">
          <div class="no-tit"><span>Diário Oficial & Credenciais</span><span class="pilula">Diário</span></div>
          <div class="no-desc">Publicações oficiais por secretaria e base segura de usuários, permissões e auditoria.</div>
        </div>
      </div>

      <div class="fluxo-seta">➜</div>

      <div class="etapa-col">
        <div class="etapa-cab" style="background:#2F7F92"><div><span>Passo 2</span><strong>Tratamento Automático</strong></div><span>⚙️</span></div>
        <div class="no-fluxo" data-mods="PAC,MON" style="--cor:#0B5CAD">
          <div class="no-tit"><span>Padronização e Limpeza</span></div>
          <div class="no-desc">Unifica municípios, status, percentuais de avanço e links de mapas/Monitora.</div>
        </div>
        <div class="no-fluxo" data-mods="PAC" style="--cor:#0B5CAD">
          <div class="no-tit"><span>Classificação Financeira</span></div>
          <div class="no-desc">Separa valores <b>Contratados × A Contratar</b> por fonte (União, Financiamento e Estado).</div>
        </div>
        <div class="no-fluxo" data-mods="MON" style="--cor:#2F7F92">
          <div class="no-tit"><span>Vínculo por Secretaria</span></div>
          <div class="no-desc">Associa cada órgão executor à sua Secretaria e consolida obras entregues.</div>
        </div>
        <div class="no-fluxo" data-mods="PAC,MON,PRZ,DOE,ADM" style="--cor:#C62828">
          <div class="no-tit"><span>Alertas, Qualidade & Auditoria</span></div>
          <div class="no-desc">Calcula prazos críticos, consistência cadastral e registra trilha de acessos/edições.</div>
        </div>
      </div>

      <div class="fluxo-seta">➜</div>

      <div class="etapa-col">
        <div class="etapa-cab" style="background:#1B4F72"><div><span>Passo 3</span><strong>Front-End (PC e Web)</strong></div><span>🖥️</span></div>
        <div class="no-fluxo" data-mods="PAC,MON,PRZ,DOE,ADM" style="--cor:#4FA3E0">
          <div class="no-tit"><span>Login + Tela HOME</span><span class="pilula">App & Web</span></div>
          <div class="no-desc">Mesma interface no <b>Programa Windows (<code>.exe</code>)</b> e no <b>Navegador Web</b>, c/ Painel Admin exclusivo.</div>
        </div>
        <div class="no-fluxo" data-mods="PAC" style="--cor:#0B5CAD">
          <div class="no-tit"><span>Painel Balanço PAC</span></div>
          <div class="no-desc">Indicadores, gráficos, mapa da Bahia, filtros combinados e Fichas Cadastrais.</div>
        </div>
        <div class="no-fluxo" data-mods="MON" style="--cor:#2F7F92">
          <div class="no-tit"><span>Painel Monitoramento</span></div>
          <div class="no-desc">Visão por eixo/secretaria, previsão de entregas por trimestre, busca e Fichas.</div>
        </div>
        <div class="no-fluxo" data-mods="PRZ,DOE,ADM" style="--cor:#C62828">
          <div class="no-tit"><span>Prazos, DOE & Painel Admin</span></div>
          <div class="no-desc">Semáforo de prazos, leitura do DOE e gestão exclusiva de usuários, senhas e logs.</div>
        </div>
      </div>

      <div class="fluxo-seta">➜</div>

      <div class="etapa-col">
        <div class="etapa-cab" style="background:#2E7D32"><div><span>Passo 4</span><strong>Relatórios Gerados</strong></div><span>📊</span></div>
        <div class="no-fluxo" data-mods="PAC" style="--cor:#0B5CAD">
          <div class="no-tit"><span>Caderno & Apresentação PAC</span></div>
          <div class="no-desc">Relatório executivo e slides prontos do recorte escolhido.<div class="fmt-badges"><span class="fmt">PDF</span><span class="fmt">PPTX</span><span class="fmt">HTML</span></div></div>
        </div>
        <div class="no-fluxo" data-mods="MON" style="--cor:#2F7F92">
          <div class="no-tit"><span>Balanço do Monitoramento</span></div>
          <div class="no-desc">Resumo gerencial, recorte dos 30 maiores municípios e planilhas.<div class="fmt-badges"><span class="fmt">PDF</span><span class="fmt">HTML</span><span class="fmt">PPTX</span><span class="fmt">Excel</span></div></div>
        </div>
        <div class="no-fluxo" data-mods="PRZ,ADM" style="--cor:#C62828">
          <div class="no-tit"><span>Boletins de Prazos & Auditoria</span></div>
          <div class="no-desc">Relatórios por urgência, resumo WhatsApp e auditoria de acessos/logs.<div class="fmt-badges"><span class="fmt">PDF</span><span class="fmt">PPTX</span><span class="fmt">HTML</span><span class="fmt">Excel</span></div></div>
        </div>
        <div class="no-fluxo" data-mods="PAC,MON" style="--cor:#64748B">
          <div class="no-tit"><span>Fichas Cadastrais Individuais</span></div>
          <div class="no-desc">Histórico completo da obra, linha do tempo, observações e QR Code de localização.</div>
        </div>
      </div>
    </div>

    <div class="faixa-auto">
      🔄 <strong>Sincronização Automática Contínua:</strong> sempre que uma base ou código é atualizado, o sistema publica na nuvem, atualiza o painel Web, regenera esta documentação e compila a nova versão do aplicativo desktop automaticamente.
    </div>
  </section>

  <section class="grade-resumo">
    <div class="card-simples" style="--c:#0B5CAD">
      <h3>1. Bases de Dados</h3>
      <ul>
        <li><b>Panorama PAC ({n_pac} ações):</b> carteira federal/estadual acompanhada pela CGAPE.</li>
        <li><b>INFORMS / CONDER ({n_mon} ações):</b> sincronizada automaticamente a cada hora.</li>
        <li><b>Controle de Prazos & DOE:</b> demandas em tela e edições diárias oficiais.</li>
      </ul>
    </div>
    <div class="card-simples" style="--c:#2F7F92">
      <h3>2. Tratamento Feito</h3>
      <ul>
        <li>Padroniza municípios, secretarias, valores e percentuais de obra.</li>
        <li>Separa recursos <b>contratados</b> do que está <b>em captação/a contratar</b>.</li>
        <li>Calcula atrasos, alertas críticos e registra trilha de auditoria.</li>
      </ul>
    </div>
    <div class="card-simples" style="--c:#1B4F72">
      <h3>3. Estrutura Front-End</h3>
      <ul>
        <li><b>Acesso duplo:</b> funciona igual no computador (<code>.exe</code>) e na internet.</li>
        <li><b>HOME + Painel Admin:</b> módulos por perfil e gestão centralizada de contas/senhas.</li>
        <li><b>Consulta ágil:</b> dashboards visuais integrados a filtros dinâmicos e mapas.</li>
      </ul>
    </div>
    <div class="card-simples" style="--c:#2E7D32">
      <h3>4. Relatórios Gerados</h3>
      <ul>
        <li><b>PDFs executivos</b> diagramados com mapas, gráficos e QR Code.</li>
        <li><b>Apresentações editáveis (PPTX)</b> prontas para reuniões.</li>
        <li><b>Páginas HTML interativas</b>, planilhas <b>Excel</b> e resumos para <b>WhatsApp</b>.</li>
      </ul>
    </div>
  </section>
  <footer class="rodape">Governo do Estado da Bahia · Casa Civil · CGAPE</footer>
</main>
<script>
function alternarTema() {{
  const claro = document.body.classList.toggle("claro");
  document.getElementById("btnTema").textContent = claro ? "🌙 Tema Escuro" : "☀ Tema Claro";
}}
function filtrarFluxo(mod) {{
  document.querySelectorAll("#botoesTrilha .chip-trilha").forEach(b => b.classList.toggle("ativo", b.dataset.mod === mod));
  document.querySelectorAll(".no-fluxo").forEach(no => {{
    if (mod === "TODOS") {{ no.classList.remove("apagado", "destacado"); return; }}
    const pertence = (no.dataset.mods || "").split(",").includes(mod);
    no.classList.toggle("apagado", !pertence);
    no.classList.toggle("destacado", pertence);
  }});
}}
</script>
</body></html>"""
    texto_sem_img = re.sub(r"data:image/[^'\"]+", "", html)
    assert not re.search(r"prision|seap", texto_sem_img, re.I), "Termo sensível detectado no infográfico!"
    return html


def montar_html_comparativo(dados: dict, logo_gov: str, logo_pac: str) -> str:
    json_inline = json.dumps(dados, ensure_ascii=False)
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>CGAPE — Análise Comparativa: Panorama PAC × Ações em Monitoramento</title>
<style>
{iv.CSS_TOKENS}
* {{ box-sizing: border-box; }}
body {{ margin: 0; padding: 0; font-family: var(--ivp-fonte); background: #0A1628; color: #E8EEF7; transition: background .2s, color .2s; }}
body.claro {{ background: #F2F4F7; color: #1A2536; }}
header.topo {{ position: sticky; top: 0; z-index: 100; background: linear-gradient(135deg, #08152C 0%, #0B1F3F 60%, #102B54 100%); border-bottom: 2px solid rgba(79,163,224,.28); padding: 16px 32px 0; box-shadow: 0 6px 24px rgba(0,0,0,.35); transition: padding .22s ease; }}
header.topo.topo-compacto {{ padding: 8px 32px 0; }}
header.topo.topo-compacto .topo-sub, header.topo.topo-compacto .topo-meta {{ display: none; }}
header.topo.topo-compacto .topo-titulo {{ font-size: 18px; }}
.topo-linha {{ display: flex; align-items: center; justify-content: space-between; gap: 20px; flex-wrap: wrap; }}
.topo-esq {{ display: flex; align-items: center; gap: 16px; min-width: 0; }}
.topo-logos {{ display: flex; align-items: center; gap: 12px; }}
.topo-logos img {{ height: 40px; width: auto; object-fit: contain; }}
header.topo.topo-compacto .topo-logos img {{ height: 28px; }}
.topo-titulo {{ font-size: 23px; font-weight: 800; color: #FFFFFF; margin: 0; }}
.topo-sub {{ font-size: 12.5px; font-weight: 700; color: #8FB8E8; text-transform: uppercase; letter-spacing: .8px; margin-top: 3px; }}
.topo-meta {{ font-size: 12px; color: #A9BDD8; margin-top: 2px; }}
.topo-acoes {{ display: flex; align-items: center; gap: 10px; }}
.btn-topo {{ background: rgba(255,255,255,.09); color: #E8EEF7; border: 1px solid rgba(255,255,255,.2); border-radius: 8px; padding: 7px 13px; font-size: 12.5px; font-weight: 700; cursor: pointer; }}
.btn-topo:hover {{ background: rgba(79,163,224,.25); border-color: #4FA3E0; }}
nav.abas {{ display: flex; gap: 6px; overflow-x: auto; margin-top: 14px; }}
header.topo.topo-compacto nav.abas {{ margin-top: 8px; }}
.aba-btn {{ background: transparent; color: #B8CAE2; border: none; border-bottom: 3px solid transparent; padding: 10px 16px; font-size: 13px; font-weight: 700; cursor: pointer; white-space: nowrap; font-family: inherit; }}
.aba-btn.ativa {{ color: #FFFFFF; border-bottom-color: #4FA3E0; background: rgba(79,163,224,.13); border-radius: 8px 8px 0 0; }}
.aba-badge {{ display: inline-block; margin-left: 6px; padding: 1px 7px; border-radius: 10px; font-size: 11px; background: rgba(255,255,255,.14); color: #FFF; }}
main.conteudo {{ max-width: 1520px; margin: 0 auto; padding: 24px 28px 56px; }}
.painel-aba {{ display: none; }}
.painel-aba.ativa {{ display: block; }}
.grade-kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(225px, 1fr)); gap: 14px; margin-bottom: 20px; }}
.kpi {{ background: #11223D; border: 1px solid rgba(255,255,255,.1); border-radius: 12px; padding: 16px 18px; position: relative; overflow: hidden; }}
body.claro .kpi {{ background: #FFFFFF; border-color: #D8DCE3; }}
.kpi::before {{ content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 4px; background: var(--cor, #4FA3E0); }}
.kpi-rot {{ font-size: 11.5px; font-weight: 700; text-transform: uppercase; color: #93ACC8; }}
body.claro .kpi-rot {{ color: #5B6576; }}
.kpi-val {{ font-size: 28px; font-weight: 800; margin: 6px 0 4px; font-variant-numeric: tabular-nums; }}
.kpi-sub {{ font-size: 12.5px; color: #B4C6DC; line-height: 1.35; }}
body.claro .kpi-sub {{ color: #4A5568; }}
.bloco {{ background: #11223D; border: 1px solid rgba(255,255,255,.1); border-radius: 12px; padding: 20px 22px; margin-bottom: 20px; }}
body.claro .bloco {{ background: #FFFFFF; border-color: #D8DCE3; }}
.bloco-tit {{ font-size: 16px; font-weight: 800; margin: 0 0 6px; display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; }}
.bloco-desc {{ font-size: 13.5px; color: #A9BDD8; margin: 0 0 16px; line-height: 1.5; }}
body.claro .bloco-desc {{ color: #5B6576; }}
.diagrama-conjuntos {{ display: grid; grid-template-columns: 1fr 1.15fr 1fr; gap: 14px; }}
@media (max-width: 960px) {{ .diagrama-conjuntos {{ grid-template-columns: 1fr; }} }}
.conj-card {{ border-radius: 12px; padding: 18px; border: 1.5px solid; cursor: pointer; display: flex; flex-direction: column; justify-content: space-between; }}
.conj-pac {{ background: rgba(11,92,173,.14); border-color: #2B7CD3; }}
.conj-int {{ background: rgba(46,125,50,.16); border-color: #43A047; }}
.conj-mon {{ background: rgba(230,138,0,.13); border-color: #E68A00; }}
body.claro .conj-pac {{ background: #EBF4FF; }}
body.claro .conj-int {{ background: #EBF7ED; }}
body.claro .conj-mon {{ background: #FFF6E6; }}
.conj-tag {{ font-size: 11px; font-weight: 800; text-transform: uppercase; letter-spacing: .7px; }}
.conj-num {{ font-size: 30px; font-weight: 800; margin: 6px 0; }}
.conj-cta {{ font-size: 12px; font-weight: 700; text-decoration: underline; margin-top: 10px; }}
.controles {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 14px; }}
.campo-busca {{ flex: 1; min-width: 220px; padding: 9px 13px; border-radius: 8px; border: 1px solid rgba(255,255,255,.18); background: #0B182D; color: #FFF; font-size: 13.5px; }}
body.claro .campo-busca {{ background: #F9FAFB; color: #1A2536; border-color: #CBD5E1; }}
.seletor {{ padding: 9px 12px; border-radius: 8px; border: 1px solid rgba(255,255,255,.18); background: #0B182D; color: #FFF; font-size: 13px; font-weight: 600; }}
body.claro .seletor {{ background: #F9FAFB; color: #1A2536; border-color: #CBD5E1; }}
.pilula-filtro {{ padding: 7px 13px; border-radius: 20px; border: 1px solid rgba(255,255,255,.18); background: rgba(255,255,255,.05); color: #CBD8EA; font-size: 12.5px; font-weight: 700; cursor: pointer; }}
body.claro .pilula-filtro {{ background: #EEF2F6; color: #334155; border-color: #CBD5E1; }}
.pilula-filtro.ativa {{ background: #0B5CAD; color: #FFF; border-color: #4FA3E0; }}
.btn-acao {{ padding: 8px 14px; border-radius: 8px; border: none; background: #2F7F92; color: #FFF; font-size: 12.5px; font-weight: 700; cursor: pointer; }}
.tabela-wrap {{ overflow-x: auto; border-radius: 10px; border: 1px solid rgba(255,255,255,.1); }}
body.claro .tabela-wrap {{ border-color: #D8DCE3; }}
table.tb {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
table.tb th {{ background: #08152C; color: #DCE7F5; text-align: left; padding: 10px 12px; font-size: 11.5px; text-transform: uppercase; position: sticky; top: 0; white-space: nowrap; }}
body.claro table.tb th {{ background: #0B1F3F; color: #FFF; }}
table.tb td {{ padding: 9px 12px; border-bottom: 1px solid rgba(255,255,255,.07); vertical-align: top; }}
body.claro table.tb td {{ border-bottom-color: #E5E9F0; }}
.num {{ text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }}
.tag {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 800; white-space: nowrap; }}
.tag-verde {{ background: rgba(46,125,50,.22); color: #7BE482; border: 1px solid rgba(123,228,130,.35); }}
.tag-laranja {{ background: rgba(230,138,0,.22); color: #FFC266; border: 1px solid rgba(255,194,102,.35); }}
.tag-vermelho {{ background: rgba(198,40,40,.22); color: #FF8A80; border: 1px solid rgba(255,138,128,.35); }}
.tag-azul {{ background: rgba(11,92,173,.25); color: #82C4FF; border: 1px solid rgba(130,196,255,.35); }}
.tag-cinza {{ background: rgba(140,140,140,.2); color: #CFD8DC; border: 1px solid rgba(207,216,220,.3); }}
body.claro .tag-verde {{ background: #E6F4EA; color: #1B5E20; }}
body.claro .tag-laranja {{ background: #FEF3E0; color: #B06000; }}
body.claro .tag-vermelho {{ background: #FCE8E6; color: #A50E0E; }}
body.claro .tag-azul {{ background: #E8F0FE; color: #0B5CAD; }}
body.claro .tag-cinza {{ background: #F1F3F4; color: #4A5568; }}
.barra-bg {{ width: 100%; height: 9px; background: rgba(255,255,255,.1); border-radius: 6px; overflow: hidden; display: flex; }}
body.claro .barra-bg {{ background: #E2E8F0; }}
.barra-seg {{ height: 100%; }}
.sim-switch {{ display: inline-flex; background: #08152C; border: 1px solid rgba(255,255,255,.18); border-radius: 10px; padding: 4px; gap: 4px; }}
body.claro .sim-switch {{ background: #E2E8F0; border-color: #CBD5E1; }}
.sim-btn {{ border: none; background: transparent; color: #A9BDD8; padding: 8px 16px; border-radius: 7px; font-weight: 800; font-size: 13px; cursor: pointer; }}
body.claro .sim-btn {{ color: #334155; }}
.sim-btn.ativo {{ background: #0B5CAD; color: #FFF; }}
</style>
</head>
<body>
<header class="topo" id="cabecalhoTopo">
  <div class="topo-linha">
    <div class="topo-esq">
      <div class="topo-logos">
        {"<img src='" + logo_gov + "' alt='Governo da Bahia'>" if logo_gov else ""}
        {"<img src='" + logo_pac + "' alt='Novo PAC'>" if logo_pac else ""}
      </div>
      <div>
        <h1 class="topo-titulo">Análise Comparativa: Panorama PAC × Ações em Monitoramento</h1>
        <div class="topo-sub">Casa Civil · CGAPE — Atualização Automática Dinâmica</div>
        <div class="topo-meta" id="metaSubtitulo"></div>
      </div>
    </div>
    <div class="topo-acoes">
      <button class="btn-topo" onclick="alternarTema()" id="btnTema">☀ Tema Claro</button>
      <button class="btn-topo" onclick="window.print()">🖨 Imprimir / PDF</button>
    </div>
  </div>
  <nav class="abas">
    <button class="aba-btn ativa" data-aba="visao" onclick="abrirAba('visao')">1. Visão Executiva</button>
    <button class="aba-btn" data-aba="setores" onclick="abrirAba('setores')">2. Por Setor <span class="aba-badge" id="bdgSetores"></span></button>
    <button class="aba-btn" data-aba="pac" onclick="abrirAba('pac')">3. Panorama PAC <span class="aba-badge" id="bdgPac"></span></button>
    <button class="aba-btn" data-aba="mon" onclick="abrirAba('mon')">4. PAC no Monitoramento <span class="aba-badge" id="bdgMon"></span></button>
    <button class="aba-btn" data-aba="simulador" onclick="abrirAba('simulador')">5. Simulador Sem PAC</button>
  </nav>
</header>
<main class="conteudo">
  <section class="painel-aba ativa" id="aba-visao">
    <div class="grade-kpis" id="kpisVisao"></div>
    <div class="bloco">
      <h2 class="bloco-tit">Diagrama Interativo de Interseção entre as Bases</h2>
      <p class="bloco-desc">Clique em qualquer bloco abaixo para abrir a listagem correspondente.</p>
      <div class="diagrama-conjuntos" id="diagConjuntos"></div>
    </div>
    <div class="bloco">
      <h2 class="bloco-tit">Cobertura do Panorama PAC no Monitoramento por Fase e Gestão</h2>
      <div class="tabela-wrap">
        <table class="tb">
          <thead><tr><th>Grupo / Fase no Panorama PAC</th><th class="num">Total PAC</th><th class="num">Presentes MON</th><th class="num">Ausentes MON</th><th style="min-width:180px">Taxa de Presença</th></tr></thead>
          <tbody id="tbResumoFases"></tbody>
        </table>
      </div>
    </div>
  </section>

  <section class="painel-aba" id="aba-setores">
    <div class="bloco">
      <h2 class="bloco-tit">Conciliação Dinâmica Setor por Setor</h2>
      <div class="tabela-wrap">
        <table class="tb">
          <thead><tr><th>Setor / Objeto</th><th class="num">Qtd PAC</th><th class="num">Qtd PAC no MON</th><th class="num">Diferença</th><th>Status</th><th>Diagnóstico Automático</th></tr></thead>
          <tbody id="tbSetores"></tbody>
        </table>
      </div>
    </div>
  </section>

  <section class="painel-aba" id="aba-pac">
    <div class="bloco">
      <div class="bloco-tit"><span>Explorador Linha a Linha — Panorama PAC</span><button class="btn-acao" onclick="exportarCsvPac()">⬇ Exportar CSV (Excel)</button></div>
      <div class="controles" id="pilulasPac"></div>
      <div class="controles">
        <input type="search" id="buscaPac" class="campo-busca" placeholder="Buscar município, descrição, objeto, código MON..." oninput="renderizarTabelaPac()">
        <select id="selSecPac" class="seletor" onchange="renderizarTabelaPac()"><option value="">Todas as Secretarias</option></select>
        <select id="selFasePac" class="seletor" onchange="renderizarTabelaPac()"><option value="">Todas as Fases</option></select>
        <span id="contadorPac" style="font-size:12.5px;font-weight:700"></span>
      </div>
      <div class="tabela-wrap" style="max-height:600px;overflow-y:auto">
        <table class="tb">
          <thead><tr><th>Item</th><th>Município</th><th>Secretaria / Executor</th><th>Objeto & Descrição</th><th>Fase PAC</th><th class="num">Investimento</th><th>No MON?</th><th>Vínculo INFORMS</th></tr></thead>
          <tbody id="tbPacBody"></tbody>
        </table>
      </div>
    </div>
  </section>

  <section class="painel-aba" id="aba-mon">
    <div class="bloco">
      <div class="bloco-tit"><span>Universo PAC dentro do Monitoramento</span><button class="btn-acao" onclick="exportarCsvMon()">⬇ Exportar CSV (Excel)</button></div>
      <div class="controles" id="pilulasMon"></div>
      <div class="controles">
        <input type="search" id="buscaMon" class="campo-busca" placeholder="Buscar código, município, ação ou programa..." oninput="renderizarTabelaMon()">
        <select id="selRespMon" class="seletor" onchange="renderizarTabelaMon()"><option value="">Todas as Coordenações</option></select>
        <span id="contadorMon" style="font-size:12.5px;font-weight:700"></span>
      </div>
      <div class="tabela-wrap" style="max-height:580px;overflow-y:auto">
        <table class="tb">
          <thead><tr><th>Código MON</th><th>Coord. / Executor</th><th>Município</th><th>Objeto & Ação</th><th>Programa</th><th>Status MON</th><th class="num">Valor Painel</th><th>Classificação</th></tr></thead>
          <tbody id="tbMonBody"></tbody>
        </table>
      </div>
    </div>
  </section>

  <section class="painel-aba" id="aba-simulador">
    <div class="bloco">
      <div class="bloco-tit">
        <span>Simulador Dinâmico: Monitoramento Sem Ações PAC</span>
        <div class="sim-switch">
          <button class="sim-btn" id="btnSimAtual" onclick="setModoSim('ATUAL')">Carteira Atual (Com PAC)</button>
          <button class="sim-btn ativo" id="btnSimSemPac" onclick="setModoSim('SEMPAC')">Simulação: Sem PAC</button>
        </div>
      </div>
      <div class="grade-kpis" id="kpisSimulador" style="margin-top:14px"></div>
      <div class="tabela-wrap">
        <table class="tb">
          <thead><tr><th>Coordenação</th><th class="num">Total Atual</th><th class="num">Ações PAC</th><th class="num">Sem PAC</th><th class="num">Redução (%)</th><th style="min-width:200px">Proporção</th><th class="num">Valor Exibido</th></tr></thead>
          <tbody id="tbSimulador"></tbody>
        </table>
      </div>
    </div>
  </section>
</main>
<script>
{iv.JS_TOPO_COMPACTO}
if (window.topoCompacto) window.topoCompacto(window, document.getElementById("cabecalhoTopo"));

const D = {json_inline};
let filtroPacAtual = "TODAS", filtroMonAtual = "TODOS", modoSim = "SEMPAC";
const fmtInt = n => Number(n || 0).toLocaleString("pt-BR");
const fmtMoeda = v => Number(v || 0).toLocaleString("pt-BR", {{ style: "currency", currency: "BRL", maximumFractionDigits: 0 }});
const fmtBi = v => "R$ " + (Number(v || 0) / 1e9).toLocaleString("pt-BR", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}) + " bi";
const esc = s => String(s == null ? "" : s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");

function alternarTema() {{
  const claro = document.body.classList.toggle("claro");
  document.getElementById("btnTema").textContent = claro ? "🌙 Tema Escuro" : "☀ Tema Claro";
}}
function abrirAba(id) {{
  document.querySelectorAll(".aba-btn").forEach(b => b.classList.toggle("ativa", b.dataset.aba === id));
  document.querySelectorAll(".painel-aba").forEach(p => p.classList.toggle("ativa", p.id === "aba-" + id));
  window.scrollTo({{ top: 0, behavior: "smooth" }});
}}

document.getElementById("metaSubtitulo").textContent =
  `Panorama PAC (${{fmtInt(D.pac_total)}} ações) × Base INFORMS/CONDER (${{fmtInt(D.mon_total)}} ações) · Atualizado automaticamente em ${{D.gerado_em}}`;
document.getElementById("bdgSetores").textContent = D.setores.length;
document.getElementById("bdgPac").textContent = fmtInt(D.pac_total);
document.getElementById("bdgMon").textContent = fmtInt(D.mon_pac_count);

const pctPres = D.pac_total ? (100 * D.pac_presentes / D.pac_total).toFixed(1).replace(".", ",") : "0,0";
const pctAus = D.pac_total ? (100 * D.pac_ausentes / D.pac_total).toFixed(1).replace(".", ",") : "0,0";
const naoPacMon = D.mon_total - D.mon_pac_count;
const pctNaoPac = D.mon_total ? (100 * naoPacMon / D.mon_total).toFixed(1).replace(".", ",") : "0,0";

document.getElementById("kpisVisao").innerHTML = `
  <div class="kpi" style="--cor:#0B5CAD"><div class="kpi-rot">Panorama PAC</div><div class="kpi-val">${{fmtInt(D.pac_total)}} ações</div><div class="kpi-sub">${{fmtBi(D.pac_inv_total)}} · ${{fmtInt(D.pac_selecoes)}} Seleções + ${{fmtInt(D.pac_original)}} Original</div></div>
  <div class="kpi" style="--cor:#2E7D32"><div class="kpi-rot">PAC no Monitoramento</div><div class="kpi-val">${{fmtInt(D.pac_presentes)}} <span style="font-size:15px">(${{pctPres}}%)</span></div><div class="kpi-sub">Vinculadas a ${{fmtInt(D.mon_pac_vinculados)}} registros ativos no INFORMS</div></div>
  <div class="kpi" style="--cor:#E68A00"><div class="kpi-rot">Exclusivas do PAC</div><div class="kpi-val">${{fmtInt(D.pac_ausentes)}} <span style="font-size:15px">(${{pctAus}}%)</span></div><div class="kpi-sub">Concentradas em F01 - Captação e rodovias DNIT</div></div>
  <div class="kpi" style="--cor:#2F7F92"><div class="kpi-rot">Base Monitoramento</div><div class="kpi-val">${{fmtInt(D.mon_total)}} ações</div><div class="kpi-sub">${{fmtBi(D.mon_val_total)}} · ${{fmtInt(naoPacMon)}} (${{pctNaoPac}}%) fora do PAC</div></div>
`;

document.getElementById("diagConjuntos").innerHTML = `
  <div class="conj-card conj-pac" onclick="filtrarPac('AUSENTE')">
    <div><div class="conj-tag" style="color:#4FA3E0">Só no Panorama PAC</div><div class="conj-num">${{fmtInt(D.pac_ausentes)}} ações</div>
    <p style="font-size:13px;line-height:1.5">Propostas ainda em <b>F01 - Captação de Recurso</b> aguardando abertura no INFORMS e obras rodoviárias federais diretas do DNIT.</p></div>
    <div class="conj-cta">Ver ações ausentes do Monitoramento →</div>
  </div>
  <div class="conj-card conj-int" onclick="filtrarPac('PRESENTE')">
    <div><div class="conj-tag" style="color:#66BB6A">Presentes nas Duas Bases</div><div class="conj-num">${{fmtInt(D.pac_presentes)}} PAC ↔ ${{fmtInt(D.mon_pac_vinculados)}} MON</div>
    <p style="font-size:13px;line-height:1.5">Inclui as obras estaduais licitadas/em execução/concluídas e <b>${{fmtInt(D.defasagem_f01)}} ações em F01</b> que já avançaram de status no INFORMS.</p></div>
    <div class="conj-cta">Inspecionar ações conciliadas →</div>
  </div>
  <div class="conj-card conj-mon" onclick="abrirAba('mon'); filtrarMon('EXTRAS')">
    <div><div class="conj-tag" style="color:#FFB74D">Só no Monitoramento</div><div class="conj-num">${{fmtInt(naoPacMon)}} Não-PAC + ${{fmtInt(D.mon_pac_extras)}} Extras</div>
    <p style="font-size:13px;line-height:1.5">Carteira estadual própria (${{fmtBi(D.mon_val_total - D.mon_pac_val)}}) + ${{fmtInt(D.canceladas_count)}} obras PAC canceladas e etapas/contratos legados.</p></div>
    <div class="conj-cta">Ver registros PAC extras no Monitoramento →</div>
  </div>
`;

document.getElementById("tbResumoFases").innerHTML = D.resumo_fases.map(l => {{
  const aus = l.tot - l.pres;
  const pct = l.tot ? (100 * l.pres / l.tot).toFixed(1).replace(".", ",") : "0,0";
  const w = l.tot ? (100 * l.pres / l.tot).toFixed(1) : "0";
  return `<tr style="${{l.bold ? 'font-weight:800' : ''}}"><td>${{esc(l.g)}}</td><td class="num">${{fmtInt(l.tot)}}</td><td class="num" style="color:#66BB6A;font-weight:700">${{fmtInt(l.pres)}}</td><td class="num">${{fmtInt(aus)}}</td>
    <td><div style="display:flex;align-items:center;gap:8px"><div class="barra-bg"><div class="barra-seg" style="width:${{w}}%;background:${{l.cor}}"></div></div><span style="font-size:12px;font-weight:800">${{pct}}%</span></div></td></tr>`;
}}).join("");

document.getElementById("tbSetores").innerHTML = D.setores.map(s => {{
  const dif = s.pac - s.mon;
  const difTxt = dif === 0 ? "0" : (dif > 0 ? `+${{dif}} no PAC` : `+${{Math.abs(dif)}} no MON`);
  const b = s.status === "ok" ? `<span class="tag tag-verde">100% Conciliado</span>` : (s.status === "warn" ? `<span class="tag tag-laranja">Atenção</span>` : `<span class="tag tag-azul">Captação F01 / Etapas</span>`);
  return `<tr><td style="font-weight:700">${{esc(s.setor)}}</td><td class="num">${{fmtInt(s.pac)}}</td><td class="num">${{fmtInt(s.mon)}}</td><td class="num">${{difTxt}}</td><td>${{b}}</td><td>${{esc(s.nota)}}</td></tr>`;
}}).join("");

// Filtros PAC
const dnitCount = D.pac_rows.filter(r => r.situacao === "AUSENTE" && !r.fase.includes("F01")).length;
document.getElementById("pilulasPac").innerHTML = [
  ["TODAS", `Todas (${{fmtInt(D.pac_total)}})`],
  ["PRESENTE", `Presentes no MON (${{fmtInt(D.pac_presentes)}})`],
  ["AUSENTE", `Ausentes do MON (${{fmtInt(D.pac_ausentes)}})`],
  ["DEFASAGEM", `F01 no PAC já Licitando/Obra no MON (${{fmtInt(D.defasagem_f01)}})`],
  ["DNIT", `Fora de F01 e Ausentes (${{fmtInt(dnitCount)}})`],
].map(([k, rot]) => `<button class="pilula-filtro ${{k==='TODAS'?'ativa':''}}" data-f="${{k}}" onclick="filtrarPac('${{k}}')">${{rot}}</button>`).join("");

[...new Set(D.pac_rows.map(r => r.sec))].sort().forEach(s => document.getElementById("selSecPac").insertAdjacentHTML("beforeend", `<option value="${{esc(s)}}">${{esc(s)}}</option>`));
[...new Set(D.pac_rows.map(r => r.fase))].sort().forEach(f => document.getElementById("selFasePac").insertAdjacentHTML("beforeend", `<option value="${{esc(f)}}">${{esc(f)}}</option>`));

function obterPacFiltrado() {{
  const q = document.getElementById("buscaPac").value.trim().toLowerCase();
  const sec = document.getElementById("selSecPac").value, fase = document.getElementById("selFasePac").value;
  return D.pac_rows.filter(r => {{
    if (filtroPacAtual === "PRESENTE" && r.situacao !== "PRESENTE") return false;
    if (filtroPacAtual === "AUSENTE" && r.situacao !== "AUSENTE") return false;
    if (filtroPacAtual === "DEFASAGEM" && !r.defasagem_f01) return false;
    if (filtroPacAtual === "DNIT" && !(r.situacao === "AUSENTE" && !r.fase.includes("F01"))) return false;
    if (sec && r.sec !== sec) return false;
    if (fase && r.fase !== fase) return false;
    if (q && (`${{r.item}} ${{r.mun}} ${{r.sec}} ${{r.exec}} ${{r.obj}} ${{r.desc}} ${{r.mon_cod}} ${{r.mon_status}}`).toLowerCase().indexOf(q) === -1) return false;
    return true;
  }});
}}
function filtrarPac(f) {{
  filtroPacAtual = f; abrirAba("pac");
  document.querySelectorAll("#pilulasPac .pilula-filtro").forEach(b => b.classList.toggle("ativa", b.dataset.f === f));
  renderizarTabelaPac();
}}
function renderizarTabelaPac() {{
  const l = obterPacFiltrado();
  document.getElementById("contadorPac").textContent = `${{fmtInt(l.length)}} ações · ${{fmtBi(l.reduce((a,r)=>a+r.inv,0))}}`;
  document.getElementById("tbPacBody").innerHTML = l.map(r => {{
    const sit = r.situacao === "PRESENTE" ? `<span class="tag tag-verde">Presente</span>` + (r.defasagem_f01 ? `<br><span class="tag tag-azul" style="margin-top:4px">Avançou no MON</span>` : "") : `<span class="tag tag-laranja">Ausente</span><div style="font-size:11px;opacity:.8">${{esc(r.motivo)}}</div>`;
    const mon = r.situacao === "PRESENTE" ? `<b>${{esc(r.mon_cod)}}</b> · ${{esc(r.mon_prog)}}<br><span style="font-size:12px;opacity:.85">${{esc(r.mon_status)}}</span>` : "—";
    return `<tr><td class="num"><b>#${{r.item}}</b></td><td><b>${{esc(r.mun)}}</b></td><td>${{esc(r.sec)}}<br><small>${{esc(r.exec)}}</small></td><td style="max-width:420px"><b>${{esc(r.obj)}}</b><div>${{esc(r.desc)}}</div></td><td><span class="tag tag-cinza">${{esc(r.fase)}}</span></td><td class="num">${{fmtMoeda(r.inv)}}</td><td>${{sit}}</td><td>${{mon}}</td></tr>`;
  }}).join("");
}}

// Filtros MON
document.getElementById("pilulasMon").innerHTML = [
  ["TODOS", `Todos (${{fmtInt(D.mon_pac_count)}})`],
  ["VINCULADAS", `Vinculados 1:1 (${{fmtInt(D.mon_pac_vinculados)}})`],
  ["EXTRAS", `Sem linha 1:1 ativa (${{fmtInt(D.mon_pac_extras)}})`],
  ["SEMTAG", `Sem Tag PAC (${{fmtInt(D.sem_tag_count)}})`],
  ["CANCELADAS", `Canceladas (${{fmtInt(D.canceladas_count)}})`],
].map(([k, rot]) => `<button class="pilula-filtro ${{k==='TODOS'?'ativa':''}}" data-f="${{k}}" onclick="filtrarMon('${{k}}')">${{rot}}</button>`).join("");

[...new Set(D.mon_pac_rows.map(r => r.resp))].sort().forEach(r => document.getElementById("selRespMon").insertAdjacentHTML("beforeend", `<option value="${{esc(r)}}">${{esc(r)}}</option>`));

function obterMonFiltrado() {{
  const q = document.getElementById("buscaMon").value.trim().toLowerCase(), resp = document.getElementById("selRespMon").value;
  return D.mon_pac_rows.filter(r => {{
    if (filtroMonAtual === "VINCULADAS" && r.pac_ref === "Sem linha 1:1 ativa") return false;
    if (filtroMonAtual === "EXTRAS" && r.pac_ref !== "Sem linha 1:1 ativa") return false;
    if (filtroMonAtual === "SEMTAG" && r.cat !== "Sem tag PAC no INFORMS") return false;
    if (filtroMonAtual === "CANCELADAS" && !r.status.includes("14 -")) return false;
    if (resp && r.resp !== resp) return false;
    if (q && (`${{r.cod}} ${{r.resp}} ${{r.exec}} ${{r.mun}} ${{r.obj}} ${{r.acao}} ${{r.prog}} ${{r.pac_ref}}`).toLowerCase().indexOf(q) === -1) return false;
    return true;
  }});
}}
function filtrarMon(f) {{
  filtroMonAtual = f;
  document.querySelectorAll("#pilulasMon .pilula-filtro").forEach(b => b.classList.toggle("ativa", b.dataset.f === f));
  renderizarTabelaMon();
}}
function renderizarTabelaMon() {{
  const l = obterMonFiltrado();
  document.getElementById("contadorMon").textContent = `${{fmtInt(l.length)}} registros · ${{fmtBi(l.reduce((a,r)=>a+r.val,0))}}`;
  document.getElementById("tbMonBody").innerHTML = l.map(r => {{
    const cls = r.cat.includes("Cancelada") || r.cat.includes("Duplicata") ? "tag-vermelho" : (r.cat.includes("Sem tag") || r.cat.includes("desdobrada") ? "tag-laranja" : "tag-verde");
    const mun = r.alerta_mun ? `<b>${{esc(r.mun)}}</b> <span class="tag tag-vermelho">Verificar grafia</span>` : `<b>${{esc(r.mun)}}</b>`;
    return `<tr><td><b>${{esc(r.cod)}}</b></td><td>${{esc(r.resp)}}<br><small>${{esc(r.exec)}}</small></td><td>${{mun}}</td><td style="max-width:400px"><b>${{esc(r.obj)}}</b><div>${{esc(r.acao)}}</div></td><td><span class="tag ${{r.prog==='(em branco)'?'tag-vermelho':'tag-azul'}}">${{esc(r.prog)}}</span></td><td>${{esc(r.status)}}</td><td class="num">${{fmtMoeda(r.val)}}</td><td><span class="tag ${{cls}}">${{esc(r.cat)}}</span><div><small>${{esc(r.pac_ref)}}</small></div></td></tr>`;
  }}).join("");
}}

function setModoSim(m) {{
  modoSim = m;
  document.getElementById("btnSimAtual").classList.toggle("ativo", m === "ATUAL");
  document.getElementById("btnSimSemPac").classList.toggle("ativo", m === "SEMPAC");
  renderSim();
}}
function renderSim() {{
  const semQtd = D.mon_total - D.mon_pac_count, semVal = D.mon_val_total - D.mon_pac_val;
  const qE = modoSim === "SEMPAC" ? semQtd : D.mon_total, vE = modoSim === "SEMPAC" ? semVal : D.mon_val_total;
  const pQ = D.mon_total ? (100 * D.mon_pac_count / D.mon_total).toFixed(1).replace(".", ",") : "0,0";
  const pV = D.mon_val_total ? (100 * D.mon_pac_val / D.mon_val_total).toFixed(1).replace(".", ",") : "0,0";
  document.getElementById("kpisSimulador").innerHTML = `
    <div class="kpi" style="--cor:#2E7D32"><div class="kpi-rot">Ações Exibidas</div><div class="kpi-val">${{fmtInt(qE)}}</div><div class="kpi-sub">${{modoSim==='SEMPAC'?`Redução de ${{fmtInt(D.mon_pac_count)}} ações (−${{pQ}}%)`:'Carteira integral'}}</div></div>
    <div class="kpi" style="--cor:#2F7F92"><div class="kpi-rot">Volume Financeiro</div><div class="kpi-val">${{fmtBi(vE)}}</div><div class="kpi-sub">${{modoSim==='SEMPAC'?`Redução de ${{fmtBi(D.mon_pac_val)}} (−${{pV}}%)`:'Valor integral'}}</div></div>
  `;
  document.getElementById("tbSimulador").innerHTML = D.by_resp.map(r => {{
    const pq = r.tot ? (100 * r.pac / r.tot) : 0, pf = 100 - pq;
    const vm = modoSim === "SEMPAC" ? (r.val_tot - r.val_pac) : r.val_tot;
    return `<tr><td><b>${{esc(r.resp)}}</b></td><td class="num">${{fmtInt(r.tot)}}</td><td class="num" style="color:#FFB74D">${{r.pac?'−'+fmtInt(r.pac):'0'}}</td><td class="num" style="color:#66BB6A;font-weight:700">${{fmtInt(r.sem_pac)}}</td><td class="num">${{pq>0?'−'+pq.toFixed(1).replace('.',',')+'%':'0,0%'}}</td>
      <td><div class="barra-bg"><div class="barra-seg" style="width:${{pf.toFixed(1)}}%;background:#2E7D32"></div><div class="barra-seg" style="width:${{pq.toFixed(1)}}%;background:#E68A00"></div></div></td><td class="num"><b>${{fmtMoeda(vm)}}</b></td></tr>`;
  }}).join("");
}}

function baixarCsv(nome, cab, linhas) {{
  const csv = "\\uFEFF" + [cab, ...linhas].map(l => l.map(v => `"${{String(v == null ? '' : v).replace(/"/g, '""')}}"`).join(";")).join("\\r\\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([csv], {{ type: "text/csv;charset=utf-8;" }}));
  a.download = nome; a.click();
}}
function exportarCsvPac() {{
  baixarCsv("DE_PARA_PANORAMA_PAC_X_MONITORAMENTO.csv", ["Item","Tipo PAC","Gestão","Secretaria","Executor","Município","Objeto","Descrição","Fase PAC","Investimento","Situação MON","Código MON","Programa MON","Status MON"],
    obterPacFiltrado().map(r => [r.item, r.pac, r.gestao, r.sec, r.exec, r.mun, r.obj, r.desc, r.fase, r.inv, r.situacao, r.mon_cod, r.mon_prog, r.mon_status]));
}}
function exportarCsvMon() {{
  baixarCsv("REGISTROS_PAC_NO_MONITORAMENTO.csv", ["Código MON","Coordenação","Executor","Município","Eixo","Objeto","Ação","Programa","Status","Valor","Classificação","Vínculo PAC"],
    obterMonFiltrado().map(r => [r.cod, r.resp, r.exec, r.mun, r.eixo, r.obj, r.acao, r.prog, r.status, r.val, r.cat, r.pac_ref]));
}}

renderizarTabelaPac();
renderizarTabelaMon();
renderSim();
</script>
</body></html>"""


def atualizar_se_necessario(pasta_base: str | None = None, forcar: bool = False) -> dict:
    """Regera ambos os HTMLs somente se alguma planilha ou módulo mudou."""
    pasta = pasta_base or _pasta_padrao()
    cam_pac = os.path.join(pasta, ARQ_PAC)
    cam_mon = os.path.join(pasta, ARQ_MON)
    if not (os.path.isfile(cam_pac) and os.path.isfile(cam_mon)):
        return {"atualizado": False, "motivo": "bases ausentes"}

    out_info = os.path.join(pasta, ARQ_INFOGRAFICO)
    out_comp = os.path.join(pasta, ARQ_COMPARATIVO)
    ass_atual = _calcular_assinatura(pasta)
    arq_ass = _caminho_assinatura()

    if not forcar and os.path.isfile(out_info) and os.path.isfile(out_comp) and os.path.isfile(arq_ass):
        try:
            ass_salva = open(arq_ass, encoding="utf-8").read().strip()
            if ass_salva == ass_atual:
                return {"atualizado": False}
        except OSError:
            pass

    try:
        dados = _carregar_e_conciliar(pasta)
        logo_gov = iv.data_uri_logo("GOVERNO.png") if os.path.isfile(os.path.join(pasta, "GOVERNO.png")) else ""
        logo_pac = iv.data_uri_logo("PAC.png") if os.path.isfile(os.path.join(pasta, "PAC.png")) else ""
        _gravar_atomico(out_info, montar_html_infografico(dados, logo_gov, logo_pac))
        _gravar_atomico(out_comp, montar_html_comparativo(dados, logo_gov, logo_pac))
        os.makedirs(os.path.dirname(arq_ass), exist_ok=True)
        with open(arq_ass, "w", encoding="utf-8") as f:
            f.write(ass_atual)
        return {"atualizado": True, "pac": dados["pac_total"], "mon": dados["mon_total"]}
    except Exception as exc:
        registro.log.warning("Painéis de documentação não atualizados: %s", exc)
        return {"atualizado": False, "erro": str(exc)}


if __name__ == "__main__":
    forcar = "--forcar" in sys.argv[1:]
    r = atualizar_se_necessario(forcar=forcar)
    if r.get("erro"):
        print(f"ERRO {r['erro']}")
        sys.exit(1)
    if r.get("atualizado"):
        print(f"ATUALIZADOS PAC={r['pac']} MON={r['mon']}")
        sys.exit(3 if "--se-mudou" in sys.argv[1:] else 0)
    print("SEM_MUDANCA")
    sys.exit(0)

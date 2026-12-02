"""Lançamentos automáticos do GRÁFICO DE FLUXO a partir do relatório da SEAP — 02/12/2026.

Complemento do baixar_relatorio_seap.py (que baixa o PDF diário para a pasta
de relatórios). Para cada relatório com data POSTERIOR ao último lançamento
de cada gráfico, cria um lançamento novo no cadastro do Sistema Prisional
(sistema_prisional.py: mesma trava entre máquinas, backup e histórico da
tela). Decisões do usuário (02/12/2026): um lançamento por relatório novo;
os campos que vêm do Card da PCBA ficam EM BRANCO para completar na tela.

Regras — coluna "Total" do relatório nos dois gráficos (bateu com os 11
lançamentos anteriores de Salvador e RMS e 5 de 6 do Interior que têm PDF da
mesma data; o de 17/11 tem 13.545 digitado e o PDF dá 13.548).
Lançamentos automáticos (fonte com "lançamento automático") são
recalculados se a regra mudar; os manuais nunca são tocados.
  Salvador e RMS
    Centro de Observação Penal (COP) ........ COP
    Complexo Mata Escura e RMS .............. PLB+CAE+CLC+CPLF+CPMS+CPSA+CPSF+PS
    Complexo Barris e CENFLAG RMS ........... (Card PCBA) em branco
  Interior
    Unidades prisionais - total de internos . CPANG+CPBA+CPBR+CPEU+CPFS+CPIR+CPIT+CPJE
                                              +CPJU+CPPA+CPSE+CPTF+CPVA+CPVC+PRAC
    capacidade e nº de conjuntos ............ repetem o último lançamento
    delegacias (total / com audiência) ...... (Card PCBA) em branco
  Fora das contas: CPFE (feminino), HCT, CMP, UED.

Uso:  python preencher_fluxo_seap.py [pasta_dos_pdfs]
Código de saída: 0 = nada novo   3 = lançou   1 = erro
"""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from baixar_relatorio_seap import _na_rede  # X: ou \\tuba\Coapi (outra máquina)

PASTA_PDF_PADRAO = _na_rede(r"X:\COAPI 2\2026\20. SISTEMA PRISIONAL\SEAP\RELATÓRIOS  ESTATÍSTICOS")
USUARIO = "automático (relatório SEAP)"

UNIDADES_MATA_ESCURA = ("PLB", "CAE", "CLC", "CPLF", "CPMS", "CPSA", "CPSF", "PS")
UNIDADES_COP = ("COP",)
UNIDADES_INTERIOR = ("CPANG", "CPBA", "CPBR", "CPEU", "CPFS", "CPIR", "CPIT", "CPJE",
                     "CPJU", "CPPA", "CPSE", "CPTF", "CPVA", "CPVC", "PRAC")
UNIDADES_FORA = ("CPFE", "HCT", "CMP", "UED")
TODAS = UNIDADES_MATA_ESCURA + UNIDADES_COP + UNIDADES_INTERIOR + UNIDADES_FORA

MESES = {"janeiro": 1, "fevereiro": 2, "marco": 3, "março": 3, "abril": 4, "maio": 5, "junho": 6,
         "julho": 7, "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12}
# por linha: 17 colunas de regime + Subtotal, Total, Cap. Nominal, Cap. Real, Exced.
N_COLUNAS = 22
COL_SUBTOTAL = 17
COL_TOTAL = 18
# Coluna usada em cada gráfico: TOTAL nos dois (bateu com os lançamentos
# anteriores). Em 02/12/2026 o Interior chegou a ir para o Subtotal e o
# usuário desfez no mesmo dia: "o correto é o total mesmo".
COLUNA_SSA = "total"
COLUNA_INTERIOR = "total"
MARCA_AUTOMATICO = "lançamento automático"


def ler_relatorio(caminho):
    """-> (data ISO do relatório, {sigla: {"total": n, "sub": n}}). Erro se o layout não bater."""
    import pymupdf
    with pymupdf.open(caminho) as doc:
        texto = doc[0].get_text()
    m = re.search(r"(\d{1,2}) de ([a-zç]+) de (\d{4})", texto, flags=re.I)
    if not m or m.group(2).lower() not in MESES:
        raise ValueError("data do relatório não encontrada")
    data = f"{m.group(3)}-{MESES[m.group(2).lower()]:02d}-{int(m.group(1)):02d}"
    ini, fim = texto.find("\n1\n"), texto.find("\nTOTAL")
    if ini < 0 or fim < 0:
        raise ValueError("tabela de unidades não encontrada")
    toks = texto[ini:fim].split()
    totais, i = {}, 0
    while i < len(toks):
        if toks[i].isdigit() and i + 1 < len(toks) and re.fullmatch(r"[A-Z]{2,6}", toks[i + 1]):
            nums = toks[i + 2:i + 2 + N_COLUNAS]
            if len(nums) < N_COLUNAS or not all(re.fullmatch(r"-?\d+", n) for n in nums):
                raise ValueError(f"linha da unidade {toks[i + 1]} incompleta")
            totais[toks[i + 1]] = {"total": int(nums[COL_TOTAL]), "sub": int(nums[COL_SUBTOTAL])}
            i += 2 + N_COLUNAS
        else:
            i += 1
    # confere as duas colunas com a linha TOTAL do próprio relatório
    resto = texto[fim:].split()
    for col, pos in (("total", COL_TOTAL), ("sub", COL_SUBTOTAL)):
        tok = resto[1 + pos] if len(resto) > 1 + pos else ""
        if tok.isdigit():
            soma = sum(v[col] for v in totais.values())
            if soma != int(tok):
                raise ValueError(f"soma das unidades ({soma}) diferente da linha TOTAL ({tok}) na coluna {col}")
    faltam = [u for u in TODAS if u not in totais]
    if faltam:
        raise ValueError("unidades ausentes no relatório: " + ", ".join(faltam))
    novas = [u for u in totais if u not in TODAS]
    if novas:
        raise ValueError("unidades novas no relatório (regra precisa ser revista): " + ", ".join(novas))
    return data, totais


def _br(iso):
    return f"{iso[8:10]}/{iso[5:7]}/{iso[:4]}"


def processar(pasta_pdf=None):
    """-> (código, mensagem)."""
    pasta_pdf = pasta_pdf or os.environ.get("CGAPE_SEAP_PASTA") or PASTA_PDF_PADRAO
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import sistema_prisional as sp

    if not os.path.isdir(pasta_pdf):
        return 1, f"pasta dos relatórios inacessível: {pasta_pdf}"
    try:
        dados = sp._carregar_dados()
    except Exception as exc:
        return 1, f"cadastro do Sistema Prisional inacessível: {exc}"
    ult_ssa = max((r["data"] for r in dados.get("ssa", [])), default="")
    ult_int = max((r["data"] for r in dados.get("interior", [])), default="")

    relatorios, erros = {}, []
    for nome in sorted(os.listdir(pasta_pdf)):
        if not nome.lower().endswith(".pdf"):
            continue
        try:
            data, totais = ler_relatorio(os.path.join(pasta_pdf, nome))
        except Exception as exc:
            # só importa o erro de relatórios que ainda seriam lançados
            m = re.search(r"(\d{2})-(\d{2})-(\d{4})", nome)
            if m and f"{m.group(3)}-{m.group(2)}-{m.group(1)}" > min(ult_ssa, ult_int):
                erros.append(f"{nome}: {exc}")
            continue
        relatorios.setdefault(data, totais)

    def soma(totais, siglas, col):
        return sum(totais[s][col] for s in siglas)

    def valores_ssa(totais, atuais=None):
        """Valores do lançamento de Salvador e RMS; os que não vêm da SEAP
        (Barris e CENFLAG, Card PCBA) ficam como estão (em branco no novo)."""
        atuais = atuais or {}
        vals = {}
        for u in dados.get("unidades", []):
            nome = sp._norm(u["nome"])
            if "MATA ESCURA" in nome:
                vals[u["nome"]] = soma(totais, UNIDADES_MATA_ESCURA, COLUNA_SSA)
            elif "COP" in nome.split() or "OBSERVACAO PENAL" in nome:
                vals[u["nome"]] = soma(totais, UNIDADES_COP, COLUNA_SSA)
            else:
                vals[u["nome"]] = atuais.get(u["nome"])
        return vals

    def auto(reg):
        return MARCA_AUTOMATICO in str(reg.get("fonte") or "")

    feitos = []
    for data in sorted(relatorios):
        totais = relatorios[data]
        fonte = f"Relatório site SEAP {_br(data)} ({MARCA_AUTOMATICO}) — Card PCBA pendente"
        atual = sp._carregar_dados()
        ssa_existente = next((x for x in atual.get("ssa", []) if x["data"] == data), None)
        int_existente = next((x for x in atual.get("interior", []) if x["data"] == data), None)

        # --- Salvador e RMS: novo, ou correção de um automático que ficou diferente da regra
        if ssa_existente is None and data > ult_ssa:
            r = sp.salvar_ssa({"data": data, "valores": valores_ssa(totais), "fonte": fonte, "obs": ""},
                              None, None, USUARIO)
            (feitos if r.get("ok") else erros).append(
                f"Salvador/RMS {_br(data)}" + ("" if r.get("ok") else f": {r.get('erro')}"))
        elif ssa_existente is not None and auto(ssa_existente):
            novos = valores_ssa(totais, ssa_existente.get("valores"))
            if novos != ssa_existente.get("valores"):
                reg = dict(ssa_existente, valores=novos)
                r = sp.salvar_ssa(reg, data, None, USUARIO)
                (feitos if r.get("ok") else erros).append(
                    f"Salvador/RMS {_br(data)} (recalculado)" + ("" if r.get("ok") else f": {r.get('erro')}"))

        # --- Interior
        internos = soma(totais, UNIDADES_INTERIOR, COLUNA_INTERIOR)
        if int_existente is None and data > ult_int:
            anteriores = sorted((x for x in atual.get("interior", []) if x["data"] < data), key=lambda x: x["data"])
            cap = next((x["up_capacidade"] for x in reversed(anteriores) if x.get("up_capacidade") is not None), None)
            conj = next((x["up_conjuntos"] for x in reversed(anteriores) if x.get("up_conjuntos") is not None), None)
            reg = {"data": data, "del_total": None, "del_aud": None, "up_internos": internos,
                   "up_capacidade": cap, "up_conjuntos": conj, "fonte": fonte, "obs": ""}
            r = sp.salvar_interior(reg, None, None, USUARIO)
            (feitos if r.get("ok") else erros).append(
                f"Interior {_br(data)}" + ("" if r.get("ok") else f": {r.get('erro')}"))
        elif int_existente is not None and auto(int_existente) and int_existente.get("up_internos") != internos:
            reg = dict(int_existente, up_internos=internos)
            r = sp.salvar_interior(reg, data, None, USUARIO)
            (feitos if r.get("ok") else erros).append(
                f"Interior {_br(data)} (recalculado: {int_existente.get('up_internos')} → {internos})"
                + ("" if r.get("ok") else f": {r.get('erro')}"))

    if feitos:
        return 3, "Gráfico de Fluxo — lançado(s): " + ", ".join(feitos) + (" | erros: " + "; ".join(erros) if erros else "")
    if erros:
        return 1, "Gráfico de Fluxo — erro: " + "; ".join(erros)
    return 0, "Gráfico de Fluxo — nada novo para lançar."


if __name__ == "__main__":
    codigo, msg = processar(sys.argv[1] if len(sys.argv) > 1 else None)
    print(msg)
    sys.exit(codigo)

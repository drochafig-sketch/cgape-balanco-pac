"""Baixa o Relatório Diário (dados estatísticos) da SEAP — 01/12/2026.

A página https://www.ba.gov.br/seap/publicacoes/dadosestatisticos mostra o
PDF mais recente com um link direto (ex.:
/seap/sites/site-seap/files/2026-11/RELATORIO-29-11-2026.pdf). Este script lê
a página, pega TODOS os links de PDF dela e grava na pasta de relatórios os
que ainda não existem lá, com o mesmo nome do site.

"Já existe" é decidido pela DATA no nome (dd-mm-aaaa): a pasta tem arquivos
salvos à mão com outros nomes ("RELATÓRIO 17-09-2026.pdf"), que não devem ser
baixados de novo. Sem data no nome, compara o nome do arquivo.

Uso:  python baixar_relatorio_seap.py [pasta_destino]
      (variável CGAPE_SEAP_PASTA também troca a pasta)
Código de saída (lido pelo VIGIAR_GITHUB.ps1):
      0 = nada novo   3 = baixou relatório(s)   1 = erro (rede, site, pasta)
Só biblioteca padrão — roda no Python da .venv sem instalar nada.
"""
import os
import re
import sys
import urllib.parse
import urllib.request

PAGINA = "https://www.ba.gov.br/seap/publicacoes/dadosestatisticos"


def _na_rede(caminho):
    r"""X:\... -> \\tuba\Coapi\... quando o X: não existe (outra máquina) — 02/12/2026."""
    if caminho[:2].upper() != "X:" or os.path.exists(caminho):
        return caminho
    unc = "\\\\tuba\\Coapi" + caminho[2:]
    return unc if os.path.exists(unc) else caminho


PASTA_PADRAO = _na_rede(r"X:\COAPI 2\2026\20. SISTEMA PRISIONAL\SEAP\RELATÓRIOS  ESTATÍSTICOS")
AGENTE = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
TEMPO_LIMITE = 60
RE_DATA = re.compile(r"(\d{2})-(\d{2})-(\d{4})")


def _baixar(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": AGENTE})
    with urllib.request.urlopen(req, timeout=TEMPO_LIMITE) as r:
        return r.read()


def links_pdf(html: str) -> list[str]:
    """URLs absolutas dos PDFs da página, sem repetir, na ordem em que aparecem."""
    vistos, saida = set(), []
    for href in re.findall(r'href="([^"]+?\.pdf)(?:\?[^"]*)?"', html, flags=re.I):
        url = urllib.parse.urljoin(PAGINA, href)
        if url not in vistos:
            vistos.add(url)
            saida.append(url)
    return saida


def _chave(nome: str) -> str:
    m = RE_DATA.search(nome)
    return "-".join(m.groups()) if m else nome.lower()


def main() -> int:
    pasta = (sys.argv[1] if len(sys.argv) > 1 else None) or os.environ.get("CGAPE_SEAP_PASTA") or PASTA_PADRAO
    if not os.path.isdir(pasta):
        print(f"Pasta de destino inacessível: {pasta}")
        return 1
    try:
        html = _baixar(PAGINA).decode("utf-8", "replace")
    except Exception as exc:
        print(f"Não consegui abrir a página da SEAP: {exc}")
        return 1
    urls = links_pdf(html)
    if not urls:
        print("Nenhum PDF encontrado na página da SEAP (o site pode ter mudado).")
        return 1

    existentes = {_chave(f) for f in os.listdir(pasta) if f.lower().endswith(".pdf")}
    baixados, erros = [], []
    for url in urls:
        nome = urllib.parse.unquote(os.path.basename(urllib.parse.urlparse(url).path))
        if _chave(nome) in existentes:
            continue
        try:
            dados = _baixar(url)
        except Exception as exc:
            erros.append(f"{nome}: {exc}")
            continue
        if not dados.startswith(b"%PDF"):
            erros.append(f"{nome}: o site não devolveu um PDF")
            continue
        destino = os.path.join(pasta, nome)
        tmp = destino + ".baixando"
        with open(tmp, "wb") as f:
            f.write(dados)
        os.replace(tmp, destino)
        existentes.add(_chave(nome))
        baixados.append(nome)

    if baixados:
        print("Baixado(s): " + ", ".join(baixados) + (" | erros: " + "; ".join(erros) if erros else ""))
        return 3
    if erros:
        print("Erro ao baixar: " + "; ".join(erros))
        return 1
    print("Nenhum relatório novo (o mais recente do site já está na pasta).")
    return 0


def main_com_lancamentos() -> int:
    """Baixa o relatório e, em seguida (02/12/2026), lança no GRÁFICO DE
    FLUXO os relatórios ainda não lançados (preencher_fluxo_seap.py) — roda
    mesmo se o download falhar, pra pegar PDFs já na pasta. Código: 3 se
    baixou ou lançou algo; 1 se algum dos dois deu erro; 0 se nada novo."""
    cod_download = main()
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import preencher_fluxo_seap
        cod_fluxo, msg = preencher_fluxo_seap.processar()
    except Exception as exc:
        cod_fluxo, msg = 1, f"Gráfico de Fluxo — erro: {exc}"
    if cod_fluxo != 0:
        print(msg)
    if 3 in (cod_download, cod_fluxo):
        return 3
    return 1 if 1 in (cod_download, cod_fluxo) else 0


if __name__ == "__main__":
    sys.exit(main_com_lancamentos())

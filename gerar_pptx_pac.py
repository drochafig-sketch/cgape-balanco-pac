# -*- coding: utf-8 -*-
"""Gera o PPTX de Análise Financeira do PAC para apresentação ao Governo Federal.

Reexecutável: lê a base atual (importa "CGAPE - BALANÇO PAC.py" como módulo,
igual ao servidor_web.py) e recalcula todos os números — quando a planilha
for atualizada, basta rodar este script de novo.

Dois jeitos de usar:
  1. Linha de comando: "python gerar_pptx_pac.py" — carrega a base do zero
     (bootstrap próprio, igual ao servidor_web.py) e salva os dois arquivos
     nesta pasta.
  2. Chamado pelo botão "ANÁLISE FINANCEIRA (PPTX)" do próprio painel (ver
     _construir_pptx_analise_financeira_bytes em "CGAPE - BALANÇO PAC.py"):
     quem chama já tem o módulo carregado (sem reler a planilha de novo) e
     passa a referência via configurar(pac_ja_carregado) antes de chamar
     gerar_pptx_bytes(df).

Escopo e definições decididas com o usuário em 01/11/2026 (ver conversa):
  - INVESTIMENTO/CONTRATADO/A CONTRATAR seguem a mesma regra "ajustada" já
    usada no resto do app (ver _serie_investimento_ajustado no .py original):
    Valor Contratado substitui os 4 componentes quando preenchido, pra não
    contar o mesmo dinheiro duas vezes.
  - FINANCIAMENTO é tratado como parcela ESTADUAL (junto com Contrapartida/
    Complementar) — decisão do usuário (atualizada em 02/11/2026; antes era
    Federal), não é um fato da base (a planilha não diferencia dívida do
    Estado com aval federal de financiamento federal direto).
  - Sem dado de desembolso/liberação/empenho na base: os slides NÃO fazem
    nenhuma promessa de "execução financeira" além de Contratado x A
    Contratar x Detalhamento por fonte.
  - Sem cronograma anual confiável (só 30-35% das ações têm data prevista):
    o slide de "necessidade por ano" foi removido deste escopo.
  - "Não discriminado" (contratado sem detalhamento por fonte) aparece como
    categoria própria, não é estimado nem redistribuído.
Saída: ANALISE_FINANCEIRA_PAC.pptx e APOIO_ANALISE_FINANCEIRA_PAC.xlsx, na
mesma pasta deste script.
"""
import base64
import importlib.util
import io
import json
import math
import os
import re
import sys
import threading
import unicodedata

import progresso

import pandas as pd
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

import agrupamentos
import conversoes
import chave_periodo
import dica_objetos
import ficha_pdf
import identidade_visual as iv
import interface_mobile
import relogio

# ---------------------------------------------------------------------------
# Referência ao módulo "CGAPE - BALANÇO PAC.py" já carregado (col_valor_
# contratado, df_original, _campos_alerta_qualidade etc.) — None até alguém
# chamar configurar(). Fica só numa variável de módulo (em vez de passada
# explicitamente por parâmetro em cada função) pra não precisar reescrever a
# assinatura de toda função que já usa "pac.xxx" só por causa disso.
# ---------------------------------------------------------------------------
# No .exe (PyInstaller --onefile), __file__ aponta pra pasta TEMPORÁRIA onde
# o executável se descompacta, não pra pasta dele — a "APRESENTAÇÃO - CGAPE"
# (páginas do Canva) e o resto dos arquivos de apoio ficam AO LADO do .exe,
# mesmo critério do PASTA_BASE do script principal. Sem isso, o .exe não
# achava as páginas do Canva (bug corrigido em 09/11/2026).
if getattr(sys, "frozen", False):
    PASTA_BASE = os.path.dirname(os.path.abspath(sys.executable))
else:
    PASTA_BASE = os.path.dirname(os.path.abspath(__file__))
if os.path.isdir(os.environ.get("CGAPE_PASTA") or ""):  # ver "ABRIR CGAPE - BALANCO PAC.vbs"
    PASTA_BASE = os.environ["CGAPE_PASTA"]
pac = None


def configurar(pac_ja_carregado):
    # Usado pelo botão do painel (_construir_pptx_analise_financeira_bytes em
    # "CGAPE - BALANÇO PAC.py"): injeta o módulo que JÁ está rodando (com a
    # planilha já lida em memória), em vez de recarregar tudo do zero — ver
    # bootstrap próprio em main(), usado só no modo linha de comando.
    global pac
    pac = pac_ja_carregado

# ---------------------------------------------------------------------------
# Identidade visual — fonte única em identidade_visual.py (este arquivo É a
# referência que o resto do projeto segue; pedido do usuário em 14/11/2026
# foi só parar de repetir os hex aqui também e apontar pro mesmo lugar).
# Nomes antigos mantidos como aliases pra não mexer no resto do arquivo.
# ---------------------------------------------------------------------------
NAVY = iv.NAVY
AZUL = iv.AZUL
VERDE = iv.VERDE
LARANJA = iv.LARANJA
VERMELHO = iv.VERMELHO
TEAL = iv.TEAL

# Link do design/mockup no Canva — mostrado no rodapé de cada slide do HTML,
# à esquerda da numeração de página (pedido do usuário em 08/11/2026).
LINK_CANVA = "https://sea-lion-m85670.my.canva.site/"

# Páginas extras do HTML com as páginas do site do Canva exportadas como
# imagem (o Canva bloqueia ser embutido via iframe — tentativa anterior
# abandonada em 08/11/2026), uma por arquivo nesta pasta, pra poder
# intercalar com as seções do dash no painel de seleção/ordenação. O nome
# do arquivo é o número da página no Canva (ex.: "12.jpg"), não
# necessariamente sequencial, pois nem toda página precisa ser exportada.
# Não existe no catálogo do PPTX (SLIDES_APRESENTACAO) — pedido do usuário
# em 08/11/2026.
PASTA_SLIDES_CANVA = os.path.join(PASTA_BASE, "APRESENTAÇÃO - CGAPE")
_RE_ARQUIVO_SLIDE_CANVA = re.compile(r"^(.+)\.(jpe?g|png)$", re.IGNORECASE)


def _chave_canva(numero):
    return f"CANVA_{numero}"


def _id_pagina_canva(base_nome):
    """Número da página (int) quando o arquivo se chama só com o número
    ("12.png"); senão, o nome sem acento/espaços ("AEROPORTO_BARREIRAS") —
    imagens com nome (ex.: "AEROPORTO BARREIRAS.PNG") também viram slide,
    pedido do usuário em 16/11/2026."""
    if base_nome.strip().isdigit():
        return int(base_nome.strip())
    s = unicodedata.normalize("NFKD", base_nome)
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    return re.sub(r"[^A-Z0-9]+", "_", s).strip("_") or "SEM_NOME"


def _titulo_canva(numero, nome_arquivo):
    if isinstance(numero, int):
        return f"Canva — página {numero}"
    return os.path.splitext(nome_arquivo)[0].strip()


def _paginas_canva_disponiveis():
    """[(id, nome do arquivo)] na ordem do NÚMERO no início do nome do
    arquivo ("1.png", "2 AVALIAÇÃO.png", ..., "10 CONVIVE.png" — 10 depois
    de 9, não depois de 1), pedido do usuário em 23/11/2026; antes, as
    imagens com nome iam em ordem alfabética ("10..." antes de "2...").
    Mesmo número: só número primeiro, depois pelo nome; sem número no
    começo: no fim, em ordem alfabética."""
    if not os.path.isdir(PASTA_SLIDES_CANVA):
        return []
    paginas, vistos = [], set()
    for nome in os.listdir(PASTA_SLIDES_CANVA):
        m = _RE_ARQUIVO_SLIDE_CANVA.match(nome)
        if not m:
            continue
        id_pagina = _id_pagina_canva(m.group(1))
        if id_pagina in vistos:   # "12.jpg" e "12.png": fica só um
            continue
        vistos.add(id_pagina)
        paginas.append((id_pagina, nome))
    def ordem(p):
        id_pagina, nome = p
        if isinstance(id_pagina, int):
            return (0, id_pagina, 0, "")
        numero = re.match(r"\s*(\d+)", nome)
        if numero:
            return (0, int(numero.group(1)), 1, id_pagina)
        return (1, 0, 0, id_pagina)
    paginas.sort(key=ordem)
    return paginas


def _data_uri_imagem(caminho):
    # Reduz/recomprime antes de embutir em base64 — o Canva exporta em
    # qualidade alta (1920x1080, até ~1,8 MB por página), o que deixaria o
    # HTML pesado demais pra compartilhar; se o Pillow não conseguir abrir
    # por algum motivo, usa o arquivo original sem mexer.
    with open(caminho, "rb") as f:
        dados_originais = f.read()
    mime = "image/png" if caminho.lower().endswith(".png") else "image/jpeg"
    dados = dados_originais
    try:
        from PIL import Image
        imagem = Image.open(io.BytesIO(dados_originais))
        if imagem.width > 1600:
            nova_altura = round(imagem.height * 1600 / imagem.width)
            imagem = imagem.resize((1600, nova_altura), Image.LANCZOS)
        buffer = io.BytesIO()
        imagem.convert("RGB").save(buffer, format="JPEG", quality=82, optimize=True)
        dados = buffer.getvalue()
        mime = "image/jpeg"
    except Exception as exc:
        from registro import avisar_uma_vez
        avisar_uma_vez("pptx-imagem", "Imagem da apresentação não reduzida (vai no tamanho original): %s", exc)
    return f"data:{mime};base64,{base64.b64encode(dados).decode('ascii')}"
CINZA_TEXTO = iv.CINZA_TEXTO
CINZA_CLARO = iv.CINZA_CLARO
CINZA_BORDA = iv.CINZA_BORDA
BRANCO = iv.BRANCO
AZUL_CLARO_TEXTO = iv.AZUL_CLARO_TEXTO
AZUL_CLARO_MARCA = iv.AZUL_CLARO_MARCA
PENDENCIA_FUNDO = iv.PENDENCIA_FUNDO

COR_OGU = AZUL
COR_FINANCIAMENTO = TEAL
COR_ESTADUAL = LARANJA
COR_NAO_DISCRIMINADO = iv.COR_NAO_DISCRIMINADO
# Variações "A CONTRATAR" (mesma família, mais claras) — ficam com o mesmo
# valor do "cheio" até _sincronizar_cores_com_painel() rodar (ver abaixo).
COR_OGU_CLARO = AZUL
COR_FINANCIAMENTO_CLARO = TEAL
COR_ESTADUAL_CLARO = LARANJA

FONTE = "Roboto"

# Canvas: igual ao "APRESENTAÇÃO - CGAPE.pptx" já existente (20 x 11,25 pol,
# 16:9) — decisão do usuário, pra colar sem reescalar dentro do deck atual.
LARGURA_IN = 20.0
ALTURA_IN = 11.25


def pol(valor):
    return Emu(int(valor * 914400))


def cor(hexstr):
    return RGBColor.from_string(hexstr)


# ---------------------------------------------------------------------------
# Formatação de valores (regras do pedido: Mil/Mi/Bi, 1 casa, vírgula)
# ---------------------------------------------------------------------------
def _unidades_moeda():
    """(bilhão, milhão, mil). No HTML da apresentação: BI / MI / mil
    (pedido do usuário em 13/11/2026); no PPTX continua Bi / Mi / Mil."""
    if getattr(_CTX_HTML, "registro", None) is not None:
        return "BI", "MI", "mil"
    return "Bi", "Mi", "Mil"


def abreviar_moeda(valor):
    valor = float(valor)
    sinal = "-" if valor < 0 else ""
    valor = abs(valor)
    u_bi, u_mi, u_mil = _unidades_moeda()
    if valor >= 1e9:
        texto = f"{valor / 1e9:.1f}".replace(".", ",") + " " + u_bi
    elif valor >= 1e6:
        texto = f"{valor / 1e6:.1f}".replace(".", ",") + " " + u_mi
    elif valor >= 1e3:
        texto = f"{valor / 1e3:.1f}".replace(".", ",") + " " + u_mil
    else:
        texto = f"{valor:.0f}"
        if texto == "0":  # pedido do usuário em 04/11/2026: valor zerado aparece como "-"
            return "-"
    return f"{sinal}R$ {texto}"


def pct(parte, total):
    if not total:
        return "0,0%"
    # O "+ 0.0" evita o "-0,0%" quando a parte é zero e o total é negativo.
    return f"{round(parte / total * 100, 1) + 0.0:.1f}".replace(".", ",") + "%"


# ---------------------------------------------------------------------------
# Recorte (filtros do painel) — pedido do usuário em 03/11/2026: a
# apresentação segue os filtros ativos no painel, igual ao relatório PDF.
# Quando há filtro, o rodapé de cada slide diz qual é, pra um recorte nunca
# ser lido como a carteira inteira. Mesmas chaves de _filtrar_dataframe.
# ---------------------------------------------------------------------------
ROTULOS_FILTROS = [
    ("GESTAO", "Gestão"), ("EIXO", "Eixo"), ("STATUS", "Status"), ("FASE", "Fase"),
    ("ORGAO", "Órgão"), ("EXECUTOR", "Executor"), ("OBJETO", "Objeto"), ("MUNICIPIO", "Município"),
    ("FONTE", "Fonte"), ("CLAUSULA_SUSPENSIVA", "Cláusula suspensiva"),
    ("TERMO_COMPROMISSO", "Termo de compromisso"), ("OBRA_NAO_INICIADA", "Obra não iniciada"),
    ("DATAS_CONCLUSAO_FASE", "Conclusão da fase"), ("DATAS_VIGENCIA", "Vigência"),
    ("DATAS_CONCLUSAO_ATUAL", "Conclusão atual"),
]


def descrever_filtros(filtros, limite=150):
    if not filtros:
        return ""
    partes = []
    for chave, rotulo in ROTULOS_FILTROS:
        valores = filtros.get(chave) or []
        if not valores:
            continue
        if chave.startswith("DATAS_"):
            partes.append(f"{rotulo}: {len(valores)} data(s)")
        elif len(valores) <= 3:
            partes.append(f"{rotulo}: {', '.join(str(v) for v in valores)}")
        else:
            partes.append(f"{rotulo}: {len(valores)} selecionados")
    texto = "; ".join(partes)
    return texto if len(texto) <= limite else texto[:limite - 1].rstrip() + "…"


# ---------------------------------------------------------------------------
# Helpers de desenho (formas nativas — nada de gráfico OOXML, por causa da
# compatibilidade com a importação no Canva)
# ---------------------------------------------------------------------------
def add_rect(slide, x, y, w, h, fill=None, line=None, arredondado=False, line_w=None):
    forma = MSO_SHAPE.ROUNDED_RECTANGLE if arredondado else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(forma, pol(x), pol(y), pol(w), pol(h))
    if arredondado:
        try:
            shp.adjustments[0] = 0.06
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = cor(fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = cor(line)
        shp.line.width = Pt(line_w or 1)
    shp.shadow.inherit = False
    return shp


def add_text(slide, x, y, w, h, texto, tam, cor_hex, negrito=False, alinhar=PP_ALIGN.LEFT,
             fonte=FONTE, ancorar=MSO_ANCHOR.TOP, espaco_linha=None):
    caixa = slide.shapes.add_textbox(pol(x), pol(y), pol(w), pol(h))
    tf = caixa.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = ancorar
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    linhas = texto.split("\n")
    for i, linha in enumerate(linhas):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = alinhar
        if espaco_linha:
            p.line_spacing = espaco_linha
        run = p.add_run()
        run.text = linha
        run.font.size = Pt(tam)
        run.font.bold = negrito
        run.font.name = fonte
        run.font.color.rgb = cor(cor_hex)
    return caixa


def add_tag_estimativa(slide, x, y, texto="ESTIMATIVA"):
    add_rect(slide, x, y, 1.1, 0.26, fill=CINZA_CLARO, line=CINZA_BORDA, arredondado=True, line_w=0.75)
    add_text(slide, x, y + 0.02, 1.1, 0.22, texto, 9, CINZA_TEXTO, negrito=True,
              alinhar=PP_ALIGN.CENTER, ancorar=MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------------------
# Slide base: cabeçalho navy + rodapé — igual em todo slide
# ---------------------------------------------------------------------------
def texto_base_atualizada():
    # Linha "Base atualizada em" logo abaixo de "COORDENAÇÃO..." no cabeçalho
    # do PPTX e do HTML (pedido do usuário em 09/11/2026). Data/hora de
    # pac.ultima_atualizacao: o "Modificado em" que o Excel grava na própria
    # planilha ao salvar (não a data do arquivo no disco) — a mesma usada no PDF.
    data = getattr(pac, "ultima_atualizacao", None)
    if data is None:
        return ""
    return f"Base atualizada em: {data.strftime('%d/%m/%Y')} às {data.strftime('%Hh%M')}"


def novo_slide(prs, tema):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # layout em branco
    # numeração sequencial: depende de quais slides foram escolhidos no painel
    prs._pagina_atual += 1
    pagina, total_paginas = prs._pagina_atual, prs._total_paginas

    # fundo branco explícito
    add_rect(slide, 0, 0, LARGURA_IN, ALTURA_IN, fill=BRANCO)

    # faixa do cabeçalho
    add_rect(slide, 0, 0, LARGURA_IN, 1.1, fill=NAVY)
    # Título e subtítulo subiram um pouco pra caber a linha "Base atualizada
    # em" dentro da mesma faixa de 1,1" — o conteúdo dos slides não se mexe.
    add_text(slide, 0.56, 0.1, 12.5, 0.5, f"PAC - {tema}", 26, BRANCO, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    add_text(slide, 0.56, 0.6, 12.5, 0.24, "COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS",
              12, AZUL_CLARO_TEXTO, negrito=True)
    base_atualizada = texto_base_atualizada()
    if base_atualizada:
        add_text(slide, 0.56, 0.84, 12.5, 0.2, base_atualizada, 10, AZUL_CLARO_TEXTO)
    add_text(slide, LARGURA_IN - 5.0, 0.18, 4.44, 0.35, "GOVERNO DO ESTADO DA BAHIA", 15,
              AZUL_CLARO_MARCA, negrito=True, alinhar=PP_ALIGN.RIGHT)
    add_text(slide, LARGURA_IN - 5.0, 0.56, 4.44, 0.35, "CASA CIVIL", 15, AZUL_CLARO_MARCA,
              negrito=True, alinhar=PP_ALIGN.RIGHT)

    # rodapé (+ recorte, quando a apresentação foi gerada com filtros —
    # guardado no próprio prs por montar_apresentacao)
    recorte = getattr(prs, "_recorte_pac", "")
    add_text(slide, 0.56, ALTURA_IN - 0.42, 16.5, 0.3,
              f"Fonte: {os.path.basename(pac.CAMINHO_PLANILHA) if hasattr(pac, 'CAMINHO_PLANILHA') else 'PANORAMA - PAC ORIGINAL - PAC SELEÇÕES - 2026'} · "
              f"posição em {pac.ultima_atualizacao.strftime('%m/%Y') if hasattr(pac, 'ultima_atualizacao') else relogio.hoje_bahia().strftime('%m/%Y')}"
              + (f" · Filtros: {recorte}" if recorte else ""),
              10, CINZA_TEXTO)
    add_text(slide, LARGURA_IN - 2.0, ALTURA_IN - 0.42, 1.44, 0.3, f"{pagina}/{total_paginas}", 10,
              CINZA_TEXTO, negrito=True, alinhar=PP_ALIGN.RIGHT)

    return slide


def add_pendencia_tag(slide, x, y, w=1.8, h=0.4):
    add_rect(slide, x, y, w, h, fill=PENDENCIA_FUNDO, line=VERMELHO, arredondado=True, line_w=1.25)
    add_text(slide, x, y, w, h, "⚠ PENDÊNCIA", 13, VERMELHO, negrito=True, alinhar=PP_ALIGN.CENTER,
              ancorar=MSO_ANCHOR.MIDDLE)


def barra_horizontal(slide, x, y, largura_max, altura, rotulo, valor, total, cor_barra, largura_rotulo=4.2,
                      tam_rotulo=16, largura_valor=2.9, tam_valor=16):
    # Tudo (rótulo + barra + valor) precisa caber dentro de largura_max, a
    # partir de x — senão o rótulo de valor estoura a borda do slide.
    # Tamanhos de fonte grandes de propósito: o canvas é 20x11,25 pol (bem
    # maior que o 13,33x7,5 padrão) — um corpo de texto "normal" de
    # apresentação (11-13pt) fica minúsculo nessa escala.
    fracao = (valor / total) if total else 0
    add_text(slide, x, y, largura_rotulo, altura, rotulo, tam_rotulo, NAVY, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    x_barra = x + largura_rotulo + 0.2
    largura_disponivel = largura_max - largura_rotulo - 0.2 - largura_valor - 0.15
    add_rect(slide, x_barra, y + altura * 0.18, largura_disponivel, altura * 0.64, fill=CINZA_CLARO)
    if fracao > 0:
        add_rect(slide, x_barra, y + altura * 0.18, max(largura_disponivel * fracao, 0.05), altura * 0.64,
                  fill=cor_barra)
    add_text(slide, x_barra + largura_disponivel + 0.15, y, largura_valor, altura,
              f"{abreviar_moeda(valor)}  ({pct(valor, total)})", tam_valor, NAVY, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)


def tabela_nativa(slide, x, y, w, h, cabecalho, linhas, larguras=None, tam_fonte=12,
                   linha_bold_indices=None, cor_cabecalho=NAVY):
    linha_bold_indices = linha_bold_indices or set()
    n_linhas = len(linhas) + 1
    n_cols = len(cabecalho)
    shp = slide.shapes.add_table(n_linhas, n_cols, pol(x), pol(y), pol(w), pol(h))
    tbl = shp.table
    if larguras:
        for i, lw in enumerate(larguras):
            tbl.columns[i].width = pol(lw)
    # cabeçalho
    for j, titulo in enumerate(cabecalho):
        celula = tbl.cell(0, j)
        celula.fill.solid()
        celula.fill.fore_color.rgb = cor(cor_cabecalho)
        celula.margin_left = Pt(6)
        celula.margin_right = Pt(6)
        tf = celula.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = titulo
        run.font.size = Pt(tam_fonte)
        run.font.bold = True
        run.font.name = FONTE
        run.font.color.rgb = cor(BRANCO)
    # linhas
    for i, linha in enumerate(linhas):
        zebra = (i % 2 == 1)
        negrito_linha = i in linha_bold_indices
        for j, valor_cel in enumerate(linha):
            celula = tbl.cell(i + 1, j)
            celula.fill.solid()
            celula.fill.fore_color.rgb = cor(CINZA_CLARO if zebra else BRANCO)
            celula.margin_left = Pt(6)
            celula.margin_right = Pt(6)
            tf = celula.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = str(valor_cel)
            run.font.size = Pt(tam_fonte)
            run.font.bold = negrito_linha
            run.font.name = FONTE
            run.font.color.rgb = cor(NAVY)
    return shp


# ---------------------------------------------------------------------------
# Cores — decisão do usuário em 02/11/2026: a apresentação deixa de ter
# identidade própria para OGU/Financiamento/Estadual e passa a usar
# exatamente os mesmos tons do painel/PDF (pac.TONS_FINANCEIRO), pra não
# existir uma "cor da apresentação" diferente da "cor do painel" pra Apoiado,
# Financiamento e Recurso Estadual. Só pode rodar depois de configurar(pac).
# ---------------------------------------------------------------------------
def _sincronizar_cores_com_painel():
    global COR_OGU, COR_FINANCIAMENTO, COR_ESTADUAL, COR_NAO_DISCRIMINADO
    global COR_OGU_CLARO, COR_FINANCIAMENTO_CLARO, COR_ESTADUAL_CLARO
    tons = pac.TONS_FINANCEIRO
    COR_OGU = tons["apoiado"]["contratado"].lstrip("#")
    COR_OGU_CLARO = tons["apoiado"]["aContratar"].lstrip("#")
    COR_FINANCIAMENTO = tons["financiamento"]["contratado"].lstrip("#")
    COR_FINANCIAMENTO_CLARO = tons["financiamento"]["aContratar"].lstrip("#")
    COR_ESTADUAL = tons["estadual"]["contratado"].lstrip("#")
    COR_ESTADUAL_CLARO = tons["estadual"]["aContratar"].lstrip("#")
    COR_NAO_DISCRIMINADO = tons["naoDiscriminado"].lstrip("#")


# ---------------------------------------------------------------------------
# Fases (slide "STATUS POR FASE E ORIGEM DO RECURSO") — valores da coluna
# FASE da base, na ordem do processo. Decisão do usuário em 03/11/2026:
# CONCLUÍDA entra como 4ª fase (sem ela o total de cada fonte não bate com o
# slide 2). Atualizado no mesmo dia: o tom da cor indica CONTRATADO (forte) x
# A CONTRATAR (claro), igual ao slide 2 — a fase é só o rótulo da linha.
# ---------------------------------------------------------------------------
FASES_ORIGEM = [
    ("SELECIONADA", "Selecionada"),
    ("LICITAÇÃO", "Licitação"),
    ("EXECUÇÃO DO OBJETO", "Execução do Objeto"),
    ("CONCLUÍDA", "Concluída"),
]


def rotulo_fase(fase):
    return dict(FASES_ORIGEM).get(fase, str(fase).title())


# Paleta cíclica para colorir cada município pelo semestre em que ele tem
# entregas previstas — reaproveita as cores já adotadas no resto do HTML
# (pedido do usuário em 12/11/2026, mesma régua de "respeitar as cores já
# adotadas" do gráfico de avanço).
_PALETA_SEMESTRES_MAPA = [AZUL, VERDE, LARANJA, TEAL, VERMELHO, "6A3D9A"]
_COR_MAPA_SEM_ENTREGA = "E0E0E0"

# Mapa de municípios beneficiados oculto no HTML do PAC — pedido do usuário
# em 15/11/2026. A função de geração (_mapa_entregas_municipios/
# _html_mapa_entregas) continua existindo, só não é chamada, pra poder ser
# religada depois sem reescrever nada.
PAC_HTML_MOSTRAR_MAPA_ENTREGAS = False


def _mapa_entregas_municipios(sub_exec, ordem_entrega, rotulos_entrega):
    # Mesma projeção equirretangular do mapa coroplético de investimentos do
    # painel (carregar_geojson_municipios/_bbox_projecao_municipios em
    # "CGAPE - BALANÇO PAC.py"), reaproveitada aqui só pra desenhar os
    # polígonos como SVG estático — sem precisar de nenhuma rota de API,
    # já que esta página é um HTML autônomo. Cada município ganha a cor do
    # semestre MAIS PRÓXIMO em que tem alguma entrega prevista (funciona
    # como legenda de "quando"); o tooltip (title do <polygon>) detalha a
    # quantidade em cada semestre — pedido do usuário em 12/11/2026.
    geojson_data = pac.carregar_geojson_municipios()
    if geojson_data is None or not ordem_entrega:
        return None

    por_municipio = {}
    for _, r in sub_exec.iterrows():
        norm = pac.remover_acentos(r["MUNICIPIO"]).strip().upper()
        if not norm:
            continue
        info = por_municipio.setdefault(norm, {
            "nome": str(r["MUNICIPIO"]).strip() or "Não informado",
            "total": 0, "investimento": 0.0, "por_semestre": {},
        })
        info["total"] += 1
        info["investimento"] += float(r["_INVESTIMENTO"])
        info["por_semestre"][r["_BUCKET"]] = info["por_semestre"].get(r["_BUCKET"], 0) + 1

    if not por_municipio:
        return None

    indice_ordem = {chave: i for i, chave in enumerate(ordem_entrega)}
    cor_por_bucket = {chave: _PALETA_SEMESTRES_MAPA[i % len(_PALETA_SEMESTRES_MAPA)]
                       for i, chave in enumerate(ordem_entrega)}
    for info in por_municipio.values():
        bucket_mais_proximo = min(info["por_semestre"], key=lambda c: indice_ordem[c])
        info["cor"] = cor_por_bucket[bucket_mais_proximo]

    minlon, minlat, maxlon, maxlat, correcao_x = pac._bbox_projecao_municipios(geojson_data["features"])
    largura_mapa = 560
    largura_bruta = (maxlon - minlon) * correcao_x
    altura_bruta = maxlat - minlat
    escala = largura_mapa / largura_bruta
    altura_mapa = altura_bruta * escala

    def projetar(lon, lat):
        x = (lon - minlon) * correcao_x * escala
        y = altura_mapa - (lat - minlat) * escala
        return x, y

    poligonos = []
    for feat in geojson_data["features"]:
        nome_feat = feat["properties"]["name"]
        norm_feat = pac.remover_acentos(nome_feat).strip().upper()
        info = por_municipio.get(norm_feat)
        cor = info["cor"] if info else _COR_MAPA_SEM_ENTREGA
        if info:
            titulo = f"{info['nome']} — {info['total']} entrega{'s' if info['total'] != 1 else ''}: " + "; ".join(
                f"{rotulos_entrega[chave]}: {qtd}" for chave, qtd in
                sorted(info["por_semestre"].items(), key=lambda par: indice_ordem.get(par[0], 999)))
        else:
            titulo = nome_feat
        for anel in feat["geometry"]["coordinates"]:
            pontos = " ".join(f"{x:.2f},{y:.2f}" for x, y in (projetar(lon, lat) for lon, lat in anel))
            poligonos.append({"pontos": pontos, "cor": cor, "titulo": titulo, "com_dado": bool(info)})

    legenda = [{"cor": cor_por_bucket[chave], "rotulo": rotulos_entrega[chave]} for chave in ordem_entrega]
    return {
        "largura": round(largura_mapa), "altura": round(altura_mapa),
        "poligonos": poligonos, "legenda": legenda,
        "qtd_municipios": len(por_municipio),
    }


# ---------------------------------------------------------------------------
# Métricas (tudo recalculado a partir de df — nada hardcoded)
# ---------------------------------------------------------------------------
def calcular_metricas(df):
    _sincronizar_cores_com_painel()
    # Regra única do Termo de Compromisso (decisão do usuário em 09/11/2026):
    # T.C. FIRMADO x NÃO FIRMADO vem só de SINALIZACAO_TC (coluna do TC/CT
    # FINANCIAMENTO preenchida = firmado; vazia, "-" ou "0" = não firmado — ver
    # pac.classificar_termo_compromisso). Toda a apresentação chama o lado
    # "contratado" de T.C. FIRMADO e o "a contratar" de T.C. NÃO FIRMADO, então
    # o valor de cada ação vai INTEIRO pro lado da sua sinalização. Ação com TC
    # firmado mas VALOR CONTRATADO zerado na planilha entra no lado firmado com
    # o valor planejado de cada fonte (o mesmo que o painel já usa como valor
    # dela) — os totais não mudam, só o lado em que o valor aparece.
    tc_firmado = df["SINALIZACAO_TC"].eq("SIM")

    def _firmado(serie):
        return serie.where(tc_firmado, 0.0)

    def _nao_firmado(serie):
        return serie.where(~tc_firmado, 0.0)

    apoiado_plan = df[pac.col_apoiado_ajustado]
    financiamento_plan = df[pac.col_financiamento_ajustado]
    contrapartida_plan = df[pac.col_contrapartida_ajustado]
    complementar_plan = df[pac.col_complementar_ajustado]
    plan_linha = apoiado_plan + financiamento_plan + contrapartida_plan + complementar_plan

    contratado = df[pac.col_valor_contratado] + _firmado(plan_linha)
    contratado_ogu_linha = df[pac.col_apoiado_contratado] + _firmado(apoiado_plan)
    contratado_fin_linha = df[pac.col_financiamento_contratado] + _firmado(financiamento_plan)
    contratado_est_linha = (df[pac.col_contrapartida_contratado] + df[pac.col_complementar_contratado]
                            + _firmado(contrapartida_plan + complementar_plan))
    apoiado_aj = _nao_firmado(apoiado_plan)
    financiamento_aj = _nao_firmado(financiamento_plan)
    contrapartida_aj = _nao_firmado(contrapartida_plan)
    complementar_aj = _nao_firmado(complementar_plan)
    a_contratar_linha = apoiado_aj + financiamento_aj + contrapartida_aj + complementar_aj
    investimento_linha = contratado + a_contratar_linha

    m = {}
    m["qtd_acoes"] = int(len(df))
    m["total_investimento"] = float(investimento_linha.sum())
    m["total_contratado"] = float(contratado.sum())
    m["total_a_contratar"] = float(a_contratar_linha.sum())

    # a contratar por fonte (OGU/Financiamento/Estadual — sempre separados,
    # independente de qual "parcela" cada um entra abaixo)
    m["a_contratar_ogu"] = float(apoiado_aj.sum())
    m["a_contratar_financiamento"] = float(financiamento_aj.sum())
    m["a_contratar_estadual"] = float((contrapartida_aj + complementar_aj).sum())

    # detalhamento do contratado (colunas novas)
    m["contratado_ogu"] = float(contratado_ogu_linha.sum())
    m["contratado_financiamento"] = float(contratado_fin_linha.sum())
    m["contratado_estadual"] = float(contratado_est_linha.sum())
    # fonte x fase x (contratado, a contratar) — mesmas colunas e mesmo
    # critério da linha de detalhe do slide 2 (contratado detalhado por fonte
    # / a contratar ajustado por fonte), só que agrupadas pela FASE da ação;
    # por isso as somas por fonte batem, por construção, com o slide 2. Fase
    # fora de FASES_ORIGEM (não existe hoje) entra no fim, em vez de sumir.
    # Só entram as fases presentes no recorte: com o filtro de Fase do painel
    # tirando Concluída (por ex.), a linha some em vez de aparecer zerada.
    fase = df["FASE_TEXTO"].fillna("NÃO INFORMADA")
    presentes = set(fase)
    valores_fonte = {
        "ogu": (contratado_ogu_linha, apoiado_aj),
        "financiamento": (contratado_fin_linha, financiamento_aj),
        "estadual": (contratado_est_linha, contrapartida_aj + complementar_aj),
    }
    conhecidas = [f for f, _ in FASES_ORIGEM]
    m["fases_ordem"] = [f for f in conhecidas if f in presentes] + sorted(presentes - set(conhecidas))
    m["fonte_fase"] = {
        chave: {f: (float(c[fase == f].sum()), float(a[fase == f].sum())) for f in m["fases_ordem"]}
        for chave, (c, a) in valores_fonte.items()
    }
    # "Não discriminado" (pedido do usuário em 03/11/2026: categoria própria
    # nos gráficos de composição) = Valor Contratado menos o que está
    # detalhado por fonte, por fase. Só tem contratado (a contratar já vem
    # sempre por fonte). Com ele, as composições somam o investimento total.
    detalhado_linha = sum(c for c, _ in valores_fonte.values())
    nd_linha = contratado - detalhado_linha
    # Saldo líquido, sem truncar em zero: fica negativo onde o detalhamento
    # passa do Valor Contratado — é o que faz as composições fecharem sempre
    # com o investimento total, em qualquer recorte.
    m["fonte_fase"]["nao_discriminado"] = {
        f: (float(nd_linha[fase == f].sum()), 0.0) for f in m["fases_ordem"]
    }

    # fonte x eixo x (contratado, a contratar) — mesmo critério do fonte x fase,
    # pros slides de eixo. Eixos do maior pro menor investimento.
    eixo = df[pac.col_eixo].fillna("NÃO INFORMADO").astype(str)
    fontes_eixo = dict(valores_fonte, nao_discriminado=(nd_linha, nd_linha * 0))
    m["fonte_eixo"] = {
        chave: {e: (float(c[eixo == e].sum()), float(a[eixo == e].sum())) for e in set(eixo)}
        for chave, (c, a) in fontes_eixo.items()
    }
    m["eixos_ordem"] = sorted(set(eixo), key=lambda e: (-sum(sum(m["fonte_eixo"][k][e]) for k in m["fonte_eixo"]), e))

    # fase > objeto > fonte > (contratado, a contratar) — slides de composição
    # por fase (um por fase), mesmo critério dos cruzamentos acima
    objeto = df[pac.col_objeto].fillna("NÃO INFORMADO").astype(str)
    # Os cruzamentos (fase x objeto, eixo x executor, executor x objeto) somam
    # só as linhas de cada par, em vez de filtrar a base inteira para cada
    # número: é o cálculo que mais pesava ao abrir o dash (21/12/2026).
    valores_np = {k: (agrupamentos.numeros(c), agrupamentos.numeros(a)) for k, (c, a) in fontes_eixo.items()}
    tem_contratado, tem_a_contratar = (contratado >= 0.5).to_numpy(), (a_contratar_linha >= 0.5).to_numpy()

    def _linhas_por_par(externa, interna):
        saida = {}
        for (e_, i_), ix in agrupamentos.posicoes(externa, interna).items():
            saida.setdefault(e_, {})[i_] = ix
        return saida

    def _somas_fontes(ix):
        return {k: (float(c[ix].sum()), float(a[ix].sum())) for k, (c, a) in valores_np.items()}

    linhas_fase_objeto = _linhas_por_par(fase, objeto)
    m["fase_objeto"] = {
        f: {o: _somas_fontes(ix) for o, ix in linhas_fase_objeto.get(f, {}).items()}
        for f in m["fases_ordem"]
    }

    # Quantidade de ações por grupo (pedido do usuário em 11/11/2026): cada
    # ação é inteiramente T.C. firmado OU não firmado (ver _firmado/
    # _nao_firmado acima), então conta-se quantas ações têm `contratado` ou
    # `a_contratar_linha` ≥ 0,5 dentro de cada grupo — mesmo recorte usado
    # pra somar os valores, só que contando linhas em vez de somar. Usado
    # nas tabelas de detalhamento por objeto/executor do HTML.
    def _contagem(linhas):
        return {chave: (int(tem_contratado[ix].sum()), int(tem_a_contratar[ix].sum()))
                for chave, ix in linhas.items()}

    m["fase_objeto_qtd"] = {f: _contagem(linhas_fase_objeto.get(f, {})) for f in m["fases_ordem"]}

    # eixo > executor > fonte > (contratado, a contratar) — Composição por
    # Eixo/Executor do HTML (pedido do usuário em 11/11/2026), mesmo critério
    # da composição por fase
    executor = (df["EXECUTOR"] if "EXECUTOR" in df.columns else df[pac.col_executor]).fillna("NÃO INFORMADO").astype(str)
    executor = executor.where(executor.str.strip() != "", "NÃO INFORMADO")
    # usado pelo filtro de Secretaria no HTML (data-cards, chave "se") — ver
    # montar_html_apresentacao/_montar_html_variante — pedido do usuário em
    # 15/11/2026.
    secretaria_linha = (df["SECRETARIA_LIMPA"] if "SECRETARIA_LIMPA" in df.columns else df[pac.col_orgao]
                        ).fillna("NÃO INFORMADO").astype(str).str.strip()
    secretaria_linha = secretaria_linha.where(secretaria_linha != "", "NÃO INFORMADO")
    linhas_eixo_executor = _linhas_por_par(eixo, executor)
    m["eixo_executor"] = {
        e: {x: _somas_fontes(ix) for x, ix in linhas_eixo_executor.get(e, {}).items()}
        for e in m["eixos_ordem"]
    }
    m["eixo_executor_qtd"] = {e: _contagem(linhas_eixo_executor.get(e, {})) for e in m["eixos_ordem"]}
    # executor > objeto > fonte > (contratado, a contratar) — Composição por
    # Executor/Objeto (pedido do usuário em 11/11/2026). Executores do maior
    # pro menor investimento.
    linhas_executor_objeto = _linhas_por_par(executor, objeto)
    m["executor_objeto"] = {
        x: {o: _somas_fontes(ix) for o, ix in linhas.items()}
        for x, linhas in linhas_executor_objeto.items()
    }
    m["executor_objeto_qtd"] = {x: _contagem(linhas) for x, linhas in linhas_executor_objeto.items()}
    m["executores_ordem"] = sorted(
        m["executor_objeto"],
        key=lambda x: (-sum(c + a for f in m["executor_objeto"][x].values() for c, a in f.values()), x))

    soma_detalhado = m["contratado_ogu"] + m["contratado_financiamento"] + m["contratado_estadual"]
    m["contratado_nao_discriminado"] = max(0.0, m["total_contratado"] - soma_detalhado)
    m["cobertura_detalhamento_pct"] = soma_detalhado / m["total_contratado"] if m["total_contratado"] else 0

    # Parcela Federal x Parcela Estadual (geral — contratado + a contratar):
    # decisão do usuário em 02/11/2026 — Financiamento passa a contar como
    # parcela ESTADUAL (antes contava como Federal, junto com OGU). Não é um
    # fato da base, é definição adotada só pra esta apresentação.
    m["contratado_parcela_federal"] = m["contratado_ogu"]
    m["a_contratar_parcela_federal"] = m["a_contratar_ogu"]
    m["total_parcela_federal"] = m["contratado_parcela_federal"] + m["a_contratar_parcela_federal"]

    m["contratado_parcela_estadual"] = m["contratado_financiamento"] + m["contratado_estadual"]
    m["a_contratar_parcela_estadual"] = m["a_contratar_financiamento"] + m["a_contratar_estadual"]
    m["total_parcela_estadual"] = m["contratado_parcela_estadual"] + m["a_contratar_parcela_estadual"]

    # contadores por status (4 categorias do padrão visual)
    concluido_mask = df["STATUS_TEXTO"].isin(["CONCLUÍDA", "INAUGURADA"])
    andamento_mask = df["STATUS_TEXTO"] == "ANDAMENTO"
    paralisado_mask = df["STATUS_TEXTO"] == "PARALISADA"
    preparatoria_mask = ~(concluido_mask | andamento_mask | paralisado_mask)
    m["qtd_concluido"] = int(concluido_mask.sum())
    m["qtd_andamento"] = int(andamento_mask.sum())
    m["qtd_preparatoria"] = int(preparatoria_mask.sum())
    m["qtd_paralisado"] = int(paralisado_mask.sum())
    # Investimento de cada uma das 4 categorias — exibido dentro dos
    # próprios cartões de status do Panorama (HTML e PPTX) — pedido do
    # usuário em 12/11/2026.
    m["investimento_concluido"] = float(investimento_linha.loc[concluido_mask].sum())
    m["investimento_andamento"] = float(investimento_linha.loc[andamento_mask].sum())
    m["investimento_preparatoria"] = float(investimento_linha.loc[preparatoria_mask].sum())
    m["investimento_paralisado"] = float(investimento_linha.loc[paralisado_mask].sum())

    # por eixo
    df_tmp = df.assign(_CONTRATADO=contratado, _A_CONTRATAR=a_contratar_linha,
                        _INVESTIMENTO=investimento_linha)
    por_eixo = (
        df_tmp.groupby(pac.col_eixo)
        .agg(QTD=(pac.col_objeto, "count"), INVESTIMENTO=("_INVESTIMENTO", "sum"),
             CONTRATADO=("_CONTRATADO", "sum"), A_CONTRATAR=("_A_CONTRATAR", "sum"))
        .sort_values("INVESTIMENTO", ascending=False)
    )
    m["por_eixo"] = por_eixo

    # top 10 "a contratar"
    top10 = (
        df_tmp.assign(_A_CONTRATAR=a_contratar_linha)
        .sort_values("_A_CONTRATAR", ascending=False)
        .head(10)
    )
    m["top10_a_contratar"] = top10

    # pendências condicionantes
    m["qtd_clausula_vigente"] = int((df["SITUACAO_CLAUSULA_SUSPENSIVA"] == "Cláusula Vigente").sum())
    m["valor_clausula_vigente"] = float(
        contratado.loc[df["SITUACAO_CLAUSULA_SUSPENSIVA"] == "Cláusula Vigente"].sum()
    )
    m["qtd_obra_nao_iniciada"] = int((df["OBRA_NAO_INICIADA"] == "SIM").sum())
    m["qtd_prazo_pendencia_vencido"] = 0
    m["qtd_sem_detalhamento"] = 0
    hoje = pac.agora_bahia().date()
    _calcular_clausulas(df, m, investimento_linha, eixo, hoje)
    for _, row in df.iterrows():
        alertas = pac._campos_alerta_qualidade(row, hoje)
        motivos = set(alertas.values())
        for mo in motivos:
            if "Prazo da Pendência" in mo:
                m["qtd_prazo_pendencia_vencido"] += 1
            if "categoria da origem do recurso" in mo:
                m["qtd_sem_detalhamento"] += 1

    m["gestao_estadual_qtd"] = int((df["GESTAO"] == "GESTÃO ESTADUAL").sum())
    m["gestao_federal_qtd"] = int((df["GESTAO"] == "GESTÃO FEDERAL").sum())

    # --- Execução do Objeto: possibilidades de entrega por semestre (pedido
    # do usuário em 11/11/2026) --- obras já na última fase antes de
    # concluir, agrupadas em semestres a partir do atual até o fim do ano
    # que vem. Datas além disso (ou já vencidas) ficam nos extremos ("após"
    # / fundidas no semestre atual), em vez de criar dezenas de baldes
    # minúsculos.
    # Compatibilizado com o cartão "EM OBRAS/ANDAMENTO" do Panorama — pedido
    # do usuário em 12/11/2026 — reaproveita a MESMA máscara do cartão
    # (andamento_mask, por STATUS=="ANDAMENTO"), pra nunca mais divergir.
    # AGUARDANDO ORDEM DE SERVIÇO fica de fora dos dois (card e entrega),
    # mesmo já estando na fase Execução do Objeto — pedido do usuário em
    # 12/11/2026 ("o.s. vai para o outro card" / "remova a o.s. das
    # entregas"): só conta quem já está, de fato, com status ANDAMENTO.
    # exec_obj_mask (fase, não status) ainda é usado abaixo só pra decidir
    # qual prazo mostrar por obra: quem está na fase Execução do Objeto usa
    # o PRAZO DE CONCLUSÃO DA FASE; quem está em ANDAMENTO mas ainda numa
    # fase anterior usa a PREVISÃO DE CONCLUSÃO ATUAL.
    exec_obj_mask = fase == "EXECUÇÃO DO OBJETO"
    entrega_mask = andamento_mask
    m["qtd_execucao_objeto"] = int(entrega_mask.sum())
    m["investimento_execucao_objeto"] = float(investimento_linha.loc[entrega_mask].sum())
    semestres = []
    ano_sem, sem_sem = hoje.year, (1 if hoje.month <= 6 else 2)
    ano_fim_sem = hoje.year + 1
    while (ano_sem, sem_sem) <= (ano_fim_sem, 2):
        semestres.append((ano_sem, sem_sem))
        ano_sem, sem_sem = (ano_sem, sem_sem + 1) if sem_sem == 1 else (ano_sem + 1, 1)

    def _bucket_entrega(data):
        if pd.isna(data):
            return "SEM_PREVISAO"
        par = (data.year, 1 if data.month <= 6 else 2)
        if par <= semestres[0]:
            return semestres[0]
        if par > semestres[-1]:
            return "APOS"
        return par

    rotulos_entrega = {par: f"{par[1]}º SEMESTRE DE {par[0]}" for par in semestres}
    rotulos_entrega["APOS"] = f"ENTREGA PREVISTA APÓS {semestres[-1][0]}"
    rotulos_entrega["SEM_PREVISAO"] = "SEM PREVISÃO DE CONCLUSÃO"

    sub_exec = df.loc[entrega_mask, [pac.col_objeto, pac.col_avanco, pac.col_prazo, pac.col_prazo_atual]].copy()
    sub_exec["MUNICIPIO"] = df.loc[entrega_mask, "MUNICIPIO"] if "MUNICIPIO" in df.columns else ""
    sub_exec["_INVESTIMENTO"] = investimento_linha.loc[entrega_mask]
    # Prazo da fase pra quem já está em Execução do Objeto; previsão atual
    # pra quem entrou só pelo status ANDAMENTO (ainda em fase anterior) —
    # pedido do usuário em 12/11/2026.
    sub_exec["_NA_FASE_EXECUCAO"] = exec_obj_mask.loc[entrega_mask]
    sub_exec["_DATA_ENTREGA"] = sub_exec[pac.col_prazo].where(sub_exec["_NA_FASE_EXECUCAO"], sub_exec[pac.col_prazo_atual])
    sub_exec["_BUCKET"] = sub_exec["_DATA_ENTREGA"].apply(_bucket_entrega)

    grupos_entrega = {}
    for chave, grupo in sub_exec.groupby("_BUCKET", sort=False):
        grupo = grupo.sort_values(
            by=["_DATA_ENTREGA", "_INVESTIMENTO"],
            ascending=[True, False], na_position="last")
        itens = []
        for idx, r in grupo.iterrows():
            # Ficha completa da obra (mesmos campos da Ficha Cadastral do
            # painel), aberta numa janela ao clicar no card — pedido do
            # usuário em 11/11/2026, mesmo recurso já usado nos cards de
            # Cláusulas Suspensivas.
            try:
                ficha = pac._montar_dados_ficha_acao(df.loc[idx])
            except Exception:
                ficha = {}
            itens.append({
                "objeto": str(r[pac.col_objeto]),
                "municipio": str(r["MUNICIPIO"]),
                "avanco": float(r[pac.col_avanco]) if pd.notna(r[pac.col_avanco]) else None,
                "conclusao": r["_DATA_ENTREGA"] if pd.notna(r["_DATA_ENTREGA"]) else None,
                "na_fase_execucao": bool(r["_NA_FASE_EXECUCAO"]),
                "investimento": float(r["_INVESTIMENTO"]),
                "ficha": ficha,
            })
        grupos_entrega[chave] = itens

    ordem_entrega = [c for c in semestres + ["APOS", "SEM_PREVISAO"] if c in grupos_entrega]
    m["entregas_execucao"] = {"ordem": ordem_entrega, "rotulos": rotulos_entrega, "grupos": grupos_entrega}
    m["entregas_mapa"] = _mapa_entregas_municipios(sub_exec, ordem_entrega, rotulos_entrega)

    # Base dos cards abertos ao clicar num objeto/executor das tabelas de
    # detalhamento do HTML (pedido do usuário em 13/11/2026) — mesmas séries
    # usadas para somar as tabelas, então o filtro do clique bate com a linha.
    m["_df"] = df
    m["_acoes_base"] = pd.DataFrame({
        "o": objeto, "f": fase, "e": eixo, "x": executor, "se": secretaria_linha,
        # status (filtro de Status do HTML, 26/11/2026)
        "st": (df["STATUS_TEXTO"].fillna("NÃO INFORMADO").astype(str).str.strip()
               if "STATUS_TEXTO" in df.columns else pd.Series("NÃO INFORMADO", index=df.index)),
        "c": contratado, "a": a_contratar_linha, "inv": investimento_linha,
        "na_exec": exec_obj_mask})

    return m


# ---------------------------------------------------------------------------
# Cláusulas suspensivas — seção própria do HTML, em cards agrupados por eixo
# (pedido do usuário em 10/11/2026). Entra em card toda ação cuja cláusula
# ainda não foi totalmente retirada (Cláusula Vigente, Retirada Parcial ou
# qualquer outra situação nova que a planilha venha a ter); Retirada Total e
# NÃO DEFINIDA só aparecem na contagem do topo.
# ---------------------------------------------------------------------------
SITUACOES_CLAUSULA_SEM_CARD = {"RETIRADA TOTAL", "NÃO DEFINIDA"}
DIAS_ALERTA_VIGENCIA = 90


def _texto_celula(valor):
    if valor is None:
        return ""
    try:
        import pandas as pd
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    texto = str(valor).strip()
    return "" if texto.upper() in ("NAN", "NAT", "-") else texto


def _data_celula(valor):
    try:
        import pandas as pd
        data = pd.to_datetime(valor, errors="coerce", dayfirst=True)
        return None if pd.isna(data) else data.date()
    except (TypeError, ValueError):
        return None


def _calcular_clausulas(df, m, investimento_linha, eixo, hoje):
    situacao = df["SITUACAO_CLAUSULA_SUSPENSIVA"].fillna("NÃO DEFINIDA").astype(str)
    situacao_up = situacao.str.upper()
    m["qtd_clausula_retirada_total"] = int((situacao_up == "RETIRADA TOTAL").sum())
    m["qtd_clausula_nao_definida"] = int((situacao_up == "NÃO DEFINIDA").sum())

    acoes = []
    for idx in df.index[~situacao_up.isin(SITUACOES_CLAUSULA_SEM_CARD)]:
        linha = df.loc[idx]
        vigencia = _data_celula(linha.get(pac.col_vigencia))
        dias = (vigencia - hoje).days if vigencia else None
        if dias is None:
            prazo = "sem_data"
        elif dias < 0:
            prazo = "vencida"
        elif dias <= DIAS_ALERTA_VIGENCIA:
            prazo = "proxima"
        else:
            prazo = "no_prazo"
        # Ficha completa da ação (mesmos campos da Ficha Cadastral do painel),
        # aberta numa janela ao clicar no card (pedido do usuário em 11/11/2026)
        try:
            ficha = pac._montar_dados_ficha_acao(linha)
        except Exception:
            ficha = {}
        acoes.append({
            "eixo": eixo.loc[idx],
            "executor": _texto_celula(linha.get("EXECUTOR")) or "NÃO INFORMADO",
            "ficha": ficha,
            "objeto": _texto_celula(linha.get(pac.col_objeto)) or "NÃO INFORMADO",
            "municipio": _texto_celula(linha.get(pac.col_municipio)),
            "situacao": situacao.loc[idx],
            "status": _texto_celula(linha.get("STATUS_TEXTO")),
            "fase": _texto_celula(linha.get("FASE_TEXTO")),
            "orgao": _texto_celula(linha.get(pac.col_orgao)),
            "motivo": _texto_celula(linha.get(pac.col_motivo_clausula_suspensiva)),
            "valor": float(investimento_linha.loc[idx]),
            "vigencia": vigencia,
            "dias": dias,
            "prazo": prazo,
        })

    # Agrupado por ÓRGÃO EXECUTOR (antes era por eixo; pedido do usuário em
    # 11/11/2026)
    grupos = {}
    for acao in acoes:
        grupos.setdefault(acao["executor"], []).append(acao)
    for lista in grupos.values():
        lista.sort(key=lambda a: (a["vigencia"] is None, a["vigencia"] or hoje, -a["valor"]))
    m["clausulas_por_executor"] = sorted(grupos.items(), key=lambda g: (-sum(a["valor"] for a in g[1]), g[0]))
    m["clausulas_qtd"] = len(acoes)
    m["clausulas_valor"] = float(sum(a["valor"] for a in acoes))
    m["clausulas_prazo"] = {k: sum(1 for a in acoes if a["prazo"] == k)
                            for k in ("vencida", "proxima", "no_prazo", "sem_data")}


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------
# Topo do slide Visão Geral (print do usuário em 06/11/2026): investimento total
# à esquerda; à direita, Recursos a Contratar aberto por fonte. A barra passa a
# falar em Termo de Compromisso, que é o que define contratado x a contratar.
ROTULO_RECURSOS_A_CONTRATAR = "TERMO DE COMPROMISSO NÃO FIRMADO"
X_RECURSOS_A_CONTRATAR = 13.2
LARG_RECURSOS_A_CONTRATAR = 5.3
ALT_LINHA_RECURSOS = 0.42
ALT_TOPO_VISAO_GERAL = 2.55
LARG_BARRA_VISAO_GERAL = 17.6


def _linhas_recursos_a_contratar(m):
    # Na ordem do print; fonte sem valor no recorte não aparece
    linhas = []
    for valor, rotulo in ((m["a_contratar_financiamento"], "Financiamento"), (m["a_contratar_ogu"], "OGU"),
                          (m["a_contratar_estadual"], "Recurso Estadual")):
        if abreviar_moeda(valor) != "-":
            linhas.append(f"{abreviar_moeda(valor)} · {rotulo}")
    return linhas


ROTULO_RECURSOS_CONTRATADOS = "TERMO DE COMPROMISSO FIRMADO"


def _linhas_recursos_contratados(m):
    """Mesmo detalhamento por fonte do T.C. não firmado, para o firmado
    (pedido do usuário em 13/11/2026). Sem detalhe por fonte na base, o
    resto entra como Não discriminado, para as linhas somarem o total."""
    linhas = []
    for valor, rotulo in ((m["contratado_financiamento"], "Financiamento"), (m["contratado_ogu"], "OGU"),
                          (m["contratado_estadual"], "Recurso Estadual"),
                          (m["contratado_nao_discriminado"], "Não discriminado")):
        if abreviar_moeda(valor) != "-":
            linhas.append(f"{abreviar_moeda(valor)} · {rotulo}")
    return linhas


def _desenhar_recursos_a_contratar(s, m, y, tam_valor, alt_valor):
    if abreviar_moeda(m["total_a_contratar"]) == "-":
        return
    x, largura = X_RECURSOS_A_CONTRATAR, LARG_RECURSOS_A_CONTRATAR
    add_text(s, x, y, largura, 0.5, ROTULO_RECURSOS_A_CONTRATAR, 18, CINZA_TEXTO, negrito=True,
              alinhar=PP_ALIGN.RIGHT)
    add_text(s, x, y + 0.35, largura, alt_valor + 0.1, abreviar_moeda(m["total_a_contratar"]), tam_valor, LARANJA,
              negrito=True, alinhar=PP_ALIGN.RIGHT)
    y_linha = y + 0.35 + alt_valor
    for linha in _linhas_recursos_a_contratar(m):
        add_text(s, x, y_linha, largura, ALT_LINHA_RECURSOS, linha, 22, LARANJA, negrito=True,
                  alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
        y_linha += ALT_LINHA_RECURSOS


def _texto_barra_termo(longo, curto, valor, largura_pol):
    # Texto do segmento da barra; encurta se não couber (recortes com poucos
    # contratos) e some se o valor for zero. A mesma decisão vale pro PPTX e o HTML.
    moeda = abreviar_moeda(valor)
    if moeda == "-":
        return ""
    for texto in (f"{longo} · {moeda}", f"{curto} · {moeda}", moeda):
        if len(texto) * 0.135 + 0.3 <= largura_pol:
            return texto
    return ""


def _barra_termo_compromisso(m):
    # ((texto, percentual, fração da barra) do firmado, (idem) do não firmado)
    total = m["total_investimento"]
    fc = m["total_contratado"] / total if total else 0
    return (
        (_texto_barra_termo("TERMO DE COMPROMISSO FIRMADO", "T.C. FIRMADO", m["total_contratado"], LARG_BARRA_VISAO_GERAL * fc),
         pct(m["total_contratado"], total), fc),
        (_texto_barra_termo("TERMO DE COMPROMISSO NÃO FIRMADO", "T.C. NÃO FIRMADO", m["total_a_contratar"],
                            LARG_BARRA_VISAO_GERAL * (1 - fc)),
         pct(m["total_a_contratar"], total), 1 - fc),
    )


def _desenhar_panorama(s, m, y, compacto=False):
    # Investimento total, barra contratado x a contratar e cards de status. A
    # versão compacta é a do slide Visão Geral, abaixo do quadro por fase, com
    # o bloco Recursos a Contratar e a barra em termos de Termo de Compromisso.
    tam_valor, alt_valor = (44, 0.85) if compacto else (60, 1.2)
    add_text(s, 0.9, y, 10, 0.5, "INVESTIMENTO TOTAL DA CARTEIRA", 18 if compacto else 16, CINZA_TEXTO, negrito=True)
    add_text(s, 0.9, y + 0.35, 10, alt_valor + 0.1, abreviar_moeda(m["total_investimento"]), tam_valor, VERDE,
              negrito=True)
    if compacto:
        _desenhar_recursos_a_contratar(s, m, y, tam_valor, alt_valor)
        y_barra = y + ALT_TOPO_VISAO_GERAL
    else:
        y_texto = y + 0.35 + alt_valor
        add_text(s, 0.9, y_texto, 10, 0.4, f"{m['qtd_acoes']} ações do PAC acompanhadas pelo Estado da Bahia", 14,
                  CINZA_TEXTO)
        # barra empilhada contratado x a contratar
        y_barra = y_texto + 0.85
        add_text(s, 0.9, y_barra - 0.45, 6, 0.35, "T.C. FIRMADO  x  T.C. NÃO FIRMADO", 17, NAVY, negrito=True)
    largura_barra = LARG_BARRA_VISAO_GERAL if compacto else 17.0
    x0 = 0.9
    frac_contratado = m["total_contratado"] / m["total_investimento"] if m["total_investimento"] else 0
    largura_1 = largura_barra * frac_contratado
    add_rect(s, x0, y_barra, largura_1, 0.9, fill=VERDE)
    add_rect(s, x0 + largura_1, y_barra, largura_barra * (1 - frac_contratado), 0.9, fill=LARANJA)
    if compacto:
        (texto_1, pct_1, _), (texto_2, pct_2, frac_2) = _barra_termo_compromisso(m)
        larg_texto_1, larg_texto_2 = largura_1 - 0.2, largura_barra * frac_2 - 0.2
    else:
        texto_1, pct_1 = f"T.C. FIRMADO · {abreviar_moeda(m['total_contratado'])}", pct(m["total_contratado"], m["total_investimento"])
        texto_2, pct_2 = f"T.C. NÃO FIRMADO · {abreviar_moeda(m['total_a_contratar'])}", pct(m["total_a_contratar"], m["total_investimento"])
        larg_texto_1, larg_texto_2 = 6, 7
    for x_texto, largura_texto, texto, percentual in ((x0 + 0.15, larg_texto_1, texto_1, pct_1),
                                                      (x0 + largura_1 + 0.15, larg_texto_2, texto_2, pct_2)):
        if texto:
            add_text(s, x_texto, y_barra + 0.1, largura_texto, 0.35, texto, 17, BRANCO, negrito=True)
            add_text(s, x_texto, y_barra + 0.5, largura_texto, 0.3, percentual, 15, BRANCO)

    # contadores por status
    # Versão compacta (Visão Geral) tem pouco espaço até o rodapé fixo do
    # slide (y=10.83in) — gap até os cards reduzido de 1.1 pra 1.0 pra
    # sobrar altura pra 3ª linha do investimento sem encostar no rodapé.
    y_cards = y_barra + (1.0 if compacto else 1.5)
    # Investimento de cada categoria, entre o número e o rótulo — pedido do
    # usuário em 12/11/2026 (cartão cresceu um pouco pra caber a 3ª linha).
    (alt_card, tam_num, y_num, y_investimento, tam_investimento,
     y_rotulo) = (1.4, 30, 0.08, 0.56, 13, 0.86) if compacto else (2.3, 44, 0.35, 1.2, 19, 1.65)
    cards = [
        ("CONCLUÍDO / INAUGURADO", m["qtd_concluido"], m["investimento_concluido"], VERDE),
        ("EM OBRAS / ANDAMENTO", m["qtd_andamento"], m["investimento_andamento"], AZUL),
        ("SELEÇÃO / PREPARATÓRIA / LICITAÇÃO", m["qtd_preparatoria"], m["investimento_preparatoria"], LARANJA),
        ("PARALISADO", m["qtd_paralisado"], m["investimento_paralisado"], VERMELHO),
    ]
    # status sem nenhuma ação no recorte não ganha card (pedido do usuário em
    # 03/11/2026); os que sobram dividem a mesma largura total de 4 cards
    cards = [c for c in cards if c[1] > 0]
    espaco = 0.3
    largura_total = 17.6 if compacto else 4 * 4.1 + 3 * espaco
    largura_card = (largura_total - espaco * (len(cards) - 1)) / max(len(cards), 1)
    for i, (rotulo, qtd, investimento, c) in enumerate(cards):
        x = 0.9 + i * (largura_card + espaco)
        add_rect(s, x, y_cards, largura_card, alt_card, fill=BRANCO, line=CINZA_BORDA, arredondado=True, line_w=1)
        add_rect(s, x, y_cards, largura_card, 0.12, fill=c, arredondado=False)
        add_text(s, x + 0.25, y_cards + y_num, largura_card - 0.5, 0.9, str(qtd), tam_num, c, negrito=True)
        add_text(s, x + 0.25, y_cards + y_investimento, largura_card - 0.5, 0.4, abreviar_moeda(investimento),
                  tam_investimento, NAVY, negrito=True)
        add_text(s, x + 0.25, y_cards + y_rotulo, largura_card - 0.5, 0.5, rotulo, 16 if compacto else 14,
                  CINZA_TEXTO, negrito=True)


def slide_1_panorama(prs, m):
    s = novo_slide(prs, "PANORAMA DA CARTEIRA")
    _desenhar_panorama(s, m, 1.5)
    return s


def slide_2_composicao_origem(prs, m):
    s = novo_slide(prs, "COMPOSIÇÃO POR ORIGEM DO RECURSO")
    total = m["total_investimento"]
    # mesmo gráfico dos slides por fase (pedido do usuário em 06/11/2026): barra
    # do total e, abaixo, as fontes proporcionais a ele, em tamanho maior
    y = _desenhar_grafico_fase(s, m, 1.55, _grafico_total_fontes(m), ROTULO_GRAFICO_ORIGEM, LEGENDA_FASES,
                               AMPLIADO_ORIGEM)

    # destaque federal x estadual x não discriminado — 3 cards lado a lado;
    # rótulo com espaço pra 2 linhas (o da Parcela Estadual quebra)
    y += 0.2
    for i, (rotulo, valor, cor_valor) in enumerate(_parcelas(m)):
        x = 0.9 + i * 5.85
        add_rect(s, x, y, 5.55, 1.9, fill=CINZA_CLARO, arredondado=True)
        add_text(s, x + 0.3, y + 0.16, 4.95, 0.55, rotulo, 14, CINZA_TEXTO, negrito=True)
        add_text(s, x + 0.3, y + 0.72, 4.95, 0.75, abreviar_moeda(valor), 32, cor_valor, negrito=True)
        add_text(s, x + 0.3, y + 1.45, 4.95, 0.35, pct(valor, total) + " do investimento total", 14, CINZA_TEXTO)

    add_text(s, 0.9, y + 2.1, 17.6, 0.5,
              "* Financiamento classificado como parcela Estadual por definição adotada nesta apresentação — "
              "a base não distingue dívida do Estado com aval federal de financiamento federal direto.",
              12, CINZA_TEXTO)
    return s


# Textos e linhas do slide de fases — compartilhados entre PPTX e HTML pra
# os dois saírem com exatamente os mesmos rótulos e números.
LEGENDA_FASES = "tom forte = T.C. FIRMADO · tom claro = T.C. NÃO FIRMADO"


def _fontes_por_fase(m):
    # Fontes dos gráficos de composição (slides 2, 3 e 4), na ordem. "Não
    # discriminado" = contratado sem fonte detalhada; total = soma por fase,
    # pra bater com as linhas de fase (só tem contratado).
    nd = sum(c for c, _ in m["fonte_fase"]["nao_discriminado"].values())
    return [
        ("OGU (Apoiado)", "ogu", COR_OGU, COR_OGU_CLARO, m["contratado_ogu"], m["a_contratar_ogu"]),
        ("FINANCIAMENTO", "financiamento", COR_FINANCIAMENTO, COR_FINANCIAMENTO_CLARO,
         m["contratado_financiamento"], m["a_contratar_financiamento"]),
        ("RECURSO ESTADUAL (Contrapartida + Complementar)", "estadual", COR_ESTADUAL, COR_ESTADUAL_CLARO,
         m["contratado_estadual"], m["a_contratar_estadual"]),
        ("NÃO DISCRIMINADO (T.C. firmado sem fonte informada)", "nao_discriminado", COR_NAO_DISCRIMINADO,
         pac.clarear_hex(COR_NAO_DISCRIMINADO).lstrip("#"), nd, 0.0),
    ]


def _parcelas(m):
    # Cards do slide 2: Federal x Estadual x Não discriminado (pedido do
    # usuário em 03/11/2026) — os três somam o investimento total. Card
    # zerado no recorte não aparece (pedido do usuário em 09/11/2026).
    nd = next(f[4] for f in _fontes_por_fase(m) if f[1] == "nao_discriminado")
    cards = [
        ("PARCELA FEDERAL (OGU)", m["total_parcela_federal"], AZUL),
        ("PARCELA ESTADUAL (Financiamento + Contrapartida + Complementar)*", m["total_parcela_estadual"], LARANJA),
        ("NÃO DISCRIMINADO (T.C. firmado sem fonte informada)", nd, COR_NAO_DISCRIMINADO),
    ]
    return [c for c in cards if abs(c[1]) >= 0.5]


# Geometria dos slides de composição com 2 níveis (fase x fonte), em pol:
# compacta pra caber 4 grupos x 4 linhas desde a entrada do Não discriminado.
ALT_NIVEL_1 = 0.5
AVANCO_NIVEL_1 = 0.56
ALT_NIVEL_2 = 0.29
ESPACO_GRUPO = 0.18   # respiro entre grupos (fontes / fases) — pedido do usuário

# Colunas das tabelas de status por fase e de eixo (pedido do usuário em
# 06/11/2026): rótulo | CONTRATADO | barra | A CONTRATAR | TOTAL. A barra não é
# mais 100% da linha: mostra o peso dela (ver _desenhar_barra_proporcional), com
# cada segmento encostado na coluna do seu valor.
X_COL_CONTRATADO = 6.4
LARG_COL_CONTRATADO = 1.9
X_BARRA_TABELA = 8.45
LARG_BARRA_TABELA = 5.45
X_COL_A_CONTRATAR = 14.05
LARG_COL_A_CONTRATAR = 2.1
X_COL_TOTAL = 16.25
LARG_COL_TOTAL = 2.25


def _slide_execucao(m):
    # Nº do slide de Execução do Contratado; None se não foi escolhido no painel
    return m.get("num_slide", {}).get("EXECUCAO")


def _nota_nao_discriminado(m, com_remissao=True):
    # Sem Não discriminado no recorte, a categoria some dos detalhamentos e a
    # nota que a explica também (pedido do usuário em 09/11/2026)
    if not any(abs(c) >= 0.5 for c, _ in m["fonte_fase"]["nao_discriminado"].values()):
        return ""
    return ("* Não discriminado: valor com T.C. firmado sem detalhamento por fonte de recurso na base, "
            "mostrado como categoria própria para a composição somar o investimento total."
            + (f" Ver slide {_slide_execucao(m)}." if com_remissao and _slide_execucao(m) else ""))


def _cabecalho_tabela(s, y):
    add_text(s, X_COL_CONTRATADO, y, LARG_COL_CONTRATADO, 0.28, "T.C. FIRMADO", 11, CINZA_TEXTO, negrito=True,
              alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
    add_text(s, X_COL_A_CONTRATAR, y, LARG_COL_A_CONTRATAR, 0.28, "T.C. NÃO FIRMADO", 11, CINZA_TEXTO, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    add_text(s, X_COL_TOTAL, y, LARG_COL_TOTAL, 0.28, "TOTAL", 11, CINZA_TEXTO, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    add_rect(s, 0.9, y + 0.32, 17.6, 0.012, fill=CINZA_BORDA)
    return y + 0.42


def _fracoes_barra(c_val, a_val, base):
    # Partes da barra (contratado, a contratar) em relação à base. Saldo
    # negativo do Não discriminado não tem barra; a soma nunca passa de 100%.
    if base <= 0:
        return 0.0, 0.0
    fc = min(max(c_val, 0) / base, 1.0)
    return fc, min(max(a_val, 0) / base, 1.0 - fc)


def _desenhar_barra_proporcional(s, x, y, largura, altura, c_val, a_val, base, cheia, clara):
    # Trilho cinza e, por cima, contratado + a contratar; segmento com valor nunca some
    add_rect(s, x, y, largura, altura, fill=CINZA_CLARO)
    fc, fa = _fracoes_barra(c_val, a_val, base)
    larg_c = max(largura * fc, 0.03) if fc > 0 else 0
    larg_a = min(max(largura * fa, 0.03), largura - larg_c) if fa > 0 else 0
    if larg_c:
        add_rect(s, x, y, larg_c, altura, fill=cheia)
    if larg_a:
        add_rect(s, x + larg_c, y, larg_a, altura, fill=clara)


def _linha_tabela(s, nivel, y, rotulo, c_val, a_val, base, cheia, clara, altura=None):
    # Uma linha da tabela. Base da barra: nível 1 = investimento total, nível 2
    # = o grupo. Só valores, sem percentuais; destaque (negrito) no A CONTRATAR.
    x = 1.35 if nivel == 2 else 0.9
    altura = altura or (ALT_NIVEL_2 if nivel == 2 else ALT_NIVEL_1)
    tam_rotulo = {1: 16, 2: 13}[nivel]
    tam_status = {1: 14, 2: 12}[nivel]
    add_text(s, x, y, X_COL_CONTRATADO - 0.1 - x, altura, rotulo, tam_rotulo, NAVY, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    add_text(s, X_COL_CONTRATADO, y, LARG_COL_CONTRATADO, altura, abreviar_moeda(c_val), tam_status, CINZA_TEXTO,
              alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
    _desenhar_barra_proporcional(s, X_BARRA_TABELA, y + altura * 0.18, LARG_BARRA_TABELA, altura * 0.64, c_val, a_val,
                                 base, cheia, clara)
    add_text(s, X_COL_A_CONTRATAR, y, LARG_COL_A_CONTRATAR, altura, abreviar_moeda(a_val), tam_status, NAVY,
              negrito=True, ancorar=MSO_ANCHOR.MIDDLE)
    add_text(s, X_COL_TOTAL, y, LARG_COL_TOTAL, altura, abreviar_moeda(c_val + a_val), tam_status, CINZA_TEXTO,
              ancorar=MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------------------
# Slide "COMPOSIÇÃO POR FASE" — pedido do usuário em 03/11/2026: hierarquia
# de orçamento invertida em relação ao slide "STATUS POR FASE E ORIGEM":
# cada FASE (nível 1) aberta nas FONTES (nível 2), com barras 100% (ver
# _linha_tabela). Na fase, só contratado (cinza escuro)
# x a contratar (cinza claro), sem distinguir fonte; nas fontes, a cor
# identifica a fonte (mesmas do slide 2) e o tom, contratado (forte) x a
# contratar (claro). Mesmos números de m["fonte_fase"]. Sem os cards do
# slide 2 — 4 fases x 3 fontes não cabem com eles.
# ---------------------------------------------------------------------------
LEGENDA_COMPOSICAO_FASE = "cinza escuro / tom forte = T.C. FIRMADO · cinza claro / tom claro = T.C. NÃO FIRMADO"
CINZA_FASE_CONTRATADO = "5B6576"
CINZA_FASE_A_CONTRATAR = "C3C8D0"


ROTULOS_CURTOS_FONTE = {"ogu": "OGU (Apoiado)", "financiamento": "Financiamento", "estadual": "Recurso Estadual",
                        "nao_discriminado": "Não discriminado"}


def _fases_por_fonte(m):
    # [(rótulo da fase, c, a, [(rótulo curto da fonte, c, a, cheia, clara), ...]), ...]
    linhas = []
    for f in m["fases_ordem"]:
        fontes = [(ROTULOS_CURTOS_FONTE[k], *m["fonte_fase"][k][f], cheia, clara)
                  for _, k, cheia, clara, _, _ in _fontes_por_fase(m)]
        linhas.append((rotulo_fase(f), sum(x[1] for x in fontes), sum(x[2] for x in fontes), fontes))
    return linhas


def slide_status_fase_origem(prs, m):
    # Pedido do usuário em 03/11/2026: cada fonte (nível 1) aberta nas fases
    # (nível 2), em tabela com barras 100% (ver _linha_tabela). Tom forte =
    # contratado, tom claro = a contratar; a fase é só o rótulo.
    s = novo_slide(prs, "STATUS POR FASE E ORIGEM DO RECURSO")
    y = 1.55
    add_text(s, 0.9, y, 10.6, 0.4, "INVESTIMENTO POR FONTE E FASE (T.C. firmado + T.C. não firmado)*", 17, CINZA_TEXTO,
              negrito=True)
    add_text(s, 9.9, y, 8.6, 0.4, LEGENDA_FASES, 12, CINZA_TEXTO, alinhar=PP_ALIGN.RIGHT,
              ancorar=MSO_ANCHOR.MIDDLE)
    y = _cabecalho_tabela(s, y + 0.5)
    for rotulo, chave, cheia, clara, c_val, a_val in _fontes_por_fase(m):
        if not _linha_com_valor(c_val, a_val):
            continue
        _linha_tabela(s, 1, y, rotulo, c_val, a_val, m["total_investimento"], cheia, clara)
        y += AVANCO_NIVEL_1
        for f in m["fases_ordem"]:
            c_fase, a_fase = m["fonte_fase"][chave][f]
            _linha_tabela(s, 2, y, rotulo_fase(f), c_fase, a_fase, c_val + a_val, cheia, clara)
            y += ALT_NIVEL_2
        y += ESPACO_GRUPO
    add_text(s, 0.9, y + 0.05, 17.6, 0.3, _nota_nao_discriminado(m), 12, CINZA_TEXTO)
    return s


# ---------------------------------------------------------------------------
# Slides de EIXO — pedido do usuário em 04/11/2026: mesmo layout de tabela dos
# slides de fase, em duas hierarquias (eixo > fonte e fonte > eixo). São 9
# eixos: mesmo omitindo as linhas zeradas, não cabem num slide só com letra
# legível, então a tabela continua no slide seguinte, sem partir um grupo.
# ---------------------------------------------------------------------------
LEGENDA_EIXO_FONTE = LEGENDA_COMPOSICAO_FASE
ALT_EIXO_NIVEL_1 = 0.45
AVANCO_EIXO_NIVEL_1 = 0.5
ALT_EIXO_NIVEL_2 = 0.25
ESPACO_EIXO_GRUPO = 0.12
CAPACIDADE_TABELA_EIXO = 7.2   # altura útil de um slide (pol); vale pro HTML também


def _linha_com_valor(c_val, a_val):
    return abs(c_val) + abs(a_val) >= 0.5


# Fonte de recurso totalmente zerada num detalhamento some dele — linha de
# gráfico, barra, card ou coluna de tabela — em vez de aparecer só com "-"
# (pedido do usuário em 09/11/2026). Vale pro PPTX e pro HTML.
def _sem_colunas_zeradas(cabecalho, linhas, larguras=None):
    # Tira as colunas do meio (a 1ª é o rótulo, a última o TOTAL) em que toda
    # linha, inclusive a de total, está zerada ("-"). Com `larguras`, a largura
    # das colunas que saem é redistribuída nas que ficam, mesma largura total.
    n = len(cabecalho)
    manter = [i for i in range(n)
              if i in (0, n - 1) or any(str(linha[i]).strip() not in ("-", "") for linha in linhas)]
    cab = [cabecalho[i] for i in manter]
    lin = [[linha[i] for i in manter] for linha in linhas]
    if larguras is None:
        return cab, lin
    fator = sum(larguras) / sum(larguras[i] for i in manter)
    return cab, lin, [larguras[i] * fator for i in manter]


def _grupos_eixo_fonte(m):
    # [(rótulo, c, a, cheia, clara, [(rótulo, c, a, cheia, clara), ...]), ...]
    grupos = []
    for e in m["eixos_ordem"]:
        linhas = [(ROTULOS_CURTOS_FONTE[k], *m["fonte_eixo"][k][e], cheia, clara)
                  for _, k, cheia, clara, _, _ in _fontes_por_fase(m) if _linha_com_valor(*m["fonte_eixo"][k][e])]
        if linhas:
            grupos.append((e, sum(x[1] for x in linhas), sum(x[2] for x in linhas), CINZA_FASE_CONTRATADO,
                           CINZA_FASE_A_CONTRATAR, linhas))
    return grupos


def _grupos_fonte_eixo(m):
    grupos = []
    for rotulo, k, cheia, clara, _, _ in _fontes_por_fase(m):
        linhas = [(e, *m["fonte_eixo"][k][e], cheia, clara) for e in m["eixos_ordem"]
                  if _linha_com_valor(*m["fonte_eixo"][k][e])]
        if linhas:
            grupos.append((rotulo, sum(x[1] for x in linhas), sum(x[2] for x in linhas), cheia, clara, linhas))
    return grupos


def _paginar_grupos(grupos):
    paginas, usado = [[]], 0.0
    for grupo in grupos:
        altura = AVANCO_EIXO_NIVEL_1 + ALT_EIXO_NIVEL_2 * len(grupo[5]) + ESPACO_EIXO_GRUPO
        if paginas[-1] and usado + altura > CAPACIDADE_TABELA_EIXO:
            paginas.append([])
            usado = 0.0
        paginas[-1].append(grupo)
        usado += altura
    return paginas


def _tema_paginado(tema, i, n):
    return f"{tema} ({i}/{n})" if n > 1 else tema


def _nota_eixos(m, grupos):
    nota = (_nota_nao_discriminado(m) + " Linhas sem valor são omitidas.").strip()
    if any(linha[1] < 0 for grupo in grupos for linha in grupo[5]):
        nota += " Valor negativo: detalhamento por fonte maior que o Valor Contratado na base."
    return nota


def _desenhar_grupos(s, y, pagina, total):
    # Grupos de 2 níveis de uma página (rótulo > linhas); devolve o y final.
    # Barra do grupo em relação ao total; a das linhas, em relação ao grupo.
    for rotulo, c_val, a_val, cheia, clara, linhas in pagina:
        _linha_tabela(s, 1, y, rotulo, c_val, a_val, total, cheia, clara, altura=ALT_EIXO_NIVEL_1)
        y += AVANCO_EIXO_NIVEL_1
        for rotulo_2, c_2, a_2, cheia_2, clara_2 in linhas:
            _linha_tabela(s, 2, y, rotulo_2, c_2, a_2, c_val + a_val, cheia_2, clara_2, altura=ALT_EIXO_NIVEL_2)
            y += ALT_EIXO_NIVEL_2
        y += ESPACO_EIXO_GRUPO
    return y


def _slides_tabela_eixo(prs, m, tema, rotulo_secao, legenda, grupos):
    paginas = _paginar_grupos(grupos)
    for i, pagina in enumerate(paginas, 1):
        s = novo_slide(prs, _tema_paginado(tema, i, len(paginas)))
        y = 1.55
        add_text(s, 0.9, y, 10.6, 0.4, rotulo_secao, 17, CINZA_TEXTO, negrito=True)
        add_text(s, 9.9, y, 8.6, 0.4, legenda, 12, CINZA_TEXTO, alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
        y = _desenhar_grupos(s, _cabecalho_tabela(s, y + 0.5), pagina, m["total_investimento"])
        add_text(s, 0.9, y + 0.05, 17.6, 0.5, _nota_eixos(m, grupos), 12, CINZA_TEXTO)


# ---------------------------------------------------------------------------
# Slides "COMPOSIÇÃO POR FASE" — pedido do usuário em 05/11/2026: um slide por
# fase. Começa com o gráfico da fase aberto por fonte (barra da fase em relação
# ao investimento total; barra da fonte em relação à fase; tom forte =
# contratado, tom claro = a contratar). Abaixo, duas tabelas de objetos, com as
# fontes em colunas: primeiro A CONTRATAR, depois CONTRATADOS. Um objeto com
# as duas situações aparece nas duas. O que não couber continua no slide
# seguinte, sem repetir o gráfico.
# ---------------------------------------------------------------------------
ROTULO_GRAFICO_FASE = "INVESTIMENTO TOTAL, POR FASE E FONTE (T.C. firmado + T.C. não firmado)*"
COLUNAS_FONTES_OBJETOS = ["OGU (APOIADO)", "FINANCIAMENTO", "RECURSO ESTADUAL", "NÃO DISCRIMINADO*", "TOTAL"]
# Coluna de contagem de ações nas tabelas de detalhamento do HTML (pedido do
# usuário em 11/11/2026) — só no HTML, o PPTX (_tabela_objetos) não passa
# qtd_grupos e continua sem ela.
COLUNA_QTD_ACOES = "QTD. AÇÕES"
LARGURAS_OBJETOS = [4.6, 2.6, 2.6, 2.6, 2.6, 2.6]
# (título da 1ª coluna, índice em (contratado, a contratar), cor do cabeçalho =
# a da barra Contratado x A Contratar do panorama)
BLOCOS_OBJETOS = [("OBJETO COM T.C. NÃO FIRMADO", 1, LARANJA), ("OBJETO COM T.C. FIRMADO", 0, VERDE)]
ALT_LINHA_OBJETOS = 0.36
ESPACO_BLOCO = 0.25
Y_INICIO_FASE = 1.4
Y_APOS_GRAFICO = 4.05
Y_LIMITE_TABELAS = 10.2   # abaixo disso, só a nota e o rodapé
ROTULO_GRAFICO_ORIGEM = "INVESTIMENTO TOTAL, POR FONTE (T.C. firmado + T.C. não firmado)"
# (altura da linha do total, (fonte do rótulo, fonte dos valores), o mesmo pras fontes)
MEDIDAS_GRAFICO_FASE = (ALT_NIVEL_1, (19, 16), ALT_NIVEL_2, (14, 13))
AMPLIADO_ORIGEM = (0.9, (22, 18), 0.8, (18, 16))
X_BARRA_GRAFICO = 6.4
LARG_BARRA_GRAFICO = 5.2
X_GRAFICO_TOTAL = 11.85
X_GRAFICO_CONTRATADO = 14.4
X_GRAFICO_A_CONTRATAR = 16.9
LARG_GRAFICO_VALOR = 1.6


def _linhas_objetos(m, fase, indice, grupos=None, qtd_grupos=None):
    # Linhas de uma tabela de objetos, do maior pro menor, com o TOTAL no fim;
    # vazia se a fase não tem objeto nessa situação. `grupos` troca a origem
    # ({rótulo: {fonte: (c, a)}}) — a Composição por Eixo/Executor usa os
    # executores do eixo no lugar dos objetos da fase. `qtd_grupos` (mesma
    # forma, mas {rótulo: (qtd_contratado, qtd_a_contratar)}) acrescenta a
    # coluna de quantidade de ações quando passado explicitamente — só o
    # HTML passa (_tabela_objetos, do PPTX, não passa e continua sem essa
    # coluna) — pedido do usuário em 11/11/2026.
    chaves = [k for _, k, *_ in _fontes_por_fase(m)]
    grupos = m["fase_objeto"][fase] if grupos is None else grupos
    objetos = [(objeto, [fontes[k][indice] for k in chaves]) for objeto, fontes in grupos.items()]
    objetos = sorted((o for o in objetos if any(abs(v) >= 0.5 for v in o[1])), key=lambda o: (-sum(o[1]), o[0]))
    if not objetos:
        return []
    totais = [sum(coluna) for coluna in zip(*(valores for _, valores in objetos))]
    if qtd_grupos is None:
        return [[rotulo] + [abreviar_moeda(v) for v in valores + [sum(valores)]]
                for rotulo, valores in objetos + [("TOTAL", totais)]]
    qtd_total = sum(qtd_grupos[rotulo][indice] for rotulo, _ in objetos)
    return [[rotulo, qtd_grupos[rotulo][indice]] + [abreviar_moeda(v) for v in valores + [sum(valores)]]
            for rotulo, valores in objetos] + [["TOTAL", qtd_total]
            + [abreviar_moeda(v) for v in totais + [sum(totais)]]]


def _blocos_alinhados(blocos):
    # blocos: [(cabeçalho, linhas, cor), ...] completos (todas as fontes).
    # Fonte zerada numa tabela continua suprimida nela, mas a coluna fica no
    # lugar, em branco, sempre que outra tabela do mesmo detalhamento a usa —
    # assim OGU, Financiamento etc. ficam alinhados entre as tabelas (pedido
    # do usuário em 11/11/2026). Coluna zerada em todas sai de vez.
    if not blocos:
        return []
    n = len(blocos[0][0])

    def mantidas(linhas):
        return {i for i in range(n)
                if i in (0, n - 1) or any(str(linha[i]).strip() not in ("-", "") for linha in linhas)}

    proprias = [mantidas(linhas) for _, linhas, _ in blocos]
    uniao = sorted(set().union(*proprias))
    return [([cab[i] if i in own else "" for i in uniao],
             [[linha[i] if i in own else "" for i in uniao] for linha in linhas], cor)
            for (cab, linhas, cor), own in zip(blocos, proprias)]


def _tabela_objetos(m, fase, titulo, indice):
    # (cabeçalho, linhas) da tabela de objetos, sem as fontes zeradas nela
    return _sem_colunas_zeradas([titulo] + COLUNAS_FONTES_OBJETOS, _linhas_objetos(m, fase, indice))


def _nota_objetos(m, fase, cabecalhos):
    # Nota do Não discriminado só quando a coluna dele ficou em alguma tabela
    if not any("NÃO DISCRIMINADO*" in cab for cab in cabecalhos):
        return ""
    nota = _nota_nao_discriminado(m)
    if any(fontes["nao_discriminado"][0] <= -0.5 for fontes in m["fase_objeto"][fase].values()):
        nota += " Valor negativo: detalhamento por fonte maior que o Valor Contratado na base."
    return nota


def _larguras_objetos(cabecalho):
    # 1ª coluna fixa; o resto da largura (17,6") dividido igual entre as fontes que ficaram + TOTAL
    resto = sum(LARGURAS_OBJETOS) - LARGURAS_OBJETOS[0]
    return [LARGURAS_OBJETOS[0]] + [resto / (len(cabecalho) - 1)] * (len(cabecalho) - 1)


def _paginar_blocos_objetos(blocos):
    # blocos: [(cabeçalho, linhas, cor), ...] (cabeçalho já sem as colunas zeradas)
    # [[(cabeçalho, linhas, tem_total, cor), ...], ...]: uma tabela só começa num slide
    # se couber um pedaço útil, e a linha de TOTAL nunca fica sozinha no seguinte
    paginas = [[]]
    livre = Y_LIMITE_TABELAS - Y_APOS_GRAFICO
    for cabecalho_tabela, linhas, cor_bloco in blocos:
        titulo = cabecalho_tabela[0]
        resto, continuacao = list(linhas), False
        while resto:
            cabem = int(livre / ALT_LINHA_OBJETOS + 1e-9) - 1   # -1 do cabeçalho
            if cabem < min(3, len(resto)):
                paginas.append([])
                livre = Y_LIMITE_TABELAS - Y_INICIO_FASE
                continue
            n = cabem - 1 if len(resto) - cabem == 1 else min(cabem, len(resto))
            parte, resto = resto[:n], resto[n:]
            cabecalho = [titulo + (" (cont.)" if continuacao else "")] + cabecalho_tabela[1:]
            paginas[-1].append((cabecalho, parte, not resto, cor_bloco))
            livre -= ALT_LINHA_OBJETOS * (len(parte) + 1) + ESPACO_BLOCO
            continuacao = True
    return paginas


def _paginas_composicao_fase(m):
    # [(tema do slide, (fase, c, a, fontes) só no 1º slide da fase, blocos, nota), ...]
    saida = []
    for fase, grafico in zip(m["fases_ordem"], _fases_por_fonte(m)):
        tabelas = [(*_tabela_objetos(m, fase, titulo, i), c) for titulo, i, c in BLOCOS_OBJETOS]
        tabelas = [t for t in tabelas if t[1]]
        paginas = _paginar_blocos_objetos(tabelas)
        nota = _nota_objetos(m, fase, [cab for cab, _, _ in tabelas])
        for i, pagina in enumerate(paginas, 1):
            tema = _tema_paginado(f"COMPOSIÇÃO POR FASE - {grafico[0].upper()}", i, len(paginas))
            saida.append((tema, grafico if i == 1 else None, pagina, nota))
    return saida


def _linha_grafico_fase(s, nivel, y, rotulo, c_val, a_val, base, cheia, clara, altura, tam_rotulo, tam_valor,
                        ordem_tc=False):
    x = 0.9 if nivel == 1 else 1.35
    if ordem_tc:
        # Composição por Fase (pedido do usuário em 09/11/2026): T.C. FIRMADO |
        # barra | T.C. NÃO FIRMADO | TOTAL, nas mesmas posições das tabelas de
        # status/eixo (ver _linha_tabela)
        add_text(s, x, y, X_COL_CONTRATADO - 0.1 - x, altura, rotulo, tam_rotulo, NAVY, negrito=True,
                  ancorar=MSO_ANCHOR.MIDDLE)
        add_text(s, X_COL_CONTRATADO, y, LARG_COL_CONTRATADO, altura, abreviar_moeda(c_val), tam_valor, CINZA_TEXTO,
                  alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
        _desenhar_barra_proporcional(s, X_BARRA_TABELA, y + altura * 0.18, LARG_BARRA_TABELA, altura * 0.64,
                                     c_val, a_val, base, cheia, clara)
        add_text(s, X_COL_A_CONTRATAR, y, LARG_COL_A_CONTRATAR, altura, abreviar_moeda(a_val), tam_valor, CINZA_TEXTO,
                  ancorar=MSO_ANCHOR.MIDDLE)
        add_text(s, X_COL_TOTAL, y, LARG_COL_TOTAL, altura, abreviar_moeda(c_val + a_val), tam_valor, NAVY,
                  negrito=True, alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
        return
    add_text(s, x, y, X_BARRA_GRAFICO - 0.1 - x, altura, rotulo, tam_rotulo, NAVY, negrito=True,
              ancorar=MSO_ANCHOR.MIDDLE)
    _desenhar_barra_proporcional(s, X_BARRA_GRAFICO, y + altura * 0.18, LARG_BARRA_GRAFICO, altura * 0.64, c_val, a_val,
                                 base, cheia, clara)
    add_text(s, X_GRAFICO_TOTAL, y, LARG_GRAFICO_VALOR + 0.5, altura, abreviar_moeda(c_val + a_val), tam_valor, NAVY,
              negrito=True, ancorar=MSO_ANCHOR.MIDDLE)
    for x_valor, valor in ((X_GRAFICO_CONTRATADO, c_val), (X_GRAFICO_A_CONTRATAR, a_val)):
        add_text(s, x_valor, y, LARG_GRAFICO_VALOR, altura, abreviar_moeda(valor), tam_valor, CINZA_TEXTO,
                  ancorar=MSO_ANCHOR.MIDDLE)


def _grafico_total_fontes(m):
    # Gráfico do slide de origem do recurso: o total da carteira no lugar da fase
    fontes = [(ROTULOS_CURTOS_FONTE[k], c_val, a_val, cheia, clara)
              for _, k, cheia, clara, c_val, a_val in _fontes_por_fase(m)]
    return ("Total da carteira", sum(f[1] for f in fontes), sum(f[2] for f in fontes), fontes)


def _desenhar_grafico_fase(s, m, y, grafico, rotulo_secao=ROTULO_GRAFICO_FASE, legenda=None, medidas=MEDIDAS_GRAFICO_FASE,
                           ordem_tc=False):
    # Devolve o y logo abaixo da última linha. ordem_tc=True: colunas T.C.
    # FIRMADO | barra | T.C. NÃO FIRMADO | TOTAL (Composição por Fase)
    rotulo, c_val, a_val, fontes = grafico
    alt_1, tam_1, alt_2, tam_2 = medidas
    if legenda:
        add_text(s, 0.9, y, 10.6, 0.4, rotulo_secao, 17, CINZA_TEXTO, negrito=True)
        add_text(s, 9.9, y, 8.6, 0.4, legenda, 12, CINZA_TEXTO, alinhar=PP_ALIGN.RIGHT, ancorar=MSO_ANCHOR.MIDDLE)
    else:
        add_text(s, 0.9, y, 17.6, 0.4, rotulo_secao, 17, CINZA_TEXTO, negrito=True)
    y += 0.42
    if ordem_tc:
        for x_valor, largura, titulo, alinhar in (
                (X_COL_CONTRATADO, LARG_COL_CONTRATADO, "T.C. FIRMADO", PP_ALIGN.RIGHT),
                (X_COL_A_CONTRATAR, LARG_COL_A_CONTRATAR, "T.C. NÃO FIRMADO", PP_ALIGN.LEFT),
                (X_COL_TOTAL, LARG_COL_TOTAL, "TOTAL", PP_ALIGN.RIGHT)):
            add_text(s, x_valor, y, largura, 0.28, titulo, 11, CINZA_TEXTO, negrito=True, alinhar=alinhar,
                      ancorar=MSO_ANCHOR.MIDDLE)
    else:
        for x_valor, titulo in ((X_GRAFICO_TOTAL, "TOTAL"), (X_GRAFICO_CONTRATADO, "T.C. FIRMADO"),
                                (X_GRAFICO_A_CONTRATAR, "T.C. NÃO FIRMADO")):
            add_text(s, x_valor, y, LARG_GRAFICO_VALOR, 0.28, titulo, 11, CINZA_TEXTO, negrito=True,
                      ancorar=MSO_ANCHOR.MIDDLE)
    add_rect(s, 0.9, y + 0.32, 17.6, 0.012, fill=CINZA_BORDA)
    y += 0.4
    _linha_grafico_fase(s, 1, y, rotulo, c_val, a_val, m["total_investimento"], CINZA_FASE_CONTRATADO,
                        CINZA_FASE_A_CONTRATAR, alt_1, *tam_1, ordem_tc=ordem_tc)
    y += alt_1 + AVANCO_NIVEL_1 - ALT_NIVEL_1
    for rotulo_fonte, c_fonte, a_fonte, cheia, clara in fontes:
        if not _linha_com_valor(c_fonte, a_fonte):
            continue
        _linha_grafico_fase(s, 2, y, rotulo_fonte, c_fonte, a_fonte, c_val + a_val, cheia, clara, alt_2, *tam_2,
                            ordem_tc=ordem_tc)
        y += alt_2
    return y


def slide_composicao_fase(prs, m):
    for tema, grafico, blocos, nota in _paginas_composicao_fase(m):
        s = novo_slide(prs, tema)
        y = Y_INICIO_FASE
        if grafico:
            _desenhar_grafico_fase(s, m, y, grafico, ordem_tc=True)
            y = Y_APOS_GRAFICO
        for cabecalho, linhas, tem_total, cor_bloco in blocos:
            altura = ALT_LINHA_OBJETOS * (len(linhas) + 1)
            tabela_nativa(s, 0.9, y, 17.6, altura, cabecalho, linhas, larguras=_larguras_objetos(cabecalho),
                          tam_fonte=14, linha_bold_indices={len(linhas) - 1} if tem_total else None,
                          cor_cabecalho=cor_bloco)
            y += altura + ESPACO_BLOCO
        if nota:
            add_text(s, 0.9, y - ESPACO_BLOCO + 0.1, 17.6, 0.5, nota, 12, CINZA_TEXTO)


def slide_eixo_fonte(prs, m):
    _slides_tabela_eixo(prs, m, "INVESTIMENTO POR EIXO E FONTE",
                        "INVESTIMENTO TOTAL, POR EIXO E FONTE (T.C. firmado + T.C. não firmado)*", LEGENDA_EIXO_FONTE,
                        _grupos_eixo_fonte(m))


def slide_fonte_eixo(prs, m):
    _slides_tabela_eixo(prs, m, "INVESTIMENTO POR FONTE E EIXO",
                        "INVESTIMENTO TOTAL, POR FONTE E EIXO (T.C. firmado + T.C. não firmado)*", LEGENDA_FASES,
                        _grupos_fonte_eixo(m))


def slide_3_execucao_contratado(prs, m):
    s = novo_slide(prs, "EXECUÇÃO DO T.C. FIRMADO, POR FONTE")
    add_text(s, 0.9, 1.5, 10, 0.4, "TOTAL COM T.C. FIRMADO", 17, CINZA_TEXTO, negrito=True)
    add_text(s, 0.9, 1.85, 9, 1.0, abreviar_moeda(m["total_contratado"]), 44, VERDE, negrito=True)
    add_text(s, 10.2, 2.15, 8.8, 0.7,
              f"Detalhamento por fonte disponível para {pct(m['total_contratado']*m['cobertura_detalhamento_pct'], m['total_contratado'])} "
              "do valor com T.C. firmado.", 15, CINZA_TEXTO)

    y = 3.3
    total_c = m["total_contratado"]
    segmentos = [
        ("APOIADO (OGU) - T.C. FIRMADO", m["contratado_ogu"], COR_OGU),
        ("FINANCIAMENTO - T.C. FIRMADO", m["contratado_financiamento"], COR_FINANCIAMENTO),
        ("RECURSO ESTADUAL - T.C. FIRMADO", m["contratado_estadual"], COR_ESTADUAL),
        ("NÃO DISCRIMINADO", m["contratado_nao_discriminado"], COR_NAO_DISCRIMINADO),
    ]
    for rotulo, valor, c in segmentos:
        if abs(valor) < 0.5:
            continue
        barra_horizontal(s, 0.9, y, 17.6, 0.75, rotulo, valor, total_c, c, largura_rotulo=5.4)
        y += 1.05

    add_pendencia_tag(s, 0.9, y + 0.2, w=2.6)
    add_text(s, 3.7, y + 0.2, 14.0, 0.85,
              f"{m['qtd_sem_detalhamento']} ação sem nenhuma categoria de origem preenchida e mais ações com "
              "divergência entre Valor Contratado e o detalhamento — já sinalizadas no Controle de Qualidade "
              "do painel, aguardando correção de cadastro.", 14, VERMELHO)
    return s


def slide_4_a_contratar(prs, m):
    s = novo_slide(prs, "RECURSOS COM T.C. NÃO FIRMADO")
    add_text(s, 0.9, 1.5, 12, 0.4, "VALOR TOTAL COM T.C. NÃO FIRMADO", 17, CINZA_TEXTO, negrito=True)
    add_text(s, 0.9, 1.85, 12, 1.3, abreviar_moeda(m["total_a_contratar"]), 58, LARANJA, negrito=True)
    add_text(s, 0.9, 3.1, 17.6, 0.4, pct(m["total_a_contratar"], m["total_investimento"]) +
              " do investimento total da carteira ainda não tem instrumento assinado", 15, CINZA_TEXTO)

    y = 4.1
    add_text(s, 0.9, y, 8, 0.35, "POR FONTE", 17, NAVY, negrito=True)
    y2 = y + 0.6
    for rotulo, valor, c in [
        ("OGU (Apoiado)", m["a_contratar_ogu"], COR_OGU_CLARO),
        ("Financiamento", m["a_contratar_financiamento"], COR_FINANCIAMENTO_CLARO),
        ("Recurso Estadual", m["a_contratar_estadual"], COR_ESTADUAL_CLARO),
    ]:
        if abs(valor) < 0.5:
            continue
        barra_horizontal(s, 0.9, y2, 8.6, 0.7, rotulo, valor, m["total_a_contratar"], c, largura_rotulo=2.9,
                          tam_rotulo=14, largura_valor=2.5, tam_valor=14)
        y2 += 0.95

    add_text(s, 9.9, y, 8.6, 0.35, "POR EIXO (top 5 em valor com T.C. não firmado)", 17, NAVY, negrito=True)
    por_eixo_ord = m["por_eixo"].sort_values("A_CONTRATAR", ascending=False).head(5)
    y3 = y + 0.6
    for eixo, linha in por_eixo_ord.iterrows():
        barra_horizontal(s, 9.9, y3, 8.6, 0.75, eixo, float(linha["A_CONTRATAR"]), m["total_a_contratar"],
                          TEAL, largura_rotulo=3.7, tam_rotulo=13, largura_valor=2.3, tam_valor=13)
        y3 += 1.0
    return s


def slide_5_tabela_resumo_fonte(prs, m):
    s = novo_slide(prs, "TABELA-RESUMO POR FONTE")
    cabecalho = ["FONTE", "T.C. FIRMADO", "T.C. NÃO FIRMADO", "TOTAL", "% DO TOTAL"]
    total_geral = m["total_investimento"]
    linhas_dados = [
        ("OGU (Apoiado)", m["contratado_ogu"], m["a_contratar_ogu"]),
        ("Financiamento", m["contratado_financiamento"], m["a_contratar_financiamento"]),
        ("Recurso Estadual", m["contratado_estadual"], m["a_contratar_estadual"]),
        ("Não discriminado (T.C. firmado)", m["contratado_nao_discriminado"], 0.0),
    ]
    linhas_dados = [d for d in linhas_dados if _linha_com_valor(d[1], d[2])]
    linhas = []
    for nome, c_val, a_val in linhas_dados:
        tot = c_val + a_val
        linhas.append([nome, abreviar_moeda(c_val), abreviar_moeda(a_val), abreviar_moeda(tot),
                        pct(tot, total_geral)])
    linhas.append(["SUBTOTAL FEDERAL (OGU)", abreviar_moeda(m["contratado_parcela_federal"]),
                    abreviar_moeda(m["a_contratar_parcela_federal"]), abreviar_moeda(m["total_parcela_federal"]),
                    pct(m["total_parcela_federal"], total_geral)])
    linhas.append(["SUBTOTAL ESTADUAL (Financiamento + Contrapartida + Complementar)",
                    abreviar_moeda(m["contratado_parcela_estadual"]),
                    abreviar_moeda(m["a_contratar_parcela_estadual"]), abreviar_moeda(m["total_parcela_estadual"]),
                    pct(m["total_parcela_estadual"], total_geral)])
    linhas.append(["TOTAL GERAL", abreviar_moeda(m["total_contratado"]), abreviar_moeda(m["total_a_contratar"]),
                    abreviar_moeda(total_geral), "100,0%"])

    tabela_nativa(s, 0.9, 2.0, 18.2, 5.6, cabecalho, linhas,
                  larguras=[6.2, 3.0, 3.0, 3.0, 3.0],
                  tam_fonte=16, linha_bold_indices={len(linhas) - 3, len(linhas) - 2, len(linhas) - 1})
    if any(d[0].startswith("Não discriminado") for d in linhas_dados):
        add_text(s, 0.9, 7.9, 17, 0.4,
                  "\"Não discriminado\" = T.C. firmado sem detalhamento por fonte preenchido na base"
                  + (f" (ver slide {_slide_execucao(m)})." if _slide_execucao(m) else "."),
                  13, CINZA_TEXTO)
    return s


# ---------------------------------------------------------------------------
# Slide "QUADRO RESUMO DE INVESTIMENTOS POR FASE" — pedido do usuário em
# 04/11/2026, com o formato do quadro "Consolidado Recurso Federal Novo PAC",
# mas calculado da planilha: mesmos números dos slides de composição (fase x
# fonte, contratado + a contratar), seguindo os filtros. Não discriminado em
# coluna própria pra fechar com o investimento total.
# ---------------------------------------------------------------------------
TEMA_QUADRO_RESUMO = "QUADRO RESUMO DE INVESTIMENTOS POR FASE"
SUBTITULO_QUADRO_RESUMO = "INVESTIMENTO POR FASE E FONTE (T.C. firmado + T.C. não firmado)*"
LEGENDA_QUADRO_RESUMO = "Valores expressos em reais (R$)"
LEGENDA_QUADRO_ABREVIADA = "Valores expressos em reais (Mi = milhões · Bi = bilhões)"
CABECALHO_QUADRO_RESUMO = ["FASE", "OGU (APOIADO)", "FINANCIAMENTO", "CONTRAPARTIDA + COMPLEMENTAR",
                           "NÃO DISCRIMINADO", "TOTAL DA FASE"]


def _reais_inteiros(valor):
    # Reais inteiros, como no quadro de referência; zero vira "-", como no resto do deck
    arredondado = round(float(valor))
    if arredondado == 0:
        return "-"
    return ("-" if arredondado < 0 else "") + "R$ " + f"{abs(arredondado):,}".replace(",", ".")


def _mi_bi_2_casas(valor):
    # R$ x,xx Bi a partir de 1 bilhão (já contando o arredondamento pra 2
    # casas) e R$ x,xx Mi abaixo disso — slide Visão Geral. O que arredonda pra
    # zero vira "-", como no resto do deck.
    absoluto = abs(float(valor))
    u_bi, u_mi, _ = _unidades_moeda()
    if absoluto >= 999_995_000:
        numero, unidade = absoluto / 1e9, u_bi
    else:
        numero, unidade = absoluto / 1e6, u_mi
    texto = f"{numero:,.2f}"
    if texto == "0.00":
        return "-"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if valor < 0 else "") + f"R$ {texto} {unidade}"


def _linhas_quadro_resumo(m, formatar=_reais_inteiros):
    # Fontes na ordem de _fontes_por_fase: OGU, Financiamento, Estadual, Não discriminado
    por_fase = [(rotulo, [c + a for _, c, a, _, _ in fontes]) for rotulo, _, _, fontes in _fases_por_fonte(m)]
    totais = [sum(col) for col in zip(*(valores for _, valores in por_fase))]
    return [[rotulo] + [formatar(v) for v in valores + [sum(valores)]]
            for rotulo, valores in por_fase + [("TOTAL GERAL", totais)]]


def _desenhar_quadro_resumo(s, m, y, alt_linha=0.7, folga_tabela=0.6, formatar=_reais_inteiros,
                            legenda=LEGENDA_QUADRO_RESUMO, tam_tabela=16, tam_nota=12):
    # Subtítulo, legenda, tabela e nota; devolve o y logo abaixo da nota
    add_text(s, 0.9, y, 10.6, 0.4, SUBTITULO_QUADRO_RESUMO, 17, CINZA_TEXTO, negrito=True)
    add_text(s, 9.9, y, 8.6, 0.4, legenda, tam_nota, CINZA_TEXTO, alinhar=PP_ALIGN.RIGHT,
              ancorar=MSO_ANCHOR.MIDDLE)
    cabecalho, linhas, larguras = _sem_colunas_zeradas(CABECALHO_QUADRO_RESUMO, _linhas_quadro_resumo(m, formatar),
                                                       [3.2, 2.9, 3.0, 3.1, 2.4, 3.0])
    alt_tabela = alt_linha * (len(linhas) + 1)
    tabela_nativa(s, 0.9, y + folga_tabela, 17.6, alt_tabela, cabecalho, linhas,
                  larguras=larguras, tam_fonte=tam_tabela, linha_bold_indices={len(linhas) - 1})
    y_nota = y + folga_tabela + alt_tabela + 0.2
    if "NÃO DISCRIMINADO" in cabecalho:
        add_text(s, 0.9, y_nota, 17.6, 0.3, _nota_nao_discriminado(m, com_remissao=False), tam_nota, CINZA_TEXTO)
    return y_nota + 0.3


def slide_quadro_resumo_fase(prs, m):
    s = novo_slide(prs, TEMA_QUADRO_RESUMO)
    _desenhar_quadro_resumo(s, m, 1.55)
    return s


def slide_visao_geral(prs, m):
    # Pedido do usuário em 05/11/2026: quadro por fase em cima, panorama embaixo
    s = novo_slide(prs, "VISÃO GERAL DA CARTEIRA")
    y = _desenhar_quadro_resumo(s, m, 1.35, alt_linha=0.55, folga_tabela=0.45, formatar=_mi_bi_2_casas,
                                legenda=LEGENDA_QUADRO_ABREVIADA, tam_tabela=20, tam_nota=14)
    _desenhar_panorama(s, m, y + 0.15, compacto=True)
    return s


def slide_6_por_eixo(prs, m):
    s = novo_slide(prs, "DETALHE POR EIXO DO PAC")
    cabecalho = ["EIXO", "Nº AÇÕES", "INVESTIMENTO", "T.C. FIRMADO", "T.C. NÃO FIRMADO"]
    linhas = []
    for eixo, linha in m["por_eixo"].iterrows():
        linhas.append([eixo, int(linha["QTD"]), abreviar_moeda(linha["INVESTIMENTO"]),
                        abreviar_moeda(linha["CONTRATADO"]), abreviar_moeda(linha["A_CONTRATAR"])])
    tabela_nativa(s, 0.9, 1.9, 18.2, 6.6, cabecalho, linhas,
                  larguras=[6.5, 2.2, 3.17, 3.17, 3.16], tam_fonte=15)
    return s


def slide_7_top10(prs, m):
    s = novo_slide(prs, "MAIORES AÇÕES COM T.C. NÃO FIRMADO")
    cabecalho = ["AÇÃO", "MUNICÍPIO", "T.C. NÃO FIRMADO", "STATUS", "FASE"]
    linhas = []
    top10 = m["top10_a_contratar"]
    for _, r in top10.iterrows():
        linhas.append([str(r[pac.col_objeto]), str(r["MUNICIPIO"]), abreviar_moeda(r["_A_CONTRATAR"]),
                        str(r["STATUS_TEXTO"]).title(), str(r["FASE_TEXTO"]).title()])
    tabela_nativa(s, 0.9, 1.7, 18.2, 6.9, cabecalho, linhas,
                  larguras=[5.2, 3.5, 3.0, 3.2, 3.3], tam_fonte=14)

    concluidas_com_saldo = top10[top10["STATUS_TEXTO"].isin(["CONCLUÍDA", "INAUGURADA"])]
    if len(concluidas_com_saldo) > 0:
        add_pendencia_tag(s, 0.9, 8.75, w=2.6)
        add_text(s, 3.7, 8.75, 14.5, 0.5,
                  f"{len(concluidas_com_saldo)} ação(ões) nesta lista aparece(m) como Concluída/Inaugurada mas "
                  "ainda com T.C. não firmado na base — verificar cadastro antes de divulgar.",
                  14, VERMELHO)
    return s


# ---------------------------------------------------------------------------
# Execução do Objeto — possibilidades de entrega por semestre (pedido do
# usuário em 11/11/2026, ver entregas_execucao em calcular_metricas). No
# HTML vira cards (_html_entregas_execucao); no PPTX, tabela por semestre —
# com até 133 obras (e crescendo), uma tabela nativa só não paginaria
# sozinha, por isso o corte manual em páginas de LINHAS_POR_PAGINA_ENTREGA.
# ---------------------------------------------------------------------------
LINHAS_POR_PAGINA_ENTREGA = 16
CABECALHO_ENTREGA = ["OBJETO", "MUNICÍPIO", "AVANÇO", "CONCLUSÃO PREVISTA", "INVESTIMENTO"]
LARGURAS_ENTREGA = [6.3, 4.2, 2.1, 2.9, 2.7]


def _linha_entrega(item):
    avanco = _pct_1casa(item["avanco"]) + "%" if item["avanco"] is not None else "-"
    # "(fase)"/"(atual)" indica qual prazo foi usado — ver comentário em
    # calcular_metricas sobre a união Execução do Objeto + status Andamento
    # (pedido do usuário em 12/11/2026).
    sufixo = " (fase)" if item["na_fase_execucao"] else " (atual)"
    conclusao = (item["conclusao"].strftime("%d/%m/%Y") + sufixo) if item["conclusao"] is not None else "A definir"
    return [item["objeto"], item["municipio"] or "Não informado", avanco, conclusao,
            abreviar_moeda(item["investimento"])]


def _paginas_entregas_execucao(m):
    # [(rótulo do semestre, página, total de páginas do semestre, itens), ...]
    ent = m["entregas_execucao"]
    paginas = []
    for chave in ent["ordem"]:
        itens = ent["grupos"][chave]
        total = max(1, -(-len(itens) // LINHAS_POR_PAGINA_ENTREGA))
        for i in range(total):
            trecho = itens[i * LINHAS_POR_PAGINA_ENTREGA:(i + 1) * LINHAS_POR_PAGINA_ENTREGA]
            paginas.append((ent["rotulos"][chave], i + 1, total, trecho))
    return paginas


def slide_entregas_execucao(prs, m):
    paginas = _paginas_entregas_execucao(m)
    if not paginas:
        s = novo_slide(prs, "EXECUÇÃO DO OBJETO — POSSIBILIDADES DE ENTREGA")
        add_text(s, 0.9, 1.9, 17.6, 0.6,
                  "Nenhuma obra em execução do objeto ou com status Andamento neste recorte.", 16, CINZA_TEXTO)
        return
    for rotulo_semestre, pagina_i, pagina_n, trecho in paginas:
        tema = f"EXECUÇÃO DO OBJETO — {rotulo_semestre}"
        if pagina_n > 1:
            tema += f" ({pagina_i}/{pagina_n})"
        s = novo_slide(prs, tema)
        y = 1.55
        if pagina_i == 1:
            add_text(s, 0.9, y, 17.6, 0.4,
                      f"{m['qtd_execucao_objeto']} obras em execução do objeto ou com status Andamento — "
                      "conclusão (fase) para quem já está em Execução do Objeto, conclusão (atual) para quem "
                      "ainda está em Andamento numa fase anterior", 15, CINZA_TEXTO)
            y += 0.55
        linhas = [_linha_entrega(item) for item in trecho]
        tabela_nativa(s, 0.9, y, 17.6, min(0.55 + 0.42 * len(linhas), 9.3 - y),
                      CABECALHO_ENTREGA, linhas, larguras=LARGURAS_ENTREGA, tam_fonte=13)


def slide_8_pendencias(prs, m):
    s = novo_slide(prs, "PENDÊNCIAS QUE CONDICIONAM A CONTRATAÇÃO")
    cards = [
        ("CLÁUSULA SUSPENSIVA VIGENTE", m["qtd_clausula_vigente"], abreviar_moeda(m["valor_clausula_vigente"]),
         "ações com condição contratual ainda não resolvida"),
        ("OBRA NÃO INICIADA", m["qtd_obra_nao_iniciada"], None,
          "mais de 40 dias desde a Emissão de O.S., sem avanço registrado"),
        ("PRAZO DE PENDÊNCIA/TAREFA VENCIDO", m["qtd_prazo_pendencia_vencido"], None,
          "tarefas com prazo já ultrapassado"),
        ("SEM CATEGORIA DE ORIGEM DO RECURSO", m["qtd_sem_detalhamento"], None,
          "impede identificar a fonte do valor com T.C. firmado"),
    ]
    largura_card = 4.1
    espaco = 0.3
    y = 2.0
    for i, (rotulo, qtd, valor, desc) in enumerate(cards):
        x = 0.9 + i * (largura_card + espaco)
        add_rect(s, x, y, largura_card, 3.8, fill=PENDENCIA_FUNDO, line=VERMELHO, arredondado=True, line_w=1.25)
        add_text(s, x + 0.25, y + 0.25, largura_card - 0.5, 0.9, str(qtd), 44, VERMELHO, negrito=True)
        add_text(s, x + 0.25, y + 1.2, largura_card - 0.5, 0.3, "ações", 14, CINZA_TEXTO)
        if valor:
            add_text(s, x + 0.25, y + 1.55, largura_card - 0.5, 0.4, valor, 20, VERMELHO, negrito=True)
        add_text(s, x + 0.25, y + 2.15, largura_card - 0.5, 0.55, rotulo, 14, NAVY, negrito=True)
        add_text(s, x + 0.25, y + 2.75, largura_card - 0.5, 0.95, desc, 12, CINZA_TEXTO)
    return s


def slide_9_sintese(prs, m):
    s = novo_slide(prs, "SÍNTESE E PLEITO")
    mensagens = [
        (abreviar_moeda(m["total_a_contratar"]), "ainda estão com T.C. não firmado na carteira do PAC-BA"),
        (abreviar_moeda(m["a_contratar_parcela_federal"]), "desse valor dependem de fonte Federal (OGU)"),
        (f"{m['gestao_federal_qtd']}", "ações sob execução direta de órgãos federais na carteira"),
        (abreviar_moeda(m["valor_clausula_vigente"]), f"com T.C. firmado têm cláusula suspensiva vigente "
          f"({m['qtd_clausula_vigente']} ações) — recurso condicionado"),
    ]
    y = 1.9
    for valor, texto in mensagens:
        add_rect(s, 0.9, y, 17.6, 1.3, fill=CINZA_CLARO, arredondado=True)
        add_text(s, 1.2, y + 0.12, 5.0, 1.06, valor, 32, VERDE, negrito=True, ancorar=MSO_ANCHOR.MIDDLE)
        add_text(s, 6.4, y + 0.12, 11.8, 1.06, texto, 17, NAVY, ancorar=MSO_ANCHOR.MIDDLE)
        y += 1.5
    return s


# ---------------------------------------------------------------------------
# Planilha de apoio
# ---------------------------------------------------------------------------
def gerar_xlsx_apoio(m, caminho_saida):
    import pandas as pd

    resumo_fonte = pd.DataFrame([
        {"FONTE": "OGU (Apoiado)", "CONTRATADO": m["contratado_ogu"], "A_CONTRATAR": m["a_contratar_ogu"]},
        {"FONTE": "Financiamento", "CONTRATADO": m["contratado_financiamento"],
         "A_CONTRATAR": m["a_contratar_financiamento"]},
        {"FONTE": "Recurso Estadual", "CONTRATADO": m["contratado_estadual"],
         "A_CONTRATAR": m["a_contratar_estadual"]},
        {"FONTE": "Não discriminado (T.C. firmado)", "CONTRATADO": m["contratado_nao_discriminado"],
         "A_CONTRATAR": 0.0},
    ])
    resumo_fonte["TOTAL"] = resumo_fonte["CONTRATADO"] + resumo_fonte["A_CONTRATAR"]

    por_eixo = m["por_eixo"].reset_index()
    top10 = m["top10_a_contratar"][[pac.col_objeto, "MUNICIPIO", "_A_CONTRATAR", "STATUS_TEXTO", "FASE_TEXTO"]]

    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        resumo_fonte.to_excel(writer, sheet_name="Resumo por Fonte", index=False)
        por_eixo.to_excel(writer, sheet_name="Por Eixo", index=False)
        top10.to_excel(writer, sheet_name="Top 10 A Contratar", index=False)
        pd.DataFrame([m]).drop(columns=["por_eixo", "top10_a_contratar"]).to_excel(
            writer, sheet_name="Metricas Gerais", index=False
        )


# ---------------------------------------------------------------------------
# Versão HTML da mesma apresentação — mesmos 9 "slides", mesmas métricas
# (reaproveita calcular_metricas), mesma paleta de cores. Existe por causa de
# uma limitação real do PPTX: texto em caixa de posição/tamanho FIXOS (como
# o PowerPoint exige) tem que ter o tamanho de fonte calculado à mão pra não
# estourar — o HTML não tem esse problema (flexbox quebra linha sozinho,
# a barra usa % de largura em vez de polegada calculada), então serve tanto
# como conferência visual rápida (abre em qualquer navegador, sem precisar
# de PowerPoint/Canva) quanto como versão alternativa pra quem só precisa
# mostrar os números na tela, sem editar/enviar um arquivo de slides.
# ---------------------------------------------------------------------------
def _html_esc(texto):
    import html as _html_mod
    return _html_mod.escape(str(texto))


def _html_barra(rotulo, valor, total, cor_barra, tam_rotulo_px=280):
    fracao = (valor / total * 100) if total else 0
    return f'''<div class="barra-linha">
      <div class="barra-rotulo" style="width:{tam_rotulo_px}px">{_html_esc(rotulo)}</div>
      <div class="barra-trilho"><div class="barra-fill" style="width:{fracao:.2f}%;background:#{cor_barra}"></div></div>
      <div class="barra-valor">{_html_esc(abreviar_moeda(valor))}&nbsp;&nbsp;({_html_esc(pct(valor, total))})</div>
    </div>'''


def _html_segmentos_barra(c_val, a_val, base, cheia, clara):
    # Contratado + a contratar em relação à base; segmento com valor nunca some
    fc, fa = _fracoes_barra(c_val, a_val, base)
    return "".join(f'<div class="barra-fill" style="width:{f * 100:.4f}%;min-width:3px;background:#{c}" title="{t}"></div>'
                   for f, c, t in ((fc, cheia, "T.C. firmado"), (fa, clara, "T.C. não firmado")) if f > 0)


def _html_linha_tabela(rotulo, c_val, a_val, base, cheia, clara):
    # Igual ao PPTX, ver _linha_tabela, mas a barra segue a mesma lógica de
    # cor do T.C. firmado/não firmado (verde/laranja) em vez da cor por fonte
    # (cheia/clara seguem recebidos só pra manter a assinatura e o PPTX
    # intocado) — pedido do usuário em 08/11/2026.
    return f'''<div class="barra-linha">
      <div class="barra-rotulo" style="width:340px">{_html_esc(rotulo)}</div>
      <div class="barra-col-valor col-contratado">{_html_esc(abreviar_moeda(c_val))}</div>
      <div class="barra-trilho">{_html_segmentos_barra(c_val, a_val, base, VERDE, LARANJA)}</div>
      <div class="barra-col-valor col-a-contratar">{_html_esc(abreviar_moeda(a_val))}</div>
      <div class="barra-col-valor">{_html_esc(abreviar_moeda(c_val + a_val))}</div>
    </div>'''


def _html_blocos_grupos(pagina, total):
    # Grupos de 2 níveis de uma página (rótulo > linhas), ver _desenhar_grupos
    return "".join(f'''<div class="bloco-fonte-fase compacto denso">
      {_html_linha_tabela(rotulo, c_val, a_val, total, cheia, clara)}
      <div class="nivel-2">{"".join(_html_linha_tabela(r, c, a, c_val + a_val, f, l) for r, c, a, f, l in linhas)}</div>
    </div>''' for rotulo, c_val, a_val, cheia, clara, linhas in pagina)


def _html_linha_grafico_fase(nivel, rotulo, c_val, a_val, base, cheia, clara):
    # Linha do gráfico dos slides por fase (igual ao PPTX, ver _linha_grafico_fase).
    # T.C. FIRMADO/NÃO FIRMADO nas mesmas cores da Visão Geral (verde/laranja),
    # tanto no texto quanto na barra agora (cheia/clara seguem recebidos só
    # pra manter a assinatura e o PPTX intocado) — pedido do usuário em
    # 08/11/2026.
    return f'''<div class="grafico-fase-linha nivel-{nivel}">
      <div class="gf-rotulo">{_html_esc(rotulo)}</div>
      <div class="barra-trilho">{_html_segmentos_barra(c_val, a_val, base, VERDE, LARANJA)}</div>
      <div class="gf-total">{_html_esc(abreviar_moeda(c_val + a_val))}</div>
      <div style="color:#{VERDE};font-weight:700">{_html_esc(abreviar_moeda(c_val))}</div>
      <div style="color:#{LARANJA};font-weight:700">{_html_esc(abreviar_moeda(a_val))}</div>
    </div>'''


def _html_grafico_fase(m, grafico, rotulo_secao=ROTULO_GRAFICO_FASE, legenda=None):
    rotulo, c_val, a_val, fontes = grafico
    html_legenda = (f'<span style="font-size:13px;font-weight:400;color:#5B6576;text-transform:none">{_html_esc(legenda)}</span>'
                    if legenda else "")
    # rotulo_secao vazio/None = sem o subtítulo (usado quando ele já apareceu
    # uma vez antes, fora do gráfico — ver slides por fase em
    # montar_html_apresentacao)
    titulo_html = (f'''<div class="rotulo-secao" style="display:flex;justify-content:space-between;align-items:baseline">
        <span>{_html_esc(rotulo_secao)}</span>{html_legenda}
      </div>''' if rotulo_secao else "")
    return f'''{titulo_html}
      <div class="grafico-fase-linha gf-cabecalho"><div></div><div></div><div>TOTAL</div><div>T.C. FIRMADO</div><div>T.C. NÃO FIRMADO</div></div>
      {_html_linha_grafico_fase(1, rotulo, c_val, a_val, m["total_investimento"], CINZA_FASE_CONTRATADO, CINZA_FASE_A_CONTRATAR)}
      {"".join(_html_linha_grafico_fase(2, r, c, a, c_val + a_val, cheia, clara) for r, c, a, cheia, clara in fontes
               if _linha_com_valor(c, a))}'''


def _html_card_composicao(titulo, subtitulo, id_conteudo):
    """Card de uma das composições do Panorama (Fase, Eixo/Executor,
    Executor/Objeto): abre/fecha a composição logo abaixo, uma por vez —
    mesmo mecanismo dos cards de fase (faseCardAlternar) — pedido do usuário
    em 17/11/2026."""
    rotulo = titulo.lower()
    return f'''<div class="fase-card clicavel comp-card" role="button" tabindex="0" aria-expanded="false"
          aria-controls="{id_conteudo}" data-detalhe="{id_conteudo}" title="Ver {_html_esc(rotulo)}">
        <div class="fc-topo"><span class="fc-nome">{_html_esc(titulo)}</span>
          <span class="fc-seta" aria-hidden="true">▾</span></div>
        <div class="cc-sub">{_html_esc(subtitulo)}</div>
      </div>'''


def _html_grade_cards(cards, detalhes, max_colunas=4):
    """Linha(s) de cards (_html_card_fase) + os detalhamentos que eles abrem,
    logo abaixo — Composição por Eixo/Executor e Executor/Objeto (pedido do
    usuário em 17/11/2026). Até max_colunas por linha."""
    return (f'<div class="fase-cards" style="--n-fases:{max(1, min(max_colunas, len(cards)))}">'
            f'{"".join(cards)}</div>{"".join(detalhes)}')


def _html_card_fase(grafico, id_detalhe=None, detalhe_txt="objeto"):
    # detalhe_txt: "objeto" (fase, executor) ou "executor" (eixo) — os cards
    # também servem às composições por Eixo/Executor e Executor/Objeto
    # (pedido do usuário em 17/11/2026)
    # Card de uma fase da Composição por Fase (só HTML) — pedido do usuário
    # em 17/11/2026: os cards ficam lado a lado e o clique no card abre o
    # detalhamento por objeto da fase (id_detalhe; None = fase sem objetos,
    # card não clicável). Mesmos dados, cores, escala das barras (fonte
    # sobre o total da fase) e formatação de _html_grafico_fase.
    rotulo, c_val, a_val, fontes = grafico
    linhas = "".join(f'''<div class="fc-fonte">
          <div class="fc-fonte-cab"><span class="fc-fonte-nome">{_html_esc(r)}</span>
            <span class="fc-fonte-total">{_html_esc(abreviar_moeda(c + a))}</span></div>
          <div class="barra-trilho">{_html_segmentos_barra(c, a, c_val + a_val, VERDE, LARANJA)}</div>
          <div class="fc-fonte-valores"><span class="fc-firmado{"" if _linha_com_valor(c, 0) else " fc-zero"}" style="color:#{VERDE}">{_html_esc(abreviar_moeda(c))}</span>
            <span class="fc-nao-firmado{"" if _linha_com_valor(a, 0) else " fc-zero"}" style="color:#{LARANJA}">{_html_esc(abreviar_moeda(a))}</span></div>
        </div>''' for r, c, a, _, _ in fontes if _linha_com_valor(c, a))
    atributos = (f' role="button" tabindex="0" aria-expanded="false" aria-controls="{id_detalhe}" '
                 f'data-detalhe="{id_detalhe}" title="Ver detalhamento por {detalhe_txt} — {_html_esc(rotulo)}"'
                 if id_detalhe else "")
    return f'''<div class="fase-card{" clicavel" if id_detalhe else ""}"{atributos}>
        <div class="fc-topo"><span class="fc-nome">{_html_esc(rotulo)}</span>
          {'<span class="fc-seta" aria-hidden="true">▾</span>' if id_detalhe else ""}</div>
        <div class="fc-total">{_html_esc(abreviar_moeda(c_val + a_val))}</div>
        <div class="fc-fontes">{linhas}</div>
      </div>'''


def _html_cabecalho_tabela():
    return ('<div class="barra-linha cabecalho-tabela"><div class="barra-rotulo" style="width:340px"></div>'
            '<div class="barra-col-valor col-contratado">T.C. FIRMADO</div>'
            '<div class="barra-trilho" style="background:none;height:auto"></div>'
            '<div class="barra-col-valor">T.C. NÃO FIRMADO</div><div class="barra-col-valor">TOTAL</div></div>')


def _html_tabela(cabecalho, linhas, linhas_bold=(), cor_cabecalho=None, clique=None):
    # clique=(filtro base, chave da linha, índice T.C.): o nome na 1ª coluna
    # vira link que abre a janela com os cards das ações daquela linha
    # (pedido do usuário em 13/11/2026). A linha de TOTAL não é clicável.
    estilo = f' style="background:#{cor_cabecalho}"' if cor_cabecalho else ""
    ths = "".join(f"<th{estilo}>{_html_esc(c)}</th>" for c in cabecalho)
    trs = []
    for i, linha in enumerate(linhas):
        classe = " class=\"linha-bold\"" if i in linhas_bold else ""
        celulas = [f"<td>{_html_esc(v)}</td>" for v in linha]
        if clique and i not in linhas_bold and linha:
            base, chave, indice = clique
            filtro = dict(base, **{chave: str(linha[0]), "t": indice})
            celulas[0] = (f'<td class="obj-clic" data-cards="{_html_esc(json.dumps(filtro, ensure_ascii=False))}" '
                          f'title="Ver os cards das ações">{_html_esc(linha[0])}</td>')
        tds = "".join(celulas)
        trs.append(f"<tr{classe}>{tds}</tr>")
    return f'<table class="pac-tabela"><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table>'


_logo_pac_cache = None


def _logo_pac_data_uri():
    """PAC.png (pasta do programa) como data URI PNG — mantém a
    transparência (o _data_uri_imagem converte pra JPEG). Reduzido pra 96 px
    de altura (o dobro do exibido, nítido em tela de alta densidade).
    Sem o arquivo, devolve "" e o título volta a ser o texto "PAC"."""
    global _logo_pac_cache
    if _logo_pac_cache is not None:
        return _logo_pac_cache
    caminho = os.path.join(PASTA_BASE, "PAC.png")
    _logo_pac_cache = ""
    if os.path.exists(caminho):
        try:
            from PIL import Image
            imagem = Image.open(caminho).convert("RGBA")
            if imagem.height > 96:
                imagem = imagem.resize((round(imagem.width * 96 / imagem.height), 96), Image.LANCZOS)
            buffer = io.BytesIO()
            imagem.save(buffer, format="PNG", optimize=True)
            dados = buffer.getvalue()
        except Exception:
            with open(caminho, "rb") as f:
                dados = f.read()
        _logo_pac_cache = "data:image/png;base64," + base64.b64encode(dados).decode("ascii")
    return _logo_pac_cache


def _css_logo_pac():
    logo = _logo_pac_data_uri()
    if not logo:
        return ""
    # proporção do PAC.png (855 x 362) a 44 px de altura
    return (f'.slide-pac .cabecalho .logo-pac{{display:inline-block;height:44px;width:104px;flex:none;'
            f'background:url("{logo}") left center/contain no-repeat;'
            '-webkit-print-color-adjust:exact;print-color-adjust:exact}')


def _html_cabecalho_rodape_base(tema, pagina, total_paginas, conteudo_html, recorte="", classe_extra="", id_html="",
                                chips=("gestao", "secretaria", "fase"), pac=True):
    # pac=True: páginas do PAC — cabeçalho claro com o LOGO do PAC no lugar
    # da palavra "PAC", pra diferenciar das páginas de Ações em
    # Monitoramento (pac=False, cabeçalho azul-marinho, título sem prefixo)
    # — pedido do usuário em 19/11/2026.
    # O desenho do logo vai UMA vez no CSS (_css_logo_pac), não em cada
    # página — 46 cópias somavam ~420 KB.
    logo = _logo_pac_data_uri() if pac else ""
    if pac and logo:
        html_titulo = ('<span class="logo-pac" role="img" aria-label="PAC"></span>'
                       f'<span class="titulo-tema">{_html_esc(tema)}</span>')
    elif pac:
        html_titulo = f"PAC - {_html_esc(tema)}"
    else:
        html_titulo = _html_esc(tema)
    if pac:
        classe_extra = (classe_extra + " slide-pac").strip()
    # chips de filtro ao lado do título, na ordem dada (preenchidos por
    # atualizarChipsFiltro no JS): PAC = gestão/secretaria; Monitoramento =
    # eixo/secretaria — pedido do usuário em 17/11/2026
    html_chips = "".join(f'<span class="chip-filtro chip-{c}" hidden></span>' for c in chips)
    nome_planilha = os.path.basename(pac.CAMINHO_PLANILHA) if hasattr(pac, "CAMINHO_PLANILHA") else \
        "PANORAMA - PAC ORIGINAL - PAC SELEÇÕES - 2026"
    posicao = pac.ultima_atualizacao.strftime("%m/%Y") if hasattr(pac, "ultima_atualizacao") else relogio.hoje_bahia().strftime("%m/%Y")
    atributo_id = f' id="{id_html}"' if id_html else ""
    return f'''<section class="slide{(" " + classe_extra) if classe_extra else ""}"{atributo_id}>
      <div class="cabecalho">
        <div class="titulo-linha"><div class="titulo">{html_titulo}</div>
          <span class="chips-filtro">{html_chips}</span></div>
        <div class="subtitulo">COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS</div>
        <div class="base-atualizada">{_html_esc(texto_base_atualizada())}</div>
        <div class="governo"><div>GOVERNO DO ESTADO DA BAHIA</div><div>CASA CIVIL</div></div>
      </div>
      <div class="conteudo">{conteudo_html}</div>
      <div class="rodape">
        <span>Fonte: {_html_esc(nome_planilha)} · posição em {_html_esc(posicao)}{(" · Filtros: " + _html_esc(recorte)) if recorte else ""}</span>
        <span><a href="{LINK_CANVA}" target="_blank" rel="noopener">{LINK_CANVA}</a>&nbsp;&nbsp;&nbsp;{pagina}/{total_paginas}</span>
      </div>
    </section>'''


# ---------------------------------------------------------------------------
# Slides institucionais da CGAPE: Organograma e Fluxo de trabalho (pedido do
# usuário em 11/11/2026). Substituem as páginas 2 e 3 do Canva (imagens) por
# slides desenhados com a identidade do Balanço PAC, no HTML e no PPTX. O
# conteúdo abaixo é a transcrição enviada pelo usuário — fonte de verdade;
# não acrescentar cargo, vínculo ou relação que não esteja nela.
# ---------------------------------------------------------------------------
COR_COAHS = LARANJA   # laranja/âmbar no original
COR_COAPI = AZUL      # azul no original
COR_COAPI2 = TEAL     # verde-azulado no original

ORGANOGRAMA_DIRECAO = {
    "geral": ("Armindo Gonzalez", "Coordenador Geral"),
    "apoio": ("Ana Júlia", "Assistente Administrativa"),
}
# Cada pessoa: (nome, cargo, atribuição). Subnúcleo: líder + escopo + membros.
ORGANOGRAMA_COORDENACOES = [
    {"sigla": "COAHS", "cor": COR_COAHS, "lider": ("Olavo Fraga", "Coordenador Executivo"),
     "apoio": [("Neilma Santos", "Assistente Administrativa")],
     "equipe": [
         ("Antonio Deiró", "Coordenador I", "Monitoramento: Habitação e ações do NOVO PAC"),
         ("Marcos Botelho", "Coordenador II", ""),
         ("Marcelo Pereira", "Assessor Técnico", "Monitoramento: Obras do NOVO PAC (CERB e EMBASA)"),
         ("Henrique Santana", "Assessor Técnico", "Monitoramento: Obras não NOVO PAC (CERB e EMBASA)"),
         ("Tomás Neves", "Assessor Técnico",
          "Monitoramento: AMA (Acompanhamento, Monitoramento, Avaliação)"),
     ],
     "subnucleos": []},
    {"sigla": "COAPI", "cor": COR_COAPI, "lider": ("Cezar Wagner", "Coordenador Executivo"),
     "apoio": [("Renata Carvalho", "Assistente Administrativa"), ("Vanessa", "Primeiro Emprego"),
               ("Estéfane", "Estagiária NM")],
     "equipe": [("Lucitania Brandão", "Coordenador I", "Ações de diversos Eixos e do NOVO PAC")],
     "subnucleos": [
         {"lider": ("Renata Lobão", "Coordenador I"),
          "escopo": "Ações dos Eixos Cultura, Educação e Saúde, Mercados e NOVO PAC",
          "membros": [
              ("Juliana Fortunato", "Assessor Adm", "Monitoramento: Obras Turismo, Cultura e NOVO PAC"),
              ("Joélio Balbino", "Assessor Adm", "Monitoramento: Obras Educação (SEC)"),
              ("Tatiane Cruz", "Assessor Técnico", "Monitoramento: Obras Saúde, FSJ e Educação (CONDER)"),
          ]},
         {"lider": ("Cleidyanne Couto", "Assistente II"),
          "escopo": "Ações dos Eixos Infraestrutura, Prevenção a Desastres e NOVO PAC",
          "membros": [
              ("Mário Sérgio Conceição", "Assessor Técnico",
               "Monitoramento: Macrodrenagens, Ponte, VLT, Infraestrutura do NOVO PAC"),
              ("Taís Santos", "Assessor Técnico", "Monitoramento: Encostas, VLT, Ponte"),
          ]},
     ]},
    {"sigla": "COAPI II", "cor": COR_COAPI2, "lider": ("Silvana Mendes", "Coordenador I"),
     "apoio": [],
     "equipe": [
         ("Diego Figueiredo", "Assessor Técnico",
          "Monitoramento: Obras SSP (Unidades de Segurança) e SEADES (Convive/NOVO PAC)"),
         ("Suzana Oliveira", "Assessor Técnico",
          "Monitoramento: SEINFRA-SIT (Aeroportos, Infraestrutura viária, NOVO PAC)"),
         ("Nélia Barreto", "Coordenador I",
          "Monitoramento: SUDESB (Equipamentos esportivos) e Gestão do Contrato Monitora/FACILIT"),
     ],
     "subnucleos": []},
]
# Proporção das colunas COAHS | COAPI | COAPI II — a COAPI é a mais longa e
# leva os dois subnúcleos lado a lado.
PESOS_COLUNAS_ORGANOGRAMA = (1.0, 1.75, 1.0)

FLUXO_COORDENACOES = [
    ("COAPI", COR_COAPI, [
        "Acompanhamento de obras das diversas Secretarias e monitoramento conforme demanda",
        "Monitoramento das obras selecionadas no PAC no Estado",
        "Visita às obras",
    ]),
    ("COAHS", COR_COAHS, [
        "Monitoramento e acompanhamento das obras de Saneamento e Habitação, incluindo obras "
        "selecionadas no PAC no Estado",
        "Visita às obras",
    ]),
]
# (nome, uso, resultado, ícone)
FLUXO_FERRAMENTAS = [
    ("Planilha Panorama PAC",
     "Alimentação das informações e consolidação em relatório gerencial criado pela Coordenação",
     "Relatório gerencial", "planilha"),
    ("Planilha Template Obras gerais",
     "Alimentação das informações e consolidação em relatório do Informs/Conder",
     "Relatório Informs/Conder", "planilha"),
    # Sem caixa de "Resultado" (pedido do usuário em 11/11/2026).
    ("Sistema Monitora Bahia", "Consulta de informações", "", "sistema"),
]
FLUXO_OUTRAS_FONTES = ["Diários Oficiais", "Transferegov", "Notas Técnicas", "Sites e redes sociais diversas"]

# Órgãos viram etiqueta e "NOVO PAC" vira selo dentro do texto da atribuição
# (o texto continua o mesmo, só ganha destaque pra varredura).
_RE_DESTAQUES_ORGANOGRAMA = re.compile(r"(NOVO PAC|\b(?:SEINFRA-SIT|CONDER|EMBASA|CERB|SEADES|SUDESB|SSP|SEC|FSJ)\b)")


def _pessoas_coordenacao(coord):
    n = 1 + len(coord["apoio"]) + len(coord["equipe"])
    return n + sum(1 + len(s["membros"]) for s in coord["subnucleos"])


def nomes_organograma():
    # Usado na verificação (todos os 25 nomes precisam aparecer).
    nomes = [ORGANOGRAMA_DIRECAO["geral"][0], ORGANOGRAMA_DIRECAO["apoio"][0]]
    for c in ORGANOGRAMA_COORDENACOES:
        nomes += [c["lider"][0]] + [p[0] for p in c["apoio"]] + [p[0] for p in c["equipe"]]
        for s in c["subnucleos"]:
            nomes += [s["lider"][0]] + [p[0] for p in s["membros"]]
    return nomes


def _html_atribuicao(texto):
    saida = []
    for parte in _RE_DESTAQUES_ORGANOGRAMA.split(texto):
        if parte == "NOVO PAC":
            saida.append('<span class="og-selo-pac">NOVO PAC</span>')
        elif parte and _RE_DESTAQUES_ORGANOGRAMA.fullmatch(parte):
            saida.append(f'<span class="og-orgao">{_html_esc(parte)}</span>')
        else:
            saida.append(_html_esc(parte))
    return "".join(saida)


def _html_membro_organograma(pessoa, cor_c):
    nome, cargo, atribuicao = pessoa
    return f'''<div class="og-membro" style="border-left-color:#{cor_c}">
          <div class="og-nome">{_html_esc(nome)}</div><div class="og-cargo">{_html_esc(cargo)}</div>
          {f'<div class="og-atrib">{_html_atribuicao(atribuicao)}</div>' if atribuicao else ""}
        </div>'''


def _html_organograma():
    geral, apoio_geral = ORGANOGRAMA_DIRECAO["geral"], ORGANOGRAMA_DIRECAO["apoio"]
    colunas = []
    for c in ORGANOGRAMA_COORDENACOES:
        cor_c = c["cor"]
        apoio = "" if not c["apoio"] else f'''<div class="og-bloco-rot">Apoio administrativo</div>
          <div class="og-apoio">{"".join(f'<span class="og-chip"><b>{_html_esc(n)}</b> · {_html_esc(cg)}</span>' for n, cg in c["apoio"])}</div>'''
        equipe = "".join(_html_membro_organograma(p, cor_c) for p in c["equipe"])
        subnucleos = ""
        if c["subnucleos"]:
            subnucleos = '<div class="og-subs">' + "".join(f'''<div class="og-sub" style="border-color:#{cor_c}">
            <div class="og-sub-cab" style="background:#{cor_c}1F">
              <div class="og-nome">{_html_esc(s["lider"][0])}</div><div class="og-cargo">{_html_esc(s["lider"][1])}</div>
              <div class="og-atrib">{_html_atribuicao(s["escopo"])}</div>
            </div>
            {"".join(_html_membro_organograma(p, cor_c) for p in s["membros"])}
          </div>''' for s in c["subnucleos"]) + '</div>'
        qtd = _pessoas_coordenacao(c)
        colunas.append(f'''<div class="og-col">
        <div class="og-col-cab" style="background:#{cor_c}">
          <div class="og-col-topo"><span class="og-sigla">{_html_esc(c["sigla"])}</span>
            <span class="og-qtd">{qtd} pessoa{"s" if qtd != 1 else ""}</span></div>
          <div class="og-lider">{_html_esc(c["lider"][0])}</div>
          <div class="og-lider-cargo">{_html_esc(c["lider"][1])}</div>
        </div>
        <div class="og-col-corpo">
          {apoio}
          <div class="og-bloco-rot">Equipe</div>
          {equipe}
          {subnucleos}
        </div>
      </div>''')
    total = len(nomes_organograma())
    return f'''<div class="og-direcao">
        <div class="og-geral"><div class="og-rot">Coordenação Geral</div>
          <div class="og-geral-nome">{_html_esc(geral[0])}</div><div class="og-geral-cargo">{_html_esc(geral[1])}</div></div>
        <div class="og-assist"><div class="og-rot">Apoio à Coordenação Geral</div>
          <div class="og-nome">{_html_esc(apoio_geral[0])}</div><div class="og-cargo">{_html_esc(apoio_geral[1])}</div></div>
        <div class="og-total">{total} pessoas</div>
      </div>
      <div class="og-ramos"><div></div><div></div><div></div></div>
      <div class="og-colunas">{"".join(colunas)}</div>'''


_ICONES_FLUXO = {
    "planilha": '<svg viewBox="0 0 24 24" width="30" height="30" fill="none" stroke="currentColor" stroke-width="1.8" '
                'stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M3 14h18M9 4v16M15 4v16"/></svg>',
    "sistema": '<svg viewBox="0 0 24 24" width="30" height="30" fill="none" stroke="currentColor" stroke-width="1.8" '
               'stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="3" width="20" height="14" rx="2"/>'
               '<path d="M8 21h8M12 17v4"/><circle cx="11" cy="10" r="3"/><path d="M13.2 12.2 15.5 14.5"/></svg>',
}


def _html_fluxo_trabalho():
    coords = "".join(f'''<div class="fx-coord" style="border-top-color:#{cor_c}">
          <div class="fx-sigla" style="color:#{cor_c}">{_html_esc(sigla)}</div>
          <ul>{"".join(f"<li>{_html_esc(t)}</li>" for t in itens)}</ul>
        </div>''' for sigla, cor_c, itens in FLUXO_COORDENACOES)
    ferramentas = "".join(f'''<div class="fx-ferr">
          <div class="fx-ferr-topo"><span class="fx-icone">{_ICONES_FLUXO[icone]}</span>
            <span class="fx-nome">{_html_esc(nome)}</span></div>
          <div class="fx-uso">{_html_esc(uso)}</div>
          {f'<div class="fx-resultado"><span>Resultado</span>{_html_esc(resultado)}</div>' if resultado else ""}
        </div>''' for nome, uso, resultado, icone in FLUXO_FERRAMENTAS)
    seta = 'marker-end="url(#fx-ponta)"'
    return f'''<div class="fx-titulo">Divisão do trabalho das Coordenações</div>
      <div class="fx-coords">{coords}</div>
      <svg class="fx-setas" viewBox="0 0 1400 52" preserveAspectRatio="xMidYMid meet" aria-hidden="true">
        <defs><marker id="fx-ponta" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">
          <path d="M0 0 10 5 0 10z" fill="#5B6576"/></marker></defs>
        <path d="M335 2 C335 30 700 22 700 48" fill="none" stroke="#5B6576" stroke-width="2" {seta}/>
        <path d="M1065 2 C1065 30 700 22 700 48" fill="none" stroke="#5B6576" stroke-width="2" {seta}/>
      </svg>
      <div class="fx-ferr-cab">Ferramentas utilizadas</div>
      <svg class="fx-setas" viewBox="0 0 1400 40" preserveAspectRatio="xMidYMid meet" aria-hidden="true">
        <path d="M700 0V16M225 16H1175" fill="none" stroke="#5B6576" stroke-width="2"/>
        <path d="M225 16V36" fill="none" stroke="#5B6576" stroke-width="2" {seta}/>
        <path d="M700 16V36" fill="none" stroke="#5B6576" stroke-width="2" {seta}/>
        <path d="M1175 16V36" fill="none" stroke="#5B6576" stroke-width="2" {seta}/>
      </svg>
      <div class="fx-ferramentas">{ferramentas}</div>
      <div class="fx-outras"><span class="fx-outras-rot">Outras fontes</span>
        {" <span class='fx-ponto'>·</span> ".join(_html_esc(f) for f in FLUXO_OUTRAS_FONTES)}</div>'''


def _html_capa(total_paginas):
    """Capa da apresentação em HTML (pedido do usuário em 23/11/2026) —
    mesmo desenho da antiga imagem "APRESENTAÇÃO - CGAPE/1.png", que ela
    substitui: faixa azul-marinho com CGAPE + coordenação à esquerda e
    GOVERNO DO ESTADO DA BAHIA / CASA CIVIL à direita, traço laranja e o
    título grande, número da página no canto."""
    return f'''<section class="slide slide-capa">
      <div class="capa-faixa">
        <div><div class="capa-sigla">CGAPE</div>
          <div class="capa-coord">COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS</div></div>
        <div class="capa-governo"><div>GOVERNO DO ESTADO DA BAHIA</div><div>CASA CIVIL</div></div>
      </div>
      <div class="capa-corpo">
        <div class="capa-traco"></div>
        <h1 class="capa-titulo">AÇÕES EM MONITORAMENTO</h1>
      </div>
      <div class="capa-pagina">§PAG§/{total_paginas}</div>
    </section>'''


CSS_SLIDES_INSTITUCIONAIS = '''
    /* Capa em HTML (_html_capa) — 23/11/2026, no lugar da imagem 1.png */
    .slide-capa { position:relative; background:#fff; overflow:hidden; }
    .capa-faixa { position:absolute; left:0; right:0; top:0; height:12.7%; background:#0B1F3F; display:flex;
      justify-content:space-between; align-items:center; padding:0 42px; box-sizing:border-box; }
    .capa-sigla { font-size:31px; font-weight:400; color:#fff; line-height:1.05; letter-spacing:.5px; }
    .capa-coord { font-size:13.5px; font-weight:700; color:#C9D6EA; margin-top:4px; letter-spacing:.2px; }
    .capa-governo { text-align:right; font-size:15px; font-weight:700; color:#4FA3E0; line-height:1.3; letter-spacing:.3px; }
    .capa-corpo { position:absolute; left:9.1%; right:6%; top:43.2%; }
    .capa-traco { width:139px; height:9px; border-radius:5px; background:#E68A00; }
    .capa-titulo { margin:30px 0 0; font-size:74px; line-height:1; font-weight:800; color:#0B1F3F; letter-spacing:.5px;
      white-space:nowrap; }
    /* Tela mais estreita que o slide (ex.: visualizador do celular com
       ~1080 px): o título encolhe junto em vez de sair cortado — 30/12/2026.
       As regras de celular (interface_mobile.py) continuam valendo. */
    @media screen { .capa-titulo { font-size:min(74px, 5.5vw); } }
    .capa-pagina { position:absolute; right:42px; bottom:18px; font-size:14px; font-weight:700; color:#5B6576; }
    @media print { .slide-capa, .capa-faixa { -webkit-print-color-adjust:exact; print-color-adjust:exact; } }'''


_CSS_SLIDES_INSTITUCIONAIS_RESTO = '''
    /* Organograma e Fluxo de trabalho da CGAPE — pedido do usuário em
       11/11/2026. Mesma paleta do Balanço PAC: COAHS = laranja, COAPI =
       azul, COAPI II = teal. Fonte mínima de 11px (rótulos em caixa alta). */
    .og-direcao { display:flex; justify-content:center; align-items:stretch; gap:16px; position:relative; }
    .og-geral { background:#0B1F3F; color:#fff; border-radius:10px; padding:8px 26px; text-align:center; min-width:300px; }
    .og-geral-nome { font-size:21px; font-weight:700; }
    .og-geral-cargo { font-size:13px; font-weight:700; color:#4FA3E0; text-transform:uppercase; }
    .og-rot { font-size:11px; font-weight:700; letter-spacing:.04em; text-transform:uppercase; color:#C9D6EA; }
    .og-assist { border:1px solid #D8DCE3; border-left:4px solid #5B6576; border-radius:10px; padding:8px 16px; }
    .og-assist .og-rot { color:#5B6576; }
    .og-total { position:absolute; right:0; bottom:0; font-size:13px; font-weight:700; color:#5B6576; }
    .og-ramos { display:grid; grid-template-columns:1fr 1.75fr 1fr; gap:16px; height:20px; }
    .og-ramos > div { position:relative; }
    .og-ramos > div::before { content:""; position:absolute; top:9px; left:-8px; right:-8px; border-top:2px solid #B8C0CC; }
    .og-ramos > div:first-child::before { left:50%; }
    .og-ramos > div:last-child::before { right:50%; }
    .og-ramos > div::after { content:""; position:absolute; left:50%; top:9px; bottom:0; border-left:2px solid #B8C0CC; }
    .og-ramos > div:nth-child(2)::after { top:-6px; }
    .og-colunas { display:grid; grid-template-columns:1fr 1.75fr 1fr; gap:16px; align-items:start; }
    .og-col { border:1px solid #D8DCE3; border-radius:10px; overflow:hidden; background:#fff; }
    .og-col-cab { color:#fff; padding:7px 14px 8px; }
    .og-col-topo { display:flex; justify-content:space-between; align-items:center; }
    .og-sigla { font-size:20px; font-weight:900; letter-spacing:.02em; }
    .og-qtd { font-size:12px; font-weight:700; background:rgba(255,255,255,.22); border-radius:10px; padding:2px 9px; }
    .og-lider { font-size:16px; font-weight:700; margin-top:1px; }
    .og-lider-cargo { font-size:11px; font-weight:700; text-transform:uppercase; opacity:.9; }
    .og-col-corpo { padding:6px 10px 10px; }
    .og-bloco-rot { font-size:11px; font-weight:700; color:#5B6576; text-transform:uppercase; letter-spacing:.04em; margin:6px 0 4px; }
    .og-apoio { display:flex; flex-wrap:wrap; gap:6px; }
    .og-chip { font-size:12px; color:#5B6576; background:#F2F4F7; border-radius:12px; padding:3px 10px; }
    .og-chip b { color:#0B1F3F; }
    .og-membro { border-left:4px solid; background:#F7F8FA; border-radius:6px; padding:5px 10px; margin-bottom:5px; }
    .og-nome { font-size:14px; font-weight:700; color:#0B1F3F; }
    .og-cargo { font-size:11px; font-weight:700; color:#5B6576; text-transform:uppercase; }
    .og-atrib { font-size:12px; color:#0B1F3F; line-height:1.35; margin-top:1px; }
    .og-orgao { font-size:11px; font-weight:700; color:#0B1F3F; background:#E3E7ED; border-radius:4px; padding:0 4px; }
    .og-selo-pac { font-size:11px; font-weight:700; color:#2E7D32; border:1px solid #2E7D32; border-radius:8px; padding:0 5px;
      white-space:nowrap; }
    .og-subs { display:grid; grid-template-columns:1fr 1fr; gap:8px; margin-top:6px; }
    .og-sub { border:1px dashed; border-radius:8px; padding:6px; }
    .og-sub-cab { border-radius:6px; padding:5px 9px; margin-bottom:5px; }
    .og-sub-rot { font-size:11px; font-weight:700; text-transform:uppercase; letter-spacing:.03em; }
    .og-sub .og-membro { background:#fff; }

    .fx-titulo { font-size:22px; font-weight:700; color:#0B1F3F; text-align:center; margin-bottom:12px; }
    .fx-coords { display:grid; grid-template-columns:1fr 1fr; gap:60px; }
    .fx-coord { background:#F2F4F7; border-top:6px solid; border-radius:10px; padding:12px 22px 10px; }
    .fx-sigla { font-size:24px; font-weight:900; }
    .fx-coord ul { margin:6px 0 0; padding-left:20px; }
    .fx-coord li { font-size:16px; color:#0B1F3F; line-height:1.4; margin-bottom:3px; }
    .fx-setas { display:block; width:100%; height:auto; }
    .fx-ferr-cab { width:440px; margin:0 auto; background:#0B1F3F; color:#fff; text-align:center; border-radius:10px;
      font-size:20px; font-weight:700; padding:10px 0; }
    .fx-ferramentas { display:grid; grid-template-columns:repeat(3, 1fr); gap:24px; }
    .fx-ferr { border:1px solid #D8DCE3; border-radius:10px; padding:14px 18px; display:flex; flex-direction:column; }
    .fx-ferr-topo { display:flex; align-items:center; gap:12px; }
    .fx-icone { width:46px; height:46px; border-radius:10px; background:#E8F0FA; color:#0B5CAD; display:flex;
      align-items:center; justify-content:center; flex-shrink:0; }
    .fx-nome { font-size:18px; font-weight:700; color:#0B1F3F; }
    .fx-uso { font-size:15px; color:#5B6576; line-height:1.4; margin-top:10px; flex:1; }
    .fx-resultado { margin-top:10px; font-size:15px; font-weight:700; color:#0B1F3F; background:#F2F4F7; border-radius:8px;
      padding:6px 12px; }
    .fx-resultado span { display:block; font-size:11px; color:#5B6576; text-transform:uppercase; letter-spacing:.04em; }
    .fx-outras { margin-top:18px; background:#F2F4F7; border-radius:10px; padding:10px 20px; text-align:center;
      font-size:15px; color:#5B6576; }
    .fx-outras-rot { font-weight:700; color:#0B1F3F; text-transform:uppercase; font-size:12px; letter-spacing:.04em;
      margin-right:10px; }
    .fx-ponto { margin:0 8px; }
'''
CSS_SLIDES_INSTITUCIONAIS += _CSS_SLIDES_INSTITUCIONAIS_RESTO


# --- versão PPTX dos dois slides (formas nativas, mesma disposição) ---------
def _add_texto_rico(slide, x, y, w, h, segmentos, alinhar=PP_ALIGN.LEFT, ancorar=MSO_ANCHOR.TOP):
    # segmentos: [(texto, tam, cor_hex, negrito)] — tudo no mesmo parágrafo.
    caixa = slide.shapes.add_textbox(pol(x), pol(y), pol(w), pol(h))
    tf = caixa.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = ancorar
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = alinhar
    for texto, tam, cor_hex, negrito in segmentos:
        run = p.add_run()
        run.text = texto
        run.font.size = Pt(tam)
        run.font.bold = negrito
        run.font.name = FONTE
        run.font.color.rgb = cor(cor_hex)
    return caixa


def _linhas_estimadas(texto, tam_pt, largura_in):
    # Estimativa conservadora pra Roboto: largura média ~0,53 em por caractere.
    por_linha = max(1, int(largura_in / (tam_pt * 0.53 / 72)))
    linhas = 0
    for trecho in texto.split("\n"):
        linhas += max(1, -(-len(trecho) // por_linha))
    return linhas


def _segmentos_atribuicao(texto, tam):
    segs = []
    for parte in _RE_DESTAQUES_ORGANOGRAMA.split(texto):
        if not parte:
            continue
        if parte == "NOVO PAC":
            segs.append((parte, tam, VERDE, True))
        elif _RE_DESTAQUES_ORGANOGRAMA.fullmatch(parte):
            segs.append((parte, tam, NAVY, True))
        else:
            segs.append((parte, tam, CINZA_TEXTO, False))
    return segs


TAM_NOME_OG, TAM_CARGO_OG, TAM_ATRIB_OG = 12.5, 9, 10


def _altura_membro_pptx(pessoa, largura):
    _, _, atribuicao = pessoa
    h = 0.08 + TAM_NOME_OG * 1.2 / 72 + TAM_CARGO_OG * 1.25 / 72 + 0.07
    if atribuicao:
        h += _linhas_estimadas(atribuicao, TAM_ATRIB_OG, largura - 0.25) * TAM_ATRIB_OG * 1.22 / 72 + 0.02
    return h


def _desenhar_membro_pptx(s, x, y, w, pessoa, cor_c, fundo=CINZA_CLARO):
    nome, cargo, atribuicao = pessoa
    h = _altura_membro_pptx(pessoa, w)
    add_rect(s, x, y, w, h, fill=fundo)
    add_rect(s, x, y, 0.06, h, fill=cor_c)
    yy = y + 0.05
    add_text(s, x + 0.15, yy, w - 0.22, 0.22, nome, TAM_NOME_OG, NAVY, negrito=True)
    yy += TAM_NOME_OG * 1.2 / 72
    add_text(s, x + 0.15, yy, w - 0.22, 0.18, cargo.upper(), TAM_CARGO_OG, CINZA_TEXTO, negrito=True)
    yy += TAM_CARGO_OG * 1.25 / 72 + 0.02
    if atribuicao:
        add_text_h = h - (yy - y) - 0.04
        _add_texto_rico(s, x + 0.15, yy, w - 0.25, add_text_h, _segmentos_atribuicao(atribuicao, TAM_ATRIB_OG))
    return h


def slide_organograma(prs, m):
    s = novo_slide(prs, "ORGANOGRAMA DA CGAPE")
    x0, largura = 0.56, LARGURA_IN - 1.12
    # direção
    geral, apoio_geral = ORGANOGRAMA_DIRECAO["geral"], ORGANOGRAMA_DIRECAO["apoio"]
    w_geral, w_apoio, y_dir, h_dir = 4.3, 3.3, 1.28, 0.86
    x_geral = LARGURA_IN / 2 - w_geral / 2
    add_rect(s, x_geral, y_dir, w_geral, h_dir, fill=NAVY, arredondado=True)
    add_text(s, x_geral, y_dir + 0.06, w_geral, 0.2, "COORDENAÇÃO GERAL", 9, AZUL_CLARO_TEXTO, negrito=True,
              alinhar=PP_ALIGN.CENTER)
    add_text(s, x_geral, y_dir + 0.25, w_geral, 0.34, geral[0], 18, BRANCO, negrito=True, alinhar=PP_ALIGN.CENTER)
    add_text(s, x_geral, y_dir + 0.58, w_geral, 0.22, geral[1].upper(), 11, AZUL_CLARO_MARCA, negrito=True,
              alinhar=PP_ALIGN.CENTER)
    x_apoio = x_geral + w_geral + 0.22
    add_rect(s, x_apoio, y_dir, w_apoio, h_dir, fill=BRANCO, line=CINZA_BORDA, arredondado=True, line_w=0.75)
    add_rect(s, x_apoio, y_dir, 0.06, h_dir, fill=CINZA_TEXTO)
    add_text(s, x_apoio + 0.18, y_dir + 0.06, w_apoio - 0.3, 0.2, "APOIO À COORDENAÇÃO GERAL", 9, CINZA_TEXTO,
              negrito=True)
    add_text(s, x_apoio + 0.18, y_dir + 0.27, w_apoio - 0.3, 0.26, apoio_geral[0], TAM_NOME_OG + 1, NAVY, negrito=True)
    add_text(s, x_apoio + 0.18, y_dir + 0.53, w_apoio - 0.3, 0.2, apoio_geral[1].upper(), TAM_CARGO_OG, CINZA_TEXTO,
              negrito=True)
    add_text(s, x0 + largura - 3.0, y_dir + h_dir - 0.24, 3.0, 0.22, f"{len(nomes_organograma())} pessoas", 11,
              CINZA_TEXTO, negrito=True, alinhar=PP_ALIGN.RIGHT)

    # colunas
    gap = 0.22
    unidade = (largura - 2 * gap) / sum(PESOS_COLUNAS_ORGANOGRAMA)
    larguras = [p * unidade for p in PESOS_COLUNAS_ORGANOGRAMA]
    xs = [x0, x0 + larguras[0] + gap, x0 + larguras[0] + larguras[1] + 2 * gap]
    y_ramo, y_col = y_dir + h_dir + 0.14, y_dir + h_dir + 0.32
    centros = [x + w / 2 for x, w in zip(xs, larguras)]
    add_rect(s, LARGURA_IN / 2 - 0.013, y_dir + h_dir, 0.026, y_ramo - y_dir - h_dir, fill="B8C0CC")
    add_rect(s, centros[0], y_ramo, centros[2] - centros[0], 0.026, fill="B8C0CC")
    for cx in centros:
        add_rect(s, cx - 0.013, y_ramo, 0.026, y_col - y_ramo, fill="B8C0CC")

    for c, x, w in zip(ORGANOGRAMA_COORDENACOES, xs, larguras):
        cor_c = c["cor"]
        pad = 0.12
        wi = w - 2 * pad
        # alturas (pra desenhar o fundo da coluna antes do conteúdo)
        h_cab = 0.92
        h_apoio = 0.52 if c["apoio"] else 0
        h_equipe = 0.26 + sum(_altura_membro_pptx(p, wi) + 0.07 for p in c["equipe"])
        w_sub = (wi - 0.12) / 2 if c["subnucleos"] else 0
        alturas_sub = []
        for sub in c["subnucleos"]:
            h_esc = _linhas_estimadas(sub["escopo"], TAM_ATRIB_OG, w_sub - 0.3) * TAM_ATRIB_OG * 1.22 / 72
            h_lider = 0.1 + TAM_NOME_OG * 1.2 / 72 + TAM_CARGO_OG * 1.25 / 72 + h_esc + 0.08
            alturas_sub.append((h_lider, h_lider + 0.1 + sum(_altura_membro_pptx(p, w_sub - 0.16) + 0.07
                                                             for p in sub["membros"]) + 0.03))
        h_subs = (max(t for _, t in alturas_sub) + 0.08) if alturas_sub else 0
        h_total = h_cab + 0.08 + h_apoio + h_equipe + h_subs + 0.06
        add_rect(s, x, y_col, w, h_total, fill=BRANCO, line=CINZA_BORDA, arredondado=True, line_w=0.75)
        add_rect(s, x, y_col, w, h_cab, fill=cor_c)
        qtd = _pessoas_coordenacao(c)
        add_text(s, x + 0.16, y_col + 0.06, w - 1.6, 0.34, c["sigla"], 18, BRANCO, negrito=True)
        add_rect(s, x + w - 1.36, y_col + 0.1, 1.2, 0.26, fill=BRANCO, arredondado=True)
        add_text(s, x + w - 1.36, y_col + 0.1, 1.2, 0.26, f"{qtd} pessoa{'s' if qtd != 1 else ''}", 10, cor_c,
                  negrito=True, alinhar=PP_ALIGN.CENTER, ancorar=MSO_ANCHOR.MIDDLE)
        add_text(s, x + 0.16, y_col + 0.42, w - 0.3, 0.26, c["lider"][0], 14, BRANCO, negrito=True)
        add_text(s, x + 0.16, y_col + 0.68, w - 0.3, 0.2, c["lider"][1].upper(), 9.5, BRANCO, negrito=True)
        yy = y_col + h_cab + 0.08
        xi = x + pad
        if c["apoio"]:
            add_text(s, xi, yy, wi, 0.18, "APOIO ADMINISTRATIVO", 9, CINZA_TEXTO, negrito=True)
            xc = xi
            for nome, cargo in c["apoio"]:
                w_chip = (len(nome) + len(cargo) + 3) * 9.5 * 0.53 / 72 + 0.26
                add_rect(s, xc, yy + 0.22, w_chip, 0.26, fill=CINZA_CLARO, arredondado=True)
                _add_texto_rico(s, xc + 0.1, yy + 0.22, w_chip - 0.12, 0.26,
                                [(nome, 9.5, NAVY, True), (f" · {cargo}", 9.5, CINZA_TEXTO, False)],
                                ancorar=MSO_ANCHOR.MIDDLE)
                xc += w_chip + 0.08
            yy += h_apoio
        add_text(s, xi, yy, wi, 0.18, "EQUIPE", 9, CINZA_TEXTO, negrito=True)
        yy += 0.24
        for p in c["equipe"]:
            yy += _desenhar_membro_pptx(s, xi, yy, wi, p, cor_c) + 0.07
        if c["subnucleos"]:
            yy += 0.04
            for i, (sub, (h_lider, h_sub)) in enumerate(zip(c["subnucleos"], alturas_sub)):
                xs_ = xi + i * (w_sub + 0.12)
                caixa = add_rect(s, xs_, yy, w_sub, h_sub, fill=BRANCO, line=cor_c, arredondado=True, line_w=1)
                from pptx.enum.dml import MSO_LINE_DASH_STYLE
                caixa.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                add_rect(s, xs_ + 0.06, yy + 0.06, w_sub - 0.12, h_lider, fill="EAF1F8" if cor_c == AZUL else CINZA_CLARO,
                         arredondado=True)
                ys = yy + 0.11
                add_text(s, xs_ + 0.16, ys, w_sub - 0.3, 0.22, sub["lider"][0], TAM_NOME_OG, NAVY, negrito=True)
                ys += TAM_NOME_OG * 1.2 / 72
                add_text(s, xs_ + 0.16, ys, w_sub - 0.3, 0.18, sub["lider"][1].upper(), TAM_CARGO_OG, CINZA_TEXTO,
                         negrito=True)
                ys += TAM_CARGO_OG * 1.25 / 72 + 0.02
                _add_texto_rico(s, xs_ + 0.16, ys, w_sub - 0.3, yy + 0.06 + h_lider - ys,
                                _segmentos_atribuicao(sub["escopo"], TAM_ATRIB_OG))
                ym = yy + 0.06 + h_lider + 0.08
                for p in sub["membros"]:
                    ym += _desenhar_membro_pptx(s, xs_ + 0.08, ym, w_sub - 0.16, p, cor_c) + 0.07


def _seta_pptx(s, x1, y1, x2, y2, cor_hex=CINZA_TEXTO, ponta=True):
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.oxml.ns import qn
    conector = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, pol(x1), pol(y1), pol(x2), pol(y2))
    conector.line.color.rgb = cor(cor_hex)
    conector.line.width = Pt(1.75)
    if ponta:
        ln = conector.line._get_or_add_ln()
        cauda = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
        ln.append(cauda)
    return conector


def slide_fluxo_trabalho(prs, m):
    s = novo_slide(prs, "FLUXO DE TRABALHO")
    x0, largura = 0.56, LARGURA_IN - 1.12
    add_text(s, x0, 1.3, largura, 0.4, "Divisão do trabalho das Coordenações", 20, NAVY, negrito=True,
              alinhar=PP_ALIGN.CENTER)
    gap_c = 0.8
    w_c = (largura - gap_c) / 2
    y_c, h_c = 1.82, 2.3
    centros_c = []
    for i, (sigla, cor_c, itens) in enumerate(FLUXO_COORDENACOES):
        x = x0 + i * (w_c + gap_c)
        centros_c.append(x + w_c / 2)
        add_rect(s, x, y_c, w_c, h_c, fill=CINZA_CLARO, arredondado=True)
        add_rect(s, x, y_c, w_c, 0.08, fill=cor_c)
        add_text(s, x + 0.3, y_c + 0.18, w_c - 0.6, 0.4, sigla, 22, cor_c, negrito=True)
        caixa = s.shapes.add_textbox(pol(x + 0.3), pol(y_c + 0.66), pol(w_c - 0.6), pol(h_c - 0.8))
        tf = caixa.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for j, item in enumerate(itens):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.space_after = Pt(4)
            run = p.add_run()
            run.text = f"•  {item}"
            run.font.size = Pt(15)
            run.font.name = FONTE
            run.font.color.rgb = cor(NAVY)
    # setas convergindo para "Ferramentas utilizadas"
    w_f, h_f = 6.0, 0.6
    x_f, y_f = LARGURA_IN / 2 - w_f / 2, y_c + h_c + 0.62
    for cx in centros_c:
        _seta_pptx(s, cx, y_c + h_c + 0.04, LARGURA_IN / 2 + (-0.3 if cx < LARGURA_IN / 2 else 0.3), y_f - 0.04)
    add_rect(s, x_f, y_f, w_f, h_f, fill=NAVY, arredondado=True)
    add_text(s, x_f, y_f, w_f, h_f, "Ferramentas utilizadas", 18, BRANCO, negrito=True, alinhar=PP_ALIGN.CENTER,
              ancorar=MSO_ANCHOR.MIDDLE)
    # ramificação para as 3 ferramentas
    gap_t = 0.34
    w_t = (largura - 2 * gap_t) / 3
    y_ramo, y_t, h_t = y_f + h_f + 0.22, y_f + h_f + 0.5, 2.55
    centros_t = [x0 + i * (w_t + gap_t) + w_t / 2 for i in range(3)]
    _seta_pptx(s, LARGURA_IN / 2, y_f + h_f, LARGURA_IN / 2, y_ramo, ponta=False)
    _seta_pptx(s, centros_t[0], y_ramo, centros_t[2], y_ramo, ponta=False)
    for cx in centros_t:
        _seta_pptx(s, cx, y_ramo, cx, y_t - 0.03)
    for i, (nome, uso, resultado, icone) in enumerate(FLUXO_FERRAMENTAS):
        x = x0 + i * (w_t + gap_t)
        add_rect(s, x, y_t, w_t, h_t, fill=BRANCO, line=CINZA_BORDA, arredondado=True, line_w=0.75)
        add_rect(s, x + 0.22, y_t + 0.2, 0.56, 0.56, fill="E8F0FA", arredondado=True)
        add_text(s, x + 0.22, y_t + 0.2, 0.56, 0.56, "▦" if icone == "planilha" else "▭", 20, AZUL, negrito=True,
                  alinhar=PP_ALIGN.CENTER, ancorar=MSO_ANCHOR.MIDDLE, fonte="Segoe UI Symbol")
        add_text(s, x + 0.92, y_t + 0.2, w_t - 1.1, 0.56, nome, 16, NAVY, negrito=True, ancorar=MSO_ANCHOR.MIDDLE)
        add_text(s, x + 0.22, y_t + 0.9, w_t - 0.44, 0.9, uso, 13, CINZA_TEXTO)
        if resultado:
            add_rect(s, x + 0.22, y_t + h_t - 0.78, w_t - 0.44, 0.6, fill=CINZA_CLARO, arredondado=True)
            add_text(s, x + 0.36, y_t + h_t - 0.73, w_t - 0.7, 0.18, "RESULTADO", 9, CINZA_TEXTO, negrito=True)
            add_text(s, x + 0.36, y_t + h_t - 0.53, w_t - 0.7, 0.3, resultado, 14, NAVY, negrito=True)
    # outras fontes (faixa de apoio)
    y_o = y_t + h_t + 0.24
    add_rect(s, x0, y_o, largura, 0.5, fill=CINZA_CLARO, arredondado=True)
    _add_texto_rico(s, x0, y_o, largura, 0.5,
                    [("OUTRAS FONTES   ", 11, NAVY, True),
                     ("   ·   ".join(FLUXO_OUTRAS_FONTES), 14, CINZA_TEXTO, False)],
                    alinhar=PP_ALIGN.CENTER, ancorar=MSO_ANCHOR.MIDDLE)


# Id do slide no HTML (ver ENTREGAS_EXECUCAO em por_chave) — o card "EM
# OBRAS / ANDAMENTO" do Panorama usa pra pular direto pra cá, mesmo recurso
# de navegação do carrossel (mostrarPorId) — pedido do usuário em
# 11/11/2026.
ID_HTML_ENTREGAS_EXECUCAO = "slide-entregas-execucao"


# Medidor circular (anel aberto de 250°) do % de avanço nos cards de
# entrega — mesma geometria do gauge de Índice de Desempenho do painel
# (ver criarGaugeDesempenho em CGAPE - BALANÇO PAC.py), só que gerado em
# Python (os cards são HTML estático, sem JS por trás) e com as cores já
# adotadas nesta apresentação (verde = avanço) em vez da paleta de
# categorias de desempenho — pedido do usuário em 11/11/2026.
_ANGULO_INICIAL_GAUGE = 215
_VARREDURA_GAUGE = 250


def _ponto_gauge(cx, cy, r, angulo_graus):
    rad = math.radians(angulo_graus)
    return (cx + r * math.cos(rad), cy - r * math.sin(rad))


def _arco_gauge(cx, cy, r, angulo_ini, angulo_fim, espessura, cor):
    x1, y1 = _ponto_gauge(cx, cy, r, angulo_ini)
    x2, y2 = _ponto_gauge(cx, cy, r, angulo_fim)
    arco_grande = 1 if abs(angulo_fim - angulo_ini) > 180 else 0
    sentido = 1 if angulo_fim < angulo_ini else 0
    return (f'<path d="M {x1:.2f} {y1:.2f} A {r} {r} 0 {arco_grande} {sentido} {x2:.2f} {y2:.2f}" '
            f'fill="none" stroke="#{cor}" stroke-width="{espessura}" stroke-linecap="round"></path>')


# Desenhos repetidos do HTML gravados UMA vez (pedido do usuário em
# 13/11/2026: HTML otimizado, com o seletor de gestão): o arco do
# velocímetro e os polígonos do mapa de entregas ficam num <svg> oculto
# (_html_defs_compartilhadas) e cada card/mapa só os referencia com <use>.
# Ativo só enquanto montar_html_apresentacao roda; fora dele, o desenho
# volta a ser completo (comportamento antigo).
_CTX_HTML = threading.local()
_TAM_GAUGE_BASE = 76


def _registro_html():
    return getattr(_CTX_HTML, "registro", None)


def _pct_1casa(valor):
    # Avanço físico com uma casa decimal ("65,0") em todos os velocímetros —
    # pedido do usuário em 26/11/2026
    # 100% fica sem casa decimal ("100%") — pedido do usuário em 26/11/2026
    # 30/11/2026: inteiro, com uma casa (truncada) só entre 99% e 100% —
    # "99,6" não pode virar "100" e parecer concluída
    if valor >= 100:
        return "100"
    if valor > 99:
        return f"{int(valor * 10) / 10:.1f}".replace(".", ",")
    # 02/12/2026: abaixo de 1%, até duas casas ("0,12") — "0" parecia obra
    # não iniciada. O valor já vem em percentual da carga da planilha.
    if 0 < valor < 1:
        return f"{round(valor, 2):g}".replace(".", ",")
    return str(int(valor + 0.5))


def _svg_gauge_compartilhado(percentual, tamanho, cor, trilho):
    registro = _registro_html()
    registro["gauge"] = True
    valor = max(0.0, min(100.0, percentual))
    t = _TAM_GAUGE_BASE
    fonte = t * 0.21   # 1 casa decimal ("65,0%") cabe no arco (26/11/2026)
    arco = (f'<use href="#pac-gauge" stroke="#{cor}" stroke-dasharray="{valor:.1f} 200"></use>'
            if valor > 0.5 else "")
    return (f'<svg width="{tamanho}" height="{tamanho}" viewBox="0 0 {t} {t}" class="entrega-gauge-svg">'
            f'<use href="#pac-gauge" stroke="#{trilho}"></use>{arco}'
            f'<text x="{t / 2}" y="{t / 2 + fonte * 0.35:.2f}" text-anchor="middle" font-size="{fonte:.1f}" '
            f'font-weight="900" fill="#0B1F3F">{_pct_1casa(valor)}%</text></svg>')


def _html_defs_compartilhadas(registro):
    partes = []
    if registro.get("gauge"):
        t = _TAM_GAUGE_BASE
        espessura = t * 0.13
        raio = t / 2 - espessura / 2 - 1
        arco = _arco_gauge(t / 2, t / 2, raio, _ANGULO_INICIAL_GAUGE,
                           _ANGULO_INICIAL_GAUGE - _VARREDURA_GAUGE, espessura, "000")
        d = re.search(r'd="([^"]+)"', arco).group(1)
        partes.append(f'<path id="pac-gauge" d="{d}" fill="none" stroke-width="{espessura:.2f}" '
                      f'stroke-linecap="round" pathLength="100"></path>')
    # 1 casa decimal basta: o mapa (viewBox ~560) é desenhado com 360px, então
    # 0,1 unidade < 0,07px; pontos repetidos após o arredondamento saem
    def _pontos_curtos(pontos):
        saida = []
        for par in pontos.split():
            x, _, y = par.partition(",")
            curto = f"{float(x):.1f},{float(y):.1f}".replace(".0,", ",")
            curto = curto[:-2] if curto.endswith(".0") else curto
            if not saida or saida[-1] != curto:
                saida.append(curto)
        return " ".join(saida)

    partes += [f'<polygon id="{pid}" points="{_pontos_curtos(pontos)}"></polygon>'
               for pontos, pid in registro.get("poligonos", {}).items()]
    if not partes:
        return ""
    return ('<svg width="0" height="0" style="position:absolute" aria-hidden="true"><defs>'
            + "".join(partes) + "</defs></svg>")


def _indice_ficha(fichas_cartoes, ficha):
    """Índice da ficha na lista compartilhada (data-ficha dos cards). A mesma
    ação vista em mais de uma gestão/seção reaproveita o índice."""
    chave = json.dumps(ficha, ensure_ascii=False, sort_keys=True, default=str)
    vistos = getattr(fichas_cartoes, "_vistos", None)
    if vistos is None:
        return len(fichas_cartoes.append(ficha) or fichas_cartoes) - 1
    if chave not in vistos:
        fichas_cartoes.append(ficha)
        vistos[chave] = len(fichas_cartoes) - 1
    return vistos[chave]


class _FichasCompartilhadas(list):
    def __init__(self):
        super().__init__()
        self._vistos = {}


def _svg_gauge_avanco(percentual, tamanho=76, cor=VERDE, trilho="E9ECF2"):
    if _registro_html() is not None:
        return _svg_gauge_compartilhado(percentual, tamanho, cor, trilho)
    espessura = tamanho * 0.13
    raio = tamanho / 2 - espessura / 2 - 1
    cx = cy = tamanho / 2
    valor = max(0.0, min(100.0, percentual))
    angulo_valor = _ANGULO_INICIAL_GAUGE - (valor / 100) * _VARREDURA_GAUGE
    svg = [f'<svg width="{tamanho}" height="{tamanho}" viewBox="0 0 {tamanho} {tamanho}" class="entrega-gauge-svg">']
    svg.append(_arco_gauge(cx, cy, raio, _ANGULO_INICIAL_GAUGE, _ANGULO_INICIAL_GAUGE - _VARREDURA_GAUGE,
                           espessura, trilho))
    if valor > 0.5:
        svg.append(_arco_gauge(cx, cy, raio, _ANGULO_INICIAL_GAUGE, angulo_valor, espessura, cor))
    fonte = tamanho * 0.21
    svg.append(f'<text x="{cx}" y="{cy + fonte * 0.35}" text-anchor="middle" font-size="{fonte:.1f}" '
               f'font-weight="900" fill="#0B1F3F">{_pct_1casa(valor)}%</text>')
    svg.append("</svg>")
    return "".join(svg)


_SVG_ICONE_LOCALIZACAO = ('<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" '
                         'stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
                         '<path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"></path>'
                         '<circle cx="12" cy="10" r="3"></circle></svg>')

_MESES_ABREV = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]


def _contagem_mensal_semestre(chave, itens):
    # Só existe linha do tempo por mês para buckets que são de fato um
    # semestre (tupla ano/semestre) — "APOS"/"SEM_PREVISAO" não têm os 6
    # meses de um semestre pra distribuir. Entregas atrasadas (data real
    # anterior ao semestre, já estourada) caem no primeiro mês do bucket;
    # qualquer sobra além do último mês cai no último — pedido do usuário
    # em 12/11/2026.
    if not isinstance(chave, tuple):
        return None
    ano, sem = chave
    meses = [1, 2, 3, 4, 5, 6] if sem == 1 else [7, 8, 9, 10, 11, 12]
    contagens = {mes: 0 for mes in meses}
    # ações de cada mês, para o tooltip por objeto (19/12/2026)
    do_mes = {mes: [] for mes in meses}
    for it in itens:
        data = it["conclusao"]
        if data is None:
            continue
        if data.year == ano and data.month in contagens:
            mes = data.month
        elif (data.year, 1 if data.month <= 6 else 2) < chave:
            mes = meses[0]
        else:
            mes = meses[-1]
        contagens[mes] += 1
        do_mes[mes].append(it)
    return meses, [contagens[mes] for mes in meses], [do_mes[mes] for mes in meses]


def _html_linha_tempo_mensal(meses, contagens, itens_mes=None):
    maximo = max(contagens) if contagens else 0
    colunas = []
    itens_mes = itens_mes or [[] for _ in meses]
    # Meses sem nenhuma entrega prevista são suprimidos da linha do tempo —
    # pedido do usuário em 12/11/2026.
    for mes, qtd, do_mes in zip(meses, contagens, itens_mes):
        if not qtd:
            continue
        altura = 4 + round(qtd / maximo * 28) if maximo else 4
        objs = {}
        for it in do_mes:
            q, v = objs.get(it["objeto"], (0, 0.0))
            objs[it["objeto"]] = (q + 1, v + float(it["investimento"] or 0))
        dica = dica_objetos.atributo(f"{_MESES_ABREV[mes - 1]} · entregas", qtd,
                                     sum(v for _, v in objs.values()),
                                     [(o, q, v) for o, (q, v) in objs.items()],
                                     avanco=dica_objetos.avanco_medio(
                                         pd.Series([it["avanco"] for it in do_mes], dtype=float)))
        if not dica:
            dica = f' title="{_MESES_ABREV[mes - 1]}: {qtd} entrega{"s" if qtd != 1 else ""}"'
        colunas.append(f'''<div class="entrega-tl-coluna"{dica}>
          <div class="entrega-tl-qtd">{qtd}</div>
          <div class="entrega-tl-barra" style="height:{altura}px"></div>
          <div class="entrega-tl-mes">{_MESES_ABREV[mes - 1]}</div>
        </div>''')
    return f'<div class="entrega-tl">{"".join(colunas)}</div>'


def _html_card_entrega(item, fichas_cartoes):
    avanco = item["avanco"]
    bloco_gauge = (_svg_gauge_avanco(avanco) if avanco is not None
                   else '<div class="entrega-sem-gauge">Avanço<br>não<br>informado</div>')
    conclusao = item["conclusao"].strftime("%d/%m/%Y") if item["conclusao"] is not None else "A definir"
    # Rótulo indica qual prazo está sendo usado: quem já está na fase
    # Execução do Objeto usa o prazo DA FASE; quem entrou só pelo status
    # Andamento (ainda numa fase anterior) usa a previsão ATUAL — pedido do
    # usuário em 12/11/2026.
    rotulo_conclusao = "Conclusão prevista (fase)" if item["na_fase_execucao"] else "Conclusão prevista (atual)"
    ficha = item["ficha"] or {}
    executor = ficha.get("executor")
    link_localizacao = ficha.get("link_localizacao")
    descricao = ficha.get("descricao")
    # Ícone de localização ao lado do município — abre o link em nova aba,
    # sem também abrir a ficha do card (stopPropagation) — pedido do
    # usuário em 11/11/2026.
    icone_local = (f'''<a href="{_html_esc(link_localizacao)}" target="_blank" rel="noopener"
             class="entrega-icone-local" title="Ver localização" onclick="event.stopPropagation()">
          {_SVG_ICONE_LOCALIZACAO}</a>''' if link_localizacao else "")
    # Mesma janela de ficha completa dos cards de Cláusulas Suspensivas
    # (lista compartilhada `fichas_cartoes`, índice = data-ficha) — pedido
    # do usuário em 11/11/2026.
    indice_ficha = _indice_ficha(fichas_cartoes, item["ficha"])
    return f'''<div class="entrega-card" role="button" tabindex="0" data-ficha="{indice_ficha}"
         title="Clique para ver todas as informações da ação">
      <div class="entrega-topo">
        <div class="entrega-identificacao">
          <div class="entrega-objeto">{_html_esc(item["objeto"])}</div>
          <div class="entrega-municipio-linha">
            <span class="entrega-municipio">{_html_esc(item["municipio"] or "Município não informado")}</span>
            {icone_local}
          </div>
          {f'<div class="entrega-executor">{_html_esc(executor)}</div>' if executor else ""}
        </div>
        <div class="entrega-gauge">{bloco_gauge}</div>
      </div>
      {f'<div class="entrega-descricao">{_html_esc(descricao)}</div>' if descricao else ""}
      <div class="entrega-rodape">
        <div><div class="entrega-destaque-rotulo">{rotulo_conclusao}</div>
          <div class="entrega-destaque-valor">{_html_esc(conclusao)}</div></div>
        <div><div class="entrega-destaque-rotulo">Investimento</div>
          <div class="entrega-destaque-valor entrega-destaque-investimento">{_html_esc(abreviar_moeda(item["investimento"]))}</div></div>
      </div>
    </div>'''


def _html_mapa_entregas(dados_mapa):
    # SVG estático (sem JS/API — mesma projeção do mapa coroplético do
    # painel, calculada em _mapa_entregas_municipios) com um <title> por
    # polígono pro tooltip nativo do navegador detalhar a quantidade de
    # entregas em cada semestre — pedido do usuário em 12/11/2026.
    if not dados_mapa:
        return ""
    registro = _registro_html()

    def _forma(p):
        # geometria gravada uma vez (defs) e só referenciada por mapa
        if registro is None:
            return f'polygon points="{p["pontos"]}"', "polygon"
        pid = registro["poligonos"].setdefault(p["pontos"], f'pm{len(registro["poligonos"])}')
        return f'use href="#{pid}"', "use"

    poligonos_svg = "".join(
        f'<{_forma(p)[0]} fill="#{p["cor"]}" '
        f'class="entrega-mapa-poligono{" entrega-mapa-poligono-com-dado" if p["com_dado"] else ""}">'
        f'<title>{_html_esc(p["titulo"])}</title></{_forma(p)[1]}>'
        for p in dados_mapa["poligonos"]
    )
    legenda_html = "".join(
        f'<div class="entrega-mapa-legenda-item"><span class="entrega-mapa-legenda-swatch" '
        f'style="background:#{item["cor"]}"></span>{_html_esc(item["rotulo"])}</div>'
        for item in dados_mapa["legenda"]
    )
    qtd = dados_mapa["qtd_municipios"]
    # Legenda à esquerda, mapa à direita dela — pedido do usuário em
    # 12/11/2026.
    return f'''<div class="entrega-mapa-bloco">
      <div class="entrega-mapa-titulo">Municípios beneficiados, por semestre de entrega</div>
      <div class="entrega-mapa-conteudo">
        <div class="entrega-mapa-legenda">
          {legenda_html}
          <div class="entrega-mapa-legenda-item entrega-mapa-legenda-sem-dado">
            <span class="entrega-mapa-legenda-swatch" style="background:#{_COR_MAPA_SEM_ENTREGA}"></span>Sem entrega prevista</div>
        </div>
        <svg viewBox="0 0 {dados_mapa["largura"]} {dados_mapa["altura"]}" class="entrega-mapa-svg">{poligonos_svg}</svg>
      </div>
      <div class="texto-secundario" style="margin-top:8px">{qtd} município{"s" if qtd != 1 else ""}
        beneficiado{"s" if qtd != 1 else ""} — passe o mouse sobre o mapa para ver o detalhamento por semestre.</div>
    </div>'''


def _html_panorama_entregas(m):
    # Panorama geral da seção, acima do detalhamento por semestre: valores
    # macro à esquerda (empilhados, alinhados verticalmente entre si) e o
    # mapa de municípios beneficiados à direita — pedido do usuário em
    # 12/11/2026. Mapa oculto (PAC_HTML_MOSTRAR_MAPA_ENTREGAS) a pedido do
    # usuário em 15/11/2026: as estatísticas passam a ocupar a largura toda,
    # lado a lado, em vez de empilhadas ao lado do mapa.
    total_municipios = m["entregas_mapa"]["qtd_municipios"] if m["entregas_mapa"] else 0
    mapa_html = _html_mapa_entregas(m["entregas_mapa"]) if PAC_HTML_MOSTRAR_MAPA_ENTREGAS else ""
    classe_corpo = "entrega-panorama-corpo" if PAC_HTML_MOSTRAR_MAPA_ENTREGAS else "entrega-panorama-corpo sem-mapa"
    return f'''<div class="entrega-panorama">
      <div class="{classe_corpo}">
        <div class="entrega-panorama-stats">
          <div class="entrega-panorama-stat">
            <div class="entrega-panorama-stat-valor">{m["qtd_execucao_objeto"]}</div>
            <div class="entrega-panorama-stat-rotulo">obras em execução do objeto ou em andamento</div>
          </div>
          <div class="entrega-panorama-stat">
            <div class="entrega-panorama-stat-valor entrega-panorama-stat-investimento">{_html_esc(abreviar_moeda(m["investimento_execucao_objeto"]))}</div>
            <div class="entrega-panorama-stat-rotulo">investimento total previsto</div>
          </div>
          <div class="entrega-panorama-stat">
            <div class="entrega-panorama-stat-valor">{total_municipios}</div>
            <div class="entrega-panorama-stat-rotulo">municípios beneficiados</div>
          </div>
        </div>
        {mapa_html}
      </div>
    </div>'''


def _html_entregas_execucao(m, fichas_cartoes):
    ent = m["entregas_execucao"]
    if not ent["ordem"]:
        return '<div class="texto-secundario" style="margin-top:20px">Nenhuma obra em execução do objeto ou ' \
               'com status Andamento neste recorte.</div>'
    blocos = []
    for indice, chave in enumerate(ent["ordem"], 1):
        itens = ent["grupos"][chave]
        investimento_semestre = sum(it["investimento"] for it in itens)
        avancos = [it["avanco"] for it in itens if it["avanco"] is not None]
        media_avanco = sum(avancos) / len(avancos) if avancos else None
        bloco_gauge_medio = (_svg_gauge_avanco(media_avanco, tamanho=64) if media_avanco is not None
                             else '<div class="entrega-sem-gauge entrega-sem-gauge-pequeno">Sem<br>informação</div>')
        # Linha do tempo com a quantidade de entregas por mês, ao lado do
        # número total de entregas do semestre — pedido do usuário em
        # 12/11/2026.
        contagem_mensal = _contagem_mensal_semestre(chave, itens)
        bloco_linha_tempo = (_html_linha_tempo_mensal(*contagem_mensal) if contagem_mensal else "")
        # Quantidade de entregas, avanço físico médio e investimento do
        # semestre em destaque (mesma ideia dos cartões de estatística do
        # Panorama/Composição por Origem) — pedido do usuário em
        # 11-12/11/2026.
        id_detalhe = f"detalhe-entrega-semestre-{indice}"
        blocos.append(f'''<div class="entrega-semestre">
          <div class="entrega-semestre-cabecalho">
            <span class="entrega-semestre-titulo">{_html_esc(ent["rotulos"][chave])}</span>
            <button type="button" class="btn-icone-detalhamento" title="Ver obras do semestre"
                    onclick="alternarDetalhamento(this, '{id_detalhe}')">+</button>
          </div>
          <div class="entrega-semestre-stats">
            <div class="entrega-semestre-stat entrega-semestre-stat-qtd">
              <div class="entrega-semestre-stat-principal">
                <div class="entrega-semestre-stat-valor">{len(itens)}</div>
                <div class="entrega-semestre-stat-rotulo">entrega{"s" if len(itens) != 1 else ""} prevista{"s" if len(itens) != 1 else ""}</div>
              </div>
              {bloco_linha_tempo}
            </div>
            <div class="entrega-semestre-stat entrega-semestre-stat-gauge">
              {bloco_gauge_medio}
              <div class="entrega-semestre-stat-rotulo">avanço físico médio</div>
            </div>
            <div class="entrega-semestre-stat">
              <div class="entrega-semestre-stat-valor entrega-semestre-stat-investimento">{_html_esc(abreviar_moeda(investimento_semestre))}</div>
              <div class="entrega-semestre-stat-rotulo">investidos no período</div>
            </div>
          </div>
          <div class="grade-entrega oculto" id="{id_detalhe}">{"".join(_html_card_entrega(it, fichas_cartoes) for it in itens)}</div>
        </div>''')
    return f'''{_html_panorama_entregas(m)}
      <div class="texto-secundario" style="margin:18px 0 6px">Detalhamento por semestre (até o fim do ano que
        vem; entregas mais distantes ficam agrupadas no fim) — conclusão (fase) para quem já está em Execução
        do Objeto, conclusão (atual) para quem ainda está em Andamento numa fase anterior.</div>
      {"".join(blocos)}'''


def _montar_html_variante(df, filtros, secoes, fichas_cartoes, comuns, rotulo_gestao="",
                          chave_gestao="todas", metricas_saida=None, secretaria=None,
                          partes_monitoramento=None, panorama_saida=None, fase=None, status=None,
                          partes_prazos=None):
    """Slides de UMA gestão (ou de todas), já numerados. Slides que não
    dependem dos dados (institucionais, páginas do Canva) entram uma vez só
    em `comuns` e aqui viram só um marcador (.slide-ref). Devolve
    (html dos slides, css).

    `secretaria`: quando informado, `df` já vem filtrado para UMA secretaria
    (ver montar_html_apresentacao — filtro de Secretaria no HTML do PAC, que
    precisa recalcular a apresentação inteira, não só Cláusulas/Entregas;
    pedido do usuário em 15/11/2026, trocando o filtro de Executor que tinha
    sido feito antes pelo mesmo motivo); usado só pra marcar o recorte no
    rodapé e pro clique nas tabelas (data-cards) restringir à chave "se"
    (secretaria) do mesmo jeito que já faz com "g" (gestão).

    `partes_monitoramento`: dict de resumo_acoes.montar_partes_html_
    monitoramento (ou None se a planilha "Ações do Cronograma" não existe
    ou nenhuma página MON_* foi pedida), calculado UMA VEZ só em
    montar_html_apresentacao e repassado pra cá — pedido do usuário em
    15/11/2026: incorporar o Monitoramento (base e filtros TOTALMENTE
    independentes do PAC) como mais um grupo de páginas da apresentação,
    sem recalcular a base dele a cada variante de gestão/secretaria (são
    até ~15 variantes por geração) nem duplicá-lo entre elas — as páginas
    MON_* entram em CHAVES_HTML_SEM_DADOS (mesmo mecanismo de cache já
    usado por ORGANOGRAMA/FLUXO_TRABALHO/Canva) e saem idênticas em toda
    gestão/secretaria."""
    # Indicação de progresso (30/12/2026): cada chamada é um recorte.
    progresso.etapa("Montando: " + " · ".join(
        [t for t in (rotulo_gestao, secretaria, fase or status) if t] or ["todas as ações"]))
    m = calcular_metricas(df)
    if metricas_saida is not None:
        metricas_saida[chave_gestao] = m
    # o clique num objeto/executor das tabelas só procura ações desta gestão
    # (e, se for uma variante de secretaria, só desta secretaria também)
    filtro_gestao = {} if chave_gestao == "todas" else {"g": chave_gestao}
    if secretaria:
        filtro_gestao = dict(filtro_gestao, se=secretaria)
    # `fase`: variante do filtro de Fase (mesmo mecanismo do de Secretaria —
    # df já vem só com essa fase) — pedido do usuário em 21/11/2026.
    if fase:
        filtro_gestao = dict(filtro_gestao, f=fase)
    # `status`: variante do filtro de Status, que substituiu o de Fase no
    # HTML (pedido do usuário em 26/11/2026) — df já vem só com esse status
    if status:
        filtro_gestao = dict(filtro_gestao, st=status)
    # manter_ordem=True: o painel de seleção do HTML permite reordenar os
    # cartões (inclusive intercalando as páginas do Canva), então a ordem
    # final é a que vier em `secoes`, não a ordem fixa do catálogo do PPTX
    # — pedido do usuário em 08/11/2026.
    paginas_canva = _paginas_canva_disponiveis()
    chaves_validas_html = {s["chave"] for s in SLIDES_APRESENTACAO} | {_chave_canva(n) for n, _ in paginas_canva}
    if not partes_monitoramento:
        # Sem Monitoramento disponível (planilha "Ações do Cronograma" não
        # encontrada, ou nenhuma página MON_* foi pedida): essas chaves nem
        # entram como válidas, pra nunca aparecerem — nem pela ordem
        # explícita, nem pelo "nada escolhido = tudo" de _preparar_plano —
        # pedido do usuário em 15/11/2026 ("sem as páginas MON_*").
        chaves_validas_html = chaves_validas_html - CHAVES_MONITORAMENTO
    if not partes_prazos:
        chaves_validas_html = chaves_validas_html - {"PRAZOS"}   # sem acesso, ou página não escolhida
    chaves_validas_html = chaves_validas_html - SLIDES_INSTITUCIONAIS_SO_PPTX
    escolhidas = _preparar_plano(m, secoes, contagem_paginas=_paginas_por_chave_html(m),
                                 manter_ordem=True, chaves_validas=chaves_validas_html)
    recorte = descrever_filtros(filtros)
    if rotulo_gestao:
        recorte = (recorte + " · " if recorte else "") + rotulo_gestao.title()
    if secretaria:
        recorte = (recorte + " · " if recorte else "") + f"Secretaria: {secretaria}"
    if fase:
        recorte = (recorte + " · " if recorte else "") + f"Fase: {fase}"
    if status:
        recorte = (recorte + " · " if recorte else "") + f"Status: {status}"

    # todo slide abaixo leva o mesmo recorte no rodapé; o número da página é
    # preenchido no fim, quando já se sabe quais slides entram
    def _html_cabecalho_rodape(tema, conteudo, classe_extra="", id_html=""):
        return _html_cabecalho_rodape_base(tema, "§PAG§", m["total_slides"], conteudo, recorte=recorte,
                                           classe_extra=classe_extra, id_html=id_html)

    # Página do Monitoramento ("Ações em Monitoramento", base e filtros
    # TOTALMENTE independentes do PAC — ver resumo_acoes.py): uma página só,
    # com rolagem (slide-continua, o mesmo recurso já usado pelo PANORAMA DA
    # CARTEIRA), juntando cards + gráfico dos 30 maiores + cartões por
    # município + quadros — igual à página autônoma, sem fatiar em vários
    # slides (pedido do usuário em 15/11/2026). Mesma moldura das páginas do
    # PAC, mas com o RECORTE DO MONITORAMENTO no rodapé (não o do
    # PAC/gestão/secretaria acima) e a data de "Base atualizada em" do
    # Monitoramento.
    def _slide_monitoramento(chave, titulo):
        if not partes_monitoramento:
            return []
        html = _html_cabecalho_rodape_base(
            titulo, "§PAG§", m["total_slides"], partes_monitoramento["secoes"][chave],
            recorte=partes_monitoramento["recorte"], classe_extra="slide-continua slide-monitoramento",
            chips=("eixo", "secretaria"), pac=False)
        # Título desta página é SÓ "AÇÕES EM MONITORAMENTO", sem nenhum
        # prefixo "PAC" (nem "PAC -", nem "PAC +") — pedido do usuário em
        # 18/11/2026, que reforçou: "NUNCA mude esse título, SEMPRE SERÁ
        # 'AÇÕES EM MONITORAMENTO'". NÃO alterar esta linha sem pedido
        # explícito do usuário.
        html = html.replace(f"PAC - {_html_esc(titulo)}", _html_esc(titulo), 1)
        texto_pac = texto_base_atualizada()
        texto_mon = partes_monitoramento.get("data_atualizacao_texto") or ""
        if texto_pac and texto_mon:
            html = html.replace(_html_esc(texto_pac), _html_esc(texto_mon), 1)
        # Rodapé "Fonte: <planilha> · posição em MM/AAAA": da planilha Ações
        # do Cronograma, não da do PAC (antes saía a do PAC nesta página
        # também) — pedido do usuário em 20/11/2026, junto com a data acima.
        fonte_mon = partes_monitoramento.get("fonte_texto") or ""
        posicao_mon = partes_monitoramento.get("posicao_texto") or ""
        if fonte_mon and posicao_mon:
            html = re.sub(r"<span>Fonte: [^<]*? · posição em [0-9/]+",
                          lambda _m: f"<span>Fonte: {_html_esc(fonte_mon)} · posição em {_html_esc(posicao_mon)}",
                          html, count=1)
        return [html]

    # Controle de Prazos (relatorio_prazos.partes_apresentacao) — 15/12/2026:
    # base e filtros próprios, uma página com rolagem, sem nada do PAC.
    def _slide_prazos():
        if not partes_prazos:
            return []
        html = _html_cabecalho_rodape_base(
            "CONTROLE DE PRAZOS", "§PAG§", m["total_slides"], partes_prazos["html"],
            recorte=partes_prazos["recorte"], classe_extra="slide-continua slide-prazos",
            chips=("prz-alerta", "prz-orgao"), pac=False, id_html="slide-prazos")
        texto_pac = texto_base_atualizada()
        if texto_pac:
            atual = partes_prazos["atualizado"]
            html = html.replace(_html_esc(texto_pac), _html_esc(f"Cadastro atualizado em: {atual}" if atual else ""), 1)
        return [re.sub(r"<span>Fonte: [^<]*? · posição em [0-9/]+",
                       f"<span>Fonte: Controle de Prazos (Pautas do Gabinete) · posição em {relogio.hoje_bahia():%m/%Y}",
                       html, count=1)]

    total_investimento = m["total_investimento"]

    # --- slide 1 ---
    cards_status = [
        ("CONCLUÍDO / INAUGURADO", m["qtd_concluido"], m["investimento_concluido"], "2E7D32"),
        ("EM OBRAS / ANDAMENTO", m["qtd_andamento"], m["investimento_andamento"], "0B5CAD"),
        ("SELEÇÃO / PREPARATÓRIA / LICITAÇÃO", m["qtd_preparatoria"], m["investimento_preparatoria"], AZUL_CLARO_MARCA),
        ("PARALISADO", m["qtd_paralisado"], m["investimento_paralisado"], "C62828"),
    ]
    frac_contratado = (m["total_contratado"] / total_investimento * 100) if total_investimento else 0
    # O card "EM OBRAS / ANDAMENTO" vira atalho pra seção de possibilidades
    # de entrega (Execução do Objeto) — pedido do usuário em 11/11/2026.
    # mostrarPorId() é no-op se a seção não estiver na apresentação atual.
    # Investimento de cada categoria exibido dentro do próprio cartão —
    # pedido do usuário em 12/11/2026.
    def _cartao_status(rot, qtd, investimento, c):
        atalho = rot == "EM OBRAS / ANDAMENTO"
        atributos = (f''' onclick="mostrarPorId('{ID_HTML_ENTREGAS_EXECUCAO}')" role="button" tabindex="0"'''
                     if atalho else "")
        classe = "cartao-status cartao-status-link" if atalho else "cartao-status"
        return (f'<div class="{classe}"{atributos}><div class="cs-barra" style="background:#{c}"></div>'
                f'<div class="cs-num" style="color:#{c}">{qtd}</div>'
                f'<div class="cs-investimento">{_html_esc(abreviar_moeda(investimento))}</div>'
                f'<div class="cs-rotulo">{_html_esc(rot)}</div></div>')
    cartoes_status_html = f'''<div class="cartoes-grade">
        {"".join(_cartao_status(rot, qtd, investimento, c) for rot, qtd, investimento, c in cards_status if qtd > 0)}
      </div>'''
    # panorama_html/slide1 são montados mais abaixo, depois de _html_quadro()
    # e do bloco de T.C. não firmado por fonte (R$12,5Bi) — página única com
    # a Visão Geral, pedido do usuário em 08/11/2026.

    # --- slide 2 ---
    slide2 = _html_cabecalho_rodape("COMPOSIÇÃO POR ORIGEM DO RECURSO", f'''
      <div class="grafico-origem">{_html_grafico_fase(m, _grafico_total_fontes(m), ROTULO_GRAFICO_ORIGEM)}</div>
      <div class="tres-colunas" style="margin-top:24px">
        {"".join(f"""<div class="cartao-destaque">
          <div class="cd-rotulo">{_html_esc(rot)}</div>
          <div class="cd-valor" style="color:#{cor_v}">{_html_esc(abreviar_moeda(valor))}</div>
          <div class="cd-rodape">{_html_esc(pct(valor, total_investimento))} do investimento total</div>
        </div>""" for rot, valor, cor_v in _parcelas(m))}
      </div>
      <div class="nota-rodape">* Financiamento classificado como parcela Estadual por definição adotada nesta
      apresentação — a base não distingue dívida do Estado com aval federal de financiamento federal direto.</div>
    ''')

    # --- Composição por Fase: um card por fase, lado a lado, e o clique no
    # card abre o detalhamento por objeto da fase logo abaixo da linha de
    # cards (só um aberto por vez — ver faseCardAlternar no JS) — pedido do
    # usuário em 17/11/2026. Antes (08/11/2026) eram as fases empilhadas,
    # cada uma com o botão "Ver detalhamento por objeto".
    cards_fases_html, detalhes_fases_html = [], []
    for idx_fase, (fase, (rotulo_f, c_f, a_f, fontes_f)) in enumerate(zip(m["fases_ordem"], _fases_por_fonte(m)), 1):
        grafico = (rotulo_f, c_f, a_f, fontes_f)
        blocos = []
        for titulo, indice, cor in BLOCOS_OBJETOS:
            linhas = _linhas_objetos(m, fase, indice, qtd_grupos=m["fase_objeto_qtd"][fase])
            if linhas:
                blocos.append(([titulo, COLUNA_QTD_ACOES] + COLUNAS_FONTES_OBJETOS, linhas, cor))
        blocos = _blocos_alinhados(blocos)
        nota = _nota_objetos(m, fase, [cab for cab, _, _ in blocos])
        id_detalhe = f"detalhe-fase-{idx_fase}"
        if blocos:
            tabelas_html = "".join(
                _html_tabela(cabecalho, linhas, linhas_bold={len(linhas) - 1}, cor_cabecalho=cor,
                             clique=(dict(filtro_gestao, f=fase), "o", 1 if cor == LARANJA else 0))
                for cabecalho, linhas, cor in blocos
            )
            detalhes_fases_html.append(f'''
        <div class="composicao-fase detalhamento-fase fase-detalhe oculto" id="{id_detalhe}">
          <div class="fase-detalhe-titulo">{_html_esc(rotulo_f)} — detalhamento por objeto</div>
          {tabelas_html}
          {f'<div class="nota-rodape" style="margin-top:6px">{_html_esc(nota)}</div>' if nota else ""}
        </div>''')
        cards_fases_html.append(_html_card_fase(grafico, id_detalhe if blocos else None))
    # uma coluna por fase (hoje 4: Selecionada, Licitação, Execução do Objeto
    # e Concluída), todas na mesma linha; 1 coluna em tela estreita (CSS)
    composicao_fase_html = (f'<div class="fase-cards" style="--n-fases:{max(1, len(cards_fases_html))}">'
                            f'{"".join(cards_fases_html)}</div>'
                            f'{"".join(detalhes_fases_html)}')

    # --- Composição por Eixo/Executor (pedido do usuário em 11/11/2026):
    # mesmo desenho da Composição por Fase — um gráfico por eixo, aberto por
    # fonte, e atrás do botão as tabelas dos executores do eixo (T.C. não
    # firmado e firmado, fontes em colunas). Eixos do maior pro menor.
    chaves_fonte = [k for _, k, *_ in _fontes_por_fase(m)]
    blocos_eixos_html, detalhes_eixos_html = [], []
    for idx_eixo, e in enumerate(m["eixos_ordem"], 1):
        fontes_e = [(ROTULOS_CURTOS_FONTE[k], *m["fonte_eixo"][k][e], cheia, clara)
                    for _, k, cheia, clara, _, _ in _fontes_por_fase(m)]
        c_e, a_e = sum(x[1] for x in fontes_e), sum(x[2] for x in fontes_e)
        if not _linha_com_valor(c_e, a_e):
            continue
        blocos = []
        for titulo, indice, cor in BLOCOS_OBJETOS:
            linhas = _linhas_objetos(m, None, indice, grupos=m["eixo_executor"][e], qtd_grupos=m["eixo_executor_qtd"][e])
            if linhas:
                blocos.append(([titulo.replace("OBJETO", "EXECUTOR"), COLUNA_QTD_ACOES] + COLUNAS_FONTES_OBJETOS,
                               linhas, cor))
        blocos = _blocos_alinhados(blocos)
        nota = ""
        if any("NÃO DISCRIMINADO*" in cab for cab, _, _ in blocos):
            nota = _nota_nao_discriminado(m)
            if any(f["nao_discriminado"][0] <= -0.5 for f in m["eixo_executor"][e].values()):
                nota += " Valor negativo: detalhamento por fonte maior que o Valor Contratado na base."
        # cards lado a lado, como a Composição por Fase (pedido do usuário
        # em 17/11/2026): o clique no card do eixo abre os executores dele
        id_detalhe = f"detalhe-eixo-executor-{idx_eixo}"
        if blocos:
            detalhes_eixos_html.append(f'''
        <div class="composicao-fase detalhamento-fase fase-detalhe oculto" id="{id_detalhe}">
          <div class="fase-detalhe-titulo">{_html_esc(e)} — detalhamento por executor</div>
          {"".join(_html_tabela(cab, linhas, linhas_bold={len(linhas) - 1}, cor_cabecalho=cor,
                                clique=(dict(filtro_gestao, e=e), "x", 1 if cor == LARANJA else 0))
                   for cab, linhas, cor in blocos)}
          {f'<div class="nota-rodape" style="margin-top:6px">{_html_esc(nota)}</div>' if nota else ""}
        </div>''')
        blocos_eixos_html.append(_html_card_fase((e, c_e, a_e, fontes_e), id_detalhe if blocos else None,
                                                 detalhe_txt="executor"))
    composicao_eixo_html = _html_grade_cards(blocos_eixos_html, detalhes_eixos_html)

    # --- Composição por Executor/Objeto (pedido do usuário em 11/11/2026):
    # mesmo desenho — um gráfico por executor, aberto por fonte, e atrás do
    # botão as tabelas dos objetos do executor.
    blocos_executores_html, detalhes_executores_html = [], []
    for idx_ex, x in enumerate(m["executores_ordem"], 1):
        grupos_x = m["executor_objeto"][x]
        qtd_x = m["executor_objeto_qtd"][x]
        fontes_x = [(ROTULOS_CURTOS_FONTE[k], sum(g[k][0] for g in grupos_x.values()),
                     sum(g[k][1] for g in grupos_x.values()), cheia, clara)
                    for _, k, cheia, clara, _, _ in _fontes_por_fase(m)]
        c_x, a_x = sum(f[1] for f in fontes_x), sum(f[2] for f in fontes_x)
        if not _linha_com_valor(c_x, a_x):
            continue
        blocos = []
        for titulo, indice, cor in BLOCOS_OBJETOS:
            linhas = _linhas_objetos(m, None, indice, grupos=grupos_x, qtd_grupos=qtd_x)
            if linhas:
                blocos.append(([titulo, COLUNA_QTD_ACOES] + COLUNAS_FONTES_OBJETOS, linhas, cor))
        blocos = _blocos_alinhados(blocos)
        nota = ""
        if any("NÃO DISCRIMINADO*" in cab for cab, _, _ in blocos):
            nota = _nota_nao_discriminado(m)
            if any(f["nao_discriminado"][0] <= -0.5 for f in grupos_x.values()):
                nota += " Valor negativo: detalhamento por fonte maior que o Valor Contratado na base."
        # cards lado a lado (pedido do usuário em 17/11/2026): o clique no
        # card do executor abre os objetos dele
        id_detalhe = f"detalhe-executor-objeto-{idx_ex}"
        if blocos:
            detalhes_executores_html.append(f'''
        <div class="composicao-fase detalhamento-fase fase-detalhe oculto" id="{id_detalhe}">
          <div class="fase-detalhe-titulo">{_html_esc(x)} — detalhamento por objeto</div>
          {"".join(_html_tabela(cab, linhas, linhas_bold={len(linhas) - 1}, cor_cabecalho=cor,
                                clique=(dict(filtro_gestao, x=x), "o", 1 if cor == LARANJA else 0))
                   for cab, linhas, cor in blocos)}
          {f'<div class="nota-rodape" style="margin-top:6px">{_html_esc(nota)}</div>' if nota else ""}
        </div>''')
        blocos_executores_html.append(_html_card_fase((x, c_x, a_x, fontes_x), id_detalhe if blocos else None))
    composicao_executor_html = _html_grade_cards(blocos_executores_html, detalhes_executores_html)

    # As três composições viram cards lado a lado no Panorama; o clique abre
    # a escolhida logo abaixo, uma por vez (pedido do usuário em 17/11/2026)
    def _qtd(n, um, varios):
        return f"{n} {um if n == 1 else varios}"
    composicoes = [
        ("COMPOSIÇÃO POR FASE", _qtd(len(cards_fases_html), "fase", "fases"), "detalhe-composicao-fase"),
        ("COMPOSIÇÃO POR EIXO/EXECUTOR", _qtd(len(blocos_eixos_html), "eixo", "eixos"), "detalhe-composicao-eixo"),
        ("COMPOSIÇÃO POR EXECUTOR/OBJETO", _qtd(len(blocos_executores_html), "executor", "executores"),
         "detalhe-composicao-executor"),
    ]

    # --- slide 4 (novo): status por fase e origem do recurso ---
    blocos_fase = []
    for rotulo, chave, cheia, clara, c_val, a_val in _fontes_por_fase(m):
        if not _linha_com_valor(c_val, a_val):
            continue
        linhas_fase = "".join(_html_linha_tabela(rotulo_fase(f), *m["fonte_fase"][chave][f], c_val + a_val, cheia, clara)
                              for f in m["fases_ordem"])
        blocos_fase.append(f'''<div class="bloco-fonte-fase compacto">
          {_html_linha_tabela(rotulo, c_val, a_val, total_investimento, cheia, clara)}
          <div class="nivel-2">{linhas_fase}</div>
        </div>''')
    slide2b = _html_cabecalho_rodape("STATUS POR FASE E ORIGEM DO RECURSO", f'''
      <div class="rotulo-secao" style="display:flex;justify-content:space-between;align-items:baseline">
        <span>INVESTIMENTO POR FONTE E FASE (T.C. firmado + T.C. não firmado)*</span>
        <span style="font-size:13px;font-weight:400;color:#5B6576;text-transform:none">{_html_esc(LEGENDA_FASES)}</span>
      </div>
      <div class="bloco-barras tabela-fases">{_html_cabecalho_tabela()}{"".join(blocos_fase)}</div>
      <div class="nota-rodape" style="margin-top:4px">{_html_esc(_nota_nao_discriminado(m))}</div>
    ''')

    # --- slides de eixo (novos): tabela paginada, ver _slides_tabela_eixo ---
    def _html_slides_eixo(tema, rotulo_secao, legenda, grupos):
        paginas = _paginar_grupos(grupos)
        saida = []
        for i, pagina in enumerate(paginas, 1):
            blocos = _html_blocos_grupos(pagina, total_investimento)
            saida.append(_html_cabecalho_rodape(_tema_paginado(tema, i, len(paginas)), f'''
              <div class="rotulo-secao" style="display:flex;justify-content:space-between;align-items:baseline">
                <span>{_html_esc(rotulo_secao)}</span>
                <span style="font-size:13px;font-weight:400;color:#5B6576;text-transform:none">{_html_esc(legenda)}</span>
              </div>
              <div class="bloco-barras tabela-fases">{_html_cabecalho_tabela()}{blocos}</div>
              <div class="nota-rodape" style="margin-top:4px">{_html_esc(_nota_eixos(m, grupos))}</div>
            '''))
        return saida

    slides_eixo_fonte = _html_slides_eixo("INVESTIMENTO POR EIXO E FONTE",
                                          "INVESTIMENTO TOTAL, POR EIXO E FONTE (T.C. firmado + T.C. não firmado)*",
                                          LEGENDA_EIXO_FONTE, _grupos_eixo_fonte(m))
    slides_fonte_eixo = _html_slides_eixo("INVESTIMENTO POR FONTE E EIXO",
                                          "INVESTIMENTO TOTAL, POR FONTE E EIXO (T.C. firmado + T.C. não firmado)*",
                                          LEGENDA_FASES, _grupos_fonte_eixo(m))

    # --- slide 3 ---
    total_contratado = m["total_contratado"]
    slide3 = _html_cabecalho_rodape("EXECUÇÃO DO T.C. FIRMADO, POR FONTE", f'''
      <div class="duas-colunas-desiguais">
        <div>
          <div class="rotulo-secao">TOTAL COM T.C. FIRMADO</div>
          <div class="valor-principal" style="color:#2E7D32">{_html_esc(abreviar_moeda(total_contratado))}</div>
        </div>
        <div class="texto-secundario" style="align-self:center">Detalhamento por fonte disponível para
        {_html_esc(pct(total_contratado * m["cobertura_detalhamento_pct"], total_contratado))} do valor com T.C. firmado.</div>
      </div>
      <div class="bloco-barras" style="margin-top:20px">
        {"".join(_html_barra(rot, valor, total_contratado, cor_b, 340) for rot, valor, cor_b in (
            ("APOIADO (OGU) - T.C. FIRMADO", m["contratado_ogu"], COR_OGU),
            ("FINANCIAMENTO - T.C. FIRMADO", m["contratado_financiamento"], COR_FINANCIAMENTO),
            ("RECURSO ESTADUAL - T.C. FIRMADO", m["contratado_estadual"], COR_ESTADUAL),
            ("NÃO DISCRIMINADO", m["contratado_nao_discriminado"], COR_NAO_DISCRIMINADO),
        ) if abs(valor) >= 0.5)}
      </div>
      <div class="caixa-pendencia">⚠ PENDÊNCIA — {m['qtd_sem_detalhamento']} ação sem nenhuma categoria de origem
      preenchida e mais ações com divergência entre Valor Contratado e o detalhamento — já sinalizadas no
      Controle de Qualidade do painel, aguardando correção de cadastro.</div>
    ''')

    # --- slide 4 ---
    por_eixo_ord = m["por_eixo"].sort_values("A_CONTRATAR", ascending=False).head(5)
    slide4 = _html_cabecalho_rodape("RECURSOS COM T.C. NÃO FIRMADO", f'''
      <div class="rotulo-secao">VALOR TOTAL COM T.C. NÃO FIRMADO</div>
      <div class="valor-principal" style="color:#E68A00">{_html_esc(abreviar_moeda(m["total_a_contratar"]))}</div>
      <div class="texto-secundario">{_html_esc(pct(m["total_a_contratar"], total_investimento))} do investimento
      total da carteira ainda não tem instrumento assinado</div>
      <div class="duas-colunas" style="margin-top:24px; align-items:start">
        <div>
          <div class="rotulo-secao" style="margin-bottom:14px">POR FONTE</div>
          <div class="bloco-barras">
            {"".join(_html_barra(rot, valor, m["total_a_contratar"], cor_b, 170) for rot, valor, cor_b in (
                ("OGU (Apoiado)", m["a_contratar_ogu"], COR_OGU_CLARO),
                ("Financiamento", m["a_contratar_financiamento"], COR_FINANCIAMENTO_CLARO),
                ("Recurso Estadual", m["a_contratar_estadual"], COR_ESTADUAL_CLARO),
            ) if abs(valor) >= 0.5)}
          </div>
        </div>
        <div>
          <div class="rotulo-secao" style="margin-bottom:14px">POR EIXO (top 5 em valor com T.C. não firmado)</div>
          <div class="bloco-barras">
            {"".join(_html_barra(eixo, float(linha["A_CONTRATAR"]), m["total_a_contratar"], "2F7F92", 230) for eixo, linha in por_eixo_ord.iterrows())}
          </div>
        </div>
      </div>
    ''')

    # --- cláusulas suspensivas: cards por ação, agrupados por eixo (pedido do
    # usuário em 10/11/2026) — ver _calcular_clausulas ---
    cores_prazo = {"vencida": VERMELHO, "proxima": LARANJA, "no_prazo": VERDE, "sem_data": COR_NAO_DISCRIMINADO}

    def _texto_prazo(acao):
        dias = acao["dias"]
        if dias is None:
            return "sem data"
        if dias < 0:
            return f"vencida há {-dias} dia{'s' if dias != -1 else ''}"
        if dias == 0:
            return "vence hoje"
        return f"vence em {dias} dia{'s' if dias != 1 else ''}"

    def _bloco_vigencia(acao, cor_p):
        # Vigência em destaque (pedido do usuário em 10/11/2026): faixa
        # própria com a data grande e o prazo restante num selo colorido.
        data = acao["vigencia"].strftime("%d/%m/%Y") if acao["vigencia"] else "Não informada"
        return f'''<div class="cl-vig" style="border-color:#{cor_p};background:#{cor_p}14">
              <div><div class="cl-vig-rotulo">Vigência da cláusula</div>
                <div class="cl-vig-data" style="color:#{cor_p}">{_html_esc(data)}</div></div>
              <span class="cl-vig-selo" style="background:#{cor_p}">{_html_esc(_texto_prazo(acao))}</span>
            </div>'''

    # Fichas das ações em cards, embutidas uma vez no HTML (JSON) e abertas
    # numa janela ao clicar no card — índice = data-ficha do card. Lista
    # compartilhada com os cards de Execução do Objeto (ver
    # _html_entregas_execucao) — uma única janela de ficha serve as duas
    # seções — pedido do usuário em 11/11/2026.
    def _card_clausula(acao):
        cor_p = cores_prazo[acao["prazo"]]
        chips = "".join(f'<span class="cl-chip">{_html_esc(t)}</span>'
                        for t in (acao["situacao"], acao["fase"], acao["status"]) if t)
        motivo = (f'<div class="cl-motivo-rotulo">Motivo / pendência</div>'
                  f'<div class="cl-motivo" title="{_html_esc(acao["motivo"])}">{_html_esc(acao["motivo"])}</div>'
                  if acao["motivo"] else '<div class="cl-motivo cl-sem-motivo">Motivo não informado na planilha</div>')
        indice_ficha = _indice_ficha(fichas_cartoes, acao["ficha"])
        return f'''<div class="cl-card" role="button" tabindex="0" title="Clique para ver todas as informações da ação"
             data-ficha="{indice_ficha}" data-fase="{_html_esc(acao["fase"] or "NÃO INFORMADA")}"
             data-prazo="{acao["prazo"]}" data-valor="{acao["valor"]:.2f}">
          <div class="cl-faixa" style="background:#{cor_p}"></div>
          <div class="cl-corpo">
            <div class="cl-topo">
              <div>
                <div class="cl-objeto">{_html_esc(acao["objeto"])}</div>
                <div class="cl-municipio">{_html_esc(acao["municipio"] or "Município não informado")}</div>
              </div>
              <div class="cl-valor">{_html_esc(abreviar_moeda(acao["valor"]))}</div>
            </div>
            <div class="cl-chips">{chips}</div>
            {_bloco_vigencia(acao, cor_p)}
            {motivo}
          </div>
        </div>'''

    prazos = m["clausulas_prazo"]
    kpis_clausula = [
        ("CLÁUSULA SUSPENSIVA NÃO RETIRADA", str(m["clausulas_qtd"]),
         f'{abreviar_moeda(m["clausulas_valor"])} em investimento', NAVY),
        ("VIGÊNCIA VENCIDA", str(prazos["vencida"]), "ações com prazo já expirado", VERMELHO),
        (f"VENCE EM ATÉ {DIAS_ALERTA_VIGENCIA} DIAS", str(prazos["proxima"]), "ações que pedem prioridade", LARANJA),
        ("CLÁUSULA RETIRADA (TOTAL)", str(m["qtd_clausula_retirada_total"]), "ações já liberadas", VERDE),
    ]
    # ids dos três primeiros números: o filtro de fase os recalcula no navegador
    ids_kpi = ["cl-kpi-qtd", "cl-kpi-vencida", "cl-kpi-proxima", ""]
    kpis_html = "".join(f'''<div class="cartao-status"><div class="cs-barra" style="background:#{c}"></div>
        <div class="cs-num" style="color:#{c}"{f' id="{i}"' if i else ""}>{_html_esc(n)}</div>
        <div class="cs-rotulo">{_html_esc(rot)}<div class="cl-kpi-sub"{' id="cl-kpi-valor"' if i == "cl-kpi-qtd" else ""}>{_html_esc(sub)}</div></div></div>'''
                        for (rot, n, sub, c), i in zip(kpis_clausula, ids_kpi))
    def _resumo_prazos_eixo(acoes_eixo):
        # Mini-contagem por prazo no cabeçalho do eixo — dá pra ver a
        # urgência mesmo com os cards recolhidos.
        # Todos os prazos entram (os zerados escondidos): o filtro de fase
        # recalcula as contagens no navegador.
        partes = []
        for chave, rot in (("vencida", "vencida"), ("proxima", f"≤ {DIAS_ALERTA_VIGENCIA} dias"),
                           ("no_prazo", "no prazo"), ("sem_data", "sem data")):
            n = sum(1 for a in acoes_eixo if a["prazo"] == chave)
            partes.append(f'<span class="cl-eixo-prazo" data-prazo="{chave}" data-rotulo="{_html_esc(rot)}" '
                          f'style="color:#{cores_prazo[chave]}{"" if n else ";display:none"}">● {n} {rot}</span>')
        return "".join(partes)

    def _card_executor(i, nome_executor, acoes_executor):
        # Executor em CARD (pedido do usuário em 19/11/2026): quantidade,
        # valor, barra e contagem por prazo; clicar abre o grupo de cards
        # das ações (cl-eixo com o mesmo id) logo abaixo da grade. Os
        # números são recalculados pelo filtro de fase (JS_CLAUSULAS).
        qtd = len(acoes_executor)
        pz = {k: sum(1 for a in acoes_executor if a["prazo"] == k)
              for k in ("vencida", "proxima", "no_prazo", "sem_data")}
        pior = next((k for k in ("vencida", "proxima", "no_prazo", "sem_data") if pz[k]), "sem_data")
        barra = "".join(f'<i data-prazo="{k}" style="flex:{n};background:#{cores_prazo[k]}{"" if n else ";display:none"}"></i>'
                        for k, n in pz.items())
        return f'''<div class="cl-exec" role="button" tabindex="0" data-alvo="detalhe-clausula-executor-{i}"
             style="border-top-color:#{cores_prazo[pior]}" title="Ver as ações do executor"
             onclick="clAlternarExecutor(this)" onkeydown="if(event.key==='Enter'||event.key===' '){{event.preventDefault();clAlternarExecutor(this);}}">
          <div class="cl-exec-topo"><span class="cl-exec-nome">{_html_esc(nome_executor)}</span>
            <span class="cl-exec-btn">+</span></div>
          <div class="cl-exec-numeros"><span class="cl-exec-qtd">{qtd}</span>
            <span class="cl-exec-qtd-rot">aç{"ões" if qtd != 1 else "ão"}</span>
            <span class="cl-exec-valor">{_html_esc(abreviar_moeda(sum(a["valor"] for a in acoes_executor)))}</span></div>
          <div class="cl-exec-barra">{barra}</div>
          <div class="cl-resumo-prazos">{_resumo_prazos_eixo(acoes_executor)}</div>
        </div>'''

    if m["clausulas_por_executor"]:
        # Grade de cards de executor + um grupo de cards de ação por
        # executor, recolhido por padrão (abre ao clicar no card do
        # executor); o "Gerar PDF" já expande tudo antes de imprimir.
        executores = list(enumerate(m["clausulas_por_executor"], 1))
        grupos_clausula_html = (
            '<div class="cl-exec-grade">'
            + "".join(_card_executor(i, n, a) for i, (n, a) in executores)
            + '</div>'
            + "".join(f'''<div class="cl-eixo oculto" id="detalhe-clausula-executor-{i}">
          <div class="cl-eixo-cabecalho">
            <span class="cl-eixo-titulo">
              <span class="cl-eixo-nome">{_html_esc(nome_executor)}</span>
            </span>
            <span class="cl-eixo-resumo">{len(acoes_executor)} aç{"ões" if len(acoes_executor) != 1 else "ão"} ·
              {_html_esc(abreviar_moeda(sum(a["valor"] for a in acoes_executor)))}</span>
          </div>
          <div class="cl-grade">{"".join(_card_clausula(a) for a in acoes_executor)}</div>
        </div>''' for i, (nome_executor, acoes_executor) in executores))
    else:
        grupos_clausula_html = ('<div class="texto-secundario" style="margin-top:30px">Nenhuma ação com cláusula '
                                'suspensiva pendente neste recorte.</div>')

    # Filtro por FASE, seleção múltipla (pedido do usuário em 11/11/2026):
    # nenhuma fase marcada = todas. Filtra só os cards desta seção.
    fases_clausula = sorted({a["fase"] or "NÃO INFORMADA" for _n, lista in m["clausulas_por_executor"]
                             for a in lista})
    filtro_fase_html = ('<div class="cl-filtro"><span class="cl-filtro-rotulo">Fase:</span>'
                        + "".join(f'<button type="button" class="cl-filtro-btn" data-fase="{_html_esc(f)}" '
                                  f'onclick="clAlternarFase(this)">{_html_esc(f)}</button>' for f in fases_clausula)
                        + '<button type="button" class="cl-filtro-limpar" onclick="clLimparFases(this)">Todas</button>'
                        + '</div>') if len(fases_clausula) > 1 else ""
    legenda_prazo = "".join(f'<span><i style="background:#{cores_prazo[k]}"></i>{rot}</span>' for k, rot in (
        ("vencida", "Vigência vencida"), ("proxima", f"Vence em até {DIAS_ALERTA_VIGENCIA} dias"),
        ("no_prazo", "No prazo"), ("sem_data", "Sem data")))
    slide_clausulas = _html_cabecalho_rodape("CLÁUSULAS SUSPENSIVAS", f'''
      <div class="cartoes-grade cl-kpis">{kpis_html}</div>
      <div class="cl-legenda">{legenda_prazo}</div>
      {filtro_fase_html}
      {grupos_clausula_html}
      <div id="cl-sem-resultado" class="texto-secundario" style="display:none;margin-top:30px">Nenhuma ação
      com cláusula suspensiva pendente nas fases selecionadas.</div>
      <div class="nota-rodape">* Valor = investimento total da ação (T.C. firmado + não firmado). Cards ordenados
      pela data de vigência da cláusula (mais urgente primeiro); executores do maior para o menor valor.
      <span class="so-tela">Clique num card para ver todas as informações da ação.</span></div>
    ''', classe_extra="slide-continua")

    # --- panorama + visão geral: página única (pedido do usuário em
    # 08/11/2026; antes eram 2 páginas com investimento total, barra e cards
    # duplicados — agora o valor de T.C. não firmado por fonte e a tabela de
    # investimento por fase entram na página do Panorama) ---
    recursos_a_contratar = "" if abreviar_moeda(m["total_a_contratar"]) == "-" else f'''<div class="vg-recursos">
          <div class="rotulo-secao">{_html_esc(ROTULO_RECURSOS_A_CONTRATAR)}</div>
          <div class="valor-principal" style="color:#{LARANJA}">{_html_esc(abreviar_moeda(m["total_a_contratar"]))}</div>
          <div class="linha-icone-detalhamento">
            <span class="label-detalhamento">Detalhamento por fonte</span>
            <button type="button" class="btn-icone-detalhamento" title="Ver detalhamento por fonte"
                    onclick="alternarDetalhamento(this, 'detalhe-fontes-recurso')">+</button>
          </div>
          <div class="detalhamento-fontes oculto" id="detalhe-fontes-recurso">
            {"".join(f'<div class="vg-recurso-linha">{_html_esc(linha)}</div>' for linha in _linhas_recursos_a_contratar(m))}
          </div>
        </div>'''
    recursos_contratados = "" if abreviar_moeda(m["total_contratado"]) == "-" else f'''<div class="vg-recursos vg-firmado">
          <div class="rotulo-secao">{_html_esc(ROTULO_RECURSOS_CONTRATADOS)}</div>
          <div class="valor-principal" style="color:#2E7D32">{_html_esc(abreviar_moeda(m["total_contratado"]))}</div>
          <div class="linha-icone-detalhamento">
            <span class="label-detalhamento">Detalhamento por fonte</span>
            <button type="button" class="btn-icone-detalhamento" title="Ver detalhamento por fonte"
                    onclick="alternarDetalhamento(this, 'detalhe-fontes-firmado')">+</button>
          </div>
          <div class="detalhamento-fontes oculto" id="detalhe-fontes-firmado">
            {"".join(f'<div class="vg-recurso-linha">{_html_esc(linha)}</div>' for linha in _linhas_recursos_contratados(m))}
          </div>
        </div>'''
    panorama_html = f'''<div class="visao-geral">
      <div class="vg-topo">
        <div>
          <div class="rotulo-secao">INVESTIMENTO TOTAL DA CARTEIRA</div>
          <div class="valor-principal" style="color:#0B1F3F">{_html_esc(abreviar_moeda(total_investimento))}</div>
          <div class="texto-secundario">{m["qtd_acoes"]} ações do PAC acompanhadas pelo Estado da Bahia</div>
        </div>
        <div class="vg-termos">{recursos_contratados}{recursos_a_contratar}</div>
      </div>
      <div class="barra-empilhada">{"".join(seg for seg in [
        f'''<div class="barra-empilhada-seg" style="width:{frac_contratado:.2f}%;background:#2E7D32">
          <div class="be-sub">{_html_esc(pct(m["total_contratado"], total_investimento))}</div>
        </div>''' if m["total_contratado"] > 0 else "",
        f'''<div class="barra-empilhada-seg" style="width:{100 - frac_contratado:.2f}%;background:#E68A00">
          <div class="be-sub">{_html_esc(pct(m["total_a_contratar"], total_investimento))}</div>
        </div>''' if m["total_a_contratar"] > 0 else "",
      ] if seg)}</div>
      {cartoes_status_html}
      <div class="comp-secoes" style="margin-top:40px">
        <div class="fase-cards comp-cards" style="--n-fases:3">{"".join(_html_card_composicao(t, sub, id_c) for t, sub, id_c in composicoes)}</div>
        {"".join(f"""<div class="oculto comp-conteudo" id="{id_c}">
          <div class="rotulo-secao so-impressao">{_html_esc(t)}</div>
          {conteudo}
        </div>""" for (t, _s, id_c), conteudo in zip(composicoes, (composicao_fase_html, composicao_eixo_html, composicao_executor_html)))}
      </div>
    </div>'''
    # slide-continua: a página tem conteúdo variável (botões de detalhamento),
    # então a altura precisa se ajustar em vez de ficar fixa e sobrepor o
    # rodapé quando os detalhamentos estão abertos — pedido do usuário em
    # 08/11/2026.
    slide1 = _html_cabecalho_rodape("PANORAMA DA CARTEIRA", panorama_html, classe_extra="slide-continua")
    # o dash reaproveita este mesmo conteúdo na seção "Detalhamento
    # Financeiro" (ver montar_panorama_dash) — pedido do usuário em 18/11/2026
    if panorama_saida is not None:
        panorama_saida["html"] = panorama_html

    css = '''
    * { box-sizing: border-box; }
    body { margin:0; padding:0; background:#e9ebef; font-family:'Roboto','Segoe UI',Arial,sans-serif; }
    /* Navegação em carrossel (1 slide por vez, com ‹/›, teclado e tela
       cheia) — mesmo recurso do projeto Relatório SSP, pedido do usuário em
       08/11/2026. Fora da tela (display:none), o slide some; o ativo fica
       centralizado e limitado ao viewport, preservando a proporção pelas
       mesmas regras de width/aspect-ratio já usadas na impressão. Na
       impressão (@media print mais abaixo) isso tudo é desfeito e todos os
       slides voltam a aparecer, um por folha, como já funcionava antes. */
    .slide { display:none; width:1480px; max-width:100%; aspect-ratio:20/11.25; margin:0 auto 40px; background:#fff;
      box-shadow:0 4px 24px rgba(0,0,0,.2); position:relative; overflow:hidden; border-radius:6px; }
    .slide.ativo { display:block; position:fixed; inset:0; margin:auto; max-width:100vw; max-height:100vh; }
    .slide-continua.ativo { max-height:100vh; overflow-y:auto; }
    /* O rodapé fica preso ao fundo da caixa do slide (position:absolute),
       mas no carrossel o slide-continua passa a rolar por dentro — o
       rodapé ficaria sempre por cima do conteúdo, em vez de abaixo dele.
       Some só na tela; a impressão continua mostrando normalmente — pedido
       do usuário em 08/11/2026. */
    .slide-continua.ativo .rodape { display:none; }
    /* "Sticky nav" (pedido do usuário em 07/12/2026): nas páginas que rolam
       por dentro (slide-continua: Panorama da Carteira, Ações em
       Monitoramento...), o cabeçalho fica PRESO no topo e ENCOLHE ao rolar —
       some o subtítulo e a "base atualizada", título/logo menores, sombra
       embaixo — e volta ao normal no início. A classe .topo-compacto é
       ligada no slide por window.topoCompacto (JS_TOPO_COMPACTO_SLIDES);
       overflow-anchor:none evita que o navegador "compense" o encolhimento
       mexendo na rolagem (o que faria o cabeçalho piscar). Impressão: nada
       muda (o slide volta a position:static e o cabeçalho, ao normal). */
    .slide-continua.ativo { overflow-anchor:none; }
    .slide-continua.ativo .cabecalho { position:sticky; top:0; z-index:20;
      transition:padding .25s ease, box-shadow .25s ease; }
    .slide-continua .cabecalho .titulo { transition:font-size .25s ease; }
    .slide-continua .cabecalho .logo-pac { transition:height .25s ease, width .25s ease; }
    .slide-continua .cabecalho .subtitulo, .slide-continua .cabecalho .base-atualizada {
      max-height:40px; overflow:hidden; transition:max-height .25s ease, opacity .18s ease, margin .25s ease; }
    .slide-continua .cabecalho .governo { transition:top .25s ease, font-size .25s ease, line-height .25s ease; }
    .slide-continua.ativo.topo-compacto .cabecalho { padding-top:8px; padding-bottom:8px;
      box-shadow:0 10px 20px -10px rgba(11,31,63,.55); }
    .slide-continua.ativo.topo-compacto .cabecalho .titulo { font-size:20px; }
    .slide-continua.ativo.topo-compacto .cabecalho .logo-pac { height:28px; width:66px; }
    .slide-continua.ativo.topo-compacto .cabecalho .subtitulo,
    .slide-continua.ativo.topo-compacto .cabecalho .base-atualizada { max-height:0; opacity:0; margin-top:0; }
    .slide-continua.ativo.topo-compacto .cabecalho .governo { top:8px; font-size:12px; line-height:1.4; }
    @media (prefers-reduced-motion: reduce) {
      .slide-continua .cabecalho, .slide-continua .cabecalho * { transition:none !important; } }
    @media print {
      .slide-continua.ativo .cabecalho { position:relative !important; box-shadow:none !important; }
      .slide-continua.ativo.topo-compacto .cabecalho { padding:14px 40px 8px !important; }
      .slide-continua.ativo.topo-compacto .cabecalho .titulo { font-size:30px !important; }
      .slide-continua.ativo.topo-compacto .cabecalho .logo-pac { height:44px !important; width:104px !important; }
      .slide-continua.ativo.topo-compacto .cabecalho .subtitulo { max-height:none !important; opacity:1 !important; margin-top:4px !important; }
      .slide-continua.ativo.topo-compacto .cabecalho .base-atualizada { max-height:none !important; opacity:1 !important; margin-top:3px !important; }
      .slide-continua.ativo.topo-compacto .cabecalho .governo { top:14px !important; font-size:17px !important; line-height:1.7 !important; }
    }
    /* Espaçamentos do cabeçalho reduzidos pra caber a linha "Base atualizada
       em" sem aumentar a altura total (o conteúdo dos slides não se mexe) —
       pedido do usuário em 09/11/2026. */
    .cabecalho { background:#0B1F3F; color:#fff; padding:14px 40px 8px; position:relative; }
    .cabecalho .titulo { font-size:30px; font-weight:700; }
    /* título + chips de filtro na mesma linha, centralizados na vertical;
       a reserva à direita (padding) é o espaço do bloco "GOVERNO DO
       ESTADO / CASA CIVIL" — em tela estreita os chips quebram pra linha de
       baixo em vez de passar por cima dele (pedido do usuário em 17/11/2026) */
    .cabecalho .titulo-linha { display:flex; flex-wrap:wrap; align-items:center; gap:4px 16px; padding-right:var(--reserva-governo, 300px); }
    /* (o recuo do "GOVERNO DO ESTADO / CASA CIVIL" pro botão "Gerar PDF"
       saiu em 23/11/2026: o botão virou ícone ao lado do dos filtros) */
    .cabecalho .subtitulo { font-size:14px; font-weight:700; color:#C9D6EA; margin-top:4px; }
    .cabecalho .base-atualizada { font-size:12px; line-height:1.3; color:#C9D6EA; margin-top:3px; }
    .cabecalho .governo { position:absolute; top:14px; right:40px; text-align:right; font-weight:700;
      font-size:17px; color:#4FA3E0; line-height:1.7; }
    /* Páginas do PAC (pedido do usuário em 19/11/2026): cabeçalho claro com
       o logo do PAC e uma faixa nas cores do logo embaixo — as páginas de
       Ações em Monitoramento continuam com o cabeçalho azul-marinho. */
    .slide-pac .cabecalho { background:#FFFFFF; color:#0B1F3F; border-bottom:1px solid #D8DCE3; }
    .slide-pac .cabecalho::after { content:""; position:absolute; left:0; right:0; bottom:-6px; height:6px;
      background:linear-gradient(90deg, #1F40FF 0 25%, #00C800 25% 50%, #FFD200 50% 75%, #FF1A1A 75% 100%); }
    .slide-pac .cabecalho .titulo { display:flex; align-items:center; gap:16px; color:#0B1F3F; }
    .slide-pac .cabecalho .subtitulo, .slide-pac .cabecalho .base-atualizada { color:#5B6576; }
    .slide-pac .cabecalho .governo { color:#0B5CAD; }
    .slide-pac .chip-gestao { background:#0B5CAD; color:#fff; border-color:#0B5CAD; }
    .slide-pac .chip-secretaria { color:#0B5CAD; border-color:#0B5CAD; }
    @media print { .slide-pac .cabecalho, .slide-pac .cabecalho::after {
      -webkit-print-color-adjust:exact; print-color-adjust:exact; } }
    .conteudo { padding: 28px 40px; }
    .rodape { position:absolute; bottom:14px; left:40px; right:40px; display:flex; justify-content:space-between;
      font-size:12px; color:#5B6576; }
    .rodape a { color:#5B6576; }
    .rotulo-secao { font-size:18px; font-weight:700; color:#5B6576; text-transform:uppercase; }
    .valor-principal { font-size:68px; font-weight:900; margin-top:6px; }
    .texto-secundario { font-size:17px; color:#5B6576; margin-top:6px; }
    .barra-empilhada { display:flex; height:45px; border-radius:4px; overflow:hidden; margin-top:14px; }
    .barra-empilhada-seg { padding:0 18px; color:#fff; display:flex; align-items:center; }
    .be-sub { font-size:16px; }
    .cartoes-grade { display:flex; gap:20px; margin-top:28px; }
    .cartao-status { flex:1; background:#fff; border:1px solid #D8DCE3; border-radius:10px; overflow:hidden; }
    .cs-barra { height:8px; }
    .cs-num { font-size:48px; font-weight:900; padding:14px 18px 0; }
    .cs-investimento { font-size:17px; font-weight:800; color:#0B1F3F; padding:2px 18px 0; }
    .cs-rotulo { font-size:15px; font-weight:700; color:#5B6576; padding:6px 18px 18px; }
    .bloco-barras { margin-top:10px; }
    .barra-linha { display:flex; align-items:center; gap:18px; margin-bottom:16px; }
    .barra-rotulo { font-weight:700; color:#0B1F3F; font-size:17px; flex-shrink:0; }
    .barra-trilho { flex:1; height:30px; background:#F2F4F7; border-radius:4px; overflow:hidden; display:flex; }
    .barra-fill { height:100%; }
    .barra-valor { width:220px; text-align:right; font-weight:700; color:#0B1F3F; font-size:17px; flex-shrink:0; }
    /* tabelas de status por fase e de eixo: rótulo | CONTRATADO | barra | A CONTRATAR | TOTAL,
       com cabeçalho único; 4 grupos x 4 linhas desde o Não discriminado */
    .bloco-fonte-fase.compacto { margin-bottom:22px; }
    .bloco-fonte-fase.compacto.denso { margin-bottom:12px; }
    .compacto > .barra-linha { margin-bottom:8px; }
    .compacto > .barra-linha .barra-trilho { height:24px; }
    .compacto .nivel-2 .barra-linha { margin-bottom:3px; }
    .compacto .nivel-2 .barra-trilho { height:15px; }
    .grafico-fase-linha { display:grid; grid-template-columns:400px 1fr 175px 175px 145px; column-gap:14px;
      align-items:center; color:#5B6576; font-size:14px; margin-bottom:2px; }
    .grafico-fase-linha .barra-trilho { flex:none; height:13px; }
    .grafico-fase-linha.nivel-1 { font-size:17px; margin-bottom:4px; }
    .grafico-fase-linha.nivel-1 .barra-trilho { height:20px; }
    .grafico-fase-linha > div:nth-child(3), .grafico-fase-linha > div:nth-child(4),
    .grafico-fase-linha > div:nth-child(5) { text-align:right; }
    .gf-rotulo { font-weight:700; color:#0B1F3F; font-size:14px; padding-left:28px; }
    .nivel-1 .gf-rotulo { font-size:19px; padding-left:0; }
    .gf-total { font-weight:700; color:#0B1F3F; }
    .grafico-origem .grafico-fase-linha { font-size:17px; margin-bottom:12px; }
    .grafico-origem .grafico-fase-linha .barra-trilho { height:30px; }
    .grafico-origem .nivel-1 { font-size:19px; }
    .grafico-origem .nivel-1 .barra-trilho { height:36px; }
    .grafico-origem .gf-rotulo { font-size:18px; }
    .grafico-origem .nivel-1 .gf-rotulo { font-size:22px; }
    .grafico-origem .gf-cabecalho { font-size:12px; margin:4px 0 12px; }
    .gf-cabecalho { font-size:12px; font-weight:700; border-bottom:1px solid #D8DCE3; padding-bottom:3px; margin:4px 0 4px; }
    /* Composição por Fase: colunas na ordem T.C. FIRMADO | gráfico | T.C. NÃO
       FIRMADO | TOTAL, igual às tabelas de status/eixo — pedido do usuário em
       09/11/2026. Só reordena pela grade (filhos: 1 rótulo, 2 barra, 3 total,
       4 firmado, 5 não firmado); a Composição por Origem segue como estava. */
    .gf-ordem-tc .grafico-fase-linha { grid-template-columns:400px 175px 1fr 175px 145px; }
    .gf-ordem-tc .grafico-fase-linha > div:nth-child(1) { order:1; }
    .gf-ordem-tc .grafico-fase-linha > div:nth-child(4) { order:2; text-align:right; }
    .gf-ordem-tc .grafico-fase-linha > div:nth-child(2) { order:3; }
    .gf-ordem-tc .grafico-fase-linha > div:nth-child(5) { order:4; text-align:left; }
    .gf-ordem-tc .grafico-fase-linha > div:nth-child(3) { order:5; text-align:right; }
    /* fonte maior nas tabelas de detalhamento — pedido do usuário em 13/11/2026 (era 15/14px) */
    .composicao-fase table.pac-tabela { font-size:18px; margin-top:14px; table-layout:fixed; }
    .composicao-fase table.pac-tabela th { padding:5px 14px; font-size:16px; }
    .composicao-fase table.pac-tabela td { padding:4px 14px; }
    .composicao-fase table.pac-tabela th:first-child { width:26%; }
    .visao-geral .rotulo-secao { margin:0 0 8px !important; font-size:16px; }
    .visao-geral .nota-rodape { margin:8px 0 14px; font-size:12px; }
    .visao-geral table.pac-tabela { font-size:15px; margin-top:0; }
    .visao-geral table.pac-tabela th { padding:7px 14px; font-size:14px; }
    .visao-geral table.pac-tabela td { padding:5px 14px; }
    .visao-geral .valor-principal { font-size:66px; margin-top:0; line-height:1.1; }
    .visao-geral .barra-empilhada { height:32px; margin-top:6px; }
    .vg-topo { display:flex; justify-content:space-between; }
    .vg-recursos { text-align:right; }
    /* Hierarquia entre os dois valores do topo: Investimento Total da
       Carteira é o valor principal; T.C. Não Firmado entra um pouco menor
       — pedido do usuário em 12/11/2026. */
    .vg-recursos .valor-principal { font-size:48px; }
    .vg-recurso-linha { font-size:22px; font-weight:700; color:#E68A00; line-height:1.3; text-align:right; }
    /* T.C. firmado (verde) ao lado do não firmado, na ordem da barra —
       pedido do usuário em 13/11/2026 */
    .vg-termos { display:flex; gap:56px; align-items:flex-start; }
    .vg-firmado .vg-recurso-linha { color:#2E7D32; }
    .visao-geral .barra-empilhada-seg { white-space:nowrap; overflow:hidden; }
    .visao-geral .barra-empilhada-seg { padding:0 16px; }
    .visao-geral .be-sub { font-size:14px; }
    .visao-geral .cartoes-grade { margin-top:28px; }
    .visao-geral .cs-barra { height:6px; }
    .visao-geral .cs-num { font-size:28px; padding:2px 16px 0; }
    .visao-geral .cs-rotulo { font-size:13px; padding:0 16px 5px; }
    .barra-col-valor { width:130px; flex-shrink:0; font-size:15px; color:#5B6576; }
    .col-contratado { text-align:right; }
    .col-a-contratar { font-weight:700; color:#0B1F3F; text-align:right; }
    .cabecalho-tabela { border-bottom:1px solid #D8DCE3; padding-bottom:4px; margin-bottom:10px; }
    .cabecalho-tabela .barra-col-valor { font-size:12px; font-weight:700; color:#5B6576; }
    .nivel-2 .barra-col-valor { font-size:14px; }
    .nivel-2 .barra-rotulo { font-size:14px; padding-left:28px; white-space:nowrap; }
    .duas-colunas { display:grid; grid-template-columns:1fr 1fr; gap:24px; }
    .tres-colunas { display:grid; grid-template-columns:1fr 1fr 1fr; gap:24px; }
    .tres-colunas .cd-rotulo { min-height:2.6em; }  /* valores alinhados mesmo se um rótulo quebra */
    .duas-colunas-desiguais { display:grid; grid-template-columns:1fr 1fr; gap:24px; }
    .cartao-destaque { background:#F2F4F7; border-radius:10px; padding:20px 24px; }
    .cd-rotulo { font-size:15px; font-weight:700; color:#5B6576; }
    .cd-valor { font-size:38px; font-weight:900; margin-top:8px; }
    .cd-rodape { font-size:15px; color:#5B6576; margin-top:8px; }
    .nota-rodape { font-size:13px; color:#5B6576; margin-top:18px; }
    .caixa-pendencia { background:#FDECEC; border:1px solid #C62828; border-radius:10px; padding:14px 20px;
      color:#C62828; font-weight:700; font-size:15px; margin-top:18px; }
    table.pac-tabela { width:100%; border-collapse:collapse; font-size:17px; margin-top:6px; }
    table.pac-tabela th { background:#0B1F3F; color:#fff; text-align:right; padding:12px 16px; font-size:16px; }
    table.pac-tabela th:first-child, table.pac-tabela td:first-child { text-align:left; }
    table.pac-tabela td { padding:10px 16px; text-align:right; border-bottom:1px solid #D8DCE3; }
    table.pac-tabela tr:nth-child(even) td { background:#F2F4F7; }
    table.pac-tabela tr.linha-bold td { font-weight:700; border-top:2px solid #0B1F3F; }
    .cartoes-pendencia { display:flex; gap:20px; margin-top:10px; }
    .cartao-pendencia { flex:1; background:#FDECEC; border:1px solid #C62828; border-radius:10px; padding:20px; }
    .cp-num { font-size:48px; font-weight:900; color:#C62828; }
    .cp-acoes { font-size:15px; color:#5B6576; }
    .cp-valor { font-size:22px; font-weight:900; color:#C62828; margin-top:10px; }
    .cp-rotulo { font-size:15px; font-weight:700; color:#0B1F3F; margin-top:16px; }
    .cp-desc { font-size:13px; color:#5B6576; margin-top:8px; }
    .lista-sintese { display:flex; flex-direction:column; gap:16px; margin-top:8px; }
    .linha-sintese { display:flex; align-items:center; gap:28px; background:#F2F4F7; border-radius:10px;
      padding:18px 24px; }
    .ls-valor { font-size:34px; font-weight:900; color:#2E7D32; width:260px; flex-shrink:0; }
    .ls-texto { font-size:18px; color:#0B1F3F; }

    /* Cláusulas suspensivas: cards por ação agrupados por eixo — pedido do
       usuário em 10/11/2026. */
    .cl-kpis { margin-top:0; }
    .cl-kpis .cs-num { font-size:40px; padding:10px 18px 0; }
    .cl-kpis .cs-rotulo { font-size:14px; padding:6px 18px 14px; }
    .cl-kpi-sub { font-size:13px; font-weight:400; margin-top:3px; }
    .cl-legenda { display:flex; gap:22px; font-size:13px; color:#5B6576; margin:18px 0 6px; }
    .cl-legenda i { display:inline-block; width:12px; height:12px; border-radius:3px; margin-right:6px;
      vertical-align:-1px; }
    .cl-eixo { margin-top:26px; }
    .cl-eixo-cabecalho { display:flex; justify-content:space-between; align-items:baseline;
      border-bottom:2px solid #0B1F3F; padding-bottom:6px; margin-bottom:14px; }
    .cl-eixo-titulo { display:flex; align-items:center; gap:12px; flex-wrap:wrap; }
    .cl-eixo-nome { font-size:20px; font-weight:700; color:#0B1F3F; text-transform:uppercase; }
    .cl-eixo-prazo { font-size:13px; font-weight:700; }
    .cl-grade.oculto, .cl-eixo.oculto { display:none; }
    /* executores em cards — pedido do usuário em 19/11/2026 */
    .cl-exec-grade { display:grid; grid-template-columns:repeat(auto-fill, minmax(260px, 1fr)); gap:14px; margin-top:20px; }
    .cl-exec { background:#fff; border:1px solid #D8DCE3; border-top:5px solid; border-radius:10px; padding:14px 16px;
      cursor:pointer; user-select:none; display:flex; flex-direction:column; gap:9px;
      transition:box-shadow .15s, border-color .15s; }
    .cl-exec:hover { box-shadow:0 4px 14px rgba(11,31,63,.15); }
    .cl-exec:focus-visible { box-shadow:0 4px 14px rgba(11,31,63,.15); outline:2px solid #0B5CAD; outline-offset:2px; }
    .cl-exec.ativo { box-shadow:0 0 0 2px #0B1F3F; }
    .cl-exec.cl-filtrado { display:none !important; }
    .cl-exec-topo { display:flex; justify-content:space-between; align-items:center; gap:8px; }
    .cl-exec-nome { font-size:18px; font-weight:800; color:#0B1F3F; text-transform:uppercase; }
    .cl-exec-btn { width:24px; height:24px; border-radius:50%; background:#F2F4F7; color:#0B1F3F; flex-shrink:0;
      display:inline-flex; align-items:center; justify-content:center; font-size:15px; font-weight:700; }
    .cl-exec-numeros { display:flex; align-items:baseline; gap:6px; }
    .cl-exec-qtd { font-size:34px; font-weight:900; line-height:1; color:#0B1F3F; }
    .cl-exec-qtd-rot { font-size:14px; color:#5B6576; }
    .cl-exec-valor { margin-left:auto; font-size:17px; font-weight:800; color:#0B1F3F; white-space:nowrap; }
    .cl-exec-barra { display:flex; gap:2px; height:7px; border-radius:4px; overflow:hidden; background:#F2F4F7; }
    .cl-exec-barra i { display:block; height:100%; }
    .cl-exec .cl-resumo-prazos { gap:4px 12px; }
    .cl-vig { display:flex; justify-content:space-between; align-items:center; gap:10px; margin-top:12px;
      border:1px solid; border-left-width:4px; border-radius:8px; padding:8px 12px; }
    .cl-vig-rotulo { font-size:11px; font-weight:700; color:#5B6576; text-transform:uppercase; }
    .cl-vig-data { font-size:26px; font-weight:900; line-height:1.1; }
    .cl-vig-selo { color:#fff; font-size:13px; font-weight:700; border-radius:14px; padding:5px 12px; white-space:nowrap; }
    .cl-eixo-resumo { font-size:15px; font-weight:700; color:#5B6576; }
    .cl-grade { display:grid; grid-template-columns:repeat(3, 1fr); gap:16px; }
    .cl-card { display:flex; background:#fff; border:1px solid #D8DCE3; border-radius:10px; overflow:hidden; }
    .cl-faixa { width:6px; flex-shrink:0; }
    .cl-corpo { padding:14px 16px; flex:1; min-width:0; }
    .cl-topo { display:flex; justify-content:space-between; gap:12px; align-items:flex-start; }
    .cl-objeto { font-size:16px; font-weight:700; color:#0B1F3F; }
    .cl-municipio { font-size:14px; color:#5B6576; margin-top:2px; }
    .cl-valor { font-size:18px; font-weight:900; color:#0B1F3F; white-space:nowrap; }
    .cl-chips { display:flex; flex-wrap:wrap; gap:6px; margin-top:10px; }
    .cl-chip { font-size:11px; font-weight:700; color:#5B6576; background:#F2F4F7; border-radius:10px;
      padding:3px 9px; text-transform:uppercase; }
    .cl-vigencia { font-size:13px; font-weight:700; margin-top:10px; }
    .cl-motivo-rotulo { font-size:11px; font-weight:700; color:#5B6576; text-transform:uppercase; margin-top:10px; }
    .cl-motivo { font-size:13px; color:#0B1F3F; margin-top:3px; line-height:1.35; white-space:pre-line;
      display:-webkit-box; -webkit-line-clamp:4; -webkit-box-orient:vertical; overflow:hidden; }
    .cl-sem-motivo { color:#6E7683; font-style:italic; margin-top:10px; }
    .cl-resumo-prazos { display:flex; flex-wrap:wrap; gap:12px; }
    .cl-card { cursor:pointer; transition:box-shadow .15s, border-color .15s; }
    .cl-card:hover { border-color:#0B1F3F; box-shadow:0 4px 14px rgba(11,31,63,.15); }
    .cl-card:focus-visible { border-color:#0B5CAD; box-shadow:0 4px 14px rgba(11,31,63,.15); outline:2px solid #0B5CAD; outline-offset:2px; }
    .cl-card.cl-filtrado, .cl-eixo.cl-filtrado { display:none !important; }
    /* filtro de fase (seleção múltipla; nenhuma marcada = todas) */
    .cl-filtro { display:flex; flex-wrap:wrap; align-items:center; gap:8px; margin:14px 0 4px; }
    .cl-filtro-rotulo { font-size:13px; font-weight:700; color:#0B1F3F; margin-right:4px; }
    .cl-filtro-btn, .cl-filtro-limpar { font-family:inherit; font-size:12px; font-weight:700; cursor:pointer;
      border:1px solid #C9CFD8; background:#fff; color:#5B6576; border-radius:14px; padding:5px 12px;
      text-transform:uppercase; }
    .cl-filtro-btn.ativo { background:#0B1F3F; border-color:#0B1F3F; color:#fff; }
    .cl-filtro-limpar { border-style:dashed; }
    /* janela com a ficha completa da ação */
    .cl-ficha-fundo { display:none; position:fixed; inset:0; z-index:1100; background:rgba(11,31,63,.55);
      align-items:center; justify-content:center; padding:24px; }
    .cl-ficha-fundo.aberta { display:flex; }
    .cl-ficha-janela { background:#fff; border-radius:12px; width:min(1100px, 100%); max-height:100%;
      display:flex; flex-direction:column; box-shadow:0 20px 60px rgba(0,0,0,.35); overflow:hidden; }
    /* texto da ficha selecionável — pedido do usuário em 16/11/2026 */
    .cl-ficha-janela, .cl-ficha-janela * { -webkit-user-select:text !important; user-select:text !important; }
    .cl-ficha-janela button { -webkit-user-select:none !important; user-select:none !important; }
    .cl-ficha-topo { display:flex; justify-content:space-between; align-items:flex-start; gap:16px;
      padding:18px 22px; border-bottom:3px solid #E0AB45; background:#F7F8FA; }
    .cl-ficha-titulo { font-size:22px; font-weight:900; color:#0B1F3F; }
    .cl-ficha-sub { font-size:14px; color:#5B6576; margin-top:3px; }
    .cl-ficha-fechar { font-size:28px; line-height:1; border:none; background:none; cursor:pointer; color:#5B6576; }
    .cl-ficha-corpo { padding:8px 22px 22px; overflow-y:auto; }
    .cl-ficha-secao { margin-top:16px; }
    .cl-ficha-secao-titulo { font-size:13px; font-weight:800; color:#1565A3; letter-spacing:.04em;
      border-bottom:1px solid #E3E7ED; padding-bottom:4px; margin-bottom:8px; }
    .cl-ficha-campos { display:grid; grid-template-columns:repeat(3, 1fr); gap:10px 18px; }
    .cl-ficha-campos.largo { grid-template-columns:1fr; }
    .cl-ficha-rotulo { font-size:11px; font-weight:700; color:#7A8494; text-transform:uppercase; }
    .cl-ficha-valor { font-size:14px; color:#1A1A1A; white-space:pre-line; overflow-wrap:anywhere; }
    .cl-ficha-valor.vazio { color:#A0A7B2; }
    @media print { .cl-filtro, .cl-ficha-fundo { display:none !important; } }

    /* Composição por Fase: página contínua (altura livre, sem recortar
       conteúdo) e detalhamento por objeto escondido atrás de um botão. */
    .slide-continua { aspect-ratio:unset; height:auto; overflow:visible; }
    .slide-continua .conteudo { padding-bottom:40px; }
    .oculto { display:none; }
    .btn-detalhamento { margin-top:20px; padding:10px 20px; font-size:14px; font-weight:700; color:#0B1F3F;
      background:#F2F4F7; border:1px solid #D8DCE3; border-radius:8px; cursor:pointer; font-family:inherit; }
    .btn-detalhamento:hover { background:#E6E9EE; }
    .detalhamento-fase { margin-top:18px; }
    .separador-fase { border:none; border-top:1px solid #D8DCE3; margin:28px 0 24px; }
    /* Composição por Fase em cards lado a lado; clique no card abre o
       detalhamento por objeto da fase em largura total, logo abaixo —
       pedido do usuário em 17/11/2026 (ver _html_card_fase e faseCardAlternar). */
    .fase-cards { display:grid; grid-template-columns:repeat(var(--n-fases, 3), minmax(0, 1fr)); gap:18px; }
    @media screen and (max-width:900px) { .fase-cards { grid-template-columns:1fr; } }
    .fase-card { background:#fff; border:1px solid #D8DCE3; border-top:4px solid #0B5CAD; border-radius:10px;
      padding:16px 18px; display:flex; flex-direction:column; gap:10px; transition:box-shadow .15s, border-color .15s; }
    .fase-card.clicavel { cursor:pointer; }
    .fase-card.clicavel:hover, .fase-card.clicavel:focus-visible { border-color:#0B1F3F; box-shadow:0 4px 14px rgba(11,31,63,.15);
      outline:none; }
    .fase-card.aberto { border-color:#0B1F3F; border-top-color:#0B1F3F; box-shadow:0 4px 14px rgba(11,31,63,.18); }
    .fc-topo { display:flex; justify-content:space-between; align-items:baseline; gap:10px; }
    .fc-nome { font-size:19px; font-weight:700; color:#0B1F3F; }
    .fc-seta { font-size:16px; color:#5B6576; }
    .fase-card.aberto .fc-seta { color:#0B1F3F; }
    .fc-total { font-size:32px; font-weight:900; color:#0B1F3F; line-height:1.1; margin-top:-4px; }
    .fc-fontes { display:flex; flex-direction:column; gap:10px; border-top:1px solid #F0F2F6; padding-top:10px; }
    .fc-fonte-cab { display:flex; justify-content:space-between; gap:8px; font-size:14px; }
    .fc-fonte-nome { font-weight:400; color:#0B1F3F; }
    .fc-fonte-total { font-weight:400; color:#0B1F3F; white-space:nowrap; font-size:16px; }
    .fc-fonte .barra-trilho { flex:none; height:13px; margin:4px 0 3px; }
    .fc-fonte-valores { display:flex; justify-content:space-between; gap:8px; font-size:15px; font-weight:400; }
    .fc-legenda { display:flex; gap:14px; flex-wrap:wrap; font-size:12px; color:#5B6576; margin-top:auto;
      border-top:1px solid #F0F2F6; padding-top:8px; }
    .fc-legenda i { display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:5px; vertical-align:-1px; }
    .fase-detalhe { margin-top:18px; border:1px solid #D8DCE3; border-top:4px solid #0B1F3F; border-radius:10px;
      padding:14px 18px 18px; }
    .fase-detalhe-titulo { font-size:16px; font-weight:700; color:#0B1F3F; }
    @media print { .fase-card { break-inside:avoid; } .fc-seta { display:none; } }
    /* As três composições do Panorama em cards (pedido do usuário em
       17/11/2026): o card só abre/fecha a composição; no PDF saem todas,
       cada uma com o seu título, e a linha de cards some. */
    .comp-card { gap:6px; justify-content:center; }
    .comp-card .fc-nome { font-size:17px; letter-spacing:.3px; }
    .cc-sub { font-size:14px; color:#5B6576; }
    .comp-conteudo { margin-top:26px; }
    .so-impressao { display:none; }
    @media print { .comp-cards { display:none; } .so-impressao { display:block; margin:28px 0 14px; } }

    /* Panorama + Visão Geral: botões de detalhamento (em ícone) do valor de
       T.C. não firmado por fonte e da tabela de investimento por fase —
       pedido do usuário em 08/11/2026. */
    .detalhamento-fontes { margin-top:10px; }
    .vg-recursos .linha-icone-detalhamento, .vg-recursos .detalhamento-fontes { text-align:right; }
    .linha-icone-detalhamento { display:flex; align-items:center; gap:10px; margin-top:10px; }
    .vg-recursos .linha-icone-detalhamento { justify-content:flex-end; }
    .label-detalhamento { font-size:13px; font-weight:700; color:#5B6576; text-transform:uppercase; }
    .btn-icone-detalhamento { width:28px; height:28px; border-radius:50%; border:1px solid #D8DCE3;
      background:#F2F4F7; color:#0B1F3F; font-size:17px; font-weight:700; line-height:1; cursor:pointer;
      display:inline-flex; align-items:center; justify-content:center; padding:0; font-family:inherit; flex-shrink:0; }
    .btn-icone-detalhamento:hover { background:#E6E9EE; }

    /* Botão flutuante "Gerar PDF" — expande todos os detalhamentos ocultos
       antes de chamar a impressão do navegador — pedido do usuário em
       08/11/2026. */
    /* 23/11/2026 (pedido do usuário): virou ícone redondo, ao lado do botão
       dos filtros (mesmo tamanho/altura do .btn-filtros) */
    .btn-gerar-pdf { position:fixed; left:68px; top:var(--topo-filtros,16px); z-index:1001; width:44px; height:44px;
      border-radius:50%; border:none; background:rgba(11,31,63,.85); color:#C9D6EA; cursor:pointer;
      display:flex; align-items:center; justify-content:center; padding:0; box-shadow:0 4px 16px rgba(0,0,0,.3);
      transition:background .2s, color .2s; }
    .btn-gerar-pdf svg { width:20px; height:20px; }
    .btn-gerar-pdf:hover { background:#0B5CAD; color:#fff; }
    body.tela-cheia .btn-gerar-pdf { display:none; }

    /* Contador de página + dica de tela cheia — só aparecem perto da borda
       inferior da tela (mesmo gatilho do rodapé de filtros, ver
       body.mostra-rodape) tanto na exibição normal quanto em tela cheia;
       os botões ‹/› saíram daqui e viraram setas nas laterais (.nav-seta,
       abaixo) — pedido do usuário em 15/11/2026, reaproveitando a mesma
       caixinha do recurso original do Relatório SSP (08/11/2026).
       Em telas sem mouse (toque), o gatilho é bater na tela em qualquer
       lugar (ver "toque" no JS), não a proximidade da borda. */
    #nav-carrossel { position:fixed; left:14px; bottom:14px; z-index:1000; color:#C9D6EA; font-size:12px;
      display:flex; gap:10px; align-items:center; user-select:none; background:rgba(11,31,63,.85);
      padding:6px 10px; border-radius:8px; opacity:0; pointer-events:none; transition:opacity .25s; }
    body.mostra-rodape #nav-carrossel { opacity:1; pointer-events:auto; }

    /* Setas de navegação minimalistas nas laterais da tela, só visíveis
       perto da borda esquerda/direita (ou ao tocar, em tela sensível ao
       toque) — pedido do usuário em 15/11/2026, no lugar dos botões ‹/›
       que ficavam dentro de #nav-carrossel. Mais discretas desde 19/12/2026
       (pedido do usuário): só um círculo claro pequeno junto da borda, sem o
       bloco escuro que cobria os cards; a área de toque continua grande. */
    .nav-seta { position:fixed; top:50%; transform:translateY(-50%); z-index:1000; width:44px; height:76px;
      display:flex; align-items:center; justify-content:center; background:none; color:rgba(11,31,63,.6);
      border:none; padding:0; font-size:20px; line-height:1; cursor:pointer; opacity:0; pointer-events:none;
      transition:opacity .25s, color .2s; font-family:inherit; }
    .nav-seta::before { content:""; position:absolute; z-index:-1; top:50%; width:26px; height:26px; margin-top:-13px;
      border-radius:50%; background:rgba(255,255,255,.75); box-shadow:0 0 0 1px rgba(11,31,63,.12); }
    .nav-seta:hover, .nav-seta:focus-visible { color:#0B1F3F; }
    .nav-seta-esq { left:0; justify-content:flex-start; padding-left:3px; }
    .nav-seta-dir { right:0; justify-content:flex-end; padding-right:3px; }
    .nav-seta-esq::before { left:3px; }
    .nav-seta-dir::before { right:3px; }
    .nav-seta span { width:26px; text-align:center; margin-top:-3px; }
    body.mostra-esq .nav-seta-esq, body.mostra-dir .nav-seta-dir { opacity:1; pointer-events:auto; }
    /* Tela sensível ao toque: alvo maior (recomendação de acessibilidade é
       44px mínimo — aqui já ficam ~56px) e opacidade nunca cai a 0 sozinha
       (não existe "aproximar o mouse" no toque); aparecem com um toque em
       qualquer lugar (ver revelarToque() no JS) e setas maiores facilitam
       o toque com o dedo — pedido do usuário em 15/11/2026. */
    @media (hover:none) {
      .nav-seta { width:56px; }
      #seletor-gestao button, #seletor-secretaria button, #seletor-fase button { padding-top:11px; padding-bottom:11px; }
    }

    /* Botão flutuante que liga/desliga o painel de filtros (Gestão/
       Secretaria no PAC; Eixo/Secretaria no Monitoramento) — pedido do
       usuário em 17/11/2026, no lugar de "mostra perto da borda inferior":
       fica sempre visível (acompanha a rolagem por ser position:fixed) e
       só abre com um clique (ver body.filtros-abertos). Posição (top) logo
       abaixo da faixa do cabeçalho do slide ativo, calculada em JS (ver
       posicionarBotaoFiltros, chamada também a cada troca de slide) porque
       a altura do cabeçalho varia — pedido do usuário em 18/11/2026. */
    .btn-filtros { position:fixed; left:14px; top:var(--topo-filtros,16px); z-index:1001; width:44px; height:44px;
      border-radius:50%; border:none; background:rgba(11,31,63,.85); color:#C9D6EA; cursor:pointer;
      display:flex; align-items:center; justify-content:center; padding:0; box-shadow:0 4px 16px rgba(0,0,0,.3);
      transition:background .2s, color .2s; }
    .btn-filtros svg { width:20px; height:20px; }
    .btn-filtros:hover { background:rgba(11,31,63,1); color:#fff; }
    .btn-filtros.ativo { background:#4FA3E0; color:#0B1F3F; }

    /* Página do Canva (imagem exportada) — pedido do usuário em 08/11/2026.
       Sem cabeçalho/rodapé do dash; a imagem já vem na mesma proporção
       16:9 do slide, então só precisa preencher a caixa. O display:flex só
       entra junto com .ativo (mesma especificidade de ".slide.ativo", e
       vem depois dela no CSS) — sem isso, "display:flex" sozinho tinha a
       mesma especificidade do "display:none" padrão do carrossel e vencia
       por ordem, deixando TODAS as páginas do Canva visíveis ao mesmo
       tempo, sobrepostas — bug corrigido em 08/11/2026. */
    .slide-canva.ativo { display:flex; padding:0; }
    .img-canva { width:100%; height:100%; object-fit:contain; background:#fff; }

    /* Execução do Objeto — Possibilidades de Entrega: cards por obra,
       agrupados por semestre de conclusão prevista — pedido do usuário em
       11/11/2026. */
    .entrega-semestre { margin-top:26px; }
    .entrega-semestre:first-of-type { margin-top:14px; }
    .entrega-semestre-cabecalho { display:flex; align-items:center; gap:10px; border-bottom:2px solid #0B1F3F;
      padding-bottom:6px; }
    .entrega-semestre-titulo { font-size:18px; font-weight:400; color:#0B1F3F; text-transform:uppercase; }
    /* Quantidade de entregas, avanço físico médio e investimento do
       semestre em destaque — pedido do usuário em 11-12/11/2026. */
    .entrega-semestre-stats { display:flex; align-items:flex-start; gap:40px; margin:14px 0 18px; }
    .entrega-semestre-stat-valor { font-size:34px; font-weight:900; color:#0B1F3F; line-height:1.1; }
    .entrega-semestre-stat-investimento { color:#0B5CAD; }
    .entrega-semestre-stat-rotulo { font-size:12px; font-weight:700; color:#5B6576; text-transform:uppercase;
      margin-top:3px; }
    .entrega-semestre-stat-gauge { display:flex; flex-direction:column; align-items:flex-start; }
    .entrega-sem-gauge-pequeno { width:64px; height:64px; font-size:9px; }
    /* Linha do tempo com a quantidade de entregas por mês, ao lado do total
       de entregas do semestre — pedido do usuário em 12/11/2026. */
    .entrega-semestre-stat-qtd { display:flex; align-items:flex-end; gap:18px; }
    .entrega-tl { display:flex; align-items:flex-end; gap:6px; }
    .entrega-tl-coluna { display:flex; flex-direction:column; align-items:center; justify-content:flex-end;
      width:20px; height:58px; }
    .entrega-tl-qtd { font-size:10px; font-weight:800; color:#0B1F3F; line-height:1; margin-bottom:2px;
      min-height:11px; }
    .entrega-tl-barra { width:10px; min-height:3px; border-radius:3px 3px 0 0; background:#0B5CAD; }
    .entrega-tl-mes { font-size:8.5px; font-weight:700; color:#8C8C8C; text-transform:uppercase; margin-top:4px; }
    /* Panorama geral da seção Execução do Objeto (valores macro + mapa dos
       municípios beneficiados por semestre) — pedido do usuário em
       12/11/2026. */
    .entrega-panorama { margin-bottom:10px; padding-bottom:22px; border-bottom:2px solid #0B1F3F; }
    /* Dados macro à esquerda, mapa à direita — pedido do usuário em
       12/11/2026. */
    .entrega-panorama-corpo { display:flex; align-items:flex-start; justify-content:space-between; gap:36px; }
    .entrega-panorama-stats { display:flex; flex-direction:column; gap:20px; flex-shrink:0; }
    /* sem o mapa (PAC_HTML_MOSTRAR_MAPA_ENTREGAS=False), as estatísticas
       ocupam toda a largura, lado a lado, em vez de ficarem empilhadas e
       deixarem o espaço do mapa em branco — pedido do usuário em
       15/11/2026. */
    .entrega-panorama-corpo.sem-mapa .entrega-panorama-stats { flex-direction:row; flex-wrap:wrap;
      justify-content:space-between; width:100%; gap:24px; }
    .entrega-panorama-stat-valor { font-size:32px; font-weight:900; color:#0B1F3F; line-height:1.1; }
    .entrega-panorama-stat-investimento { color:#0B5CAD; }
    .entrega-panorama-stat-rotulo { font-size:12px; font-weight:700; color:#5B6576; text-transform:uppercase;
      margin-top:3px; }
    .entrega-mapa-bloco { flex-shrink:0; }
    .entrega-mapa-titulo { font-size:13px; font-weight:800; color:#0B1F3F; text-transform:uppercase;
      margin-bottom:10px; }
    .entrega-mapa-conteudo { display:flex; align-items:center; gap:24px; }
    .entrega-mapa-svg { width:360px; height:auto; flex-shrink:0; }
    .entrega-mapa-poligono { stroke:#fff; stroke-width:0.6; }
    .entrega-mapa-poligono-com-dado:hover { stroke:#0B1F3F; stroke-width:1.4; }
    .entrega-mapa-legenda { display:flex; flex-direction:column; gap:7px; min-width:190px; padding-top:4px; }
    .entrega-mapa-legenda-item { display:flex; align-items:center; gap:8px; font-size:12.5px; font-weight:600;
      color:#0B1F3F; }
    .entrega-mapa-legenda-swatch { width:12px; height:12px; border-radius:3px; flex-shrink:0; }
    .entrega-mapa-legenda-sem-dado { color:#8C8C8C; }
    .grade-entrega { display:grid; grid-template-columns:repeat(auto-fill,minmax(270px,1fr)); gap:16px; margin-top:18px; }
    /* ".oculto" sozinho tem a mesma especificidade de ".grade-entrega" e
       perde por ordem no CSS (mesmo bug já corrigido em ".slide-canva") —
       aqui o ".oculto" precisa de uma regra própria, mais específica, pra
       realmente esconder — pedido do usuário em 12/11/2026. */
    .grade-entrega.oculto { display:none; }
    .entrega-card { background:#fff; border:1px solid #D8DCE3; border-top:4px solid #0B5CAD;
      border-radius:10px; padding:16px 18px; cursor:pointer; transition:box-shadow .15s, border-color .15s;
      display:flex; flex-direction:column; height:100%; }
    .entrega-card:hover, .entrega-card:focus { border-color:#0B1F3F; box-shadow:0 4px 14px rgba(11,31,63,.15);
      outline:none; }
    .entrega-topo { display:flex; justify-content:space-between; align-items:flex-start; gap:10px; }
    .entrega-identificacao { min-width:0; }
    .entrega-objeto { font-size:15px; font-weight:700; color:#0B1F3F; line-height:1.25; }
    .entrega-municipio-linha { display:flex; align-items:center; gap:6px; margin-top:2px; }
    .entrega-municipio { font-size:13px; color:#5B6576; }
    .entrega-icone-local { display:inline-flex; color:#0B5CAD; flex-shrink:0; }
    .entrega-icone-local:hover { color:#0B1F3F; }
    .entrega-executor { font-size:12px; color:#8C8C8C; margin-top:3px; }
    .entrega-descricao { font-size:13px; color:#0B1F3F; line-height:1.35; margin-top:12px;
      display:-webkit-box; -webkit-line-clamp:3; -webkit-box-orient:vertical; overflow:hidden; }
    .entrega-gauge { flex-shrink:0; }
    .entrega-sem-gauge { width:76px; height:76px; display:flex; align-items:center; justify-content:center;
      text-align:center; font-size:10.5px; font-weight:700; color:#8C8C8C; line-height:1.3; }
    .entrega-rodape { display:flex; justify-content:space-between; gap:10px; margin-top:auto;
      border-top:1px solid #F0F2F6; padding-top:10px; }
    .entrega-destaque-rotulo { font-size:10.5px; font-weight:700; color:#5B6576; text-transform:uppercase; }
    .entrega-destaque-valor { font-size:14.5px; font-weight:700; color:#0B1F3F; margin-top:2px; }
    /* Investimento em destaque um pouco maior que a conclusão prevista —
       pedido do usuário em 11/11/2026. */
    .entrega-destaque-investimento { font-size:18px; font-weight:900; color:#0B5CAD; }
    .cartao-status-link { cursor:pointer; transition:box-shadow .15s, transform .15s; }
    .cartao-status-link:hover { box-shadow:0 4px 14px rgba(0,0,0,.18); transform:translateY(-2px); }

    /* Impressão ("Gerar PDF"): página 16:9 do tamanho exato do slide, sem
       margem, pra exibição em tela (projetor/TV) — pedido do usuário em
       09/11/2026; antes era A4 paisagem com 10mm de margem e zoom 0,705.
       1480 x 832,5px é 16:9 exato; a altura vai arredondada pra 833px pra
       sobra de arredondamento nunca jogar 1px numa página em branco. Sem
       margem, o navegador também deixa de imprimir data, título e caminho
       do arquivo no topo/rodapé de cada página. */
    @page { size: 1480px 833px; margin: 0; }
    @media print {
      body { padding:0; background:#fff; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
      /* Desfaz o carrossel na impressão: o slide ativo usa position:fixed e
         limites de viewport só pra tela — aqui tudo volta ao fluxo normal,
         um slide por folha, como já funcionava antes do carrossel existir
         — pedido do usuário em 08/11/2026. */
      .slide, .slide.ativo { display:block !important; position:static !important; inset:auto !important;
        width:1480px; max-width:none !important; max-height:none !important; zoom:1; margin:0;
        box-shadow:none; border-radius:0;
        break-after:page; page-break-after:always; break-inside:avoid; page-break-inside:avoid; }
      .slide:last-of-type { break-after:auto; page-break-after:auto; }
      .slide-continua.ativo { overflow:visible !important; }
      #nav-carrossel, .nav-seta, .btn-filtros { display:none !important; }
      /* Slides de altura variável (Panorama e Composição por Fase) podem
         ficar maiores que uma folha quando os detalhamentos são expandidos
         pelo botão "Gerar PDF" — sem isso, break-inside:avoid força o
         navegador a inserir uma página em branco antes deles. Em vez disso,
         evita-se cortar apenas as peças menores (cartões, linhas de gráfico,
         linhas de tabela) — pedido do usuário em 08/11/2026. */
      .slide-continua { break-inside:auto; page-break-inside:auto; }
      .cl-card, .cl-eixo-cabecalho { break-inside:avoid; page-break-inside:avoid; }
      .cl-eixo-cabecalho { break-after:avoid; page-break-after:avoid; }
      /* Mesmo problema do .cl-card (corrigido em 08/11/2026) acontecia com
         os cards de entrega: sem "break-inside:avoid" o navegador cortava o
         card no meio ao gerar o PDF, deixando o rodapé (conclusão prevista +
         investimento) órfão no topo da página seguinte, sem o resto do card
         — bug relatado pelo usuário em 12/11/2026. O cabeçalho do semestre
         também não pode ficar sozinho no fim de uma página, separado dos
         cards dele. */
      .entrega-card, .entrega-semestre-cabecalho, .entrega-semestre-stats, .entrega-panorama {
        break-inside:avoid; page-break-inside:avoid; }
      .entrega-semestre-cabecalho, .entrega-semestre-stats { break-after:avoid; page-break-after:avoid; }
      .cl-motivo, .entrega-descricao { -webkit-line-clamp:unset; display:block; }
      .cartao-status, .cartao-destaque, .cartao-pendencia, .grafico-fase-linha,
      .bloco-fonte-fase, .barra-linha, .pac-tabela tr {
        break-inside:avoid; page-break-inside:avoid;
      }
      /* Gráfico completo de uma fase (TOTAL + linhas por fonte) e cada
         tabela de detalhamento por objeto não podem ser separados entre
         páginas — pedido do usuário em 08/11/2026. A fase inteira (gráfico +
         detalhamento) também evita quebrar, pra ela nunca ficar sozinha no
         rodapé de uma folha com o resto empurrado pra próxima — se não
         couber de jeito nenhum numa página, as regras acima garantem que ao
         menos a quebra cai numa borda limpa (entre gráfico e tabela, ou
         entre tabelas), nunca no meio de uma — pedido do usuário em
         08/11/2026. */
      .grafico-fase-bloco, .pac-tabela, .composicao-fase { break-inside:avoid; page-break-inside:avoid; }
      .rotulo-secao { break-after:avoid; page-break-after:avoid; }
      .btn-gerar-pdf { display:none !important; }
    }
    '''
    # Ficha no desenho dos cards (pac.JS_FICHA_VISUAL) — pedido de 22/11/2026
    if hasattr(pac, "css_ficha_visual_clara"):
        css += pac.css_ficha_visual_clara(".cl-ficha-janela")

    # só os slides escolhidos, numerados na ordem
    # (Organograma e Fluxo de Trabalho: só no PPTX — SLIDES_INSTITUCIONAIS_SO_PPTX)
    por_chave = {"CAPA": [_html_capa(m["total_slides"])],
                 "PRAZOS": _slide_prazos(),
                 # Visão Geral do dash (só HTML) — pedido do usuário em 18/11/2026;
                 # calculada só se a página foi escolhida (roda por gestão/secretaria)
                 "VISAO_DASH": ([_html_cabecalho_rodape("VISÃO GERAL", _html_visao_geral_dash(df, filtro_gestao),
                                                        classe_extra="slide-continua")]
                                if "VISAO_DASH" in escolhidas else []),
                 "PANORAMA": [slide1], "VISAO_GERAL": [], "COMP_ORIGEM": [slide2], "COMP_FASE": [],
                 "STATUS_FASE": [slide2b],
                 "EIXO_FONTE": slides_eixo_fonte, "FONTE_EIXO": slides_fonte_eixo, "EXECUCAO": [slide3],
                 "A_CONTRATAR": [slide4],
                 "ENTREGAS_EXECUCAO": [_html_cabecalho_rodape("EXECUÇÃO DO OBJETO — POSSIBILIDADES DE ENTREGA",
                                                               _html_entregas_execucao(m, fichas_cartoes),
                                                               classe_extra="slide-continua",
                                                               id_html=ID_HTML_ENTREGAS_EXECUCAO)],
                 "CLAUSULAS": [slide_clausulas], "TABELA_RESUMO": [], "QUADRO_FASE": [],
                 "DETALHE_EIXO": [],
                 "MAIORES_ACOES": [], "PENDENCIAS": [], "SINTESE": [],
                 "MON_ACOES": _slide_monitoramento("MON_ACOES", "AÇÕES EM MONITORAMENTO")}

    # --- páginas extras: imagens exportadas do site do Canva, uma por
    # página, só geradas pras que realmente foram escolhidas (evita ler e
    # recomprimir imagem de página que nem entrou na apresentação) — pedido
    # do usuário em 08/11/2026.
    for numero, nome_arquivo in paginas_canva:
        chave = _chave_canva(numero)
        if chave not in escolhidas or chave in comuns:
            continue
        uri = _data_uri_imagem(os.path.join(PASTA_SLIDES_CANVA, nome_arquivo))
        por_chave[chave] = [f'''<div class="slide slide-canva">
      <img class="img-canva" src="{uri}" alt="{_html_esc(_titulo_canva(numero, nome_arquivo))}">
    </div>''']

    # Slides iguais em toda gestão (institucionais e Canva) são gravados uma
    # vez só (em `comuns`); aqui fica só o marcador da posição deles.
    saida, numero = [], 0
    for chave in escolhidas:
        compartilhado = chave in CHAVES_HTML_SEM_DADOS or chave.startswith("CANVA")
        paginas = por_chave.get(chave, [])
        if compartilhado and chave in comuns:
            numero += len(comuns[chave])
            saida.append(f'<div class="slide-ref" data-ref="{chave}"></div>')
            continue
        numeradas = []
        for k, html_slide in enumerate(paginas):
            numero += 1
            html_slide = html_slide.replace("§PAG§", str(numero))
            # identidade do slide (seção + página dentro dela): ao trocar o
            # filtro de Gestão/Secretaria, a apresentação volta pro MESMO
            # slide na variante nova, em vez da capa — pedido do usuário em
            # 16/11/2026 (ver posicaoEquivalente() no JS)
            if not compartilhado:
                html_slide = re.sub(r"^(\s*<(?:section|div))", rf'\1 data-chave="{chave}" data-pag="{k}"',
                                    html_slide, count=1)
            numeradas.append(html_slide)
        if compartilhado:
            comuns[chave] = [re.sub(r"^(\s*<(?:section|div))", rf'\1 data-ref-comum="{chave}"', h, count=1)
                             for h in numeradas]
            saida.append(f'<div class="slide-ref" data-ref="{chave}"></div>')
        else:
            saida += numeradas
    return "".join(saida), css


# Página da Apresentação CGAPE vinda de "Ações em Monitoramento"
# (resumo_acoes.py) — base e filtros TOTALMENTE independentes do PAC —
# pedido do usuário em 15/11/2026: incorporar o Monitoramento como mais uma
# página, ao lado das do PAC, na mesma janela de seleção, sem herdar filtro
# nem estilo do PAC. Uma única página com rolagem (cards + gráfico dos 30
# maiores + cartões + quadros juntos, igual à página autônoma), não um grupo
# de 4 — pedido do usuário em 15/11/2026.
CHAVES_MONITORAMENTO = {"MON_ACOES"}

# Slides que não dependem do recorte nem da gestão (ver _montar_html_variante)
CHAVES_HTML_SEM_DADOS = {"CAPA", "PRAZOS"} | CHAVES_MONITORAMENTO

# Seletor de gestão do HTML (pedido do usuário em 13/11/2026): a Gestão
# Federal separada das demais ações, com a visão consolidada mantida.
VARIANTES_GESTAO = [("todas", "TODAS AS AÇÕES"), ("estadual", "GESTÃO ESTADUAL"), ("federal", "GESTÃO FEDERAL")]


def _recortes_gestao(df):
    """[(chave, rótulo, df)] das variantes com ação no recorte. Sem as duas
    partes (ex.: painel já filtrado numa gestão), só a visão consolidada."""
    variantes = [("todas", VARIANTES_GESTAO[0][1], df)]
    if "GESTAO" not in df.columns:
        return variantes
    federal = df["GESTAO"].astype(str).str.upper().str.contains("FEDERAL", na=False)
    if federal.any() and (~federal).any():
        variantes += [("estadual", VARIANTES_GESTAO[1][1], df[~federal]),
                      ("federal", VARIANTES_GESTAO[2][1], df[federal])]
    return variantes


# pt/ps/tc = trimestre, semestre e situação do T.C. (SIM/NÃO) da previsão de
# conclusão: clique nos gráficos da página Visão Geral (pedido do usuário em 18/11/2026)
CAMPOS_CARD_ACAO = ["o", "f", "e", "x", "t", "g", "mu", "ex", "ds", "lk", "av", "dt", "fase", "inv", "fi", "v", "se",
                    "pt", "ps", "tc", "st"]


def _mi_bi_dash(valor):
    # mesmo formato de formatarMiBi no JS do dash ("R$ 7.41 Bi")
    if valor >= 1e9:
        return f"R$ {valor / 1e9:.2f} Bi"
    if valor >= 1e6:
        return f"R$ {valor / 1e6:.2f} Mi"
    return "R$ " + f"{valor:,.0f}".replace(",", ".")


def _html_visao_geral_dash(df, filtro_base=None):
    """Conteúdo da página "Visão Geral" da Apresentação HTML: a mesma Visão
    Geral do dash (cards de quantidade/investimento, previsão de conclusão
    da fase com a chave 3M | 6M, resumo financeiro com "Detalhar
    contratado", panorama das fases e termo de compromisso), com os mesmos
    números (pac._dados_pre_visualizacao) e cores (pac.cores_visao_geral) —
    pedido do usuário em 18/11/2026. Só no HTML (VISAO_DASH)."""
    d = pac._dados_pre_visualizacao(df, so_visao_geral=True)
    cores = pac.cores_visao_geral()
    filtro_base = filtro_base or {}

    def clique(chave, valor, titulo):
        # mesmo mecanismo do clique nas tabelas (data-cards + janela #oc-fundo,
        # ver JS_CARDS_OBJETO): abre os cards das ações daquele recorte
        filtro = dict(filtro_base, **{chave: valor})
        return (f' data-cards="{_html_esc(json.dumps(filtro, ensure_ascii=False))}" '
                f'data-titulo="{_html_esc(titulo)}"')

    def barras(itens, ultima_vermelha=False, chave_filtro="pt"):
        if not itens:
            return '<div class="vgd-vazio">Sem dados no filtro atual</div>'
        maior = max(i["qtd"] for i in itens) or 1
        cols = []
        for n, it in enumerate(itens):
            vermelha = it["rotulo"] == "A definir" or (ultima_vermelha and n == len(itens) - 1)
            cor = cores["vermelho"] if vermelha else cores["azul"]
            # tooltip por objeto, como no dash (19/12/2026); sem ele, o title simples
            dica = dica_objetos_pac(it)
            cols.append(
                f'<div class="vgd-col{" vgd-clic" if it["qtd"] else ""}"'
                + (dica or f' title="{_html_esc(it["rotulo"])}: {it["qtd"]} '
                   f'{"ação" if it["qtd"] == 1 else "ações"} — clique para ver as ações"')
                + (clique(chave_filtro, it["rotulo"], "Conclusão prevista: " + it["rotulo"]) if it["qtd"] else "")
                + '>'
                # número logo acima da barra, acompanhando a altura dela —
                # pedido do usuário em 18/11/2026 (a barra usa a altura toda
                # menos a faixa do número, pra o maior nunca vazar)
                f'<div class="vgd-col-trilho"><div class="vgd-col-valor">{it["qtd"]}</div>'
                f'<div class="vgd-col-barra" '
                f'style="height:calc((100% - 22px) * {it["qtd"] / maior:.4f});background:{cor}"></div></div>'
                f'<div class="vgd-col-rotulo">{_html_esc(it["rotulo"])}</div></div>')
        return f'<div class="vgd-barras{" vgd-muitas" if len(itens) > 8 else ""}">{"".join(cols)}</div>'

    def dica_objetos_pac(it):
        # Resumo Financeiro não tem objetos (nem quantidade): fica sem tooltip
        objs = [(o["objeto"], o["qtd"], o["valor"]) for o in it.get("objetos") or []]
        if not objs:
            return ""
        return dica_objetos.atributo(it["rotulo"], it.get("qtd", sum(q for _, q, _ in objs)),
                                     sum(v for _, _, v in objs), objs,
                                     avanco=(it.get("av"), it.get("nav") or 0))

    def pizza(itens, cor_de, chave_filtro=None):
        itens = [i for i in itens if i["valor"] > 0]
        if not itens:
            return '<div class="vgd-vazio">Sem investimento no filtro atual</div>'
        total = sum(i["valor"] for i in itens)
        partes, acum, folga = [], 0.0, 0.8
        for n, it in enumerate(itens):
            cor = cor_de.get(it["rotulo"], "#888888")
            ini = acum / total * 360
            acum += it["valor"]
            fim = acum / total * 360
            partes.append(f"{cor} {ini + (folga if n else 0):.2f}deg {fim - (folga if n < len(itens) - 1 else 0):.2f}deg")
            if n < len(itens) - 1:
                partes.append(f"#fff {fim - folga:.2f}deg {fim + folga:.2f}deg")
        legenda = "".join(
            f'<div class="vgd-leg-item{" vgd-clic" if chave_filtro else ""}"' + dica_objetos_pac(it)
            + (clique(chave_filtro, it.get("situacao", it["rotulo"]), it["rotulo"]) if chave_filtro else "")
            + f'><span class="vgd-leg-bola" style="background:{cor_de.get(it["rotulo"], "#888888")}"></span>'
            f'<span><span class="vgd-leg-valor">{_html_esc(_mi_bi_dash(it["valor"]))} '
            f'<span class="vgd-leg-pct">({it["valor"] / total * 100:.1f}%)</span></span>'
            f'<span class="vgd-leg-rotulo">{_html_esc(it["rotulo"])}'
            + (f' <b>({it["qtd"]})</b>' if "qtd" in it else "") + '</span></span></div>'
            for it in itens)
        return (f'<div class="vgd-pizza-wrap"><div class="vgd-pizza" style="background:conic-gradient({", ".join(partes)})">'
                f'</div><div class="vgd-legenda">{legenda}</div></div>')

    def chave(rotulo, titulo):
        return (f'<label class="vgd-chave" title="{_html_esc(titulo)}"><span>{_html_esc(rotulo)}</span>'
                '<input type="checkbox" role="switch"><span class="vgd-trilho"><span></span></span></label>')

    return f'''<div class="vgd">
      <div class="vgd-destaque">
        <div>
          <div class="vgd-destaque-rotulo">INVESTIMENTO TOTAL DA CARTEIRA</div>
          <div class="vgd-destaque-valor">{_html_esc(abreviar_moeda(d["investimento"]).upper())}</div>
        </div>
        <div class="vgd-destaque-qtd">
          <div class="vgd-destaque-rotulo">{"AÇÃO DO PAC" if d["qtd"] == 1 else "AÇÕES DO PAC"}</div>
          <div class="vgd-destaque-valor">{d["qtd"]}</div>
          <div class="vgd-destaque-sub">{"acompanhada" if d["qtd"] == 1 else "acompanhadas"} pelo Estado da Bahia</div>
        </div>
      </div>
      <div class="vgd-grade">
        <div class="vgd-card vgd-alterna">
          <div class="vgd-cab"><h4>Previsão de Conclusão{(" - " + _html_esc(d["statusUnico"])) if d.get("statusUnico") else ""}</h4>
            <label class="vgd-chave" title="3M: por trimestre. 6M: por semestre — até dezembro do ano atual, 1º semestre do ano seguinte e depois disso (junto com as ações com data a definir)"><input type="checkbox" role="switch" aria-label="{chave_periodo.ROTULO}">{chave_periodo.TRILHO}</label></div>
          <div class="vgd-vista-a">{barras(d["prazo"])}</div>
          <div class="vgd-vista-b">{barras(d["prazoSemestre"], ultima_vermelha=True, chave_filtro="ps")}</div>
        </div>
        <div class="vgd-card vgd-alterna">
          <div class="vgd-cab"><h4><span class="vgd-vista-a">Resumo Financeiro</span><span class="vgd-vista-b">Contratado por Fonte</span></h4>
            {chave("Detalhar contratado", "Mostra o Valor Contratado dividido entre OGU, Financiamento e Recurso Estadual")}</div>
          <div class="vgd-vista-a">{pizza(d["financeiro"], cores["financeiro"])}</div>
          <div class="vgd-vista-b">{pizza(d["financeiroContratado"], cores["financeiro"])}</div>
        </div>
        <div class="vgd-card"><div class="vgd-cab"><h4>Panorama Geral das Fases</h4></div>
          {pizza(d["panorama"], cores["fase"], "f")}</div>
        <div class="vgd-card"><div class="vgd-cab"><h4>Situação do Termo de Compromisso</h4></div>
          {pizza(d["termo"], cores["termo"], "tc")}</div>
      </div>
    </div>'''


# Página "Visão Geral" (_html_visao_geral_dash) — mesmo desenho dos cards do
# dash, no tema claro da apresentação.
CSS_VISAO_GERAL_DASH = """
    .vgd { display:flex; flex-direction:column; gap:22px; }
    .vgd-kpis { display:grid; grid-template-columns:1fr 1fr; gap:22px; }
    .vgd-kpi { background:#fff; border:1px solid #D8DCE3; border-radius:12px; padding:18px; text-align:center;
      box-shadow:0 2px 10px rgba(11,31,63,.06); }
    .vgd-kpi span { display:block; font-size:14px; font-weight:700; color:#5B6576; letter-spacing:.4px; }
    .vgd-kpi b { display:block; font-size:34px; font-weight:900; color:#0B5CAD; margin-top:4px; }
    /* bloco de destaque igual ao do dash (19/11/2026): investimento grande
       à esquerda, quantidade de ações um pouco menor à direita */
    .vgd-destaque { display:flex; flex-wrap:wrap; align-items:flex-start; gap:12px 44px; }
    .vgd-destaque-rotulo { font-size:16px; font-weight:800; color:#5B6576; letter-spacing:.3px; }
    .vgd-destaque-valor { font-size:68px; font-weight:900; line-height:1.05; color:#0B1F3F; margin:2px 0 4px; }
    .vgd-destaque-qtd { padding-left:44px; border-left:2px solid #D8DCE3; }
    .vgd-destaque-qtd .vgd-destaque-valor { font-size:44px; color:#0B5CAD; }
    .vgd-destaque-sub { font-size:15px; color:#5B6576; }
    .vgd-grade { display:grid; grid-template-columns:1fr 1fr; gap:22px; }
    .vgd-card { background:#fff; border:1px solid #D8DCE3; border-radius:12px; padding:18px 20px;
      box-shadow:0 2px 10px rgba(11,31,63,.06); min-width:0; }
    .vgd-cab { display:flex; justify-content:space-between; align-items:center; gap:12px; margin-bottom:14px; }
    .vgd-cab h4 { margin:0; font-size:15px; font-weight:800; color:#0B1F3F; text-transform:uppercase; letter-spacing:.3px; }
    .vgd-alterna .vgd-vista-b, .vgd-alterna.vgd-b .vgd-vista-a { display:none; }
    .vgd-alterna.vgd-b .vgd-vista-b { display:block; }
    .vgd-alterna.vgd-b h4 .vgd-vista-b { display:inline; }
    .vgd-chave { display:inline-flex; align-items:center; gap:8px; font-size:13px; color:#5B6576; cursor:pointer;
      user-select:none; white-space:nowrap; }
    .vgd-chave input { position:absolute; opacity:0; pointer-events:none; }
    .vgd-trilho { position:relative; width:34px; height:19px; border-radius:10px; background:#C9D0DA; transition:background .15s; }
    .vgd-trilho span { position:absolute; top:2px; left:2px; width:15px; height:15px; border-radius:50%; background:#fff;
      transition:transform .15s; box-shadow:0 1px 2px rgba(0,0,0,.25); }
    .vgd-chave input:checked + .vgd-trilho { background:#0B5CAD; }
    .vgd-chave input:checked + .vgd-trilho span { transform:translateX(15px); }
    .vgd-chave input:focus-visible + .vgd-trilho { outline:2px solid #0B5CAD; outline-offset:2px; }
    .vgd-barras { display:flex; align-items:flex-end; justify-content:space-around; gap:8px; height:190px; padding-top:6px; }
    .vgd-col { flex:1; min-width:0; max-width:70px; height:100%; display:flex; flex-direction:column; align-items:center; }
    .vgd-col-valor { font-size:14px; font-weight:800; color:#0B1F3F; line-height:18px; margin-bottom:4px; }
    .vgd-col-trilho { flex:1; width:100%; display:flex; flex-direction:column; align-items:center; justify-content:flex-end; min-height:0; }
    .vgd-col-barra { width:62%; min-height:2px; border-radius:3px 3px 0 0; }
    .vgd-col-rotulo { font-size:12.5px; color:#5B6576; margin-top:6px; text-align:center; white-space:nowrap; }
    .vgd-muitas { height:210px; }
    /* 6M: três rótulos longos ("Após jun/2027 e a definir") quebram em duas
       linhas em vez de um passar por cima do outro (21/12/2026) */
    .vgd-vista-b .vgd-col { max-width:150px; }
    .vgd-vista-b .vgd-col-barra { max-width:46px; }
    .vgd-vista-b .vgd-col-rotulo { white-space:normal; line-height:1.25; min-height:2.5em; }
    .vgd-muitas .vgd-col-rotulo { transform:rotate(-40deg); transform-origin:center; height:34px; margin-top:12px; }
    .vgd-pizza-wrap { display:flex; align-items:center; gap:22px; }
    .vgd-pizza { position:relative; flex:none; width:170px; height:170px; border-radius:50%; }
    /* anel mais fino (pedido de 19/11/2026): inset 24% -> 17% (~41px -> ~29px) */
    .vgd-pizza::after { content:""; position:absolute; inset:17%; background:#fff; border-radius:50%; }
    .vgd-legenda { display:flex; flex-direction:column; gap:9px; min-width:0; }
    .vgd-leg-item { display:flex; align-items:flex-start; gap:9px; }
    .vgd-leg-bola { flex:none; width:11px; height:11px; border-radius:50%; margin-top:5px; }
    .vgd-leg-valor { display:block; font-size:15px; font-weight:800; color:#0B5CAD; }
    .vgd-leg-pct { font-weight:400; color:#5B6576; font-size:13px; }
    .vgd-leg-rotulo { display:block; font-size:12.5px; color:#0B1F3F; text-transform:uppercase; }
    .vgd-clic { cursor:pointer; }
    .vgd-col.vgd-clic:hover .vgd-col-barra { filter:brightness(1.12); }
    .vgd-leg-item.vgd-clic { border-radius:6px; padding:2px 4px; margin:-2px -4px; }
    .vgd-leg-item.vgd-clic:hover { background:#F2F4F7; }
    .vgd-vazio { color:#5B6576; font-size:14px; padding:30px 0; text-align:center; }
    @media screen and (max-width:900px) { .vgd-grade, .vgd-kpis { grid-template-columns:1fr; } }
    @media print { .vgd-card, .vgd-kpi, .vgd-destaque { break-inside:avoid; box-shadow:none; } .vgd-chave { display:none; } }
"""

JS_VISAO_GERAL_DASH = """
document.addEventListener('change', function (ev) {
  var chave = ev.target.closest && ev.target.closest('.vgd-chave');
  if (!chave) return;
  var card = chave.closest('.vgd-alterna');
  if (card) card.classList.toggle('vgd-b', ev.target.checked);
});
"""


# ---------------------------------------------------------------------------
# PDF da Apresentação HTML ("Gerar PDF" ou Ctrl+P) — pedido do usuário em
# 15/12/2026 ("melhorar a visualização das informações do pdf"). Só a
# impressão: nada aqui muda a tela. JS_IMPRESSAO arruma as páginas antes de
# imprimir (e devolve tudo depois); CSS_IMPRESSAO entra por ÚLTIMO no <style>.
#  - cada composição do Panorama (Fase, Eixo/Executor, Executor/Objeto) vira
#    uma página com título próprio, cards lado a lado e legenda das cores;
#  - as páginas que passam de uma folha entram numa tabela (thead/tfoot), o
#    que faz o navegador repetir cabeçalho e rodapé em todas as folhas;
#  - o quadro Status x Objeto do Monitoramento, mais largo que a folha, sai
#    dividido em partes pelos eixos (antes as colunas da direita sumiam).
# ---------------------------------------------------------------------------
CSS_IMPRESSAO = """
    .imp-legenda, .imp-so { display:none; }
    /* numeração real das folhas (Chrome/Edge 131+; nos mais antigos sai sem) */
    @page { size:1480px 833px; margin:0 0 24px;
      @bottom-right { content:counter(page) " / " counter(pages); font:700 11px 'Segoe UI', Arial, sans-serif; color:#5B6576;
        padding-right:40px; vertical-align:top; } }
    @media print {
      .slide:not(.slide-continua) { height:806px !important; aspect-ratio:auto !important; }
      .slide:not(.slide-continua) .rodape { bottom:2px; }
      .slide:not(.slide-continua) .rodape > span:last-child { display:none; }
      html, body { width:1480px; }
      /* cada rodapé na folha do seu slide (com position:static iam todos,
         empilhados, pro pé da capa) */
      .slide, .slide.ativo { position:relative !important; }
      .slide-continua, .slide-continua.ativo { overflow:visible !important; }
      /* altura mínima de uma folha: o rodapé fica embaixo mesmo com pouco conteúdo */
      .imp-tab { width:100%; height:806px; border-collapse:collapse; border-spacing:0; }
      .imp-tab > thead { display:table-header-group; break-inside:avoid; }
      .imp-tab > tfoot { display:table-footer-group; break-inside:avoid; }
      .imp-tab > * > tr > td { padding:0; border:0; background:none; text-align:left; vertical-align:top; }
      .imp-tab > thead > tr > td { padding-bottom:16px; height:1px; }
      .imp-tab > tfoot > tr > td { height:1px; vertical-align:bottom; }
      /* cabeçalho compacto: repete em toda folha, não pode comer o conteúdo */
      .imp-tab .cabecalho, .slide-continua.ativo .imp-tab .cabecalho { position:relative !important; padding:9px 40px 8px !important; min-height:60px; box-shadow:none !important; }
      .imp-tab .cabecalho .titulo, .slide-continua.ativo .imp-tab .cabecalho .titulo { font-size:24px !important; }
      .slide-pac .imp-tab .cabecalho .logo-pac, .slide-continua.ativo .imp-tab .cabecalho .logo-pac { height:32px !important; width:76px !important; }
      .imp-tab .cabecalho .subtitulo { display:none; }
      .imp-tab .cabecalho .base-atualizada, .slide-continua.ativo .imp-tab .cabecalho .base-atualizada { margin-top:2px !important; }
      .imp-tab .cabecalho .governo, .slide-continua.ativo .imp-tab .cabecalho .governo { top:11px !important; font-size:14px !important; line-height:1.5 !important; }
      .imp-tab .conteudo, .slide-continua .imp-tab .conteudo { padding:2px 40px 6px; }
      .imp-tab .rodape { position:static; padding:6px 40px 0; font-size:11px; }
      .imp-tab .rodape > span:last-child { display:none; }
      .so-tela, .btn-icone-detalhamento, .cl-exec-btn, .label-detalhamento, .mon-ra .ra-conc-chave { display:none !important; }

      /* composições em cards */
      .so-impressao { display:none; }
      .comp-conteudo { margin-top:0; }
      .imp-legenda { display:flex; align-items:center; gap:24px; margin:0 0 14px; font-size:14px; color:#0B1F3F; }
      .imp-legenda i { display:inline-block; width:13px; height:13px; border-radius:3px; margin-right:7px; vertical-align:-2px; }
      .imp-legenda em { margin-left:auto; font-style:normal; color:#5B6576; font-size:13px; }
      .fase-cards { grid-template-columns:repeat(var(--n-fases, 4), minmax(0, 1fr)); gap:14px; align-items:stretch; }
      .fase-card { padding:12px 16px 12px; gap:7px; break-inside:avoid; box-shadow:none; }
      .fc-total { font-size:28px; margin-top:-2px; }
      .fc-fontes { gap:9px; padding-top:9px; }
      .fc-fonte { break-inside:avoid; }
      .fc-fonte-cab { font-size:14px; align-items:baseline; }
      .fc-fonte-nome { font-weight:700; }
      .fc-fonte-total { font-weight:800; font-size:16px; }
      .fc-fonte .barra-trilho { height:11px; margin:3px 0 2px; }
      .fc-fonte-valores { font-size:13.5px; font-weight:700; white-space:nowrap; }
      .fc-fonte-valores span::before { font-size:11px; font-weight:400; color:#5B6576; margin-right:4px; }
      .fc-firmado::before { content:"Firmado"; }
      .fc-nao-firmado::before { content:"Não firmado"; }
      .fc-zero { visibility:hidden; }
      /* 5 por linha (5, 9 ou 10 cards): estreito demais pros dizeres, fica a legenda */
      .imp-cinco .fc-fonte-valores span::before { content:none; }
      .imp-cinco .fc-nome { font-size:15px; }
      .imp-cinco .fc-fontes { gap:5px; padding-top:7px; }
      .imp-cinco .fase-card { padding:10px 14px; gap:5px; }
      .imp-cinco .fc-total { font-size:25px; }
      /* uma linha só de cards: aproveita a folha */
      .imp-grande .fase-card { padding:20px 20px 22px; gap:12px; }
      .imp-grande .fc-nome { font-size:22px; }
      .imp-grande .fc-total { font-size:38px; }
      .imp-grande .fc-fontes { gap:22px; padding-top:18px; }
      .imp-grande .fc-fonte-cab { font-size:16px; }
      .imp-grande .fc-fonte-total { font-size:19px; }
      .imp-grande .fc-fonte .barra-trilho { height:20px; margin:7px 0 6px; }
      /* página do Panorama sem as composições (que foram pras folhas delas) */
      .imp-principal .visao-geral { zoom:1.22; }
      .vg-recursos { white-space:nowrap; }
      .imp-principal .vg-termos { gap:30px; }
      .imp-principal .vg-recurso-linha { font-size:20px; }
      .imp-principal .vg-topo .rotulo-secao { font-size:14.5px; }

      /* detalhamentos: tabela inteira na folha; só quebra se for maior que ela */
      .fase-detalhe { margin-top:16px; padding:10px 16px 12px; break-inside:avoid; page-break-inside:avoid; }
      .fase-detalhe .pac-tabela { break-inside:auto; page-break-inside:auto; }
      .fase-detalhe-titulo { font-size:17px; break-after:avoid; }
      .composicao-fase table.pac-tabela { font-size:15px; margin-top:8px; }
      .composicao-fase table.pac-tabela th { font-size:13px; padding:4px 12px; }
      .composicao-fase table.pac-tabela td { padding:2.5px 12px; line-height:1.3; }
      .fase-detalhe .nota-rodape { margin:5px 0 0 !important; font-size:11.5px; }
      .imp-densa table.pac-tabela { font-size:14px; margin-top:6px; }
      .imp-densa table.pac-tabela td { padding:1.5px 12px; line-height:1.28; }

      /* entregas e cláusulas: mais compactos, três linhas de cards por folha */
      .grade-entrega { grid-template-columns:repeat(4, minmax(0, 1fr)); gap:12px 14px; margin-top:12px; }
      .entrega-card { padding:10px 14px; height:auto; box-shadow:none; }
      .entrega-card .entrega-gauge-svg { width:62px; height:62px; }
      .entrega-card .entrega-sem-gauge { width:62px; height:62px; }
      .entrega-descricao { margin-top:4px; margin-bottom:8px; }
      .entrega-panorama { padding-bottom:14px; margin-bottom:6px; }
      .entrega-panorama + .texto-secundario { font-size:13px; margin:10px 0 0 !important; }
      .entrega-rodape { padding-top:7px; }
      .entrega-semestre { margin-top:20px; }
      .entrega-semestre-stats { margin:10px 0 12px; }
      .cl-grade { grid-template-columns:repeat(4, minmax(0, 1fr)); gap:12px; }
      .cl-vig { padding:6px 10px; margin-top:9px; gap:6px; }
      .cl-vig-data { font-size:20px; }
      .cl-vig-selo { font-size:11.5px; padding:4px 9px; }
      .cl-motivo { font-size:12.5px; }
      .cl-card, .cl-exec { box-shadow:none !important; break-inside:avoid; }
      .cl-exec-grade { grid-template-columns:repeat(4, minmax(0, 1fr)); }
      .cl-eixo { margin-top:20px; }
      .cl-corpo { padding:11px 14px; }

      /* Visão Geral: os quatro gráficos numa folha */
      .vgd { gap:14px; }
      .vgd-grade { grid-template-columns:1fr 1fr; gap:16px; }
      .vgd-card { padding:14px 18px; }

      /* quadro Status x Objeto dividido pelos eixos */
      .imp-quadro-original { display:none !important; }
      .mon-ra section:has(.imp-quadro) { padding-top:0 !important; padding-bottom:0 !important; margin-bottom:0 !important; }
      .mon-ra .imp-quadro { margin-bottom:4px; break-inside:avoid; }
      .mon-ra .imp-quadro + .imp-quadro { break-before:page; }
      .mon-ra .imp-quadro table { table-layout:fixed; }
      .mon-ra .imp-quadro th:first-child { width:150px; }
      .mon-ra .imp-quadro thead tr + tr th:first-child { width:auto; }
      .mon-ra .imp-quadro td, .mon-ra .imp-quadro th { position:static !important; overflow-wrap:anywhere; }
      .mon-ra .quadro td { padding-top:4px; padding-bottom:4px; }
      .mon-ra .imp-quadro td { padding-top:2px; padding-bottom:2px; }
      .mon-ra .imp-quadro th { padding-top:5px; padding-bottom:5px; }
      .mon-ra section:has(.imp-quadro) { break-before:page; break-inside:auto; }
      .imp-so { display:block; font-size:13px; font-weight:700; color:#5B6576; margin:0 0 6px; }
    }
"""

JS_IMPRESSAO = """
(function () {
  var desfazer = null, MAX_COLUNAS = 13;

  function aparece(el) {
    for (var p = el.parentElement; p && p !== document.body; p = p.parentElement)
      if (getComputedStyle(p).display === 'none') return false;
    return true;
  }
  function troca(no, novo) {   // põe `novo` no lugar de `no` e guarda como voltar
    var marca = document.createComment('');
    no.parentNode.insertBefore(marca, no);
    if (novo) marca.parentNode.insertBefore(novo, no);
    desfazer.push(function () { marca.parentNode.insertBefore(no, marca); if (novo) novo.remove(); marca.remove(); });
  }
  function filho(slide, classe) {
    return Array.prototype.filter.call(slide.children, function (c) { return c.classList.contains(classe); })[0];
  }
  function semIds(no) {
    no.removeAttribute('id');
    no.querySelectorAll('[id]').forEach(function (x) { x.removeAttribute('id'); });
    return no;
  }

  // composição do Panorama vira uma página só dela, com o nome no cabeçalho
  function separarComposicoes(slide) {
    var depois = slide, novos = [];
    slide.querySelectorAll('.comp-conteudo:not(.oculto)').forEach(function (comp) {
      var nova = document.createElement('section'), cab = semIds(filho(slide, 'cabecalho').cloneNode(true));
      nova.className = slide.className.replace(/\\b(ativo|topo-compacto)\\b/g, '');
      var rotulo = comp.querySelector('.so-impressao'), alvo = cab.querySelector('.titulo-tema') || cab.querySelector('.titulo');
      if (rotulo) alvo.textContent = rotulo.textContent;
      var corpo = document.createElement('div');
      corpo.className = 'conteudo';
      corpo.innerHTML = '<div class="visao-geral"><div class="imp-legenda"><span><i style="background:#2E7D32"></i>Termo de Compromisso firmado</span>' +
        '<span><i style="background:#E68A00"></i>Termo de Compromisso não firmado</span>' +
        '<em>Barra: participação da fonte no total do card</em></div></div>';
      troca(comp);
      corpo.firstChild.appendChild(comp);
      nova.appendChild(cab);
      nova.appendChild(corpo);
      nova.appendChild(semIds(filho(slide, 'rodape').cloneNode(true)));
      // poucos cards (recorte filtrado): não esticam pela folha inteira
      comp.querySelectorAll('.fase-cards').forEach(function (g) {
        var antes = g.getAttribute('style'), n = g.children.length;
        var colunas = n === 5 || n === 9 || n === 10 ? 5 : Math.max(3, Math.min(4, n));
        g.style.setProperty('--n-fases', colunas);
        if (colunas === 5) g.classList.add('imp-cinco');
        else if (n <= colunas) g.classList.add('imp-grande');
        desfazer.push(function () { g.setAttribute('style', antes || ''); g.classList.remove('imp-cinco', 'imp-grande'); });
      });
      // tabela comprida (Execução do Objeto): linhas mais justas pra caber na folha
      comp.querySelectorAll('.fase-detalhe').forEach(function (d) {
        if (d.querySelectorAll('tr').length <= 22) return;
        d.classList.add('imp-densa');
        desfazer.push(function () { d.classList.remove('imp-densa'); });
      });
      depois.parentNode.insertBefore(nova, depois.nextSibling);
      desfazer.push(function () { nova.remove(); });
      depois = nova;
      novos.push(nova);
    });
    if (novos.length) {
      slide.classList.add('imp-principal');
      desfazer.push(function () { slide.classList.remove('imp-principal'); });
    }
    return novos;
  }

  // cabeçalho e rodapé em thead/tfoot: o navegador repete em cada folha
  function emTabela(slide) {
    var cab = filho(slide, 'cabecalho'), corpo = filho(slide, 'conteudo'), rod = filho(slide, 'rodape');
    if (!cab || !corpo) return;
    var tab = document.createElement('table');
    tab.className = 'imp-tab';
    tab.innerHTML = '<thead><tr><td></td></tr></thead><tbody><tr><td></td></tr></tbody><tfoot><tr><td></td></tr></tfoot>';
    var cel = tab.querySelectorAll('td');
    desfazer.push(function () { tab.remove(); });   // volta por último, já vazia
    [cab, corpo, rod].forEach(function (no, i) { if (no) { troca(no); cel[i].appendChild(no); } });
    slide.appendChild(tab);
  }

  // quadro Status x Objeto: uma tabela por grupo de eixos, com Status em todas
  function dividirQuadro(tabela) {
    var topo = tabela.tHead && tabela.tHead.rows;
    if (!topo || topo.length < 2) return;
    var grupos = [], c = 0;
    Array.prototype.slice.call(topo[0].cells, 1).forEach(function (th) {
      var n = th.rowSpan > 1 ? 1 : th.colSpan;
      grupos.push({th: th, de: c, ate: c + n, so: th.rowSpan > 1});
      c += n;
    });
    if (c <= MAX_COLUNAS + 1) return;
    var partes = [], atual = null;
    grupos.forEach(function (g) {
      var n = g.ate - g.de;
      // a coluna Total acompanha o último grupo, não abre uma parte só pra ela
      if (!atual || (!g.so && atual.n + n > MAX_COLUNAS)) partes.push(atual = {n: 0, g: []});
      atual.n += n;
      atual.g.push(g);
    });
    var caixa = tabela.parentNode, ref = caixa.nextSibling;
    partes.forEach(function (p, i) {
      var de = p.g[0].de, ate = p.g[p.g.length - 1].ate, nova = tabela.cloneNode(false);
      nova.style.setProperty('--qe', '1');
      var thead = document.createElement('thead'), l1 = document.createElement('tr'), l2 = document.createElement('tr');
      l1.appendChild(topo[0].cells[0].cloneNode(true));
      p.g.forEach(function (g) {
        l1.appendChild(g.th.cloneNode(true));
        if (!g.so) for (var k = g.de; k < g.ate; k++) l2.appendChild(topo[1].cells[k].cloneNode(true));
      });
      thead.appendChild(l1); thead.appendChild(l2); nova.appendChild(thead);
      [['tbody', tabela.tBodies[0]], ['tfoot', tabela.tFoot]].forEach(function (par) {
        if (!par[1]) return;
        var grupo = document.createElement(par[0]);
        Array.prototype.forEach.call(par[1].rows, function (r) {
          var l = document.createElement('tr');
          l.className = r.className;
          l.appendChild(r.cells[0].cloneNode(true));
          for (var k = de; k < ate; k++) if (r.cells[k + 1]) l.appendChild(r.cells[k + 1].cloneNode(true));
          grupo.appendChild(l);
        });
        nova.appendChild(grupo);
      });
      var bloco = document.createElement('div');
      bloco.className = 'imp-quadro';
      bloco.innerHTML = '<span class="imp-so"></span>';
      bloco.firstChild.textContent = 'Parte ' + (i + 1) + ' de ' + partes.length;
      bloco.appendChild(nova);
      caixa.parentNode.insertBefore(bloco, ref);
      desfazer.push(function () { bloco.remove(); });
    });
    caixa.classList.add('imp-quadro-original');
    desfazer.push(function () { caixa.classList.remove('imp-quadro-original'); });
  }

  window.prepararImpressao = function () {
    if (desfazer || document.documentElement.classList.contains('imprimindo-ficha')) return;   // PDF só da ficha (ficha_pdf.py)
    desfazer = [];
    Array.prototype.slice.call(document.querySelectorAll('.slide-continua')).filter(aparece).forEach(function (s) {
      s.querySelectorAll('table.quadro-obj').forEach(dividirQuadro);
      separarComposicoes(s).concat([s]).forEach(emTabela);
    });
  };
  window.restaurarImpressao = function () {
    if (!desfazer) return;
    var lista = desfazer.reverse();
    desfazer = null;
    lista.forEach(function (f) { f(); });
  };
  window.addEventListener('beforeprint', window.prepararImpressao);
  window.addEventListener('afterprint', window.restaurarImpressao);
})();
"""


def montar_panorama_dash(df, filtros=None):
    """(html, css) do conteúdo do PANORAMA DA CARTEIRA do HTML (investimento
    total, contratado x a contratar, cartões de status e as três composições
    em cards), pra seção "Detalhamento Financeiro" do dash — pedido do
    usuário em 18/11/2026. Mesmo código do HTML (_montar_html_variante), então
    números e desenho saem idênticos. Sem o atalho do card "EM OBRAS" (no
    dash não há a página de Execução do Objeto pra onde ele levava)."""
    registro = {"gauge": False, "poligonos": {}}
    _CTX_HTML.registro = registro
    try:
        saida = {}
        _, css = _montar_html_variante(df, filtros, ["PANORAMA"], _FichasCompartilhadas(), {},
                                       panorama_saida=saida)
    finally:
        _CTX_HTML.registro = None
    html = re.sub(r"\s*onclick=\"mostrarPorId\('[^']*'\)\" role=\"button\" tabindex=\"0\"", "",
                  saida.get("html", ""))
    html = html.replace("cartao-status cartao-status-link", "cartao-status")
    return _sufixar_ids(html, "dash"), css


def _dados_cards_acoes(m, fichas_cartoes):
    """Uma linha (lista, na ordem de CAMPOS_CARD_ACAO) por ação, para a janela
    de cards aberta ao clicar num objeto/executor das tabelas de
    detalhamento (pedido do usuário em 13/11/2026). t = 0 (T.C. firmado) /
    1 (não firmado), mesmo critério da contagem das tabelas; g = gestão."""
    df, base = m["_df"], m["_acoes_base"]
    federal = (df["GESTAO"].astype(str).str.upper().str.contains("FEDERAL", na=False)
               if "GESTAO" in df.columns else pd.Series(False, index=df.index))
    linhas = []
    for idx, b in base.iterrows():
        # t = None (sem valor firmado nem a firmar): a ação entra mesmo assim,
        # pra os gráficos da Visão Geral contarem todas; as tabelas filtram
        # por t = 0/1 e continuam sem ela (pedido do usuário em 18/11/2026)
        t = 0 if b["c"] >= 0.5 else (1 if b["a"] >= 0.5 else None)
        r = df.loc[idx]
        try:
            ficha = pac._montar_dados_ficha_acao(r)
        except Exception:
            ficha = {}
        na_exec = bool(b["na_exec"])
        data = pd.to_datetime(r[pac.col_prazo] if na_exec else r[pac.col_prazo_atual], errors="coerce")
        avanco = r[pac.col_avanco]
        linhas.append([
            b["o"], b["f"], b["e"], b["x"], t, "federal" if federal.loc[idx] else "estadual",
            str(r["MUNICIPIO"]) if "MUNICIPIO" in df.columns and pd.notna(r["MUNICIPIO"]) else "",
            ficha.get("executor") or "", ficha.get("descricao") or "", ficha.get("link_localizacao") or "",
            conversoes.avanco_para_card(avanco) if pd.notna(avanco) else None,
            data.strftime("%d/%m/%Y") if pd.notna(data) else "A definir",
            1 if na_exec else 0,
            abreviar_moeda(b["inv"]), _indice_ficha(fichas_cartoes, ficha), round(float(b["inv"]), 2), b["se"],
            str(r.get("PRAZO_TRIMESTRE", "")), str(r.get("PRAZO_SEMESTRE", "")), str(r.get("SINALIZACAO_TC", "")),
            b["st"]])
    return {"campos": CAMPOS_CARD_ACAO, "acoes": linhas}


def _sufixar_ids(html, sufixo):
    """Ids únicos por variante: id="x" vira id="x--sufixo", e as chamadas
    que apontam para ele ('x' em onclick) acompanham."""
    for id_html in set(re.findall(r'\sid="([^"]+)"', html)):
        html = (html.replace(f'id="{id_html}"', f'id="{id_html}--{sufixo}"')
                .replace(f"'{id_html}'", f"'{id_html}--{sufixo}'")
                # cards da Composição por Fase apontam o detalhamento por
                # atributo (ver _html_card_fase)
                .replace(f'aria-controls="{id_html}"', f'aria-controls="{id_html}--{sufixo}"')
                .replace(f'data-detalhe="{id_html}"', f'data-detalhe="{id_html}--{sufixo}"')
                # cards de executor das Cláusulas Suspensivas (clAlternarExecutor)
                .replace(f'data-alvo="{id_html}"', f'data-alvo="{id_html}--{sufixo}"'))
    return html


def _compactar_html(html):
    """Tira a indentação e os comentários de CSS/JS do HTML gerado (pedido
    do usuário em 13/11/2026). Só remove espaço no início/fim de linha —
    as quebras de linha ficam (o white-space:pre-line dos motivos depende
    delas)."""
    html = re.sub(r"<style>(.*?)</style>",
                  lambda mt: "<style>" + re.sub(r"/\*.*?\*/", "", mt.group(1), flags=re.S) + "</style>",
                  html, flags=re.S)
    html = re.sub(r"(?m)^[ \t]*//[^\n]*\n", "", html)    # linhas só de comentário JS
    html = re.sub(r"[ \t]*\n[ \t]*", "\n", html)
    return re.sub(r"\n{2,}", "\n", html)


def montar_html_apresentacao(df, filtros=None, secoes=None, filtros_mon=None, partes_prazos=None):
    # partes_prazos: página do Controle de Prazos pronta (ver
    # _prazos_para_apresentacao no painel, que confere o acesso) — None = sem ela.
    if secoes and "PRAZOS" not in secoes:
        partes_prazos = None
    # filtros_mon: filtros do overlay "Ações em Monitoramento" (resumo_acoes.
    # HTML_JANELA, estado raFiltros), TOTALMENTE independentes de `filtros`
    # (painel do PAC) — None = base do Monitoramento inteira. Pedido do
    # usuário em 15/11/2026.
    registro = {"gauge": False, "poligonos": {}}
    _CTX_HTML.registro = registro
    try:
        fichas_cartoes = _FichasCompartilhadas()
        comuns, blocos, botoes, css = {}, [], [], ""
        variantes = _recortes_gestao(df)
        metricas = {}

        # Monitoramento calculado UMA VEZ só aqui (base e ETL completos —
        # caro pra recalcular a cada variante de gestão/secretaria) e
        # repassado pronto pra _montar_html_variante, que só embrulha esse
        # resultado já pronto na moldura de slide (barato, pode repetir) —
        # ver CHAVES_HTML_SEM_DADOS/_slide_monitoramento. Só é calculado se
        # alguma página MON_* foi pedida (ou nada foi pedido, que pede tudo)
        # e a planilha "Ações do Cronograma" existe — pedido do usuário em
        # 15/11/2026.
        partes_monitoramento = None
        if (not secoes) or any(c in CHAVES_MONITORAMENTO for c in secoes):
            progresso.etapa("Calculando as Ações em Monitoramento", avancar=False)
            try:
                ra = _modulo_resumo_acoes()
                caminho_ra = ra.caminho_planilha()
                if caminho_ra:
                    dados_ra = ra.resumo_acoes_dados(caminho_ra, filtros_mon)
                    partes_monitoramento = ra.montar_partes_html_monitoramento(
                        caminho_ra, dados_ra, filtros_mon or {})
            except Exception:
                import traceback
                traceback.print_exc()
                partes_monitoramento = None

        for i, (chave_v, rotulo_v, df_v) in enumerate(variantes):
            slides_v, css = _montar_html_variante(df_v, filtros, secoes, fichas_cartoes, comuns,
                                                  rotulo_v if chave_v != "todas" else "",
                                                  chave_gestao=chave_v, metricas_saida=metricas,
                                                  partes_monitoramento=partes_monitoramento, partes_prazos=partes_prazos)
            slides_v = _sufixar_ids(slides_v, chave_v)
            # o selo de gestão que ficava aqui (fixo, abaixo do subtítulo)
            # virou o chip ao lado do título, atualizado pelo JS dos
            # seletores (atualizarChipsFiltro) — pedido do usuário em 17/11/2026
            blocos.append(f'<div class="variante-gestao{" ativa" if i == 0 else ""}" data-gestao="{chave_v}">'
                          f'{slides_v}</div>')
            classe_botao = ' class="ativo"' if i == 0 else ""
            botoes.append(f'<button type="button" data-gestao="{chave_v}"{classe_botao} '
                          f'''onclick="trocarGestao('{chave_v}')">{_html_esc(rotulo_v)}</button>''')

        # ---- Filtro de Secretaria (pedido do usuário em 15/11/2026, trocando
        # o filtro de Executor feito antes pelo mesmo motivo): precisa
        # repercutir na apresentação INTEIRA (todos os slides, não só
        # Cláusulas Suspensivas/Execução do Objeto). Cada secretaria pertence
        # a uma única gestão (ver SECRETARIA_LIMPA/GESTAO na base — a Federal
        # inteira cai como uma "secretaria" só, "GESTÃO FEDERAL", mesma
        # convenção já usada no resto do app), então em vez de cruzar os dois
        # filtros (o que multiplicaria o tamanho do arquivo por gestão ×
        # secretaria), o filtro de Secretaria troca a apresentação inteira
        # por um recorte à parte, calculado uma vez só por secretaria a
        # partir da base toda — ver trocarSecretaria()/variante() no JS.
        serie_sec_html = (df["SECRETARIA_LIMPA"] if "SECRETARIA_LIMPA" in df.columns else df[pac.col_orgao]
                         ).fillna("NÃO INFORMADO").astype(str).str.strip()
        serie_sec_html = serie_sec_html.where(serie_sec_html != "", "NÃO INFORMADO")
        nomes_sec_html = sorted(serie_sec_html.unique(), key=pac.remover_acentos)
        blocos_sec, botoes_sec = [], []
        secretarias_gestao = []    # [(nome, gestão)] — usado no cruzamento com Fase
        if len(nomes_sec_html) > 1:
            for nome_sec in nomes_sec_html:
                sub_sec = df[serie_sec_html == nome_sec]
                # a que gestão esta secretaria pertence (ex.: SESAB é só
                # estadual) — pedido do usuário em 15/11/2026: "o filtro de
                # gestão tem que repercutir também no filtro" (antes de
                # executor, agora de secretaria), já que nem toda secretaria
                # existe nas duas gestões. Usado pro JS esconder, no seletor
                # de Secretaria, quem não existe na gestão escolhida (ver
                # atualizarVisibilidadeSecretarias).
                gestao_sec = ("federal" if "GESTAO" in sub_sec.columns
                             and sub_sec["GESTAO"].astype(str).str.upper().str.contains("FEDERAL", na=False).any()
                             else "estadual" if "GESTAO" in sub_sec.columns else "todas")
                secretarias_gestao.append((nome_sec, gestao_sec))
                slides_sec, css = _montar_html_variante(
                    sub_sec, filtros, secoes, fichas_cartoes, comuns,
                    "", chave_gestao="todas", metricas_saida=None, secretaria=nome_sec,
                    partes_monitoramento=partes_monitoramento, partes_prazos=partes_prazos)
                sufixo_sec = "secr-" + re.sub(r"[^a-z0-9]+", "-", pac.remover_acentos(nome_sec).lower()).strip("-")
                slides_sec = _sufixar_ids(slides_sec, sufixo_sec)
                blocos_sec.append(f'<div class="variante-secretaria" data-secretaria="{_html_esc(nome_sec)}" '
                                  f'data-gestao="{gestao_sec}">{slides_sec}</div>')
                botoes_sec.append(f'<button type="button" data-secretaria="{_html_esc(nome_sec)}" '
                                  f'data-gestao="{gestao_sec}" '
                                  f'''onclick="trocarSecretaria('{_html_esc(nome_sec)}')">'''
                                  f'{_html_esc(nome_sec)}</button>')

        # ---- Filtro de Fase (pedido do usuário em 21/11/2026), SOMANDO com
        # Gestão e Secretaria ("o filtro das fases está desmarcando os outros
        # filtros", mesmo dia): uma apresentação pré-calculada por
        # combinação fase × gestão (Todas/Estadual/Federal) e fase ×
        # secretaria — combinações sem nenhuma ação não entram (o JS esconde
        # a fase que não existe no recorte escolhido, ver
        # atualizarVisibilidadeFases). Cada bloco leva data-fase,
        # data-secretaria ("" = todas) e data-gestao.
        # 26/11/2026: o filtro de FASE do HTML virou filtro de STATUS (pedido do
        # usuário: "remova o filtro da fase e acrescente o filtro do status").
        # Mesmo mecanismo e mesmo DOM (#seletor-fase, .variante-fase,
        # trocarFase) — só a coluna e os rótulos mudaram; os nomes "fase"
        # abaixo agora guardam o STATUS. Ordem pelo número do status da base.
        blocos_fase, botoes_fase = [], []
        if "STATUS_TEXTO" in df.columns:
            serie_fase_html = df["STATUS_TEXTO"].fillna("NÃO INFORMADO").astype(str).str.strip()
            serie_fase_html = serie_fase_html.where(serie_fase_html != "", "NÃO INFORMADO")
            ordem_status = {}
            if "STATUS_ORDEM" in df.columns:
                num = pd.to_numeric(df["STATUS_ORDEM"], errors="coerce")
                ordem_status = num.groupby(serie_fase_html).min().to_dict()
            nomes_fase_html = sorted(serie_fase_html.unique(), key=lambda f: (
                ordem_status.get(f) if pd.notna(ordem_status.get(f, float("nan"))) else 999,
                pac.remover_acentos(f)))

            def _slug(txt):
                return re.sub(r"[^a-z0-9]+", "-", pac.remover_acentos(txt).lower()).strip("-")

            if len(nomes_fase_html) > 1:
                for nome_fase in nomes_fase_html:
                    na_fase = serie_fase_html == nome_fase
                    # fase × gestão (Todas/Estadual/Federal)
                    for chave_v, rotulo_v, df_v in variantes:
                        sub_fg = df_v[na_fase.reindex(df_v.index, fill_value=False)]
                        if sub_fg.empty:
                            continue
                        slides_fase, css = _montar_html_variante(
                            sub_fg, filtros, secoes, fichas_cartoes, comuns,
                            rotulo_v if chave_v != "todas" else "", chave_gestao=chave_v,
                            metricas_saida=None, status=nome_fase, partes_monitoramento=partes_monitoramento, partes_prazos=partes_prazos)
                        slides_fase = _sufixar_ids(slides_fase, f"fase-{_slug(nome_fase)}-{chave_v}")
                        blocos_fase.append(f'<div class="variante-fase" data-fase="{_html_esc(nome_fase)}" '
                                           f'data-secretaria="" data-gestao="{chave_v}">{slides_fase}</div>')
                    # fase × secretaria
                    for nome_sec, gestao_sec in secretarias_gestao:
                        sub_fs = df[na_fase & (serie_sec_html == nome_sec)]
                        if sub_fs.empty:
                            continue
                        slides_fase, css = _montar_html_variante(
                            sub_fs, filtros, secoes, fichas_cartoes, comuns,
                            "", chave_gestao="todas", metricas_saida=None, secretaria=nome_sec,
                            status=nome_fase, partes_monitoramento=partes_monitoramento, partes_prazos=partes_prazos)
                        slides_fase = _sufixar_ids(slides_fase, f"fase-{_slug(nome_fase)}-secr-{_slug(nome_sec)}")
                        blocos_fase.append(f'<div class="variante-fase" data-fase="{_html_esc(nome_fase)}" '
                                           f'data-secretaria="{_html_esc(nome_sec)}" data-gestao="{gestao_sec}">'
                                           f'{slides_fase}</div>')
                    botoes_fase.append(f'<button type="button" data-fase="{_html_esc(nome_fase)}" '
                                       f'''onclick="trocarFase('{_html_esc(nome_fase)}')">'''
                                       f'{_html_esc(nome_fase)}</button>')

        cards_acoes_json = json.dumps(_dados_cards_acoes(metricas["todas"], fichas_cartoes),
                                      ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
        registro["gauge"] = True    # os cards da janela usam o mesmo velocímetro
    finally:
        _CTX_HTML.registro = None
    corpo = "".join(blocos)
    corpo_sec = "".join(blocos_sec)
    corpo_fase = "".join(blocos_fase)
    # Grupos do painel de filtros recolhíveis (<details>), com a opção
    # escolhida ao lado do título (span.sel-atual, preenchido no JS) —
    # pedido do usuário em 23/11/2026. Só Gestão começa aberto.
    def _grupo_filtro(titulo, corpo, aberto=False):
        return (f'<details class="sel-recorte-grupo"{" open" if aberto else ""}>'
                f'<summary class="sel-recorte-titulo">{titulo}<span class="sel-atual"></span></summary>'
                f'{corpo}</details>')
    seletor_fase_html = (
        _grupo_filtro("Status",
                      f'<div id="seletor-fase" role="group" aria-label="Status">'
                      f'<button type="button" data-fase="" class="ativo" onclick="trocarFase(\'\')">'
                      f'Todos os status</button>{"".join(botoes_fase)}</div>')
        if botoes_fase else "")
    seletor_html = (
        _grupo_filtro("Gestão",
                      f'<div id="seletor-gestao" role="group" aria-label="Gestão">{"".join(botoes)}</div>',
                      aberto=True)
        if len(botoes) > 1 else "")
    seletor_secretaria_html = (
        _grupo_filtro("Secretaria",
                      f'<div id="seletor-secretaria" role="group" aria-label="Secretaria">'
                      f'<button type="button" data-secretaria="" class="ativo" onclick="trocarSecretaria(\'\')">'
                      f'Todas as secretarias</button>{"".join(botoes_sec)}</div>')
        if botoes_sec else "")
    seletor_prazos_html = (
        _grupo_filtro("Alerta", '<div id="seletor-prz-alerta" role="group" aria-label="Alerta de prazo"></div>', aberto=True)
        + _grupo_filtro("Órgão", '<div id="seletor-prz-orgao" role="group" aria-label="Órgão / Ministério"></div>')
        if partes_prazos else "")
    slides_comuns = "".join(h for lista in comuns.values() for h in lista)
    defs_html = _html_defs_compartilhadas(registro)

    # Janela de ficha completa (clique num card de Cláusulas Suspensivas ou
    # de Execução do Objeto) — fora de qualquer slide específico, pra
    # existir no documento independente de qual dessas seções foi
    # escolhida — pedido do usuário em 11/11/2026. O JS (JS_CARTOES) já se
    # protege sozinho quando a lista de fichas está vazia.
    secoes_ficha = [{"titulo": s["titulo"], "largo": bool(s.get("largo")), "campos": [list(c) for c in s["campos"]]}
                    for s in (pac._definicao_secoes_ficha() if hasattr(pac, "_definicao_secoes_ficha") else [])]
    # fichas em formato de tabela (nomes dos campos uma vez só, cada ficha
    # vira uma lista na mesma ordem) — o JS remonta o objeto ao abrir
    campos_ficha = list(dict.fromkeys(k for f in fichas_cartoes for k in (f or {})))
    # QR Code de cada link das fichas, uma vez por endereço (várias fichas
    # repetem o mesmo link) — a ficha mostra LINKS em QR Code, pedido do
    # usuário em 22/11/2026 (desenho em pac.JS_FICHA_VISUAL)
    qr_fichas = {}
    if hasattr(pac, "qr_compacto"):
        for f in fichas_cartoes:
            for chave in ("link_localizacao", "link_polo"):   # Link Monitora oculto (24/11/2026)
                url = str((f or {}).get(chave) or "").strip()
                if url and url not in qr_fichas:
                    codigo = pac.qr_compacto(url)
                    if codigo:
                        qr_fichas[url] = codigo
    dados_fichas_json = (json.dumps({"campos": campos_ficha,
                                     "fichas": [[(f or {}).get(k) for k in campos_ficha] for f in fichas_cartoes],
                                     "secoes": secoes_ficha, "qr": qr_fichas},
                                    ensure_ascii=False, default=str, separators=(",", ":"))
                         .replace("</", "<\\/"))
    janela_ficha_html = f'''<script type="application/json" id="cl-fichas-dados">{dados_fichas_json}</script>
      <div id="cl-ficha-fundo" class="cl-ficha-fundo" onclick="if (event.target === this) clFecharFicha()">
        <div class="cl-ficha-janela" role="dialog" aria-modal="true">
          <div class="cl-ficha-topo">
            <div><div id="cl-ficha-titulo" class="cl-ficha-titulo"></div>
                 <div id="cl-ficha-sub" class="cl-ficha-sub"></div></div>
            <button type="button" class="cl-ficha-fechar" onclick="clFecharFicha()" title="Fechar (Esc)">&times;</button>
          </div>
          <div id="cl-ficha-corpo" class="cl-ficha-corpo"></div>
        </div>
      </div>''' if fichas_cartoes else ""

    # CSS/JS do Monitoramento isolados (.mon-ra, ver resumo_acoes._escopar_css)
    # entram uma vez só aqui, fora de qualquer slide; o tooltip (#mon-dica)
    # também — não pode ficar preso dentro de um slide que talvez não seja o
    # ativo. O selo "AÇÕES EM MONITORAMENTO · ..." que ficava aqui foi
    # removido a pedido do usuário em 15/11/2026 (atrapalhava a visualização);
    # os seletores de Gestão/Secretaria continuam somendo na página MON_ACOES
    # (ver atualizarSeletoresMonitoramento() no JS), só sem nada no lugar.
    # "max-width" só vale na TELA: ao imprimir, o navegador mede o papel padrão
    # (A4) e aplicava o layout de celular no PDF — 15/12/2026
    css_monitoramento = (re.sub(r"@media\s*\(max-width", "@media screen and (max-width", partes_monitoramento["css"])
                         if partes_monitoramento else "")
    js_monitoramento = (f"<script>{partes_monitoramento['js']}</script>"
                        if partes_monitoramento else "")
    dica_monitoramento_html = partes_monitoramento["dica_html"] if partes_monitoramento else ""
    oc_monitoramento_html = partes_monitoramento["oc_html"] if partes_monitoramento else ""

    css_prazos = partes_prazos["css"] if partes_prazos else ""
    js_prazos = partes_prazos["js"] if partes_prazos else ""

    return _compactar_html(f'''<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover, interactive-widget=resizes-visual">
{interface_mobile.JS_TELA_LARGA}<title>Apresentação CGAPE</title>
<style>{css}{CSS_SLIDES_INSTITUCIONAIS}{CSS_SELETOR_GESTAO}{CSS_CARDS_OBJETO}{CSS_VISAO_GERAL_DASH}{chave_periodo.CSS}{dica_objetos.CSS}{css_monitoramento}{css_prazos}{_css_logo_pac()}{interface_mobile.CSS_BUSCA_HTML}{interface_mobile.CSS_APRESENTACAO}{CSS_IMPRESSAO}{ficha_pdf.CSS}</style>
</head>
<body>
<button type="button" class="btn-gerar-pdf" onclick="gerarPdfCompleto()" title="Gerar PDF" aria-label="Gerar PDF">
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="12" y1="18" x2="12" y2="11"></line><polyline points="9 15 12 18 15 15"></polyline></svg>
</button>
<div id="nav-carrossel">
  <span id="contador-slide"></span>
  <span>F: tela cheia</span>
</div>
<button type="button" id="btn-slide-ant" class="nav-seta nav-seta-esq" title="Slide anterior (←)" aria-label="Slide anterior"><span>‹</span></button>
<button type="button" id="btn-slide-prox" class="nav-seta nav-seta-dir" title="Próximo slide (→)" aria-label="Próximo slide"><span>›</span></button>
<button type="button" id="btn-filtros" class="btn-filtros" title="Mostrar/ocultar filtros" aria-expanded="false">
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="4 4 20 4 14 12 14 19 10 21 10 12 4 4"></polygon></svg>
</button>
<div id="painel-filtros-pac" role="group" aria-label="Filtros da página">
{seletor_html}
{seletor_fase_html}
{seletor_secretaria_html}
{seletor_prazos_html}
</div>
{defs_html}
<div id="corpo-gestoes">{corpo}</div>
<div id="corpo-secretarias">{corpo_sec}</div>
<div id="corpo-fases">{corpo_fase}</div>
<div id="slides-comuns">{slides_comuns}</div>
{dica_monitoramento_html}
{oc_monitoramento_html}
{janela_ficha_html}
<script type="application/json" id="oc-dados">{cards_acoes_json}</script>
<div id="oc-fundo" onclick="if (event.target === this) ocFechar()">
  <div class="cl-ficha-janela" role="dialog" aria-modal="true">
    <div class="cl-ficha-topo">
      <div><div id="oc-titulo" class="cl-ficha-titulo"></div><div id="oc-sub" class="cl-ficha-sub"></div></div>
      <button type="button" class="cl-ficha-fechar" onclick="ocFechar()" title="Fechar (Esc)">&times;</button>
    </div>
    <div id="oc-corpo" class="grade-entrega"></div>
  </div>
</div>
{interface_mobile.HTML_BUSCA_HTML}
<script>
function alternarDetalhamento(botao, idAlvo) {{
  var alvo = document.getElementById(idAlvo);
  if (!alvo) return;
  var vaiAbrir = alvo.classList.contains('oculto');
  alvo.classList.toggle('oculto', !vaiAbrir);
  if (botao.classList.contains('btn-icone-detalhamento')) {{
    botao.textContent = vaiAbrir ? '–' : '+';
    botao.title = botao.title.indexOf('Ver') === 0 ? botao.title.replace('Ver', 'Ocultar')
                                                    : botao.title.replace('Ocultar', 'Ver');
  }} else {{
    // "Ver detalhamento por objeto/executor ▾" <-> "Ocultar ... ▴"
    botao.textContent = textoBotaoDetalhamento(botao.textContent, vaiAbrir);
  }}
}}

function textoBotaoDetalhamento(texto, aberto) {{
  return aberto ? texto.replace(/^Ver/, 'Ocultar').replace('▾', '▴')
                : texto.replace(/^Ocultar/, 'Ver').replace('▴', '▾');
}}

// Composição por Fase (pedido do usuário em 17/11/2026): clicar no card da
// fase abre/fecha o detalhamento por objeto dela, logo abaixo dos cards; só
// um aberto por vez (os cards de cada variante de gestão/secretaria são
// independentes — a busca é sempre dentro da mesma linha de cards).
function faseCardAlternar(card) {{
  var grade = card.parentNode;
  var vaiAbrir = card.getAttribute('aria-expanded') !== 'true';
  grade.querySelectorAll('.fase-card.clicavel').forEach(function (c) {{
    var alvo = document.getElementById(c.dataset.detalhe);
    var abrir = vaiAbrir && c === card;
    if (alvo) alvo.classList.toggle('oculto', !abrir);
    c.classList.toggle('aberto', abrir);
    c.setAttribute('aria-expanded', abrir ? 'true' : 'false');
    var seta = c.querySelector('.fc-seta');
    if (seta) seta.textContent = abrir ? '▴' : '▾';
    c.title = c.title.replace(abrir ? 'Ver' : 'Ocultar', abrir ? 'Ocultar' : 'Ver');
  }});
  // com várias linhas de cards (eixos, executores) o detalhamento fica
  // longe do card clicado: rola até ele
  var aberto = vaiAbrir && document.getElementById(card.dataset.detalhe);
  if (aberto && aberto.scrollIntoView) aberto.scrollIntoView({{behavior: 'smooth', block: 'nearest'}});
}}
document.addEventListener('click', function (ev) {{
  var card = ev.target.closest('.fase-card.clicavel');
  if (card) faseCardAlternar(card);
}});
document.addEventListener('keydown', function (ev) {{
  var card = ev.target.closest && ev.target.closest('.fase-card.clicavel');
  if (card && (ev.key === 'Enter' || ev.key === ' ')) {{ ev.preventDefault(); ev.stopPropagation(); faseCardAlternar(card); }}
}}, true);

function gerarPdfCompleto() {{
  // Expande todo detalhamento oculto para sair no PDF e devolve ao estado
  // anterior depois que a caixa de impressão do navegador é fechada.
  var ocultos = Array.prototype.slice.call(document.querySelectorAll('.oculto'));
  ocultos.forEach(function (el) {{ el.classList.remove('oculto'); }});
  // ícones "+/–" voltam exatamente como estavam (a Composição por Fase já
  // abre expandida — não pode voltar como "+" depois da impressão)
  var icones = Array.prototype.slice.call(document.querySelectorAll('.btn-icone-detalhamento'))
    .map(function (b) {{ return [b, b.textContent, b.title]; }});
  document.querySelectorAll('.btn-detalhamento').forEach(function (b) {{
    b.textContent = textoBotaoDetalhamento(b.textContent, true);
  }});
  document.querySelectorAll('.btn-icone-detalhamento').forEach(function (b) {{
    b.textContent = '–';
    if (b.title.indexOf('Ver') === 0) b.title = b.title.replace('Ver', 'Ocultar');
  }});

  function restaurar() {{
    ocultos.forEach(function (el) {{ el.classList.add('oculto'); }});
    document.querySelectorAll('.btn-detalhamento').forEach(function (b) {{
      b.textContent = textoBotaoDetalhamento(b.textContent, false);
    }});
    icones.forEach(function (x) {{ x[0].textContent = x[1]; x[0].title = x[2]; }});
    window.removeEventListener('afterprint', restaurar);
  }}
  window.addEventListener('afterprint', restaurar);
  // página por composição, cabeçalho repetido etc. (JS_IMPRESSAO)
  if (window.prepararImpressao) window.prepararImpressao();
  window.print();
}}

// Carrossel (1 slide por vez, ‹/›, teclado, tela cheia) — mesmo recurso do
// projeto Relatório SSP, pedido do usuário em 08/11/2026.
(function () {{
  // Seletor de gestão (pedido do usuário em 13/11/2026): cada gestão tem os
  // seus slides num .variante-gestao; os slides comuns (institucionais,
  // Canva) existem uma vez só e são movidos para os marcadores
  // (.slide-ref) da gestão ativa. O carrossel e a impressão só enxergam a
  // gestão ativa.
  var comuns = document.getElementById('slides-comuns');
  var porRef = {{}};
  if (comuns) Array.prototype.forEach.call(comuns.children, function (s) {{
    var ref = s.getAttribute('data-ref-comum');
    (porRef[ref] = porRef[ref] || []).push(s);
  }});
  var slides = [];
  var atual = 0;
  var contador = document.getElementById('contador-slide');

  // Filtro de Secretaria (pedido do usuário em 15/11/2026): quando uma
  // secretaria está escolhida, a "variante" ativa passa a ser o bloco dela
  // em #corpo-secretarias, em vez da gestão ativa em #corpo-gestoes — ver
  // trocarSecretaria() abaixo.
  // Estado dos três seletores (botão .ativo de cada um).
  function faseAtiva() {{
    var b = document.querySelector('#seletor-fase button.ativo');
    return b && b.dataset.fase ? b.dataset.fase : '';
  }}
  function secretariaAtiva() {{
    var b = document.querySelector('#seletor-secretaria button.ativo');
    return b && b.dataset.secretaria ? b.dataset.secretaria : '';
  }}
  function gestaoAtiva() {{
    var b = document.querySelector('#seletor-gestao button.ativo');
    return b ? b.dataset.gestao : 'todas';
  }}
  // Bloco pré-calculado de uma fase SOMADA ao recorte de gestão/secretaria
  // (ver montar_html_apresentacao) — null se a combinação não tem ação.
  function varianteFase(fase, sec, gestao) {{
    var lista = document.querySelectorAll('#corpo-fases .variante-fase');
    for (var i = 0; i < lista.length; i++) {{
      var v = lista[i];
      if (v.dataset.fase !== fase || (v.dataset.secretaria || '') !== sec) continue;
      if (!sec && v.dataset.gestao !== gestao) continue;
      return v;
    }}
    return null;
  }}
  function variante() {{
    // Filtro de Fase (21/11/2026) tem precedência: com uma fase escolhida,
    // a variante é o bloco dessa fase no recorte de gestão/secretaria ativo.
    var fase = faseAtiva();
    if (fase) {{
      var vf = varianteFase(fase, secretariaAtiva(), gestaoAtiva());
      if (vf) return vf;
    }}
    var botaoSecAtivo = document.querySelector('#seletor-secretaria button.ativo');
    if (botaoSecAtivo && botaoSecAtivo.dataset.secretaria) {{
      return document.querySelector('.variante-secretaria[data-secretaria="' + botaoSecAtivo.dataset.secretaria + '"]');
    }}
    return document.querySelector('.variante-gestao.ativa');
  }}
  function montarSlides() {{
    var v = variante();
    if (!v) {{ slides = []; return; }}
    v.querySelectorAll('.slide-ref').forEach(function (ref) {{
      var depois = ref.nextSibling;
      (porRef[ref.dataset.ref] || []).forEach(function (s) {{ ref.parentNode.insertBefore(s, depois); }});
    }});
    slides = Array.prototype.slice.call(v.querySelectorAll('.slide'));
  }}

  // Enquanto o slide ativo for do Monitoramento (ver classe "slide-
  // monitoramento" em _slide_monitoramento), os seletores de Gestão/
  // Secretaria (que são do PAC) somem, já que não fazem sentido pra essa
  // página — pedido do usuário em 15/11/2026 (o selo que ficava no lugar
  // deles foi removido a pedido do usuário, no mesmo dia).
  function atualizarSeletoresMonitoramento(slideAtivo) {{
    var ehMonitoramento = !!(slideAtivo && slideAtivo.classList.contains('slide-monitoramento'));
    var ehPrazos = !!(slideAtivo && slideAtivo.classList.contains('slide-prazos'));
    var seletorGestao = document.getElementById('seletor-gestao');
    var seletorSecretaria = document.getElementById('seletor-secretaria');
    var seletorFase = document.getElementById('seletor-fase');
    // esconde o GRUPO inteiro (título recolhível + botões — 23/11/2026)
    [seletorGestao, seletorSecretaria, seletorFase].forEach(function (s) {{
      if (s) (s.closest('details') || s).style.display = ehMonitoramento || ehPrazos ? 'none' : '';
    }});
    // Controle de Prazos: filtros próprios (alerta e órgão)
    ['seletor-prz-alerta', 'seletor-prz-orgao'].forEach(function (id) {{
      var s = document.getElementById(id);
      if (s) s.closest('details').style.display = ehPrazos ? '' : 'none';
    }});
    // e no lugar entram as barras Eixo x Secretaria do próprio
    // Monitoramento (mesmo desenho — pedido do usuário em 16/11/2026)
    var seletorMon = document.querySelector('.sel-recorte');
    if (seletorMon) seletorMon.style.display = ehMonitoramento ? '' : 'none';
  }}

  function mostrar(indice) {{
    if (!slides.length) return;
    atual = Math.max(0, Math.min(slides.length - 1, indice));
    document.querySelectorAll('.slide.ativo').forEach(function (s) {{ s.classList.remove('ativo'); }});
    slides[atual].classList.add('ativo');
    if (contador) contador.textContent = (atual + 1) + '/' + slides.length;
    // No celular, aberto por um visualizador de arquivos (content://,
    // origem "null"), replaceState lança SecurityError e parava o script
    // inteiro — 30/12/2026. O número no endereço é só conveniência.
    try {{ history.replaceState(null, '', '#' + (atual + 1)); }} catch (e) {{}}
    atualizarSeletoresMonitoramento(slides[atual]);
    if (window.posicionarBuscaGeral) window.posicionarBuscaGeral();   // interface_mobile.py
    if (window.posicionarBotaoFiltros) window.posicionarBotaoFiltros();
  }}

  // Esconde, no seletor de Secretaria, quem não existe na gestão escolhida
  // (ex.: SESAB só existe na Estadual) — pedido do usuário em 15/11/2026: "o
  // filtro de gestão tem que repercutir também no filtro" (de secretaria,
  // trocado a partir do filtro de executor feito antes). O botão "Todas as
  // secretarias" (sem data-gestao) sempre aparece.
  function atualizarVisibilidadeSecretarias(chaveGestao) {{
    document.querySelectorAll('#seletor-secretaria button[data-gestao]').forEach(function (b) {{
      b.style.display = (chaveGestao === 'todas' || b.dataset.gestao === chaveGestao) ? '' : 'none';
    }});
  }}

  window.trocarGestao = function (chave) {{
    document.querySelectorAll('.variante-gestao').forEach(function (v) {{
      v.classList.toggle('ativa', v.dataset.gestao === chave);
    }});
    document.querySelectorAll('#seletor-gestao button').forEach(function (b) {{
      b.classList.toggle('ativo', b.dataset.gestao === chave);
    }});
    atualizarVisibilidadeSecretarias(chave);
    // trocar de gestão sempre volta pra "Todas as secretarias": o filtro de
    // Secretaria não se cruza com o de Gestão (ver trocarSecretaria) —
    // pedido do usuário em 15/11/2026.
    trocarSecretaria('');
  }};

  // Filtro de Secretaria (pedido do usuário em 15/11/2026): troca a
  // apresentação inteira pelo recorte de uma secretaria, ou volta pra gestão
  // ativa com '' (Todas as secretarias). #corpo-gestoes/#corpo-secretarias
  // são mutuamente exclusivos — só um dos dois aparece por vez.
  // Filtro de Fase (pedido do usuário em 21/11/2026) SOMADO a Gestão e
  // Secretaria ("o filtro das fases está desmarcando os outros filtros",
  // mesmo dia): a fase escolhida continua valendo ao trocar gestão/
  // secretaria e vice-versa. Mostra o bloco fase × recorte (#corpo-fases)
  // quando há fase; senão, o de secretaria ou o de gestão, como antes.
  function marcarFase(fase) {{
    document.querySelectorAll('#seletor-fase button').forEach(function (b) {{
      b.classList.toggle('ativo', (b.dataset.fase || '') === fase);
    }});
  }}
  // Esconde as fases que não têm ação no recorte de gestão/secretaria
  // escolhido; se a fase ativa sumiu, volta pra "Todas as fases".
  function atualizarVisibilidadeFases() {{
    var sec = secretariaAtiva(), gestao = gestaoAtiva();
    document.querySelectorAll('#seletor-fase button').forEach(function (b) {{
      if (b.dataset.fase) b.style.display = varianteFase(b.dataset.fase, sec, gestao) ? '' : 'none';
    }});
    var fase = faseAtiva();
    if (fase && !varianteFase(fase, sec, gestao)) marcarFase('');
  }}
  // Qual dos três corpos aparece (gestões / secretarias / fases).
  function aplicarCorpos() {{
    var fase = faseAtiva(), sec = secretariaAtiva();
    var vf = fase ? varianteFase(fase, sec, gestaoAtiva()) : null;
    document.querySelectorAll('#corpo-fases .variante-fase').forEach(function (v) {{
      v.classList.toggle('ativa', v === vf);
    }});
    var corpoGestoes = document.getElementById('corpo-gestoes');
    var corpoSecretarias = document.getElementById('corpo-secretarias');
    var corpoFases = document.getElementById('corpo-fases');
    if (corpoFases) corpoFases.style.display = vf ? 'block' : 'none';
    if (corpoSecretarias) corpoSecretarias.style.display = (!vf && sec) ? 'block' : 'none';
    if (corpoGestoes) corpoGestoes.style.display = (!vf && !sec) ? 'block' : 'none';
  }}
  window.trocarFase = function (nomeFase) {{
    marcarFase(nomeFase || '');
    aplicarCorpos();
    var anterior = slides[atual], indiceAnterior = atual;
    montarSlides();
    mostrar(posicaoEquivalente(anterior, indiceAnterior));
    atualizarChipsFiltro();
  }};

  window.trocarSecretaria = function (nomeSecretaria) {{
    var corpoGestoes = document.getElementById('corpo-gestoes');
    var corpoSecretarias = document.getElementById('corpo-secretarias');
    document.querySelectorAll('#seletor-secretaria button').forEach(function (b) {{
      b.classList.toggle('ativo', b.dataset.secretaria === nomeSecretaria);
    }});
    if (nomeSecretaria) {{
      document.querySelectorAll('.variante-secretaria').forEach(function (v) {{
        v.classList.toggle('ativa', v.dataset.secretaria === nomeSecretaria);
      }});
      // mantém o seletor de Gestão coerente com a secretaria escolhida (e o
      // estado real de .variante-gestao.ativa, mesmo ela ficando escondida
      // enquanto uma secretaria está ativa) — senão, ao voltar pra "Todas as
      // secretarias", a gestão mostrada poderia não bater com o botão
      // destacado — pedido do usuário em 15/11/2026.
      var botaoAtivoSec = document.querySelector('#seletor-secretaria button.ativo');
      var gestaoDaSecretaria = botaoAtivoSec && botaoAtivoSec.dataset.gestao;
      if (gestaoDaSecretaria && gestaoDaSecretaria !== 'todas') {{
        document.querySelectorAll('.variante-gestao').forEach(function (v) {{
          v.classList.toggle('ativa', v.dataset.gestao === gestaoDaSecretaria);
        }});
        document.querySelectorAll('#seletor-gestao button').forEach(function (b) {{
          b.classList.toggle('ativo', b.dataset.gestao === gestaoDaSecretaria);
        }});
      }}
      if (corpoGestoes) corpoGestoes.style.display = 'none';
      if (corpoSecretarias) corpoSecretarias.style.display = 'block';
    }} else {{
      if (corpoSecretarias) corpoSecretarias.style.display = 'none';
      if (corpoGestoes) corpoGestoes.style.display = 'block';
    }}
    // a Fase escolhida continua valendo no recorte novo (se ele tiver ação
    // nessa fase) — pedido do usuário em 21/11/2026
    atualizarVisibilidadeFases();
    aplicarCorpos();
    // continua no mesmo slide (não volta pra capa) — pedido do usuário em
    // 16/11/2026
    var anterior = slides[atual], indiceAnterior = atual;
    montarSlides();
    mostrar(posicaoEquivalente(anterior, indiceAnterior));
    atualizarChipsFiltro();
  }};

  // Chips de gestão/secretaria ao lado do título de cada slide (pedido do
  // usuário em 17/11/2026): leem o MESMO estado dos seletores (botão
  // .ativo de #seletor-gestao/#seletor-secretaria) — trocarGestao passa
  // por trocarSecretaria, então os dois cliques chegam aqui. "Todas" = chip
  // escondido.
  // Vale também para o slide do Monitoramento (pedido do usuário em
  // 17/11/2026): lá os chips são eixo/secretaria e leem o botão .ativo da
  // barra .sel-recorte (índice 0 = "Todos/Todas" = sem chip). As duas
  // secretarias são filtros independentes (PAC x base de Ações).
  function atualizarChipsFiltro() {{
    function preencher(seletorChip, texto, rotulo) {{
      document.querySelectorAll(seletorChip).forEach(function (c) {{
        c.textContent = texto; c.hidden = !texto; c.title = texto ? rotulo + ': ' + texto : '';
      }});
    }}
    var bGestao = document.querySelector('#seletor-gestao button.ativo');
    var bSec = document.querySelector('#seletor-secretaria button.ativo');
    var gestao = bGestao && bGestao.dataset.gestao !== 'todas' ? bGestao.textContent.trim() : '';
    var sec = bSec && bSec.dataset.secretaria ? bSec.dataset.secretaria : '';
    var bFase = document.querySelector('#seletor-fase button.ativo');
    var fase = bFase && bFase.dataset.fase ? bFase.dataset.fase : '';
    preencher('.slide:not(.slide-monitoramento) .chip-gestao', gestao, 'Gestão');
    preencher('.slide:not(.slide-monitoramento) .chip-secretaria', sec, 'Secretaria');
    preencher('.slide:not(.slide-monitoramento) .chip-fase', fase, 'Status');
    var bEixoMon = document.querySelector('.sel-recorte .sel-eixo-btn.ativo');
    var bSecMon = document.querySelector('.sel-recorte .sel-sec-btn.ativo');
    var eixoMon = bEixoMon && +bEixoMon.dataset.e ? bEixoMon.textContent.trim() : '';
    var secMon = bSecMon && +bSecMon.dataset.x ? bSecMon.textContent.trim() : '';
    preencher('.slide-monitoramento .chip-eixo', eixoMon, 'Eixo');
    preencher('.slide-monitoramento .chip-secretaria', secMon, 'Secretaria');
  }}
  // cliques nas barras Eixo x Secretaria do Monitoramento: o handler do
  // próprio botão (resumo_acoes.py) já marcou o .ativo quando chega aqui
  document.addEventListener('click', function (ev) {{
    if (ev.target.closest && ev.target.closest('.sel-recorte button')) atualizarChipsFiltro();
  }});

  // Posição, na lista de slides recém-montada, do slide equivalente ao que
  // estava na tela: o mesmo elemento (slides comuns — Canva, organograma,
  // Monitoramento — são movidos entre variantes), ou o de mesma seção e
  // página (data-chave/data-pag); se a seção não existir no recorte novo,
  // fica na mesma posição numérica.
  function posicaoEquivalente(anterior, indiceAnterior) {{
    if (!anterior) return 0;
    var i = slides.indexOf(anterior);
    if (i >= 0) return i;
    var chave = anterior.dataset.chave, pag = anterior.dataset.pag;
    if (chave) {{
      for (var j = 0; j < slides.length; j++) {{
        if (slides[j].dataset.chave === chave && slides[j].dataset.pag === pag) return j;
      }}
      for (var j2 = 0; j2 < slides.length; j2++) {{
        if (slides[j2].dataset.chave === chave) return j2;
      }}
    }}
    return Math.min(indiceAnterior, Math.max(0, slides.length - 1));
  }}

  // Visibilidade inicial das secretarias já bate com a gestão ativa de
  // largada (normalmente "todas", que mostra todas).
  atualizarVisibilidadeSecretarias((variante() && variante().dataset.gestao) || 'todas');
  atualizarChipsFiltro();   // chips já refletem a seleção inicial

  montarSlides();
  if (!slides.length) return;
  atual = Math.max(0, Math.min(slides.length - 1, (parseInt(location.hash.slice(1), 10) || 1) - 1));

  // Atalho por id (ex.: card "EM OBRAS / ANDAMENTO" pulando pra Execução do
  // Objeto) — se o slide não estiver nesta apresentação (não foi
  // selecionado no painel), não faz nada — pedido do usuário em
  // 11/11/2026. Os ids levam o sufixo da gestão (--todas, --federal...).
  window.mostrarPorId = function (id) {{
    var base = id.split('--')[0];
    var indice = slides.findIndex(function (s) {{ return s.id === id || s.id.split('--')[0] === base; }});
    if (indice !== -1) mostrar(indice);
  }};

  function telaCheia() {{
    if (document.fullscreenElement) document.exitFullscreen();
    else if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen();
  }}

  // Esconde o botão "Gerar PDF" durante a tela cheia — pedido do usuário em
  // 08/11/2026.
  document.addEventListener('fullscreenchange', function () {{
    document.body.classList.toggle('tela-cheia', !!document.fullscreenElement);
    travarEscTelaCheia(!!document.fullscreenElement);
  }});

  // Esc em tela cheia — pedido do usuário em 21/11/2026: o navegador usa o
  // Esc pra sair da tela cheia ANTES da página ver a tecla, então com a
  // janela de cards/ficha aberta saía a tela cheia e a janela ficava. Em
  // tela cheia o Esc fica travado pra página (Keyboard Lock API — Chrome e
  // Edge), que decide: janela aberta → fecha só a janela (os ouvintes de
  // cada janela já fazem isso); nada aberto → sai da tela cheia, como
  // antes. Segurar o Esc por ~2 s sempre sai (regra do próprio navegador).
  // Sem essa API (ex.: Firefox) o comportamento continua o do navegador.
  function travarEscTelaCheia(sim) {{
    var kb = navigator.keyboard;
    if (!kb || !kb.lock) return;
    try {{
      if (sim) {{ var p = kb.lock(['Escape']); if (p && p.catch) p.catch(function () {{}}); }}
      else kb.unlock();
    }} catch (err) {{}}
  }}
  var JANELAS_ESC = '#oc-fundo.aberta, .cl-ficha-fundo.aberta, #ra-oc-fundo.aberta, #raOcFundo.aberta, #ra-ficha-fundo.aberta, #pz-ficha-fundo.aberta';
  var escTinhaJanela = false;
  // Fase de captura na window: roda antes dos ouvintes das janelas (que
  // fecham a janela no mesmo Esc), então guarda se havia alguma aberta.
  window.addEventListener('keydown', function (e) {{
    if (e.key === 'Escape') escTinhaJanela = !!document.querySelector(JANELAS_ESC);
  }}, true);
  document.addEventListener('keydown', function (e) {{
    if (e.key !== 'Escape' || escTinhaJanela || !document.fullscreenElement) return;
    document.exitFullscreen();
  }});

  // Contador de página só aparece perto da borda inferior da tela; as
  // setas ‹/› só perto das bordas laterais — tanto na exibição normal
  // quanto em tela cheia (pedido do usuário em 15/11/2026, no lugar do
  // antigo "qualquer mexida no mouse revela e some sozinho depois de
  // 2,5s" que só valia pra barra de navegação). O painel de filtros
  // (Gestão/Secretaria, ou Eixo/Secretaria no Monitoramento) SAIU dessa
  // régua de proximidade — cobria conteúdo da página ao rolar — e agora só
  // abre/fecha com um clique no botão .btn-filtros (body.filtros-abertos,
  // ver mais abaixo) — pedido do usuário em 17/11/2026. Em tela sem mouse
  // (toque), não existe "aproximar": um toque em qualquer lugar revela o
  // contador/setas por alguns segundos, e arrastar pro lado troca de slide
  // (ver bloco "toque" abaixo).
  var LIMIAR_RODAPE = 150, LIMIAR_LADO = 90;
  var SEM_MOUSE = !!(window.matchMedia && window.matchMedia('(hover: none)').matches);
  document.body.classList.toggle('toque', SEM_MOUSE);
  if (SEM_MOUSE) {{
    var toqueTimer = null;
    function revelarToque() {{
      document.body.classList.add('mostra-rodape', 'mostra-esq', 'mostra-dir');
      clearTimeout(toqueTimer);
      toqueTimer = setTimeout(function () {{
        document.body.classList.remove('mostra-rodape', 'mostra-esq', 'mostra-dir');
      }}, 3000);
    }}
    document.addEventListener('touchstart', revelarToque, {{passive: true}});
    // Arrastar pra esquerda/direita troca de slide — só conta como
    // arrasto horizontal (não interfere na rolagem vertical de um slide
    // "contínuo" como o Panorama).
    var toqueX = null, toqueY = null;
    // Com uma janela aberta, ou arrastando uma tabela/gráfico que rola de
    // lado, o gesto é da janela/tabela: não troca de slide (15/12/2026).
    function gestoDeOutro(el) {{
      if (document.querySelector(JANELAS_ESC) || document.body.classList.contains('filtros-abertos')) return true;
      for (; el && el.nodeType === 1 && !el.classList.contains('slide'); el = el.parentNode) {{
        if (el.scrollWidth > el.clientWidth + 4 && /auto|scroll/.test(getComputedStyle(el).overflowX)) return true;
      }}
      return false;
    }}
    document.addEventListener('touchstart', function (e) {{
      toqueX = null;
      if (e.touches.length !== 1 || gestoDeOutro(e.target)) return;
      toqueX = e.touches[0].clientX; toqueY = e.touches[0].clientY;
    }}, {{passive: true}});
    document.addEventListener('touchend', function (e) {{
      if (toqueX === null) return;
      var fim = e.changedTouches[0], dx = fim.clientX - toqueX, dy = fim.clientY - toqueY;
      toqueX = null;
      if (Math.abs(dx) > 60 && Math.abs(dx) > Math.abs(dy) * 1.5) {{
        mostrar(atual + (dx < 0 ? 1 : -1));
      }}
    }}, {{passive: true}});
  }} else {{
    document.addEventListener('mousemove', function (e) {{
      document.body.classList.toggle('mostra-rodape', e.clientY >= window.innerHeight - LIMIAR_RODAPE);
      document.body.classList.toggle('mostra-esq', e.clientX <= LIMIAR_LADO);
      document.body.classList.toggle('mostra-dir', e.clientX >= window.innerWidth - LIMIAR_LADO);
    }});
    document.addEventListener('mouseleave', function () {{
      document.body.classList.remove('mostra-rodape', 'mostra-esq', 'mostra-dir');
    }});
  }}

  // Botão .btn-filtros logo abaixo da faixa do cabeçalho do slide ativo
  // (pedido do usuário em 18/11/2026): a altura do cabeçalho varia (título
  // com chips, subtítulo...), então é medida em JS em vez de um valor fixo
  // no CSS. Idêntica à de resumo_acoes.py (JS_SELETOR_RECORTE) — cada
  // página calcula a sua; aqui recalcula também a cada troca de slide
  // (ver mostrar()), já que cada slide tem seu próprio cabeçalho.
  window.posicionarBotaoFiltros = window.posicionarBotaoFiltros || function () {{
    var cab = document.querySelector('.slide.ativo .cabecalho') || document.querySelector('header');
    var topo = cab ? cab.getBoundingClientRect().bottom + 10 : 16;
    document.documentElement.style.setProperty('--topo-filtros', Math.max(10, topo) + 'px');
  }};
  window.posicionarBotaoFiltros();
  window.addEventListener('resize', window.posicionarBotaoFiltros);

  // Botão .btn-filtros: liga/desliga o painel de filtros (body.filtros-
  // abertos) com um clique; clicar fora do botão e do painel aberto fecha
  // de novo — pedido do usuário em 17/11/2026.
  var btnFiltros = document.getElementById('btn-filtros');
  if (btnFiltros) {{
    btnFiltros.onclick = function (e) {{
      e.stopPropagation();
      var aberto = document.body.classList.toggle('filtros-abertos');
      btnFiltros.classList.toggle('ativo', aberto);
      btnFiltros.setAttribute('aria-expanded', aberto ? 'true' : 'false');
    }};
    document.addEventListener('click', function (e) {{
      if (!document.body.classList.contains('filtros-abertos')) return;
      if (e.target.closest('#painel-filtros-pac, .sel-recorte, .btn-filtros')) return;
      document.body.classList.remove('filtros-abertos');
      btnFiltros.classList.remove('ativo');
      btnFiltros.setAttribute('aria-expanded', 'false');
    }});
  }}

  document.addEventListener('keydown', function (e) {{
    // Espaço/Enter ficam de fora de propósito (diferente do Relatório SSP):
    // nos nossos slides eles ativam botões como "Ver detalhamento", e usar
    // a mesma tecla pra também virar o slide causaria duplo efeito.
    if (['ArrowRight', 'PageDown'].indexOf(e.key) !== -1) {{ mostrar(atual + 1); e.preventDefault(); }}
    else if (['ArrowLeft', 'PageUp', 'Backspace'].indexOf(e.key) !== -1) {{ mostrar(atual - 1); e.preventDefault(); }}
    else if (e.key === 'Home') mostrar(0);
    else if (e.key === 'End') mostrar(slides.length - 1);
    else if (e.key === 'f' || e.key === 'F') telaCheia();
  }});

  var btnAnt = document.getElementById('btn-slide-ant');
  var btnProx = document.getElementById('btn-slide-prox');
  if (btnAnt) btnAnt.onclick = function () {{ mostrar(atual - 1); }};
  if (btnProx) btnProx.onclick = function () {{ mostrar(atual + 1); }};

  mostrar(atual);
}})();
</script>
<script>{iv.JS_TOPO_COMPACTO}{JS_TOPO_COMPACTO_SLIDES}</script>
<script>{getattr(pac, "JS_FICHA_VISUAL", "")}</script>
<script>{JS_CLAUSULAS}</script>
<script>{JS_PAINEL_FILTROS}</script>
<script>{_js_cards_busca()}</script>
<script>{JS_CARDS_OBJETO.replace("__ICONE__", json.dumps(_SVG_ICONE_LOCALIZACAO))}</script>
<script>{JS_VISAO_GERAL_DASH}</script>
<script>{dica_objetos.JS}</script>
{js_monitoramento}
{js_prazos}
<script>{interface_mobile.JS_BUSCA_HTML}</script>
<script>{ficha_pdf.JS}</script>
<script>{JS_IMPRESSAO}</script>
</body>
</html>''')


# "Sticky nav" (pedido do usuário em 07/12/2026): cada página que rola por
# dentro (slide-continua) liga .topo-compacto em si mesma ao rolar — CSS junto
# de ".slide-continua.ativo .rodape". O botão de filtros (.btn-filtros, preso
# logo abaixo do cabeçalho) acompanha a nova altura durante a transição.
JS_TOPO_COMPACTO_SLIDES = r"""
(function () {
  if (!window.topoCompacto) return;
  document.querySelectorAll('.slide-continua').forEach(function (slide) {
    window.topoCompacto(slide, slide, {
      aoMudar: function () { if (window.posicionarBotaoFiltros) window.posicionarBotaoFiltros(); }
    });
  });
})();
"""


# Seletor de gestão (pedido do usuário em 13/11/2026): fixo embaixo, no
# centro (as laterais têm as setas de navegação); só a gestão ativa aparece e
# é impressa. O selo no cabeçalho diz qual gestão está na tela. Igual ao
# painel de Secretaria logo abaixo, só aparece com o clique no botão
# .btn-filtros (body.filtros-abertos) — antes era "perto da borda inferior
# da tela"; trocado por um botão explícito porque a régua de proximidade
# cobria conteúdo da página ao rolar — pedido do usuário em 17/11/2026.
CSS_SELETOR_GESTAO = """
    .variante-gestao:not(.ativa), #slides-comuns { display:none; }
    /* Painel lateral (esquerda) no lugar das barras flutuantes no rodapé —
       pedido do usuário em 18/11/2026: cobriam conteúdo da página perto do
       fim da tela. Um painel só (#painel-filtros-pac), com Gestão e
       Secretaria empilhadas dentro, desliza por cima do conteúdo (não
       empurra), com rolagem própria se a lista for comprida. */
    #painel-filtros-pac { position:fixed; left:0; top:0; height:100vh; width:260px; max-width:82vw; z-index:1000;
      display:flex; flex-direction:column; gap:16px; background:rgba(11,31,63,.97);
      padding:calc(var(--topo-filtros,16px) + 54px) 14px 16px;
      overflow-y:auto; transform:translateX(-100%); transition:transform .25s;
      pointer-events:none; }
    /* sombra só aberto: fechado, ela aparecia na borda esquerda da tela */
    body.filtros-abertos #painel-filtros-pac { transform:translateX(0); pointer-events:auto; box-shadow:4px 0 18px rgba(0,0,0,.35); }
    .sel-recorte-grupo { display:flex; flex-direction:column; gap:2px; }
    .sel-recorte-titulo { color:#8FA6C9; font:700 11px 'Roboto','Segoe UI',Arial,sans-serif; letter-spacing:.8px;
      text-transform:uppercase; margin:0 0 4px 10px; }
    /* grupos recolhíveis (<details>) — pedido do usuário em 23/11/2026 */
    #painel-filtros-pac { gap:6px; }
    #painel-filtros-pac details.sel-recorte-grupo { display:block; border-bottom:1px solid rgba(255,255,255,.08);
      padding-bottom:6px; }
    #painel-filtros-pac summary.sel-recorte-titulo { list-style:none; cursor:pointer; user-select:none; display:flex;
      align-items:center; gap:8px; margin:0; padding:8px 10px; border-radius:7px; font-size:12px; }
    #painel-filtros-pac summary.sel-recorte-titulo::-webkit-details-marker { display:none; }
    #painel-filtros-pac summary.sel-recorte-titulo::before { content:"▸"; font-size:11px; transition:transform .2s; }
    #painel-filtros-pac details[open] > summary.sel-recorte-titulo::before { transform:rotate(90deg); }
    #painel-filtros-pac summary.sel-recorte-titulo:hover { background:rgba(255,255,255,.08); color:#fff; }
    #painel-filtros-pac .sel-atual { margin-left:auto; max-width:120px; overflow:hidden; text-overflow:ellipsis;
      white-space:nowrap; text-transform:none; letter-spacing:0; font-weight:600; color:#fff; }
    #painel-filtros-pac details[open] > summary .sel-atual { display:none; }
    #painel-filtros-pac details > div { margin-top:4px; }
    #seletor-gestao, #seletor-secretaria, #seletor-fase { display:flex; flex-direction:column; gap:2px; }
    #seletor-gestao button, #seletor-secretaria button, #seletor-fase button { background:transparent; color:#C9D6EA; border:none;
      border-radius:7px; padding:9px 12px; font:700 13px 'Roboto','Segoe UI',Arial,sans-serif; letter-spacing:.3px;
      cursor:pointer; text-align:left; }
    #seletor-gestao button:hover, #seletor-secretaria button:hover, #seletor-fase button:hover { background:rgba(255,255,255,.12); color:#fff; }
    #seletor-gestao button.ativo { background:#4FA3E0; color:#0B1F3F; }
    #seletor-secretaria button.ativo { background:#E68A00; color:#fff; }
    /* Filtro de Fase (pedido do usuário em 21/11/2026): verde, pra se
       distinguir de Gestão (azul) e Secretaria (laranja). */
    #seletor-fase button.ativo { background:#2E8B57; color:#fff; }
    #corpo-fases, #corpo-fases .variante-fase:not(.ativa) { display:none; }
    .chip-fase { background:transparent; color:#5CC08A; border-color:#5CC08A; }
    .slide-pac .chip-fase { color:#1F7A47; border-color:#1F7A47; }
    /* Chips de gestão/secretaria ao lado do título (pedido do usuário em
       17/11/2026 — substituem o selo de gestão abaixo do subtítulo, no mesmo
       estilo dele): gestão cheia, secretaria só com contorno; somem nas
       opções "Todas" (ver atualizarChipsFiltro). */
    .chips-filtro { display:inline-flex; flex-wrap:wrap; align-items:center; gap:8px; }
    .chip-filtro { display:inline-block; font-weight:700; font-size:13px; line-height:1.2; padding:4px 12px;
      border-radius:12px; letter-spacing:.3px; text-transform:uppercase; white-space:nowrap; border:1.5px solid #4FA3E0; }
    .chip-filtro[hidden] { display:none; }
    .chip-gestao, .chip-eixo { background:#4FA3E0; color:#0B1F3F; }
    .chip-secretaria { background:transparent; color:#4FA3E0; }
    @media print { #painel-filtros-pac { display:none !important; } }
    /* Filtro de Secretaria (pedido do usuário em 15/11/2026, trocando o
       filtro de Executor feito antes): troca a apresentação inteira — ver
       trocarSecretaria() no JS. Não se cruza com o seletor de Gestão (cada
       secretaria é de uma gestão só): escolher uma secretaria esconde
       #corpo-gestoes e mostra #corpo-secretarias (e vice-versa ao escolher
       Todas as secretarias/trocar de gestão). */
    #corpo-secretarias, #corpo-secretarias .variante-secretaria:not(.ativa) { display:none; }
"""

# Janela de cards ao clicar num objeto/executor das tabelas de detalhamento
# (pedido do usuário em 13/11/2026): mesmo card das possibilidades de
# entrega; clicar num card abre a ficha completa (janela acima desta).
CSS_CARDS_OBJETO = """
    .obj-clic { cursor:pointer; color:#0B5CAD; text-decoration:underline dotted; text-underline-offset:3px; }
    .obj-clic:hover { color:#0B1F3F; text-decoration-style:solid; }
    #oc-fundo { display:none; position:fixed; inset:0; z-index:1050; background:rgba(11,31,63,.55);
      align-items:center; justify-content:center; padding:24px; }
    #oc-fundo.aberta { display:flex; }
    #oc-fundo .cl-ficha-janela { width:min(1240px, 100%); }
    #oc-corpo { padding:4px 22px 22px; overflow-y:auto; margin-top:0; }
    .entrega-destaque-investimento { white-space:nowrap; }
    @media print { #oc-fundo { display:none !important; } .obj-clic { color:inherit; text-decoration:none; } }
"""

def _js_cards_busca():
    """Campo de busca das janelas de cards (resumo_acoes.JS_CARDS_BUSCA)."""
    try:
        return pac._modulo_resumo_acoes().JS_CARDS_BUSCA.replace("</", "<\\/")
    except Exception:
        return ""


JS_CARDS_OBJETO = r"""
(function () {
  var el = document.getElementById('oc-dados');
  if (!el) return;
  var D = JSON.parse(el.textContent), C = {};
  D.campos.forEach(function (k, i) { C[k] = i; });
  var fundo = document.getElementById('oc-fundo');
  // campo de busca nos cards (24/11/2026) — resumo_acoes.JS_CARDS_BUSCA
  if (window.cardsBusca) window.cardsBusca(fundo, {fechar: '.cl-ficha-fechar', corpo: '#oc-corpo', card: '.entrega-card'});
  var ICONE = __ICONE__;
  function esc(t) { var d = document.createElement('div'); d.textContent = t == null ? '' : String(t); return d.innerHTML.replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
  function gauge(v) {
    if (v == null) return '<div class="entrega-sem-gauge">Avanço<br>não<br>informado</div>';
    v = Math.max(0, Math.min(100, v));
    return '<svg width="76" height="76" viewBox="0 0 76 76" class="entrega-gauge-svg">'
      + '<use href="#pac-gauge" stroke="#E9ECF2"></use>'
      + (v > 0.5 ? '<use href="#pac-gauge" stroke="#2E7D32" stroke-dasharray="' + v.toFixed(1) + ' 200"></use>' : '')
      + '<text x="38" y="43.8" text-anchor="middle" font-size="16" font-weight="900" fill="#0B1F3F">'
      + (v >= 100 ? "100" : v > 99 ? (Math.floor(v * 10) / 10).toFixed(1).replace(".", ",") : (v > 0 && v < 1) ? String(Math.round(v * 100) / 100).replace(".", ",") : String(Math.round(v))) + '%</text></svg>';
  }
  function card(a) {
    // só http(s) vira link (auditoria de segurança, achado B2)
    var local = /^https?:\/\//i.test(String(a[C.lk] || "")) ? '<a href="' + esc(a[C.lk]) + '" target="_blank" rel="noopener" class="entrega-icone-local" '
      + 'title="Ver localização" onclick="event.stopPropagation()">' + ICONE + '</a>' : '';
    // data-oi/od/oa: investimento, conclusão e avanço pra ordenar (JS_CARDS_BUSCA, 02/12/2026)
    return '<div class="entrega-card" role="button" tabindex="0" data-oc-ficha="' + a[C.fi] + '" '
      + 'data-oi="' + (a[C.v] == null ? '' : a[C.v]) + '" data-od="' + esc(a[C.dt] || '') + '" data-oa="' + (a[C.av] == null ? '' : a[C.av]) + '" '
      + 'title="Clique para ver todas as informações da ação">'
      + '<div class="entrega-topo"><div class="entrega-identificacao">'
      + '<div class="entrega-objeto">' + esc(a[C.o]) + '</div>'
      + '<div class="entrega-municipio-linha"><span class="entrega-municipio">'
      + esc(a[C.mu] || 'Município não informado') + '</span>' + local + '</div>'
      + (a[C.ex] ? '<div class="entrega-executor">' + esc(a[C.ex]) + '</div>' : '')
      + '</div><div class="entrega-gauge">' + gauge(a[C.av]) + '</div></div>'
      + (a[C.ds] ? '<div class="entrega-descricao">' + esc(a[C.ds]) + '</div>' : '')
      + '<div class="entrega-rodape"><div><div class="entrega-destaque-rotulo">Conclusão prevista ('
      + (a[C.fase] ? 'fase' : 'atual') + ')</div><div class="entrega-destaque-valor">' + esc(a[C.dt]) + '</div></div>'
      + '<div><div class="entrega-destaque-rotulo">Investimento</div>'
      + '<div class="entrega-destaque-valor entrega-destaque-investimento">' + esc(a[C.inv]) + '</div></div></div></div>';
  }
  window.ocFechar = function () { fundo.classList.remove('aberta'); };
  document.addEventListener('click', function (ev) {
    var alvo = ev.target.closest('.obj-clic, .vgd-clic');
    if (alvo) {
      var f = JSON.parse(alvo.dataset.cards);
      var lista = D.acoes.filter(function (a) {
        return Object.keys(f).every(function (k) { return a[C[k]] === f[k]; });
      }).sort(function (x, y) { return y[C.v] - x[C.v]; });
      var total = lista.reduce(function (s, a) { return s + a[C.v]; }, 0);
      document.getElementById('oc-titulo').textContent = alvo.dataset.titulo || f.o || f.x;
      var tabela = alvo.closest('table'), cab = tabela ? tabela.querySelector('th') : null;
      document.getElementById('oc-sub').textContent = [cab ? cab.textContent.replace(/^(OBJETO|EXECUTOR) /, '') : '',
        f.f, f.e, f.o ? f.x : null, lista.length + (lista.length === 1 ? ' ação' : ' ações')]
        .filter(Boolean).join(' · ');
      document.getElementById('oc-corpo').innerHTML = lista.map(card).join('')
        || '<div class="texto-secundario">Nenhuma ação encontrada.</div>';
      fundo.classList.add('aberta');
      return;
    }
    var c = ev.target.closest('[data-oc-ficha]');
    if (c && window.clAbrirFicha) window.clAbrirFicha(+c.dataset.ocFicha);
  });
  // com a janela aberta, o teclado não vira o slide por trás; Esc fecha
  // (a ficha, se aberta por cima, trata o Esc antes)
  document.addEventListener('keydown', function (e) {
    if (!fundo.classList.contains('aberta')) return;
    if (e.key === 'Escape') ocFechar();
    e.stopImmediatePropagation();
  }, true);
})();
"""


# Seção Cláusulas Suspensivas do HTML: filtro de fase (seleção múltipla) e
# janela com a ficha completa da ação ao clicar no card (pedido do usuário em
# 11/11/2026) — a janela de ficha também é usada pelos cards de Execução do
# Objeto (ver fichas_cartoes/_html_entregas_execucao), por isso o seletor de
# clique é genérico ([data-ficha]), não só .cl-card. String comum (não
# f-string) para o JS não precisar de {{ }}.
# Painel de filtros do PAC com grupos recolhíveis (pedido do usuário em
# 23/11/2026): a opção escolhida em cada grupo aparece ao lado do título
# (span.sel-atual) — visível com o grupo recolhido. Atualiza ao carregar e a
# cada clique dentro do painel (depois dos onclick que trocam o .ativo).
JS_PAINEL_FILTROS = r"""
(function () {
  var painel = document.getElementById('painel-filtros-pac');
  if (!painel) return;
  function atualizar() {
    painel.querySelectorAll('details.sel-recorte-grupo').forEach(function (g) {
      var alvo = g.querySelector('.sel-atual'), ativo = g.querySelector('button.ativo');
      if (alvo) alvo.textContent = ativo ? ativo.textContent.trim() : '';
    });
  }
  painel.addEventListener('click', function (ev) {
    if (ev.target.closest('button')) setTimeout(atualizar, 0);
  });
  atualizar();
})();
"""


JS_CLAUSULAS = r"""
(function () {
  var dadosEl = document.getElementById('cl-fichas-dados');
  if (!dadosEl) return;
  var DADOS_CL = JSON.parse(dadosEl.textContent);
  // Cada gestão tem a sua página de cláusulas: filtro e contagens ficam
  // presos ao slide do botão clicado (ids com sufixo da gestão).
  function fasesDe(root) { return root._fases || (root._fases = new Set()); }
  function porId(root, prefixo) { return root.querySelector('[id^="' + prefixo + '"]'); }

  function moedaCurta(v) {
    if (v >= 1e9) return 'R$ ' + (v / 1e9).toFixed(2).replace('.', ',') + ' BI';
    if (v >= 1e6) return 'R$ ' + (v / 1e6).toFixed(2).replace('.', ',') + ' MI';
    return 'R$ ' + v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function aplicarFiltro(root) {
    var fasesMarcadas = fasesDe(root);
    var totalQtd = 0, totalValor = 0, cont = { vencida: 0, proxima: 0, no_prazo: 0, sem_data: 0 };
    root.querySelectorAll('.cl-eixo').forEach(function (grupo) {
      var qtd = 0, valor = 0, pz = { vencida: 0, proxima: 0, no_prazo: 0, sem_data: 0 };
      grupo.querySelectorAll('.cl-card').forEach(function (card) {
        var passa = fasesMarcadas.size === 0 || fasesMarcadas.has(card.dataset.fase);
        card.classList.toggle('cl-filtrado', !passa);
        if (!passa) return;
        qtd++; valor += parseFloat(card.dataset.valor) || 0; pz[card.dataset.prazo]++;
      });
      grupo.classList.toggle('cl-filtrado', qtd === 0);
      var resumo = grupo.querySelector('.cl-eixo-resumo');
      if (resumo) resumo.textContent = qtd + (qtd === 1 ? ' ação · ' : ' ações · ') + moedaCurta(valor);
      grupo.querySelectorAll('.cl-eixo-prazo').forEach(function (span) {
        var chave = span.dataset.prazo;
        if (!chave) return;
        span.style.display = pz[chave] ? '' : 'none';
        span.textContent = '● ' + pz[chave] + ' ' + span.dataset.rotulo;
      });
      totalQtd += qtd; totalValor += valor;
      Object.keys(cont).forEach(function (k) { cont[k] += pz[k]; });
      // card do executor (fora do grupo): mesmos números recalculados
      var exec = grupo.id && root.querySelector('.cl-exec[data-alvo="' + grupo.id + '"]');
      if (exec) {
        exec.classList.toggle('cl-filtrado', qtd === 0);
        var q = exec.querySelector('.cl-exec-qtd'), r = exec.querySelector('.cl-exec-qtd-rot'),
            v = exec.querySelector('.cl-exec-valor');
        if (q) q.textContent = qtd;
        if (r) r.textContent = qtd === 1 ? 'ação' : 'ações';
        if (v) v.textContent = moedaCurta(valor);
        exec.querySelectorAll('.cl-exec-barra i').forEach(function (seg) {
          var n = pz[seg.dataset.prazo] || 0;
          seg.style.flex = String(n); seg.style.display = n ? '' : 'none';
        });
        exec.querySelectorAll('.cl-eixo-prazo').forEach(function (span) {
          var chave = span.dataset.prazo;
          if (!chave) return;
          span.style.display = pz[chave] ? '' : 'none';
          span.textContent = '● ' + pz[chave] + ' ' + span.dataset.rotulo;
        });
      }
    });
    var el;
    if ((el = porId(root, 'cl-kpi-qtd'))) el.textContent = totalQtd;
    if ((el = porId(root, 'cl-kpi-valor'))) el.textContent = moedaCurta(totalValor) + ' em investimento';
    if ((el = porId(root, 'cl-kpi-vencida'))) el.textContent = cont.vencida;
    if ((el = porId(root, 'cl-kpi-proxima'))) el.textContent = cont.proxima;
    var vazio = porId(root, 'cl-sem-resultado');
    if (vazio) vazio.style.display = totalQtd === 0 ? '' : 'none';
  }

  // clique no card do executor: abre/fecha o grupo de cards das ações
  window.clAlternarExecutor = function (card) {
    // busca dentro do slide: cada gestão tem a sua página com os mesmos ids
    var alvo = (card.closest('.slide') || document).querySelector('[id="' + card.dataset.alvo + '"]');
    if (!alvo) return;
    var abrir = alvo.classList.contains('oculto');
    alvo.classList.toggle('oculto', !abrir);
    card.classList.toggle('ativo', abrir);
    var btn = card.querySelector('.cl-exec-btn');
    if (btn) btn.textContent = abrir ? '–' : '+';
    card.title = abrir ? 'Ocultar as ações do executor' : 'Ver as ações do executor';
  };

  window.clAlternarFase = function (botao) {
    var root = botao.closest('.slide') || document;
    var fasesMarcadas = fasesDe(root);
    var fase = botao.dataset.fase;
    if (fasesMarcadas.has(fase)) fasesMarcadas.delete(fase); else fasesMarcadas.add(fase);
    botao.classList.toggle('ativo', fasesMarcadas.has(fase));
    aplicarFiltro(root);
  };
  window.clLimparFases = function (botao) {
    var root = (botao && botao.closest('.slide')) || document;
    fasesDe(root).clear();
    root.querySelectorAll('.cl-filtro-btn').forEach(function (b) { b.classList.remove('ativo'); });
    aplicarFiltro(root);
  };

  // ---- janela da ficha ----
  var fundo = document.getElementById('cl-ficha-fundo');
  // fora dos slides: o carrossel pode transformar/recortar o slide
  if (fundo) document.body.appendChild(fundo);

  function esc(t) {
    var d = document.createElement('div');
    d.textContent = t == null ? '' : String(t);
    // aspas também: há valores usados dentro de href="..." (innerHTML não as escapa)
    return d.innerHTML.replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function abrirFicha(indice) {
    var linha = DADOS_CL.fichas[indice] || [], f = {};
    (DADOS_CL.campos || []).forEach(function (k, i) { f[k] = linha[i]; });
    // Identidade visual dos cards na ficha (pedido do usuário em 22/11/2026,
    // ver JS_FICHA_VISUAL em "CGAPE - BALANÇO PAC.py"): cabeçalho = card da
    // ação, PRAZOS em linha do tempo e LINKS em QR Code (já embutidos em
    // DADOS_CL.qr). Identificação e Avanço da Obra saem das seções.
    var FV = window.FichaVisual;
    var alertas = f._campos_alerta || [];
    document.getElementById('cl-ficha-titulo').textContent = FV ? 'Ficha Cadastral' : (f.objeto || 'Ação');
    document.getElementById('cl-ficha-sub').textContent = FV ? '' :
      [f.item ? 'Item ' + f.item : '', f.municipio, f.executor].filter(Boolean).join(' · ');
    var html = FV ? FV.cabecalho(f) : '';
    // PRAZOS (linha do tempo) logo abaixo do cabeçalho com o velocímetro do
    // avanço — pedido do usuário em 22/11/2026
    var secoesFicha = DADOS_CL.secoes;
    // ACOMPANHAMENTO logo abaixo de PRAZOS (pedido do usuário em 09/12/2026)
    if (FV) {
      var temChave = function (k) { return function (s) { return s.campos.some(function (c) { return c[0] === k; }); }; };
      var ehPrazos = temChave('aviso_licitacao'), ehAcomp = temChave('providencias');
      secoesFicha = secoesFicha.filter(ehPrazos).concat(secoesFicha.filter(ehAcomp),
        secoesFicha.filter(function (s) { return !ehPrazos(s) && !ehAcomp(s); }));
    }
    secoesFicha.forEach(function (s) {
      var chaves = s.campos.map(function (c) { return c[0]; });
      if (FV && chaves.indexOf('objeto') !== -1) return;
      if (FV && chaves.indexOf('aviso_licitacao') !== -1) {
        html += '<div class="cl-ficha-secao"><div class="cl-ficha-secao-titulo">' + esc(s.titulo)
          + (FV.resumoTempo ? FV.resumoTempo(f) : '') + '</div>'
          + FV.linhaDoTempo(f, alertas) + '</div>';
        return;
      }
      if (FV && chaves.indexOf('link_localizacao') !== -1) {
        html += '<div class="cl-ficha-secao"><div class="cl-ficha-secao-titulo">' + esc(s.titulo) + '</div>'
          + FV.links(f, s.campos, DADOS_CL.qr || {}, alertas) + '</div>';
        return;
      }
      // Avanço, Fase e Status já estão no cabeçalho (card) — fora da
      // SITUAÇÃO (Fase/Status: pedido do usuário em 09/12/2026)
      if (FV) s = { titulo: s.titulo, largo: s.largo, campos: s.campos.filter(function (c) {
        return ['avanco', 'fase', 'status'].indexOf(c[0]) === -1; }) };
      html += '<div class="cl-ficha-secao"><div class="cl-ficha-secao-titulo">' + esc(s.titulo) + '</div>'
        + '<div class="cl-ficha-campos' + (s.largo ? ' largo' : '') + '">';
      s.campos.forEach(function (c) {
        var v = f[c[0]];
        var conteudo;
        if (!v) conteudo = '<div class="cl-ficha-valor vazio">-</div>';
        else if (/^https?:\/\//i.test(v)) conteudo = '<div class="cl-ficha-valor"><a href="' + esc(v)
          + '" target="_blank" rel="noopener">' + esc(v) + '</a></div>';
        else conteudo = '<div class="cl-ficha-valor">' + esc(v) + '</div>';
        html += '<div><div class="cl-ficha-rotulo">' + esc(c[1]) + '</div>' + conteudo + '</div>';
      });
      html += '</div></div>';
    });
    document.getElementById('cl-ficha-corpo').innerHTML = html;
    fundo.classList.add('aberta');
    // depois de exibir: em elemento oculto o scrollTop não vale
    document.getElementById('cl-ficha-corpo').scrollTop = 0;
  }

  window.clFecharFicha = function () { if (fundo) fundo.classList.remove('aberta'); };
  window.clAbrirFicha = abrirFicha;

  // Qualquer card com data-ficha abre a mesma janela — além dos cards de
  // Cláusulas Suspensivas (.cl-card), os de Execução do Objeto
  // (.entrega-card) também usam — pedido do usuário em 11/11/2026.
  document.querySelectorAll('[data-ficha]').forEach(function (card) {
    card.addEventListener('click', function () { abrirFicha(+card.dataset.ficha); });
    card.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); abrirFicha(+card.dataset.ficha); }
    });
  });
  // Esc fecha a janela antes de qualquer outro atalho do carrossel
  document.addEventListener('keydown', function (e) {
    if (fundo && fundo.classList.contains('aberta')) {
      if (e.key === 'Escape') clFecharFicha();
      e.stopImmediatePropagation();
    }
  }, true);
})();
"""


def gerar_html_bytes(df, filtros=None, secoes=None, filtros_mon=None, partes_prazos=None):
    # Mesmo padrão de gerar_pptx_bytes: monta tudo em memória, sem tocar o
    # disco — usado pelo botão "ANÁLISE FINANCEIRA (HTML)" do painel.
    # filtros_mon: filtros do overlay de Monitoramento (ver
    # montar_html_apresentacao) — pedido do usuário em 15/11/2026.
    html_texto = montar_html_apresentacao(df, filtros, secoes, filtros_mon, partes_prazos)
    return html_texto.encode("utf-8")


# ---------------------------------------------------------------------------
# Catálogo de slides, na ordem do deck — alimenta a janela de seleção do painel
# (mesma do relatório gerencial; "layout" escolhe o desenho da miniatura).
# ---------------------------------------------------------------------------
SLIDES_APRESENTACAO = [
    # Capa em HTML (só no HTML, abre a apresentação) — substituiu a imagem
    # 1.png do Canva a pedido do usuário em 23/11/2026 (ver _html_capa).
    {"chave": "CAPA", "titulo": "Capa", "layout": "texto"},
    # Bloco "Quem somos / Como trabalhamos" logo depois da capa (pedido do
    # usuário em 11/11/2026).
    {"chave": "ORGANOGRAMA", "titulo": "Organograma da CGAPE", "layout": "cards_tabela"},
    {"chave": "FLUXO_TRABALHO", "titulo": "Fluxo de Trabalho", "layout": "texto"},
    # Visão Geral do dash, só no HTML (ver SLIDES_SO_NO_HTML e
    # _html_visao_geral_dash) — pedido do usuário em 18/11/2026.
    {"chave": "VISAO_DASH", "titulo": "Visão Geral", "layout": "cards_tabela"},
    {"chave": "PANORAMA", "titulo": "Panorama da Carteira", "layout": "cards_tabela"},
    {"chave": "VISAO_GERAL", "titulo": "Visão Geral da Carteira", "layout": "cards_tabela"},
    {"chave": "COMP_ORIGEM", "titulo": "Composição por Origem do Recurso", "layout": "barras"},
    {"chave": "COMP_FASE", "titulo": "Composição por Fase", "layout": "barras"},
    {"chave": "STATUS_FASE", "titulo": "Status por Fase e Origem do Recurso", "layout": "barras"},
    {"chave": "EIXO_FONTE", "titulo": "Investimento por Eixo e Fonte", "layout": "barras"},
    {"chave": "FONTE_EIXO", "titulo": "Investimento por Fonte e Eixo", "layout": "barras"},
    {"chave": "EXECUCAO", "titulo": "Execução do T.C. Firmado, por Fonte", "layout": "barras"},
    {"chave": "A_CONTRATAR", "titulo": "Recursos com T.C. Não Firmado", "layout": "barras"},
    # Possibilidades de entrega das obras em Execução do Objeto, por
    # semestre — pedido do usuário em 11/11/2026. Cards no HTML, tabela por
    # semestre no PPTX (ver ENTREGAS_EXECUCAO no desenhar/por_chave).
    {"chave": "ENTREGAS_EXECUCAO", "titulo": "Execução do Objeto — Possibilidades de Entrega",
     "layout": "cards_tabela"},
    {"chave": "CLAUSULAS", "titulo": "Cláusulas Suspensivas", "layout": "cards_tabela"},
    {"chave": "TABELA_RESUMO", "titulo": "Tabela-Resumo por Fonte", "layout": "tabela"},
    {"chave": "QUADRO_FASE", "titulo": "Quadro Resumo de Investimentos por Fase", "layout": "tabela"},
    {"chave": "DETALHE_EIXO", "titulo": "Detalhe por Eixo do PAC", "layout": "tabela"},
    {"chave": "MAIORES_ACOES", "titulo": "Maiores Ações com T.C. Não Firmado", "layout": "tabela"},
    {"chave": "PENDENCIAS", "titulo": "Pendências que Condicionam a Contratação", "layout": "cards_tabela"},
    {"chave": "SINTESE", "titulo": "Síntese e Pleito", "layout": "texto"},
    # "Ações em Monitoramento" (resumo_acoes.py) incorporada como mais uma
    # página, só no HTML (ver SLIDES_SO_NO_HTML) — base e filtros totalmente
    # à parte dos do PAC, por isso fica no fim do catálogo, já marcada por
    # padrão (o usuário pode reordenar/intercalar à vontade). Uma página só,
    # com rolagem (cards + gráfico dos 30 maiores + cartões + quadros
    # juntos, igual à página autônoma), não um grupo de 4 — pedido do
    # usuário em 15/11/2026.
    {"chave": "MON_ACOES", "titulo": "Ações em Monitoramento", "layout": "cards_tabela"},
    # Controle de Prazos, só no HTML e só para quem tem essa seção liberada
    # — pedido do usuário em 15/12/2026.
    {"chave": "PRAZOS", "titulo": "Controle de Prazos", "layout": "cards_tabela"},
]

# Removidas da apresentação (HTML e PPTX) a pedido do usuário em 10/11/2026.
# As funções de desenho continuam no arquivo: para trazer alguma de volta,
# basta tirar a chave deste conjunto.
SLIDES_REMOVIDOS = {"COMP_ORIGEM", "STATUS_FASE", "EIXO_FONTE", "FONTE_EIXO", "EXECUCAO", "A_CONTRATAR"}
SLIDES_APRESENTACAO = [s for s in SLIDES_APRESENTACAO if s["chave"] not in SLIDES_REMOVIDOS]


# Chaves que só existem como slide/página no PPTX — no HTML, VISAO_GERAL e
# COMP_FASE foram mescladas na página do Panorama e as demais saíram da
# apresentação — pedido do usuário em 08/11/2026.
# Organograma e Fluxo de Trabalho saíram do HTML em 15/12/2026 (continuam no PPTX).
SLIDES_INSTITUCIONAIS_SO_PPTX = {"ORGANOGRAMA", "FLUXO_TRABALHO"}
SLIDES_OCULTOS_NO_HTML = SLIDES_INSTITUCIONAIS_SO_PPTX | {"VISAO_GERAL", "COMP_FASE", "TABELA_RESUMO", "QUADRO_FASE", "DETALHE_EIXO",
                          "MAIORES_ACOES", "PENDENCIAS", "SINTESE"}
# E o contrário: seções que só existem no HTML (cards de cláusula suspensiva,
# pedido do usuário em 10/11/2026; e o Monitoramento, pedido do usuário em
# 15/11/2026) — não entram no PPTX nem no seu catálogo.
SLIDES_SO_NO_HTML = {"CAPA", "CLAUSULAS", "VISAO_DASH", "PRAZOS"} | CHAVES_MONITORAMENTO


def _paginas_por_chave(m):
    return {"CLAUSULAS": 0, "VISAO_DASH": 0,
            "COMP_FASE": len(_paginas_composicao_fase(m)),
            "EIXO_FONTE": len(_paginar_grupos(_grupos_eixo_fonte(m))),
            "FONTE_EIXO": len(_paginar_grupos(_grupos_fonte_eixo(m))),
            "ENTREGAS_EXECUCAO": len(_paginas_entregas_execucao(m))}


def _paginas_por_chave_html(m):
    # VISAO_GERAL e COMP_FASE foram incorporadas à página do PANORAMA, e
    # TABELA_RESUMO/QUADRO_FASE/DETALHE_EIXO/MAIORES_ACOES/PENDENCIAS/SINTESE
    # saíram do HTML (pedido do usuário em 08/11/2026) — nenhuma dessas
    # ocupa página própria no HTML; todas continuam existindo como slides
    # do PPTX. ENTREGAS_EXECUCAO é várias páginas só no PPTX (tabela
    # paginada) — no HTML é 1 página contínua, com cards e rolagem.
    return dict(_paginas_por_chave(m), **{chave: 0 for chave in SLIDES_OCULTOS_NO_HTML},
                **{chave: 1 for chave in SLIDES_SO_NO_HTML}, ENTREGAS_EXECUCAO=1)


def _preparar_plano(m, secoes, contagem_paginas=None, manter_ordem=False, chaves_validas=None):
    # Decide quais slides entram e em que ordem, e guarda em m a numeração,
    # usada nas remissões e nos rodapés.
    # manter_ordem=False (PPTX e HTML sem o painel novo): None/vazio = todos,
    # na ordem fixa do catálogo; chave desconhecida é ignorada.
    # manter_ordem=True (HTML, pedido do usuário em 08/11/2026): respeita a
    # ordem de `secoes` tal como veio (o painel de seleção agora deixa
    # reordenar os cartões, inclusive intercalando a apresentação Canva, que
    # não existe no catálogo do PPTX) — por isso precisa de `chaves_validas`
    # própria em vez de só olhar SLIDES_APRESENTACAO.
    if manter_ordem:
        validas = chaves_validas if chaves_validas is not None else {s["chave"] for s in SLIDES_APRESENTACAO}
        vistas = set()
        escolhidas = []
        for chave in (secoes or []):
            if chave in validas and chave not in vistas:
                escolhidas.append(chave)
                vistas.add(chave)
        # O "nada escolhido = tudo" também respeita `chaves_validas` — sem
        # isto, uma chave inválida nesse momento (ex.: MON_* sem a planilha
        # do Monitoramento disponível) voltaria à força nesse padrão, já
        # que SLIDES_APRESENTACAO sozinho não sabe dessa indisponibilidade
        # — bug encontrado na validação em 15/11/2026.
        escolhidas = escolhidas or [s["chave"] for s in SLIDES_APRESENTACAO if s["chave"] in validas]
    else:
        pedidas = set(secoes or [])
        escolhidas = [s["chave"] for s in SLIDES_APRESENTACAO if s["chave"] in pedidas]
        escolhidas = escolhidas or [s["chave"] for s in SLIDES_APRESENTACAO]
    paginas = contagem_paginas if contagem_paginas is not None else _paginas_por_chave(m)
    m["num_slide"], proximo = {}, 1
    for chave in escolhidas:
        m["num_slide"][chave] = proximo
        proximo += paginas.get(chave, 1)
    m["total_slides"] = proximo - 1
    return escolhidas


def _modulo_resumo_acoes():
    # "Ações em Monitoramento" (resumo_acoes.py), incorporada como páginas
    # MON_* da Apresentação CGAPE — mesmo padrão de import adiado +
    # configurar(pac) usado pra este próprio módulo em "CGAPE - BALANÇO
    # PAC.py" (_modulo_apresentacao) — pedido do usuário em 15/11/2026.
    import resumo_acoes
    resumo_acoes.configurar(pac)
    return resumo_acoes


def _resumo_acoes_disponivel():
    # True só quando a planilha "Ações do Cronograma" existe — sem ela, as
    # páginas MON_* nem aparecem no catálogo (pedido do usuário em
    # 15/11/2026: "não pode quebrar a apresentação do PAC").
    try:
        return bool(_modulo_resumo_acoes().caminho_planilha())
    except Exception:
        return False


def listar_slides(df, formato=None, tem_prazos=False):
    # tem_prazos: a sessão tem o Controle de Prazos liberado.
    # "Visão Geral da Carteira" e "Composição por Fase" foram mescladas no
    # Panorama, e as páginas de tabela/listas que seguem (Tabela-Resumo,
    # Quadro Resumo por Fase, Detalhe por Eixo, Maiores Ações, Pendências,
    # Síntese) saíram do HTML — ambas só valem pro HTML, no PPTX tudo
    # continua existindo como slide próprio. Somem do catálogo só quando o
    # painel pede a lista pra montar o HTML, porque marcar/desmarcar essas
    # opções não teria efeito nenhum nesse formato — pedido do usuário em
    # 08/11/2026.
    m = calcular_metricas(df)
    paginas = _paginas_por_chave_html(m) if formato == "html" else _paginas_por_chave(m)
    tem_monitoramento = formato == "html" and _resumo_acoes_disponivel()
    catalogo = [s for s in SLIDES_APRESENTACAO
                if not (formato == "html" and s["chave"] in SLIDES_OCULTOS_NO_HTML)
                and not (formato != "html" and s["chave"] in SLIDES_SO_NO_HTML)
                and not (s["chave"] in CHAVES_MONITORAMENTO and not tem_monitoramento)
                and not (s["chave"] == "PRAZOS" and not tem_prazos)]
    if formato == "html":
        # Uma página do catálogo por imagem do Canva disponível em
        # PASTA_SLIDES_CANVA — só existe no HTML (não dá pra desenhar numa
        # slide de PowerPoint algo que não faz parte do painel). Entram no
        # fim da lista por padrão, mas o painel deixa reordenar pra
        # intercalar com as seções do dash — pedido do usuário em
        # 08/11/2026.
        canva = [{"chave": _chave_canva(numero), "titulo": _titulo_canva(numero, nome),
                  "layout": "texto"} for numero, nome in _paginas_canva_disponiveis()]
        # A capa agora é o slide CAPA (HTML, primeiro do catálogo) — a antiga
        # página 1 do Canva foi apagada em 23/11/2026; se voltar a existir
        # uma imagem "1", ela entra junto das demais, na ordem do número.
        catalogo = catalogo + canva
    return [dict(s, paginas=paginas.get(s["chave"], 1),
                 marcada=s["chave"] not in {_chave_canva(n) for n in PAGINAS_CANVA_SUBSTITUIDAS})
            for s in catalogo]


# Páginas do Canva que viraram slides próprios (Organograma = 2, Fluxo = 3).
PAGINAS_CANVA_SUBSTITUIDAS = {2, 3}


# ---------------------------------------------------------------------------
# API pública — usada tanto pelo botão do painel quanto pelo main() abaixo.
# Exige que configurar(pac) já tenha sido chamado antes.
# ---------------------------------------------------------------------------
def montar_apresentacao(df, filtros=None, secoes=None):
    m = calcular_metricas(df)
    escolhidas = _preparar_plano(m, secoes)

    prs = Presentation()
    prs._recorte_pac = descrever_filtros(filtros)  # lido por novo_slide (rodapé)
    prs._pagina_atual, prs._total_paginas = 0, m["total_slides"]  # idem (numeração)
    prs.slide_width = pol(LARGURA_IN)
    prs.slide_height = pol(ALTURA_IN)

    desenhar = {"ORGANOGRAMA": slide_organograma, "FLUXO_TRABALHO": slide_fluxo_trabalho,
                "PANORAMA": slide_1_panorama, "VISAO_GERAL": slide_visao_geral, "COMP_ORIGEM": slide_2_composicao_origem,
                "COMP_FASE": slide_composicao_fase, "STATUS_FASE": slide_status_fase_origem,
                "EIXO_FONTE": slide_eixo_fonte, "FONTE_EIXO": slide_fonte_eixo,
                "EXECUCAO": slide_3_execucao_contratado, "A_CONTRATAR": slide_4_a_contratar,
                "ENTREGAS_EXECUCAO": slide_entregas_execucao,
                "TABELA_RESUMO": slide_5_tabela_resumo_fonte, "QUADRO_FASE": slide_quadro_resumo_fase,
                "DETALHE_EIXO": slide_6_por_eixo,
                "MAIORES_ACOES": slide_7_top10, "PENDENCIAS": slide_8_pendencias, "SINTESE": slide_9_sintese}
    # Indicação de progresso (30/12/2026): um passo por slide + salvar.
    a_desenhar = [c for c in escolhidas if c in desenhar]
    titulos = {s["chave"]: s["titulo"] for s in SLIDES_APRESENTACAO}
    progresso.definir_total(len(a_desenhar) + 1)
    for chave in escolhidas:
        if chave in desenhar:  # seções só do HTML (SLIDES_SO_NO_HTML) não têm slide
            progresso.etapa("Slide: " + titulos.get(chave, chave))
            desenhar[chave](prs, m)

    return prs, m


def gerar_pptx_bytes(df, filtros=None, secoes=None):
    # Usado pelo botão "ANÁLISE FINANCEIRA (PPTX)" do painel (ver
    # _construir_pptx_analise_financeira_bytes em "CGAPE - BALANÇO PAC.py") —
    # monta tudo em memória, sem tocar o disco, igual ao padrão já usado para
    # o PDF (_api_gerar_pdf_bytes).
    import io
    prs, m = montar_apresentacao(df, filtros, secoes)
    progresso.etapa("Salvando o arquivo")
    buffer = io.BytesIO()
    prs.save(buffer)
    return buffer.getvalue(), m


# ---------------------------------------------------------------------------
# main — só usado no modo linha de comando ("python gerar_pptx_pac.py"),
# fora do painel. Faz o próprio bootstrap (recarrega a base do zero, mesma
# técnica do servidor_web.py) porque não há nenhum módulo já carregado pra
# reaproveitar nesse caso.
# ---------------------------------------------------------------------------
def main():
    if pac is None:
        os.environ.setdefault("PAC_WEB_MODE", "1")
        sys.path.insert(0, PASTA_BASE)
        caminho_script_original = os.path.join(PASTA_BASE, "CGAPE - BALANÇO PAC.py")
        spec = importlib.util.spec_from_file_location("cgape_balanco_pac", caminho_script_original)
        modulo = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = modulo
        spec.loader.exec_module(modulo)
        configurar(modulo)

    prs, m = montar_apresentacao(pac.df_original)

    caminho_pptx = os.path.join(PASTA_BASE, "APRESENTACAO CGAPE.pptx")
    prs.save(caminho_pptx)
    print("PPTX gerado:", caminho_pptx)

    caminho_xlsx = os.path.join(PASTA_BASE, "APOIO APRESENTACAO CGAPE.xlsx")
    gerar_xlsx_apoio(m, caminho_xlsx)
    print("XLSX de apoio gerado:", caminho_xlsx)

    caminho_html = os.path.join(PASTA_BASE, "APRESENTACAO CGAPE.html")
    with open(caminho_html, "w", encoding="utf-8") as f:
        f.write(montar_html_apresentacao(pac.df_original))
    print("HTML gerado:", caminho_html)


if __name__ == "__main__":
    main()

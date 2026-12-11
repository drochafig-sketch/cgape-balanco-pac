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
"""

import importlib.util
import os
import sys

# Precisa ser definida ANTES de importar o arquivo original: ele lê
# PAC_WEB_MODE == "1" uma única vez, na primeira linha executada do módulo,
# pra decidir se pode chamar os.startfile() (só faz sentido numa máquina
# desktop) ou mostrar diálogos do tkinter em erros fatais de inicialização.
os.environ.setdefault("PAC_WEB_MODE", "1")

from flask import Flask, Response, jsonify, request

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

app = Flask(__name__)
# Sessão do login (acesso.py, 25/11/2026): cookie assinado. Sem
# CGAPE_SECRET_KEY no ambiente, uma chave aleatória por processo (um
# reinício do servidor pede o login de novo).
app.secret_key = os.environ.get("CGAPE_SECRET_KEY") or os.urandom(32)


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


def _argumentos_da_requisicao():
    # O JS do painel sempre manda a lista de argumentos como um array JSON
    # no corpo do POST (ver chamarAPI/baixarPDF no HTML) — corresponde 1:1
    # aos argumentos posicionais que cada método de APIFiltros já recebia
    # no modo desktop.
    corpo = request.get_json(force=True, silent=True)
    return corpo if isinstance(corpo, list) else []


def _rota_json(funcao):
    # Empacota uma função _api_* (já devolve um dict JSON-serializável, com
    # seu próprio try/except interno) como uma rota Flask. O try/except
    # aqui é só uma rede de segurança extra para erros de transporte (JSON
    # inválido no corpo, por exemplo) que a função em si nunca veria.
    def rota():
        try:
            resultado = funcao(*_argumentos_da_requisicao())
        except Exception as erro:
            return jsonify({"ok": False, "erro": str(erro)}), 500
        return jsonify(resultado)

    rota.__name__ = f"rota_{funcao.__name__}"
    return rota


def _rota_binario(funcao, mimetype, disposicao="inline"):
    # Mesma ideia de _rota_json, mas para operações que geram um arquivo
    # binário pronto pra baixar/abrir (PDF, PPTX): quando dá certo, a
    # resposta É o arquivo (Content-Type do mimetype pedido + Content-
    # Disposition com o nome sugerido) — quando não, volta um JSON
    # {"ok": False, ...} normal, no mesmo formato de sempre. Do lado do JS,
    # baixarArquivoBinario() (ver baixarPDF/baixarPPTX) decide o que fazer
    # olhando o Content-Type da resposta.
    def rota():
        try:
            resultado = funcao(*_argumentos_da_requisicao())
        except Exception as erro:
            return jsonify({"ok": False, "erro": str(erro)}), 500

        if not resultado.get("ok"):
            return jsonify(resultado)

        resposta = Response(resultado["conteudo"], mimetype=mimetype)
        nome_arquivo = resultado.get("nome_arquivo", "arquivo")
        resposta.headers["Content-Disposition"] = f'{disposicao}; filename="{nome_arquivo}"'
        return resposta

    rota.__name__ = f"rota_{funcao.__name__}"
    return rota


def _rota_pdf(funcao):
    return _rota_binario(funcao, "application/pdf")


# Uma rota por método que a ponte APIFiltros já expunha no desktop (mesmos
# nomes — o JS do painel chama "/api/<nome do método>" sem precisar saber
# a diferença). compartilhar_whatsapp e fechar_por_inatividade ficaram só
# no lado do JS (ver montar_html_painel): são operações puramente de
# navegador (abrir link, criar um Blob local), sem contrapartida útil num
# servidor.
app.add_url_rule(
    "/api/pre_visualizar", view_func=_rota_json(pac._api_pre_visualizar), methods=["POST"]
)
app.add_url_rule(
    "/api/tabela_dash_xlsx", view_func=_rota_json(pac._api_tabela_dash_xlsx), methods=["POST"]
)
app.add_url_rule(
    "/api/cards_acoes", view_func=_rota_json(pac._api_cards_acoes), methods=["POST"]
)
app.add_url_rule(
    "/api/cards_panorama", view_func=_rota_json(pac._api_cards_panorama), methods=["POST"]
)
# Grade de filtros do MONITORAMENTO (#grade-mon, relatorio_monitoramento.py)
# — faltava aqui (só os métodos da família "resumo_acoes_*" abaixo estavam
# registrados); sem ela, a grade do MONITORAMENTO nunca carrega no modo web
# (nem no Render, nem no dev server) — corrigido a pedido do usuário em
# 20/11/2026, ao testar a chave PAC | MONITORAMENTO no navegador.
app.add_url_rule(
    "/api/mon_dados_painel", view_func=_rota_json(pac._api_mon_dados_painel), methods=["POST"]
)
# Janela "Resumo das ações prioritárias e PAC" do dash (resumo_acoes.py).
for _nome_ra in ("resumo_acoes", "resumo_acoes_base", "resumo_acoes_pptx",
                 "resumo_acoes_xlsx", "resumo_acoes_html", "resumo_acoes_atualizar_conder",
                 "resumo_acoes_qualidade_secretaria", "resumo_acoes_abrir_de_para",
                 "resumo_acoes_mapa", "resumo_acoes_cards", "resumo_acoes_codigos_do_recorte",
                 "resumo_acoes_ficha", "resumo_acoes_top30_html"):
    app.add_url_rule("/api/" + _nome_ra, endpoint="api_" + _nome_ra,
                     view_func=_rota_json(getattr(pac, "_api_" + _nome_ra)),
                     methods=["POST"])
for _nome_prz in ("prazos_dados", "prazos_assinatura", "login", "acesso_livre", "sair",
                  "trocar_senha",   # gestão de senhas (27/11/2026)
                  # cadastro do Controle de Prazos no sistema (25/11/2026)
                  "prazos_salvar", "prazos_excluir",
                  # Diário Oficial (DOE, doe_monitor.py) — 26/11/2026
                  "doe_dados", "doe_atualizar",
                  # Painel de Gestão do Administrador (painel_admin.py) — 11/12/2026
                  "admin_dados", "admin_criar_usuario", "admin_alterar_usuario",
                  "admin_redefinir_senha", "admin_desbloquear", "admin_excluir_usuario",
                  "admin_salvar_politicas"):
    app.add_url_rule("/api/" + _nome_prz, endpoint="api_" + _nome_prz,
                     view_func=_rota_json(getattr(pac, "_api_" + _nome_prz)),
                     methods=["POST"])
app.add_url_rule(
    "/api/admin_relatorio_html",
    view_func=_rota_binario(pac._api_admin_relatorio_html, "text/html", disposicao="attachment"),
    methods=["POST"],
)
app.add_url_rule(
    "/api/admin_relatorio_xlsx",
    view_func=_rota_binario(
        pac._api_admin_relatorio_xlsx,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disposicao="attachment",
    ),
    methods=["POST"],
)
app.add_url_rule(
    "/api/prazos_exportar_excel",
    view_func=_rota_binario(pac._api_prazos_exportar_excel,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            disposicao="attachment"),
    methods=["POST"],
)


# GERAR RELATÓRIO do Controle de Prazos (26/11/2026): o tipo do arquivo
# (HTML/PDF/PPTX) depende do formato pedido, então vem na própria resposta.
def rota_prazos_relatorio():
    try:
        resultado = pac._api_prazos_relatorio(*_argumentos_da_requisicao())
    except Exception as erro:
        return jsonify({"ok": False, "erro": str(erro)}), 500
    if not resultado.get("ok"):
        return jsonify(resultado)
    resposta = Response(resultado["conteudo"], mimetype=resultado.get("mimetype") or "application/octet-stream")
    resposta.headers["Content-Disposition"] = f'attachment; filename="{resultado.get("nome_arquivo", "relatorio")}"'
    return resposta


app.add_url_rule("/api/prazos_relatorio", view_func=rota_prazos_relatorio, methods=["POST"])
app.add_url_rule(
    "/api/iniciar_geracao", view_func=_rota_json(pac._api_iniciar_geracao), methods=["POST"]
)
app.add_url_rule(
    "/api/aviso_qualidade", view_func=_rota_json(pac._api_aviso_qualidade), methods=["POST"]
)
app.add_url_rule(
    "/api/listar_paginas_relatorio",
    view_func=_rota_json(pac._api_listar_paginas_relatorio),
    methods=["POST"],
)
app.add_url_rule(
    "/api/buscar_ficha_acao", view_func=_rota_json(pac._api_buscar_ficha_acao), methods=["POST"]
)
app.add_url_rule(
    "/api/buscar_ficha_por_item",
    view_func=_rota_json(pac._api_buscar_ficha_por_item),
    methods=["POST"],
)
# QR Codes dos links da Ficha Cadastral (pedido do usuário em 22/11/2026)
app.add_url_rule(
    "/api/qr_links", view_func=_rota_json(pac._api_qr_links), methods=["POST"]
)
app.add_url_rule(
    "/api/escolher_local_e_gerar",
    view_func=_rota_pdf(pac._api_gerar_pdf_bytes),
    methods=["POST"],
)
app.add_url_rule(
    "/api/listar_slides_apresentacao",
    view_func=_rota_json(pac._api_listar_slides_apresentacao),
    methods=["POST"],
)
app.add_url_rule(
    "/api/gerar_pptx_analise_financeira",
    view_func=_rota_binario(
        pac._api_gerar_pptx_analise_financeira_bytes,
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        disposicao="attachment",
    ),
    methods=["POST"],
)
app.add_url_rule(
    "/api/visualizar_html_analise_financeira",
    view_func=_rota_binario(pac._api_gerar_html_analise_financeira_bytes, "text/html"),
    methods=["POST"],
)
app.add_url_rule(
    "/api/exportar_ficha_pdf",
    view_func=_rota_pdf(pac._api_exportar_ficha_pdf_bytes),
    methods=["POST"],
)


@app.route("/saude")
def saude():
    # Endpoint simples para checagem de "o servidor está de pé e a planilha
    # carregou" — útil pra healthcheck do Render e pra depuração manual.
    return jsonify(
        {
            "ok": True,
            "linhas_carregadas": int(len(pac.df_original)),
            "atualizado_em": pac.ultima_atualizacao.isoformat(),
        }
    )


if __name__ == "__main__":
    # Uso local (desenvolvimento/teste) — em produção quem sobe o app é o
    # gunicorn (ver render.yaml: "gunicorn servidor_web:app"), não este
    # bloco.
    porta = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=porta, debug=False)

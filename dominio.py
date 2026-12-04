"""Nomes das colunas da planilha PAC e ordem das fases — num lugar só
(revisão de 04/12/2026; antes ficavam no meio do arquivo principal).

Os nomes vêm da planilha com acento removido, espaços simples e em
maiúsculas (ver a normalização do cabeçalho no ETL). ATENÇÃO: as colunas de
link (col_link_monitora, col_link_localizacao, col_link_polo) são
RECALCULADAS na carga do arquivo principal pelo nome real do cabeçalho; os
valores aqui são só o ponto de partida.
"""
from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    import pandas as pd

col_eixo = "EIXO"
col_tipo = "TIPO"
col_fase = "FASE"
col_objeto = "OBJETO"
col_descricao = "DESCRICAO"
col_municipio = "MUNICIPIO"
col_status = "STATUS"
col_invest = "INVESTIMENTO TOTAL"
col_fonte = "FONTE DE RECURSO"
col_fonte_financiamento = "FONTE DE FINANCIAMENTO"
col_orgao = "SECRETARIA/ ORGAO"
col_executor = "ORGAO EXECUTOR"
col_tc = "Nº DO TERMO DE COMP. (TC) / CT FINANCIAMENTO"
col_prazo = "PRAZO DE CONCLUSAO DA FASE"
col_avanco = "AVANCO DA OBRA (%)"
col_vigencia = "VIGENCIA"
col_prazo_atual = "PREVISAO DE CONCLUSAO ATUAL"
col_clausula_suspensiva = "CLAUSULA SUSPENSIVA"
col_item = "ITEM"
col_financiamento = "FINANCIAMENTO"

# Colunas exclusivas da Ficha Cadastral (janela de detalhe de uma única
# ação) — além das que o relatório já usa. Acesso sempre defensivo (via
# .get() com "" de reserva) nas funções que leem essas colunas: se algum
# nome aqui não bater 100% com o cabeçalho real da planilha, o campo
# aparece em branco na ficha em vez de travar o programa.
col_pendencia = "PENDENCIAS / TAREFA"
col_providencias = "PROVIDENCIAS (DATAS)"
col_prazo_pendencia = "PRAZO DA PENDENCIA / TAREFA"
col_proximos_passos = "PROXIMOS PASSOS"
col_motivo_clausula_suspensiva = "MOTIVO DA CLAUSULA SUSPENSIVA"
col_link_monitora = "LINK MONITORA"
col_link_localizacao = "LINK LOCALIZACAO"
# Link do polo (coluna LINK_POLO, criada na base em 01/12/2026) — fichas
# cadastrais (painel, PDF, HTML) e tabela de detalhamento do dash
col_link_polo = "LINK_POLO"
col_aviso_licitacao = "AVISO DE LICITACAO"
col_abertura_licitacao = "ABERTURA DE LICITACAO"
col_previsao_contratacao = "PREVISAO DE CONTRATACAO"
col_emissao_os = "EMISSAO DE O.S."
col_conclusao_original = "DATA DE CONCLUSAO ORIGINAL"
col_apoiado = "APOIADO"
col_contrapartida = "CONTRAPARTIDA"
col_complementar = "COMPLEMENTAR"
col_valor_contratado = "VALOR CONTRATADO"
# Colunas novas da planilha (detalham VALOR CONTRATADO por origem, mesma
# ideia das colunas "AJUSTADO" abaixo, só que com o valor já contratado em
# vez do valor previsto/solicitado). Usadas no Controle de Qualidade
# (_campos_alerta_qualidade) e na Ficha Cadastral — são OPCIONAIS
# (planilhas antigas sem elas continuam funcionando normalmente).
col_apoiado_contratado = "APOIADO CONTRATADO"
col_contrapartida_contratado = "CONTRAPARTIDA CONTRATADA"
col_complementar_contratado = "COMPLEMENTAR CONTRATADO"
col_financiamento_contratado = "FINANCIAMENTO CONTRATADO"


def tem_detalhamento_contratado(df: pd.DataFrame) -> bool:
    """True se a planilha tem as 4 colunas de detalhamento do contratado por fonte."""
    # True quando a planilha tem as 4 colunas de detalhamento do contratado
    # por fonte (Apoiado/Contrapartida/Complementar/Financiamento
    # Contratados) — usado em todo lugar que precisa decidir entre mostrar
    # "Valor Contratado" dividido por fonte (CONTRATADO/A CONTRATAR por
    # categoria, ver TONS_FINANCEIRO) ou, em planilhas antigas sem essas
    # colunas, o esquema de sempre (1 segmento neutro pro total contratado).
    return all(
        c in df.columns
        for c in (col_apoiado_contratado, col_financiamento_contratado,
                  col_contrapartida_contratado, col_complementar_contratado)
    )


col_empresa_contratada = "EMPRESA CONTRATADA"
# Cópias do que está na planilha, antes da regra de contratação (ver o ETL)
COLUNAS_CONTRATADO_PLANILHA = {
    coluna: f"_PLANILHA {coluna}"
    for coluna in (
        col_valor_contratado, col_apoiado_contratado, col_contrapartida_contratado,
        col_complementar_contratado, col_financiamento_contratado,
    )
}
col_financiamento_ajustado = "FINANCIAMENTO AJUSTADO"
col_apoiado_ajustado = "APOIADO AJUSTADO"
col_contrapartida_ajustado = "CONTRAPARTIDA AJUSTADO"
col_complementar_ajustado = "COMPLEMENTAR AJUSTADO"


# Ordem e cores padrão das FASES, usadas tanto no gráfico PANORAMA GERAL DAS
# FASES quanto na nova página PANORAMA POR SECRETARIA | EXECUTOR — mantém as
# duas visualizações com a mesma paleta.
ORDEM_FASES = ["SELECIONADA", "LICITAÇÃO",
               "EXECUÇÃO DO OBJETO", "CONCLUÍDA"]

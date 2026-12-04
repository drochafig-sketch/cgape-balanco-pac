"""Datas da planilha PAC: trimestre/semestre da previsão de conclusão,
prazo vencido e formatação (revisão de 04/12/2026; antes ficavam no
arquivo principal). "Hoje" vem sempre de relogio.py (horário da Bahia).
"""
from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any

import pandas as pd

import relogio


def agora_bahia() -> datetime:
    """Agora no horário da Bahia — consultado na hora da chamada, para os
    testes poderem trocar relogio.agora_bahia."""
    return relogio.agora_bahia()


def formatar_prazo(valor: Any) -> str:
    """Data em dd/mm/aa; vazio/NaT vira ""; texto que não é data volta como está."""
    # Datas do corpo do relatório (prazos, emissão de O.S.) em dd/mm/aa —
    # ano com dois dígitos, para ocupar menos largura nas colunas. A data da
    # CAPA e o carimbo de "base atualizada em" continuam com o ano cheio, de
    # propósito: ali o ano completo é informação de registro do documento.
    if pd.isna(valor):
        return ""
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.strftime("%d/%m/%y")
    texto = str(valor).strip()
    if texto == "" or texto.upper() in ("NAN", "NAT"):
        return ""
    return texto


def _extrair_data_alerta(valor: Any) -> date | None:
    """A data (sem hora) de um Timestamp/datetime válido; o resto vira None."""
    if isinstance(valor, (pd.Timestamp, datetime)) and not pd.isna(valor):
        return valor.date()
    return None


def calcular_trimestre(data: Any, hoje: date | None = None) -> str:
    """"1ºTri/26" no ano vigente e no seguinte, só o ano ("2028") nos demais,
    "A definir" sem data."""
    if pd.isna(data) or not isinstance(data, (pd.Timestamp, datetime)):
        return "A definir"
    if hoje is None:
        hoje = agora_bahia()
    # Trimestre a trimestre só no ano vigente e no seguinte — são os que
    # importam pra fiscalização de perto. Datas mais distantes (passadas ou
    # futuras) ficam agrupadas por ano inteiro, senão o eixo do gráfico
    # acumula dezenas de barras minúsculas sem informação útil.
    if data.year in (hoje.year, hoje.year + 1):
        trimestre = (data.month - 1) // 3 + 1
        ano_curto = data.strftime("%y")
        return f"{trimestre}ºTri/{ano_curto}"
    return str(data.year)


def rotulos_prazo_semestre(hoje: date | None = None) -> tuple[str, str, str]:
    """Os 3 rótulos da visão semestral, relativos ao ano de "hoje"."""
    # Visão semestral da Previsão de Conclusão da Fase (chave no card do
    # dash — pedido do usuário em 18/11/2026): até dezembro do ano vigente,
    # 1º semestre do ano seguinte e depois disso junto com "A definir".
    # Relativo ao ano corrente, como calcular_trimestre (em 2026: até
    # dez/2026, 1º sem/2027, após jun/2027).
    ano = (hoje or agora_bahia()).year
    return (f"Até dez/{ano}", f"1º sem/{ano + 1}", f"Após jun/{ano + 1} e a definir")


def calcular_semestre_prazo(data: Any, hoje: date | None = None) -> str:
    """Em qual dos 3 rótulos de rotulos_prazo_semestre a data cai."""
    ate_dez, primeiro_sem, depois = rotulos_prazo_semestre(hoje)
    if pd.isna(data) or not isinstance(data, (pd.Timestamp, datetime)):
        return depois
    ano = (hoje or agora_bahia()).year
    if data.year <= ano:
        return ate_dez
    if data.year == ano + 1 and data.month <= 6:
        return primeiro_sem
    return depois


def ordenar_trimestre(rotulo: Any) -> tuple[int, int]:
    """Chave de ordenação dos rótulos de calcular_trimestre ("A definir" por último)."""
    if rotulo == "A definir":
        return (9999, 9)
    texto = str(rotulo)
    m = re.match(r"(\d)ºTri/(\d+)", texto)
    if m:
        # +2000 no ano curto do trimestre pra ordenar corretamente junto dos
        # rótulos de ano cheio (4 dígitos) dos anos agrupados.
        return (2000 + int(m.group(2)), int(m.group(1)))
    if texto.isdigit():
        return (int(texto), 0)
    return (9999, 9)


# Status em que a fase já foi entregue: um prazo com data passada nesses
# casos não é atraso, é simplesmente uma etapa concluída, e não deve sair
# em vermelho.
STATUS_FASE_ENTREGUE = {"CONCLUÍDA", "CONCLUIDA", "INAUGURADA"}


def prazo_fase_vencido(texto_prazo: Any, status_texto: Any, hoje: date) -> bool:
    """True se o texto dd/mm/aa(aa) é data anterior a hoje e a fase não foi entregue."""
    # Lê a data já formatada da própria célula, em vez de buscar a data
    # crua: a coluna PRAZO DE CONCLUSÃO DA FASE chega na tabela como texto,
    # e a planilha às vezes traz ali coisas que não são data ("A DEFINIR",
    # "-"). Qualquer valor que não seja uma data válida simplesmente não é
    # considerado vencido.
    #
    # Aceita dd/mm/aa (o formato atual) e dd/mm/aaaa — assim a regra
    # continua valendo se o formato do relatório mudar de novo, ou se a
    # própria planilha trouxer o ano cheio nessa coluna.
    texto = str(texto_prazo or "").strip()
    correspondencia = re.match(r"^(\d{2})/(\d{2})/(\d{2}|\d{4})$", texto)
    if not correspondencia:
        return False
    if str(status_texto or "").strip().upper() in STATUS_FASE_ENTREGUE:
        return False
    try:
        dia, mes, ano = (int(parte) for parte in correspondencia.groups())
        if len(correspondencia.group(3)) == 2:
            ano += 2000
        return datetime(ano, mes, dia).date() < hoje
    except ValueError:
        return False  # data impossível na planilha (ex: 31/02)

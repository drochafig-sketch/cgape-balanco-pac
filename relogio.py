"""Relógio único do CGAPE: data e hora no horário da Bahia.

A Bahia está em UTC-3 o ano todo (o Brasil não tem horário de verão desde
2019), então um deslocamento fixo basta, sem biblioteca de fuso. Todo "hoje"
e "agora" do sistema deve vir daqui, nunca de date.today()/datetime.now():
o servidor web (Render) roda em UTC, e o relógio da máquina daria 3 horas a
mais, e entre 21h e 0h, o dia seguinte (revisão de 04/12/2026).
"""
from __future__ import annotations

import datetime as dt

DESLOCAMENTO_BAHIA = dt.timedelta(hours=-3)


def agora_bahia(agora_utc: dt.datetime | None = None) -> dt.datetime:
    """Data e hora atuais na Bahia, sem fuso (naive), como o resto do código usa."""
    utc = agora_utc or dt.datetime.now(dt.timezone.utc)
    return utc.astimezone(dt.timezone.utc).replace(tzinfo=None) + DESLOCAMENTO_BAHIA


def hoje_bahia(agora_utc: dt.datetime | None = None) -> dt.date:
    """Data de hoje na Bahia."""
    return agora_bahia(agora_utc).date()

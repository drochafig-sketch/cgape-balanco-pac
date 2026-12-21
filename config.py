r"""Caminhos de rede do CGAPE num lugar só (revisão de 04/12/2026).

Antes cada módulo tinha o seu caminho "X:\..." escrito no código, e três
deles tinham a sua própria cópia de _na_rede. Os valores são os MESMOS de
antes. Cada módulo continua aceitando a sua variável de ambiente para trocar
o caminho (ex.: CGAPE_DOE_PASTA, CGAPE_SISTEMA_PASTA), como já fazia.

Sem o X: mapeado (outra máquina), na_rede troca "X:" pelo servidor
"\\tuba\Coapi" — o que antes só o Sistema Prisional e a SEAP faziam; agora
vale também para login, DOE e Controle de Prazos.

Pela VPN nenhum dos dois existe (o nome "tuba" não é resolvido e o servidor
só responde pelo IP). Nesse caso vale o servidor de onde o programa foi
aberto, que o "ABRIR CGAPE - BALANCO PAC.vbs" informa em CGAPE_PASTA —
sem endereço de servidor escrito no código (15/12/2026).
"""
from __future__ import annotations

import os
import time

SERVIDOR_REDE = "\\\\tuba\\Coapi"   # o que o X: mapeia

PANORAMA_2026 = r"X:\COAPI\NOTAS TÉCNICAS COAPI\2024-2026\PANORAMA\2026"
COAPI2_2026 = r"X:\COAPI 2\2026"

PASTA_SISTEMA_CGAPE = PANORAMA_2026 + r"\SISTEMA CGAPE"          # usuários e senhas (acesso.py)
PASTA_DOE = PANORAMA_2026 + r"\DOE"                               # doe_monitor.py
PASTA_PAUTAS_GABINETE = COAPI2_2026 + r"\19. APRESENTAÇÃO GABINETE - PAUTAS REUNIÕES"   # controle_prazos.py
PASTA_PRISIONAL_GRAFICOS = COAPI2_2026 + r"\20. SISTEMA PRISIONAL\GRÁFICOS - SISTEMA PRISIONAL"
PASTA_SEAP_RELATORIOS = COAPI2_2026 + r"\20. SISTEMA PRISIONAL\SEAP\RELATÓRIOS  ESTATÍSTICOS"


def _servidor_de_origem() -> str:
    r"""\\servidor\Coapi de onde o programa foi aberto (CGAPE_PASTA), ou "".
    Só vale se for o mesmo compartilhamento que o X: mapeia."""
    partes = (os.environ.get("CGAPE_PASTA") or "").replace("/", "\\").split("\\")
    if len(partes) < 4 or partes[0] or partes[1] or not partes[2]:
        return ""   # não é caminho de rede
    if partes[3].lower() != SERVIDOR_REDE.rsplit("\\", 1)[1].lower():
        return ""
    return "\\\\" + partes[2] + "\\" + partes[3]


# Sem a rede, procurar o servidor leva alguns segundos, e isso se repetia a
# cada clique (21/12/2026). O "não achei" vale por ESPERA_REDE_S; o caminho
# encontrado não é guardado (procurá-lo é rápido).
ESPERA_REDE_S = 30
_SEM_REDE: dict[tuple[str, str], float] = {}


def na_rede(caminho: str) -> str:
    r"""X:\... -> \\tuba\Coapi\... (ou o servidor de onde o programa foi aberto,
    caso da VPN) quando o X: não existe (outra máquina).
    Se nenhum existir, devolve o original (o erro aparece onde for usado)."""
    if caminho[:2].upper() != "X:" or os.path.exists(caminho):
        return caminho
    chave = (caminho, os.environ.get("CGAPE_PASTA") or "")
    if time.monotonic() < _SEM_REDE.get(chave, 0.0):
        return caminho
    for servidor in (_servidor_de_origem(), SERVIDOR_REDE):
        if servidor and os.path.exists(servidor + caminho[2:]):
            _SEM_REDE.pop(chave, None)
            return servidor + caminho[2:]
    _SEM_REDE[chave] = time.monotonic() + ESPERA_REDE_S
    return caminho

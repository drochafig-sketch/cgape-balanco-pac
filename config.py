r"""Caminhos de rede do CGAPE num lugar só (revisão de 04/12/2026).

Antes cada módulo tinha o seu caminho "X:\..." escrito no código, e três
deles tinham a sua própria cópia de _na_rede. Os valores são os MESMOS de
antes. Cada módulo continua aceitando a sua variável de ambiente para trocar
o caminho (ex.: CGAPE_DOE_PASTA, CGAPE_SISTEMA_PASTA), como já fazia.

Sem o X: mapeado (outra máquina), na_rede troca "X:" pelo servidor
"\\tuba\Coapi" — o que antes só o Sistema Prisional e a SEAP faziam; agora
vale também para login, DOE e Controle de Prazos.
"""
from __future__ import annotations

import os

SERVIDOR_REDE = "\\\\tuba\\Coapi"   # o que o X: mapeia

PANORAMA_2026 = r"X:\COAPI\NOTAS TÉCNICAS COAPI\2024-2026\PANORAMA\2026"
COAPI2_2026 = r"X:\COAPI 2\2026"

PASTA_SISTEMA_CGAPE = PANORAMA_2026 + r"\SISTEMA CGAPE"          # usuários e senhas (acesso.py)
PASTA_DOE = PANORAMA_2026 + r"\DOE"                               # doe_monitor.py
PASTA_PAUTAS_GABINETE = COAPI2_2026 + r"\19. APRESENTAÇÃO GABINETE - PAUTAS REUNIÕES"   # controle_prazos.py
PASTA_PRISIONAL_GRAFICOS = COAPI2_2026 + r"\20. SISTEMA PRISIONAL\GRÁFICOS - SISTEMA PRISIONAL"
PASTA_SEAP_RELATORIOS = COAPI2_2026 + r"\20. SISTEMA PRISIONAL\SEAP\RELATÓRIOS  ESTATÍSTICOS"


def na_rede(caminho: str) -> str:
    r"""X:\... -> \\tuba\Coapi\... quando o X: não existe (outra máquina).
    Se nenhum dos dois existir, devolve o original (o erro aparece onde for usado)."""
    if caminho[:2].upper() != "X:" or os.path.exists(caminho):
        return caminho
    unc = SERVIDOR_REDE + caminho[2:]
    return unc if os.path.exists(unc) else caminho

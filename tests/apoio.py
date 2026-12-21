"""Apoio comum aos testes: caminho da raiz do projeto e carga (uma vez só)
do arquivo principal "CGAPE - BALANÇO PAC.py" como módulo.

O arquivo principal lê a planilha PAC ao ser importado (ETL no nível do
módulo), então a carga é lenta (~1 min) e fica em cache para todos os testes
da mesma execução. Roda no modo web (PAC_WEB_MODE=1): sem janela.
"""
import importlib.util
import os
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARQUIVO_PRINCIPAL = os.path.join(RAIZ, "CGAPE - BALANÇO PAC.py")

if RAIZ not in sys.path:
    sys.path.insert(0, RAIZ)

# os testes nunca gravam nem usam a cópia das bases deste computador
os.environ["CGAPE_SEM_BASE_LOCAL"] = "1"

_pac = None


def pac():
    """O módulo principal carregado (mesma forma do servidor_web.py)."""
    global _pac
    if _pac is None:
        os.environ["PAC_WEB_MODE"] = "1"
        anterior = os.getcwd()
        os.chdir(RAIZ)
        try:
            spec = importlib.util.spec_from_file_location("cgape_balanco_pac", ARQUIVO_PRINCIPAL)
            modulo = importlib.util.module_from_spec(spec)
            sys.modules[spec.name] = modulo
            spec.loader.exec_module(modulo)
        finally:
            os.chdir(anterior)
        _pac = modulo
    return _pac

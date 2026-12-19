# -*- coding: utf-8 -*-
"""Nome de arquivo citado no código tem de bater, com maiúsculas e minúsculas,
com o arquivo do repositório: no Windows tanto faz, mas no servidor (Linux,
Render) "GOVERNO.png" não acha "GOVERNO.PNG" — em 19/12/2026 isso derrubava
todas as páginas web com erro 500."""
import os
import re
import subprocess
import unittest

PASTA = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LITERAL = re.compile(r"[\"']([^\"'\n/\\]{2,80}\.(?:png|jpg|jpeg|svg|ttf|otf|json|geojson|xlsx|csv|ico|gif|webp))[\"']",
                     re.IGNORECASE)


class TestNomesDeArquivo(unittest.TestCase):
    def test_caixa_igual_a_do_repositorio(self):
        try:
            saida = subprocess.run(["git", "ls-files", "-z"], cwd=PASTA, capture_output=True, check=True).stdout
        except (OSError, subprocess.CalledProcessError):
            self.skipTest("git indisponível")
        rastreados = [f for f in saida.decode("utf-8").split("\0") if f]
        nomes = {os.path.basename(f) for f in rastreados}
        por_minuscula = {}
        for n in nomes:
            por_minuscula.setdefault(n.lower(), set()).add(n)
        errados = []
        for py in (f for f in rastreados if f.endswith(".py") and not f.startswith("tests/")):
            with open(os.path.join(PASTA, py), encoding="utf-8", errors="ignore") as arq:
                for m in LITERAL.finditer(arq.read()):
                    n = m.group(1)
                    if n not in nomes and n.lower() in por_minuscula:
                        errados.append(f"{py}: '{n}' (no repositório: {', '.join(sorted(por_minuscula[n.lower()]))})")
        self.assertEqual(errados, [], "Nome com maiúscula/minúscula diferente do arquivo:\n" + "\n".join(errados))


if __name__ == "__main__":
    unittest.main()

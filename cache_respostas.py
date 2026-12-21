"""Respostas dos dashes já calculadas, guardadas na memória (21/12/2026).

Abrir o dash do PAC ou do MONITORAMENTO refazia todas as contas, mesmo com os
filtros iguais. Aqui a resposta de cada recorte fica pronta (o texto JSON) e
serve a todo mundo, no programa e no site, enquanto a planilha e o dia forem
os mesmos.

- Dois pedidos iguais ao mesmo tempo: um calcula, o outro espera por ele.
- Limite de memória: sai primeiro o recorte usado há mais tempo.
- Só entra resposta "ok"; erro ou recorte vazio é calculado de novo.
"""
from __future__ import annotations

import hashlib
import json
import threading
from collections import OrderedDict

LIMITE_BYTES = 24 * 1024 * 1024   # o site tem 512 MB para tudo


class CacheRespostas:
    def __init__(self, limite_bytes=LIMITE_BYTES):
        self.limite = limite_bytes
        self._itens = OrderedDict()   # (nome, recorte) -> (versão, texto)
        self._bytes = 0
        self._calculando = {}         # (nome, recorte) -> [trava, quantos usam]
        self._trava = threading.Lock()

    def _pronta(self, chave, versao):
        item = self._itens.get(chave)
        if item is None:
            return None
        if item[0] != versao:
            self._remover(chave)
            return None
        self._itens.move_to_end(chave)
        return item[1]

    def _remover(self, chave):
        self._bytes -= len(self._itens.pop(chave)[1])

    def texto(self, nome, versao, recorte, calcular):
        """O JSON da resposta. versao: muda quando os dados mudam (planilha,
        dia). recorte: filtros, já sem o que não altera o resultado."""
        digital = hashlib.sha256(json.dumps(recorte, sort_keys=True, default=str).encode("utf-8")).digest()
        chave = (nome, digital)
        with self._trava:
            pronta = self._pronta(chave, versao)
            if pronta is not None:
                return pronta
            vez = self._calculando.setdefault(chave, [threading.Lock(), 0])
            vez[1] += 1
        try:
            with vez[0]:
                with self._trava:   # pode ter ficado pronta enquanto esperava
                    pronta = self._pronta(chave, versao)
                if pronta is not None:
                    return pronta
                resultado = calcular()
                texto = json.dumps(resultado, separators=(",", ":"))
                if isinstance(resultado, dict) and resultado.get("ok"):
                    with self._trava:
                        self._guardar(chave, versao, texto)
                return texto
        finally:
            with self._trava:
                vez[1] -= 1
                if not vez[1]:
                    self._calculando.pop(chave, None)

    def _guardar(self, chave, versao, texto):
        if chave in self._itens:
            self._remover(chave)
        if len(texto) > self.limite:
            return
        self._itens[chave] = (versao, texto)
        self._bytes += len(texto)
        while self._bytes > self.limite:
            self._remover(next(iter(self._itens)))


CACHE = CacheRespostas()

# -*- coding: utf-8 -*-
"""Configuração que o gunicorn lê sozinho ao subir o site (Render).

O Render liga o modo --preload: o programa é carregado num processo principal,
que depois se duplica (fork). Uma thread aberta antes da duplicação não existe
na cópia, e tudo o que ela estava fazendo fica pela metade: módulo "partially
initialized" e travas fechadas para sempre. Foi o que derrubou o MONITORAMENTO
em 19/12/2026. Por isso a pré-carga só começa aqui, já dentro da cópia.
"""


def post_worker_init(worker):
    import servidor_web
    servidor_web.iniciar_pre_carga()

@echo off
chcp 65001 >nul
title Painel PAC - Compartilhado na rede local
color 0B
cd /d "%~dp0"

REM ---------------------------------------------------------------
REM Liga o painel para quem esta na mesma rede abrir pelo navegador
REM (servidor_web.py). Precisa continuar aberto enquanto houver gente
REM usando. A planilha e lida ao ligar: depois de salvar uma versao
REM nova, feche esta janela e abra de novo.
REM
REM SEGURANCA (auditoria de 13/12/2026): sem HTTPS, so o ACESSO LIVRE
REM funciona pela rede - o login fica desativado para a senha nao
REM trafegar sem protecao. Para liberar o login, coloque um proxy HTTPS
REM na frente (ver DEPLOY_WEB.md, secao "HTTPS na rede local") e
REM descomente as duas linhas "set" abaixo.
REM ---------------------------------------------------------------
set PAC_WEB_MODE=1
set PORT=5000
REM set CGAPE_HTTPS=1
REM set CGAPE_SECRET_KEY=coloque-aqui-uma-chave-aleatoria-de-pelo-menos-32-caracteres

echo.
echo   Carregando a planilha, aguarde...
echo.
echo   Quando aparecer "Servidor no ar", o link para compartilhar e:
echo.
if "%CGAPE_HTTPS%"=="1" (
    echo       https://%COMPUTERNAME%   ^(pelo proxy HTTPS^)
) else (
    echo       http://%COMPUTERNAME%:%PORT%
    echo.
    echo   Sem HTTPS: so o ACESSO LIVRE funciona pela rede.
)
echo.
echo   Mantenha esta janela aberta. Fechar a janela desliga o painel.
echo.

"%~dp0Scripts\python.exe" "%~dp0servidor_web.py"

echo.
echo   O painel foi desligado.
pause

@echo off
REM Desliga a sincronizacao automatica ligada por
REM LIGAR_SINCRONIZACAO_AO_MUDAR.bat: para o vigia que estiver rodando e
REM remove o inicio automatico do Windows (chave HKCU...\Run).

echo Parando a sincronizacao que estiver rodando agora...
REM (wmic nao existe mais no Windows 11 novo -- PowerShell no lugar)
powershell.exe -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.ProcessId -ne $PID -and ($_.CommandLine -like '*VIGIAR_GITHUB.ps1*' -or $_.CommandLine -like '*VIGIAR_SINCRONIZACAO.bat*') } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
REM libera a trava se ela for desta maquina (a outra assume na hora, sem esperar 15 min)
powershell.exe -NoProfile -Command "$t = Join-Path '%~dp0.' '_vigia_ativo.trava'; if ((Test-Path $t) -and ((Get-Content $t -Raw) -like ($env:COMPUTERNAME + '|*'))) { Remove-Item $t -Force }"

echo Removendo o inicio automatico...
reg delete "HKCU\Software\Microsoft\Windows\CurrentVersion\Run" /v "Sincronizar PANORAMA - venv" /f >nul 2>&1
del /Q "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Sincronizar PANORAMA - venv.lnk" 2>nul

echo.
echo Pronto! A sincronizacao automatica foi desligada.
echo (Nada e apagado do GitHub, do OneDrive ou do COAHS -- so para de
echo   sincronizar ate rodar LIGAR_SINCRONIZACAO_AO_MUDAR.bat de novo.)
pause

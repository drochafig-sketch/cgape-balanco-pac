@echo off
if exist "%~dp0..\..\.venv\Scripts\python.exe" (
    "%~dp0..\..\.venv\Scripts\python.exe" "%~dp0roteador_modelos.py"
    exit /b %ERRORLEVEL%
)
where py >nul 2>nul && (
    py -3 "%~dp0roteador_modelos.py"
    exit /b %ERRORLEVEL%
)
python "%~dp0roteador_modelos.py"

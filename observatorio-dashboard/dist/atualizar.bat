@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py"
%PY% atualizar_painel.py %*
if errorlevel 1 (
  echo.
  echo Falhou. Leia a mensagem acima.
  pause
  exit /b 1
)

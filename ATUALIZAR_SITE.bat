@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Nexus Peptides - Atualizar site
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY where python >nul 2>nul && set PY=python
if not defined PY (
  echo [ERRO] Python nao encontrado. Instale em https://www.python.org/downloads/ ^(marque "Add Python to PATH"^).
  pause
  exit /b 1
)
%PY% -c "import openpyxl" 2>nul || %PY% -m pip install --quiet openpyxl
%PY% -c "import PIL" 2>nul || %PY% -m pip install --quiet pillow
%PY% atualizar_site.py
if errorlevel 1 (
  echo.
  echo Algo deu errado - leia a mensagem acima.
  pause
  exit /b 1
)
echo.
echo Abrindo o site para conferencia...
start "" "%~dp0index.html"
pause

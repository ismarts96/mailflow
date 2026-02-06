@echo off
chcp 65001 >nul
title Generador de HTMLs desde Excel

echo ==========================================
echo   GENERADOR DE HTMLs - EXCEL a MAILS
echo ==========================================
echo.

cd /d "%~dp0"

REM Verificar Python
python --version >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Python no esta instalado o no esta en el PATH.
  pause
  exit /b
)

echo [OK] Python detectado
echo.

REM Crear venv si no existe
if not exist venv (
  echo [INFO] Creando entorno virtual...
  python -m venv venv
)

REM Activar venv
call venv\Scripts\activate

echo [INFO] Instalando dependencias...
python -m pip install --quiet --upgrade pip
python -m pip install --quiet flask pandas openpyxl

echo.
echo [OK] Iniciando servidor...
echo Abriendo navegador en http://127.0.0.1:5000
echo.

start "" http://127.0.0.1:5000

python app.py

pause

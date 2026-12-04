@echo off
chcp 65001 >nul
cd /d "%~dp0"

title Convertidor BDV
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

set "PYTHON="
if exist "%~dp0venv\Scripts\python.exe" (
    "%~dp0venv\Scripts\python.exe" -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PYTHON=%~dp0venv\Scripts\python.exe"
)
if not defined PYTHON (
    where python >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=python"
    ) else if exist "%LocalAppData%\Programs\Python\Python314\python.exe" (
        set "PYTHON=%LocalAppData%\Programs\Python\Python314\python.exe"
    ) else if exist "%LocalAppData%\Programs\Python\Python313\python.exe" (
        set "PYTHON=%LocalAppData%\Programs\Python\Python313\python.exe"
    ) else if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
        set "PYTHON=%LocalAppData%\Programs\Python\Python312\python.exe"
    ) else if exist "%LocalAppData%\Programs\Python\Python311\python.exe" (
        set "PYTHON=%LocalAppData%\Programs\Python\Python311\python.exe"
    ) else if exist "%LocalAppData%\Programs\Python\Python310\python.exe" (
        set "PYTHON=%LocalAppData%\Programs\Python\Python310\python.exe"
    ) else (
        echo.
        echo [ERROR] No se encontro Python.
        echo Instala Python 3.10+ y marca "Add python.exe to PATH".
        echo.
        pause
        exit /b 1
    )
)

echo.
echo ===============================================
echo   Convertidor BDV
echo   Abre: http://127.0.0.1:5001
echo   Cierra esta ventana para detener el servidor
echo ===============================================
echo.

"%PYTHON%" -c "import flask, fitz, openpyxl, easyocr" >nul 2>&1
if errorlevel 1 (
    echo Instalando dependencias...
    "%PYTHON%" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo [ERROR] Fallo la instalacion de dependencias.
        pause
        exit /b 1
    )
    echo.
)

if not exist "%~dp0convertidos" mkdir "%~dp0convertidos"

start "" http://127.0.0.1:5001/
"%PYTHON%" app.py
if errorlevel 1 (
    echo.
    echo [ERROR] La aplicacion termino con error.
    pause
)

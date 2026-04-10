@echo off
cd /d "%~dp0"
title ExtraeSQL

REM Usar Python del entorno virtual directamente
set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PYTHON_EXE%" (
    echo ERROR: No se encuentra el entorno virtual en .venv
    pause
    exit /b 1
)

echo Iniciando ExtraeSQL...
echo.
echo === PASO 1: Extrayendo datos de Oracle ===
"%PYTHON_EXE%" "%~dp0main.py"
if errorlevel 1 (
    echo ERROR en la ejecucion de main.py
    pause
    exit /b 1
)

echo.
echo === PASO 2: Limpiando archivos Excel ===
"%PYTHON_EXE%" "%~dp0limpiar_excels.py"
if errorlevel 1 (
    echo ERROR en la ejecucion de limpiar_excels.py
    pause
    exit /b 1
)

echo.
echo [OK] Proceso completado. Revisa los Excel en \\192.168.106.56\ficheros
pause

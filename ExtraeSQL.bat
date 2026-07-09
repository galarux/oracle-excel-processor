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
"%PYTHON_EXE%" "%~dp0main.py"
if errorlevel 1 (
    echo ERROR en la ejecucion de main.py
    pause
    exit /b 1
)

echo.
echo [OK] Proceso completado. Revisa los Excel en \\192.168.106.56\ficheros
pause

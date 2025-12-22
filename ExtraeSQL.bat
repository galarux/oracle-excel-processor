@echo off
cd /d C:\Python
title ExtraeSQL

REM Detecta py o python
where py >nul 2>&1 && set "PYCMD=py" || set "PYCMD=python"

echo Iniciando ExtraeSQL...
echo.
echo === PASO 1: Extrayendo datos de Oracle ===
%PYCMD% C:\Python\main.py

echo.
echo === PASO 2: Limpiando archivos Excel ===
%PYCMD% C:\Python\dor.py

echo.
echo [OK] Proceso completado. Revisa los Excel en \\192.168.106.56\ficheros
pause
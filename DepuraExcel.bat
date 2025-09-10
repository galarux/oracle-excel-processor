@echo off
cd /d C:\Python
title ExtraeSQL

REM Detecta py o python
where py >nul 2>&1 && set "PYCMD=py" || set "PYCMD=python"

echo Iniciando ExtraeSQL...
%PYCMD% C:\Python\main.py

echo.
echo [✓] Proceso completado. Revisa los Excel en C:\Python\ResultadosExcel
pause



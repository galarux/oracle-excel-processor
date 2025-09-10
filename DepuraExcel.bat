@echo off
cd /d C:\Python
title DepuraExcel

REM Detecta py o python
where py >nul 2>&1 && set "PYCMD=py" || set "PYCMD=python"

echo Iniciando DepuraExcel...
%PYCMD% C:\Python\dor.py

echo.
echo [OK] Proceso completado. Revisa los Excel en C:\Python\ResultadosExcel
pause
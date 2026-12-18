@echo off
chcp 65001 >nul
title Control mensual de proveedores de Bejerman
call "%~dp0scripts\_python.bat" || (pause & exit /b 1)
cd /d "%~dp0control_proveedores"
"%PY%" control_proveedores.py %*
set "_RC=%ERRORLEVEL%"
if not "%~1"=="--sin-pausa" pause
exit /b %_RC%

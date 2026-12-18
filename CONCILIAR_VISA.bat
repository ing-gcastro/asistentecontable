@echo off
setlocal
title Conciliacion Bancaria - Resumenes VISA
chcp 65001 > nul

echo ======================================================================
echo           CONCILIACION BANCARIA MENSUAL - TARJETAS VISA
echo ======================================================================
echo.

pushd "%~dp0"

set "PYTHON_EXE="

if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
    goto :PYTHON_OK
)

where python >nul 2>nul
if %errorlevel% equ 0 (
    set "PYTHON_EXE=python"
    goto :PYTHON_OK
)

where py >nul 2>nul
if %errorlevel% equ 0 (
    set "PYTHON_EXE=py"
    goto :PYTHON_OK
)

echo [ERROR] No se encontro Python ni el entorno virtual en .venv.
pause
popd
exit /b 1

:PYTHON_OK
set "SCRIPT_PY=%~dp0conciliacion_visa.py"
if not exist "%SCRIPT_PY%" (
    echo [ERROR] No se encontro conciliacion_visa.py en %~dp0
    pause
    popd
    exit /b 1
)

"%PYTHON_EXE%" "%SCRIPT_PY%" %*

popd


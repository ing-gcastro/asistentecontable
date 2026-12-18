@echo off
setlocal
title Comparar ARCA vs Libro Compras Global
chcp 65001 > nul

echo ======================================================================
echo    COMPARADOR DE COMPROBANTES: ARCA vs LIBRO COMPRAS GLOBAL
echo ======================================================================
echo.

:: Cambiar al directorio del batch (soporta rutas UNC de red mapeando unidad temporal)
pushd "%~dp0"

:: Buscar entorno Python disponible
set "PYTHON_EXE="

if exist "C:\Users\gcastro\ROBOTS\asistentecontable\.venv\Scripts\python.exe" (
    set "PYTHON_EXE=C:\Users\gcastro\ROBOTS\asistentecontable\.venv\Scripts\python.exe"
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

echo [ERROR] No se encontro Python ni el entorno virtual en:
echo         C:\Users\gcastro\ROBOTS\asistentecontable\.venv\Scripts\python.exe
echo.
echo Por favor asegurese de tener Python con pandas y openpyxl instalado.
pause
popd
exit /b 1

:PYTHON_OK
:: Ubicar el script .py (en el mismo directorio del bat o en el repo)
set "SCRIPT_PY=%~dp0comparar_arca_global.py"
if not exist "%SCRIPT_PY%" (
    if exist "C:\Users\gcastro\ROBOTS\asistentecontable\comparar_arca_global.py" (
        set "SCRIPT_PY=C:\Users\gcastro\ROBOTS\asistentecontable\comparar_arca_global.py"
    ) else (
        echo [ERROR] No se encontro comparar_arca_global.py
        pause
        popd
        exit /b 1
    )
)

echo Usando Python: %PYTHON_EXE%
echo Ejecutando comparacion...
echo.

"%PYTHON_EXE%" "%SCRIPT_PY%"
set "EXIT_CODE=%errorlevel%"

echo.
if %EXIT_CODE% neq 0 goto :ERROR_PROCESO

echo ======================================================================
echo   PROCESO FINALIZADO CON EXITO
echo ======================================================================
echo.
set "ABRIR=S"
set /p "ABRIR=Desea abrir el archivo Excel resultante ahora? (S/N) [S]: "
if /i "%ABRIR%"=="S" (
    for /f "delims=" %%F in ('dir /b /o-d "%~dp0Comprobantes_Faltantes_ARCA_vs_Global*.xlsx" 2^>nul') do (
        echo Abriendo: %%F
        start "" "%~dp0%%F"
        goto :FIN
    )
)
goto :FIN

:ERROR_PROCESO
echo ======================================================================
echo   Ocurrio un problema durante la comparacion (codigo: %EXIT_CODE%).
echo ======================================================================

:FIN
echo.
popd
pause

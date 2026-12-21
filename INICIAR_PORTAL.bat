@echo off
chcp 65001 >nul
title Portal AyF - Autorizacion de facturas
cd /d "%~dp0"
call "%~dp0scripts\_python.bat" || (pause & exit /b 1)

"%PY%" -c "import fastapi, uvicorn, jinja2, itsdangerous, multipart, httpx" >nul 2>&1
if errorlevel 1 (
    echo Instalando lo necesario para el portal...
    "%PY%" -m pip install --disable-pip-version-check -q -r "portal_autorizacion\requirements-portal.txt"
    if errorlevel 1 ( echo [ERROR] No se pudieron instalar las dependencias. & pause & exit /b 1 )
)

pushd portal_autorizacion
if /i "%~1"=="--demo-nueva" "%PY%" crear_demo.py
"%PY%" app.py
popd
pause

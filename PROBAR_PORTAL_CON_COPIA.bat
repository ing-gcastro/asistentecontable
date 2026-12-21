@echo off
rem Abre el portal sobre la COPIA de la carpeta de autorizacion (por defecto en el Escritorio).
rem El portal mueve los PDF dentro de la copia, nunca en la carpeta real del servidor.
rem Para otra ubicacion: PROBAR_PORTAL_CON_COPIA.bat "D:\otra\AUTORIZACION DE FACTURAS"
set "PORTAL_MODO=copia"
if not "%~1"=="" set "PORTAL_CARPETA_COPIA=%~1"
call "%~dp0INICIAR_PORTAL.bat"

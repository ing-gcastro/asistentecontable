# ADR-0019: Control mensual del maestro de proveedores de Bejerman

- **Estado:** Aceptado
- **Fecha:** 2026-12-18

## Contexto
En Bejerman la carga manual de proveedores casi no valida: se pueden cargar dos proveedores con el mismo CUIT, CUIT con dígito verificador incorrecto o situaciones de IVA, Ganancias e IIBB que no coinciden con ARCA y los padrones de AGIP y ARBA. Un error así hace calcular mal las retenciones y percepciones. Hay acceso al SQL Server de Bejerman, pero no siempre, y modificar la base sin pasar por la aplicación no está soportado por el proveedor.

## Decisión
- Nuevo módulo `control_proveedores/control_proveedores.py` y lanzador `ejecutar_control_proveedores.bat`.
- Lee los proveedores con **un único SELECT** (`BEJERMAN_SQL_CONSULTA`) por ODBC con conexión de solo lectura; el código rechaza cualquier sentencia que escriba. Se recomienda un usuario SQL con solo `db_datareader`.
- Si la conexión está vacía o falla, usa el Excel más nuevo de `CARPETA_EXPORT_BEJERMAN` (acepta los encabezados de la planilla inicializadora).
- Cruza con el archivo de condición tributaria de ARCA y los padrones RGS de AGIP y ARBA que estén en `CARPETA_PADRONES` (el más nuevo de cada uno).
- Controles: CUIT vacío, inválido o repetido; no figura en ARCA; IVA, Ganancias o IIBB distintos de lo esperado.
- Deja un Excel en `CARPETA_REPORTES_CONTROL_PROV` y guarda en `logs\control_proveedores\ultimo_control.json` las observaciones, para avisar **solo lo nuevo** del mes.
- El aviso sigue el patrón de ADR-0009: `CONTROL_PROV_MODO` = desactivado (vista previa HTML), borrador o enviar por Outlook, a `CONTROL_PROV_DESTINATARIOS`. Queda en "enviar" (elegido por la usuaria el 2026-12-18).

## Alternativas consideradas
- Corregir los proveedores por SQL: descartado, saltea las validaciones y la auditoría de Bejerman y puede romper el soporte.
- Solo SQL: descartado, no siempre hay acceso.
- Consultar la constancia de ARCA por web service por cada CUIT: requiere certificado y es más lento; el padrón completo alcanza para el control mensual.

## Consecuencias
- Cada mes hay que dejar en `CARPETA_PADRONES` los padrones vigentes (ARCA, AGIP, ARBA).
- `BEJERMAN_SQL_CONSULTA` se completa cuando se conozcan las tablas reales (consulta 1 de `consultas_solo_lectura_bejerman.sql`).
- Si un RAR de AGIP no se puede abrir con `tar` o `7z`, hay que descomprimirlo a mano en la misma carpeta.
- `pyodbc` solo hace falta si se usa SQL.

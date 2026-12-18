# ADR-0018: Clave canónica de duplicados y huella del PDF

- **Estado:** Aceptado
- **Fecha:** 2026-12-18

## Contexto
Hasta la v3 un comprobante se identificaba solo por razón social + número, y la razón social se
comparaba con "contiene". La auditoría del 17/12/2026 (BUG-10) mostró falsos duplicados: la NC 906627
chocaba con la FC 906627 del mismo proveedor, "IBM" con "IBM ARGENTINA SA" y 0002-00000150 con
0005-00000150. El Paso 1 los proponía RECHAZAR y el Reporte Maestro los juntaba en una fila.
Las fuentes viejas (Reporte Maestro, carpetas de facturas pagadas) no tienen CUIT ni punto de venta,
y sus nombres los escribió una persona ("… SA RECIBO POR FC 24316").

## Decisión
- Clave del comprobante: **CUIT + tipo (FC/NC/ND) + letra + punto de venta + número** (SDD v4 §12.4).
  El QR AFIP da todo; sin QR se toman del texto (`procesador_core._extraer_punto_venta`, `_extraer_letra`).
- Huella **SHA-256** del PDF (`procesador_core.huella_archivo`): el mismo archivo reenviado es duplicado
  aunque cambie el nombre o falle la lectura.
- `reporter.clasificar_duplicado()` devuelve:
  - **seguro** (Paso 1 → RECHAZAR): misma huella, o mismo número, tipo, letra y punto de venta (si los
    dos lados los tienen) con el mismo CUIT o la misma razón social normalizada (`clave_razon`: sin
    signos ni forma societaria).
  - **posible** (Paso 1 → REVISION, con el origen en *Motivo*): mismo número y una razón social contiene
    a la otra (5+ caracteres), o mismo emisor con otro tipo de comprobante.
- Paso 2 guarda `punto_venta`, `letra` y `sha256` en `registro_facturas.json`.
- El Reporte Maestro agrupa por razón social + **tipo** + número.

## Alternativas consideradas
- Mantener "contiene": producía los falsos duplicados de arriba.
- Igualdad estricta en todas las fuentes: se perdían duplicados reales contra nombres cargados a mano
  (2 de 22 facturas de prueba ya archivadas). Por eso existe el nivel "posible".

## Consecuencias
- Menos facturas legítimas rechazadas; los casos dudosos llegan a revisión con el motivo a la vista.
- Las facturas registradas antes de este cambio no tienen punto de venta ni huella: se comparan por
  razón social + tipo + número hasta que salgan del período.
- La misma clave sirve para no importar dos veces un comprobante en Bejerman (SDD v4 §12.5).

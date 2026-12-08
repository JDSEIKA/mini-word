# Fase 0. Fidelidad y no pérdida

Versión: 0.0.45 Beta  
Fecha: 2026-12-08

## Objetivo

Evitar que abrir y guardar un DOCX destruya construcciones que el editor todavía no modela por completo.

## Preservación implementada

| Nivel | Resultado |
|---|---|
| Run | Campos, ecuaciones y controles dentro de `w:r` se conservan si su texto y formato no cambian. |
| Párrafo | XML original de párrafos con estructuras desconocidas no editadas. |
| Bloque | `w:sdt`, `w:customXml` y `w:smartTag` completos; el texto de un control se puede editar desde la interfaz. |
| Tabla | XML completo de `w:tbl` si no cambió la tabla; la clave incluye altura, colores, bordes, sombreado, alineación y formato de runs. |
| Sección | XML de `sectPr` sin referencias de encabezado/pie se conserva si la sección no cambió. |
| Paquete | Partes desconocidas, relaciones, content types y `numbering.xml` original. |

## Correcciones P0

- La tabla ya no reutiliza XML antiguo después de cambiar altura, borde, sombreado o formato.
- Los marcadores ajustan sus desplazamientos al insertar, borrar y dividir párrafos.
- El tema se guarda por instancia de lector; ya no se filtra entre documentos.

## Validación

`PACKAGE_AUDIT` recorre **101 elementos** del corpus:

```text
PACKAGE_AUDIT_FILES=101
PACKAGE_AUDIT_ROUNDTRIPS=101
PACKAGE_AUDIT=PASS
```

Incluye DOCX, ODT y DOC; valida XML principal, XML/RELS, guarda y relee cada documento.

No es una validación de esquema Open XML completa: es una validación estructural y de ida y vuelta. La integración con Open XML SDK sigue pendiente.

## Límites

- Una tabla editada se reconstruye desde el modelo.
- Una sección con referencias de encabezado/pie se reconstruye.
- Los controles de contenido editables son de texto; no se modelan tipos, propiedades ni enlace de datos.
- La matriz Microsoft Word no está automatizada.

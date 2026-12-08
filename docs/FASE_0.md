# Fase 0. Fidelidad y no pérdida

Versión: 0.0.44 Beta  
Fecha: 2026-12-08

## Objetivo

Evitar que abrir y guardar un DOCX destruya construcciones que el editor todavía no modela por completo.

## Niveles de preservación

| Nivel | Qué conserva |
|---|---|
| Run | Campos, ecuaciones y controles dentro de un `w:r` mientras su texto y formato no cambien. |
| Párrafo | XML original del párrafo cuando contiene campos, controles, ecuaciones o marcas desconocidas y no se editó. |
| Bloque | `w:sdt`, `w:customXml` y `w:smartTag` completos mediante `IsRawBlock`. |
| Tabla | XML completo de `w:tbl`, incluidas propiedades no modeladas como `w:tblCaption`. |
| Paquete | Partes desconocidas, relaciones, tipos de contenido y `numbering.xml` original. |

## Validación

Se añadió `PackageAudit`:

- abre cada DOCX de `test-assets`;
- valida que exista `word/document.xml`;
- analiza todos los `.xml` y `.rels` con DTD prohibido;
- lee el modelo, guarda una copia y vuelve a leerla;
- comprueba que el número de párrafos se mantiene.

Resultado actual:

```text
PACKAGE_AUDIT_FILES=14
PACKAGE_AUDIT_ROUNDTRIPS=14
PACKAGE_AUDIT=PASS
```

No es una validación de esquema Open XML completa: es una validación estructural y de ida y vuelta. La integración con Open XML SDK queda como siguiente paso.

## Pruebas de preservación

`ThemeNumberingSmoke` comprueba:

- fuente de tema;
- valor inicial de numeración;
- `numbering.xml` tras guardar;
- bloque `w:sdt`;
- ecuación `m:oMath`;
- tabla con `w:tblCaption`.

## Límites

- Una tabla editada se reconstruye desde el modelo; las propiedades no modeladas pueden perderse.
- Una sección con propiedades desconocidas se reconstruye desde `DocumentSection`.
- Los controles de contenido editados se convierten en texto.
- La matriz Word/LibreOffice es limitada: LibreOffice se prueba localmente; Microsoft Word no está automatizado.

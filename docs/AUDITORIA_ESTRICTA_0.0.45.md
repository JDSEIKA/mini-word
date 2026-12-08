# Auditoría estricta 0.0.45

Fecha: 2026-12-08  
Alcance: P0/P1 corregidos, P2 parcial, 53 archivos `.cs`, corpus de 101 elementos.

## Veredicto

P0 y P1 quedaron cerrados en su alcance verificable. P2 quedó **parcial**: se añadieron campos REF/STYLEREF, edición de controles de contenido y validación de todo el corpus, pero faltan objetos avanzados, PDF, firmas y matriz Word.

La release compila sin advertencias y toda la regresión pasa.

## P0 corregido

| Hallazgo | Estado | Prueba |
|---|---|---|
| Tabla reutilizaba XML tras cambiar formato | Corregido | `THEME_NUMBERING_SMOKE` cambia sombreado y exige que no se reutilice `tblCaption`. |
| Marcadores desfasados al editar | Corregido | `BOOKMARK_EDIT_SMOKE` inserta, borra y divide párrafos. |
| Fuga de tema entre documentos | Corregido | Campos de tema ahora son de instancia; `THEME_NUMBERING_SMOKE` abre un documento sin tema después de uno con Aptos. |

## P1 corregido

- `sectPr` sin referencias de encabezado/pie se conserva si la sección no cambió.
- `PACKAGE_AUDIT` recorre los **101** elementos del corpus, no solo 14 DOCX.
- Se validan XML/RELS principales con DTD prohibido, y se guarda/relee cada documento.
- La tabla conserva XML completo cuando no cambió y lo reconstruye cuando cambia.
- El número inicial y las definiciones de numeración sobreviven a la ida y vuelta.

## P2 implementado parcialmente

- Campos `REF` y `STYLEREF`: lectura de instrucción, nombre de destino y actualización con F9.
- Controles de contenido: diálogo para listar y editar el texto de un `w:sdt`, conservando el XML.
- Ecuaciones, gráficos y SmartArt: se conservan si no se editan; no se renderizan.
- No se implementaron PDF, accesibilidad, firmas, protección ni matriz Word.

## Hallazgos que siguen abiertos

| Severidad | Hallazgo | Impacto |
|---|---|---|
| Alta | `SEQ`, `IF` y `MERGEFIELD` se reconocen, pero no se calculan. | Documentos con numeración automática o combinación de correspondencia muestran el resultado anterior. |
| Alta | Controles de contenido solo editan texto; no tipos, propiedades ni enlace de datos. | Formularios complejos no son editables. |
| Alta | Gráficos, SmartArt y ecuaciones no se renderizan. | Se conservan, pero no se pueden revisar visualmente. |
| Alta | No hay exportación PDF ni validación con Microsoft Word. | La compatibilidad visual no está certificada. |
| Media | Las secciones con encabezado/pie se reconstruyen. | Propiedades desconocidas de esas secciones pueden perderse. |
| Media | El balanceo de columnas es visual por página. | No reconstruye una sección completa. |
| Media | 22 capturas vacías y 24 líneas largas. | Deuda de mantenimiento. |
| Media | El script `CodeAudit.ps1` sigue etiquetando todas las advertencias como capturas vacías. | Métrica engañosa. |

## Verificación

```text
BUILD: sin errores ni advertencias
VERSION_CONSISTENCY=PASS (0.0.45 Beta / v0.0.45-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT_FILES=101
PACKAGE_AUDIT_ROUNDTRIPS=101
PACKAGE_AUDIT=PASS
BOOKMARK_EDIT_SMOKE=PASS
THEME_NUMBERING_SMOKE=PASS
NOTE_LAYOUT_SMOKE=PASS
COLUMN_BALANCE_SMOKE=PASS
SECURITY_SMOKE=PASS
LIBREOFFICE_SMOKE=PASS
REGRESSION=PASS
```

## Cuadro comparativo con Word

| Área | Word | Mini Word 0.0.45 | Brecha | Falta |
|---|---|---|---|---|
| Texto y formato directo | Completo | Alta | Baja | Casos límite. |
| Estilos | Completo | Media | Alta | Herencia completa y estilos latentes. |
| Temas | Completo | Media | Media | Fuga corregida; falta generación completa. |
| Listas | Completo | Media | Alta | Edición de definiciones y overrides. |
| Tablas | Completo | Media-alta | Media | Anidadas, estilos condicionales y ajuste exacto. |
| Secciones | Completo | Media | Alta | `sectPr` con encabezados y balanceo real. |
| Campos | Completo | Media-baja | Alta | `SEQ`, `IF`, `MERGEFIELD`, campos anidados. |
| TOC | Completo | Media | Alta | TOC dinámico y actualización. |
| Marcadores | Completo | Media | Media | Referencias cruzadas y rangos complejos. |
| Controles de contenido | Completo | Media-baja | Alta | Tipos, propiedades y enlace de datos. |
| Comentarios/revisiones | Completo | Media-baja | Alta | Comentarios modernos y cambios de formato. |
| Notas | Completo | Media | Media | Notas finales y flujo exacto. |
| Imágenes/formas | Completo | Media | Alta | Contorno, SVG y anclas. |
| Gráficos/SmartArt/ecuaciones | Completo | Muy baja | Muy alta | Renderizado y edición. |
| OLE/macros/ActiveX | Completo | Baja | Alta | Sin ejecución por seguridad. |
| DOC 97 | Completo | Baja | Alta | Solo importación. |
| Layout/paginación | Completo | Media-baja | Alta | Métricas de Word y columnas exactas. |
| Guardado/ida y vuelta | Completo | Media-alta | Media | Esquema Open XML y secciones con encabezado. |
| PDF/accesibilidad | Completo | Baja | Alta | Exportación y PDF etiquetado. |
| Firmas/protección | Completo | Nula | Total | Firma y protección. |
| Colaboración | Completo | Nula | Total | Coautoría. |

## Próximo paso

Para cerrar P2 de verdad faltan, como mínimo:

1. `SEQ`, `IF` y `MERGEFIELD`.
2. Controles de contenido con tipos y propiedades.
3. Render de gráficos/ecuaciones y PDF.
4. Open XML SDK y matriz Word.
5. Firmas y protección.

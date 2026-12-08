# Auditoría estricta 0.0.44

Fecha: 2026-12-08  
Alcance: 53 archivos `.cs`, pruebas de regresión, empaquetado y comparación funcional con Word.

## Veredicto

La release **compila, pasa la regresión y no tiene errores críticos de seguridad en las rutas probadas**. La calidad estructural es **media** y la compatibilidad con Word es **media en documentos simples/medios, baja en documentos avanzados**.

No se encontró una regresión funcional en los escenarios cubiertos por la suite. Sí se encontraron **tres defectos de fidelidad** que la suite actual no detecta:

1. Ediciones de formato de tabla pueden descartarse al guardar.
2. Los marcadores no actualizan sus desplazamientos cuando se edita el texto.
3. El tema de un documento puede filtrarse al siguiente documento abierto en el mismo proceso.

## Verificación de hallazgos anteriores

| Hallazgo anterior | Estado | Evidencia |
|---|---|---|
| Profundidad XML aceptada en `sdt` | Corregido | `SECURITY_SMOKE=PASS`; `ValidateDepth` en el lector. |
| Numeración con valor inicial perdido al guardar | Corregido | `THEME_NUMBERING_SMOKE=PASS`; se conserva `numbering.xml` y se relee el inicio. |
| Tabla sin preservación de XML | Parcial | Se conserva `w:tbl` si no cambia la clave, pero la clave no cubre todo el formato. |
| `Process.Start` sin validar | Corregido en hipervínculos | Solo `http`, `https` y `mailto`. |
| 41 capturas vacías | No corregido | El script contaba mal: hay **22** capturas vacías reales y 41 advertencias totales. |
| Líneas largas | No corregido | 24 líneas de más de 180 caracteres. |
| Validación Open XML SDK | No integrada | Solo validación estructural propia. |
| Matriz Microsoft Word | No realizada | Solo LibreOffice local. |

## Hallazgos nuevos

### A1. Ediciones de formato de tabla pueden perderse

Severidad: **alta**

`WriteTable` reutiliza `PreservedTableXml` si `TableKey(p)` coincide. La clave incluye texto, ancho, estilo, tamaño de borde, encabezado, fusiones y enlaces, pero **no** incluye:

- `TableRowHeightsTwips`;
- `TableBorderColor`;
- `TableShading`;
- formato de los runs de celda;
- bordes o márgenes por celda.

Si el usuario cambia la altura de una fila o el color de un borde sin cambiar el texto, la tabla se guarda con el XML antiguo.

Archivos: [DocxFormat.cs](src/Formats/DocxFormat.cs), [DocModel.cs](src/Formats/DocModel.cs).

### A2. Los marcadores quedan desfasados al editar

Severidad: **alta**

Los marcadores se guardan con `Offset` fijo. Insertar o borrar texto antes del marcador no actualiza `BookmarkMark.Offset` ni `DocumentBookmark.StartOffset/EndOffset`.

Consecuencia: el marcador se escribe en una posición distinta y “Ir a marcador” puede saltar al lugar equivocado.

Archivo: [NativeDocumentEditor.cs](src/Controls/NativeDocumentEditor.cs).

### A3. Fuga del tema entre documentos

Severidad: **media-alta**

`_themeMajorFont`, `_themeMinorFont` y `_themeColors` son estáticos. `ReadTheme` retorna sin limpiar cuando el nuevo DOCX no tiene `theme1.xml`.

Consecuencia: abrir un documento con tema Aptos y luego uno sin tema puede aplicar Aptos al segundo.

Archivo: [DocxFormat.cs](src/Formats/DocxFormat.cs).

### A4. Ediciones de numeración ignoradas si se conserva el XML original

Severidad: **media**

Con `_preserveNumbering` activo se reutiliza `numbering.xml` original. Cambiar `NumberStart`, `NumberFormat` o el tipo de lista en el modelo no cambia la definición guardada.

### A5. Propiedades de sección no preservadas

Severidad: **media**

`DocumentSection` modela tamaño, márgenes, columnas y encabezados, pero no conserva XML desconocido de `sectPr`; una sección con propiedades no modeladas se reconstruye.

### A6. Controles de contenido y campos complejos no son editables

Severidad: **media**

- `w:sdt` se conserva completo si no se edita; al editar se convierte en texto.
- Los campos `REF`, `SEQ`, `STYLEREF`, `IF` y `MERGEFIELD` se conservan, pero no se recalculan.

### A7. Cobertura de paquetes limitada

Severidad: **media**

`PACKAGE_AUDIT` valida **14 DOCX** de `test-assets`, no los 101 elementos del corpus completo. Además, la validación es de XML bien formado y relaciones, no de esquema Open XML.

### A8. Deuda estructural

Severidad: **baja-media**

- 22 capturas vacías reales.
- 24 líneas de más de 180 caracteres.
- `NativeDocumentEditor.cs` concentra layout, pintura, edición y entrada.
- El script `CodeAudit.ps1` etiqueta como “capturas vacías” todas las advertencias; su métrica es incorrecta.

## Pruebas ejecutadas

```text
BUILD: sin errores ni advertencias
VERSION_CONSISTENCY=PASS (0.0.44 Beta / v0.0.44-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT_FILES=14
PACKAGE_AUDIT_ROUNDTRIPS=14
PACKAGE_AUDIT=PASS
BOOKMARK_FIELD_SMOKE=PASS
THEME_NUMBERING_SMOKE=PASS
NOTE_LAYOUT_SMOKE=PASS
COLUMN_BALANCE_SMOKE=PASS
SECURITY_SMOKE=PASS
LIBREOFFICE_SMOKE=PASS
REGRESSION=PASS
CI DE GITHUB: PASS (48012719402)
```

## Cuadro comparativo con Word

Escala cualitativa, no un benchmark:

- **Alta**: cubre lo habitual.
- **Media**: cubre lo básico, falla en casos reales.
- **Baja**: solo preserva o muestra.
- **Nula**: no existe.

| Área | Microsoft Word | Mini Word 0.0.44 | Brecha | Qué falta |
|---|---|---|---|---|
| Texto y formato directo | Completo | Alta | Baja | Casos límite de fuentes y caracteres. |
| Estilos de párrafo/carácter | Completo | Media | Alta | Herencia completa, estilos latentes y prioridad. |
| Temas | Completo | Media | Alta | Aplicación y generación completa del tema; corregir fuga entre documentos. |
| Listas y numeración | Completo | Media | Alta | Edición de definiciones, reinicios, overrides y multinivel completo. |
| Tablas | Completo | Media-alta | Media | Tablas anidadas, estilos condicionales, ajuste exacto y preservación de formato editado. |
| Secciones y columnas | Completo | Media | Alta | `sectPr` desconocido, balanceo de sección completa y columnas exactas. |
| Encabezados y pies | Completo | Media | Alta | Variantes complejas, vínculos y propiedades no modeladas. |
| Campos | Completo | Media-baja | Muy alta | `REF`, `SEQ`, `STYLEREF`, `IF`, `MERGEFIELD`, campos anidados y actualización. |
| Índice/TOC | Completo | Media | Alta | TOC dinámico real, actualización y preservación al editar. |
| Marcadores | Completo | Media | Media | Actualización de posiciones y referencias cruzadas. |
| Controles de contenido | Completo | Baja | Muy alta | Modelo editable, tipos, propiedades y enlace de datos. |
| Comentarios y revisiones | Completo | Media-baja | Alta | Comentarios modernos, movimientos, cambios de formato y aceptación anidada. |
| Notas al pie/finales | Completo | Media | Media | Notas finales con espacio, flujo exacto y separadores. |
| Imágenes y formas | Completo | Media | Alta | Ajuste por contorno, SVG, efectos, anclas y posiciones exactas. |
| Gráficos, SmartArt y ecuaciones | Completo | Muy baja | Muy alta | Renderizado, edición y conservación completa. |
| OLE, macros y ActiveX | Completo | Baja | Alta | No se ejecutan por seguridad; preservación limitada. |
| DOC 97-2003 | Completo | Baja | Alta | Solo importación; no guarda `.doc`; Escher limitado. |
| Paginación y layout | Completo | Media-baja | Alta | Métricas de Word, separación silábica, viudas/huérfanas y flotantes exactos. |
| Guardado/ida y vuelta | Completo | Media | Alta | Preservación de tabla/sección, validación de esquema y pruebas de corpus completo. |
| PDF y accesibilidad | Completo | Baja | Alta | Exportación PDF, PDF etiquetado y auditoría de accesibilidad. |
| Firmas y protección | Completo | Nula | Total | Firma Authenticode, firmas digitales y protección de documento. |
| Colaboración | Completo | Nula | Total | Coautoría y comentarios en tiempo real. |

## Prioridad recomendada

### P0

1. Corregir la clave de tabla para incluir altura, colores, bordes, sombreado y formato de runs.
2. Actualizar marcadores al insertar/borrar texto.
3. Limpiar el estado estático del tema al abrir cada documento.

### P1

4. Integrar Open XML SDK y validar todo el corpus.
5. Preservar `sectPr` desconocido.
6. Añadir pruebas de ida y vuelta para formato de tabla, marcadores y tema.
7. Separar layout/pintura/edición de `NativeDocumentEditor`.

### P2

8. Campos complejos y TOC dinámico.
9. Controles de contenido editables.
10. Gráficos, ecuaciones y SmartArt.
11. PDF, accesibilidad, firmas y matriz Word.

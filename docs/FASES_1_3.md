# Fases 1-3 de compatibilidad Word

Versión: 0.0.42 Beta  
Fecha: 2026-12-07

## Fase 1. Campos, TOC, marcadores y controles

Implementado:

- modelo `DocumentBookmark` y marcas `bookmarkStart`/`bookmarkEnd` por párrafo y desplazamiento;
- lectura y escritura de marcadores, con conservación de marcadores desconocidos;
- diálogo **Marcadores** en Referencias: agregar, ir a y eliminar;
- TOC generado como campo real `TOC \o "1-3" \h \z \u`, no solo como texto estático;
- conservación de párrafos con campos complejos, controles de contenido y ecuaciones mientras no se editen;
- conservación de bloques `w:sdt` completos mediante `IsRawBlock`;
- detección de profundidad XML también dentro de controles de contenido.

Límites explícitos:

- los campos `REF`, `SEQ`, `STYLEREF`, `IF` y `MERGEFIELD` no se recalculan;
- un control de contenido editado se convierte en texto normal;
- las ecuaciones se conservan, pero no se renderizan ni se editan.

## Fase 2. Estilos, temas y numeración

Implementado:

- lectura de `theme1.xml`: fuente major/minor y colores del tema;
- aplicación de `asciiTheme`/`hAnsiTheme` y `themeColor`;
- herencia de estilos basada en `basedOn` (ya existente, cubierta por el lector);
- numeración con `start`, `numFmt` y `lvlText`;
- formatos decimal, decimal con cero, letras y números romanos;
- el editor respeta el valor inicial de una lista.

Límites explícitos:

- no se guarda un `theme1.xml` nuevo si el documento no lo traía;
- las definiciones de numeración se normalizan a las listas internas al guardar;
- los estilos de tabla condicionales siguen siendo parciales.

## Fase 3. Layout

Implementado:

- las notas al pie reservan espacio en la página antes de colocar el texto;
- el área reservada se comparte entre notas de la misma página;
- saltos de sección continuos sin crear página nueva;
- ajuste rectangular de objetos flotantes (cuadrado, tight, through) y salto superior/inferior;
- paginación de tablas largas con fila de encabezado repetida (ya existente).

Límites explícitos:

- el balanceo de columnas periodísticas todavía no es idéntico al de Word;
- las métricas de fuente dependen de GDI+ y de las fuentes instaladas;
- el ajuste de texto por contorno no es exacto;
- las notas finales no reservan espacio al final del documento.

## Verificación

```text
VERSION_CONSISTENCY=PASS
CORPUS=101 OK=101 FAIL=0
BOOKMARK_FIELD_SMOKE=PASS
THEME_NUMBERING_SMOKE=PASS
NOTE_LAYOUT_SMOKE=PASS
SECURITY_SMOKE=PASS
LIBREOFFICE_SMOKE=PASS
REGRESSION=PASS
```

La auditoría de código se documenta en `AUDITORIA_CODIGO_0.0.42.md`.

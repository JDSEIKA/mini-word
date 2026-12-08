# Auditoría estricta 0.0.49

Fecha: 2026-12-08

## Estado

P0/P1 cerrados. P2 parcial.

## Añadido

- Combinación de correspondencia básica mediante `MergeData`.
- Diálogo **Combinar**.
- Marcadores visibles para ecuaciones, gráficos y SmartArt.
- Botón **PDF** con `Microsoft Print to PDF`.

## Hallazgo importante: PDF no verificado

La exportación PDF se intentó automatizar con `Microsoft Print to PDF`. En el entorno de prueba, `PrintDocument.Print()` devolvió **Acceso denegado** antes de generar el archivo. El botón existe, pero **no hay evidencia de que produzca un PDF válido**. No se declara P2 cerrado.

## Pendiente P2

- Render real de objetos avanzados.
- Controles con tipos/datos.
- PDF verificado.
- Accesibilidad y firmas.
- Matriz Word y Open XML SDK.

## Verificación

```text
VERSION_CONSISTENCY=PASS (0.0.49 Beta / v0.0.49-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT_FILES=101
PACKAGE_AUDIT_ROUNDTRIPS=101
PACKAGE_AUDIT=PASS
FIELD_UPDATE_SMOKE=PASS
BOOKMARK_EDIT_SMOKE=PASS
THEME_NUMBERING_SMOKE=PASS
NOTE_LAYOUT_SMOKE=PASS
COLUMN_BALANCE_SMOKE=PASS
SECURITY_SMOKE=PASS
LIBREOFFICE_SMOKE=PASS
REGRESSION=PASS
```

## Hallazgos abiertos

| Severidad | Hallazgo |
|---|---|
| Alta | PDF sin verificación. |
| Alta | Sin firma digital/protección. |
| Alta | Sin matriz Word. |
| Alta | Objetos avanzados solo con marcador. |
| Media | 22 capturas vacías y 24 líneas largas. |
| Media | Balanceo de columnas visual. |

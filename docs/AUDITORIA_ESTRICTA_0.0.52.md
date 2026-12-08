# Auditoría estricta 0.0.52

Fecha: 2026-12-08

## Estado

P0/P1 cerrados. P2 avanzado: PDF y Open XML SDK verificados para documentos generados.

## Open XML SDK

Se corrigieron los errores detectados:

- orden de `rPr`: `u` y `shd` ya no van antes de `color`/`sz`;
- `pageBreakBefore` ahora es hijo de `pPr`, no un run antes de `pPr`;
- posiciones de tabulación limitadas a ±31680.

Resultado sobre DOCX generados por Mini Word:

```text
OPENXML_SDK_FILES=2
OPENXML_SDK_ERRORS=0
OPENXML_SDK_AUDIT=PASS
```

La auditoría de fixtures externos sigue mostrando 2 errores propios de esos archivos (`poi-table.docx`, `python-docx-inner-content.docx`), no de la salida generada.

## PDF

```text
PDF_EXPORT_SMOKE=PASS
```

## P2 pendiente

- Render real de objetos avanzados.
- Controles con tipos/datos.
- Accesibilidad.
- Firmas y protección.
- Matriz Microsoft Word.

## Verificación completa

```text
VERSION_CONSISTENCY=PASS (0.0.52 Beta / v0.0.52-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT_FILES=101
PACKAGE_AUDIT_ROUNDTRIPS=101
PACKAGE_AUDIT=PASS
PDF_EXPORT_SMOKE=PASS
OPENXML_SDK_AUDIT=PASS
FIELD_UPDATE_SMOKE=PASS
BOOKMARK_EDIT_SMOKE=PASS
THEME_NUMBERING_SMOKE=PASS
NOTE_LAYOUT_SMOKE=PASS
COLUMN_BALANCE_SMOKE=PASS
SECURITY_SMOKE=PASS
LIBREOFFICE_SMOKE=PASS
REGRESSION=PASS
```

## Conclusión

La salida DOCX generada pasa Open XML SDK. P2 sigue abierto por objetos, firmas y matriz Word.

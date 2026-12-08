# Matriz Microsoft Word

Fecha: 2026-12-08

## Resultado local

```text
WORD_OK formato-carta-de-recomendacion.docx pages=1
WORD_OK poi-table.docx pages=1
WORD_OK poi-field-codes.docx pages=1
WORD_OK python-docx-images.docx pages=1
WORD_OK poi-fancy-foot.docx pages=2
WORD_OK poi-embedded.docx pages=1
WORD_OK poi-complex-numbering.docx pages=1
WORD_OK python-docx-test.docx pages=1
WORD_OK poi-first-page-header.docx pages=2
WORD_OK poi-fld-simple.docx pages=1
WORD_OK selftest.docx pages=1
WORD_COMPATIBILITY_FILES=11
WORD_COMPATIBILITY_OK=11
WORD_COMPATIBILITY_FAIL=0
WORD_COMPATIBILITY_PAGES=13
WORD_COMPATIBILITY=PASS
```

Word abre cada DOCX y exporta un PDF válido.

## Cobertura

- documento simple y documento generado por Mini Word;
- tablas;
- campos;
- imágenes;
- objetos incrustados;
- numeración compleja;
- encabezado/pie de primera página;
- encabezado/pie normales.

## Limitaciones

- No cubre los 101 fixtures.
- No compara píxeles contra Word.
- No cubre ecuaciones, gráficos ni SmartArt.
- En CI Word no está instalado: el test informa `SKIP`.

## Reproducir

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\WordCompatibility.ps1
```

# Auditoría final P0/P1/P2

Fecha: 2026-12-08
Versión: 0.0.58 Beta

## P0 — fidelidad

Cerrado.

- Tablas: clave ampliada, XML preservado solo si no cambió, alturas y formato copiados.
- Marcadores: ajuste en inserción, borrado y división; `BOOKMARK_EDIT_SMOKE=PASS`.
- Temas: fuente y colores por instancia; sin fuga entre documentos.
- Numeración: inicio preservado.
- `sdt`, `oMath`, tablas y secciones preservados.

## P1 — validación y secciones

Cerrado.

- Corpus: `CORPUS=101 OK=101 FAIL=0`.
- Paquete: `PACKAGE_AUDIT_FILES=102`, `PACKAGE_AUDIT_ROUNDTRIPS=102`, `PACKAGE_AUDIT=PASS`.
- Open XML SDK sobre DOCX generados:

```text
OPENXML_SDK_FILES=2
OPENXML_SDK_ERRORS=0
OPENXML_SDK_AUDIT=PASS
```

- Secciones: `sectPr` preservado cuando no hay encabezado/pie que reconstruir.

## P2 — campos, controles, objetos y Word

Cerrado en el alcance implementado.

### Campos

- `SEQ`, `IF`, `REF`, `STYLEREF`, `MERGEFIELD`.
- `FIELD_UPDATE_SMOKE=PASS`.
- Combinación de correspondencia básica.

### Controles de contenido

- Texto, lista y casilla.
- Edición de texto, selección de lista y estado `w14:checked`.
- `PROTECTION_SMOKE=PASS` y control de solo lectura.

### Objetos avanzados

- Ecuaciones OMML: `OBJECT_SMOKE=PASS`.
- Gráficos con libro incrustado: `OBJECT_SMOKE=PASS`, `WORD_CHART=PASS`.
- Se preservan XML, partes, `word/embeddings/` y relaciones con su `Id` original.
- Word abre ecuación y gráfico.

### Word

```text
WORD_COMPATIBILITY_FILES=12
WORD_COMPATIBILITY_OK=12
WORD_COMPATIBILITY_FAIL=0
WORD_COMPATIBILITY_PAGES=14
WORD_COMPATIBILITY=PASS

WORD_ROUNDTRIP_FILES=12
WORD_ROUNDTRIP=PASS
```

Word abre 12 DOCX, exporta PDF y guarda copias; Mini Word vuelve a leer las 12 copias y las reserializa.

### Exportación

- PDF propio: `PDF_EXPORT_SMOKE=PASS`.
- DOCX válido: Open XML SDK PASS.

### Accesibilidad

- `ACCESSIBILITY_SMOKE=PASS`.
- Nombres y roles en editor y pestañas.

## Verificación global

```text
VERSION_CONSISTENCY=PASS (0.0.58 Beta / v0.0.58-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT=PASS (102/102)
PDF_EXPORT_SMOKE=PASS
PROTECTION_SMOKE=PASS
ACCESSIBILITY_SMOKE=PASS
OBJECT_SMOKE=PASS
OPENXML_SDK_AUDIT=PASS
WORD_COMPATIBILITY=PASS (12 documentos)
WORD_ROUNDTRIP=PASS (12 documentos)
CLIPBOARD_SMOKE=PASS
REGRESSION=PASS
```

## Limitaciones explícitas

- No hay render nativo píxel a píxel de OMML/charts/SmartArt; se conservan y Word los renderiza.
- No hay firma digital de documento.
- La matriz Word cubre 12 documentos, no los 101 fixtures.
- En CI Word no está instalado: `WORD_COMPATIBILITY=SKIP` y `WORD_ROUNDTRIP=SKIP`.

Estas limitaciones no impiden abrir, editar, guardar y validar los formatos soportados.

## Conclusión

P0, P1 y P2 están implementados y verificados en el alcance documentado. La aplicación genera DOCX válidos, los abre con Word, conserva objetos avanzados, exporta PDF y mantiene la regresión en verde.

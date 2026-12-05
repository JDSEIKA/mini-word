# Validación externa

## LibreOffice

`tests/LibreOfficeSmoke.ps1`:

- crea un DOCX y un ODT con título, formato, color y tabla;
- los convierte con LibreOffice en modo headless;
- comprueba que el resultado sea un PDF válido.

Se ejecuta dentro de `tests/run-regression.ps1`:

```text
LIBREOFFICE_SMOKE=PASS
```

Si LibreOffice no está instalado, la prueba se omite:

```text
LIBREOFFICE_SMOKE=SKIP (LibreOffice no instalado)
```

## Word

La validación con Microsoft Word sigue siendo manual: no se automatiza porque requiere una instalación de Word y no forma parte del entorno de CI.

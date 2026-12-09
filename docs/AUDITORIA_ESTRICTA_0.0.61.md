# Auditoría estricta 0.0.61

Fecha: 2026-12-08

## Estado

- Contraseñas DOCX Agile y Standard funcionando.
- Instalador por máquina compilado con manifiesto UAC.
- Límite de tres intentos al abrir un documento protegido.

## Contraseñas

```text
PASSWORD_DOCX_SMOKE=PASS
WORD_PASSWORD=PASS (Agile + Standard)
```

- Agile: AES-256/SHA-512, 100000 iteraciones.
- Standard: AES-128/SHA-1, 50000 iteraciones.
- Word abre ambos formatos.
- Contraseña incorrecta rechazada.

## Instalador

```text
MiniWord-Setup.exe     628 KB
MiniWord-Uninstall.exe  24 KB
```

- `%ProgramFiles%\MiniWord`;
- manifiesto `requireAdministrator`;
- desinstalador;
- accesos comunes;
- alta ARP intentada solo con permisos de administrador;
- `VERSION.txt`.

La prueba UAC real y la desinstalación con permisos elevados siguen pendientes.

## Verificación

```text
VERSION_CONSISTENCY=PASS (0.0.61 Beta / v0.0.61-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT=PASS (102/102)
PDF_EXPORT_SMOKE=PASS
PROTECTION_SMOKE=PASS
ACCESSIBILITY_SMOKE=PASS
OBJECT_SMOKE=PASS
PASSWORD_DOCX_SMOKE=PASS
WORD_PASSWORD=PASS
OPENXML_SDK_AUDIT=PASS
WORD_COMPATIBILITY=PASS (12 documentos)
WORD_ROUNDTRIP=PASS (12 documentos)
REGRESSION=PASS
```

## Conclusión

La funcionalidad de contraseñas está completa y validada con Word. El instalador está implementado; falta la prueba elevada real.

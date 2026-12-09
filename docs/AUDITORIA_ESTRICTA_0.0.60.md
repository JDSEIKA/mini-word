# Auditoría estricta 0.0.60

Fecha: 2026-12-08

## Estado

- DOCX con contraseña Agile: apertura y guardado.
- DOCX Standard/legado: apertura y roundtrip.
- Instalador por máquina compilado.

## Standard/legado

Implementado y probado con un DOCX Standard generado por la propia aplicación:

```text
PASSWORD_DOCX_SMOKE=PASS
WORD_PASSWORD=PASS
```

Word abre tanto el DOCX Agile como el Standard con la contraseña correcta.

## Instalador

```text
MiniWord-Setup.exe     627 KB
MiniWord-Uninstall.exe  24 KB
```

- manifiesto `requireAdministrator`;
- instalación en `%ProgramFiles%\MiniWord`;
- desinstalador;
- accesos directos comunes.

Pendiente: alta ARP y prueba con UAC real.

## Verificación

```text
VERSION_CONSISTENCY=PASS (0.0.60 Beta / v0.0.60-beta)
CORPUS=101 OK=101 FAIL=0
PACKAGE_AUDIT=PASS (102/102)
PDF_EXPORT_SMOKE=PASS
PROTECTION_SMOKE=PASS
ACCESSIBILITY_SMOKE=PASS
OBJECT_SMOKE=PASS
PASSWORD_DOCX_SMOKE=PASS
WORD_PASSWORD=PASS (Agile + Standard)
OPENXML_SDK_AUDIT=PASS
WORD_COMPATIBILITY=PASS (12 documentos)
WORD_ROUNDTRIP=PASS (12 documentos)
REGRESSION=PASS
```

## Pendiente

- Alta ARP y prueba UAC real.
- Prueba manual de UI de apertura/guardado.
- Límite de intentos y memoria segura.

## Conclusión

La compatibilidad Word con contraseña cubre Agile y Standard. El instalador funciona en compilación; falta su verificación elevada.

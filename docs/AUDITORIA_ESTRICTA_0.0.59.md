# Auditoría estricta 0.0.59

Fecha: 2026-12-08

## Estado

- Instalador por máquina compilado.
- DOCX con contraseña Agile: apertura y guardado.
- Cifrado Standard/legado: pendiente.

## Contraseñas

Implementado:

- contenedor OLE/CFB mediante `IStorage` de Windows;
- lectura de `EncryptionInfo` y `EncryptedPackage`;
- Agile 4.4 con SHA-512, 100000 iteraciones, AES-256-CBC;
- verificación de contraseña;
- descifrado en segmentos de 4096 bytes;
- guardado Agile con verificadores, HMAC y `DataSpaces`;
- plantilla CFB embebida;
- diálogo de apertura y **Guardar con contraseña**;
- `PASSWORD_DOCX_SMOKE=PASS`;
- Word abre el DOCX cifrado: `WORD_PASSWORD=PASS`.

Pendiente:

- cifrado Standard/legado (Word 2007);
- prueba de UI completa de apertura/guardado;
- límite de intentos y memoria segura.

## Instalador

Archivos:

- `installer/Setup.cs`;
- `installer/Uninstall.cs`;
- `installer/Setup.manifest` (`requireAdministrator`);
- `installer/build-installer.ps1`.

Salida:

```text
MiniWord-Setup.exe      624 KB
MiniWord-Uninstall.exe   24 KB
```

Destino: `%ProgramFiles%\MiniWord`.
Pendiente: alta ARP, prueba con UAC real y desinstalación en máquina limpia.

## Verificación

```text
VERSION_CONSISTENCY=PASS (0.0.59 Beta / v0.0.59-beta)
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

La primera versión con contraseña Agile funciona y Word la abre. El cifrado legado y la verificación completa del instalador quedan pendientes.

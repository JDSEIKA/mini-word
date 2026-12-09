# Fase 4: instalador y documentos con contraseña

Fecha: 2026-12-08

## Decisiones

- Instalador para todos los usuarios, con UAC.
- Documentos DOCX con contraseña:
  - apertura Agile (Word moderno) y Standard (Word 2007);
  - guardado en Agile AES-256/SHA-512.

## Instalador

Archivos:

- `installer/Setup.cs`: asistente, copia payload, accesos directos y desinstalador.
- `installer/Uninstall.cs`: elimina archivos, accesos y registro.
- `installer/Setup.manifest`: `requireAdministrator`.
- `installer/build-installer.ps1`: compila `MiniWord-Setup.exe`.

Destino por defecto:

```text
%ProgramFiles%\MiniWord
```

Accesos:

- menú Inicio común;
- escritorio común, opcional.

Pendiente de verificar:

- alta en `HKLM\...\Uninstall\MiniWord`;
- desinstalación completa;
- prueba con UAC real.

## Contraseñas DOCX

Word guarda un DOCX cifrado como un contenedor OLE/CFB con:

```text
EncryptionInfo
EncryptedPackage
\x06DataSpaces
```

### Apertura Agile

1. Detectar cabecera `D0 CF 11 E0 A1 B1 1A E1`.
2. Leer `EncryptionInfo`.
3. Si versión 4.4, leer XML Agile.
4. Derivar clave:
   - SHA-512(salt + contraseña UTF-16LE);
   - 100000 iteraciones;
   - hash final con blockKey;
   - AES-256.
5. Verificar `encryptedVerifierHashInput` y `encryptedVerifierHashValue`.
6. Descifrar `EncryptedPackage` en segmentos de 4096 bytes:
   - IV = SHA-512(salt + índice)[0..15];
   - AES-CBC.
7. Entregar el ZIP resultante al lector DOCX existente.

### Apertura Standard

- Versión 3/4.
- SHA-1 y AES/RC4 según descriptor.
- Misma interfaz de contraseña.

### Guardado Agile

1. Generar DOCX en memoria.
2. Crear clave aleatoria y sales.
3. Cifrar el paquete en segmentos.
4. Generar `EncryptionInfo` con verificadores y HMAC.
5. Escribir CFB con `DataSpaces`.
6. Guardar con `AtomicFile`.

### Interfaz

- Diálogo al abrir un documento cifrado.
- Confirmación al guardar con contraseña.
- Mensaje claro si la contraseña es incorrecta.
- Nunca registrar la contraseña.
- Límite de intentos y cierre seguro.

## Pruebas

- Abrir DOCX cifrado por Word con contraseña correcta.
- Rechazar contraseña incorrecta.
- Guardar con contraseña y abrir con Word.
- Roundtrip Word.
- Verificar que un DOCX normal sigue abriendo sin diálogo.
- Regresión completa y Open XML SDK.

## Estado

- Instalador: código y compilación inicial listos; falta verificación UAC/desinstalación.
- Contraseñas: pendiente de implementación criptográfica.

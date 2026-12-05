# Firma del ejecutable

El repositorio no incluye un certificado ni una contraseña. Para firmar una release local:

```powershell
.\tools\sign-release.ps1 `
  -CertificatePath "C:\ruta\certificado.pfx" `
  -Password "contraseña" `
  -Files "dist\MiniWord.exe"
```

El script:

- localiza `signtool.exe` en PATH o en Windows Kits;
- firma con SHA-256;
- usa sello de tiempo;
- verifica con `/pa /all`.

No se firman los ZIP: hay que firmar el ejecutable antes de crear los paquetes.

La contraseña pasada por línea de comandos puede quedar en el historial. En producción usa un almacén de certificados o un runner con secretos.

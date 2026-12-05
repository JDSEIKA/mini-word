# Actualizaciones

Mini Word incluye una comprobación manual:

- **Ayuda → Buscar actualizaciones**.

Comportamiento:

- Consulta la última release pública de GitHub.
- Compara la etiqueta con `AppInfo.VersionTag`.
- Si hay una versión nueva, ofrece abrir la página de descarga.
- No descarga ni instala archivos automáticamente.
- Solo acepta una URL HTTPS de `github.com`.
- Si no hay conexión, muestra un aviso y no modifica el documento.

La comprobación no se ejecuta al arrancar; el usuario debe solicitarla.

# Integración continua

El repositorio ejecuta la regresión completa en GitHub Actions:

- `.github/workflows/regression.yml`
- Sistema: `windows-latest`.
- Compila con `build.cmd`.
- Ejecuta `tests/run-regression.ps1`.
- Comprueba que la versión de `AppInfo.cs` coincida con README, instalador y plantillas de issues.

## Ejecución local

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\run-regression.ps1
```

La comprobación de versión también puede ejecutarse sola:

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\VersionConsistency.ps1
```

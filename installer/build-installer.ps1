$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root "dist"
$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw "No se encontró csc.exe de .NET Framework 4.x." }
$mini = Join-Path $dist "MiniWord.exe"
if (-not (Test-Path $mini)) { throw "Compile primero MiniWord.exe." }
$icon = Join-Path $root "assets\MiniWord.ico"
$uninstall = Join-Path $dist "MiniWord-Uninstall.exe"
$setup = Join-Path $dist "MiniWord-Setup.exe"
$manifest = Join-Path $PSScriptRoot "Setup.manifest"

& $csc /nologo /target:winexe /optimize+ /codepage:65001 "/win32icon:$icon" `
    "/out:$uninstall" (Join-Path $PSScriptRoot "Uninstall.cs")
if ($LASTEXITCODE -ne 0) { throw "No se pudo compilar el desinstalador." }

& $csc /nologo /target:winexe /optimize+ /codepage:65001 "/win32icon:$icon" `
    "/out:$setup" `
    "/resource:$mini,MiniWord.Payload" `
    "/resource:$uninstall,MiniWord.Uninstall" `
    (Join-Path $PSScriptRoot "Setup.cs")
if ($LASTEXITCODE -ne 0) { throw "No se pudo compilar el instalador." }

Write-Host ("Instalador listo: {0} ({1} KB)" -f $setup, [Math]::Round((Get-Item $setup).Length / 1KB, 0))
Write-Host ("Desinstalador: {0}" -f $uninstall)

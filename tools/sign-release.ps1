param(
    [Parameter(Mandatory = $true)][string]$CertificatePath,
    [Parameter(Mandatory = $true)][string]$Password,
    [string]$TimestampUrl = "http://timestamp.digicert.com",
    [string[]]$Files = @("dist\MiniWord.exe")
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$certificate = Join-Path $root $CertificatePath
if (-not (Test-Path $certificate)) { throw "Certificado no encontrado: $certificate" }

$signtool = Get-Command signtool.exe -ErrorAction SilentlyContinue
if ($signtool -eq $null) {
    $candidates = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin" -Recurse -Filter signtool.exe -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match '\\x64\\signtool\.exe$' } |
        Sort-Object FullName -Descending
    if ($candidates.Count -eq 0) { throw "No se encontró signtool.exe. Instala el Windows SDK." }
    $signtool = $candidates[0].FullName
}

foreach ($relative in $Files) {
    $file = Join-Path $root $relative
    if (-not (Test-Path $file)) { throw "Archivo no encontrado: $file" }
    & $signtool sign /fd SHA256 /f $certificate /p $Password /tr $TimestampUrl /td SHA256 /d "Mini Word" $file
    if ($LASTEXITCODE -ne 0) { throw "Firma fallida: $file" }
    & $signtool verify /pa /all $file
    if ($LASTEXITCODE -ne 0) { throw "Verificación fallida: $file" }
    Write-Output "SIGNED $relative"
}

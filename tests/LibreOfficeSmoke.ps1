$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$tmp = Join-Path $root "tmp-libreoffice"
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$soffice = $null
foreach ($candidate in @(
    "C:\Program Files\LibreOffice\program\soffice.exe",
    "C:\Program Files (x86)\LibreOffice\program\soffice.exe"
)) {
    if (Test-Path $candidate) { $soffice = $candidate; break }
}
if ($soffice -eq $null) {
    $command = Get-Command soffice.exe -ErrorAction SilentlyContinue
    if ($command -ne $null) { $soffice = $command.Source }
}
if ($soffice -eq $null) {
    Write-Output "LIBREOFFICE_SMOKE=SKIP (LibreOffice no instalado)"
    exit 0
}

Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $tmp | Out-Null
$source = Get-ChildItem (Join-Path $root "src") -Recurse -Filter *.cs |
    Where-Object { $_.Name -ne "Program.cs" } |
    ForEach-Object { $_.FullName }
$sample = Join-Path $PSScriptRoot "LibreOfficeExportSample.cs"
$exe = Join-Path $tmp "LibreOfficeExportSample.exe"
& $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
    "/out:$exe" `
    /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
    $source $sample
if ($LASTEXITCODE -ne 0) { throw "LibreOffice sample compile failed" }
& $exe $tmp
if ($LASTEXITCODE -ne 0) { throw "LibreOffice sample creation failed" }

$profile = Join-Path $tmp "profile"
$profileUri = "file:///" + $profile.Replace("\", "/")
foreach ($file in @("libreoffice-sample.docx", "libreoffice-sample.odt")) {
    $path = Join-Path $tmp $file
    & $soffice "-env:UserInstallation=$profileUri" --headless --convert-to pdf --outdir $tmp $path
    if ($LASTEXITCODE -ne 0) { throw "LibreOffice conversion failed: $file" }
    $pdf = [System.IO.Path]::ChangeExtension($path, ".pdf")
    for ($wait = 0; $wait -lt 150 -and -not (Test-Path $pdf); $wait++) { Start-Sleep -Milliseconds 200 }
    if (-not (Test-Path $pdf)) { throw "LibreOffice did not create $pdf" }
    $bytes = $null
    for ($read = 0; $read -lt 50 -and $bytes -eq $null; $read++)
    {
        try { $bytes = [System.IO.File]::ReadAllBytes($pdf) }
        catch { Start-Sleep -Milliseconds 200 }
    }
    if ($bytes -eq $null) { throw "LibreOffice PDF is locked: $pdf" }
    if ($bytes.Length -lt 4 -or $bytes[0] -ne 0x25 -or $bytes[1] -ne 0x50 -or $bytes[2] -ne 0x44 -or $bytes[3] -ne 0x46) {
        throw "LibreOffice output is not a PDF: $file"
    }
}
Write-Output "LIBREOFFICE_SMOKE=PASS"
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue

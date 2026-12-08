$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$dll = Join-Path $root "tools\openxml\DocumentFormat.OpenXml.dll"
$wb = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\WPF\WindowsBase.dll"
if (-not (Test-Path $dll) -or -not (Test-Path $wb)) {
    Write-Output "OPENXML_SDK_AUDIT=SKIP (SDK/WindowsBase no disponible)"
    exit 0
}
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$source = Join-Path $PSScriptRoot "OpenXmlSdkAudit.cs"
$exe = Join-Path $root "tmp-regression\OpenXmlSdkAudit.exe"
$sdkDir = Join-Path $root "tmp-regression\sdk"
Remove-Item $sdkDir -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $sdkDir | Out-Null
$app = Join-Path $root "dist\MiniWord.exe"
& cmd.exe /c "`"$app`" --selftest `"$sdkDir`""
if (-not (Test-Path (Join-Path $sdkDir "selftest.docx"))) { throw "Mini Word selftest failed" }
& $csc /nologo /codepage:65001 /target:exe /main:P `
    "/out:$exe" `
    /r:System.dll /r:System.Core.dll /r:System.Xml.dll `
    "/r:$wb" "/r:$dll" `
    $source
if ($LASTEXITCODE -ne 0) { throw "OpenXML SDK audit compile failed" }
Copy-Item $dll (Split-Path -Parent $exe) -Force
& $exe --generated $sdkDir
if ($LASTEXITCODE -ne 0) { throw "OpenXML SDK audit found errors in generated DOCX" }
Write-Output "OPENXML_SDK_AUDIT=PASS"

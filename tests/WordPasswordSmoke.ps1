$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$path = Join-Path $root "tmp-regression\password-docx.docx"
if (-not (Test-Path $path)) {
    Write-Output "WORD_PASSWORD=SKIP (sin documento cifrado)"
    exit 0
}
$word = $null
try { $word = New-Object -ComObject Word.Application } catch {
    Write-Output "WORD_PASSWORD=SKIP (Microsoft Word no disponible)"
    exit 0
}
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($path, $false, $true, $false, "clave-segura")
    $pages = [int]$document.ComputeStatistics(2)
    $document.Close($false)
    $word.Quit()
    Write-Output "WORD_PASSWORD_PAGES=$pages"
    Write-Output "WORD_PASSWORD=PASS"
} catch {
    try { if ($word -ne $null) { $word.Quit() } } catch { }
    Write-Output ("WORD_PASSWORD=FAIL " + $_.Exception.Message)
    exit 1
}
exit 0

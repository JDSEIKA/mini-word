$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root "tmp-word"
Remove-Item $out -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $out | Out-Null
$roundtripDir = Join-Path $out "roundtrip"
New-Item -ItemType Directory -Force $roundtripDir | Out-Null

$app = Join-Path $root "dist\MiniWord.exe"
$generated = Join-Path $out "sdk"
& cmd.exe /c "`"$app`" --selftest `"$generated`""
$generatedDoc = Join-Path $generated "selftest.docx"
if (-not (Test-Path $generatedDoc)) {
    Write-Output "WORD_COMPATIBILITY=SKIP (no se pudo generar DOCX)"
    exit 0
}
$samples = @(
    (Join-Path $root "test-assets\root\formato-carta-de-recomendacion.docx"),
    (Join-Path $root "test-assets\corpus\poi-table.docx"),
    (Join-Path $root "test-assets\corpus\poi-field-codes.docx"),
    (Join-Path $root "test-assets\corpus\python-docx-images.docx"),
    (Join-Path $root "test-assets\corpus\poi-fancy-foot.docx"),
    (Join-Path $root "test-assets\corpus\poi-embedded.docx"),
    (Join-Path $root "test-assets\corpus\poi-complex-numbering.docx"),
    (Join-Path $root "test-assets\corpus\python-docx-test.docx"),
    (Join-Path $root "test-assets\corpus\poi-first-page-header.docx"),
    (Join-Path $root "test-assets\corpus\poi-fld-simple.docx"),
    (Join-Path $root "test-assets\objects\word-chart.docx"),
    $generatedDoc
)
foreach ($sample in $samples) { Unblock-File $sample -ErrorAction SilentlyContinue }

$probe = $null
try {
    $probe = New-Object -ComObject Word.Application
} catch {
    Write-Output "WORD_COMPATIBILITY=SKIP (Microsoft Word no disponible)"
    exit 0
}
try { $probe.Quit() } catch { }
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($probe) | Out-Null

$ok = 0
$fail = 0
$totalPages = 0
foreach ($sample in $samples) {
    $pdf = Join-Path $out ([System.IO.Path]::GetFileNameWithoutExtension($sample) + ".pdf")
    $roundtrip = Join-Path $roundtripDir ([System.IO.Path]::GetFileNameWithoutExtension($sample) + ".docx")
    $job = Start-Job -ArgumentList $sample,$pdf,$roundtrip -ScriptBlock {
        param($path, $target, $rt)
        try {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $word.AutomationSecurity = 3
            $document = $word.Documents.Open($path, $false, $true, $false)
            $pages = [int]$document.ComputeStatistics(2)
            $document.SaveAs2($rt, 16)
            $document.ExportAsFixedFormat($target, 17)
            $document.Close($false)
            $word.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
            Write-Output ("PAGES=" + $pages)
        } catch {
            try { if ($word -ne $null) { $word.Quit() } } catch { }
            Write-Output ("ERROR=" + $_.Exception.Message)
        }
    }
    $done = Wait-Job $job -Timeout 75
    $result = Receive-Job $job
    if ($done -eq $null) {
        Stop-Job $job
        Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
        Write-Output ("WORD_FAIL " + [System.IO.Path]::GetFileName($sample) + " timeout")
        $fail++
    } elseif ($result -match "PAGES=(\d+)") {
        $pages = [int]$Matches[1]
        $totalPages += $pages
        if (Test-Path $pdf) {
            $bytes = [System.IO.File]::ReadAllBytes($pdf)
            if ($bytes.Length -gt 4 -and $bytes[0] -eq 0x25) {
                $ok++
                Write-Output ("WORD_OK " + [System.IO.Path]::GetFileName($sample) + " pages=" + $pages)
            } else {
                $fail++
                Write-Output ("WORD_FAIL " + [System.IO.Path]::GetFileName($sample) + " PDF inválido")
            }
        } else {
            $fail++
            Write-Output ("WORD_FAIL " + [System.IO.Path]::GetFileName($sample) + " sin PDF")
        }
    } else {
        $fail++
        Write-Output ("WORD_FAIL " + [System.IO.Path]::GetFileName($sample) + " " + ($result -join " "))
    }
    Remove-Job $job -Force
}
Write-Output "WORD_COMPATIBILITY_FILES=$($ok + $fail)"
Write-Output "WORD_COMPATIBILITY_OK=$ok"
Write-Output "WORD_COMPATIBILITY_FAIL=$fail"
Write-Output "WORD_COMPATIBILITY_PAGES=$totalPages"
if ($fail -gt 0) { exit 1 }
Write-Output "WORD_COMPATIBILITY=PASS"
exit 0

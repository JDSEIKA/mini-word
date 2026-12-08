param([string]$Root = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = "Stop"
$source = Get-ChildItem (Join-Path $Root "src") -Recurse -Filter *.cs | Sort-Object FullName
$report = New-Object System.Collections.Generic.List[string]
$findings = 0
function Add-Finding([string]$level, [string]$file, [int]$line, [string]$text) {
    $script:findings++
    $script:report.Add(("{0}|{1}:{2}|{3}" -f $level, $file, $line, $text))
}
foreach ($file in $source) {
    $lines = Get-Content $file.FullName
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if ($line -cmatch '\b(TODO|FIXME|HACK|XXX)\b') { Add-Finding "INFO" $file.Name ($i + 1) ($line.Trim()) }
        if ($line -match 'catch\s*(\([^)]*\))?\s*\{\s*\}') { Add-Finding "WARN" $file.Name ($i + 1) "captura vacía" }
        if ($line -match 'Thread\.Sleep|Process\.Start|Environment\.Exit') { Add-Finding "WARN" $file.Name ($i + 1) ($line.Trim()) }
        if ($line -match 'File\.(ReadAllText|WriteAllText|ReadAllBytes)\(' -and $line -notmatch 'Encoding|path|Path') { Add-Finding "INFO" $file.Name ($i + 1) "E/S de archivo directa" }
        if ($line.Length -gt 180) { Add-Finding "INFO" $file.Name ($i + 1) ("línea larga: " + $line.Length) }
    }
}
$emptyCatch = ($report | Where-Object { $_ -like 'WARN*' }).Count
$longLines = ($report | Where-Object { $_ -like '*línea larga*' }).Count
$todos = ($report | Where-Object { $_ -like '*TODO*' -or $_ -like '*FIXME*' -or $_ -like '*HACK*' }).Count
"CODE_AUDIT_FILES=$($source.Count)"
"CODE_AUDIT_FINDINGS=$findings"
"CODE_AUDIT_TODOS=$todos"
"CODE_AUDIT_EMPTY_CATCH=$emptyCatch"
"CODE_AUDIT_LONG_LINES=$longLines"
$report | ForEach-Object { $_ }

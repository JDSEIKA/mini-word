$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$appInfo = Get-Content (Join-Path $root "src\AppInfo.cs") -Raw
$versionMatch = [regex]::Match($appInfo, 'Version\s*=\s*"([^"]+)"')
$tagMatch = [regex]::Match($appInfo, 'VersionTag\s*=\s*"([^"]+)"')
if (-not $versionMatch.Success -or -not $tagMatch.Success) {
    Write-Output "VERSION_CONSISTENCY=FAIL missing AppInfo version"
    exit 1
}
$version = $versionMatch.Groups[1].Value
$tag = $tagMatch.Groups[1].Value
$failures = New-Object System.Collections.Generic.List[string]

function Check-Contains([string]$path, [string]$text, [string]$label) {
    if (-not (Test-Path $path)) { $failures.Add("${label}: missing file") ; return }
    $content = Get-Content $path -Raw
    if ($content.IndexOf($text, [StringComparison]::Ordinal) -lt 0) {
        $failures.Add("${label}: missing '$text'")
    }
}

Check-Contains (Join-Path $root "README.md") "Versión: **$version**" "README"
Check-Contains (Join-Path $root "README.md") $tag "README tag"
Check-Contains (Join-Path $root "CONTRIBUTING.md") $version "CONTRIBUTING"
Check-Contains (Join-Path $root "installer\install.ps1") "Mini Word $version" "installer"
Check-Contains (Join-Path $root ".github\ISSUE_TEMPLATE\bug_report.yml") $version "bug template"
Check-Contains (Join-Path $root ".github\ISSUE_TEMPLATE\config.yml") $tag "issue config"
Check-Contains (Join-Path $root "docs\RELEASES.md") $version "release index"

$assembly = Get-Content (Join-Path $root "src\Properties\AssemblyInfo.cs") -Raw
$numeric = ($version -replace " Beta$", "") + ".0"
if ($assembly.IndexOf("AssemblyVersion(`"$numeric`")", [StringComparison]::Ordinal) -lt 0) {
    $failures.Add("AssemblyInfo: expected AssemblyVersion $numeric")
}

if ($failures.Count -gt 0) {
    Write-Output "VERSION_CONSISTENCY=FAIL"
    foreach ($failure in $failures) { Write-Output "  $failure" }
    exit 1
}

Write-Output "VERSION_CONSISTENCY=PASS ($version / $tag)"

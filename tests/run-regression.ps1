$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$tmp = Join-Path $root "tmp-regression"

Push-Location $root
try {
    & cmd /c build.cmd
    if ($LASTEXITCODE -ne 0) { throw "build failed" }

    & (Join-Path $PSScriptRoot "VersionConsistency.ps1")
    if ($LASTEXITCODE -ne 0) { throw "version consistency failed" }

    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Force (Join-Path $tmp "test-assets") | Out-Null
    Copy-Item ".\test-assets\sample.doc", ".\test-assets\ascii.doc" (Join-Path $tmp "test-assets") -Force

    Push-Location $tmp
    try {
        & (Join-Path $root "dist\MiniWord.exe") --selftest (Join-Path $tmp "self")
        if ($LASTEXITCODE -ne 0) { throw "selftest failed" }
    }
    finally { Pop-Location }

    $source = Get-ChildItem (Join-Path $root "src") -Recurse -Filter *.cs |
        Where-Object { $_.Name -ne "Program.cs" } |
        ForEach-Object { $_.FullName }
    $test = Join-Path $PSScriptRoot "CorpusSmoke.cs"
    $exe = Join-Path $tmp "CorpusSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$exe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $test
    if ($LASTEXITCODE -ne 0) { throw "smoke compile failed" }

    Push-Location $root
    try { & (Join-Path $tmp "CorpusSmoke.exe") }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "corpus smoke failed" }

    $uiTest = Join-Path $PSScriptRoot "UiSmoke.cs"
    $uiExe = Join-Path $tmp "UiSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$uiExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $uiTest
    if ($LASTEXITCODE -ne 0) { throw "UI smoke compile failed" }
    Push-Location $root
    try { & $uiExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "UI smoke failed" }

    $clipTest = Join-Path $PSScriptRoot "ClipboardSmoke.cs"
    $clipExe = Join-Path $tmp "ClipboardSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$clipExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $clipTest
    if ($LASTEXITCODE -ne 0) { throw "clipboard smoke compile failed" }
    Push-Location $root
    try { & $clipExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "clipboard smoke failed" }

    $featureTest = Join-Path $PSScriptRoot "FeatureAudit.cs"
    $featureExe = Join-Path $tmp "FeatureAudit.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$featureExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $featureTest
    if ($LASTEXITCODE -ne 0) { throw "feature audit compile failed" }
    Push-Location $root
    try { & $featureExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "feature audit failed" }

    $caretTest = Join-Path $PSScriptRoot "CaretSmoke.cs"
    $caretExe = Join-Path $tmp "CaretSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$caretExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $caretTest
    if ($LASTEXITCODE -ne 0) { throw "caret smoke compile failed" }
    Push-Location $root
    try { & $caretExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "caret smoke failed" }
    $autoSaveTest = Join-Path $PSScriptRoot "AutoSaveAudit.cs"
    $autoSaveExe = Join-Path $tmp "AutoSaveAudit.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$autoSaveExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $autoSaveTest
    if ($LASTEXITCODE -ne 0) { throw "autosave audit compile failed" }
    Push-Location $root
    try { & $autoSaveExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "autosave audit failed" }
    $shortcutTest = Join-Path $PSScriptRoot "ShortcutSmoke.cs"
    $shortcutExe = Join-Path $tmp "ShortcutSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$shortcutExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $shortcutTest
    if ($LASTEXITCODE -ne 0) { throw "shortcut smoke compile failed" }
    Push-Location $root
    try { & $shortcutExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "shortcut smoke failed" }
    $cellFocusTest = Join-Path $PSScriptRoot "CellFocusSmoke.cs"
    $cellFocusExe = Join-Path $tmp "CellFocusSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$cellFocusExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $cellFocusTest
    if ($LASTEXITCODE -ne 0) { throw "cell focus smoke compile failed" }
    Push-Location $root
    try { & $cellFocusExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "cell focus smoke failed" }
    $spellTableTest = Join-Path $PSScriptRoot "SpellTableSmoke.cs"
    $spellTableExe = Join-Path $tmp "SpellTableSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$spellTableExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $spellTableTest
    if ($LASTEXITCODE -ne 0) { throw "spell table smoke compile failed" }
    Push-Location $root
    try { & $spellTableExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "spell table smoke failed" }
    $cellRunsTest = Join-Path $PSScriptRoot "CellEditRunsSmoke.cs"
    $cellRunsExe = Join-Path $tmp "CellEditRunsSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$cellRunsExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $cellRunsTest
    if ($LASTEXITCODE -ne 0) { throw "cell edit runs smoke compile failed" }
    Push-Location $root
    try { & $cellRunsExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "cell edit runs smoke failed" }
    $paginationTest = Join-Path $PSScriptRoot "TablePaginationSmoke.cs"
    $paginationExe = Join-Path $tmp "TablePaginationSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$paginationExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $paginationTest
    if ($LASTEXITCODE -ne 0) { throw "table pagination smoke compile failed" }
    Push-Location $root
    try { & $paginationExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "table pagination smoke failed" }
    $updateTest = Join-Path $PSScriptRoot "UpdateCheckSmoke.cs"
    $updateExe = Join-Path $tmp "UpdateCheckSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$updateExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $updateTest
    if ($LASTEXITCODE -ne 0) { throw "update smoke compile failed" }
    Push-Location $root
    try { & $updateExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "update smoke failed" }
    $uiComponentsTest = Join-Path $PSScriptRoot "UiComponentsSmoke.cs"
    $uiComponentsExe = Join-Path $tmp "UiComponentsSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$uiComponentsExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $uiComponentsTest
    if ($LASTEXITCODE -ne 0) { throw "UI components smoke compile failed" }
    Push-Location $root
    try { & $uiComponentsExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "UI components smoke failed" }
    $bookmarkTest = Join-Path $PSScriptRoot "BookmarkFieldSmoke.cs"
    $bookmarkExe = Join-Path $tmp "BookmarkFieldSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$bookmarkExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $bookmarkTest
    if ($LASTEXITCODE -ne 0) { throw "bookmark field smoke compile failed" }
    Push-Location $root
    try { & $bookmarkExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "bookmark field smoke failed" }
    $themeTest = Join-Path $PSScriptRoot "ThemeNumberingSmoke.cs"
    $themeExe = Join-Path $tmp "ThemeNumberingSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$themeExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $themeTest
    if ($LASTEXITCODE -ne 0) { throw "theme numbering smoke compile failed" }
    Push-Location $root
    try { & $themeExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "theme numbering smoke failed" }
    $noteTest = Join-Path $PSScriptRoot "NoteLayoutSmoke.cs"
    $noteExe = Join-Path $tmp "NoteLayoutSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$noteExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $noteTest
    if ($LASTEXITCODE -ne 0) { throw "note layout smoke compile failed" }
    Push-Location $root
    try { & $noteExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "note layout smoke failed" }
    $columnTest = Join-Path $PSScriptRoot "ColumnBalanceSmoke.cs"
    $columnExe = Join-Path $tmp "ColumnBalanceSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$columnExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $columnTest
    if ($LASTEXITCODE -ne 0) { throw "column balance smoke compile failed" }
    Push-Location $root
    try { & $columnExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "column balance smoke failed" }
    $packageTest = Join-Path $PSScriptRoot "PackageAudit.cs"
    $packageExe = Join-Path $tmp "PackageAudit.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$packageExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $packageTest
    if ($LASTEXITCODE -ne 0) { throw "package audit compile failed" }
    Push-Location $root
    try { & $packageExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "package audit failed" }
    $bookmarkEditTest = Join-Path $PSScriptRoot "BookmarkEditSmoke.cs"
    $bookmarkEditExe = Join-Path $tmp "BookmarkEditSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$bookmarkEditExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $bookmarkEditTest
    if ($LASTEXITCODE -ne 0) { throw "bookmark edit smoke compile failed" }
    Push-Location $root
    try { & $bookmarkEditExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "bookmark edit smoke failed" }
    $fieldTest = Join-Path $PSScriptRoot "FieldUpdateSmoke.cs"
    $fieldExe = Join-Path $tmp "FieldUpdateSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$fieldExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $fieldTest
    if ($LASTEXITCODE -ne 0) { throw "field update smoke compile failed" }
    Push-Location $root
    try { & $fieldExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "field update smoke failed" }
    $pdfTest = Join-Path $PSScriptRoot "PdfExportSmoke.cs"
    $pdfExe = Join-Path $tmp "PdfExportSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$pdfExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $pdfTest
    if ($LASTEXITCODE -ne 0) { throw "pdf export smoke compile failed" }
    Push-Location $root
    try { & $pdfExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "pdf export smoke failed" }
    $protectionTest = Join-Path $PSScriptRoot "ProtectionSmoke.cs"
    $protectionExe = Join-Path $tmp "ProtectionSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$protectionExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $protectionTest
    if ($LASTEXITCODE -ne 0) { throw "protection smoke compile failed" }
    Push-Location $root
    try { & $protectionExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "protection smoke failed" }
    $accessTest = Join-Path $PSScriptRoot "AccessibilitySmoke.cs"
    $accessExe = Join-Path $tmp "AccessibilitySmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$accessExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $accessTest
    if ($LASTEXITCODE -ne 0) { throw "accessibility smoke compile failed" }
    Push-Location $root
    try { & $accessExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "accessibility smoke failed" }
    $objectTest = Join-Path $PSScriptRoot "ObjectPreservationSmoke.cs"
    $objectExe = Join-Path $tmp "ObjectPreservationSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$objectExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $objectTest
    if ($LASTEXITCODE -ne 0) { throw "object preservation smoke compile failed" }
    Push-Location $root
    try { & $objectExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "object preservation smoke failed" }

    $passwordTest = Join-Path $PSScriptRoot "PasswordDocxSmoke.cs"
    $passwordExe = Join-Path $tmp "PasswordDocxSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$passwordExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $passwordTest
    if ($LASTEXITCODE -ne 0) { throw "password docx smoke compile failed" }
    Push-Location $root
    try { & $passwordExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "password docx smoke failed" }

    & (Join-Path $PSScriptRoot "WordPasswordSmoke.ps1")
    if ($LASTEXITCODE -ne 0) { throw "Word password smoke failed" }

    $securityTest = Join-Path $PSScriptRoot "SecuritySmoke.cs"
    $securityExe = Join-Path $tmp "SecuritySmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$securityExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $securityTest
    if ($LASTEXITCODE -ne 0) { throw "security smoke compile failed" }
    Push-Location $root
    try { & $securityExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "security smoke failed" }

    & (Join-Path $PSScriptRoot "OpenXmlSdkAudit.ps1")
    if ($LASTEXITCODE -ne 0) { throw "OpenXML SDK audit failed" }

    & (Join-Path $PSScriptRoot "WordCompatibility.ps1")
    if ($LASTEXITCODE -ne 0) { throw "Word compatibility failed" }

    $wordReadTest = Join-Path $PSScriptRoot "WordRoundtripSmoke.cs"
    $wordReadExe = Join-Path $tmp "WordRoundtripSmoke.exe"
    & $csc /nologo /warn:4 /codepage:65001 /target:exe /main:P `
        "/out:$wordReadExe" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll `
        $source $wordReadTest
    if ($LASTEXITCODE -ne 0) { throw "word roundtrip smoke compile failed" }
    Push-Location $root
    try { & $wordReadExe }
    finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) { throw "word roundtrip smoke failed" }

    & (Join-Path $PSScriptRoot "LibreOfficeSmoke.ps1")
    if ($LASTEXITCODE -ne 0) { throw "LibreOffice smoke failed" }

    Write-Output "REGRESSION=PASS"
}
finally {
    Pop-Location
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

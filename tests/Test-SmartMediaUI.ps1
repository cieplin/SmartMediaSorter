#Requires -Version 7.0

<#
.SYNOPSIS
    Automated tests for Start-SmartMediaUI.ps1 and lib/TuiEngine.ps1 / lib/TuiTranslations.ps1.

.DESCRIPTION
    Verifies: PL/EN translation key parity, config save/load plus read-only fallback,
    CLI command-preview generation for all 5 tools, and a piped-stdin end-to-end run of the
    TUI that executes SmartMediaSorter in -WhatIf mode and exits with Q.
#>

[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Path $PSScriptRoot -Parent
. (Join-Path $repoRoot "SmartMediaCommon.ps1")
. (Join-Path $repoRoot "lib/TuiTranslations.ps1")
. (Join-Path $repoRoot "lib/TuiEngine.ps1")
. (Join-Path $repoRoot "lib/TuiDirectoryPicker.ps1")

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "ASSERTION FAILED: $Message" }
    Write-Host "[PASS] $Message" -ForegroundColor Green
}

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("SmartMediaUI_Tests_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -Path $testRoot -ItemType Directory -Force | Out-Null

try {
    Write-Host "`nTest 1: PL/EN translation key parity..." -ForegroundColor Cyan
    $tbl = Get-TuiTranslationTable
    $plKeys = @($tbl["pl"].Keys | Sort-Object)
    $enKeys = @($tbl["en"].Keys | Sort-Object)
    Assert-True ($plKeys.Count -gt 20) "Translation tables are populated ($($plKeys.Count) keys)"
    Assert-True (@(Compare-Object $plKeys $enKeys).Count -eq 0) "PL and EN tables contain identical key sets"
    [void](Set-TuiLanguage -Lang "pl"); $plText = Get-TuiText -Key $plKeys[0]
    [void](Switch-TuiLanguage)
    Assert-True ((Get-TuiLanguage) -eq "en") "Switch-TuiLanguage toggled PL -> EN"
    Assert-True ((Get-TuiText -Key $plKeys[0]) -ne $plText -or $plKeys[0] -match "^(Fmt|Key)") "Text lookup follows the active language"
    [void](Set-TuiLanguage -Lang "pl")

    Write-Host "`nTest 2: Config save/load round trip and read-only fallback..." -ForegroundColor Cyan
    $cfgPath = Join-Path $testRoot "cfg/ui.json"
    $cfg = New-DefaultTuiConfig
    $cfg.SourcePath = "/data/in"; $cfg.DestinationPath = "/data/out"; $cfg.Language = "en"
    $saved = Export-TuiConfig -Config $cfg -ConfigPath $cfgPath
    Assert-True ((-not $saved.UsedFallback) -and (Test-Path -LiteralPath $cfgPath -PathType Leaf)) "Config saved to the requested path"
    $loaded = Import-TuiConfig -ConfigPath $cfgPath
    Assert-True ($loaded.SourcePath -eq "/data/in" -and $loaded.DestinationPath -eq "/data/out" -and $loaded.Language -eq "en") "Config reloaded with identical values"
    Assert-True ($loaded.WhatIf -eq $true) "-WhatIf is ON by default"

    $blocker = Join-Path $testRoot "blocker"
    [System.IO.File]::WriteAllText($blocker, "x")
    $fb = Export-TuiConfig -Config $cfg -ConfigPath (Join-Path $blocker "ui.json")
    Assert-True ($fb.UsedFallback -and $fb.SavedPath -and (Test-Path -LiteralPath $fb.SavedPath)) "Unwritable config path falls back to the temp directory"

    Write-Host "`nTest 3: CLI command preview for all tools..." -ForegroundColor Cyan
    foreach ($tool in @("Sorter", "Duplicates", "RemoveDuplicates", "Tagger", "CloudBatchTagger", "SyncXmp", "SetAuthor")) {
        $splat = Get-TuiToolSplat -ToolId $tool -Config $cfg
        $line = Format-TuiCommandPreview -ScriptName $splat.ScriptName -Parameters $splat.Parameters -WhatIf $true
        Assert-True ($line.StartsWith(".\$($splat.ScriptName)") -and $line.EndsWith("-WhatIf") -and (Test-Path (Join-Path $repoRoot $splat.ScriptName))) "$tool preview -> $($splat.ScriptName)"
    }
    $esc = Format-TuiCommandPreview -ScriptName "X.ps1" -Parameters ([ordered]@{ Path = 'a "b" $c' })
    Assert-True ($esc -eq '.\X.ps1 -Path "a `"b`" `$c"') "Preview escapes quotes and dollar signs"

    $cfg.Tools.Tagger.FileTypeFilter = "LocalLlmSafe"
    $cfg.Tools.Tagger.IncludeExtensions = ".jpg, .png"
    $cfg.Tools.Tagger.ExcludeExtensions = ".heic"
    $cfg.Tools.Tagger.TagsDictionaryPath = "X:\Pictures\.smartmediasorter_tags.json"
    $taggerSplat = Get-TuiToolSplat -ToolId "Tagger" -Config $cfg
    $taggerPreview = Format-TuiCommandPreview -ScriptName $taggerSplat.ScriptName -Parameters $taggerSplat.Parameters -WhatIf $true
    Assert-True ($taggerPreview -match '-FileTypeFilter "LocalLlmSafe"' -and $taggerPreview -match '-IncludeExtensions "\.jpg","\.png"' -and $taggerPreview -match '-ExcludeExtensions "\.heic"' -and $taggerPreview -match '-TagsDictionaryPath "X:\\Pictures\\\.smartmediasorter_tags\.json"') "Tagger preview includes FileTypeFilter, IncludeExtensions, ExcludeExtensions, and TagsDictionaryPath"

    $cfg.Tools.CloudBatchTagger.ProviderMode = "OpenCodePaidBatch"
    $cfg.Tools.CloudBatchTagger.Action = "SubmitOnly"
    $cfg.Tools.CloudBatchTagger.EnvFile = "C:\keys\.env"
    $batchSplat = Get-TuiToolSplat -ToolId "CloudBatchTagger" -Config $cfg
    $batchPreview = Format-TuiCommandPreview -ScriptName $batchSplat.ScriptName -Parameters $batchSplat.Parameters -WhatIf $true
    Assert-True ($batchPreview -match '-ProviderMode "OpenCodePaidBatch"' -and $batchPreview -match '-Action "SubmitOnly"' -and $batchPreview -match '-EnvFile "C:\\keys\\\.env"') "CloudBatchTagger preview includes ProviderMode, Action, and EnvFile"

    $cfg.Tools.SyncXmp.ThrottleLimit = 12
    $syncXmpSplat = Get-TuiToolSplat -ToolId "SyncXmp" -Config $cfg
    $syncXmpPreview = Format-TuiCommandPreview -ScriptName $syncXmpSplat.ScriptName -Parameters $syncXmpSplat.Parameters -WhatIf $true
    Assert-True ($syncXmpPreview -match '-ThrottleLimit 12') "SyncXmp preview includes ThrottleLimit"

    $cfg.Tools.SetAuthor.Author = "Łukasz Ciepliński"
    $cfg.Tools.SetAuthor.Force = $true
    $cfg.Tools.SetAuthor.ThrottleLimit = 6
    $setAuthorSplat = Get-TuiToolSplat -ToolId "SetAuthor" -Config $cfg
    $setAuthorPreview = Format-TuiCommandPreview -ScriptName $setAuthorSplat.ScriptName -Parameters $setAuthorSplat.Parameters -WhatIf $true
    Assert-True ($setAuthorPreview -match '-Author "Łukasz Ciepliński"' -and $setAuthorPreview -match '-Force' -and $setAuthorPreview -match '-ThrottleLimit 6') "SetAuthor preview includes Author, Force, and ThrottleLimit"

    Write-Host "`nTest 4: Piped-stdin end-to-end run (Sorter -WhatIf, quit with Q)..." -ForegroundColor Cyan
    $src = Join-Path $testRoot "src"; $dst = Join-Path $testRoot "dst"
    New-Item -Path $src, $dst -ItemType Directory -Force | Out-Null
    $e2eCfg = Join-Path $testRoot "e2e.json"
    $pwshExe = (Get-Process -Id $PID).Path
    $out = "1`nR`n`nQ`nQ`n" | & $pwshExe -NoProfile -File (Join-Path $repoRoot "Start-SmartMediaUI.ps1") -Language en -SourcePath $src -DestinationPath $dst -ConfigPath $e2eCfg 2>&1 | Out-String
    Assert-True ($LASTEXITCODE -eq 0) "TUI exited cleanly with code 0"
    Assert-True ($out -match "SmartMediaSorter\.ps1 -SourcePath" -and $out -match "-WhatIf") "TUI showed the CLI preview with -WhatIf"
    Assert-True (Test-Path -LiteralPath $e2eCfg -PathType Leaf) "TUI persisted settings on exit"
    Assert-True (@(Get-ChildItem -LiteralPath $dst -Force -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike "*.json" }).Count -eq 0) "-WhatIf run left the destination untouched"

    Write-Host "`nALL SMARTMEDIA UI TESTS PASSED SUCCESSFULLY!" -ForegroundColor Green
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}

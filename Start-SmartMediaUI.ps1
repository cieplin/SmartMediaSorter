#Requires -Version 7.0

<#
.SYNOPSIS
    Bilingual (PL / EN) interactive Text User Interface (TUI) for the SmartMediaSorter toolkit.

.DESCRIPTION
    Provides an arrow-key and hotkey driven console dashboard (with automatic line-input fallback
    for SSH pipes and automated tests) covering all 6 SmartMediaSorter tools:
      1. SmartMediaSorter.ps1       (EXIF photo sorting & renaming)
      2. Find-MediaDuplicates.ps1   (3-stage duplicate detection & isolation)
      3. Remove-DuplicateFolders.ps1(Recoverable removal of _Duplicates folders)
      4. Tag-MediaPhotos.ps1        (Hybrid Cloud/Local GPU/NAS AI photo auto-tagging)
      5. Sync-MediaXmpSidecars.ps1  (ON1/Lightroom <-> digiKam/Immich XMP & DNG sync)
      6. Set-MediaAuthor.ps1        (Author & Copyright writer for RAW + paired JPG + existing XMP)

    Persists preferences in .smartmediasorter_ui.json (with automatic /tmp fallback in read-only
    Docker containers) and starts with -WhatIf ENABLED by default on first launch for safety.

.PARAMETER Language
    Optional UI language override ("pl" or "en"). Defaults to persisted setting or "pl".

.PARAMETER SourcePath
    Optional override for the initial Source directory.

.PARAMETER DestinationPath
    Optional override for the initial Target / Library directory.

.PARAMETER ConfigPath
    Optional path to the UI settings JSON file (defaults to .smartmediasorter_ui.json).

.PARAMETER Live
    If specified, starts with -WhatIf disabled (LIVE execution mode).

.PARAMETER NonInteractive
    Forces line-based standard input reading (automatically enabled when stdin is redirected).
#>

[CmdletBinding()]
param(
    [Parameter()]
    [ValidateSet("", "pl", "en")]
    [string]$Language = "",

    [Parameter()]
    [string]$SourcePath = "",

    [Parameter()]
    [string]$DestinationPath = "",

    [Parameter()]
    [string]$ConfigPath = "",

    [Parameter()]
    [switch]$Live,

    [Parameter()]
    [switch]$NonInteractive
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

foreach ($relModule in @("SmartMediaCommon.ps1", "lib/TuiTranslations.ps1", "lib/TuiEngine.ps1", "lib/TuiDirectoryPicker.ps1")) {
    $modPath = Join-Path -Path $PSScriptRoot -ChildPath $relModule
    if (-not (Test-Path -LiteralPath $modPath -PathType Leaf)) {
        throw "Required module not found: '$modPath'"
    }
    . $modPath
}

Set-TuiNonInteractiveMode -Enabled ([bool]$NonInteractive -or [Console]::IsInputRedirected)
$uiConfig = Import-TuiConfig -ConfigPath $ConfigPath -DefaultConfigDir $PSScriptRoot

if (-not [string]::IsNullOrWhiteSpace($Language)) { $uiConfig.Language = $Language.ToLowerInvariant() }
if (-not [string]::IsNullOrWhiteSpace($SourcePath)) { $uiConfig.SourcePath = $SourcePath }
if (-not [string]::IsNullOrWhiteSpace($DestinationPath)) { $uiConfig.DestinationPath = $DestinationPath }
if ($Live) { $uiConfig.WhatIf = $false }
[void](Set-TuiLanguage -Lang $uiConfig.Language)
$script:FallbackNotified = $false

function Save-TuiState {
    $saveRes = Export-TuiConfig -Config $uiConfig -ConfigPath $ConfigPath -DefaultConfigDir $PSScriptRoot
    if ($saveRes.UsedFallback -and -not $script:FallbackNotified -and -not [string]::IsNullOrWhiteSpace($saveRes.SavedPath)) {
        $script:FallbackNotified = $true
        Write-Host ("  [i] {0}" -f (Get-TuiText -Key "ConfigFallbackNote" -FormatArgs @($saveRes.SavedPath))) -ForegroundColor DarkYellow
    }
}

function Get-TuiToolFieldDefinitions {
    param([Parameter(Mandatory = $true)][string]$ToolId)
    switch ($ToolId) {
        "Sorter" {
            return @(
                @{ Kind = "ConfigDir"; Prop = "SourcePath"; LabelKey = "FldSourcePath" }
                @{ Kind = "ConfigDir"; Prop = "DestinationPath"; LabelKey = "FldDestPath" }
                @{ Kind = "Bool"; Prop = "CopyOnly"; LabelKey = "FldCopyOnly" }
                @{ Kind = "Bool"; Prop = "Recurse"; LabelKey = "FldRecurse" }
                @{ Kind = "Cycle"; Prop = "DatabaseMode"; LabelKey = "FldDatabaseMode"; Choices = @("Standard", "RebuildDatabase", "NoDatabase") }
            )
        }
        "Duplicates" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "ToolDir"; Prop = "ReferencePath"; FallbackProp = "DestinationPath"; LabelKey = "FldReferencePath" }
                @{ Kind = "Bool"; Prop = "NameMatchOnly"; LabelKey = "FldNameMatchOnly" }
                @{ Kind = "Int"; Prop = "MaxPerceptualDistance"; Min = 0; Max = 16; LabelKey = "FldMaxPerceptual" }
                @{ Kind = "Int"; Prop = "ThrottleLimit"; Min = 1; Max = 64; LabelKey = "FldThrottleLimit" }
                @{ Kind = "String"; Prop = "DuplicateFolderName"; AllowEmpty = $false; LabelKey = "FldDupFolderName" }
                @{ Kind = "Cycle"; Prop = "DatabaseMode"; LabelKey = "FldDatabaseMode"; Choices = @("Standard", "RebuildDatabase", "NoDatabase") }
            )
        }
        "RemoveDuplicates" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "Cycle"; Prop = "Mode"; LabelKey = "FldRemoveMode"; Choices = @("Auto", "RecycleBin", "TrashFolder") }
                @{ Kind = "Bool"; Prop = "Force"; LabelKey = "FldForce" }
                @{ Kind = "Int"; Prop = "ThrottleLimit"; Min = 1; Max = 64; LabelKey = "FldThrottleLimit" }
                @{ Kind = "String"; Prop = "DuplicateFolderName"; AllowEmpty = $false; LabelKey = "FldDupFolderName" }
            )
        }
        "Tagger" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "Cycle"; Prop = "RoutingMode"; LabelKey = "FldRoutingMode"; Choices = @("CloudWithLocalFallback", "LocalFirst", "CloudOnly", "LocalOnly") }
                @{ Kind = "String"; Prop = "CloudModel"; AllowEmpty = $false; LabelKey = "FldCloudModel" }
                @{ Kind = "Cycle"; Prop = "LocalProvider"; LabelKey = "FldLocalProvider"; Choices = @("LlamaCpp", "Ollama", "OpenAICompatible") }
                @{ Kind = "String"; Prop = "LocalGpuEndpoint"; AllowEmpty = $false; LabelKey = "FldLocalGpuUrl" }
                @{ Kind = "String"; Prop = "NasFallbackEndpoint"; AllowEmpty = $true; LabelKey = "FldNasUrl" }
                @{ Kind = "Cycle"; Prop = "TagLanguage"; LabelKey = "FldTagLang"; Choices = @("pl", "en", "de") }
                @{ Kind = "Int"; Prop = "MaxTags"; Min = 1; Max = 20; LabelKey = "FldMaxTags" }
                @{ Kind = "Cycle"; Prop = "ExistingTagMode"; LabelKey = "FldExistingTagMode"; Choices = @("Complete", "Skip", "Overwrite") }
                @{ Kind = "Cycle"; Prop = "RawSidecarNaming"; LabelKey = "FldRawSidecarNaming"; Choices = @("Auto", "Both", "BaseName", "FullName") }
                @{ Kind = "Cycle"; Prop = "FileTypeFilter"; LabelKey = "FldFileTypeFilter"; Choices = @("AllPhotos", "LocalLlmSafe", "RasterOnly", "RawOnly") }
                @{ Kind = "String"; Prop = "IncludeExtensions"; AllowEmpty = $true; LabelKey = "FldIncludeExts" }
                @{ Kind = "String"; Prop = "ExcludeExtensions"; AllowEmpty = $true; LabelKey = "FldExcludeExts" }
                @{ Kind = "String"; Prop = "TagsDictionaryPath"; AllowEmpty = $true; LabelKey = "FldTagsDictPath" }
                @{ Kind = "Bool"; Prop = "ForceRetag"; LabelKey = "FldForceRetag" }
            )
        }
        "CloudBatchTagger" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "Cycle"; Prop = "ProviderMode"; LabelKey = "FldBatchProviderMode"; Choices = @("GooglePaidBatch", "GoogleFree", "OpenCodePaidBatch", "OpenCodeFree") }
                @{ Kind = "Cycle"; Prop = "Action"; LabelKey = "FldBatchAction"; Choices = @("SubmitAndWait", "SubmitOnly", "Collect", "Status", "Cancel") }
                @{ Kind = "String"; Prop = "Model"; AllowEmpty = $true; LabelKey = "FldBatchModel" }
                @{ Kind = "String"; Prop = "EnvFile"; AllowEmpty = $true; LabelKey = "FldEnvFile" }
                @{ Kind = "Int"; Prop = "BatchChunkSize"; Min = 1; Max = 5000; LabelKey = "FldBatchChunkSize" }
                @{ Kind = "Int"; Prop = "RequestsPerMinute"; Min = 1; Max = 120; LabelKey = "FldRequestsPerMinute" }
                @{ Kind = "Int"; Prop = "MaxRequestsPerRun"; Min = 0; Max = 100000; LabelKey = "FldMaxRequestsPerRun" }
                @{ Kind = "Cycle"; Prop = "TagLanguage"; LabelKey = "FldTagLang"; Choices = @("pl", "en", "de") }
                @{ Kind = "Int"; Prop = "MaxTags"; Min = 1; Max = 20; LabelKey = "FldMaxTags" }
                @{ Kind = "Cycle"; Prop = "ExistingTagMode"; LabelKey = "FldExistingTagMode"; Choices = @("Complete", "Skip", "Overwrite") }
                @{ Kind = "Cycle"; Prop = "RawSidecarNaming"; LabelKey = "FldRawSidecarNaming"; Choices = @("Auto", "Both", "BaseName", "FullName") }
                @{ Kind = "Cycle"; Prop = "FileTypeFilter"; LabelKey = "FldFileTypeFilter"; Choices = @("AllPhotos", "LocalLlmSafe", "RasterOnly", "RawOnly") }
                @{ Kind = "String"; Prop = "TagsDictionaryPath"; AllowEmpty = $true; LabelKey = "FldTagsDictPath" }
                @{ Kind = "Bool"; Prop = "ForceRetag"; LabelKey = "FldForceRetag" }
            )
        }
        "SyncXmp" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "Cycle"; Prop = "Mode"; LabelKey = "FldSyncMode"; Choices = @("SyncBoth", "FullNameToBaseName", "BaseNameToFullName") }
                @{ Kind = "Bool"; Prop = "EmbedDngFromSidecar"; LabelKey = "FldEmbedDng" }
                @{ Kind = "Bool"; Prop = "RemoveSourceSidecar"; LabelKey = "FldRemoveSrcXmp" }
                @{ Kind = "Int"; Prop = "ThrottleLimit"; Min = 1; Max = 64; LabelKey = "FldThrottleLimit" }
            )
        }
        "SetAuthor" {
            return @(
                @{ Kind = "TargetScope"; LabelKey = "FldTargetScope" }
                @{ Kind = "TargetBrowse"; LabelKey = "FldBrowseTarget" }
                @{ Kind = "String"; Prop = "Author"; AllowEmpty = $false; LabelKey = "FldAuthorName" }
                @{ Kind = "Bool"; Prop = "IncludeCopyright"; LabelKey = "FldIncludeCopyright" }
                @{ Kind = "String"; Prop = "Copyright"; AllowEmpty = $true; LabelKey = "FldCopyrightText" }
                @{ Kind = "Bool"; Prop = "Force"; LabelKey = "FldForceAuthor" }
                @{ Kind = "Bool"; Prop = "UpdatePairedJpg"; LabelKey = "FldUpdatePairedJpg" }
                @{ Kind = "Bool"; Prop = "UpdateExistingXmp"; LabelKey = "FldUpdateExistingXmp" }
                @{ Kind = "Int"; Prop = "ThrottleLimit"; Min = 1; Max = 64; LabelKey = "FldThrottleLimit" }
            )
        }
    }
}

function Format-TuiFieldDisplay {
    param([hashtable]$Field, [hashtable]$Config, [hashtable]$Opts)
    switch ($Field.Kind) {
        "ConfigDir"    { return [string]$Config[$Field.Prop] }
        "TargetBrowse" { return (Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $Opts) }
        "TargetScope"  {
            switch ($Opts.TargetSelection) {
                "Source" { return ("{0} ({1})" -f (Get-TuiText -Key "TargetSourceLabel"), $Config.SourcePath) }
                "Custom" { return ("{0} ({1})" -f (Get-TuiText -Key "TargetCustomLabel"), (Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $Opts)) }
                default  { return ("{0} ({1})" -f (Get-TuiText -Key "TargetDestLabel"), $Config.DestinationPath) }
            }
        }
        "ToolDir" {
            $v = [string]$Opts[$Field.Prop]
            return $(if (-not [string]::IsNullOrWhiteSpace($v)) { $v } else { [string]$Config[$Field.FallbackProp] })
        }
        "Bool"   { return $(if ($Opts[$Field.Prop]) { Get-TuiText -Key "BoolYes" } else { Get-TuiText -Key "BoolNo" }) }
        "Cycle"  { return [string]$Opts[$Field.Prop] }
        "Int"    { return [string]$Opts[$Field.Prop] }
        "String" {
            $v = [string]$Opts[$Field.Prop]
            return $(if ([string]::IsNullOrWhiteSpace($v)) { Get-TuiText -Key "UnsetValue" } else { $v })
        }
    }
}

function Edit-TuiField {
    param([hashtable]$Field, [hashtable]$Config, [hashtable]$Opts)
    $label = Get-TuiText -Key $Field.LabelKey
    switch ($Field.Kind) {
        "ConfigDir" {
            $Config[$Field.Prop] = Select-TuiDirectory -InitialPath ([string]$Config[$Field.Prop]) -Title $label -Config $Config
        }
        "TargetScope" {
            $order = @("Destination", "Source", "Custom")
            $idx = [Array]::IndexOf($order, [string]$Opts.TargetSelection)
            $next = $order[($idx + 1) % $order.Count]
            $Opts.TargetSelection = $next
            if ($next -eq "Custom" -and [string]::IsNullOrWhiteSpace([string]$Opts.CustomPath)) {
                $Opts.CustomPath = Select-TuiDirectory -InitialPath ([string]$Config.DestinationPath) -Title $label -Config $Config
            }
        }
        "TargetBrowse" {
            $curr = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $Opts
            $picked = Select-TuiDirectory -InitialPath $curr -Title $label -Config $Config
            if ($picked -eq $Config.DestinationPath) { $Opts.TargetSelection = "Destination" }
            elseif ($picked -eq $Config.SourcePath) { $Opts.TargetSelection = "Source" }
            else { $Opts.TargetSelection = "Custom"; $Opts.CustomPath = $picked }
        }
        "ToolDir" {
            $curr = if (-not [string]::IsNullOrWhiteSpace([string]$Opts[$Field.Prop])) { [string]$Opts[$Field.Prop] } else { [string]$Config[$Field.FallbackProp] }
            $Opts[$Field.Prop] = Select-TuiDirectory -InitialPath $curr -Title $label -Config $Config
        }
        "Bool" { $Opts[$Field.Prop] = -not [bool]$Opts[$Field.Prop] }
        "Cycle" {
            $choices = [string[]]$Field.Choices
            $idx = [Array]::IndexOf($choices, [string]$Opts[$Field.Prop])
            $Opts[$Field.Prop] = $choices[($idx + 1) % $choices.Count]
        }
        "Int" {
            $raw = Read-TuiLine -Prompt (Get-TuiText -Key "PromptIntRange" -FormatArgs @($Field.Min, $Field.Max, $Opts[$Field.Prop]))
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $parsedInt = 0
                if ([int]::TryParse($raw.Trim(), [ref]$parsedInt) -and $parsedInt -ge $Field.Min -and $parsedInt -le $Field.Max) {
                    $Opts[$Field.Prop] = $parsedInt
                }
                else {
                    Write-Host ("  {0}" -f (Get-TuiText -Key "InvalidNumber" -FormatArgs @($Field.Min, $Field.Max))) -ForegroundColor Red
                    Read-TuiPause
                }
            }
        }
        "String" {
            $hint = if ($Field.AllowEmpty) { Get-TuiText -Key "PromptClearHint" } else { "" }
            $currDisp = if ([string]::IsNullOrWhiteSpace([string]$Opts[$Field.Prop])) { Get-TuiText -Key "UnsetValue" } else { [string]$Opts[$Field.Prop] }
            $raw = Read-TuiLine -Prompt (Get-TuiText -Key "PromptString" -FormatArgs @($label, $currDisp, $hint))
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $trimmed = $raw.Trim()
                if ($Field.AllowEmpty -and $trimmed -eq "-") { $Opts[$Field.Prop] = "" }
                else { $Opts[$Field.Prop] = $trimmed }
            }
        }
    }
    Save-TuiState
}

function Invoke-TuiToolScreen {
    param([string]$ToolId, [string]$TitleKey)
    $fields = @(Get-TuiToolFieldDefinitions -ToolId $ToolId)
    $opts = $uiConfig.Tools[$ToolId]
    $sel = 0

    while ($true) {
        Clear-TuiScreen
        Write-TuiHeader -Config $uiConfig -Subtitle (Get-TuiText -Key $TitleKey)
        Write-Host ("  {0}" -f (Get-TuiText -Key "ToolOptionsHeader")) -ForegroundColor Gray
        Write-Host ""

        for ($i = 0; $i -lt $fields.Count; $i++) {
            $f = $fields[$i]
            $valText = Format-TuiFieldDisplay -Field $f -Config $uiConfig -Opts $opts
            $prefix = if ($i -eq $sel) { " >" } else { "  " }
            $fg = if ($i -eq $sel) { "Cyan" } else { "White" }
            Write-Host ("{0} {1,2}. {2,-54}: " -f $prefix, ($i + 1), (Get-TuiText -Key $f.LabelKey)) -NoNewline -ForegroundColor $fg
            Write-Host $valText -ForegroundColor $(if ($i -eq $sel) { "Yellow" } else { "Cyan" })
        }

        $splatInfo = Get-TuiToolSplat -ToolId $ToolId -Config $uiConfig
        $previewCmd = Format-TuiCommandPreview -ScriptName $splatInfo.ScriptName -Parameters $splatInfo.Parameters -WhatIf $uiConfig.WhatIf
        Write-Host ""
        Write-Host ("  {0}" -f (Get-TuiText -Key "ToolPreviewHeader")) -ForegroundColor DarkGray
        Write-Host ("    {0}" -f $previewCmd) -ForegroundColor Green
        Write-Host ""
        Write-Host ("  {0}" -f (Get-TuiText -Key "ToolFooter")) -ForegroundColor DarkYellow

        $act = Read-TuiInputAction
        if ($act.Kind -eq "Back") { return "Back" }
        if ($act.Kind -eq "EOF" -or ($act.Kind -eq "Hotkey" -and $act.Key -eq "Q")) { return "Quit" }
        if ($act.Kind -eq "Up") { $sel = ($sel - 1 + $fields.Count) % $fields.Count; continue }
        if ($act.Kind -eq "Down") { $sel = ($sel + 1) % $fields.Count; continue }
        if ($act.Kind -in @("Enter", "Space")) { Edit-TuiField -Field $fields[$sel] -Config $uiConfig -Opts $opts; continue }
        if ($act.Kind -eq "Number" -and $act.Number -ge 1 -and $act.Number -le $fields.Count) {
            $sel = $act.Number - 1
            Edit-TuiField -Field $fields[$sel] -Config $uiConfig -Opts $opts
            continue
        }
        if ($act.Kind -eq "Hotkey") {
            switch ($act.Key) {
                "W" { $uiConfig.WhatIf = -not $uiConfig.WhatIf; Save-TuiState }
                "L" { $uiConfig.Language = Switch-TuiLanguage; Save-TuiState }
                "R" {
                    $scriptPath = Join-Path -Path $PSScriptRoot -ChildPath $splatInfo.ScriptName
                    $invokeParams = @{}
                    foreach ($k in $splatInfo.Parameters.Keys) { $invokeParams[$k] = $splatInfo.Parameters[$k] }
                    $invokeParams["WhatIf"] = [bool]$uiConfig.WhatIf
                    Write-Host ""
                    Write-Host ("─" * 78) -ForegroundColor DarkCyan
                    Write-Host ("  {0}" -f (Get-TuiText -Key "RunStarting" -FormatArgs @($previewCmd))) -ForegroundColor Cyan
                    Write-Host ("─" * 78) -ForegroundColor DarkCyan
                    try {
                        & $scriptPath @invokeParams
                        Write-Host ("`n  [OK] {0}" -f (Get-TuiText -Key "RunFinishedOk")) -ForegroundColor Green
                    }
                    catch {
                        Write-Host ("`n  [!] {0}" -f (Get-TuiText -Key "RunFailed" -FormatArgs @($_.Exception.Message))) -ForegroundColor Red
                    }
                    Save-TuiState
                    Read-TuiPause
                }
            }
        }
    }
}

function Invoke-TuiDirectoriesScreen {
    $sel = 0
    $itemKeys = @("DirEditSource", "DirEditDest", "DirSwapPaths", "DirResetDefaults")
    while ($true) {
        Clear-TuiScreen
        Write-TuiHeader -Config $uiConfig -Subtitle (Get-TuiText -Key "DirScreenTitle")
        Write-Host ""
        for ($i = 0; $i -lt $itemKeys.Count; $i++) {
            $prefix = if ($i -eq $sel) { " >" } else { "  " }
            $fg = if ($i -eq $sel) { "Cyan" } else { "White" }
            Write-Host ("{0} {1}. {2}" -f $prefix, ($i + 1), (Get-TuiText -Key $itemKeys[$i])) -ForegroundColor $fg
        }
        Write-Host ""
        Write-Host ("  {0}" -f (Get-TuiText -Key "DirScreenFooter")) -ForegroundColor DarkYellow

        $act = Read-TuiInputAction
        if ($act.Kind -eq "Back") { return "Back" }
        if ($act.Kind -eq "EOF" -or ($act.Kind -eq "Hotkey" -and $act.Key -eq "Q")) { return "Quit" }
        if ($act.Kind -eq "Up") { $sel = ($sel - 1 + $itemKeys.Count) % $itemKeys.Count; continue }
        if ($act.Kind -eq "Down") { $sel = ($sel + 1) % $itemKeys.Count; continue }

        $choiceIdx = -1
        if ($act.Kind -in @("Enter", "Space")) { $choiceIdx = $sel }
        elseif ($act.Kind -eq "Number" -and $act.Number -ge 1 -and $act.Number -le $itemKeys.Count) { $choiceIdx = $act.Number - 1; $sel = $choiceIdx }
        elseif ($act.Kind -eq "Hotkey") {
            if ($act.Key -eq "W") { $uiConfig.WhatIf = -not $uiConfig.WhatIf; Save-TuiState }
            elseif ($act.Key -eq "L") { $uiConfig.Language = Switch-TuiLanguage; Save-TuiState }
        }

        switch ($choiceIdx) {
            0 { $uiConfig.SourcePath = Select-TuiDirectory -InitialPath $uiConfig.SourcePath -Title (Get-TuiText -Key "DirEditSource") -Config $uiConfig; Save-TuiState }
            1 { $uiConfig.DestinationPath = Select-TuiDirectory -InitialPath $uiConfig.DestinationPath -Title (Get-TuiText -Key "DirEditDest") -Config $uiConfig; Save-TuiState }
            2 { $tmp = $uiConfig.SourcePath; $uiConfig.SourcePath = $uiConfig.DestinationPath; $uiConfig.DestinationPath = $tmp; Save-TuiState }
            3 { $defs = Get-TuiDefaultPaths; $uiConfig.SourcePath = $defs.SourcePath; $uiConfig.DestinationPath = $defs.DestinationPath; Save-TuiState }
        }
    }
}

$mainItems = @(
    @{ Key = "1"; ToolId = "Sorter";           TitleKey = "Menu1Title" }
    @{ Key = "2"; ToolId = "Duplicates";       TitleKey = "Menu2Title" }
    @{ Key = "3"; ToolId = "RemoveDuplicates"; TitleKey = "Menu3Title" }
    @{ Key = "4"; ToolId = "Tagger";           TitleKey = "Menu4Title" }
    @{ Key = "5"; ToolId = "SyncXmp";          TitleKey = "Menu5Title" }
    @{ Key = "6"; ToolId = "SetAuthor";        TitleKey = "Menu6Title" }
    @{ Key = "7"; ToolId = "CloudBatchTagger"; TitleKey = "Menu7BatchTitle" }
    @{ Key = "8"; ToolId = "Dirs";             TitleKey = "Menu8Title" }
    @{ Key = "Q"; ToolId = "Quit";             TitleKey = "MenuQuit" }
)

$mainSel = 0
while ($true) {
    Clear-TuiScreen
    Write-TuiHeader -Config $uiConfig
    Write-Host ("  {0}" -f (Get-TuiText -Key "MainMenuHeader")) -ForegroundColor Gray
    Write-Host ""

    for ($i = 0; $i -lt $mainItems.Count; $i++) {
        $item = $mainItems[$i]
        $prefix = if ($i -eq $mainSel) { " >" } else { "  " }
        $fg = if ($i -eq $mainSel) { "Cyan" } else { "White" }
        Write-Host ("{0} [{1}] {2}" -f $prefix, $item.Key, (Get-TuiText -Key $item.TitleKey)) -ForegroundColor $fg
    }

    Write-Host ""
    Write-Host ("  {0}" -f (Get-TuiText -Key "MainMenuFooter")) -ForegroundColor DarkYellow

    $act = Read-TuiInputAction
    if ($act.Kind -eq "EOF" -or ($act.Kind -eq "Hotkey" -and $act.Key -eq "Q")) { break }
    if ($act.Kind -eq "Up") { $mainSel = ($mainSel - 1 + $mainItems.Count) % $mainItems.Count; continue }
    if ($act.Kind -eq "Down") { $mainSel = ($mainSel + 1) % $mainItems.Count; continue }

    $activateIdx = -1
    if ($act.Kind -in @("Enter", "Space")) {
        $activateIdx = $mainSel
    }
    elseif ($act.Kind -eq "Number" -and $act.Number -ge 1 -and $act.Number -le 8) {
        $activateIdx = $act.Number - 1
        $mainSel = $activateIdx
    }
    elseif ($act.Kind -eq "Hotkey") {
        if ($act.Key -eq "W") { $uiConfig.WhatIf = -not $uiConfig.WhatIf; Save-TuiState; continue }
        if ($act.Key -eq "L") { $uiConfig.Language = Switch-TuiLanguage; Save-TuiState; continue }
    }

    if ($activateIdx -ge 0) {
        $chosen = $mainItems[$activateIdx]
        if ($chosen.ToolId -eq "Quit") { break }
        $subResult = if ($chosen.ToolId -eq "Dirs") {
            Invoke-TuiDirectoriesScreen
        }
        else {
            Invoke-TuiToolScreen -ToolId $chosen.ToolId -TitleKey $chosen.TitleKey
        }
        if ($subResult -eq "Quit") { break }
    }
}

Save-TuiState
Write-Host ""
Write-Host ("  {0}" -f (Get-TuiText -Key "Goodbye")) -ForegroundColor Green

#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Core TUI engine for SmartMediaSorter: console/piped input, ANSI rendering, folder navigator,
    persistent .smartmediasorter_ui.json configuration (with read-only tmpfs fallback), and CLI preview.
#>

$script:TuiNonInteractive = $false

function Set-TuiNonInteractiveMode {
    param([Parameter(Mandatory = $true)][bool]$Enabled)
    $script:TuiNonInteractive = $Enabled
}

function Test-TuiNonInteractive {
    return ($script:TuiNonInteractive -or [Console]::IsInputRedirected)
}

function Get-TuiDefaultPaths {
    $envTagsDict = [Environment]::GetEnvironmentVariable("SMARTMEDIA_TAGS_DICTIONARY_PATH")
    if ($IsWindows) {
        return @{
            SourcePath         = "X:\Photos"
            DestinationPath    = "X:\Pictures"
            TagsDictionaryPath = if (-not [string]::IsNullOrWhiteSpace($envTagsDict)) { $envTagsDict.Trim() } else { "X:\Pictures\.smartmediasorter_tags.json" }
        }
    }
    $linuxPhotosExists = Test-Path -LiteralPath "/photos" -PathType Container
    return @{
        SourcePath         = if ($linuxPhotosExists) { "/photos" } else { (Get-Location).Path }
        DestinationPath    = "/photos"
        TagsDictionaryPath = if (-not [string]::IsNullOrWhiteSpace($envTagsDict)) { $envTagsDict.Trim() } else { "/photos/.smartmediasorter_tags.json" }
    }
}

function Get-TuiDriveRoots {
    $roots = [System.Collections.Generic.List[string]]::new()
    if ($IsWindows) {
        foreach ($drv in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
            if (-not [string]::IsNullOrWhiteSpace($drv.Root) -and -not $roots.Contains($drv.Root)) {
                $roots.Add($drv.Root)
            }
        }
    }
    else {
        foreach ($candidate in @("/photos", $HOME, "/")) {
            if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate -PathType Container)) {
                if (-not $roots.Contains($candidate)) { $roots.Add($candidate) }
            }
        }
        foreach ($mountBase in @("/mnt", "/media", "/volume1")) {
            if (Test-Path -LiteralPath $mountBase -PathType Container) {
                if (-not $roots.Contains($mountBase)) { $roots.Add($mountBase) }
            }
        }
    }
    if ($roots.Count -eq 0) { $roots.Add((Get-Location).Path) }
    return ,$roots.ToArray()
}

function New-DefaultTuiConfig {
    param([Parameter()][ValidateSet("pl", "en")][string]$Language = "pl")
    $defaults = Get-TuiDefaultPaths
    return @{
        Language        = $Language.ToLowerInvariant()
        SourcePath      = $defaults.SourcePath
        DestinationPath = $defaults.DestinationPath
        WhatIf          = $true
        Tools           = @{
            Sorter = @{
                CopyOnly     = $false
                Recurse      = $true
                DatabaseMode = "Standard"
            }
            Duplicates = @{
                TargetSelection       = "Destination"
                CustomPath            = ""
                ReferencePath         = ""
                NameMatchOnly         = $false
                MaxPerceptualDistance = 4
                ThrottleLimit         = 8
                DuplicateFolderName   = "_Duplicates"
                DatabaseMode          = "Standard"
            }
            RemoveDuplicates = @{
                TargetSelection     = "Destination"
                CustomPath          = ""
                Mode                = "Auto"
                Force               = $false
                ThrottleLimit       = 8
                DuplicateFolderName = "_Duplicates"
            }
            Tagger = @{
                TargetSelection     = "Destination"
                CustomPath          = ""
                RoutingMode         = "CloudWithLocalFallback"
                CloudModel          = "gemini-4-hydrogen"
                LocalProvider       = "LlamaCpp"
                LocalGpuEndpoint    = "http://localhost:8080"
                NasFallbackEndpoint = ""
                TagLanguage         = "pl"
                MaxTags             = 8
                ExistingTagMode     = "Complete"
                RawSidecarNaming    = "Auto"
                FileTypeFilter      = "AllPhotos"
                IncludeExtensions   = ""
                ExcludeExtensions   = ""
                TagsDictionaryPath  = $defaults.TagsDictionaryPath
                ForceRetag          = $false
            }
            CloudBatchTagger = @{
                TargetSelection    = "Destination"
                CustomPath         = ""
                ProviderMode       = "GooglePaidBatch"
                Action             = "SubmitAndWait"
                Model              = ""
                EnvFile            = ""
                BatchChunkSize     = 200
                RequestsPerMinute  = 6
                MaxRequestsPerRun  = 0
                TagLanguage        = "pl"
                MaxTags            = 8
                ExistingTagMode    = "Complete"
                RawSidecarNaming   = "Auto"
                FileTypeFilter     = "AllPhotos"
                TagsDictionaryPath = $defaults.TagsDictionaryPath
                ForceRetag         = $false
            }
            SyncXmp = @{
                TargetSelection     = "Destination"
                CustomPath          = ""
                Mode                = "SyncBoth"
                EmbedDngFromSidecar = $true
                RemoveSourceSidecar = $false
                ThrottleLimit       = 8
            }
            SetAuthor = @{
                TargetSelection   = "Destination"
                CustomPath        = ""
                Author            = "Łukasz Ciepliński"
                IncludeCopyright  = $true
                Copyright         = ""
                Force             = $false
                UpdatePairedJpg   = $true
                UpdateExistingXmp = $true
                ThrottleLimit     = 8
            }
        }
    }
}

function Import-TuiConfig {
    param(
        [Parameter()][string]$ConfigPath = "",
        [Parameter()][string]$DefaultConfigDir = $PSScriptRoot
    )

    $cfg = New-DefaultTuiConfig
    $candidates = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
        $candidates.Add($ConfigPath)
    }
    elseif (-not [string]::IsNullOrWhiteSpace($DefaultConfigDir)) {
        $candidates.Add((Join-Path -Path $DefaultConfigDir -ChildPath ".smartmediasorter_ui.json"))
    }
    $candidates.Add((Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ".smartmediasorter_ui.json"))

    $loadedPath = $null
    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) {
            $loadedPath = $cand
            break
        }
    }
    if ($null -eq $loadedPath) { return $cfg }

    try {
        $rawJson = [System.IO.File]::ReadAllText($loadedPath, [System.Text.Encoding]::UTF8)
        $parsed = $rawJson | ConvertFrom-Json -ErrorAction Stop
        if ($null -eq $parsed) { return $cfg }

        if ($parsed.PSObject.Properties.Match("Language").Count -gt 0 -and $parsed.Language -in @("pl", "en")) {
            $cfg.Language = ([string]$parsed.Language).ToLowerInvariant()
        }
        foreach ($strProp in @("SourcePath", "DestinationPath")) {
            if ($parsed.PSObject.Properties.Match($strProp).Count -gt 0 -and -not [string]::IsNullOrWhiteSpace([string]$parsed.$strProp)) {
                $cfg[$strProp] = [string]$parsed.$strProp
            }
        }
        if ($parsed.PSObject.Properties.Match("WhatIf").Count -gt 0 -and $null -ne $parsed.WhatIf) {
            $cfg.WhatIf = [bool]$parsed.WhatIf
        }
        if ($parsed.PSObject.Properties.Match("Tools").Count -gt 0 -and $null -ne $parsed.Tools) {
            foreach ($toolName in @($cfg.Tools.Keys)) {
                if ($parsed.Tools.PSObject.Properties.Match($toolName).Count -gt 0 -and $null -ne $parsed.Tools.$toolName) {
                    $srcTool = $parsed.Tools.$toolName
                    $dstTool = $cfg.Tools[$toolName]
                    foreach ($optKey in @($dstTool.Keys)) {
                        if ($srcTool.PSObject.Properties.Match($optKey).Count -gt 0 -and $null -ne $srcTool.$optKey) {
                            $defaultVal = $dstTool[$optKey]
                            if ($defaultVal -is [bool]) { $dstTool[$optKey] = [bool]$srcTool.$optKey }
                            elseif ($defaultVal -is [int]) { $dstTool[$optKey] = [int]$srcTool.$optKey }
                            else { $dstTool[$optKey] = [string]$srcTool.$optKey }
                        }
                    }
                }
            }
        }
    }
    catch {
        # Corrupted or unreadable UI config falls back safely to defaults
    }
    return $cfg
}

function Export-TuiConfig {
    param(
        [Parameter(Mandatory = $true)][hashtable]$Config,
        [Parameter()][string]$ConfigPath = "",
        [Parameter()][string]$DefaultConfigDir = $PSScriptRoot
    )

    $preferredPath = if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
        $ConfigPath
    }
    else {
        Join-Path -Path $DefaultConfigDir -ChildPath ".smartmediasorter_ui.json"
    }
    $fallbackPath = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ".smartmediasorter_ui.json"
    $jsonText = $Config | ConvertTo-Json -Depth 6
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)

    try {
        $parentDir = Split-Path -Path $preferredPath -Parent
        if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            [void][System.IO.Directory]::CreateDirectory($parentDir)
        }
        [System.IO.File]::WriteAllText($preferredPath, $jsonText, $utf8NoBom)
        return [PSCustomObject]@{ SavedPath = $preferredPath; UsedFallback = $false }
    }
    catch {
        try {
            [System.IO.File]::WriteAllText($fallbackPath, $jsonText, $utf8NoBom)
            return [PSCustomObject]@{ SavedPath = $fallbackPath; UsedFallback = $true }
        }
        catch {
            return [PSCustomObject]@{ SavedPath = $null; UsedFallback = $true }
        }
    }
}

function Clear-TuiScreen {
    if (-not (Test-TuiNonInteractive) -and -not [Console]::IsOutputRedirected) {
        try { Clear-Host } catch { }
    }
}

function Read-TuiLine {
    param([Parameter()][string]$Prompt = "")
    if (-not [string]::IsNullOrEmpty($Prompt)) {
        Write-Host ("{0}: " -f $Prompt) -NoNewline -ForegroundColor Cyan
    }
    if (Test-TuiNonInteractive) {
        $line = [Console]::In.ReadLine()
        Write-Host ""
        return $line
    }
    return [Console]::ReadLine()
}

function Read-TuiPause {
    Write-Host ""
    [void](Read-TuiLine -Prompt (Get-TuiText -Key "PressEnterContinue"))
}

function ConvertFrom-TuiLineToken {
    param([AllowNull()][string]$RawLine)
    if ($null -eq $RawLine) {
        return @{ Kind = "EOF"; Key = "Q"; Number = -1 }
    }
    $trimmed = $RawLine.Trim()
    if ($trimmed.Length -eq 0) {
        return @{ Kind = "Enter"; Key = "ENTER"; Number = -1 }
    }
    $upper = $trimmed.ToUpperInvariant()
    switch ($upper) {
        "UP"    { return @{ Kind = "Up"; Key = "UP"; Number = -1 } }
        "K"     { return @{ Kind = "Up"; Key = "UP"; Number = -1 } }
        "DOWN"  { return @{ Kind = "Down"; Key = "DOWN"; Number = -1 } }
        "J"     { return @{ Kind = "Down"; Key = "DOWN"; Number = -1 } }
        "SPACE" { return @{ Kind = "Space"; Key = "SPACE"; Number = -1 } }
        "ESC"   { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
        "BACK"  { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
        "B"     { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
        "0"     { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
    }
    if ($trimmed -match '^\d+$') {
        return @{ Kind = "Number"; Key = $trimmed; Number = [int]$trimmed }
    }
    return @{ Kind = "Hotkey"; Key = $upper; Number = -1 }
}

function Read-TuiInputAction {
    param([Parameter()][string]$PromptKey = "PromptChoice")

    if (Test-TuiNonInteractive) {
        $raw = Read-TuiLine -Prompt (Get-TuiText -Key $PromptKey)
        return (ConvertFrom-TuiLineToken -RawLine $raw)
    }

    try {
        $keyInfo = [Console]::ReadKey($true)
    }
    catch {
        $script:TuiNonInteractive = $true
        $raw = Read-TuiLine -Prompt (Get-TuiText -Key $PromptKey)
        return (ConvertFrom-TuiLineToken -RawLine $raw)
    }

    switch ($keyInfo.Key) {
        "UpArrow"   { return @{ Kind = "Up"; Key = "UP"; Number = -1 } }
        "DownArrow" { return @{ Kind = "Down"; Key = "DOWN"; Number = -1 } }
        "Enter"     { return @{ Kind = "Enter"; Key = "ENTER"; Number = -1 } }
        "Spacebar"  { return @{ Kind = "Space"; Key = "SPACE"; Number = -1 } }
        "Escape"    { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
        "Backspace" { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
    }

    $ch = [string]$keyInfo.KeyChar
    if ($ch -eq "0") {
        return @{ Kind = "Back"; Key = "B"; Number = 0 }
    }
    if ($ch -match '^[1-9]$') {
        return @{ Kind = "Number"; Key = $ch; Number = [int]$ch }
    }
    if (-not [string]::IsNullOrWhiteSpace($ch)) {
        $up = $ch.ToUpperInvariant()
        if ($up -eq "B") { return @{ Kind = "Back"; Key = "B"; Number = 0 } }
        return @{ Kind = "Hotkey"; Key = $up; Number = -1 }
    }
    return @{ Kind = "Unknown"; Key = ""; Number = -1 }
}

function Write-TuiHeader {
    param(
        [Parameter(Mandatory = $true)][hashtable]$Config,
        [Parameter()][string]$Subtitle = ""
    )

    $line = "═" * 78
    Write-Host $line -ForegroundColor DarkCyan
    Write-Host ("  {0}" -f (Get-TuiText -Key "AppTitle")) -ForegroundColor Cyan
    if (-not [string]::IsNullOrWhiteSpace($Subtitle)) {
        Write-Host ("  » {0}" -f $Subtitle) -ForegroundColor White
    }
    Write-Host ("─" * 78) -ForegroundColor DarkGray

    $srcExists = Test-Path -LiteralPath $Config.SourcePath -PathType Container
    $srcBadge = if ($srcExists) { "[{0}]" -f (Get-TuiText -Key "StatusOk") } else { "[{0}]" -f (Get-TuiText -Key "StatusMissing") }
    $srcColor = if ($srcExists) { "Green" } else { "Yellow" }
    Write-Host ("  {0,-28}: {1} " -f (Get-TuiText -Key "HeaderSource"), $Config.SourcePath) -NoNewline
    Write-Host $srcBadge -ForegroundColor $srcColor

    $dstExists = Test-Path -LiteralPath $Config.DestinationPath -PathType Container
    $dstBadge = if ($dstExists) { "[{0}]" -f (Get-TuiText -Key "StatusOk") } else { "[{0}]" -f (Get-TuiText -Key "StatusMissing") }
    $dstColor = if ($dstExists) { "Green" } else { "Yellow" }
    $dbPath = Join-Path -Path $Config.DestinationPath -ChildPath ".smartmediasorter_db.json"
    $dbExists = $dstExists -and (Test-Path -LiteralPath $dbPath -PathType Leaf)
    $dbBadge = if ($dbExists) { "[{0}]" -f (Get-TuiText -Key "DbReady") } else { "[{0}]" -f (Get-TuiText -Key "DbNew") }
    Write-Host ("  {0,-28}: {1} " -f (Get-TuiText -Key "HeaderDest"), $Config.DestinationPath) -NoNewline
    Write-Host ("{0} " -f $dstBadge) -NoNewline -ForegroundColor $dstColor
    Write-Host $dbBadge -ForegroundColor $(if ($dbExists) { "Cyan" } else { "DarkGray" })

    Write-Host ("  {0,-28}: " -f (Get-TuiText -Key "HeaderMode")) -NoNewline
    if ($Config.WhatIf) {
        Write-Host ("[W] {0}" -f (Get-TuiText -Key "WhatIfOn")) -ForegroundColor Green
    }
    else {
        Write-Host ("[W] {0}" -f (Get-TuiText -Key "WhatIfLive")) -ForegroundColor Yellow
    }

    Write-Host ("  {0,-28}: [L] {1}" -f (Get-TuiText -Key "HeaderLang"), (Get-TuiText -Key "LangName")) -ForegroundColor Gray
    Write-Host $line -ForegroundColor DarkCyan
}

function Resolve-TuiEffectiveTargetPath {
    param(
        [Parameter(Mandatory = $true)][hashtable]$Config,
        [Parameter(Mandatory = $true)][hashtable]$ToolOptions
    )
    if ($ToolOptions.TargetSelection -eq "Source") { return [string]$Config.SourcePath }
    if ($ToolOptions.TargetSelection -eq "Custom" -and -not [string]::IsNullOrWhiteSpace([string]$ToolOptions.CustomPath)) {
        return [string]$ToolOptions.CustomPath
    }
    return [string]$Config.DestinationPath
}

function Get-TuiToolSplat {
    param(
        [Parameter(Mandatory = $true)][string]$ToolId,
        [Parameter(Mandatory = $true)][hashtable]$Config
    )

    $p = [ordered]@{}
    switch -Regex ($ToolId) {
        '^(Sorter|SmartMediaSorter(\.ps1)?)$' {
            $scriptName = "SmartMediaSorter.ps1"
            $o = $Config.Tools.Sorter
            $p["SourcePath"] = [string]$Config.SourcePath
            $p["DestinationPath"] = [string]$Config.DestinationPath
            if ($o.CopyOnly) { $p["CopyOnly"] = [switch]::new($true) }
            if (-not $o.Recurse) { $p["Recurse"] = $false }
            if ($o.DatabaseMode -eq "RebuildDatabase") { $p["RebuildDatabase"] = [switch]::new($true) }
            elseif ($o.DatabaseMode -eq "NoDatabase") { $p["NoDatabase"] = [switch]::new($true) }
        }
        '^(Duplicates|Find-MediaDuplicates(\.ps1)?)$' {
            $scriptName = "Find-MediaDuplicates.ps1"
            $o = $Config.Tools.Duplicates
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["ReferencePath"] = if (-not [string]::IsNullOrWhiteSpace($o.ReferencePath)) { [string]$o.ReferencePath } else { [string]$Config.DestinationPath }
            if ($o.NameMatchOnly) { $p["NameMatchOnly"] = [switch]::new($true) }
            $p["MaxPerceptualDistance"] = [int]$o.MaxPerceptualDistance
            $p["ThrottleLimit"] = [int]$o.ThrottleLimit
            $p["DuplicateFolderName"] = [string]$o.DuplicateFolderName
            if ($o.DatabaseMode -eq "RebuildDatabase") { $p["RebuildDatabase"] = [switch]::new($true) }
            elseif ($o.DatabaseMode -eq "NoDatabase") { $p["NoDatabase"] = [switch]::new($true) }
        }
        '^(RemoveDuplicates|Remove-DuplicateFolders(\.ps1)?)$' {
            $scriptName = "Remove-DuplicateFolders.ps1"
            $o = $Config.Tools.RemoveDuplicates
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["Mode"] = [string]$o.Mode
            if ($o.Force) { $p["Force"] = [switch]::new($true) }
            $p["ThrottleLimit"] = [int]$o.ThrottleLimit
            $p["DuplicateFolderName"] = [string]$o.DuplicateFolderName
        }
        '^(Tagger|Tag-MediaPhotos(\.ps1)?)$' {
            $scriptName = "Tag-MediaPhotos.ps1"
            $o = $Config.Tools.Tagger
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["RoutingMode"] = [string]$o.RoutingMode
            $p["CloudModel"] = [string]$o.CloudModel
            $p["LocalProvider"] = [string]$o.LocalProvider
            if (-not [string]::IsNullOrWhiteSpace($o.LocalGpuEndpoint)) { $p["LocalGpuEndpoint"] = [string]$o.LocalGpuEndpoint }
            if (-not [string]::IsNullOrWhiteSpace($o.NasFallbackEndpoint)) { $p["NasFallbackEndpoint"] = [string]$o.NasFallbackEndpoint }
            $p["Language"] = [string]$o.TagLanguage
            $p["MaxTags"] = [int]$o.MaxTags
            $p["ExistingTagMode"] = [string]$o.ExistingTagMode
            $p["RawSidecarNaming"] = [string]$o.RawSidecarNaming
            if (-not [string]::IsNullOrWhiteSpace($o.FileTypeFilter) -and $o.FileTypeFilter -ne "AllPhotos") {
                $p["FileTypeFilter"] = [string]$o.FileTypeFilter
            }
            if (-not [string]::IsNullOrWhiteSpace($o.IncludeExtensions)) {
                $inclArr = @(([string]$o.IncludeExtensions -split '[,;\s]+') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                if ($inclArr.Count -gt 0) { $p["IncludeExtensions"] = $inclArr }
            }
            if (-not [string]::IsNullOrWhiteSpace($o.ExcludeExtensions)) {
                $exclArr = @(([string]$o.ExcludeExtensions -split '[,;\s]+') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                if ($exclArr.Count -gt 0) { $p["ExcludeExtensions"] = $exclArr }
            }
            if (-not [string]::IsNullOrWhiteSpace($o.TagsDictionaryPath)) {
                $p["TagsDictionaryPath"] = [string]$o.TagsDictionaryPath
            }
            if ($o.ForceRetag) { $p["ForceRetag"] = [switch]::new($true) }
        }
        '^(CloudBatchTagger|Tag-MediaPhotosBatch(\.ps1)?)$' {
            $scriptName = "Tag-MediaPhotosBatch.ps1"
            $o = $Config.Tools.CloudBatchTagger
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["ProviderMode"] = [string]$o.ProviderMode
            $p["Action"] = [string]$o.Action
            if (-not [string]::IsNullOrWhiteSpace($o.Model)) { $p["Model"] = [string]$o.Model }
            if (-not [string]::IsNullOrWhiteSpace($o.EnvFile)) { $p["EnvFile"] = [string]$o.EnvFile }
            $p["BatchChunkSize"] = [int]$o.BatchChunkSize
            $p["RequestsPerMinute"] = [int]$o.RequestsPerMinute
            if ([int]$o.MaxRequestsPerRun -gt 0) { $p["MaxRequestsPerRun"] = [int]$o.MaxRequestsPerRun }
            $p["Language"] = [string]$o.TagLanguage
            $p["MaxTags"] = [int]$o.MaxTags
            $p["ExistingTagMode"] = [string]$o.ExistingTagMode
            $p["RawSidecarNaming"] = [string]$o.RawSidecarNaming
            if (-not [string]::IsNullOrWhiteSpace($o.FileTypeFilter) -and $o.FileTypeFilter -ne "AllPhotos") {
                $p["FileTypeFilter"] = [string]$o.FileTypeFilter
            }
            if (-not [string]::IsNullOrWhiteSpace($o.TagsDictionaryPath)) {
                $p["TagsDictionaryPath"] = [string]$o.TagsDictionaryPath
            }
            if ($o.ForceRetag) { $p["ForceRetag"] = [switch]::new($true) }
        }
        '^(SyncXmp|Sync-MediaXmpSidecars(\.ps1)?)$' {
            $scriptName = "Sync-MediaXmpSidecars.ps1"
            $o = $Config.Tools.SyncXmp
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["Mode"] = [string]$o.Mode
            $p["EmbedDngFromSidecar"] = [bool]$o.EmbedDngFromSidecar
            $p["ThrottleLimit"] = [int]$o.ThrottleLimit
            if ($o.RemoveSourceSidecar) { $p["RemoveSourceSidecar"] = [switch]::new($true) }
        }
        '^(SetAuthor|Set-MediaAuthor(\.ps1)?)$' {
            $scriptName = "Set-MediaAuthor.ps1"
            $o = $Config.Tools.SetAuthor
            $p["Path"] = Resolve-TuiEffectiveTargetPath -Config $Config -ToolOptions $o
            $p["Author"] = [string]$o.Author
            $p["IncludeCopyright"] = [bool]$o.IncludeCopyright
            if (-not [string]::IsNullOrWhiteSpace($o.Copyright)) { $p["Copyright"] = [string]$o.Copyright }
            if ($o.Force) { $p["Force"] = [switch]::new($true) }
            if (-not $o.UpdatePairedJpg) { $p["UpdatePairedJpg"] = $false }
            if (-not $o.UpdateExistingXmp) { $p["UpdateExistingXmp"] = $false }
            $p["ThrottleLimit"] = [int]$o.ThrottleLimit
        }
        default { throw "Unknown TUI ToolId: '$ToolId'" }
    }
    return [PSCustomObject]@{ ScriptName = $scriptName; Parameters = $p }
}

function Format-TuiCommandPreview {
    param(
        [Parameter(Mandatory = $true)][string]$ScriptName,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Parameters,
        [Parameter()][bool]$WhatIf = $false
    )

    $parts = [System.Collections.Generic.List[string]]::new()
    $parts.Add(".\$ScriptName")
    foreach ($key in $Parameters.Keys) {
        $val = $Parameters[$key]
        if ($null -eq $val) { continue }
        if ($val -is [System.Management.Automation.SwitchParameter]) {
            if ($val.IsPresent) { $parts.Add("-$key") }
        }
        elseif ($val -is [bool]) {
            $parts.Add(("-{0}:`${1}" -f $key, $val.ToString().ToLowerInvariant()))
        }
        elseif ($val -is [string]) {
            $escaped = $val -replace '`', '``' -replace '"', '`"' -replace '\$', '`$'
            $parts.Add(("-{0} `"{1}`"" -f $key, $escaped))
        }
        elseif ($val -is [System.Array]) {
            $items = @($val | ForEach-Object {
                $escaped = ([string]$_) -replace '`', '``' -replace '"', '`"' -replace '\$', '`$'
                "`"$escaped`""
            })
            if ($items.Count -gt 0) { $parts.Add(("-{0} {1}" -f $key, ($items -join ","))) }
        }
        else {
            $parts.Add(("-{0} {1}" -f $key, $val))
        }
    }
    if ($WhatIf -and -not $Parameters.Contains("WhatIf")) {
        $parts.Add("-WhatIf")
    }
    return ($parts -join " ")
}

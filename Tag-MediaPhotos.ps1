#Requires -Version 7.0
<#
.SYNOPSIS
    Automatically tags photos (up to 8 consistent tags per photo / JPG+RAW pair) using AI vision
    with hybrid cloud-to-local routing, cross-project Google Cloud Billing budget tracking (65% cap),
    existing-tag vocabulary reuse, immutable People-tag protection, and safe ExifTool writing.
.EXAMPLE
    .\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2025\2025-08" -WhatIf -Verbose
.EXAMPLE
    .\Tag-MediaPhotos.ps1 -Path "X:\Pictures" -RoutingMode LocalFirst -LocalGpuEndpoint "http://localhost:8080"
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)][ValidateNotNullOrEmpty()][string]$Path = "X:\Pictures",
    [Parameter()][bool]$Recurse = $true,
    [Parameter()][ValidateNotNullOrEmpty()][string]$DuplicateFolderName = "_Duplicates",
    [Parameter()][ValidateSet("CloudWithLocalFallback", "LocalFirst", "CloudOnly", "LocalOnly")][string]$RoutingMode = "CloudWithLocalFallback",
    [Parameter()][ValidateNotNullOrEmpty()][string]$CloudModel = "gemini-4-hydrogen",
    [Parameter()][ValidateSet("low", "medium", "high", "xhigh")][string]$GeminiThinkingLevel = "low",
    [Parameter()][ValidateNotNullOrEmpty()][string]$ApiKeyEnvVar = "GEMINI_API_KEY",
    [Parameter()][ValidateNotNullOrEmpty()][string]$GeminiApiBaseUrl = "https://generativelanguage.googleapis.com",
    [Parameter()][ValidateRange(0.01, 100000.0)][decimal]$MonthlyCloudBudgetUsd = 10.00,
    [Parameter()][ValidateRange(1, 100)][int]$CloudBudgetThresholdPercent = 65,
    [Parameter()][decimal]$SyncMonthSpentUsd = -1,
    [Parameter()][ValidateSet("Auto", "PubSubBudget", "BigQueryExport", "LocalLedgerOnly")][string]$CloudSpendSyncMode = "Auto",
    [Parameter()][string]$GcpServiceAccountKeyPath = $env:GOOGLE_APPLICATION_CREDENTIALS,
    [Parameter()][string]$GcpBudgetPubSubSubscription = $env:SMARTMEDIA_BUDGET_SUBSCRIPTION,
    [Parameter()][string]$GcpBigQueryBillingTable = $env:SMARTMEDIA_BQ_BILLING_TABLE,
    [Parameter()][ValidateRange(60, 86400)][int]$CloudSyncIntervalSeconds = 600,
    [Parameter()][string]$GcpOAuthTokenUrl = "https://oauth2.googleapis.com/token",
    [Parameter()][string]$GcpPubSubApiBaseUrl = "https://pubsub.googleapis.com",
    [Parameter()][string]$GcpBigQueryApiBaseUrl = "https://bigquery.googleapis.com",
    [Parameter()][string]$BudgetLedgerPath = "",
    [Parameter()][ValidateSet("LlamaCpp", "Ollama", "OpenAICompatible")][string]$LocalProvider = "LlamaCpp",
    [Parameter()][string]$LocalGpuEndpoint = "http://localhost:8080",
    [Parameter()][string]$LocalGpuModel = "qwen2.5-vl-7b",
    [Parameter()][string]$NasFallbackEndpoint = "",
    [Parameter()][string]$NasFallbackModel = "",
    [Parameter()][string]$LocalApiKeyEnvVar = "",
    [Parameter()][ValidateNotNullOrEmpty()][string]$Language = "pl",
    [Parameter()][ValidateRange(1, 20)][int]$MaxTags = 8,
    [Parameter()][ValidateSet("Complete", "Skip", "Overwrite")][string]$ExistingTagMode = "Complete",
    [Parameter()][switch]$LockVocabulary,
    [Parameter()][ValidateSet("SidecarXmp", "Embed")][string]$RawWriteMode = "SidecarXmp",
    [Parameter()][ValidateSet("Auto", "FullName", "BaseName", "Both")][string]$RawSidecarNaming = "Auto",
    [Parameter()][bool]$PreserveFileModifyDate = $false,
    [Parameter()][string]$TagsDictionaryPath = "",
    [Parameter()][string]$DatabasePath = "",
    [Parameter()][switch]$NoDatabase,
    [Parameter()][switch]$ForceRetag,
    [Parameter()][ValidateSet("AllPhotos", "LocalLlmSafe", "RasterOnly", "RawOnly")][string]$FileTypeFilter = "AllPhotos",
    [Parameter()][AllowEmptyCollection()][string[]]$IncludeExtensions = @(),
    [Parameter()][AllowEmptyCollection()][string[]]$ExcludeExtensions = @(),
    [Parameter()][ValidateNotNullOrEmpty()][string]$ExifToolPath = "exiftool",
    [Parameter()][ValidateRange(256, 4096)][int]$MaxImageDimension = 1024,
    [Parameter()][ValidateRange(0, 500)][int]$MaxPromptVocabularyTags = 80,
    [Parameter()][ValidateRange(0, 60000)][int]$RequestDelayMs = 0,
    [Parameter()][ValidateRange(10, 600)][int]$HttpTimeoutSeconds = 120,
    [Parameter()][string]$LogPath = "",
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

foreach ($relModule in @("SmartMediaCommon.ps1", "lib/TagVocabulary.ps1", "lib/AiVisionAndBilling.ps1")) {
    $modPath = Join-Path -Path $PSScriptRoot -ChildPath $relModule
    if (-not (Test-Path -LiteralPath $modPath -PathType Leaf)) { throw "Required shared module not found: '$modPath'" }
    . $modPath
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $LogPath = Join-Path -Path $scriptRoot -ChildPath "TagMediaPhotos_$((Get-Date).ToString('yyyyMMdd_HHmmss')).log"
}
$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) { New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null }
if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) { New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null }

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    Write-SorterLog -Message "Target directory does not exist: '$Path'" -Level "ERROR" -LogFile $LogPath
    throw "Target directory does not exist: '$Path'"
}
$resolvedPath = Get-NormalizedPath -Path (Resolve-Path -LiteralPath $Path).Path
if (Test-IsRecycleBinOrTrashPath -Path $resolvedPath) {
    Write-SorterLog -Message "Refusing to run: path '$resolvedPath' is inside a Recycle Bin or trash directory." -Level "ERROR" -LogFile $LogPath
    throw "Refusing to run: path '$resolvedPath' is inside a Recycle Bin or trash directory."
}

$resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
if ($null -eq $resolvedExifTool) {
    Write-SorterLog -Message "ExifTool ('$ExifToolPath') is required for reading and safely writing UTF-8 EXIF/IPTC/XMP tags." -Level "ERROR" -LogFile $LogPath
    throw "ExifTool ('$ExifToolPath') is required for Tag-MediaPhotos.ps1. Install ExifTool and ensure it is in PATH."
}

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) { $DatabasePath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_db.json" }
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath))              { $DatabasePath = Get-NormalizedPath -Path $DatabasePath }
$tagsDictResolution = Resolve-DefaultTagsDictionaryPath -ConfiguredPath $TagsDictionaryPath -FallbackDirectory $resolvedPath
$TagsDictionaryPath = $tagsDictResolution.Path
$BudgetLedgerPath   = if ([string]::IsNullOrWhiteSpace($BudgetLedgerPath))   { Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_budget.json" } else { Get-NormalizedPath -Path $BudgetLedgerPath }

$geminiApiKey = if (-not [string]::IsNullOrWhiteSpace($ApiKeyEnvVar))      { [Environment]::GetEnvironmentVariable($ApiKeyEnvVar) }      else { "" }
$localApiKey  = if (-not [string]::IsNullOrWhiteSpace($LocalApiKeyEnvVar)) { [Environment]::GetEnvironmentVariable($LocalApiKeyEnvVar) } else { "" }
Register-SecretForScrubbing -SecretValue $geminiApiKey
Register-SecretForScrubbing -SecretValue $localApiKey

$effectiveNasModel = if (-not [string]::IsNullOrWhiteSpace($NasFallbackModel)) { $NasFallbackModel } else { $LocalGpuModel }
$cloudBudgetCapUsd = [Math]::Round($MonthlyCloudBudgetUsd * ([decimal]$CloudBudgetThresholdPercent / 100.0), 4)
$currentMonthKey   = [datetime]::UtcNow.ToString("yyyy-MM")

Write-SorterLog -Message "Starting Tag-MediaPhotos (Path='$resolvedPath', TagsDictionary='$TagsDictionaryPath' [$($tagsDictResolution.Source)], RoutingMode=$RoutingMode, CloudModel=$CloudModel, Thinking=$GeminiThinkingLevel, BudgetCap=`$$cloudBudgetCapUsd/$MonthlyCloudBudgetUsd, Local=$LocalProvider@$LocalGpuEndpoint, Lang=$Language, MaxTags=$MaxTags, ExistingTagMode=$ExistingTagMode, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath
if ($tagsDictResolution.Source -eq "LocalFallback") {
    Write-SorterLog -Message "Central tags dictionary root is unavailable; using local fallback '$TagsDictionaryPath'. Set -TagsDictionaryPath or SMARTMEDIA_TAGS_DICTIONARY_PATH to configure a central path." -Level "WARN" -LogFile $LogPath
}

$sorterDb      = if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) { Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath } else { New-EmptySorterDatabase }
$tagDictionary = Import-TagDictionary -DictPath $TagsDictionaryPath -Lang $Language -LogFile $LogPath
$budgetLedger  = Import-BudgetLedger -LedgerPath $BudgetLedgerPath -BudgetUsd $MonthlyCloudBudgetUsd -ThresholdPct $CloudBudgetThresholdPercent -LogFile $LogPath
$monthBudget   = Get-OrCreateMonthBudgetRecord -Ledger $budgetLedger -MonthKey $currentMonthKey

if ($SyncMonthSpentUsd -ge 0) {
    $monthBudget["CloudReportedSpentUsd"] = [double][Math]::Round($SyncMonthSpentUsd, 6)
    $monthBudget["CloudReportedAtUtc"]    = [datetime]::UtcNow.ToString("o")
    $monthBudget["CloudSyncSource"]       = "ManualSyncParam"
    if ([decimal]$monthBudget["EffectiveSpentUsd"] -lt $SyncMonthSpentUsd) { $monthBudget["EffectiveSpentUsd"] = [double][Math]::Round($SyncMonthSpentUsd, 6) }
}

$gcpTokenCache     = @{}
$sessionCostEvents = [System.Collections.Generic.List[object]]::new()
$lastCloudSyncUtc  = [datetime]::UtcNow
$invokeBillingSync = {
    [void](Sync-CloudBillingSpend -MonthRecord $monthBudget -MonthKey $currentMonthKey -SyncMode $CloudSpendSyncMode `
        -ServiceAccountKeyPath $GcpServiceAccountKeyPath -PubSubSubscription $GcpBudgetPubSubSubscription -BigQueryTable $GcpBigQueryBillingTable `
        -OAuthTokenUrl $GcpOAuthTokenUrl -PubSubBaseUrl $GcpPubSubApiBaseUrl -BigQueryBaseUrl $GcpBigQueryApiBaseUrl `
        -TokenCache $gcpTokenCache -SessionCostEvents $sessionCostEvents -TimeoutSeconds ([Math]::Min($HttpTimeoutSeconds, 45)) -LogFile $LogPath)
}
if ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly")) { & $invokeBillingSync }

$normalizeExtList = {
    param([string[]]$RawList)
    $out = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in @($RawList)) {
        if ([string]::IsNullOrWhiteSpace($entry)) { continue }
        foreach ($token in ($entry -split '[,;\s]+')) {
            $t = $token.Trim().ToLowerInvariant()
            if ([string]::IsNullOrWhiteSpace($t)) { continue }
            if (-not $t.StartsWith('.')) { $t = ".$t" }
            if (-not $out.Contains($t)) { $out.Add($t) }
        }
    }
    return @($out.ToArray())
}

$baseExtList = switch ($FileTypeFilter) {
    "LocalLlmSafe" { $script:LocalLlmSafeExts }
    "RasterOnly"   { $script:RasterExtensions }
    "RawOnly"      { $script:RawExtensions }
    default        { $script:AllSupportedExts }
}
$effectiveExtensions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($e in $baseExtList) { [void]$effectiveExtensions.Add($e) }

$normIncludeExts = @(& $normalizeExtList $IncludeExtensions)
if ($normIncludeExts.Count -gt 0) {
    $allowedInclude = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $normIncludeExts) {
        if ($e -notin $script:AllSupportedExts) {
            Write-SorterLog -Message "Ignoring unsupported extension '$e' in -IncludeExtensions (only photo raster/RAW formats are supported; video/non-photo files are never sent to AI)." -Level "WARN" -LogFile $LogPath
            continue
        }
        [void]$allowedInclude.Add($e)
    }
    $effectiveExtensions.IntersectWith($allowedInclude)
}

$normExcludeExts = @(& $normalizeExtList $ExcludeExtensions)
foreach ($e in $normExcludeExts) { [void]$effectiveExtensions.Remove($e) }

Write-SorterLog -Message "Active file filter: FileTypeFilter=$FileTypeFilter, EffectiveExtensions=[$(@($effectiveExtensions | Sort-Object) -join ', ')]" -Level "INFO" -LogFile $LogPath
Write-Host ""
Write-Host "Tag-MediaPhotos" -ForegroundColor Cyan
Write-Host "  Path           : $resolvedPath (Recurse=$Recurse)" -ForegroundColor Gray
Write-Host "  TagsDictionary : $TagsDictionaryPath [$($tagsDictResolution.Source)]" -ForegroundColor Gray
Write-Host "  Routing        : $RoutingMode (Local=$LocalProvider@$LocalGpuEndpoint, Cloud=$CloudModel)" -ForegroundColor Gray
Write-Host "  Filter         : $FileTypeFilter | ExistingTagMode=$ExistingTagMode | RawSidecarNaming=$RawSidecarNaming" -ForegroundColor Gray
Write-Host "  Log file       : $LogPath" -ForegroundColor Gray
Write-Host ""
Write-Host "[1/4] Scanning photo files in '$resolvedPath'..." -ForegroundColor Cyan

$scannedFilesList = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
$dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
$dirStack.Push([System.IO.DirectoryInfo]::new($resolvedPath))
while ($dirStack.Count -gt 0) {
    $currDir = $dirStack.Pop()
    if ((Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) -or $currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
    try {
        foreach ($f in $currDir.GetFiles()) {
            if ([bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System)) -or $f.Name.StartsWith('.')) { continue }
            if ($effectiveExtensions.Contains($f.Extension)) { $scannedFilesList.Add($f) }
        }
    } catch { Write-SorterLog -Message "Cannot list files in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath }

    if ($Recurse) {
        try {
            $subDirs = $currDir.GetDirectories()
            for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
                $sub = $subDirs[$idx]
                if ((Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) -or $sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                if (-not [bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $dirStack.Push($sub) }
            }
        } catch { Write-SorterLog -Message "Cannot list subdirectories in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath }
    }
}

$allMediaFiles = @($scannedFilesList | Sort-Object -Property FullName)
Write-Host "[1/4] Found $($allMediaFiles.Count) photo file(s)." -ForegroundColor Green
Write-Host "[2/4] Grouping JPG+RAW photo units..." -ForegroundColor Cyan
$photoUnits    = @(Group-MediaPhotoUnits -Files $allMediaFiles -Database $sorterDb)

$stats = [ordered]@{
    TotalFilesScanned        = $allMediaFiles.Count
    PhotoUnitsTotal          = $photoUnits.Count
    PairsGrouped             = @($photoUnits | Where-Object { $_.RasterFiles.Count -gt 0 -and $_.RawFiles.Count -gt 0 }).Count
    CacheHits                = 0; SkippedAlreadyTagged = 0; SkippedUnsupportedFormat = 0; PairSyncedWithoutAi = 0
    TaggedViaCloud           = 0; TaggedViaLocalGpu    = 0; TaggedViaNasFallback = 0
    BudgetCapTriggered       = $false; FilesUpdated = 0; SidecarsWritten = 0; Errors = 0
    CloudSpentMonthUsd       = [double]$monthBudget["EffectiveSpentUsd"]
    CloudBudgetCapUsd        = [double]$cloudBudgetCapUsd
    VocabularySize           = $tagDictionary["Tags"].Count
    LogPath                  = (Resolve-Path -LiteralPath $LogPath).Path
    DatabasePath             = if ($NoDatabase) { $null } else { $DatabasePath }
    TagsDictionaryPath       = $TagsDictionaryPath
    BudgetLedgerPath         = $BudgetLedgerPath
}
Write-Host "[2/4] Grouped into $($stats.PhotoUnitsTotal) photo unit(s) ($($stats.PairsGrouped) JPG+RAW pairs)." -ForegroundColor Green

if ($photoUnits.Count -eq 0) {
    Write-SorterLog -Message "No supported photo files found in '$resolvedPath'." -Level "WARN" -LogFile $LogPath
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

$getCandidateSidecars = {
    param([System.IO.FileInfo]$fileItem, [string]$unitBaseName)
    if ($fileItem.Extension.ToLowerInvariant() -in $script:RawExtensions) {
        return @(($fileItem.FullName + ".xmp"), (Join-Path -Path $fileItem.DirectoryName -ChildPath ($unitBaseName + ".xmp")))
    }
    return @(($fileItem.FullName + ".xmp"))
}

$pathsToReadTags   = [System.Collections.Generic.List[string]]::new()
$seenReadPaths     = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$cachedUnitIndices = [System.Collections.Generic.HashSet[int]]::new()
$canUseDbCache     = (-not $ForceRetag -and -not $NoDatabase -and $ExistingTagMode -ne "Overwrite")
$nowSeedUtc        = [datetime]::UtcNow.ToString("o")

$uIdx = 0
foreach ($unit in $photoUnits) {
    $uIdx++
    $allUnitFiles = @($unit.RasterFiles) + @($unit.RawFiles)

    if ($canUseDbCache) {
        $allCached = $true
        $cachedTagLists = [System.Collections.Generic.List[object]]::new()
        foreach ($uf in $allUnitFiles) {
            $normUf = Get-NormalizedPath -Path $uf.FullName
            $rec = if ($sorterDb["DestinationFiles"].ContainsKey($normUf)) { $sorterDb["DestinationFiles"][$normUf] }
                   elseif ($sorterDb["SourceFiles"].ContainsKey($normUf))  { $sorterDb["SourceFiles"][$normUf] } else { $null }
            $isFileCached = (
                $null -ne $rec -and $rec.ContainsKey("Length") -and $rec["Length"] -eq $uf.Length -and
                $rec.ContainsKey("LastWriteTimeUtcTicks") -and $rec["LastWriteTimeUtcTicks"] -eq $uf.LastWriteTimeUtc.Ticks -and
                $rec.ContainsKey("TaggedAtUtc") -and -not [string]::IsNullOrWhiteSpace([string]$rec["TaggedAtUtc"])
            )
            $extL = $uf.Extension.ToLowerInvariant()
            if ($isFileCached -and ($extL -in $script:RawExtensions) -and $extL -ne ".dng" -and $RawWriteMode -eq "SidecarXmp") {
                foreach ($exXmp in @(Resolve-RawSidecarXmpPaths -RawFilePath $uf.FullName -NamingMode $RawSidecarNaming)) {
                    if (-not [System.IO.File]::Exists($exXmp)) { $isFileCached = $false; break }
                }
            }
            if (-not $isFileCached) { $allCached = $false; break }
            if ($rec.ContainsKey("Tags") -and $null -ne $rec["Tags"]) { $cachedTagLists.Add($rec["Tags"]) }
        }
        if ($allCached) {
            [void]$cachedUnitIndices.Add($uIdx)
            foreach ($tl in $cachedTagLists) {
                foreach ($ct in $tl) {
                    $sTag = [string]$ct
                    if (-not [string]::IsNullOrWhiteSpace($sTag) -and -not $tagDictionary["Tags"].ContainsKey($sTag) -and -not (Test-IsTagProtectedOrForbiddenForAi -TagValue $sTag -Dictionary $tagDictionary)) {
                        $tagDictionary["Tags"][$sTag] = @{ Count = 1; LastUsedUtc = $nowSeedUtc }
                    }
                }
            }
            continue
        }
    }

    foreach ($mf in $allUnitFiles) {
        $norm = Get-NormalizedPath -Path $mf.FullName
        if ($seenReadPaths.Add($norm)) { $pathsToReadTags.Add($norm) }
        $isRawMf = ($mf.Extension.ToLowerInvariant() -in $script:RawExtensions)
        $cand1 = Get-NormalizedPath -Path ($mf.FullName + ".xmp")
        if ([System.IO.File]::Exists($cand1) -and $seenReadPaths.Add($cand1)) { $pathsToReadTags.Add($cand1) }
        if ($isRawMf) {
            $cand2 = Get-NormalizedPath -Path (Join-Path -Path $mf.DirectoryName -ChildPath ($unit.BaseName + ".xmp"))
            if ([System.IO.File]::Exists($cand2) -and $seenReadPaths.Add($cand2)) { $pathsToReadTags.Add($cand2) }
        }
    }
}

$existingTagMap = @{}
if ($pathsToReadTags.Count -gt 0) {
    $cacheNote = if ($cachedUnitIndices.Count -gt 0) { "; skipped $($cachedUnitIndices.Count) cached unit(s)" } else { "" }
    Write-Host "[3/4] Reading existing photo/XMP tags via ExifTool ($($pathsToReadTags.Count) files$cacheNote)..." -ForegroundColor Cyan
    $existingTagMap = Get-BatchExistingPhotoTags -ExifToolBinary $resolvedExifTool -TargetPaths $pathsToReadTags.ToArray() -ShowProgress $true -ProgressActivity "[3/4] Reading existing photo/XMP tags" -LogFile $LogPath
    Write-Host "[3/4] Loaded existing metadata for $($existingTagMap.Count) file(s)." -ForegroundColor Green

    foreach ($entry in $existingTagMap.Values) {
        if ($entry.DetectedPeopleNames.Count -gt 0) {
            foreach ($pn in $entry.DetectedPeopleNames) { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn }
        }
        if ($entry.ProtectedFlatTags.Count -gt 0) {
            foreach ($pf in $entry.ProtectedFlatTags)   { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pf }
        }
        if ($entry.ProtectedHierarchicalTags.Count -gt 0) {
            foreach ($ph in $entry.ProtectedHierarchicalTags) {
                foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $ph)) { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn }
            }
        }
    }
    foreach ($entry in $existingTagMap.Values) {
        if ($entry.NormalTags.Count -eq 0) { continue }
        foreach ($t in $entry.NormalTags) {
            if (-not $tagDictionary["Tags"].ContainsKey($t) -and -not (Test-IsTagProtectedOrForbiddenForAi -TagValue $t -Dictionary $tagDictionary)) {
                $tagDictionary["Tags"][$t] = @{ Count = 1; LastUsedUtc = $nowSeedUtc }
            }
        }
    }
}
else {
    Write-Host "[3/4] All $($photoUnits.Count) photo unit(s) already cached; skipped ExifTool metadata scan." -ForegroundColor Green
}

$dirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$exifSession = $null; $cloudDisabledForRun = $false; $localGpuDisabledForRun = $false

$saveTaggingState = {
    if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
        $emptySrcDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Update-DirectoryHashesOnDisk -Database $sorterDb -SourceDirsToRefresh $emptySrcDirs -DestDirsToRefresh $dirsToRefresh
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
        $dirsToRefresh.Clear()
    }
    Export-TagDictionary -Dictionary $tagDictionary -DictPath $TagsDictionaryPath -LogFile $LogPath
    Export-BudgetLedger -Ledger $budgetLedger -LedgerPath $BudgetLedgerPath -LogFile $LogPath
}

Write-Host "[4/4] Processing $($photoUnits.Count) photo unit(s)..." -ForegroundColor Cyan
$unitIdx = 0
$totalUnits = $photoUnits.Count

try {
    if (-not $WhatIfPreference) { $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool }

    foreach ($unit in $photoUnits) {
        $unitIdx++
        if (($unitIdx -eq 1) -or ($unitIdx % 10 -eq 0) -or ($unitIdx -eq $totalUnits)) {
            $pct = [int][Math]::Floor(($unitIdx * 100.0) / [Math]::Max(1, $totalUnits))
            Write-Progress -Id 43 -Activity "[4/4] Tagging photos" -Status "$unitIdx/$totalUnits ($pct%) | Cloud=$($stats.TaggedViaCloud) GPU=$($stats.TaggedViaLocalGpu) NAS=$($stats.TaggedViaNasFallback) Cache=$($stats.CacheHits) Skip=$($stats.SkippedAlreadyTagged) Corrupt=$($stats.SkippedUnsupportedFormat)" -PercentComplete $pct
        }
        try {
            if ($cachedUnitIndices.Contains($unitIdx)) { $stats.CacheHits++; continue }
            $allUnitFiles = @($unit.RasterFiles) + @($unit.RawFiles)

            $unitExistingTags  = [System.Collections.Generic.List[string]]::new()
            $seenUnitTags      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $unitProtectedFlat = [System.Collections.Generic.List[string]]::new()
            $seenUnitProtFlat  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $unitProtectedHier = [System.Collections.Generic.List[string]]::new()
            $seenUnitProtHier  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $perFileTagCounts  = @{}

            foreach ($uf in $allUnitFiles) {
                $normUf = Get-NormalizedPath -Path $uf.FullName
                $fileNormalTags = [System.Collections.Generic.List[string]]::new()
                $sourcePaths    = @($normUf) + @(& $getCandidateSidecars $uf $unit.BaseName | ForEach-Object { Get-NormalizedPath -Path $_ } | Where-Object { $existingTagMap.ContainsKey($_) })
                foreach ($sp in $sourcePaths) {
                    if (-not $existingTagMap.ContainsKey($sp)) { continue }
                    $metaEntry = $existingTagMap[$sp]
                    foreach ($pf in $metaEntry.ProtectedFlatTags)         { if ($seenUnitProtFlat.Add($pf)) { $unitProtectedFlat.Add($pf) } }
                    foreach ($ph in $metaEntry.ProtectedHierarchicalTags) { if ($seenUnitProtHier.Add($ph)) { $unitProtectedHier.Add($ph) } }
                    foreach ($nt in $metaEntry.NormalTags) {
                        if (Test-IsTagProtectedOrForbiddenForAi -TagValue $nt -Dictionary $tagDictionary) {
                            if ($seenUnitProtFlat.Add($nt)) { $unitProtectedFlat.Add($nt) }
                        } else {
                            if (-not $fileNormalTags.Contains($nt)) { $fileNormalTags.Add($nt) }
                            if ($seenUnitTags.Add($nt)) { $unitExistingTags.Add($nt) }
                        }
                    }
                }
                $perFileTagCounts[$normUf] = $fileNormalTags.Count
            }

            $existingArray = @($unitExistingTags.ToArray()); $protectedFlatArray = @($unitProtectedFlat.ToArray()); $protectedHierArray = @($unitProtectedHier.ToArray())
            $needsAi = $true; $pairSyncOnly = $false

            if ($ExistingTagMode -eq "Skip" -and $existingArray.Count -gt 0) {
                $needsAi = $false
                if ($allUnitFiles | Where-Object { $perFileTagCounts[(Get-NormalizedPath -Path $_.FullName)] -lt $existingArray.Count }) { $pairSyncOnly = $true }
                else { $stats.SkippedAlreadyTagged++; continue }
            }
            elseif ($ExistingTagMode -eq "Complete" -and $existingArray.Count -ge $MaxTags) {
                $needsAi = $false
                if ($allUnitFiles | Where-Object { $perFileTagCounts[(Get-NormalizedPath -Path $_.FullName)] -lt $MaxTags }) { $pairSyncOnly = $true }
                else { $stats.SkippedAlreadyTagged++; continue }
            }

            $finalTags = $null; $usedProviderLabel = "PairSync"

            if ($pairSyncOnly) {
                $finalTags = @(Resolve-CanonicalTags -CandidateTags @() -ExistingTags $existingArray -Dictionary $tagDictionary -MaxCount $MaxTags -KeepExistingFirst $true -OnlyVocabulary $false)
                $stats.PairSyncedWithoutAi++
            }
            elseif ($needsAi) {
                $previewFile = if ($unit.RasterFiles.Count -gt 0) { $unit.RasterFiles[0] } else { $unit.RawFiles[0] }
                $imgPayload  = Get-ResizedImageBase64 -FilePath $previewFile.FullName -MaxDimension $MaxImageDimension -ExifToolBinary $resolvedExifTool
                if ($null -eq $imgPayload) {
                    $stats.SkippedUnsupportedFormat++
                    $warnSkipMsg = "Skipping '$($previewFile.FullName)': could not extract or decode a valid image preview (corrupted/truncated JPEG, video, or non-image file)."
                    Write-Host "  [WARN] $warnSkipMsg" -ForegroundColor Yellow
                    Write-SorterLog -Message $warnSkipMsg -Level "WARN" -LogFile $LogPath
                    continue
                }

                if ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly") -and -not $cloudDisabledForRun -and (([datetime]::UtcNow - $lastCloudSyncUtc).TotalSeconds -ge $CloudSyncIntervalSeconds)) {
                    & $invokeBillingSync; $lastCloudSyncUtc = [datetime]::UtcNow
                }

                $vocabIndex     = Build-VocabularyIndexes -Dictionary $tagDictionary
                $topVocab       = if ($MaxPromptVocabularyTags -gt 0) { @($vocabIndex.OrderedTags | Select-Object -First $MaxPromptVocabularyTags) } else { @() }
                $promptExisting = if ($ExistingTagMode -eq "Complete") { $existingArray } else { @() }
                $promptText     = Build-TaggingPrompt -Lang $Language -TargetTotalTags $MaxTags -ExistingPhotoTags $promptExisting -TopVocabularyTags $topVocab -OnlyVocabulary $LockVocabulary.IsPresent

                $aiResult = $null; $effectiveSpentNow = [decimal]$monthBudget["EffectiveSpentUsd"]
                $tryCloud = ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly")) -and (-not $cloudDisabledForRun)
                if ($tryCloud) {
                    if ([string]::IsNullOrWhiteSpace($geminiApiKey)) {
                        Write-SorterLog -Message "Environment variable '$ApiKeyEnvVar' is not set. Switching to local fallback." -Level "WARN" -LogFile $LogPath
                        $cloudDisabledForRun = $true; $tryCloud = $false
                    }
                    elseif ($effectiveSpentNow -ge $cloudBudgetCapUsd) {
                        if (-not $stats.BudgetCapTriggered) {
                            $stats.BudgetCapTriggered = $true
                            Write-SorterLog -Message "Monthly cloud budget cap reached (`$$([Math]::Round($effectiveSpentNow, 4)) >= `$$cloudBudgetCapUsd, ${CloudBudgetThresholdPercent}% of `$$MonthlyCloudBudgetUsd). Switching to local AI fallback to preserve remaining budget for other projects." -Level "WARN" -LogFile $LogPath
                        }
                        $cloudDisabledForRun = $true; $tryCloud = $false
                    }
                }

                if ($tryCloud) {
                    try {
                        $aiResult = Invoke-GeminiVisionTagging -ApiBaseUrl $GeminiApiBaseUrl -ModelName $CloudModel -ApiKey $geminiApiKey `
                            -ThinkingLevel $GeminiThinkingLevel -PromptText $promptText -ImageBase64 $imgPayload.Base64 -MimeType $imgPayload.MimeType -TimeoutSeconds $HttpTimeoutSeconds
                        $reqCost = Get-GeminiRequestCostUsd -ModelName $CloudModel -PromptTokens $aiResult.PromptTokens -CachedTokens $aiResult.CachedTokens `
                            -CandidatesTokens $aiResult.CandidatesTokens -ThoughtsTokens $aiResult.ThoughtsTokens -CustomRates $budgetLedger["CustomModelRates"]

                        $sessionCostEvents.Add([PSCustomObject]@{ TimestampUtc = [datetime]::UtcNow; CostUsd = $reqCost })
                        $monthBudget["PromptTokens"]           = [long]$monthBudget["PromptTokens"] + $aiResult.PromptTokens
                        $monthBudget["CachedTokens"]           = [long]$monthBudget["CachedTokens"] + $aiResult.CachedTokens
                        $monthBudget["OutputAndThoughtTokens"] = [long]$monthBudget["OutputAndThoughtTokens"] + $aiResult.CandidatesTokens + $aiResult.ThoughtsTokens
                        $monthBudget["LocalTrackedSpentUsd"]   = [double][Math]::Round(([decimal]$monthBudget["LocalTrackedSpentUsd"] + $reqCost), 6)
                        $monthBudget["EffectiveSpentUsd"]      = [double][Math]::Round(([decimal]$monthBudget["EffectiveSpentUsd"] + $reqCost), 6)
                        $monthBudget["CloudPhotosTagged"]      = [int]$monthBudget["CloudPhotosTagged"] + 1
                        $monthBudget["UpdatedUtc"]             = [datetime]::UtcNow.ToString("o")
                        $stats.TaggedViaCloud++; $usedProviderLabel = $aiResult.ProviderLabel
                    }
                    catch {
                        $safeErr = Protect-SecretText -Text $_.Exception.Message
                        if ($RoutingMode -eq "CloudOnly") { throw "Cloud Gemini tagging failed (CloudOnly mode): $safeErr" }
                        Write-SorterLog -Message "Cloud Gemini error for '$($unit.BaseName)': $safeErr. Falling back to local AI." -Level "WARN" -LogFile $LogPath
                        if ($safeErr -match '\b(402|429)\b') { $cloudDisabledForRun = $true }
                    }
                }
                elseif ($RoutingMode -eq "CloudOnly") {
                    Write-SorterLog -Message "CloudOnly mode halted for '$($unit.BaseName)': monthly budget cap reached or API key missing." -Level "WARN" -LogFile $LogPath
                    break
                }

                if ($null -eq $aiResult -and $RoutingMode -ne "CloudOnly" -and ($LocalProvider -in @("LlamaCpp", "Ollama")) -and (-not $imgPayload.IsLocalLlmSafe)) {
                    $stats.SkippedUnsupportedFormat++
                    Write-SorterLog -Message "Skipping local $LocalProvider request for '$($unit.BaseName)' ('$($previewFile.Name)'): detected format '$($imgPayload.DetectedFormat)' is not supported by llama.cpp/Ollama decoder (requires JPEG/PNG/GIF/BMP). Use -FileTypeFilter LocalLlmSafe or -ExcludeExtensions to filter these files." -Level "WARN" -LogFile $LogPath
                    continue
                }

                if ($null -eq $aiResult -and $RoutingMode -ne "CloudOnly" -and -not $localGpuDisabledForRun -and -not [string]::IsNullOrWhiteSpace($LocalGpuEndpoint)) {
                    try {
                        $aiResult = Invoke-LocalVisionTagging -ProviderType $LocalProvider -Endpoint $LocalGpuEndpoint -ModelName $LocalGpuModel `
                            -PromptText $promptText -ImageBase64 $imgPayload.Base64 -MimeType $imgPayload.MimeType -ApiKey $localApiKey -TimeoutSeconds $HttpTimeoutSeconds
                        $monthBudget["LocalGpuPhotosTagged"] = [int]$monthBudget["LocalGpuPhotosTagged"] + 1
                        $stats.TaggedViaLocalGpu++; $usedProviderLabel = "$($aiResult.ProviderLabel)@GPU"
                    }
                    catch {
                        $safeErr = Protect-SecretText -Text $_.Exception.Message
                        Write-SorterLog -Message "Local GPU endpoint '$LocalGpuEndpoint' failed for '$($unit.BaseName)': $safeErr." -Level "WARN" -LogFile $LogPath
                        if ($safeErr -match 'Connection refused|No connection could be made|Name or service not known|No such host') { $localGpuDisabledForRun = $true }
                    }
                }

                if ($null -eq $aiResult -and $RoutingMode -ne "CloudOnly" -and -not [string]::IsNullOrWhiteSpace($NasFallbackEndpoint)) {
                    $aiResult = Invoke-LocalVisionTagging -ProviderType $LocalProvider -Endpoint $NasFallbackEndpoint -ModelName $effectiveNasModel `
                        -PromptText $promptText -ImageBase64 $imgPayload.Base64 -MimeType $imgPayload.MimeType -ApiKey $localApiKey -TimeoutSeconds $HttpTimeoutSeconds
                    $monthBudget["NasFallbackPhotosTagged"] = [int]$monthBudget["NasFallbackPhotosTagged"] + 1
                    $stats.TaggedViaNasFallback++; $usedProviderLabel = "$($aiResult.ProviderLabel)@NAS"
                }

                if ($null -eq $aiResult) { throw "All configured AI providers failed for '$($unit.BaseName)'." }
                $finalTags = @(Resolve-CanonicalTags -CandidateTags $aiResult.Tags -ExistingTags $existingArray -Dictionary $tagDictionary `
                    -MaxCount $MaxTags -KeepExistingFirst ($ExistingTagMode -eq "Complete") -OnlyVocabulary $LockVocabulary.IsPresent)
            }

            if ($null -eq $finalTags -or $finalTags.Count -eq 0) {
                Write-SorterLog -Message "No valid tags produced for '$($unit.BaseName)' ($usedProviderLabel). Skipping write." -Level "WARN" -LogFile $LogPath
                continue
            }

            $tagListStr  = $finalTags -join ", "
            $protDisplay = if ($protectedHierArray.Count -gt 0) { " | ProtectedPeople: [$($protectedHierArray -join ', ')]" }
                           elseif ($protectedFlatArray.Count -gt 0) { " | ProtectedPeople: [$($protectedFlatArray -join ', ')]" } else { "" }
            $unitDesc    = "$($unit.BaseName) (Raster=$($unit.RasterFiles.Count), RAW=$($unit.RawFiles.Count)) -> [$tagListStr]$protDisplay"

            if ($PSCmdlet.ShouldProcess($unitDesc, "Write AI tags ($usedProviderLabel)")) {
                $nowIso = [datetime]::UtcNow.ToString("o")
                foreach ($uf in $allUnitFiles) {
                    $isRaw = ($uf.Extension.ToLowerInvariant() -in $script:RawExtensions)
                    $writeRes = Write-TagsToPhotoFile -ExifSession $exifSession -FilePath $uf.FullName -Tags $finalTags `
                        -ProtectedFlatTags $protectedFlatArray -ProtectedHierarchicalTags $protectedHierArray `
                        -IsRawFile $isRaw -RawWriteMode $RawWriteMode -RawSidecarNaming $RawSidecarNaming -PreserveModifyDate $PreserveFileModifyDate

                    if ($writeRes.IsSidecar) { $stats.SidecarsWritten++ } else { $stats.FilesUpdated++ }
                    if (-not $NoDatabase) {
                        $refreshedItem = Get-Item -LiteralPath $uf.FullName
                        $newSha = if (-not $writeRes.IsSidecar) { (Get-FileHash -LiteralPath $refreshedItem.FullName -Algorithm SHA256).Hash } else { $null }
                        $rec = Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshedItem -ReferenceRoot $resolvedPath -Sha256 $newSha
                        $rec["Tags"] = $finalTags; $rec["TaggedAtUtc"] = $nowIso; $rec["TagProviderModel"] = $usedProviderLabel
                        [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshedItem.DirectoryName))
                    }
                }

                Update-TagDictionaryCounts -Dictionary $tagDictionary -Tags $finalTags
                Write-SorterLog -Message "Tagged '$($unit.BaseName)' [$usedProviderLabel] (Raster=$($unit.RasterFiles.Count), RAW=$($unit.RawFiles.Count)): $tagListStr$protDisplay" -Level "TAGGED" -LogFile $LogPath

                $totalTaggedSoFar = $stats.TaggedViaCloud + $stats.TaggedViaLocalGpu + $stats.TaggedViaNasFallback + $stats.PairSyncedWithoutAi
                if ($totalTaggedSoFar -gt 0 -and ($totalTaggedSoFar % 50) -eq 0) { & $saveTaggingState }
            }
            else {
                Write-SorterLog -Message "WhatIf: Would tag '$($unit.BaseName)' [$usedProviderLabel]: $tagListStr$protDisplay" -Level "WHATIF" -LogFile $LogPath
            }
            if ($RequestDelayMs -gt 0 -and $needsAi) { Start-Sleep -Milliseconds $RequestDelayMs }
        }
        catch {
            $stats.Errors++
            $errMsg = Protect-SecretText -Text $_.Exception.Message
            Write-SorterLog -Message "Error tagging '$($unit.BaseName)': $errMsg" -Level "ERROR" -LogFile $LogPath

            if (-not $WhatIfPreference -and ($null -eq $exifSession -or $null -eq $exifSession.Process -or $exifSession.Process.HasExited -or $errMsg -match 'ExifTool stay_open')) {
                Stop-ExifToolStayOpenSession -Session $exifSession
                try {
                    $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
                    Write-SorterLog -Message "Restarted ExifTool stay_open session after error." -Level "WARN" -LogFile $LogPath
                } catch {
                    $exifSession = $null
                    Write-SorterLog -Message "Failed to restart ExifTool stay_open session: $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                }
            }
        }
    }
}
finally {
    Write-Progress -Id 43 -Activity "[4/4] Tagging photos" -Completed
    Stop-ExifToolStayOpenSession -Session $exifSession
    if (-not $WhatIfPreference) { & $saveTaggingState }
}

$stats.CloudSpentMonthUsd = [double]$monthBudget["EffectiveSpentUsd"]
$stats.VocabularySize     = $tagDictionary["Tags"].Count
Write-SorterLog -Message "Completed Tag-MediaPhotos: Units=$($stats.PhotoUnitsTotal), Pairs=$($stats.PairsGrouped), Cloud=$($stats.TaggedViaCloud), LocalGPU=$($stats.TaggedViaLocalGpu), NAS=$($stats.TaggedViaNasFallback), CacheHits=$($stats.CacheHits), Skipped=$($stats.SkippedAlreadyTagged), UnsupportedSkipped=$($stats.SkippedUnsupportedFormat), CloudSpend=`$$([Math]::Round($stats.CloudSpentMonthUsd, 4))/`$$($stats.CloudBudgetCapUsd), Errors=$($stats.Errors)." -Level "INFO" -LogFile $LogPath

Write-Host ""
Write-Host "=== Tag-MediaPhotos Summary ===" -ForegroundColor Cyan
Write-Host "Photo units scanned : $($stats.PhotoUnitsTotal) (JPG+RAW pairs: $($stats.PairsGrouped), Total files: $($stats.TotalFilesScanned))"
Write-Host "Tagged via Cloud    : $($stats.TaggedViaCloud)" -ForegroundColor Green
Write-Host "Tagged via LocalGPU : $($stats.TaggedViaLocalGpu)" -ForegroundColor Cyan
Write-Host "Tagged via NAS CPU  : $($stats.TaggedViaNasFallback)" -ForegroundColor DarkCyan
Write-Host "Pair synced (no AI) : $($stats.PairSyncedWithoutAi)" -ForegroundColor Gray
Write-Host "Cache / Already OK  : $($stats.CacheHits) cache hits, $($stats.SkippedAlreadyTagged) already tagged, $($stats.SkippedUnsupportedFormat) unsupported/corrupt skipped" -ForegroundColor Gray
Write-Host ("Cloud budget ({0}): `${1:N4} / `${2:N2} cap ({3}% of `${4:N2}) [Sync: {5}]" -f $currentMonthKey, $stats.CloudSpentMonthUsd, $stats.CloudBudgetCapUsd, $CloudBudgetThresholdPercent, $MonthlyCloudBudgetUsd, $monthBudget["CloudSyncSource"]) -ForegroundColor $(if ($stats.BudgetCapTriggered) { "Yellow" } else { "Green" })
Write-Host "Vocabulary tags     : $($stats.VocabularySize) ($TagsDictionaryPath)" -ForegroundColor Gray
Write-Host "Errors              : $($stats.Errors)" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Log file            : $($stats.LogPath)"
Write-Host "===============================" -ForegroundColor Cyan

if ($PassThru) { return [PSCustomObject]$stats }

#Requires -Version 7.0
<#
.SYNOPSIS
    Tags photos (JPG+RAW pairs) in the cloud using batch APIs or paced free-tier queues,
    supporting Google Gemini and OpenCode Console with API keys loaded from a .env file.

.DESCRIPTION
    Supports four cloud provider modes:
      - GooglePaidBatch   : Native Gemini Batch API (:batchGenerateContent, inline or JSONL File API, 50% off).
                            Default model: gemini-3.5-flash-lite. Key: GEMINI_PAID_API_KEY (or GEMINI_API_KEY) in .env.
      - GoogleFree        : Paced queue on Gemini :generateContent with 429 Retry-After backoff & checkpoints.
                            Default model: gemini-3.5-flash-lite. Key: GEMINI_FREE_API_KEY (or GEMINI_API_KEY) in .env.
      - OpenCodePaidBatch : Native OpenCode Console Batch API (POST /inference/v1/batches, 50% off).
                            Default model: claude-haiku-5-5. Key: OPENCODE_API_KEY in .env.
      - OpenCodeFree      : Local queue invoking the official `opencode run` CLI (no API key required).
                            Default model: opencode/nemotron-3.5-super-vl-free.

    Reuses SmartMediaSorter's JPG+RAW pairing, central vocabulary (.smartmediasorter_tags.json),
    immutable People-tag protection, .smartmediasorter_db.json cache, .smartmediasorter_budget.json
    ledger, and safe ExifTool stay_open writer.

.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode GooglePaidBatch -WhatIf
.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode GooglePaidBatch -Action SubmitOnly
.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode GooglePaidBatch -Action Collect
.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode OpenCodePaidBatch -EnvFile ".\.env"
.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode GoogleFree -RequestsPerMinute 6
.EXAMPLE
    .\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2025" -ProviderMode OpenCodeFree
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)][string]$Path = "",
    [Parameter()][bool]$Recurse = $true,
    [Parameter()][ValidateNotNullOrEmpty()][string]$DuplicateFolderName = "_Duplicates",
    [Parameter()][ValidateSet("GoogleFree", "GooglePaidBatch", "OpenCodeFree", "OpenCodePaidBatch")][string]$ProviderMode = "GooglePaidBatch",
    [Parameter()][string]$Model = "",
    [Parameter()][ValidateSet("SubmitAndWait", "SubmitOnly", "Collect", "Status", "Cancel")][string]$Action = "SubmitAndWait",
    [Parameter()][string]$EnvFile = "",
    [Parameter()][ValidateSet("low", "medium", "high", "xhigh")][string]$GeminiThinkingLevel = "low",
    [Parameter()][ValidateNotNullOrEmpty()][string]$GeminiApiBaseUrl = "https://generativelanguage.googleapis.com",
    [Parameter()][ValidateNotNullOrEmpty()][string]$OpenCodeApiBaseUrl = "https://opencode.ai/inference",
    [Parameter()][string]$OpenCodeCliPath = "opencode",
    [Parameter()][ValidateRange(1, 5000)][int]$BatchChunkSize = 200,
    [Parameter()][ValidateRange(1, 100)][int]$MaxBatchPayloadMB = 40,
    [Parameter()][ValidateRange(1, 100)][int]$GeminiInlineThresholdMB = 15,
    [Parameter()][switch]$ForceGeminiFileUpload,
    [Parameter()][ValidateRange(1, 3600)][int]$PollIntervalSeconds = 30,
    [Parameter()][ValidateRange(1, 172800)][int]$MaxWaitSeconds = 86400,
    [Parameter()][ValidateRange(1, 120)][int]$RequestsPerMinute = 6,
    [Parameter()][ValidateRange(0, 100000)][int]$MaxRequestsPerRun = 0,
    [Parameter()][ValidateRange(0.01, 100000.0)][decimal]$MonthlyCloudBudgetUsd = 10.00,
    [Parameter()][ValidateRange(1, 100)][int]$CloudBudgetThresholdPercent = 65,
    [Parameter()][string]$BudgetLedgerPath = "",
    [Parameter()][string]$BatchStatePath = "",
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
    [Parameter()][ValidateRange(10, 600)][int]$HttpTimeoutSeconds = 180,
    [Parameter()][string]$LogPath = "",
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

foreach ($relModule in @("SmartMediaCommon.ps1", "lib/TagVocabulary.ps1", "lib/AiVisionAndBilling.ps1", "lib/CloudBatchClients.ps1")) {
    $modPath = Join-Path -Path $PSScriptRoot -ChildPath $relModule
    if (-not (Test-Path -LiteralPath $modPath -PathType Leaf)) { throw "Required shared module not found: '$modPath'" }
    . $modPath
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $LogPath = Join-Path -Path $scriptRoot -ChildPath "TagMediaPhotosBatch_$((Get-Date).ToString('yyyyMMdd_HHmmss')).log"
}
$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) { New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null }
if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) { New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null }

# Pre-load .env (explicit -EnvFile or <scriptRoot>\.env) before resolving default -Path / -DatabasePath
$resolvedEnvFile = Resolve-EnvFilePath -ConfiguredEnvFile $EnvFile -ScriptRoot $PSScriptRoot -TargetPath ""
if (-not [string]::IsNullOrWhiteSpace($EnvFile) -and -not (Test-Path -LiteralPath $resolvedEnvFile -PathType Leaf)) {
    throw "Specified -EnvFile does not exist: '$resolvedEnvFile'"
}
$dotEnvMap = Import-DotEnvFile -EnvFilePath $resolvedEnvFile

$pathSource = "CliParam"
if ([string]::IsNullOrWhiteSpace($Path)) {
    $envPathRes = Get-ConfigValueFromMapOrEnv -VarNames @("SMARTMEDIA_DEFAULT_PATH") -DotEnvMap $dotEnvMap
    if (-not [string]::IsNullOrWhiteSpace($envPathRes.Value)) {
        $Path = $envPathRes.Value.Trim()
        $pathSource = $envPathRes.Source
    }
    else {
        $Path = "X:\Pictures"
        $pathSource = "Default"
    }
}

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    Write-SorterLog -Message "Target directory does not exist: '$Path' (source: $pathSource)" -Level "ERROR" -LogFile $LogPath
    throw "Target directory does not exist: '$Path' (source: $pathSource)"
}
$resolvedPath = Get-NormalizedPath -Path (Resolve-Path -LiteralPath $Path).Path
if (Test-IsRecycleBinOrTrashPath -Path $resolvedPath) {
    Write-SorterLog -Message "Refusing to run: path '$resolvedPath' is inside a Recycle Bin or trash directory." -Level "ERROR" -LogFile $LogPath
    throw "Refusing to run: path '$resolvedPath' is inside a Recycle Bin or trash directory."
}

# Fallback: if no .env was found next to the script, check inside the target photo directory
if ([string]::IsNullOrWhiteSpace($resolvedEnvFile)) {
    $targetEnvPath = Join-Path -Path $resolvedPath -ChildPath ".env"
    if (Test-Path -LiteralPath $targetEnvPath -PathType Leaf) {
        $resolvedEnvFile = Get-NormalizedPath -Path $targetEnvPath
        $dotEnvMap = Import-DotEnvFile -EnvFilePath $resolvedEnvFile
    }
}

$resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
if ($null -eq $resolvedExifTool) {
    Write-SorterLog -Message "ExifTool ('$ExifToolPath') is required for reading and safely writing UTF-8 EXIF/IPTC/XMP tags." -Level "ERROR" -LogFile $LogPath
    throw "ExifTool ('$ExifToolPath') is required for Tag-MediaPhotosBatch.ps1. Install ExifTool and ensure it is in PATH."
}

$dbSource = "Disabled"
if (-not $NoDatabase) {
    $dbResolution = Resolve-DatabaseFilePath -ConfiguredPath $DatabasePath -DotEnvMap $dotEnvMap -FallbackDirectory $resolvedPath
    $DatabasePath = $dbResolution.Path
    $dbSource     = $dbResolution.Source
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

$configuredTagsDict = $TagsDictionaryPath
if ([string]::IsNullOrWhiteSpace($configuredTagsDict)) {
    $envDictRes = Get-ConfigValueFromMapOrEnv -VarNames @("SMARTMEDIA_TAGS_DICTIONARY_PATH") -DotEnvMap $dotEnvMap
    if (-not [string]::IsNullOrWhiteSpace($envDictRes.Value)) {
        $configuredTagsDict = $envDictRes.Value.Trim()
    }
}
$tagsDictResolution = Resolve-DefaultTagsDictionaryPath -ConfiguredPath $configuredTagsDict -FallbackDirectory $resolvedPath
$TagsDictionaryPath = $tagsDictResolution.Path
$BudgetLedgerPath   = if ([string]::IsNullOrWhiteSpace($BudgetLedgerPath)) { Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_budget.json" } else { Get-NormalizedPath -Path $BudgetLedgerPath }
$BatchStatePath     = if ([string]::IsNullOrWhiteSpace($BatchStatePath))   { Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_batch_jobs.json" } else { Get-NormalizedPath -Path $BatchStatePath }

$keyInfo   = Resolve-CloudApiKey -ProviderMode $ProviderMode -DotEnvMap $dotEnvMap
$apiKey    = $keyInfo.Value

$effectiveModel = if (-not [string]::IsNullOrWhiteSpace($Model)) { $Model.Trim() } else { Get-DefaultCloudBatchModel -ProviderMode $ProviderMode }
$isPaidBatch    = ($ProviderMode -in @("GooglePaidBatch", "OpenCodePaidBatch"))
$isFreeQueue    = ($ProviderMode -in @("GoogleFree", "OpenCodeFree"))
$cloudBudgetCapUsd = [Math]::Round($MonthlyCloudBudgetUsd * ([decimal]$CloudBudgetThresholdPercent / 100.0), 4)
$currentMonthKey   = [datetime]::UtcNow.ToString("yyyy-MM")

Write-SorterLog -Message "Starting Tag-MediaPhotosBatch (Path='$resolvedPath' [$pathSource], Database='$(if ($NoDatabase) { 'Disabled' } else { $DatabasePath })' [$dbSource], ProviderMode=$ProviderMode, Model=$effectiveModel, Action=$Action, EnvFile='$resolvedEnvFile', KeySource='$($keyInfo.Source)', BatchState='$BatchStatePath', Lang=$Language, MaxTags=$MaxTags, ExistingTagMode=$ExistingTagMode, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath
if ($isFreeQueue) {
    $privacyNote = "PRIVACY NOTICE: Mode '$ProviderMode' uses free-tier cloud endpoints; providers may retain or use submitted photos to improve their models. Use GooglePaidBatch or OpenCodePaidBatch for sensitive photos."
    Write-Host "  [!] $privacyNote" -ForegroundColor Yellow
    Write-SorterLog -Message $privacyNote -Level "WARN" -LogFile $LogPath
}

$sorterDb      = if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) { Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath } else { New-EmptySorterDatabase }
$tagDictionary = Import-TagDictionary -DictPath $TagsDictionaryPath -Lang $Language -LogFile $LogPath
$budgetLedger  = Import-BudgetLedger -LedgerPath $BudgetLedgerPath -BudgetUsd $MonthlyCloudBudgetUsd -ThresholdPct $CloudBudgetThresholdPercent -LogFile $LogPath
$monthBudget   = Get-OrCreateMonthBudgetRecord -Ledger $budgetLedger -MonthKey $currentMonthKey
$batchState    = Import-BatchJobState -StatePath $BatchStatePath -LogFile $LogPath
$dirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$stats = [ordered]@{
    ProviderMode             = $ProviderMode
    Model                    = $effectiveModel
    Action                   = $Action
    TotalFilesScanned        = 0
    PhotoUnitsTotal          = 0
    PairsGrouped             = 0
    CacheHits                = 0
    SkippedAlreadyTagged     = 0
    SkippedPendingInBatch    = 0
    SkippedUnsupportedFormat = 0
    PairSyncedWithoutAi      = 0
    JobsSubmitted            = 0
    JobsCompleted            = 0
    JobsCancelled            = 0
    JobsFailed               = 0
    PhotosSubmitted          = 0
    PhotosTagged             = 0
    FilesUpdated             = 0
    SidecarsWritten          = 0
    EstimatedCostUsd         = [double]0.0
    ActualCostUsd            = [double]0.0
    QuotaExhausted           = $false
    BudgetCapTriggered       = $false
    Errors                   = 0
    CloudSpentMonthUsd       = [double]$monthBudget["EffectiveSpentUsd"]
    CloudBudgetCapUsd        = [double]$cloudBudgetCapUsd
    VocabularySize           = $tagDictionary["Tags"].Count
    LogPath                  = (Resolve-Path -LiteralPath $LogPath).Path
    BatchStatePath           = $BatchStatePath
    DatabasePath             = if ($NoDatabase) { $null } else { $DatabasePath }
    TagsDictionaryPath       = $TagsDictionaryPath
    BudgetLedgerPath         = $BudgetLedgerPath
}

$saveAllState = {
    if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
        $emptySrcDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Update-DirectoryHashesOnDisk -Database $sorterDb -SourceDirsToRefresh $emptySrcDirs -DestDirsToRefresh $dirsToRefresh
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
        $dirsToRefresh.Clear()
    }
    Export-TagDictionary -Dictionary $tagDictionary -DictPath $TagsDictionaryPath -LogFile $LogPath
    Export-BudgetLedger -Ledger $budgetLedger -LedgerPath $BudgetLedgerPath -LogFile $LogPath
    Export-BatchJobState -State $batchState -StatePath $BatchStatePath -LogFile $LogPath
}

$applyTagsToUnit = {
    param(
        [Parameter(Mandatory = $true)][object]$ExifSession,
        [Parameter(Mandatory = $true)][string]$UnitBaseName,
        [Parameter(Mandatory = $true)][string[]]$AllFilePaths,
        [Parameter()][AllowEmptyCollection()][string[]]$ExistingTags = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ProtectedFlatTags = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ProtectedHierarchicalTags = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$CandidateTags = @(),
        [Parameter(Mandatory = $true)][string]$ProviderLabel
    )
    $finalTags = @(Resolve-CanonicalTags -CandidateTags $CandidateTags -ExistingTags $ExistingTags -Dictionary $tagDictionary `
        -MaxCount $MaxTags -KeepExistingFirst ($ExistingTagMode -eq "Complete") -OnlyVocabulary $LockVocabulary.IsPresent)
    if ($null -eq $finalTags -or $finalTags.Count -eq 0) {
        Write-SorterLog -Message "No valid tags produced for '$UnitBaseName' ($ProviderLabel). Skipping write." -Level "WARN" -LogFile $LogPath
        return $false
    }

    $tagListStr  = $finalTags -join ", "
    $protDisplay = if ($ProtectedHierarchicalTags.Count -gt 0) { " | ProtectedPeople: [$($ProtectedHierarchicalTags -join ', ')]" }
                   elseif ($ProtectedFlatTags.Count -gt 0) { " | ProtectedPeople: [$($ProtectedFlatTags -join ', ')]" } else { "" }
    $unitDesc    = "$UnitBaseName (Files=$($AllFilePaths.Count)) -> [$tagListStr]$protDisplay"

    if ($PSCmdlet.ShouldProcess($unitDesc, "Write AI batch tags ($ProviderLabel)")) {
        $nowIso = [datetime]::UtcNow.ToString("o")
        foreach ($fp in $AllFilePaths) {
            if (-not (Test-Path -LiteralPath $fp -PathType Leaf)) {
                Write-SorterLog -Message "Skipping missing file during tag apply: '$fp'" -Level "WARN" -LogFile $LogPath
                continue
            }
            $extL = [System.IO.Path]::GetExtension($fp).ToLowerInvariant()
            $isRaw = ($extL -in $script:RawExtensions)
            $writeRes = Write-TagsToPhotoFile -ExifSession $ExifSession -FilePath $fp -Tags $finalTags `
                -ProtectedFlatTags $ProtectedFlatTags -ProtectedHierarchicalTags $ProtectedHierarchicalTags `
                -IsRawFile $isRaw -RawWriteMode $RawWriteMode -RawSidecarNaming $RawSidecarNaming -PreserveModifyDate $PreserveFileModifyDate
            if ($writeRes.IsSidecar) { $stats.SidecarsWritten++ } else { $stats.FilesUpdated++ }

            if (-not $NoDatabase) {
                $refreshedItem = Get-Item -LiteralPath $fp
                $newSha = if (-not $writeRes.IsSidecar) { (Get-FileHash -LiteralPath $refreshedItem.FullName -Algorithm SHA256).Hash } else { $null }
                $rec = Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshedItem -ReferenceRoot $resolvedPath -Sha256 $newSha
                $rec["Tags"] = $finalTags; $rec["TaggedAtUtc"] = $nowIso; $rec["TagProviderModel"] = $ProviderLabel
                [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshedItem.DirectoryName))
            }
        }
        Update-TagDictionaryCounts -Dictionary $tagDictionary -Tags $finalTags
        Write-SorterLog -Message "Tagged '$UnitBaseName' [$ProviderLabel]: $tagListStr$protDisplay" -Level "TAGGED" -LogFile $LogPath
        return $true
    }
    Write-SorterLog -Message "WhatIf: Would tag '$UnitBaseName' [$ProviderLabel]: $tagListStr$protDisplay" -Level "WHATIF" -LogFile $LogPath
    return $false
}

$recordBatchSpend = {
    param(
        [Parameter(Mandatory = $true)][string]$JobModel,
        [Parameter()][long]$PromptTokens = 0,
        [Parameter()][long]$CachedTokens = 0,
        [Parameter()][long]$CandidatesTokens = 0,
        [Parameter()][long]$ThoughtsTokens = 0,
        [AllowNull()][object]$ReportedCostUsd = $null,
        [Parameter()][bool]$IsBatchDiscount = $true,
        [Parameter()][int]$PhotoCount = 0
    )
    [decimal]$cost = if ($null -ne $ReportedCostUsd) {
        [Math]::Round([decimal]$ReportedCostUsd, 6)
    }
    else {
        Get-GeminiRequestCostUsd -ModelName $JobModel -PromptTokens $PromptTokens -CachedTokens $CachedTokens `
            -CandidatesTokens $CandidatesTokens -ThoughtsTokens $ThoughtsTokens -CustomRates $budgetLedger["CustomModelRates"] -IsBatch $IsBatchDiscount
    }
    $monthBudget["PromptTokens"]           = [long]$monthBudget["PromptTokens"] + $PromptTokens
    $monthBudget["CachedTokens"]           = [long]$monthBudget["CachedTokens"] + $CachedTokens
    $monthBudget["OutputAndThoughtTokens"] = [long]$monthBudget["OutputAndThoughtTokens"] + $CandidatesTokens + $ThoughtsTokens
    $monthBudget["LocalTrackedSpentUsd"]   = [double][Math]::Round(([decimal]$monthBudget["LocalTrackedSpentUsd"] + $cost), 6)
    $monthBudget["EffectiveSpentUsd"]      = [double][Math]::Round(([decimal]$monthBudget["EffectiveSpentUsd"] + $cost), 6)
    $monthBudget["CloudPhotosTagged"]      = [int]$monthBudget["CloudPhotosTagged"] + $PhotoCount
    $monthBudget["UpdatedUtc"]             = [datetime]::UtcNow.ToString("o")
    $stats.ActualCostUsd                   = [double][Math]::Round(([decimal]$stats.ActualCostUsd + $cost), 6)
    return $cost
}

$getJobStatusRemote = {
    param([System.Collections.IDictionary]$JobRecord)
    $jMode = [string]$JobRecord["ProviderMode"]
    $jRemote = [string]$JobRecord["RemoteJobName"]
    $jKeyInfo = Resolve-CloudApiKey -ProviderMode $jMode -DotEnvMap $dotEnvMap
    if ([string]::IsNullOrWhiteSpace($jKeyInfo.Value)) {
        throw "API key missing for provider mode '$jMode' (check .env file '$resolvedEnvFile')."
    }
    if ($jMode -eq "GooglePaidBatch") {
        return (Get-GeminiPaidBatchJobStatus -ApiBaseUrl $GeminiApiBaseUrl -ApiKey $jKeyInfo.Value -RemoteJobName $jRemote -TimeoutSeconds $HttpTimeoutSeconds)
    }
    elseif ($jMode -eq "OpenCodePaidBatch") {
        return (Get-OpenCodePaidBatchJobStatus -ApiBaseUrl $OpenCodeApiBaseUrl -ApiKey $jKeyInfo.Value -BatchId $jRemote -TimeoutSeconds $HttpTimeoutSeconds)
    }
    throw "Remote batch status is not applicable for provider mode '$jMode'."
}

$collectCompletedJobs = {
    param([switch]$WaitUntilDone)
    $activeStatuses = @("Submitted", "Pending", "Running", "Succeeded")
    $jobsToProcess = @($batchState["Jobs"] | Where-Object { [string]$_["Status"] -in $activeStatuses })
    if ($jobsToProcess.Count -eq 0) {
        Write-Host "No active or uncollected batch jobs in '$BatchStatePath'." -ForegroundColor Yellow
        return
    }

    $deadline = [datetime]::UtcNow.AddSeconds($MaxWaitSeconds)
    $exifSession = $null
    try {
        while ($true) {
            $stillRunning = 0
            foreach ($job in $jobsToProcess) {
                if ([string]$job["Status"] -in @("CompletedApplied", "Failed", "Cancelled", "Expired")) { continue }
                $jMode   = [string]$job["ProviderMode"]
                $jRemote = [string]$job["RemoteJobName"]
                $jModel  = [string]$job["Model"]
                $jKeyInfo = Resolve-CloudApiKey -ProviderMode $jMode -DotEnvMap $dotEnvMap

                try {
                    $statusObj = & $getJobStatusRemote $job
                    $job["Status"] = $statusObj.State
                    $job["UpdatedAtUtc"] = [datetime]::UtcNow.ToString("o")
                    Write-Host ("  Job {0} [{1}/{2}]: {3} ({4})" -f $jRemote, $jMode, $jModel, $statusObj.State, $statusObj.RawState) -ForegroundColor Cyan

                    if ($statusObj.State -in @("Failed", "Cancelled", "Expired")) {
                        $stats.JobsFailed++
                        Write-SorterLog -Message "Batch job '$jRemote' ended with state '$($statusObj.State)': $($statusObj.ErrorMessage)" -Level "ERROR" -LogFile $LogPath
                        Export-BatchJobState -State $batchState -StatePath $BatchStatePath -LogFile $LogPath
                        continue
                    }
                    if ($statusObj.State -ne "Succeeded") {
                        $stillRunning++
                        continue
                    }

                    $submittedItems = @($job["Items"])
                    $rows = if ($jMode -eq "GooglePaidBatch") {
                        Get-GeminiPaidBatchJobResults -ApiBaseUrl $GeminiApiBaseUrl -ApiKey $jKeyInfo.Value -JobStatusObj $statusObj -SubmittedItems $submittedItems -TimeoutSeconds $HttpTimeoutSeconds
                    }
                    else {
                        Get-OpenCodePaidBatchJobResults -ApiBaseUrl $OpenCodeApiBaseUrl -ApiKey $jKeyInfo.Value -BatchId $jRemote -TimeoutSeconds $HttpTimeoutSeconds
                    }

                    $itemById = @{}
                    foreach ($it in $submittedItems) { $itemById[[string]$it["CustomId"]] = $it }

                    if (-not $WhatIfPreference -and $null -eq $exifSession) {
                        $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
                    }

                    [long]$sumIn = 0; [long]$sumCached = 0; [long]$sumOut = 0; [long]$sumThought = 0
                    [decimal]$rowCostSum = 0; $anyRowCost = $false
                    $appliedCount = 0

                    foreach ($row in @($rows)) {
                        $cid = [string]$row.CustomId
                        if (-not [string]::IsNullOrWhiteSpace($row.Error)) {
                            $stats.Errors++
                            Write-SorterLog -Message "Batch item '$cid' in job '$jRemote' failed: $($row.Error)" -Level "ERROR" -LogFile $LogPath
                            continue
                        }
                        if (-not $itemById.ContainsKey($cid)) {
                            Write-SorterLog -Message "Batch item '$cid' not found in local job manifest for '$jRemote'." -Level "WARN" -LogFile $LogPath
                            continue
                        }
                        $manifestItem = $itemById[$cid]
                        if ([bool]$manifestItem["Applied"]) { continue }

                        $sumIn      += [long]$row.PromptTokens
                        $sumCached  += [long]$row.CachedTokens
                        $sumOut     += [long]$row.CandidatesTokens
                        $sumThought += [long]$row.ThoughtsTokens
                        if ($null -ne $row.CostUsd) { $rowCostSum += [decimal]$row.CostUsd; $anyRowCost = $true }

                        $providerLabel = if ($jMode -eq "GooglePaidBatch") { "GeminiBatch:$jModel" } else { "OpenCodeBatch:$jModel" }
                        $filePaths = @($manifestItem["AllFilePaths"] | ForEach-Object { [string]$_ })
                        $exTags    = @($manifestItem["ExistingTags"] | ForEach-Object { [string]$_ })
                        $pFlat     = @($manifestItem["ProtectedFlatTags"] | ForEach-Object { [string]$_ })
                        $pHier     = @($manifestItem["ProtectedHierarchicalTags"] | ForEach-Object { [string]$_ })

                        try {
                            $ok = & $applyTagsToUnit -ExifSession $exifSession -UnitBaseName ([string]$manifestItem["UnitBaseName"]) `
                                -AllFilePaths $filePaths -ExistingTags $exTags -ProtectedFlatTags $pFlat -ProtectedHierarchicalTags $pHier `
                                -CandidateTags @($row.Tags) -ProviderLabel $providerLabel
                            if ($ok) {
                                $manifestItem["Applied"] = $true
                                $appliedCount++
                                $stats.PhotosTagged++
                            }
                        }
                        catch {
                            $stats.Errors++
                            Write-SorterLog -Message "Failed applying tags for batch item '$cid': $(Protect-SecretText $_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                        }
                    }

                    $reportedCost = if ($null -ne $statusObj.CostUsd) { $statusObj.CostUsd } elseif ($anyRowCost) { $rowCostSum } else { $null }
                    $jobCost = & $recordBatchSpend -JobModel $jModel -PromptTokens $sumIn -CachedTokens $sumCached `
                        -CandidatesTokens $sumOut -ThoughtsTokens $sumThought -ReportedCostUsd $reportedCost -IsBatchDiscount $true -PhotoCount $appliedCount

                    $job["Status"] = "CompletedApplied"
                    $job["ActualCostUsd"] = [double]$jobCost
                    $job["UpdatedAtUtc"] = [datetime]::UtcNow.ToString("o")
                    $stats.JobsCompleted++
                    Write-SorterLog -Message "Collected batch job '$jRemote' ($jMode/$jModel): applied=$appliedCount, cost=`$$([Math]::Round($jobCost, 6))." -Level "INFO" -LogFile $LogPath
                    if (-not $WhatIfPreference) { & $saveAllState }
                }
                catch {
                    $errInfo = Get-HttpErrorDetails -ErrorRecord $_
                    if ($jMode -eq "OpenCodePaidBatch" -and $errInfo.StatusCode -eq 409) {
                        $stillRunning++
                    }
                    else {
                        $stats.Errors++
                        Write-SorterLog -Message "Error checking/collecting batch job '$jRemote': $($errInfo.Message)" -Level "ERROR" -LogFile $LogPath
                    }
                }
            }

            if (-not $WaitUntilDone -or $stillRunning -eq 0) { break }
            if ([datetime]::UtcNow -ge $deadline) {
                Write-SorterLog -Message "Reached MaxWaitSeconds ($MaxWaitSeconds s) with $stillRunning batch job(s) still running. Re-run with -Action Collect later." -Level "WARN" -LogFile $LogPath
                break
            }
            Write-Host "  Waiting ${PollIntervalSeconds}s for $stillRunning running batch job(s)..." -ForegroundColor Gray
            Start-Sleep -Seconds $PollIntervalSeconds
        }
    }
    finally {
        Stop-ExifToolStayOpenSession -Session $exifSession
    }
}

Write-Host ""
Write-Host "Tag-MediaPhotosBatch" -ForegroundColor Cyan
Write-Host "  Path         : $resolvedPath [$pathSource] (Recurse=$Recurse)" -ForegroundColor Gray
Write-Host "  Database     : $(if ($NoDatabase) { '(disabled)' } else { "$DatabasePath [$dbSource]" })" -ForegroundColor Gray
Write-Host "  ProviderMode : $ProviderMode | Model=$effectiveModel | Action=$Action" -ForegroundColor Gray
Write-Host "  EnvFile      : $(if ($resolvedEnvFile) { $resolvedEnvFile } else { '(none)' }) | KeySource=$(if ($keyInfo.Source) { $keyInfo.Source } else { '(missing)' })" -ForegroundColor Gray
Write-Host "  BatchState   : $BatchStatePath" -ForegroundColor Gray
Write-Host "  Log file     : $LogPath" -ForegroundColor Gray
Write-Host ""

# Handle lifecycle-only actions directly against batch state
if ($Action -eq "Status") {
    $allJobs = @($batchState["Jobs"].ToArray())
    if ($allJobs.Count -eq 0) {
        Write-Host "No batch jobs recorded in '$BatchStatePath'." -ForegroundColor Yellow
    }
    else {
        foreach ($job in $allJobs) {
            if ([string]$job["Status"] -in @("Submitted", "Pending", "Running")) {
                try {
                    $st = & $getJobStatusRemote $job
                    $job["Status"] = $st.State
                    $job["UpdatedAtUtc"] = [datetime]::UtcNow.ToString("o")
                }
                catch {
                    Write-SorterLog -Message "Status check failed for '$($job['RemoteJobName'])': $(Protect-SecretText $_.Exception.Message)" -Level "WARN" -LogFile $LogPath
                }
            }
            Write-Host ("  - {0} | {1} | {2} | Status={3} | Items={4}" -f $job["RemoteJobName"], $job["ProviderMode"], $job["Model"], $job["Status"], @($job["Items"]).Count) -ForegroundColor Gray
        }
        Export-BatchJobState -State $batchState -StatePath $BatchStatePath -LogFile $LogPath
    }
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

if ($Action -eq "Cancel") {
    $activeJobs = @($batchState["Jobs"] | Where-Object { [string]$_["Status"] -in @("Submitted", "Pending", "Running") })
    if ($activeJobs.Count -eq 0) {
        Write-Host "No running batch jobs to cancel in '$BatchStatePath'." -ForegroundColor Yellow
    }
    else {
        foreach ($job in $activeJobs) {
            $jMode = [string]$job["ProviderMode"]
            $jRemote = [string]$job["RemoteJobName"]
            if ($PSCmdlet.ShouldProcess("$jRemote ($jMode)", "Cancel remote batch job")) {
                $jKeyInfo = Resolve-CloudApiKey -ProviderMode $jMode -DotEnvMap $dotEnvMap
                if ([string]::IsNullOrWhiteSpace($jKeyInfo.Value)) {
                    throw "API key missing for cancelling '$jRemote' ($jMode)."
                }
                try {
                    if ($jMode -eq "GooglePaidBatch") {
                        [void](Stop-GeminiPaidBatchJob -ApiBaseUrl $GeminiApiBaseUrl -ApiKey $jKeyInfo.Value -RemoteJobName $jRemote -TimeoutSeconds $HttpTimeoutSeconds)
                    }
                    elseif ($jMode -eq "OpenCodePaidBatch") {
                        [void](Stop-OpenCodePaidBatchJob -ApiBaseUrl $OpenCodeApiBaseUrl -ApiKey $jKeyInfo.Value -BatchId $jRemote -TimeoutSeconds $HttpTimeoutSeconds)
                    }
                    $job["Status"] = "Cancelled"
                    $job["UpdatedAtUtc"] = [datetime]::UtcNow.ToString("o")
                    $stats.JobsCancelled++
                    Write-Host "  Cancelled job: $jRemote" -ForegroundColor Yellow
                    Write-SorterLog -Message "Cancelled batch job '$jRemote' ($jMode)." -Level "INFO" -LogFile $LogPath
                }
                catch {
                    $stats.Errors++
                    Write-SorterLog -Message "Failed to cancel batch job '$jRemote': $(Protect-SecretText $_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                }
            }
        }
        if (-not $WhatIfPreference) { Export-BatchJobState -State $batchState -StatePath $BatchStatePath -LogFile $LogPath }
    }
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

if ($Action -eq "Collect") {
    & $collectCompletedJobs -WaitUntilDone:$false
    $stats.CloudSpentMonthUsd = [double]$monthBudget["EffectiveSpentUsd"]
    $stats.VocabularySize     = $tagDictionary["Tags"].Count
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

# Validate prerequisites for SubmitOnly / SubmitAndWait (skip strict secret failure during -WhatIf so preview always works)
$openCodeCliBin = $null
if (-not $WhatIfPreference) {
    if ($ProviderMode -eq "OpenCodeFree") {
        $openCodeCliBin = Resolve-OpenCodeCliBinary -ConfiguredPath $OpenCodeCliPath
        if ($null -eq $openCodeCliBin) {
            throw "OpenCode CLI ('$OpenCodeCliPath') was not found. Free OpenCode models require the official OpenCode CLI (direct HTTP calls return 403). Install OpenCode from https://opencode.ai or pass -OpenCodeCliPath."
        }
    }
    elseif ([string]::IsNullOrWhiteSpace($apiKey)) {
        $expectedVars = switch ($ProviderMode) {
            "GoogleFree"        { "GEMINI_FREE_API_KEY (or GEMINI_API_KEY)" }
            "GooglePaidBatch"   { "GEMINI_PAID_API_KEY (or GEMINI_API_KEY)" }
            "OpenCodePaidBatch" { "OPENCODE_API_KEY" }
        }
        throw "API key missing for ProviderMode='$ProviderMode'. Copy .env.example to .env and set $expectedVars, or pass -EnvFile."
    }
}

# Validate Action compatibility for free queues
if ($isFreeQueue -and $Action -eq "SubmitOnly") {
    Write-SorterLog -Message "Mode '$ProviderMode' is a sequential free queue (no remote batch API); executing synchronously as SubmitAndWait." -Level "WARN" -LogFile $LogPath
}

# Build extension filter (identical rules to Tag-MediaPhotos.ps1)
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
        if ($e -notin $script:AllSupportedExts) { continue }
        [void]$allowedInclude.Add($e)
    }
    $effectiveExtensions.IntersectWith($allowedInclude)
}
foreach ($e in @(& $normalizeExtList $ExcludeExtensions)) { [void]$effectiveExtensions.Remove($e) }

# Step 1: Scan files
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
$stats.TotalFilesScanned = $allMediaFiles.Count
Write-Host "[1/4] Found $($allMediaFiles.Count) photo file(s)." -ForegroundColor Green

# Step 2: Group JPG+RAW units
Write-Host "[2/4] Grouping JPG+RAW photo units..." -ForegroundColor Cyan
$photoUnits = @(Group-MediaPhotoUnits -Files $allMediaFiles -Database $sorterDb)
$stats.PhotoUnitsTotal = $photoUnits.Count
$stats.PairsGrouped    = @($photoUnits | Where-Object { $_.RasterFiles.Count -gt 0 -and $_.RawFiles.Count -gt 0 }).Count
Write-Host "[2/4] Grouped into $($stats.PhotoUnitsTotal) photo unit(s) ($($stats.PairsGrouped) JPG+RAW pairs)." -ForegroundColor Green

if ($photoUnits.Count -eq 0) {
    Write-SorterLog -Message "No supported photo files found in '$resolvedPath'." -Level "WARN" -LogFile $LogPath
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

# Build lookup of file paths already queued in active uncollected remote batch jobs (idempotency guard)
$pendingFileSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($j in $batchState["Jobs"]) {
    if ([string]$j["Status"] -in @("Submitted", "Pending", "Running", "Succeeded")) {
        foreach ($it in @($j["Items"])) {
            if (-not [bool]$it["Applied"]) {
                foreach ($fp in @($it["AllFilePaths"])) {
                    [void]$pendingFileSet.Add((Get-NormalizedPath -Path ([string]$fp)))
                }
            }
        }
    }
}

$getCandidateSidecars = {
    param([System.IO.FileInfo]$fileItem, [string]$unitBaseName)
    if ($fileItem.Extension.ToLowerInvariant() -in $script:RawExtensions) {
        return @(($fileItem.FullName + ".xmp"), (Join-Path -Path $fileItem.DirectoryName -ChildPath ($unitBaseName + ".xmp")))
    }
    return @(($fileItem.FullName + ".xmp"))
}

# Step 3: Cache filter & ExifTool existing tag scan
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
    Write-Host "[3/4] Reading existing photo/XMP tags via ExifTool ($($pathsToReadTags.Count) files)..." -ForegroundColor Cyan
    $existingTagMap = Get-BatchExistingPhotoTags -ExifToolBinary $resolvedExifTool -TargetPaths $pathsToReadTags.ToArray() -ShowProgress $true -ProgressActivity "[3/4] Reading existing photo/XMP tags" -LogFile $LogPath
    foreach ($entry in $existingTagMap.Values) {
        foreach ($pn in $entry.DetectedPeopleNames) { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn }
        foreach ($pf in $entry.ProtectedFlatTags)   { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pf }
        foreach ($ph in $entry.ProtectedHierarchicalTags) {
            foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $ph)) { Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn }
        }
    }
    foreach ($entry in $existingTagMap.Values) {
        foreach ($t in $entry.NormalTags) {
            if (-not $tagDictionary["Tags"].ContainsKey($t) -and -not (Test-IsTagProtectedOrForbiddenForAi -TagValue $t -Dictionary $tagDictionary)) {
                $tagDictionary["Tags"][$t] = @{ Count = 1; LastUsedUtc = $nowSeedUtc }
            }
        }
    }
}

# Classify units: PairSync vs pending AI queue
$aiWorkUnits = [System.Collections.Generic.List[object]]::new()
$pairSyncExifSession = $null
try {
    $uIdx = 0
    foreach ($unit in $photoUnits) {
        $uIdx++
        if ($cachedUnitIndices.Contains($uIdx)) { $stats.CacheHits++; continue }
        $allUnitFiles = @($unit.RasterFiles) + @($unit.RawFiles)
        $unitFilePaths = @($allUnitFiles | ForEach-Object { Get-NormalizedPath -Path $_.FullName })

        $alreadyPending = $false
        foreach ($fp in $unitFilePaths) { if ($pendingFileSet.Contains($fp)) { $alreadyPending = $true; break } }
        if ($alreadyPending) { $stats.SkippedPendingInBatch++; continue }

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

        $existingArray = @($unitExistingTags.ToArray())
        $protFlatArray = @($unitProtectedFlat.ToArray())
        $protHierArray = @($unitProtectedHier.ToArray())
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

        if ($pairSyncOnly) {
            if (-not $WhatIfPreference -and $null -eq $pairSyncExifSession) {
                $pairSyncExifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
            }
            $ok = & $applyTagsToUnit -ExifSession $pairSyncExifSession -UnitBaseName $unit.BaseName `
                -AllFilePaths $unitFilePaths -ExistingTags $existingArray -ProtectedFlatTags $protFlatArray `
                -ProtectedHierarchicalTags $protHierArray -CandidateTags @() -ProviderLabel "PairSync"
            if ($ok) { $stats.PairSyncedWithoutAi++ }
            continue
        }

        if ($needsAi) {
            if ($MaxRequestsPerRun -gt 0 -and $aiWorkUnits.Count -ge $MaxRequestsPerRun) { break }
            $previewFile = if ($unit.RasterFiles.Count -gt 0) { $unit.RasterFiles[0] } else { $unit.RawFiles[0] }
            $aiWorkUnits.Add([ordered]@{
                CustomId                  = "u_{0:D6}" -f $uIdx
                UnitBaseName              = $unit.BaseName
                PreviewPath               = (Get-NormalizedPath -Path $previewFile.FullName)
                AllFilePaths              = $unitFilePaths
                ExistingTags              = $existingArray
                ProtectedFlatTags         = $protFlatArray
                ProtectedHierarchicalTags = $protHierArray
            })
        }
    }
}
finally {
    Stop-ExifToolStayOpenSession -Session $pairSyncExifSession
}

# Cost estimation & -WhatIf dry run (ZERO network or CLI calls)
$estCost = Get-CloudBatchEstimatedCostUsd -ModelName $effectiveModel -PhotoCount $aiWorkUnits.Count -IsBatch $isPaidBatch -CustomRates $budgetLedger["CustomModelRates"]
$stats.EstimatedCostUsd = [double]$estCost
$estChunks = if ($aiWorkUnits.Count -gt 0) { [int][Math]::Ceiling($aiWorkUnits.Count / [double]$BatchChunkSize) } else { 0 }

Write-Host ("[4/4] Pending AI units: {0} | Estimated chunks: {1} | Estimated cost: `${2:N4} USD ({3}, {4})" -f $aiWorkUnits.Count, $estChunks, $estCost, $ProviderMode, $effectiveModel) -ForegroundColor Cyan

if ($WhatIfPreference) {
    Write-SorterLog -Message "WhatIf: Would process $($aiWorkUnits.Count) unit(s) in $estChunks chunk(s) via $ProviderMode/$effectiveModel. Estimated cost: `$$([Math]::Round($estCost, 6)) USD." -Level "WHATIF" -LogFile $LogPath
    Write-Host "  [WhatIf] Simulation mode active — zero API/CLI calls were made." -ForegroundColor Green
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

if ($aiWorkUnits.Count -eq 0) {
    Write-Host "  No new photo units require AI tagging." -ForegroundColor Green
    if ($isPaidBatch -and $Action -eq "SubmitAndWait") {
        & $collectCompletedJobs -WaitUntilDone:$true
    }
    & $saveAllState
    $stats.CloudSpentMonthUsd = [double]$monthBudget["EffectiveSpentUsd"]
    $stats.VocabularySize     = $tagDictionary["Tags"].Count
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

# Enforce budget cap for paid batch modes
if ($isPaidBatch) {
    $effectiveSpentNow = [decimal]$monthBudget["EffectiveSpentUsd"]
    if ($effectiveSpentNow -ge $cloudBudgetCapUsd -or ($effectiveSpentNow + $estCost) -gt $cloudBudgetCapUsd) {
        $stats.BudgetCapTriggered = $true
        $capMsg = "Cloud budget cap reached/exceeded (Spent=`$$([Math]::Round($effectiveSpentNow, 4)) + Est=`$$([Math]::Round($estCost, 4)) > Cap=`$$cloudBudgetCapUsd). Aborting paid batch submission."
        Write-SorterLog -Message $capMsg -Level "WARN" -LogFile $LogPath
        throw $capMsg
    }
}

$vocabIndex = Build-VocabularyIndexes -Dictionary $tagDictionary
$topVocab   = if ($MaxPromptVocabularyTags -gt 0) { @($vocabIndex.OrderedTags | Select-Object -First $MaxPromptVocabularyTags) } else { @() }

if ($isPaidBatch) {
    $maxPayloadBytes = [long]$MaxBatchPayloadMB * 1048576L
    $inlineThreshBytes = [long]$GeminiInlineThresholdMB * 1048576L

    $preparedItems = [System.Collections.Generic.List[object]]::new()
    foreach ($wu in $aiWorkUnits) {
        $imgPayload = Get-ResizedImageBase64 -FilePath $wu["PreviewPath"] -MaxDimension $MaxImageDimension -ExifToolBinary $resolvedExifTool
        if ($null -eq $imgPayload) {
            $stats.SkippedUnsupportedFormat++
            Write-SorterLog -Message "Skipping '$($wu["PreviewPath"])': could not extract or decode a valid image preview." -Level "WARN" -LogFile $LogPath
            continue
        }
        $promptExisting = if ($ExistingTagMode -eq "Complete") { @($wu["ExistingTags"]) } else { @() }
        $promptText = Build-TaggingPrompt -Lang $Language -TargetTotalTags $MaxTags -ExistingPhotoTags $promptExisting -TopVocabularyTags $topVocab -OnlyVocabulary $LockVocabulary.IsPresent
        $preparedItems.Add([PSCustomObject]@{
            CustomId                  = $wu["CustomId"]
            UnitBaseName              = $wu["UnitBaseName"]
            PreviewPath               = $wu["PreviewPath"]
            AllFilePaths              = $wu["AllFilePaths"]
            ExistingTags              = $wu["ExistingTags"]
            ProtectedFlatTags         = $wu["ProtectedFlatTags"]
            ProtectedHierarchicalTags = $wu["ProtectedHierarchicalTags"]
            PromptText                = $promptText
            ImageBase64               = $imgPayload.Base64
            MimeType                  = $imgPayload.MimeType
            ApproxBytes               = [long]($imgPayload.Base64.Length + $promptText.Length + 1024)
        })
    }

    # Partition into chunks respecting both BatchChunkSize and payload byte cap (for OpenCode 64 MiB limit)
    $chunks = [System.Collections.Generic.List[object]]::new()
    $currChunk = [System.Collections.Generic.List[object]]::new()
    [long]$currBytes = 0
    foreach ($pi in $preparedItems) {
        $wouldExceedCount = ($currChunk.Count -ge $BatchChunkSize)
        $wouldExceedBytes = ($ProviderMode -eq "OpenCodePaidBatch" -and $currChunk.Count -gt 0 -and ($currBytes + $pi.ApproxBytes) -gt $maxPayloadBytes)
        if ($wouldExceedCount -or $wouldExceedBytes) {
            $chunks.Add(@($currChunk.ToArray()))
            $currChunk = [System.Collections.Generic.List[object]]::new()
            $currBytes = 0
        }
        $currChunk.Add($pi)
        $currBytes += $pi.ApproxBytes
    }
    if ($currChunk.Count -gt 0) { $chunks.Add(@($currChunk.ToArray())) }

    $chunkNum = 0
    foreach ($chunk in $chunks) {
        $chunkNum++
        if ($ProviderMode -eq "OpenCodePaidBatch") {
            $openCount = @($batchState["Jobs"] | Where-Object { [string]$_["ProviderMode"] -eq "OpenCodePaidBatch" -and [string]$_["Status"] -in @("Submitted", "Pending", "Running") }).Count
            if ($openCount -ge 10) {
                Write-SorterLog -Message "OpenCode limit of 10 concurrent open batches reached. Stopping new submissions; collect finished batches first." -Level "WARN" -LogFile $LogPath
                break
            }
        }
        $displayName = "smartmediasorter-{0}-{1}" -f (Get-Date -Format "yyyyMMdd-HHmmss"), $chunkNum
        $submitRes = if ($ProviderMode -eq "GooglePaidBatch") {
            Submit-GeminiPaidBatchJob -ApiBaseUrl $GeminiApiBaseUrl -ModelName $effectiveModel -ApiKey $apiKey `
                -BatchItems @($chunk) -ThinkingLevel $GeminiThinkingLevel -DisplayName $displayName `
                -UseInlineThresholdBytes $inlineThreshBytes -ForceFileUpload:$ForceGeminiFileUpload -TimeoutSeconds $HttpTimeoutSeconds
        }
        else {
            Submit-OpenCodePaidBatchJob -ApiBaseUrl $OpenCodeApiBaseUrl -ModelName $effectiveModel -ApiKey $apiKey `
                -BatchItems @($chunk) -MaxOutputTokens 384 -TimeoutSeconds $HttpTimeoutSeconds
        }

        $manifestItems = @($chunk | ForEach-Object {
            [ordered]@{
                CustomId                  = [string]$_.CustomId
                UnitBaseName              = [string]$_.UnitBaseName
                PreviewPath               = [string]$_.PreviewPath
                AllFilePaths              = @($_.AllFilePaths)
                ExistingTags              = @($_.ExistingTags)
                ProtectedFlatTags         = @($_.ProtectedFlatTags)
                ProtectedHierarchicalTags = @($_.ProtectedHierarchicalTags)
                Applied                   = $false
            }
        })
        $jobRecord = [ordered]@{
            JobId         = [guid]::NewGuid().ToString("N")
            ProviderMode  = $ProviderMode
            Model         = $effectiveModel
            SubmitMode    = $submitRes.SubmitMode
            RemoteJobName = $submitRes.RemoteJobName
            InputFileName = $submitRes.InputFileName
            Status        = $submitRes.State
            CreatedAtUtc  = [datetime]::UtcNow.ToString("o")
            UpdatedAtUtc  = [datetime]::UtcNow.ToString("o")
            ActualCostUsd = [double]0.0
            Items         = $manifestItems
        }
        $batchState["Jobs"].Add($jobRecord)
        # Immediately persist to avoid double-billing if the script crashes later
        Export-BatchJobState -State $batchState -StatePath $BatchStatePath -LogFile $LogPath

        $stats.JobsSubmitted++
        $stats.PhotosSubmitted += $chunk.Count
        Write-Host ("  Submitted chunk {0}/{1}: {2} ({3} photos, mode={4})" -f $chunkNum, $chunks.Count, $submitRes.RemoteJobName, $chunk.Count, $submitRes.SubmitMode) -ForegroundColor Green
        Write-SorterLog -Message "Submitted batch job '$($submitRes.RemoteJobName)' ($ProviderMode/$effectiveModel, photos=$($chunk.Count), mode=$($submitRes.SubmitMode))." -Level "INFO" -LogFile $LogPath
    }

    if ($Action -eq "SubmitOnly") {
        Write-Host ""
        Write-Host "Jobs submitted. Collect results later with:" -ForegroundColor Cyan
        Write-Host "  .\Tag-MediaPhotosBatch.ps1 -Path `"$resolvedPath`" -ProviderMode $ProviderMode -Action Collect" -ForegroundColor Green
    }
    else {
        & $collectCompletedJobs -WaitUntilDone:$true
    }
}
else {
    # Free paced queue modes: GoogleFree / OpenCodeFree
    $minIntervalMs = [int][Math]::Ceiling(60000.0 / [Math]::Max(1, $RequestsPerMinute))
    $exifSession = $null
    $processedSinceSave = 0
    try {
        $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
        $idx = 0
        foreach ($wu in $aiWorkUnits) {
            $idx++
            $itemStart = [datetime]::UtcNow
            $imgPayload = Get-ResizedImageBase64 -FilePath $wu["PreviewPath"] -MaxDimension $MaxImageDimension -ExifToolBinary $resolvedExifTool
            if ($null -eq $imgPayload) {
                $stats.SkippedUnsupportedFormat++
                Write-SorterLog -Message "Skipping '$($wu["PreviewPath"])': could not extract or decode a valid image preview." -Level "WARN" -LogFile $LogPath
                continue
            }

            $promptExisting = if ($ExistingTagMode -eq "Complete") { @($wu["ExistingTags"]) } else { @() }
            $promptText = Build-TaggingPrompt -Lang $Language -TargetTotalTags $MaxTags -ExistingPhotoTags $promptExisting -TopVocabularyTags $topVocab -OnlyVocabulary $LockVocabulary.IsPresent

            $qRes = if ($ProviderMode -eq "GoogleFree") {
                Invoke-GoogleFreeQueuedItem -ApiBaseUrl $GeminiApiBaseUrl -ModelName $effectiveModel -ApiKey $apiKey `
                    -ThinkingLevel $GeminiThinkingLevel -PromptText $promptText -ImageBase64 $imgPayload.Base64 `
                    -MimeType $imgPayload.MimeType -TimeoutSeconds $HttpTimeoutSeconds -LogFile $LogPath
            }
            else {
                try {
                    Invoke-OpenCodeFreeCliTagging -CliBinary $openCodeCliBin -ModelName $effectiveModel -PromptText $promptText `
                        -ImageBase64 $imgPayload.Base64 -MimeType $imgPayload.MimeType -TimeoutSeconds $HttpTimeoutSeconds
                }
                catch {
                    [PSCustomObject]@{
                        Success = $false; Tags = @(); PromptTokens = [long]0; CachedTokens = [long]0
                        CandidatesTokens = [long]0; ThoughtsTokens = [long]0; ProviderLabel = "OpenCodeFree:$effectiveModel"
                        QuotaExhausted = $false; Error = (Protect-SecretText -Text $_.Exception.Message)
                    }
                }
            }

            if (-not $qRes.Success) {
                $stats.Errors++
                Write-SorterLog -Message "Free queue error for '$($wu["UnitBaseName"])' ($ProviderMode): $($qRes.Error)" -Level "ERROR" -LogFile $LogPath
                if ($qRes.QuotaExhausted) {
                    $stats.QuotaExhausted = $true
                    Write-SorterLog -Message "Quota exhausted in '$ProviderMode'. Saving checkpoint and stopping cleanly; re-run later to resume." -Level "WARN" -LogFile $LogPath
                    break
                }
                continue
            }

            $stats.PhotosSubmitted++
            $ok = & $applyTagsToUnit -ExifSession $exifSession -UnitBaseName $wu["UnitBaseName"] `
                -AllFilePaths @($wu["AllFilePaths"]) -ExistingTags @($wu["ExistingTags"]) -ProtectedFlatTags @($wu["ProtectedFlatTags"]) `
                -ProtectedHierarchicalTags @($wu["ProtectedHierarchicalTags"]) -CandidateTags @($qRes.Tags) -ProviderLabel $qRes.ProviderLabel
            if ($ok) {
                $stats.PhotosTagged++
                $processedSinceSave++
                $monthBudget["CloudPhotosTagged"] = [int]$monthBudget["CloudPhotosTagged"] + 1
                $monthBudget["PromptTokens"]      = [long]$monthBudget["PromptTokens"] + $qRes.PromptTokens
                $monthBudget["OutputAndThoughtTokens"] = [long]$monthBudget["OutputAndThoughtTokens"] + $qRes.CandidatesTokens + $qRes.ThoughtsTokens
                if ($processedSinceSave -ge 10) {
                    & $saveAllState
                    $processedSinceSave = 0
                }
            }

            if ($idx -lt $aiWorkUnits.Count -and $minIntervalMs -gt 0) {
                $elapsedMs = ([datetime]::UtcNow - $itemStart).TotalMilliseconds
                $sleepMs = [int][Math]::Max(0, $minIntervalMs - $elapsedMs)
                if ($sleepMs -gt 0) { Start-Sleep -Milliseconds $sleepMs }
            }
        }
    }
    finally {
        Stop-ExifToolStayOpenSession -Session $exifSession
        & $saveAllState
    }
}

$stats.CloudSpentMonthUsd = [double]$monthBudget["EffectiveSpentUsd"]
$stats.VocabularySize     = $tagDictionary["Tags"].Count

Write-Host ""
Write-Host "=== Tag-MediaPhotosBatch Summary ===" -ForegroundColor Cyan
Write-Host "Provider / Model    : $ProviderMode / $effectiveModel (Action=$Action)"
Write-Host "Photo units scanned : $($stats.PhotoUnitsTotal) (JPG+RAW pairs: $($stats.PairsGrouped), Total files: $($stats.TotalFilesScanned))"
Write-Host "Jobs submitted/done : $($stats.JobsSubmitted) submitted, $($stats.JobsCompleted) completed, $($stats.JobsFailed) failed"
Write-Host "Photos submitted    : $($stats.PhotosSubmitted) | Tagged: $($stats.PhotosTagged) | PairSync: $($stats.PairSyncedWithoutAi)"
Write-Host "Skipped             : $($stats.CacheHits) cache hits, $($stats.SkippedAlreadyTagged) already tagged, $($stats.SkippedPendingInBatch) pending in batch, $($stats.SkippedUnsupportedFormat) unsupported"
Write-Host ("Cost (this run)     : `${0:N6} USD (est: `${1:N4} USD) | Month: `${2:N4} / `${3:N2} cap" -f $stats.ActualCostUsd, $stats.EstimatedCostUsd, $stats.CloudSpentMonthUsd, $stats.CloudBudgetCapUsd) -ForegroundColor $(if ($stats.BudgetCapTriggered) { "Yellow" } else { "Green" })
Write-Host "Errors              : $($stats.Errors)$(if ($stats.QuotaExhausted) { ' (QuotaExhausted - rerun to resume)' } else { '' })" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Batch state         : $BatchStatePath"
Write-Host "Log file            : $($stats.LogPath)"
Write-Host "====================================" -ForegroundColor Cyan

if ($PassThru) { return [PSCustomObject]$stats }

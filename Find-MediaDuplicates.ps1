#Requires -Version 7.0
<#
.SYNOPSIS
    Detects duplicate files using a 3-stage strategy (filename hint with whole-file SHA-256,
    metadata-stripped image payload SHA-256, and perceptual dHash; content SHA-256 fallback;
    and reference library database check) and moves duplicates into a local _Duplicates folder.
.DESCRIPTION
    Scans -Path and isolates duplicate files while keeping the best original (8-tier priority:
    >=85% max byte size tier, sidecar presence, larger metadata/file size, clean stem without
    OS copy markers, previously kept original, _000/preferred stem, shortest name, alphabetical).
    System metadata files and sidecars (.xmp, .on1, .dop, .pp3) are excluded from independent
    scanning; sidecars belonging exclusively to moved duplicates are moved alongside them.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)][ValidateNotNullOrEmpty()][string]$Path = "X:\Pictures",
    [Parameter()][string]$ReferencePath = "X:\Pictures",
    [Parameter()][ValidateNotNullOrEmpty()][string]$DuplicateFolderName = "_Duplicates",
    [Parameter()][bool]$Recurse = $true,
    [Parameter()][switch]$NameMatchOnly,
    [Parameter()][ValidateRange(0, 16)][int]$MaxPerceptualDistance = 4,
    [Parameter()][string]$DatabasePath = "",
    [Parameter()][switch]$NoDatabase,
    [Parameter()][switch]$RebuildDatabase,
    [Parameter()][string]$LogPath = "",
    [Parameter()][string[]]$IncludeExtensions = @(),
    [Parameter()][ValidateRange(1, 64)][int]$ThrottleLimit = 8,
    [Parameter()][ValidateRange(10, 3600)][int]$DirectoryTimeoutSeconds = 300,
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath "SmartMediaCommon.ps1"
$dupEnginePath = [System.IO.Path]::Combine($PSScriptRoot, "lib", "DuplicateEngine.ps1")
foreach ($mod in @($commonModulePath, $dupEnginePath)) {
    if (-not (Test-Path -LiteralPath $mod -PathType Leaf)) { throw "Required shared module not found: '$mod'" }
    . $mod
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $LogPath = Join-Path -Path $scriptRoot -ChildPath ("FindMediaDuplicates_{0}.log" -f (Get-Date).ToString("yyyyMMdd_HHmmss"))
}
$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
    New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null
}
if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) {
    New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null
}
$resolvedLogPath = Get-NormalizedPath -Path (Resolve-Path -LiteralPath $LogPath).Path

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    Write-SorterLog -Message "Target directory does not exist: '$Path'" -Level "ERROR" -LogFile $resolvedLogPath
    throw "Target directory does not exist: '$Path'"
}
$resolvedRoot = Get-NormalizedPath -Path (Resolve-Path -LiteralPath $Path).Path
$normalizedExtensions = @($IncludeExtensions | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.ToLowerInvariant() })

if (Test-IsRecycleBinOrTrashPath -Path $resolvedRoot) {
    Write-SorterLog -Message "Refusing to run: scan root '$resolvedRoot' is inside a Recycle Bin or trash directory." -Level "ERROR" -LogFile $resolvedLogPath
    throw "Refusing to run: scan root '$resolvedRoot' is inside a Recycle Bin or trash directory."
}
if (-not [string]::IsNullOrWhiteSpace($ReferencePath) -and (Test-IsRecycleBinOrTrashPath -Path $ReferencePath)) {
    Write-SorterLog -Message "Refusing to run: reference path '$ReferencePath' is inside a Recycle Bin or trash directory." -Level "ERROR" -LogFile $resolvedLogPath
    throw "Refusing to run: reference path '$ReferencePath' is inside a Recycle Bin or trash directory."
}

$excludedSysList = @("Thumbs.db", "desktop.ini", ".DS_Store", ".smartmediasorter_db.json")
$excludedScList = @(".xmp", ".on1", ".dop", ".pp3")
$imagePayloadExts = @(".jpg", ".jpeg", ".webp", ".png", ".dng", ".tif", ".tiff", ".cr2", ".nef", ".arw", ".orf", ".pef")

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $refDb = if (-not [string]::IsNullOrWhiteSpace($ReferencePath)) { Get-NormalizedPath -Path ([System.IO.Path]::Combine($ReferencePath, ".smartmediasorter_db.json")) } else { $null }
    $DatabasePath = if ($refDb -and [System.IO.File]::Exists($refDb)) { $refDb } else { [System.IO.Path]::Combine($resolvedRoot, ".smartmediasorter_db.json") }
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

Write-SorterLog -Message "Starting Find-MediaDuplicates (Path='$resolvedRoot', ReferencePath='$ReferencePath', DatabasePath='$DatabasePath', DuplicateFolder='$DuplicateFolderName', Recurse=$Recurse, ThrottleLimit=$ThrottleLimit, NameMatchOnly=$NameMatchOnly, WhatIf=$WhatIfPreference, UseDatabase=$(-not $NoDatabase))" -Level "INFO" -LogFile $resolvedLogPath

$sorterDb = if (-not $NoDatabase -and -not $RebuildDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $resolvedLogPath
} else { New-EmptySorterDatabase }

# Collect directories to scan (skipping _Duplicates, ignored/trash/dot folders, and reparse points)
$scanDirectories = [System.Collections.Generic.List[string]]::new()
$dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
$dirStack.Push([System.IO.DirectoryInfo]::new($resolvedRoot))
while ($dirStack.Count -gt 0) {
    $currDir = $dirStack.Pop()
    if (Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) { continue }
    $scanDirectories.Add((Get-NormalizedPath -Path $currDir.FullName))
    if ($Recurse) {
        try { $subDirs = $currDir.GetDirectories() }
        catch { Write-SorterLog -Message "Cannot list directory '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $resolvedLogPath; continue }
        for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
            $sub = $subDirs[$idx]
            if (-not $sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase) -and
                -not (Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) -and -not (Test-IsReparsePoint -Directory $sub)) {
                $dirStack.Push($sub)
            }
        }
    }
}

$hashCache = @{}; $payloadHashCache = @{}; $perceptualHashCache = @{}
$allScannedFilesList = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
$scanErrorsCount = 0

if ($ThrottleLimit -gt 1 -and $scanDirectories.Count -gt 1) {
    $dbByDir = @{}
    if (-not $NoDatabase) {
        foreach ($tableName in @("DestinationFiles", "SourceFiles")) {
            foreach ($kv in $sorterDb[$tableName].GetEnumerator()) {
                $rec = $kv.Value
                $dPath = if ($rec.ContainsKey("DirectoryPath") -and -not [string]::IsNullOrWhiteSpace($rec["DirectoryPath"])) { [string]$rec["DirectoryPath"] } else { [System.IO.Path]::GetDirectoryName([string]$kv.Key) }
                if (-not $dbByDir.ContainsKey($dPath)) { $dbByDir[$dPath] = @{} }
                $dbByDir[$dPath][$kv.Key] = $rec
            }
        }
    }

    Write-Host "Scanning $($scanDirectories.Count) directories in parallel (ThrottleLimit=$ThrottleLimit, Timeout=${DirectoryTimeoutSeconds}s)..." -ForegroundColor Cyan
    $totalDirs = $scanDirectories.Count; $completedDirs = 0; $unsavedPreHashes = 0
    $workerScript = {
        param([string]$dirPath, [hashtable]$localDbSnap, [string]$commonPath, [string]$enginePath, [string[]]$exclSys, [string[]]$exclSc, [string[]]$normExts, [string]$logPath, [string]$dbPath, [bool]$nameOnly, [hashtable]$statusSync)
        . $commonPath; . $enginePath
        Invoke-DirectoryDuplicateScan -DirectoryPath $dirPath -LocalDbSnapshot $localDbSnap -ExcludedSystemFileNames $exclSys -ExcludedSidecarExtensions $exclSc `
            -NormalizedExtensions $normExts -ResolvedLogPath $logPath -DatabasePath $dbPath -NameMatchOnly $nameOnly -PrecomputeHashes $true -StatusSync $statusSync
    }

    $pool = [runspacefactory]::CreateRunspacePool(1, $ThrottleLimit)
    $pool.Open()
    $activeJobs = [System.Collections.Generic.List[object]]::new()
    $nextDirIdx = 0; $lastProgressUtc = [datetime]::UtcNow

    try {
        while ($nextDirIdx -lt $totalDirs -or $activeJobs.Count -gt 0) {
            while ($nextDirIdx -lt $totalDirs -and $activeJobs.Count -lt $ThrottleLimit) {
                $dPath = $scanDirectories[$nextDirIdx++]
                $dirDb = if ($dbByDir.ContainsKey($dPath)) { $dbByDir[$dPath] } else { @{} }
                $statusSync = [hashtable]::Synchronized(@{ Directory = $dPath; Stage = "Starting"; CurrentFile = ""; FileTotal = 0; StartedUtc = [datetime]::UtcNow })
                $ps = [powershell]::Create(); $ps.RunspacePool = $pool
                [void]$ps.AddScript($workerScript).AddArgument($dPath).AddArgument($dirDb).AddArgument($commonModulePath).AddArgument($dupEnginePath).
                    AddArgument($excludedSysList).AddArgument($excludedScList).AddArgument($normalizedExtensions).AddArgument($resolvedLogPath).
                    AddArgument($DatabasePath).AddArgument([bool]$NameMatchOnly).AddArgument($statusSync)
                $activeJobs.Add([PSCustomObject]@{ PowerShell = $ps; Handle = $ps.BeginInvoke(); Status = $statusSync; DirPath = $dPath })
            }

            $anyCompleted = $false
            for ($j = $activeJobs.Count - 1; $j -ge 0; $j--) {
                $job = $activeJobs[$j]
                $elapsedSec = ([datetime]::UtcNow - [datetime]$job.Status["StartedUtc"]).TotalSeconds
                if ($job.Handle.IsCompleted) {
                    $anyCompleted = $true; $completedDirs++; $lastProgressUtc = [datetime]::UtcNow
                    try { $outCol = $job.PowerShell.EndInvoke($job.Handle); $res = if ($null -ne $outCol -and $outCol.Count -gt 0) { $outCol[0] } else { $null } }
                    catch { $res = [PSCustomObject]@{ DirectoryPath = $job.DirPath; ErrorMessage = $_.Exception.Message } }
                    finally { $job.PowerShell.Dispose(); $activeJobs.RemoveAt($j) }

                    if ($null -eq $res) { continue }
                    if (-not [string]::IsNullOrWhiteSpace($res.ErrorMessage)) {
                        $scanErrorsCount++
                        Write-SorterLog -Message "Error scanning directory '$($res.DirectoryPath)': $($res.ErrorMessage)" -Level "ERROR" -LogFile $resolvedLogPath
                        continue
                    }

                    $preHashCount = $res.ComputedSha256.Count + $res.ComputedPayloadSha256.Count + $res.ComputedPerceptualHash.Count
                    Write-Host ("[{0}/{1}] Scanned '{2}' ({3} files, {4} pre-hashed, {5} ms)" -f $completedDirs, $totalDirs, $res.DirectoryPath, $res.Files.Count, $preHashCount, $res.ElapsedMs) -ForegroundColor DarkCyan

                    $fileLookup = @{}
                    foreach ($f in $res.Files) { $allScannedFilesList.Add($f); $fileLookup[(Get-NormalizedPath -Path $f.FullName)] = $f }
                    foreach ($kv in $res.ComputedSha256.GetEnumerator()) {
                        $hashCache["__precomputed__:$($kv.Key)"] = $kv.Value
                        if (-not $NoDatabase -and $fileLookup.ContainsKey($kv.Key)) { [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $fileLookup[$kv.Key] -ReferenceRoot $ReferencePath -Sha256 $kv.Value) }
                    }
                    foreach ($kv in $res.ComputedPayloadSha256.GetEnumerator()) {
                        $payloadHashCache["__precomputed__:$($kv.Key)"] = $kv.Value
                        if (-not $NoDatabase -and $fileLookup.ContainsKey($kv.Key)) { [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $fileLookup[$kv.Key] -ReferenceRoot $ReferencePath -PayloadSha256 $kv.Value) }
                    }
                    foreach ($kv in $res.ComputedPerceptualHash.GetEnumerator()) {
                        $perceptualHashCache["__precomputed__:$($kv.Key)"] = $kv.Value
                        if (-not $NoDatabase -and $fileLookup.ContainsKey($kv.Key)) { [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $fileLookup[$kv.Key] -ReferenceRoot $ReferencePath -PerceptualHash $kv.Value) }
                    }

                    $unsavedPreHashes += $preHashCount
                    if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $unsavedPreHashes -ge 50) {
                        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $resolvedLogPath; $unsavedPreHashes = 0
                    }
                }
                elseif ($elapsedSec -ge $DirectoryTimeoutSeconds) {
                    $anyCompleted = $true; $completedDirs++; $scanErrorsCount++; $lastProgressUtc = [datetime]::UtcNow
                    Write-SorterLog -Message "Timeout (${DirectoryTimeoutSeconds}s) scanning directory '$($job.DirPath)' at stage '$($job.Status['Stage'])', file '$($job.Status['CurrentFile'])'. Skipping stuck thread." -Level "ERROR" -LogFile $resolvedLogPath
                    try { $job.PowerShell.Stop() } catch { }
                    try { $job.PowerShell.Dispose() } catch { }
                    $activeJobs.RemoveAt($j)
                }
            }

            if (-not $anyCompleted) {
                if ((([datetime]::UtcNow - $lastProgressUtc).TotalSeconds -ge 5) -and $activeJobs.Count -gt 0) {
                    $lastProgressUtc = [datetime]::UtcNow
                    $activeSummaries = @($activeJobs | Select-Object -First 4 | ForEach-Object {
                        $el = [int]([datetime]::UtcNow - [datetime]$_.Status["StartedUtc"]).TotalSeconds
                        $cf = if (-not [string]::IsNullOrWhiteSpace($_.Status["CurrentFile"])) { ": $($_.Status['CurrentFile'])" } else { "" }
                        "'$($_.DirPath)' [$($_.Status['Stage'])$cf, ${el}s]"
                    })
                    $moreSuffix = if ($activeJobs.Count -gt 4) { " (+$($activeJobs.Count - 4) more)" } else { "" }
                    Write-Host ("   [ACTIVE {0}/{1}] Working on {2} thread(s): {3}{4}" -f $completedDirs, $totalDirs, $activeJobs.Count, ($activeSummaries -join "; "), $moreSuffix) -ForegroundColor DarkGray
                }
                Start-Sleep -Milliseconds 50
            }
        }
    }
    finally {
        foreach ($remJob in $activeJobs) { try { $remJob.PowerShell.Dispose() } catch { } }
        $pool.Close(); $pool.Dispose()
    }
    if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $unsavedPreHashes -gt 0) {
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $resolvedLogPath
    }
}
else {
    foreach ($dirPath in $scanDirectories) {
        $res = Invoke-DirectoryDuplicateScan -DirectoryPath $dirPath -ExcludedSystemFileNames $excludedSysList -ExcludedSidecarExtensions $excludedScList `
            -NormalizedExtensions $normalizedExtensions -ResolvedLogPath $resolvedLogPath -DatabasePath $DatabasePath -NameMatchOnly ([bool]$NameMatchOnly) -PrecomputeHashes $false
        if (-not [string]::IsNullOrWhiteSpace($res.ErrorMessage)) {
            $scanErrorsCount++
            Write-SorterLog -Message "Error scanning directory '$dirPath': $($res.ErrorMessage)" -Level "ERROR" -LogFile $resolvedLogPath
            continue
        }
        foreach ($f in $res.Files) { $allScannedFilesList.Add($f) }
    }
}

$allScannedFiles = @($allScannedFilesList | Sort-Object -Property FullName)
$stats = [ordered]@{
    TotalScanned = $allScannedFiles.Count; CandidateNameGroups = 0; DuplicateSetsFound = 0; DuplicatesMoved = 0
    HashesComputed = 0; PayloadHashesComputed = 0; PerceptualHashesComputed = 0; CacheHits = 0; DirectoryHashHits = 0
    Errors = $scanErrorsCount; LogPath = $resolvedLogPath; DatabasePath = if ($NoDatabase) { $null } else { $DatabasePath }
}

if ($allScannedFiles.Count -eq 0) {
    Write-SorterLog -Message "No matching files found to scan in '$resolvedRoot'." -Level "WARN" -LogFile $resolvedLogPath
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

$filesByDir = @{}
foreach ($sf in $allScannedFiles) {
    $normStem = Get-NormalizedBaseName -BaseName ([System.IO.Path]::GetFileNameWithoutExtension($sf.Name))
    Write-SorterLog -Message "Scanned file: '$($sf.FullName)' (Ext='$($sf.Extension.ToLowerInvariant())', NormName='$normStem', Size=$($sf.Length) bytes)" -Level "INFO" -LogFile $resolvedLogPath
    if (-not $NoDatabase -and -not $WhatIfPreference) {
        [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $sf -ReferenceRoot $ReferencePath)
    }
    $dirNorm = Get-NormalizedPath -Path $sf.DirectoryName
    if (-not $filesByDir.ContainsKey($dirNorm)) { $filesByDir[$dirNorm] = [System.Collections.Generic.List[object]]::new() }
    $filesByDir[$dirNorm].Add($sf)
}

foreach ($dirKey in $filesByDir.Keys) {
    $computedDirHash = Get-DirectoryStateHash -Files $filesByDir[$dirKey]
    foreach ($dirTable in @("SourceDirectories", "DestinationDirectories")) {
        if ($sorterDb[$dirTable].ContainsKey($dirKey)) {
            $prevEntry = $sorterDb[$dirTable][$dirKey]
            if ($prevEntry.ContainsKey("DirectoryHash") -and $prevEntry["DirectoryHash"] -eq $computedDirHash) { $stats.DirectoryHashHits++ }
            break
        }
    }
}

$sourceDirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$destDirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$plannedDuplicateTargets = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$quarantinedDuplicateFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$keptOriginalFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$commonMoveArgs = @{
    DupFolderName = $DuplicateFolderName; ReferencePath = $ReferencePath; PlannedTargets = $plannedDuplicateTargets
    QuarantinedFiles = $quarantinedDuplicateFiles; Database = $sorterDb; SourceDirsToRefresh = $sourceDirsToRefresh
    DestDirsToRefresh = $destDirsToRefresh; Stats = $stats; LogFile = $resolvedLogPath
}
$commonGroupArgs = @{
    Database = $sorterDb; Stats = $stats; ReferencePath = $ReferencePath
    NoDatabase = [bool]$NoDatabase; DatabasePath = $DatabasePath; LogFile = $resolvedLogPath
}

# STAGE 1: Group files by (Extension + NormalizedBaseName)
$nameGroups = @{}
foreach ($file in $allScannedFiles) {
    $groupKey = "{0}|{1}" -f $file.Extension.ToLowerInvariant(), (Get-NormalizedBaseName -BaseName ([System.IO.Path]::GetFileNameWithoutExtension($file.Name)))
    if (-not $nameGroups.ContainsKey($groupKey)) { $nameGroups[$groupKey] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
    $nameGroups[$groupKey].Add($file)
}

foreach ($groupKey in $nameGroups.Keys) {
    $candidates = $nameGroups[$groupKey]
    if ($candidates.Count -lt 2) { continue }

    $stats.CandidateNameGroups++
    $parts = $groupKey -split '\|', 2
    $extForGroup = $parts[0]
    $normStemForGroup = if ($parts.Count -gt 1) { $parts[1] } else { "" }
    Write-SorterLog -Message ("Stage 1 Candidate Name Group [$groupKey]: " + (($candidates | ForEach-Object { "'$($_.FullName)' ($($_.Length) B)" }) -join ", ")) -Level "INFO" -LogFile $resolvedLogPath

    # Step 1A: Identical byte size -> whole-file SHA-256
    $sizeGroups = @{}
    foreach ($cand in $candidates) {
        $lenKey = [string]$cand.Length
        if (-not $sizeGroups.ContainsKey($lenKey)) { $sizeGroups[$lenKey] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
        $sizeGroups[$lenKey].Add($cand)
    }
    foreach ($sameSizeFiles in $sizeGroups.Values) {
        if ($sameSizeFiles.Count -lt 2) { continue }
        $hashGroups = Invoke-HashCandidateGrouping @commonGroupArgs -Candidates $sameSizeFiles.ToArray() -HashMode "Sha256" -SessionCache $hashCache
        foreach ($shaKey in $hashGroups.Keys) {
            if ($hashGroups[$shaKey].Count -ge 2) {
                Move-ConfirmedDuplicateGroup @commonMoveArgs -KeptOriginals $keptOriginalFiles -IdenticalFiles $hashGroups[$shaKey].ToArray() `
                    -Sha256Hash $shaKey -DetectionStage "Stage1:Name+Content" -PreferredStem $normStemForGroup -WhatIf:$WhatIfPreference
            }
        }
    }

    if ($extForGroup -in $imagePayloadExts) {
        # Step 1B: Metadata-stripped Image Payload SHA-256
        $rem1B = @($candidates | Where-Object { -not $quarantinedDuplicateFiles.Contains((Get-NormalizedPath -Path $_.FullName)) })
        if ($rem1B.Count -ge 2) {
            $payloadGroups = Invoke-HashCandidateGrouping @commonGroupArgs -Candidates $rem1B -HashMode "PayloadSha256" -SessionCache $payloadHashCache
            foreach ($pShaKey in $payloadGroups.Keys) {
                if ($payloadGroups[$pShaKey].Count -ge 2) {
                    Move-ConfirmedDuplicateGroup @commonMoveArgs -KeptOriginals $keptOriginalFiles -IdenticalFiles $payloadGroups[$pShaKey].ToArray() `
                        -Sha256Hash $pShaKey -DetectionStage "Stage1:Name+ImagePayload" -PreferredStem $normStemForGroup -WhatIf:$WhatIfPreference
                }
            }
        }

        # Step 1C: Perceptual Hash (64-bit dHash) for resized/recompressed duplicates
        $rem1C = @($candidates | Where-Object { -not $quarantinedDuplicateFiles.Contains((Get-NormalizedPath -Path $_.FullName)) })
        if ($rem1C.Count -ge 2) {
            $pGroups = Invoke-HashCandidateGrouping @commonGroupArgs -Candidates $rem1C -HashMode "PerceptualHash" -SessionCache $perceptualHashCache
            $perceptualItems = @(foreach ($kv in $pGroups.GetEnumerator()) { foreach ($fi in $kv.Value) { [PSCustomObject]@{ File = $fi; PerceptualHash = [string]$kv.Key } } })
            if ($perceptualItems.Count -ge 2) {
                $sortedPerceptual = @($perceptualItems | Sort-Object -Property @{ Expression = { $_.File.Length }; Ascending = $false }, @{ Expression = { $_.File.FullName }; Ascending = $true })
                $clusteredIdx = [System.Collections.Generic.HashSet[int]]::new()
                for ($i = 0; $i -lt $sortedPerceptual.Count; $i++) {
                    if ($clusteredIdx.Contains($i)) { continue }
                    $anchor = $sortedPerceptual[$i]
                    $visualGroup = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
                    $visualGroup.Add($anchor.File); [void]$clusteredIdx.Add($i)
                    for ($j = $i + 1; $j -lt $sortedPerceptual.Count; $j++) {
                        if (-not $clusteredIdx.Contains($j) -and ((Get-PerceptualHashDistance -HashA $anchor.PerceptualHash -HashB $sortedPerceptual[$j].PerceptualHash) -le $MaxPerceptualDistance)) {
                            $visualGroup.Add($sortedPerceptual[$j].File); [void]$clusteredIdx.Add($j)
                        }
                    }
                    if ($visualGroup.Count -ge 2) {
                        Move-ConfirmedDuplicateGroup @commonMoveArgs -KeptOriginals $keptOriginalFiles -IdenticalFiles $visualGroup.ToArray() `
                            -Sha256Hash $anchor.PerceptualHash -DetectionStage "Stage1:Name+PerceptualHash" -PreferredStem $normStemForGroup -WhatIf:$WhatIfPreference
                    }
                }
            }
        }
    }
}

# STAGE 2: Content fallback (Extension + Byte Length + SHA-256)
if (-not $NameMatchOnly) {
    $extSizeGroups = @{}
    foreach ($file in $allScannedFiles) {
        if ($quarantinedDuplicateFiles.Contains((Get-NormalizedPath -Path $file.FullName))) { continue }
        $extSizeKey = "{0}|{1}" -f $file.Extension.ToLowerInvariant(), $file.Length
        if (-not $extSizeGroups.ContainsKey($extSizeKey)) { $extSizeGroups[$extSizeKey] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
        $extSizeGroups[$extSizeKey].Add($file)
    }
    foreach ($extSizeKey in $extSizeGroups.Keys) {
        $sameExtSize = $extSizeGroups[$extSizeKey]
        if ($sameExtSize.Count -lt 2) { continue }
        Write-SorterLog -Message ("Stage 2 Content Candidate Group (Same Extension & Size [$extSizeKey]): " + (($sameExtSize | ForEach-Object { "'$($_.FullName)'" }) -join ", ")) -Level "INFO" -LogFile $resolvedLogPath
        $hashGroups = Invoke-HashCandidateGrouping @commonGroupArgs -Candidates $sameExtSize.ToArray() -HashMode "Sha256" -SessionCache $hashCache
        foreach ($shaKey in $hashGroups.Keys) {
            if ($hashGroups[$shaKey].Count -ge 2) {
                Move-ConfirmedDuplicateGroup @commonMoveArgs -KeptOriginals $keptOriginalFiles -IdenticalFiles $hashGroups[$shaKey].ToArray() `
                    -Sha256Hash $shaKey -DetectionStage "Stage2:Content" -PreferredStem "" -WhatIf:$WhatIfPreference
            }
        }
    }
}

# STAGE 3: Reference Library / Database check against external DestinationFiles
if (-not $NoDatabase -and $sorterDb["DestinationFiles"].Count -gt 0) {
    $destByExtAndLength = @{}
    foreach ($destKey in $sorterDb["DestinationFiles"].Keys) {
        $normDestKey = Get-NormalizedPath -Path $destKey
        if (Test-IsSameOrChildPath -CandidatePath $normDestKey -ParentPath $resolvedRoot) { continue }
        $destRec = $sorterDb["DestinationFiles"][$destKey]
        $destLen = if ($destRec.ContainsKey("Length")) { [long]$destRec["Length"] } else { -1L }
        if ($destLen -lt 0) { continue }
        $lookupKey = "{0}|{1}" -f [System.IO.Path]::GetExtension($normDestKey).ToLowerInvariant(), $destLen
        if (-not $destByExtAndLength.ContainsKey($lookupKey)) { $destByExtAndLength[$lookupKey] = [System.Collections.Generic.List[string]]::new() }
        $destByExtAndLength[$lookupKey].Add($normDestKey)
    }

    foreach ($file in $allScannedFiles) {
        $normFilePath = Get-NormalizedPath -Path $file.FullName
        if ($quarantinedDuplicateFiles.Contains($normFilePath)) { continue }
        $lookupKey = "{0}|{1}" -f $file.Extension.ToLowerInvariant(), $file.Length
        if (-not $destByExtAndLength.ContainsKey($lookupKey)) { continue }

        $matchedDestOriginal = $null; $fileSha = $null
        foreach ($candDestPath in $destByExtAndLength[$lookupKey]) {
            if (-not (Test-Path -LiteralPath $candDestPath -PathType Leaf)) { continue }
            if ($null -eq $fileSha) {
                $hitsBefore = $stats.CacheHits; $wasInCache = $hashCache.ContainsKey($normFilePath)
                $fileSha = Get-CachedFileHash -FilePath $normFilePath -Cache $hashCache -Database $sorterDb -Stats $stats -FileItem $file -ReferenceRoot $ReferencePath
                if (-not $wasInCache -and ($stats.CacheHits -eq $hitsBefore)) { $stats.HashesComputed++ }
            }
            $hitsBeforeDest = $stats.CacheHits; $wasDestInCache = $hashCache.ContainsKey($candDestPath)
            $destSha = Get-CachedFileHash -FilePath $candDestPath -Cache $hashCache -Database $sorterDb -Stats $stats -ReferenceRoot $ReferencePath
            if (-not $wasDestInCache -and ($stats.CacheHits -eq $hitsBeforeDest)) { $stats.HashesComputed++ }

            if ($fileSha -eq $destSha) { $matchedDestOriginal = $candDestPath; break }
        }

        if ($null -ne $matchedDestOriginal) {
            $stats.DuplicateSetsFound++
            Move-SingleDuplicateToLocalSubfolder @commonMoveArgs -DuplicateFile $file `
                -OriginalFileFullPath $matchedDestOriginal -OriginalFileName ([System.IO.Path]::GetFileName($matchedDestOriginal)) `
                -Sha256Hash $fileSha -DetectionStage "Stage3:ReferenceDb" -WhatIf:$WhatIfPreference
        }
    }
}

# Persist updated directory and file hashes to database
if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    if (-not $WhatIfPreference) {
        foreach ($dirKey in $filesByDir.Keys) {
            $isDestDir = $sorterDb["DestinationDirectories"].ContainsKey($dirKey) -or
                (-not [string]::IsNullOrWhiteSpace($ReferencePath) -and (Test-IsSameOrChildPath -CandidatePath $dirKey -ParentPath $ReferencePath))
            if ($isDestDir) { [void]$destDirsToRefresh.Add($dirKey) } else { [void]$sourceDirsToRefresh.Add($dirKey) }
        }
        Update-DirectoryHashesOnDisk -Database $sorterDb -SourceDirsToRefresh $sourceDirsToRefresh -DestDirsToRefresh $destDirsToRefresh -NormalizedExtensions $normalizedExtensions
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $resolvedLogPath
        Write-SorterLog -Message "Updated shared hash database at '$DatabasePath'." -Level "INFO" -LogFile $resolvedLogPath
    }
    elseif (($stats.HashesComputed + $stats.PayloadHashesComputed + $stats.PerceptualHashesComputed) -gt 0) {
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $resolvedLogPath
        Write-SorterLog -Message "Saved newly computed file hashes ($($stats.HashesComputed) SHA-256, $($stats.PayloadHashesComputed) PayloadSha256, $($stats.PerceptualHashesComputed) PerceptualHash) to database '$DatabasePath' during WhatIf run." -Level "INFO" -LogFile $resolvedLogPath
    }
}

$summaryLine = "Completed Find-MediaDuplicates: Scanned=$($stats.TotalScanned), CandidateNameGroups=$($stats.CandidateNameGroups), DuplicateSetsFound=$($stats.DuplicateSetsFound), DuplicatesMoved=$($stats.DuplicatesMoved), HashesComputed=$($stats.HashesComputed), PayloadHashesComputed=$($stats.PayloadHashesComputed), PerceptualHashesComputed=$($stats.PerceptualHashesComputed), CacheHits=$($stats.CacheHits), DirHashHits=$($stats.DirectoryHashHits), Errors=$($stats.Errors). Log='$($stats.LogPath)'"
Write-SorterLog -Message $summaryLine -Level "INFO" -LogFile $resolvedLogPath

Write-Host ""
Write-Host "=== Find-MediaDuplicates Summary ===" -ForegroundColor Cyan
Write-Host "Total scanned         : $($stats.TotalScanned)"
Write-Host "Candidate name groups : $($stats.CandidateNameGroups)"
Write-Host "Duplicate sets found  : $($stats.DuplicateSetsFound)" -ForegroundColor Yellow
Write-Host "Duplicates moved      : $($stats.DuplicatesMoved)" -ForegroundColor Green
Write-Host "SHA-256 computed      : $($stats.HashesComputed) (Payload: $($stats.PayloadHashesComputed), Perceptual: $($stats.PerceptualHashesComputed), Cache hits: $($stats.CacheHits), DirHash hits: $($stats.DirectoryHashHits))" -ForegroundColor Gray
Write-Host "Errors                : $($stats.Errors)" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Database file         : $(if ($NoDatabase) { '(disabled)' } else { $stats.DatabasePath })"
Write-Host "Log file              : $($stats.LogPath)"
Write-Host "====================================" -ForegroundColor Cyan

if ($PassThru) { return [PSCustomObject]$stats }

#Requires -Version 7.0

<#
.SYNOPSIS
    Converts and synchronizes XMP sidecar files between <BaseName>.xmp (ON1 Photo RAW / Lightroom)
    and <FullName>.xmp (e.g. photo.orf.xmp used by digiKam / darktable / Immich), and optionally
    embeds sidecar metadata into .dng files for ON1 Photo RAW compatibility.

.DESCRIPTION
    Sync-MediaXmpSidecars.ps1 scans a photo directory (default: X:\Pictures) for RAW files and:
    - Mode SyncBoth (default):
        * For native RAW files (.orf, .arw, .cr2, .cr3, .nef, .rw2, .pef, .srw, .raf):
          - If only <FullName>.xmp exists (e.g. 2026-11-01_125805_000.orf.xmp), copies all XMP
            metadata to <BaseName>.xmp (2026-11-01_125805_000.xmp) for ON1 Photo RAW.
          - If only <BaseName>.xmp exists, copies all XMP metadata to <FullName>.xmp.
          - If BOTH exist, merges their tag sets (XMP-dc:Subject + XMP-lr:HierarchicalSubject,
            preserving People/person tags and face regions) and updates both files so they stay identical.
        * For .dng files: if an accompanying .dng.xmp or .xmp sidecar exists, embeds its keywords
          into the .dng file (as required by ON1 Photo RAW / Adobe DNG) and refreshes Sha256 in
          .smartmediasorter_db.json.
    - Mode FullNameToBaseName:
        Converts/updates <FullName>.xmp -> <BaseName>.xmp (ON1 Photo RAW / Lightroom format).
    - Mode BaseNameToFullName:
        Converts/updates <BaseName>.xmp -> <FullName>.xmp (digiKam / darktable / Immich format).

    Uses persistent ExifTool (-stay_open True) worker sessions (parallelized via RunspacePool up to
    -ThrottleLimit) for fast bulk processing and supports -WhatIf simulation and -PassThru statistics.

.EXAMPLE
    .\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures\2026\2026-11" -WhatIf
    Previews all XMP sidecar conversions/synchronizations without modifying any files.

.EXAMPLE
    .\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures" -Mode SyncBoth -ThrottleLimit 8
    Ensures every RAW file with an XMP sidecar has both <BaseName>.xmp and <FullName>.xmp in sync
    using up to 8 parallel workers, and embeds sidecar keywords into .dng files for ON1 Photo RAW.

.EXAMPLE
    .\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures\2026\2026-11" -Mode FullNameToBaseName
    Copies all *.orf.xmp / *.arw.xmp sidecars to *.xmp for ON1 Photo RAW without deleting originals.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path = "X:\Pictures",

    [Parameter()]
    [bool]$Recurse = $true,

    [Parameter()]
    [ValidateSet("SyncBoth", "FullNameToBaseName", "BaseNameToFullName")]
    [string]$Mode = "SyncBoth",

    [Parameter()]
    [bool]$EmbedDngFromSidecar = $true,

    [Parameter()]
    [switch]$RemoveSourceSidecar,

    [Parameter()]
    [ValidateRange(1, 64)]
    [int]$ThrottleLimit = 8,

    [Parameter()]
    [ValidateRange(1, 100000)]
    [int]$ExifToolRecycleAfter = 200,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$DuplicateFolderName = "_Duplicates",

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$ExifToolPath = "exiftool",

    [Parameter()]
    [string]$DatabasePath = "",

    [Parameter()]
    [switch]$NoDatabase,

    [Parameter()]
    [string]$LogPath = "",

    [Parameter()]
    [switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath "SmartMediaCommon.ps1"
if (-not (Test-Path -LiteralPath $commonModulePath -PathType Leaf)) {
    throw "Required shared module not found: '$commonModulePath'"
}
. $commonModulePath

$script:NativeRawExtensions = @(".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")
$script:AllRawExtensions    = $script:NativeRawExtensions + @(".dng")

function Copy-SyncSidecar {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$From, [string]$To, [string]$StatKey, [bool]$Remove, [string]$Note = ""
    )
    if ($PSCmdlet.ShouldProcess("$From -> $To", "Copy XMP sidecar")) {
        Copy-Item -LiteralPath $From -Destination $To -Force
        $stats[$StatKey]++
        Write-SorterLog -Message "Copied '$From' -> '$To' $Note".TrimEnd() -Level "COPIED" -LogFile $LogPath
        if ($Remove) {
            Remove-Item -LiteralPath $From -Force
            $stats.SourceSidecarsRemoved++
        }
    }
    else {
        Write-SorterLog -Message "WhatIf: Would copy '$From' -> '$To'." -Level "WHATIF" -LogFile $LogPath
    }
}

$LogPath = Initialize-MediaLog -LogPath $LogPath -DefaultPrefix "SyncMediaXmpSidecars" -ScriptRoot $PSScriptRoot
if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    throw "Target directory does not exist: '$Path'"
}
$resolvedPath = Resolve-ValidatedMediaDirectory -Path $Path

$resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
if ($null -eq $resolvedExifTool) {
    throw "ExifTool ('$ExifToolPath') is required for Sync-MediaXmpSidecars.ps1."
}

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_db.json"
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

Write-SorterLog -Message "Starting Sync-MediaXmpSidecars (Path='$resolvedPath', Mode=$Mode, EmbedDngFromSidecar=$EmbedDngFromSidecar, RemoveSourceSidecar=$RemoveSourceSidecar, ThrottleLimit=$ThrottleLimit, ExifToolRecycleAfter=$ExifToolRecycleAfter, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath

$sorterDb = if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath
} else {
    New-EmptySorterDatabase
}

# Scan RAW files
$rawFiles = @(Get-MediaFilesSafe -RootPath $resolvedPath -Recurse ([bool]$Recurse) -IncludeExtensions $script:AllRawExtensions -DuplicateFolderName $DuplicateFolderName -LogFile $LogPath)
$stats = [ordered]@{
    RawFilesScanned       = $rawFiles.Count
    CopiedToBaseNameXmp   = 0
    CopiedToFullNameXmp   = 0
    MergedBothXmp         = 0
    AlreadyInSync         = 0
    DngEmbedded           = 0
    SourceSidecarsRemoved = 0
    Errors                = 0
    LogPath               = (Resolve-Path -LiteralPath $LogPath).Path
}

$dirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

# Group RAW files by (DirectoryName, Stem) so files sharing the same <BaseName>.xmp
# (e.g. photo.orf and photo.dng) are always processed sequentially by the same worker.
$stemGroupMap = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[string]]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($rf in $rawFiles) {
    $stemKey = $rf.DirectoryName + "|" + [System.IO.Path]::GetFileNameWithoutExtension($rf.Name)
    $bucket = $null
    if (-not $stemGroupMap.TryGetValue($stemKey, [ref]$bucket)) {
        $bucket = [System.Collections.Generic.List[string]]::new()
        $stemGroupMap.Add($stemKey, $bucket)
    }
    $bucket.Add($rf.FullName)
}
$workGroups = [System.Collections.Generic.List[string[]]]::new($stemGroupMap.Count)
foreach ($bucket in $stemGroupMap.Values) {
    $workGroups.Add($bucket.ToArray())
}

$confirmRequested = $PSBoundParameters.ContainsKey('Confirm') -and [bool]$PSBoundParameters['Confirm']
$useParallel = ($ThrottleLimit -gt 1) -and ($workGroups.Count -gt 1) -and (-not $confirmRequested)

if ($useParallel) {
    $effectiveWorkers = [Math]::Min($ThrottleLimit, $workGroups.Count)
    Write-Host "Syncing $($rawFiles.Count) RAW file(s) across $($workGroups.Count) group(s) in parallel (ThrottleLimit=$effectiveWorkers)..." -ForegroundColor Cyan

    $workQueue       = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $logQueue        = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $dngUpdatesQueue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    foreach ($grp in $workGroups) {
        $workQueue.Enqueue($grp)
    }

    $sharedProgress = [hashtable]::Synchronized(@{
        FilesDone             = 0
        CopiedToBaseNameXmp   = 0
        CopiedToFullNameXmp   = 0
        MergedBothXmp         = 0
        AlreadyInSync         = 0
        DngEmbedded           = 0
        SourceSidecarsRemoved = 0
        Errors                = 0
    })

    $workerScript = {
        param(
            [string]$CommonModPath,
            [string]$ExifToolBin,
            [string]$SyncMode,
            [bool]$EmbedDng,
            [bool]$RemoveSrc,
            [bool]$SkipDb,
            [bool]$IsWhatIf,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$WorkQ,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$LogQ,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$DngQ,
            [hashtable]$ProgressSync,
            [int]$RecycleAfter
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = "Stop"
        . $CommonModPath

        $exifState = @{ Session = $null }
        $ensureExifSession = {
            $cur = $exifState.Session
            if ($null -eq $cur -or $null -eq $cur.Process -or $cur.Process.HasExited -or $cur.CommandSeq -ge $RecycleAfter) {
                if ($null -ne $cur) { Stop-ExifToolStayOpenSession -Session $cur }
                $exifState.Session = Start-ExifToolStayOpenSession -ExifToolBinary $ExifToolBin
            }
            return $exifState.Session
        }

        try {
            [object]$groupPaths = $null
            while ($WorkQ.TryDequeue([ref]$groupPaths)) {
                $dDone = 0; $dBase = 0; $dFull = 0; $dMerged = 0; $dInSync = 0; $dDng = 0; $dRemoved = 0; $dErr = 0

                foreach ($filePath in @($groupPaths)) {
                    $dDone++
                    try {
                        $extLower = [System.IO.Path]::GetExtension($filePath).ToLowerInvariant()
                        $dir      = [System.IO.Path]::GetDirectoryName($filePath)
                        $stem     = [System.IO.Path]::GetFileNameWithoutExtension($filePath)
                        $fullXmp  = Get-NormalizedPath -Path ($filePath + ".xmp")
                        $stemXmp  = Get-NormalizedPath -Path (Join-Path -Path $dir -ChildPath ($stem + ".xmp"))
                        $hasFull  = Test-Path -LiteralPath $fullXmp -PathType Leaf
                        $hasStem  = Test-Path -LiteralPath $stemXmp -PathType Leaf

                        if (-not $hasFull -and -not $hasStem) { continue }

                        # Special handling for .dng (ON1 Photo RAW / Adobe DNG expects embedded metadata inside .dng)
                        if ($extLower -eq ".dng") {
                            if (-not $EmbedDng) { continue }
                            $srcXmp = if ($hasStem) { $stemXmp } else { $fullXmp }
                            if (-not $IsWhatIf) {
                                $sess = & $ensureExifSession
                                $meta = Read-XmpTagLists -Session $sess -FilePath $srcXmp
                                if ($meta.Subjects.Count -gt 0 -or $meta.HierarchicalSubject.Count -gt 0) {
                                    $dngArgs = [System.Collections.Generic.List[string]]::new()
                                    $dngArgs.Add("-charset"); $dngArgs.Add("filename=UTF8")
                                    $dngArgs.Add("-charset"); $dngArgs.Add("iptc=UTF8")
                                    $dngArgs.Add("-codedcharacterset=utf8")
                                    $dngArgs.Add("-overwrite_original")
                                    $dngArgs.Add("-XMP-dc:Subject=")
                                    $dngArgs.Add("-IPTC:Keywords=")
                                    $dngArgs.Add("-EXIF:XPKeywords=")
                                    $dngArgs.Add("-XMP-lr:HierarchicalSubject=")
                                    foreach ($s in $meta.Subjects) {
                                        $dngArgs.Add("-XMP-dc:Subject=$s")
                                        $dngArgs.Add("-IPTC:Keywords=$s")
                                    }
                                    foreach ($h in $meta.HierarchicalSubject) {
                                        $dngArgs.Add("-XMP-lr:HierarchicalSubject=$h")
                                    }
                                    if ($meta.Subjects.Count -gt 0) {
                                        $dngArgs.Add("-EXIF:XPKeywords=$($meta.Subjects -join ';')")
                                    }
                                    $dngArgs.Add($filePath)
                                    [void](Invoke-ExifToolStayOpenCommand -Session $sess -Arguments $dngArgs.ToArray())

                                    if (-not $SkipDb) {
                                        $newSha = (Get-FileHash -LiteralPath $filePath -Algorithm SHA256).Hash
                                        $DngQ.Enqueue([PSCustomObject]@{
                                            FilePath      = $filePath
                                            Sha256        = $newSha
                                            DirectoryName = $dir
                                        })
                                    }

                                    $dDng++
                                    $LogQ.Enqueue([PSCustomObject]@{
                                        Level   = "TAGGED"
                                        Message = "Embedded sidecar tags from '$srcXmp' into DNG '$filePath'."
                                    })
                                }
                                if ($RemoveSrc) {
                                    Remove-Item -LiteralPath $srcXmp -Force
                                    $dRemoved++
                                }
                            }
                            else {
                                $LogQ.Enqueue([PSCustomObject]@{
                                    Level   = "WHATIF"
                                    Message = "WhatIf: Would embed sidecar tags from '$srcXmp' into DNG '$filePath'."
                                })
                            }
                            continue
                        }

                        # Native RAW sidecar conversion / synchronization
                        if ($SyncMode -eq "FullNameToBaseName") {
                            if ($hasFull) {
                                if (-not $IsWhatIf) {
                                    Copy-Item -LiteralPath $fullXmp -Destination $stemXmp -Force
                                    $dBase++
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "COPIED"; Message = "Copied '$fullXmp' -> '$stemXmp' (ON1/Lightroom format)" })
                                    if ($RemoveSrc) {
                                        Remove-Item -LiteralPath $fullXmp -Force
                                        $dRemoved++
                                    }
                                }
                                else {
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "WHATIF"; Message = "WhatIf: Would copy '$fullXmp' -> '$stemXmp'." })
                                }
                            }
                        }
                        elseif ($SyncMode -eq "BaseNameToFullName") {
                            if ($hasStem) {
                                if (-not $IsWhatIf) {
                                    Copy-Item -LiteralPath $stemXmp -Destination $fullXmp -Force
                                    $dFull++
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "COPIED"; Message = "Copied '$stemXmp' -> '$fullXmp' (digiKam/Immich format)" })
                                    if ($RemoveSrc) {
                                        Remove-Item -LiteralPath $stemXmp -Force
                                        $dRemoved++
                                    }
                                }
                                else {
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "WHATIF"; Message = "WhatIf: Would copy '$stemXmp' -> '$fullXmp'." })
                                }
                            }
                        }
                        else {
                            # Mode = SyncBoth
                            if ($hasFull -and -not $hasStem) {
                                if (-not $IsWhatIf) {
                                    Copy-Item -LiteralPath $fullXmp -Destination $stemXmp -Force
                                    $dBase++
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "COPIED"; Message = "Copied '$fullXmp' -> '$stemXmp'" })
                                }
                                else {
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "WHATIF"; Message = "WhatIf: Would copy '$fullXmp' -> '$stemXmp'." })
                                }
                            }
                            elseif ($hasStem -and -not $hasFull) {
                                if (-not $IsWhatIf) {
                                    Copy-Item -LiteralPath $stemXmp -Destination $fullXmp -Force
                                    $dFull++
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "COPIED"; Message = "Copied '$stemXmp' -> '$fullXmp'" })
                                }
                                else {
                                    $LogQ.Enqueue([PSCustomObject]@{ Level = "WHATIF"; Message = "WhatIf: Would copy '$stemXmp' -> '$fullXmp'." })
                                }
                            }
                            else {
                                # Both exist: merge Subject & HierarchicalSubject union and write to both if they differ
                                $sess  = & $ensureExifSession
                                $mFull = Read-XmpTagLists -Session $sess -FilePath $fullXmp
                                $mStem = Read-XmpTagLists -Session $sess -FilePath $stemXmp

                                $mergedSubj = [System.Collections.Generic.List[string]]::new()
                                $seenSubj   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                                foreach ($s in (@($mStem.Subjects) + @($mFull.Subjects))) {
                                    if ($seenSubj.Add($s)) { $mergedSubj.Add($s) }
                                }

                                $mergedHier = [System.Collections.Generic.List[string]]::new()
                                $seenHier   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                                foreach ($h in (@($mStem.HierarchicalSubject) + @($mFull.HierarchicalSubject))) {
                                    if ($seenHier.Add($h)) { $mergedHier.Add($h) }
                                }

                                $sameSubj = ($mFull.Subjects.Count -eq $mergedSubj.Count) -and ($mStem.Subjects.Count -eq $mergedSubj.Count)
                                $sameHier = ($mFull.HierarchicalSubject.Count -eq $mergedHier.Count) -and ($mStem.HierarchicalSubject.Count -eq $mergedHier.Count)

                                if ($sameSubj -and $sameHier) {
                                    $dInSync++
                                    continue
                                }

                                if (-not $IsWhatIf) {
                                    Write-MergedTagsToXmp -Session $sess -TargetXmpPath $stemXmp -Subjects $mergedSubj.ToArray() -HierarchicalSubject $mergedHier.ToArray()
                                    Write-MergedTagsToXmp -Session $sess -TargetXmpPath $fullXmp -Subjects $mergedSubj.ToArray() -HierarchicalSubject $mergedHier.ToArray()
                                    $dMerged++
                                    $LogQ.Enqueue([PSCustomObject]@{
                                        Level   = "TAGGED"
                                        Message = "Merged tags across '$stemXmp' <-> '$fullXmp' ($($mergedSubj.Count) tags)."
                                    })
                                }
                                else {
                                    $LogQ.Enqueue([PSCustomObject]@{
                                        Level   = "WHATIF"
                                        Message = "WhatIf: Would merge tags across '$stemXmp' <-> '$fullXmp' ($($mergedSubj.Count) tags)."
                                    })
                                }
                            }
                        }
                    }
                    catch {
                        $dErr++
                        $LogQ.Enqueue([PSCustomObject]@{
                            Level   = "ERROR"
                            Message = "Error syncing XMP for '$filePath': $($_.Exception.Message)"
                        })
                        $curSess = $exifState.Session
                        if ($null -ne $curSess -and ($null -eq $curSess.Process -or $curSess.Process.HasExited -or $_.Exception.Message -match 'ExifTool stay_open')) {
                            Stop-ExifToolStayOpenSession -Session $curSess
                            $exifState.Session = $null
                        }
                    }
                }

                [System.Threading.Monitor]::Enter($ProgressSync.SyncRoot)
                try {
                    $ProgressSync["FilesDone"]             = [int]$ProgressSync["FilesDone"] + $dDone
                    $ProgressSync["CopiedToBaseNameXmp"]   = [int]$ProgressSync["CopiedToBaseNameXmp"] + $dBase
                    $ProgressSync["CopiedToFullNameXmp"]   = [int]$ProgressSync["CopiedToFullNameXmp"] + $dFull
                    $ProgressSync["MergedBothXmp"]         = [int]$ProgressSync["MergedBothXmp"] + $dMerged
                    $ProgressSync["AlreadyInSync"]         = [int]$ProgressSync["AlreadyInSync"] + $dInSync
                    $ProgressSync["DngEmbedded"]           = [int]$ProgressSync["DngEmbedded"] + $dDng
                    $ProgressSync["SourceSidecarsRemoved"] = [int]$ProgressSync["SourceSidecarsRemoved"] + $dRemoved
                    $ProgressSync["Errors"]                = [int]$ProgressSync["Errors"] + $dErr
                }
                finally {
                    [System.Threading.Monitor]::Exit($ProgressSync.SyncRoot)
                }
            }
        }
        finally {
            Stop-ExifToolStayOpenSession -Session $exifState.Session
            $exifState.Session = $null
        }
    }

    $pool = [runspacefactory]::CreateRunspacePool(1, $effectiveWorkers)
    $pool.Open()
    $jobs = [System.Collections.Generic.List[object]]::new()

    try {
        for ($w = 0; $w -lt $effectiveWorkers; $w++) {
            $ps = [powershell]::Create()
            $ps.RunspacePool = $pool
            [void]$ps.AddScript($workerScript).
                AddArgument($commonModulePath).
                AddArgument($resolvedExifTool).
                AddArgument($Mode).
                AddArgument([bool]$EmbedDngFromSidecar).
                AddArgument([bool]$RemoveSourceSidecar).
                AddArgument([bool]$NoDatabase).
                AddArgument([bool]$WhatIfPreference).
                AddArgument($workQueue).
                AddArgument($logQueue).
                AddArgument($dngUpdatesQueue).
                AddArgument($sharedProgress).
                AddArgument($ExifToolRecycleAfter)
            $jobs.Add([PSCustomObject]@{ PowerShell = $ps; Handle = $ps.BeginInvoke(); Done = $false })
        }

        $totalFiles = $rawFiles.Count
        while ($true) {
            $runningCount = 0
            foreach ($j in $jobs) {
                if (-not $j.Done) {
                    if ($j.Handle.IsCompleted) {
                        $j.Done = $true
                        try {
                            [void]$j.PowerShell.EndInvoke($j.Handle)
                        }
                        catch {
                            $logQueue.Enqueue([PSCustomObject]@{
                                Level   = "ERROR"
                                Message = "XMP sync worker terminated with error: $($_.Exception.Message)"
                            })
                            [System.Threading.Monitor]::Enter($sharedProgress.SyncRoot)
                            try { $sharedProgress["Errors"] = [int]$sharedProgress["Errors"] + 1 }
                            finally { [System.Threading.Monitor]::Exit($sharedProgress.SyncRoot) }
                        }
                        finally {
                            $j.PowerShell.Dispose()
                        }
                    }
                    else {
                        $runningCount++
                    }
                }
            }

            [object]$logEntry = $null
            while ($logQueue.TryDequeue([ref]$logEntry)) {
                Write-SorterLog -Message $logEntry.Message -Level $logEntry.Level -LogFile $LogPath
            }

            if ($totalFiles -gt 0) {
                $done = [int]$sharedProgress["FilesDone"]
                $pct  = [Math]::Min(100, [int][Math]::Floor(($done * 100.0) / $totalFiles))
                Write-Progress -Id 43 -Activity "Syncing XMP sidecars (ThrottleLimit=$effectiveWorkers)" -Status "$done / $totalFiles RAW files (active workers: $runningCount)" -PercentComplete $pct
            }

            if ($runningCount -eq 0) { break }
            Start-Sleep -Milliseconds 150
        }
    }
    finally {
        foreach ($j in $jobs) {
            if (-not $j.Done) {
                try { $j.PowerShell.Stop() } catch {}
                try { $j.PowerShell.Dispose() } catch {}
            }
        }
        try { $pool.Close() } catch {}
        try { $pool.Dispose() } catch {}
        Write-Progress -Id 43 -Activity "Syncing XMP sidecars" -Completed
    }

    # Drain any remaining log entries
    [object]$logEntry = $null
    while ($logQueue.TryDequeue([ref]$logEntry)) {
        Write-SorterLog -Message $logEntry.Message -Level $logEntry.Level -LogFile $LogPath
    }

    # Copy aggregated counters into $stats
    $stats.CopiedToBaseNameXmp   = [int]$sharedProgress["CopiedToBaseNameXmp"]
    $stats.CopiedToFullNameXmp   = [int]$sharedProgress["CopiedToFullNameXmp"]
    $stats.MergedBothXmp         = [int]$sharedProgress["MergedBothXmp"]
    $stats.AlreadyInSync         = [int]$sharedProgress["AlreadyInSync"]
    $stats.DngEmbedded           = [int]$sharedProgress["DngEmbedded"]
    $stats.SourceSidecarsRemoved = [int]$sharedProgress["SourceSidecarsRemoved"]
    $stats.Errors                = [int]$sharedProgress["Errors"]

    # Apply DNG database updates safely on the main thread
    if (-not $NoDatabase) {
        [object]$dngUpdate = $null
        while ($dngUpdatesQueue.TryDequeue([ref]$dngUpdate)) {
            $refreshed = Get-Item -LiteralPath $dngUpdate.FilePath
            [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshed -ReferenceRoot $resolvedPath -Sha256 $dngUpdate.Sha256)
            [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshed.DirectoryName))
        }
    }
}
else {
    $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool

    try {
        foreach ($rf in $rawFiles) {
            try {
                if ($exifSession.CommandSeq -ge $ExifToolRecycleAfter) {
                    # Recycle the long-lived ExifTool process to release accumulated memory.
                    Stop-ExifToolStayOpenSession -Session $exifSession
                    $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
                }
                $extLower = $rf.Extension.ToLowerInvariant()
                $dir      = $rf.DirectoryName
                $stem     = [System.IO.Path]::GetFileNameWithoutExtension($rf.Name)
                $fullXmp  = Get-NormalizedPath -Path ($rf.FullName + ".xmp")
                $stemXmp  = Get-NormalizedPath -Path (Join-Path -Path $dir -ChildPath ($stem + ".xmp"))
                $hasFull  = Test-Path -LiteralPath $fullXmp -PathType Leaf
                $hasStem  = Test-Path -LiteralPath $stemXmp -PathType Leaf

                if (-not $hasFull -and -not $hasStem) { continue }

                # Special handling for .dng (ON1 Photo RAW / Adobe DNG expects embedded metadata inside .dng)
                if ($extLower -eq ".dng") {
                    if (-not $EmbedDngFromSidecar) { continue }
                    $srcXmp = if ($hasStem) { $stemXmp } else { $fullXmp }
                    if ($PSCmdlet.ShouldProcess("$srcXmp -> $($rf.FullName)", "Embed sidecar XMP tags into DNG")) {
                        $meta = Read-XmpTagLists -Session $exifSession -FilePath $srcXmp
                        if ($meta.Subjects.Count -gt 0 -or $meta.HierarchicalSubject.Count -gt 0) {
                            $dngArgs = [System.Collections.Generic.List[string]]::new()
                            $dngArgs.Add("-charset"); $dngArgs.Add("filename=UTF8")
                            $dngArgs.Add("-charset"); $dngArgs.Add("iptc=UTF8")
                            $dngArgs.Add("-codedcharacterset=utf8")
                            $dngArgs.Add("-overwrite_original")
                            $dngArgs.Add("-XMP-dc:Subject=")
                            $dngArgs.Add("-IPTC:Keywords=")
                            $dngArgs.Add("-EXIF:XPKeywords=")
                            $dngArgs.Add("-XMP-lr:HierarchicalSubject=")
                            foreach ($s in $meta.Subjects) {
                                $dngArgs.Add("-XMP-dc:Subject=$s")
                                $dngArgs.Add("-IPTC:Keywords=$s")
                            }
                            foreach ($h in $meta.HierarchicalSubject) {
                                $dngArgs.Add("-XMP-lr:HierarchicalSubject=$h")
                            }
                            if ($meta.Subjects.Count -gt 0) {
                                $dngArgs.Add("-EXIF:XPKeywords=$($meta.Subjects -join ';')")
                            }
                            $dngArgs.Add($rf.FullName)
                            [void](Invoke-ExifToolStayOpenCommand -Session $exifSession -Arguments $dngArgs.ToArray())

                            if (-not $NoDatabase) {
                                $refreshed = Get-Item -LiteralPath $rf.FullName
                                $newSha = (Get-FileHash -LiteralPath $refreshed.FullName -Algorithm SHA256).Hash
                                [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshed -ReferenceRoot $resolvedPath -Sha256 $newSha)
                                [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshed.DirectoryName))
                            }

                            $stats.DngEmbedded++
                            Write-SorterLog -Message "Embedded sidecar tags from '$srcXmp' into DNG '$($rf.FullName)'." -Level "TAGGED" -LogFile $LogPath
                        }
                        if ($RemoveSourceSidecar) {
                            Remove-Item -LiteralPath $srcXmp -Force
                            $stats.SourceSidecarsRemoved++
                        }
                    }
                    else {
                        Write-SorterLog -Message "WhatIf: Would embed sidecar tags from '$srcXmp' into DNG '$($rf.FullName)'." -Level "WHATIF" -LogFile $LogPath
                    }
                    continue
                }

                # Native RAW sidecar conversion / synchronization
                if ($Mode -eq "FullNameToBaseName") {
                    if ($hasFull) { Copy-SyncSidecar -From $fullXmp -To $stemXmp -StatKey "CopiedToBaseNameXmp" -Remove $RemoveSourceSidecar -Note "(ON1/Lightroom format)" }
                }
                elseif ($Mode -eq "BaseNameToFullName") {
                    if ($hasStem) { Copy-SyncSidecar -From $stemXmp -To $fullXmp -StatKey "CopiedToFullNameXmp" -Remove $RemoveSourceSidecar -Note "(digiKam/Immich format)" }
                }
                else {
                    # Mode = SyncBoth
                    if ($hasFull -and -not $hasStem) {
                        Copy-SyncSidecar -From $fullXmp -To $stemXmp -StatKey "CopiedToBaseNameXmp" -Remove $false
                    }
                    elseif ($hasStem -and -not $hasFull) {
                        Copy-SyncSidecar -From $stemXmp -To $fullXmp -StatKey "CopiedToFullNameXmp" -Remove $false
                    }
                    else {
                        # Both exist: merge Subject & HierarchicalSubject union and write to both if they differ
                        $mFull = Read-XmpTagLists -Session $exifSession -FilePath $fullXmp
                        $mStem = Read-XmpTagLists -Session $exifSession -FilePath $stemXmp

                        $mergedSubj = [System.Collections.Generic.List[string]]::new()
                        $seenSubj   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        foreach ($s in (@($mStem.Subjects) + @($mFull.Subjects))) {
                            if ($seenSubj.Add($s)) { $mergedSubj.Add($s) }
                        }

                        $mergedHier = [System.Collections.Generic.List[string]]::new()
                        $seenHier   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        foreach ($h in (@($mStem.HierarchicalSubject) + @($mFull.HierarchicalSubject))) {
                            if ($seenHier.Add($h)) { $mergedHier.Add($h) }
                        }

                        $sameSubj = ($mFull.Subjects.Count -eq $mergedSubj.Count) -and ($mStem.Subjects.Count -eq $mergedSubj.Count)
                        $sameHier = ($mFull.HierarchicalSubject.Count -eq $mergedHier.Count) -and ($mStem.HierarchicalSubject.Count -eq $mergedHier.Count)

                        if ($sameSubj -and $sameHier) {
                            $stats.AlreadyInSync++
                            continue
                        }

                        if ($PSCmdlet.ShouldProcess("$stemXmp <-> $fullXmp", "Merge tags across both XMP sidecars")) {
                            Write-MergedTagsToXmp -Session $exifSession -TargetXmpPath $stemXmp -Subjects $mergedSubj.ToArray() -HierarchicalSubject $mergedHier.ToArray()
                            Write-MergedTagsToXmp -Session $exifSession -TargetXmpPath $fullXmp -Subjects $mergedSubj.ToArray() -HierarchicalSubject $mergedHier.ToArray()
                            $stats.MergedBothXmp++
                            Write-SorterLog -Message "Merged tags across '$stemXmp' <-> '$fullXmp' ($($mergedSubj.Count) tags)." -Level "TAGGED" -LogFile $LogPath
                        }
                        else {
                            Write-SorterLog -Message "WhatIf: Would merge tags across '$stemXmp' <-> '$fullXmp' ($($mergedSubj.Count) tags)." -Level "WHATIF" -LogFile $LogPath
                        }
                    }
                }
            }
            catch {
                $stats.Errors++
                Write-SorterLog -Message "Error syncing XMP for '$($rf.FullName)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
            }
        }
    }
    finally {
        Stop-ExifToolStayOpenSession -Session $exifSession
    }
}

if (-not $WhatIfPreference -and -not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
    $emptySrc = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    Update-DirectoryHashesOnDisk -Database $sorterDb -SourceDirsToRefresh $emptySrc -DestDirsToRefresh $dirsToRefresh
    Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
}

Write-Host ""
Write-Host "=== Sync-MediaXmpSidecars Summary ===" -ForegroundColor Cyan
Write-Host "RAW files scanned      : $($stats.RawFilesScanned)"
Write-Host "Copied -> <Base>.xmp   : $($stats.CopiedToBaseNameXmp)" -ForegroundColor Green
Write-Host "Copied -> <Full>.xmp   : $($stats.CopiedToFullNameXmp)" -ForegroundColor Cyan
Write-Host "Merged both XMP files  : $($stats.MergedBothXmp)" -ForegroundColor Green
Write-Host "Already in sync        : $($stats.AlreadyInSync)" -ForegroundColor Gray
Write-Host "DNG embedded from XMP  : $($stats.DngEmbedded)" -ForegroundColor Cyan
Write-Host "Source sidecars removed: $($stats.SourceSidecarsRemoved)" -ForegroundColor Yellow
Write-Host "Errors                 : $($stats.Errors)" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Log file               : $($stats.LogPath)"
Write-Host "=====================================" -ForegroundColor Cyan

if ($PassThru) {
    return [PSCustomObject]$stats
}

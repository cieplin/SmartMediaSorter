#Requires -Version 7.0
<#
.SYNOPSIS
    Scans all directories recursively (multi-threaded) and builds/merges a single deduplicated central
    tags dictionary (.smartmediasorter_tags.json) from existing local dictionaries and/or photo EXIF/IPTC/XMP metadata.
.DESCRIPTION
    Collects tags, aliases, and immutable ProtectedPeopleTags from:
      1. An existing central dictionary at -TagsDictionaryPath (if present),
      2. All local .smartmediasorter_tags.json files found recursively under -Path,
      3. Existing EXIF/IPTC/XMP tags and .xmp sidecars on photo files under -Path (using a parallel
         persistent ExifTool -stay_open True -fast2 worker pool with live console/log progress).

    Deduplicates tags across case, whitespace, aliases, and diacritics (preferring the variant with
    diacritics, e.g. 'zachód słońca' over 'zachod slonca'), sums usage counts, keeps the newest
    LastUsedUtc timestamp, and strictly excludes ProtectedPeopleTags from AI vocabulary Tags.
.EXAMPLE
    .\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -WhatIf
.EXAMPLE
    .\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -TagsDictionaryPath "X:\Pictures\.smartmediasorter_tags.json" -ThrottleLimit 12 -RemoveLocalDictionaries
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)][ValidateNotNullOrEmpty()][string]$Path = "X:\Pictures",
    [Parameter()][string]$TagsDictionaryPath = "",
    [Parameter()][bool]$Recurse = $true,
    [Parameter()][ValidateNotNullOrEmpty()][string]$DuplicateFolderName = "_Duplicates",
    [Parameter()][ValidateNotNullOrEmpty()][string]$Language = "pl",
    [Parameter()][bool]$IncludeLocalDictionaries = $true,
    [Parameter()][bool]$IncludePhotoMetadata = $true,
    [Parameter()][ValidateRange(1, 64)][int]$ThrottleLimit = [Math]::Clamp([Environment]::ProcessorCount, 2, 16),
    [Parameter()][ValidateRange(10, 1000)][int]$BatchSize = 100,
    [Parameter()][bool]$FastExifRead = $true,
    [Parameter()][bool]$SkipRawWithSidecar = $true,
    [Parameter()][ValidateRange(1, 120)][int]$HeartbeatSeconds = 5,
    [Parameter()][switch]$MergeStemDuplicates,
    [Parameter()][switch]$RemoveLocalDictionaries,
    [Parameter()][ValidateNotNullOrEmpty()][string]$ExifToolPath = "exiftool",
    [Parameter()][string]$LogPath = "",
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$overallSw = [System.Diagnostics.Stopwatch]::StartNew()

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath "SmartMediaCommon.ps1"
$vocabModulePath  = Join-Path -Path $PSScriptRoot -ChildPath "lib/TagVocabulary.ps1"
foreach ($modPath in @($commonModulePath, $vocabModulePath)) {
    if (-not (Test-Path -LiteralPath $modPath -PathType Leaf)) { throw "Required shared module not found: '$modPath'" }
    . $modPath
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $LogPath = Join-Path -Path $scriptRoot -ChildPath "BuildCentralTags_$((Get-Date).ToString('yyyyMMdd_HHmmss')).log"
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

$tagsDictResolution = Resolve-DefaultTagsDictionaryPath -ConfiguredPath $TagsDictionaryPath -FallbackDirectory $resolvedPath
$targetCentralPath  = $tagsDictResolution.Path

$startMsg = "Starting Build-CentralTagsDictionary (Path='$resolvedPath', Target='$targetCentralPath' [$($tagsDictResolution.Source)], ThrottleLimit=$ThrottleLimit, BatchSize=$BatchSize, FastExifRead=$FastExifRead, SkipRawWithSidecar=$SkipRawWithSidecar, IncludeLocalDicts=$IncludeLocalDictionaries, IncludePhotoMetadata=$IncludePhotoMetadata, WhatIf=$WhatIfPreference)"
Write-SorterLog -Message $startMsg -Level "INFO" -LogFile $LogPath
Write-Host ""
Write-Host "Build-CentralTagsDictionary" -ForegroundColor Cyan
Write-Host "  Source path : $resolvedPath" -ForegroundColor Gray
Write-Host "  Target dict : $targetCentralPath [$($tagsDictResolution.Source)]" -ForegroundColor Gray
Write-Host "  Concurrency : ThrottleLimit=$ThrottleLimit, BatchSize=$BatchSize, FastExifRead=$FastExifRead, SkipRawWithSidecar=$SkipRawWithSidecar" -ForegroundColor Gray
Write-Host "  Log file    : $LogPath" -ForegroundColor Gray

$resolvedExifTool = $null
if ($IncludePhotoMetadata) {
    $resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
    if ($null -eq $resolvedExifTool) {
        if (-not $IncludeLocalDictionaries) {
            throw "ExifTool ('$ExifToolPath') is required when -IncludePhotoMetadata is enabled and -IncludeLocalDictionaries is disabled."
        }
        Write-SorterLog -Message "ExifTool ('$ExifToolPath') not found; skipping photo metadata scan and merging local .smartmediasorter_tags.json files only." -Level "WARN" -LogFile $LogPath
        Write-Host "  [WARN] ExifTool not found - merging local .smartmediasorter_tags.json files only." -ForegroundColor Yellow
    }
}

$nativeRawExts = @(".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")

# Helper scriptblock to scan a single directory (optionally recursively) for local dicts and photo/XMP files
$scanSubtreeScript = {
    param(
        [string]$rootDirPath,
        [bool]$doRecurse,
        [string]$dupFolderName,
        [bool]$collectLocalDicts,
        [bool]$collectMedia,
        [bool]$skipRawIfSidecar,
        [string[]]$allSupportedExts,
        [string[]]$nativeRawExtList,
        [string]$commonModPath
    )
    Set-StrictMode -Version Latest
    $ErrorActionPreference = "Stop"
    . $commonModPath

    $subSw      = [System.Diagnostics.Stopwatch]::StartNew()
    $dictList   = [System.Collections.Generic.List[string]]::new()
    $mediaList  = [System.Collections.Generic.List[string]]::new()
    $warnings   = [System.Collections.Generic.List[string]]::new()
    $dirCount   = 0
    $rawSkipped = 0

    $allExtSet    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $allSupportedExts) { [void]$allExtSet.Add($e) }
    $nativeRawSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $nativeRawExtList) { [void]$nativeRawSet.Add($e) }

    $stack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
    $stack.Push([System.IO.DirectoryInfo]::new($rootDirPath))

    while ($stack.Count -gt 0) {
        $curr = $stack.Pop()
        if ((Test-IsIgnoredDirectoryName -DirectoryName $curr.Name) -or $curr.Name.Equals($dupFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $dirCount++

        try {
            $files = $curr.GetFiles()
            $xmpNamesInDir = $null
            if ($collectMedia -and $skipRawIfSidecar) {
                $xmpNamesInDir = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                foreach ($f in $files) {
                    if ($f.Extension.Equals(".xmp", [System.StringComparison]::OrdinalIgnoreCase)) {
                        [void]$xmpNamesInDir.Add($f.Name)
                    }
                }
            }

            foreach ($f in $files) {
                if ($collectLocalDicts -and $f.Name.Equals(".smartmediasorter_tags.json", [System.StringComparison]::OrdinalIgnoreCase)) {
                    $dictList.Add((Get-NormalizedPath -Path $f.FullName))
                    continue
                }
                if ($collectMedia) {
                    if ([bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System)) -or $f.Name.StartsWith('.')) { continue }
                    $ext = $f.Extension
                    if ($ext.Equals(".xmp", [System.StringComparison]::OrdinalIgnoreCase)) {
                        $mediaList.Add((Get-NormalizedPath -Path $f.FullName))
                    }
                    elseif ($allExtSet.Contains($ext)) {
                        if ($skipRawIfSidecar -and $null -ne $xmpNamesInDir -and $nativeRawSet.Contains($ext)) {
                            $fullXmp = $f.Name + ".xmp"
                            $baseXmp = [System.IO.Path]::GetFileNameWithoutExtension($f.Name) + ".xmp"
                            if ($xmpNamesInDir.Contains($fullXmp) -or $xmpNamesInDir.Contains($baseXmp)) {
                                $rawSkipped++
                                continue
                            }
                        }
                        $mediaList.Add((Get-NormalizedPath -Path $f.FullName))
                    }
                }
            }
        }
        catch {
            $warnings.Add("Cannot list files in '$($curr.FullName)': $($_.Exception.Message)")
        }

        if ($doRecurse) {
            try {
                $subDirs = $curr.GetDirectories()
                for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
                    $sub = $subDirs[$idx]
                    if ((Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) -or $sub.Name.Equals($dupFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                    if (-not [bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $stack.Push($sub) }
                }
            }
            catch {
                $warnings.Add("Cannot list subdirectories in '$($curr.FullName)': $($_.Exception.Message)")
            }
        }
    }

    return [PSCustomObject]@{
        SubRoot      = $rootDirPath
        DirCount     = $dirCount
        DictFiles    = $dictList.ToArray()
        MediaFiles   = $mediaList.ToArray()
        RawSkipped   = $rawSkipped
        Warnings     = $warnings.ToArray()
        ElapsedMs    = [int]$subSw.ElapsedMilliseconds
    }
}

# ==============================================================================
# STAGE 1/4: Parallel directory tree scan
# ==============================================================================
Write-Host ""
Write-Host "[1/4] Scanning directory tree '$resolvedPath'..." -ForegroundColor Cyan
Write-SorterLog -Message "[1/4] Scanning directory tree '$resolvedPath' (Recurse=$Recurse, ThrottleLimit=$ThrottleLimit)..." -Level "INFO" -LogFile $LogPath

$localDictFiles   = [System.Collections.Generic.List[string]]::new()
$seenDictPaths    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$photoAndXmpPaths = [System.Collections.Generic.List[string]]::new()
$seenMediaPaths   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$totalDirsScanned = 0
$rawSkippedTotal  = 0
$scanMediaEnabled = ($null -ne $resolvedExifTool)

$ingestSubtreeResult = {
    param([object]$res)
    if ($null -eq $res) { return }
    $script:totalDirsScanned += [int]$res.DirCount
    $script:rawSkippedTotal  += [int]$res.RawSkipped
    foreach ($w in @($res.Warnings)) { Write-SorterLog -Message $w -Level "WARN" -LogFile $LogPath }
    foreach ($d in @($res.DictFiles)) { if ($seenDictPaths.Add($d)) { $localDictFiles.Add($d) } }
    foreach ($m in @($res.MediaFiles)) { if ($seenMediaPaths.Add($m)) { $photoAndXmpPaths.Add($m) } }
}

# Scan root level first
$rootRes = & $scanSubtreeScript $resolvedPath $false $DuplicateFolderName $IncludeLocalDictionaries $scanMediaEnabled $SkipRawWithSidecar $script:AllSupportedExts $nativeRawExts $commonModulePath
& $ingestSubtreeResult $rootRes

if ($Recurse) {
    $topSubDirs = [System.Collections.Generic.List[string]]::new()
    try {
        foreach ($sd in ([System.IO.DirectoryInfo]::new($resolvedPath)).GetDirectories()) {
            if ((Test-IsIgnoredDirectoryName -DirectoryName $sd.Name) -or $sd.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if (-not [bool]($sd.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $topSubDirs.Add($sd.FullName) }
        }
    }
    catch {
        Write-SorterLog -Message "Cannot list top-level subdirectories in '$resolvedPath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
    }

    $totalTop = $topSubDirs.Count
    if ($totalTop -gt 0) {
        if ($ThrottleLimit -gt 1 -and $totalTop -gt 1) {
            $effScanWorkers = [Math]::Min($ThrottleLimit, $totalTop)
            Write-Host "  Scanning $totalTop top-level subdirectories in parallel ($effScanWorkers threads)..." -ForegroundColor DarkCyan
            $scanPool = [runspacefactory]::CreateRunspacePool(1, $effScanWorkers)
            $scanPool.Open()
            $scanJobs = [System.Collections.Generic.List[object]]::new()
            $doneTop  = 0
            $lastScanHb = [datetime]::UtcNow

            try {
                foreach ($subPath in $topSubDirs) {
                    $ps = [powershell]::Create()
                    $ps.RunspacePool = $scanPool
                    [void]$ps.AddScript($scanSubtreeScript).
                        AddArgument($subPath).AddArgument($true).AddArgument($DuplicateFolderName).
                        AddArgument($IncludeLocalDictionaries).AddArgument($scanMediaEnabled).AddArgument($SkipRawWithSidecar).
                        AddArgument([string[]]$script:AllSupportedExts).AddArgument([string[]]$nativeRawExts).AddArgument($commonModulePath)
                    $scanJobs.Add([PSCustomObject]@{ PowerShell = $ps; Handle = $ps.BeginInvoke(); SubPath = $subPath; Done = $false })
                }

                while ($doneTop -lt $totalTop) {
                    $anyDone = $false
                    foreach ($j in $scanJobs) {
                        if (-not $j.Done -and $j.Handle.IsCompleted) {
                            $j.Done = $true; $anyDone = $true; $doneTop++; $lastScanHb = [datetime]::UtcNow
                            $subRes = $null
                            try {
                                $outCol = $j.PowerShell.EndInvoke($j.Handle)
                                if ($null -ne $outCol -and $outCol.Count -gt 0) { $subRes = $outCol[0] }
                            }
                            catch {
                                Write-SorterLog -Message "Error scanning subtree '$($j.SubPath)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
                            }
                            finally {
                                $j.PowerShell.Dispose()
                            }
                            if ($null -ne $subRes) {
                                & $ingestSubtreeResult $subRes
                                $pct = [int][Math]::Floor(($doneTop * 100.0) / $totalTop)
                                $leafName = [System.IO.Path]::GetFileName($subRes.SubRoot)
                                Write-Progress -Id 41 -Activity "[1/4] Scanning directories" -Status "$doneTop/$totalTop subtrees | $($photoAndXmpPaths.Count) files | $($localDictFiles.Count) dicts (last: $leafName)" -PercentComplete $pct
                                Write-Host ("  [{0}/{1}] '{2}': {3} dirs, {4} files, {5} local dict(s) ({6} ms)" -f $doneTop, $totalTop, $leafName, $subRes.DirCount, $subRes.MediaFiles.Count, $subRes.DictFiles.Count, $subRes.ElapsedMs) -ForegroundColor DarkGray
                                Write-SorterLog -Message "[1/4] Scanned subtree '$($subRes.SubRoot)' ($doneTop/$totalTop): dirs=$($subRes.DirCount), files=$($subRes.MediaFiles.Count), rawSkipped=$($subRes.RawSkipped), dicts=$($subRes.DictFiles.Count), elapsed=$($subRes.ElapsedMs)ms" -Level "INFO" -LogFile $LogPath
                            }
                        }
                    }

                    if (-not $anyDone) {
                        if (([datetime]::UtcNow - $lastScanHb).TotalSeconds -ge $HeartbeatSeconds) {
                            $lastScanHb = [datetime]::UtcNow
                            $activeNames = @($scanJobs | Where-Object { -not $_.Done } | Select-Object -First 4 | ForEach-Object { [System.IO.Path]::GetFileName($_.SubPath) }) -join ", "
                            Write-Host "  [1/4] Still scanning ($doneTop/$totalTop done, $($photoAndXmpPaths.Count) files so far) | active: $activeNames" -ForegroundColor DarkGray
                            Write-SorterLog -Message "[1/4] Directory scan heartbeat: $doneTop/$totalTop subtrees done, $($photoAndXmpPaths.Count) files queued; active: $activeNames" -Level "INFO" -LogFile $LogPath
                        }
                        Start-Sleep -Milliseconds 150
                    }
                }
            }
            finally {
                foreach ($j in $scanJobs) {
                    if (-not $j.Done) {
                        try { $j.PowerShell.Stop() } catch {}
                        try { $j.PowerShell.Dispose() } catch {}
                    }
                }
                try { $scanPool.Close() } catch {}
                try { $scanPool.Dispose() } catch {}
                Write-Progress -Id 41 -Activity "[1/4] Scanning directories" -Completed
            }
        }
        else {
            $doneTop = 0
            foreach ($subPath in $topSubDirs) {
                $subRes = & $scanSubtreeScript $subPath $true $DuplicateFolderName $IncludeLocalDictionaries $scanMediaEnabled $SkipRawWithSidecar $script:AllSupportedExts $nativeRawExts $commonModulePath
                & $ingestSubtreeResult $subRes
                $doneTop++
                $leafName = [System.IO.Path]::GetFileName($subPath)
                Write-Host ("  [{0}/{1}] '{2}': {3} dirs, {4} files, {5} local dict(s) ({6} ms)" -f $doneTop, $totalTop, $leafName, $subRes.DirCount, $subRes.MediaFiles.Count, $subRes.DictFiles.Count, $subRes.ElapsedMs) -ForegroundColor DarkGray
            }
        }
    }
}

$stage1Msg = "[1/4] Directory scan complete: $totalDirsScanned dirs, $($localDictFiles.Count) local dict(s), $($photoAndXmpPaths.Count) photo/XMP file(s) queued ($rawSkippedTotal RAW file(s) skipped via existing .xmp sidecar)."
Write-Host $stage1Msg -ForegroundColor Green
Write-SorterLog -Message $stage1Msg -Level "INFO" -LogFile $LogPath

# ==============================================================================
# STAGE 2/4: Load existing central & local .smartmediasorter_tags.json files
# ==============================================================================
Write-Host ""
Write-Host "[2/4] Loading tag dictionaries..." -ForegroundColor Cyan
$sourceDictList = [System.Collections.Generic.List[object]]::new()
$centralExisted = Test-Path -LiteralPath $targetCentralPath -PathType Leaf
if ($centralExisted) {
    $cDict = Import-TagDictionary -DictPath $targetCentralPath -Lang $Language -LogFile $LogPath
    $sourceDictList.Add([PSCustomObject]@{ Path = $targetCentralPath; Dict = $cDict; IsCentral = $true })
    Write-Host "  Loaded existing central dict: '$targetCentralPath' ($($cDict['Tags'].Count) tags, $($cDict['ProtectedPeopleTags'].Count) people)" -ForegroundColor DarkGray
}
foreach ($df in @($localDictFiles | Sort-Object)) {
    if ($df.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
    $lDict = Import-TagDictionary -DictPath $df -Lang $Language -LogFile $LogPath
    $sourceDictList.Add([PSCustomObject]@{ Path = $df; Dict = $lDict; IsCentral = $false })
    Write-Host "  Loaded local dict: '$df' ($($lDict['Tags'].Count) tags, $($lDict['ProtectedPeopleTags'].Count) people)" -ForegroundColor DarkGray
}
Write-SorterLog -Message "[2/4] Loaded $($sourceDictList.Count) tag dictionary file(s) (central existed: $centralExisted)." -Level "INFO" -LogFile $LogPath

# ==============================================================================
# STAGE 3/4: Multi-threaded ExifTool batch tag scan
# ==============================================================================
$photoTagMap = @{}
if ($null -ne $resolvedExifTool -and $photoAndXmpPaths.Count -gt 0) {
    Write-Host ""
    Write-Host "[3/4] Reading photo/XMP tags via ExifTool ($($photoAndXmpPaths.Count) files, ThrottleLimit=$ThrottleLimit, BatchSize=$BatchSize, FastRead=$FastExifRead)..." -ForegroundColor Cyan
    Write-SorterLog -Message "[3/4] Starting parallel ExifTool tag scan: $($photoAndXmpPaths.Count) files, ThrottleLimit=$ThrottleLimit, BatchSize=$BatchSize, FastRead=$FastExifRead." -Level "INFO" -LogFile $LogPath
    $photoTagMap = Get-BatchExistingPhotoTags -ExifToolBinary $resolvedExifTool -TargetPaths $photoAndXmpPaths.ToArray() `
        -ThrottleLimit $ThrottleLimit -BatchSize $BatchSize -FastRead $FastExifRead `
        -ShowProgress $true -ProgressActivity "[3/4] Reading photo/XMP tags via ExifTool" `
        -LogFile $LogPath -HeartbeatSeconds $HeartbeatSeconds
    Write-Host "[3/4] ExifTool scan finished: read metadata for $($photoTagMap.Count) file(s)." -ForegroundColor Green
    Write-SorterLog -Message "[3/4] ExifTool scan finished: $($photoTagMap.Count) file metadata record(s) collected." -Level "INFO" -LogFile $LogPath
}
else {
    Write-Host ""
    Write-Host "[3/4] Skipping ExifTool photo metadata scan (0 files or disabled)." -ForegroundColor DarkGray
}

# ==============================================================================
# STAGE 4/4: Deduplicate, merge & write central dictionary
# ==============================================================================
Write-Host ""
Write-Host "[4/4] Deduplicating and building central tags dictionary..." -ForegroundColor Cyan

# Pass A: ProtectedPeopleTags & Aliases first so forbidden people names never leak into Tags
$merged = New-EmptyTagDictionary -Lang $Language
foreach ($sd in $sourceDictList) {
    foreach ($pt in $sd.Dict["ProtectedPeopleTags"]) { Register-ProtectedPeopleTag -Dictionary $merged -TagValue $pt }
    foreach ($ak in $sd.Dict["Aliases"].Keys) {
        $cleanKey = Format-CleanTag -RawTag $ak
        $cleanVal = Format-CleanTag -RawTag ([string]$sd.Dict["Aliases"][$ak])
        if ($cleanKey -and $cleanVal -and -not $merged["Aliases"].ContainsKey($cleanKey)) {
            $merged["Aliases"][$cleanKey] = $cleanVal
        }
    }
}
foreach ($entry in $photoTagMap.Values) {
    foreach ($pn in $entry.DetectedPeopleNames) { Register-ProtectedPeopleTag -Dictionary $merged -TagValue $pn }
    foreach ($pf in $entry.ProtectedFlatTags)   { Register-ProtectedPeopleTag -Dictionary $merged -TagValue $pf }
    foreach ($ph in $entry.ProtectedHierarchicalTags) {
        foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $ph)) { Register-ProtectedPeopleTag -Dictionary $merged -TagValue $pn }
    }
}

# Pass B: Deduplicate & merge Tags (case, whitespace, alias, diacritic fold; prefer diacritic spelling)
$rawTagEntriesSeen = 0
$duplicatesMerged  = 0
$protectedFiltered = 0
$foldedToCanonical = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)

$getHasDiacritics = {
    param([string]$Text)
    return (-not $Text.Equals((Remove-Diacritics -Text $Text), [System.StringComparison]::Ordinal))
}

$pickNewerUtc = {
    param([string]$UtcA, [string]$UtcB)
    if ([string]::IsNullOrWhiteSpace($UtcA)) { return $UtcB }
    if ([string]::IsNullOrWhiteSpace($UtcB)) { return $UtcA }
    [datetime]$dtA = [datetime]::MinValue; [datetime]$dtB = [datetime]::MinValue
    $okA = [datetime]::TryParse($UtcA, [ref]$dtA); $okB = [datetime]::TryParse($UtcB, [ref]$dtB)
    if ($okA -and $okB) { return $(if ($dtB -gt $dtA) { $UtcB } else { $UtcA }) }
    return $UtcA
}

$mergeTagEntry = {
    param([string]$RawTag, [int]$AddCount, [string]$LastUsedUtc)
    $script:rawTagEntriesSeen++
    $clean = Format-CleanTag -RawTag $RawTag
    if ([string]::IsNullOrWhiteSpace($clean)) { return }

    if ($merged["Aliases"].ContainsKey($clean)) { $clean = Format-CleanTag -RawTag ([string]$merged["Aliases"][$clean]) }
    $fold = Get-TagFoldKey -CleanTag $clean
    if ($merged["Aliases"].ContainsKey($fold)) {
        $clean = Format-CleanTag -RawTag ([string]$merged["Aliases"][$fold])
        $fold  = Get-TagFoldKey -CleanTag $clean
    }
    if ([string]::IsNullOrWhiteSpace($clean) -or [string]::IsNullOrWhiteSpace($fold)) { return }

    if (Test-IsTagProtectedOrForbiddenForAi -TagValue $clean -Dictionary $merged) {
        $script:protectedFiltered++
        return
    }

    $safeCount = [Math]::Max(1, $AddCount)
    $safeUtc   = if ([string]::IsNullOrWhiteSpace($LastUsedUtc)) { [datetime]::UtcNow.ToString("o") } else { $LastUsedUtc }

    if ($foldedToCanonical.ContainsKey($fold)) {
        $existingKey = [string]$foldedToCanonical[$fold]
        $existingRec = $merged["Tags"][$existingKey]
        $newCount    = [int]$existingRec["Count"] + $safeCount
        $newUtc      = & $pickNewerUtc ([string]$existingRec["LastUsedUtc"]) $safeUtc
        $script:duplicatesMerged++

        # Prefer spelling with diacritics (e.g. 'zachód słońca' over 'zachod slonca')
        $existingHasDia = & $getHasDiacritics $existingKey
        $newHasDia      = & $getHasDiacritics $clean
        if (-not $existingHasDia -and $newHasDia) {
            $merged["Tags"].Remove($existingKey)
            $merged["Tags"][$clean] = @{ Count = $newCount; LastUsedUtc = $newUtc }
            $foldedToCanonical[$fold] = $clean
        }
        else {
            $existingRec["Count"]       = $newCount
            $existingRec["LastUsedUtc"] = $newUtc
        }
    }
    else {
        $merged["Tags"][$clean]   = @{ Count = $safeCount; LastUsedUtc = $safeUtc }
        $foldedToCanonical[$fold] = $clean
    }
}

foreach ($sd in $sourceDictList) {
    foreach ($tk in $sd.Dict["Tags"].Keys) {
        $rec = $sd.Dict["Tags"][$tk]
        & $mergeTagEntry $tk ([int]$rec["Count"]) ([string]$rec["LastUsedUtc"])
    }
}

$nowIso = [datetime]::UtcNow.ToString("o")
foreach ($entry in $photoTagMap.Values) {
    foreach ($nt in $entry.NormalTags) {
        & $mergeTagEntry $nt 1 $nowIso
    }
}

# Pass C (optional): collapse singular/plural stem variants into the highest-count canonical tag
if ($MergeStemDuplicates -and $merged["Tags"].Count -gt 1) {
    $ordered = @(
        $merged["Tags"].Keys | Sort-Object `
            -Property @{ Expression = { [int]$merged["Tags"][$_]["Count"] }; Descending = $true }, `
                      @{ Expression = { if (& $getHasDiacritics $_) { 0 } else { 1 } }; Descending = $false }, `
                      @{ Expression = { $_ }; Descending = $false }
    )
    $stemToCanonical = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($tag in $ordered) {
        $fold = Get-TagFoldKey -CleanTag $tag
        $stem = Get-TagStemCandidate -FoldedTag $fold
        if ([string]::IsNullOrWhiteSpace($stem) -or $stem.Length -lt 3) { continue }
        if ($stemToCanonical.ContainsKey($stem)) {
            $canon = [string]$stemToCanonical[$stem]
            if (-not $canon.Equals($tag, [System.StringComparison]::OrdinalIgnoreCase)) {
                $merged["Tags"][$canon]["Count"]       = [int]$merged["Tags"][$canon]["Count"] + [int]$merged["Tags"][$tag]["Count"]
                $merged["Tags"][$canon]["LastUsedUtc"] = & $pickNewerUtc ([string]$merged["Tags"][$canon]["LastUsedUtc"]) ([string]$merged["Tags"][$tag]["LastUsedUtc"])
                $merged["Tags"].Remove($tag)
                $duplicatesMerged++
            }
        }
        else {
            $stemToCanonical[$stem] = $tag
        }
    }
}

# Export central dictionary and optionally remove merged local sub-folder dictionaries
$written = $false
$removedLocalCount = 0
if ($PSCmdlet.ShouldProcess($targetCentralPath, "Write deduplicated central tags dictionary ($($merged['Tags'].Count) tags, $($merged['ProtectedPeopleTags'].Count) protected people)")) {
    Export-TagDictionary -Dictionary $merged -DictPath $targetCentralPath -LogFile $LogPath
    $written = $true
    Write-SorterLog -Message "[4/4] Wrote central tags dictionary '$targetCentralPath': UniqueTags=$($merged['Tags'].Count), DuplicatesMerged=$duplicatesMerged, ProtectedPeople=$($merged['ProtectedPeopleTags'].Count), Aliases=$($merged['Aliases'].Count)." -Level "INFO" -LogFile $LogPath
}
else {
    Write-SorterLog -Message "[4/4] WhatIf: Would write central tags dictionary '$targetCentralPath' (UniqueTags=$($merged['Tags'].Count), DuplicatesMerged=$duplicatesMerged, ProtectedPeople=$($merged['ProtectedPeopleTags'].Count))." -Level "WHATIF" -LogFile $LogPath
}

if ($RemoveLocalDictionaries) {
    foreach ($df in @($localDictFiles | Sort-Object)) {
        if ($df.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        if ($PSCmdlet.ShouldProcess($df, "Remove merged local tags dictionary")) {
            Remove-Item -LiteralPath $df -Force
            $removedLocalCount++
            Write-SorterLog -Message "[4/4] Removed merged local dictionary '$df'." -Level "INFO" -LogFile $LogPath
        }
        else {
            Write-SorterLog -Message "[4/4] WhatIf: Would remove merged local dictionary '$df'." -Level "WHATIF" -LogFile $LogPath
        }
    }
}

$overallSw.Stop()
$elapsedSec = [Math]::Round($overallSw.Elapsed.TotalSeconds, 2)

$stats = [PSCustomObject][ordered]@{
    ScanPath                   = $resolvedPath
    TagsDictionaryPath         = $targetCentralPath
    DictionarySource           = $tagsDictResolution.Source
    DirectoriesScanned         = $totalDirsScanned
    LocalDictionariesFound     = @($localDictFiles | Where-Object { -not $_.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase) }).Count
    PhotoAndXmpFilesScanned    = $photoAndXmpPaths.Count
    RawFilesSkippedViaSidecar  = $rawSkippedTotal
    RawTagEntriesProcessed     = $rawTagEntriesSeen
    UniqueTags                 = $merged["Tags"].Count
    DuplicatesMerged           = $duplicatesMerged
    ProtectedPeopleTags        = $merged["ProtectedPeopleTags"].Count
    ProtectedTagsFilteredOut   = $protectedFiltered
    AliasesCount               = $merged["Aliases"].Count
    Written                    = $written
    LocalDictionariesRemoved   = $removedLocalCount
    ElapsedSeconds             = $elapsedSec
    LogPath                    = (Resolve-Path -LiteralPath $LogPath).Path
}

Write-Host ""
Write-Host "=== Build-CentralTagsDictionary Summary ===" -ForegroundColor Cyan
Write-Host "Scanned path              : $($stats.ScanPath) ($($stats.DirectoriesScanned) dirs)"
Write-Host "Central dictionary        : $($stats.TagsDictionaryPath) [$($stats.DictionarySource)]" -ForegroundColor Green
Write-Host "Local dictionaries merged : $($stats.LocalDictionariesFound)"
Write-Host "Photo/XMP files scanned   : $($stats.PhotoAndXmpFilesScanned) (RAW skipped via .xmp: $($stats.RawFilesSkippedViaSidecar))"
Write-Host "Unique tags               : $($stats.UniqueTags) (merged duplicates: $($stats.DuplicatesMerged), raw entries: $($stats.RawTagEntriesProcessed))" -ForegroundColor Cyan
Write-Host "Protected people tags     : $($stats.ProtectedPeopleTags) (filtered from AI tags: $($stats.ProtectedTagsFilteredOut))" -ForegroundColor Gray
Write-Host "Aliases                   : $($stats.AliasesCount)" -ForegroundColor Gray
if ($RemoveLocalDictionaries) {
    Write-Host "Local dicts removed       : $($stats.LocalDictionariesRemoved)" -ForegroundColor Yellow
}
Write-Host "Elapsed time              : $($stats.ElapsedSeconds) s (ThrottleLimit=$ThrottleLimit)" -ForegroundColor Gray
Write-Host "Log file                  : $($stats.LogPath)"
Write-Host "===========================================" -ForegroundColor Cyan

if ($PassThru) { return $stats }

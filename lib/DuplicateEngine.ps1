#Requires -Version 7.0
<#
.SYNOPSIS
    Shared duplicate detection, quarantine movement, and duplicate-folder cleanup engine
    used by Find-MediaDuplicates.ps1 and Remove-DuplicateFolders.ps1.
#>
Set-StrictMode -Version Latest

# Returns $true if the directory is a junction, symbolic link, or other reparse point.
function Test-IsReparsePoint {
    param([Parameter(Mandatory = $true)][System.IO.DirectoryInfo]$Directory)
    return [bool]($Directory.Attributes -band [System.IO.FileAttributes]::ReparsePoint)
}

# Returns $true if CandidatePath equals ParentPath or is located below it (case-insensitive).
function Test-IsSameOrChildPath {
    param(
        [Parameter(Mandatory = $true)][string]$CandidatePath,
        [Parameter(Mandatory = $true)][string]$ParentPath
    )
    $sep = [System.IO.Path]::DirectorySeparatorChar
    $candidate = (Get-NormalizedPath -Path $CandidatePath).TrimEnd('\', '/')
    $parent = (Get-NormalizedPath -Path $ParentPath).TrimEnd('\', '/')
    if ($candidate.Equals($parent, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    $prefix = if ($parent.Length -eq 0) { [string]$sep } else { $parent + $sep }
    return $candidate.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)
}

# Returns System.IO.DriveType for the volume containing TargetPath (UNC paths report Network).
function Get-VolumeDriveType {
    param([Parameter(Mandatory = $true)][string]$TargetPath)
    $root = [System.IO.Path]::GetPathRoot($TargetPath)
    if ($root.StartsWith("\\")) { return [System.IO.DriveType]::Network }
    try { return ([System.IO.DriveInfo]::new($root)).DriveType }
    catch { return [System.IO.DriveType]::Unknown }
}

# Builds a non-colliding path inside SessionFolder mirroring SourceFolder relative to its volume root.
function Get-TrashTargetPath {
    param(
        [Parameter(Mandatory = $true)][string]$SourceFolder,
        [Parameter(Mandatory = $true)][string]$SessionFolder
    )
    $root = [System.IO.Path]::GetPathRoot($SourceFolder)
    $target = Join-Path -Path $SessionFolder -ChildPath ($SourceFolder.Substring($root.Length).TrimStart('\', '/'))
    $candidate = $target
    $index = 1
    while (Test-Path -LiteralPath $candidate) {
        $candidate = "{0}_{1:D3}" -f $target, $index
        $index++
    }
    return $candidate
}

# Scans a directory (1 level if -Recurse:$false, or subtree if -Recurse:$true) for FolderName and measures files/bytes.
function Find-DuplicateFoldersInSubtree {
    param(
        [Parameter(Mandatory = $true)][System.IO.DirectoryInfo]$RootDirectory,
        [Parameter(Mandatory = $true)][string]$FolderName,
        [Parameter()][string[]]$ExcludedPaths = @(),
        [Parameter()][bool]$Recurse = $true
    )

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $foundList = [System.Collections.Generic.List[object]]::new()
    $subDirList = [System.Collections.Generic.List[System.IO.DirectoryInfo]]::new()
    $infoList = [System.Collections.Generic.List[string]]::new()
    $warnList = [System.Collections.Generic.List[string]]::new()
    $skippedCount = 0
    $errCount = 0

    $stack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
    $stack.Push($RootDirectory)

    while ($stack.Count -gt 0) {
        $curr = $stack.Pop()
        try { $children = $curr.GetDirectories() }
        catch {
            $errCount++
            $warnList.Add("Cannot list directory '$($curr.FullName)': $($_.Exception.Message)")
            continue
        }

        foreach ($ch in $children) {
            $isExcl = $false
            foreach ($ex in $ExcludedPaths) {
                if (-not [string]::IsNullOrWhiteSpace($ex) -and (Test-IsSameOrChildPath -CandidatePath $ch.FullName -ParentPath $ex)) {
                    $isExcl = $true; break
                }
            }
            if ($isExcl) { $infoList.Add("Skipping excluded directory '$($ch.FullName)'"); continue }
            if (Test-IsIgnoredDirectoryName -DirectoryName $ch.Name) { $infoList.Add("Skipping ignored directory '$($ch.FullName)'"); continue }

            $isReparse = Test-IsReparsePoint -Directory $ch
            if ($ch.Name.Equals($FolderName, [System.StringComparison]::OrdinalIgnoreCase)) {
                if ($isReparse) {
                    $skippedCount++
                    $warnList.Add("Skipping '$($ch.FullName)': folder is a junction/symbolic link (target data is left untouched)")
                }
                else {
                    [long]$fCnt = 0; [long]$bCnt = 0
                    $mStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
                    $mStack.Push($ch)
                    while ($mStack.Count -gt 0) {
                        $mCurr = $mStack.Pop()
                        try {
                            foreach ($f in $mCurr.GetFiles()) { $fCnt++; $bCnt += $f.Length }
                            foreach ($s in $mCurr.GetDirectories()) {
                                if (-not (Test-IsReparsePoint -Directory $s)) { $mStack.Push($s) }
                            }
                        }
                        catch { continue }
                    }
                    $foundList.Add([PSCustomObject]@{ Directory = $ch; Files = $fCnt; Bytes = $bCnt })
                }
                continue
            }
            if (-not $isReparse) {
                if ($Recurse) { $stack.Push($ch) } else { $subDirList.Add($ch) }
            }
        }
    }

    $sw.Stop()
    return [PSCustomObject]@{
        SubRoot = $RootDirectory.FullName; Targets = $foundList.ToArray(); SubDirs = $subDirList.ToArray()
        InfoMessages = $infoList.ToArray(); Warnings = $warnList.ToArray()
        SkippedCount = $skippedCount; ErrorCount = $errCount; ElapsedMs = $sw.ElapsedMilliseconds
    }
}

# Lists candidate media files in a single directory and optionally pre-computes intra-directory Stage 1A/1B/1C & Stage 2 hashes.
function Invoke-DirectoryDuplicateScan {
    param(
        [Parameter(Mandatory = $true)][string]$DirectoryPath,
        [Parameter()][hashtable]$LocalDbSnapshot = @{},
        [Parameter()][string[]]$ExcludedSystemFileNames = @(),
        [Parameter()][string[]]$ExcludedSidecarExtensions = @(),
        [Parameter()][string[]]$NormalizedExtensions = @(),
        [Parameter()][string]$ResolvedLogPath = "",
        [Parameter()][string]$DatabasePath = "",
        [Parameter()][bool]$NameMatchOnly = $false,
        [Parameter()][bool]$PrecomputeHashes = $false,
        [Parameter()][System.Collections.IDictionary]$StatusSync = $null
    )

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $localExcludedSys = [System.Collections.Generic.HashSet[string]]::new([string[]]$ExcludedSystemFileNames, [System.StringComparer]::OrdinalIgnoreCase)
    $localExcludedSc = [System.Collections.Generic.HashSet[string]]::new([string[]]$ExcludedSidecarExtensions, [System.StringComparer]::OrdinalIgnoreCase)
    $dirFiles = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
    $compSha256 = @{}; $compPayload = @{}; $compPerceptual = @{}
    $errMsg = $null

    try {
        if ($null -ne $StatusSync) { $StatusSync["Stage"] = "Listing files" }
        foreach ($f in ([System.IO.DirectoryInfo]::new($DirectoryPath)).GetFiles()) {
            if ([bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System)) -or $f.Name.StartsWith('.')) { continue }
            $normFull = Get-NormalizedPath -Path $f.FullName
            $extLow = $f.Extension.ToLowerInvariant()
            if (([string]::IsNullOrWhiteSpace($ResolvedLogPath) -or ($normFull -ne $ResolvedLogPath)) -and
                ([string]::IsNullOrWhiteSpace($DatabasePath) -or ($normFull -ne $DatabasePath)) -and
                (-not $localExcludedSys.Contains($f.Name)) -and (-not $localExcludedSc.Contains($extLow)) -and
                ($NormalizedExtensions.Count -eq 0 -or ($NormalizedExtensions -contains $extLow))) {
                $dirFiles.Add($f)
            }
        }
        if ($null -ne $StatusSync) { $StatusSync["FileTotal"] = $dirFiles.Count }

        if ($PrecomputeHashes -and $dirFiles.Count -ge 2) {
            $getSnapProp = {
                param([System.IO.FileInfo]$fi, [string]$nf, [string]$prop)
                if ($LocalDbSnapshot.ContainsKey($nf)) {
                    $rec = $LocalDbSnapshot[$nf]
                    if ($rec.ContainsKey("Length") -and $rec["Length"] -eq $fi.Length -and
                        $rec.ContainsKey("LastWriteTimeUtcTicks") -and $rec["LastWriteTimeUtcTicks"] -eq $fi.LastWriteTimeUtc.Ticks -and
                        $rec.ContainsKey($prop) -and -not [string]::IsNullOrWhiteSpace($rec[$prop])) {
                        return [string]$rec[$prop]
                    }
                }
                return $null
            }

            $localNameGroups = @{}
            foreach ($f in $dirFiles) {
                $gKey = "{0}|{1}" -f $f.Extension.ToLowerInvariant(), (Get-NormalizedBaseName -BaseName ([System.IO.Path]::GetFileNameWithoutExtension($f.Name)))
                if (-not $localNameGroups.ContainsKey($gKey)) { $localNameGroups[$gKey] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
                $localNameGroups[$gKey].Add($f)
            }

            $locallyMatched = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $imgExtensions = @(".jpg", ".jpeg", ".webp", ".png", ".dng", ".tif", ".tiff", ".cr2", ".nef", ".arw", ".orf", ".pef")

            foreach ($gKey in $localNameGroups.Keys) {
                $cands = $localNameGroups[$gKey]
                if ($cands.Count -lt 2) { continue }
                $extGrp = ($gKey -split '\|', 2)[0]

                $bySize = @{}
                foreach ($c in $cands) {
                    $sk = [string]$c.Length
                    if (-not $bySize.ContainsKey($sk)) { $bySize[$sk] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
                    $bySize[$sk].Add($c)
                }
                foreach ($sameSz in $bySize.Values) {
                    if ($sameSz.Count -lt 2) { continue }
                    $shaSeen = @{}
                    foreach ($fi in $sameSz) {
                        $nf = Get-NormalizedPath -Path $fi.FullName
                        $val = & $getSnapProp $fi $nf "Sha256"
                        if ([string]::IsNullOrWhiteSpace($val)) {
                            if ($null -ne $StatusSync) { $StatusSync["Stage"] = "SHA256 (1A)"; $StatusSync["CurrentFile"] = $fi.Name }
                            $val = (Get-FileHash -LiteralPath $nf -Algorithm SHA256).Hash
                            $compSha256[$nf] = $val
                        }
                        if ($shaSeen.ContainsKey($val)) { [void]$locallyMatched.Add($nf) } else { $shaSeen[$val] = $nf }
                    }
                }

                if ($extGrp -in $imgExtensions) {
                    $rem1B = @($cands | Where-Object { -not $locallyMatched.Contains((Get-NormalizedPath -Path $_.FullName)) })
                    if ($rem1B.Count -ge 2) {
                        $payloadSeen = @{}
                        foreach ($fi in $rem1B) {
                            $nf = Get-NormalizedPath -Path $fi.FullName
                            $val = & $getSnapProp $fi $nf "PayloadSha256"
                            if ([string]::IsNullOrWhiteSpace($val)) {
                                if ($null -ne $StatusSync) { $StatusSync["Stage"] = "PayloadHash (1B)"; $StatusSync["CurrentFile"] = $fi.Name }
                                $val = Get-ImagePayloadSha256 -FilePath $nf
                                if (-not [string]::IsNullOrWhiteSpace($val)) { $compPayload[$nf] = $val }
                            }
                            if (-not [string]::IsNullOrWhiteSpace($val)) {
                                if ($payloadSeen.ContainsKey($val)) { [void]$locallyMatched.Add($nf) } else { $payloadSeen[$val] = $nf }
                            }
                        }
                    }
                    $rem1C = @($cands | Where-Object { -not $locallyMatched.Contains((Get-NormalizedPath -Path $_.FullName)) })
                    if ($rem1C.Count -ge 2) {
                        foreach ($fi in $rem1C) {
                            $nf = Get-NormalizedPath -Path $fi.FullName
                            if ([string]::IsNullOrWhiteSpace((& $getSnapProp $fi $nf "PerceptualHash"))) {
                                if ($null -ne $StatusSync) { $StatusSync["Stage"] = "PerceptualHash (1C)"; $StatusSync["CurrentFile"] = $fi.Name }
                                $val = Get-ImagePerceptualHash -FilePath $nf
                                if (-not [string]::IsNullOrWhiteSpace($val)) { $compPerceptual[$nf] = $val }
                            }
                        }
                    }
                }
            }

            if (-not $NameMatchOnly) {
                $extSzGroups = @{}
                foreach ($f in $dirFiles) {
                    $nf = Get-NormalizedPath -Path $f.FullName
                    if ($locallyMatched.Contains($nf)) { continue }
                    $esk = "{0}|{1}" -f $f.Extension.ToLowerInvariant(), $f.Length
                    if (-not $extSzGroups.ContainsKey($esk)) { $extSzGroups[$esk] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
                    $extSzGroups[$esk].Add($f)
                }
                foreach ($esList in $extSzGroups.Values) {
                    if ($esList.Count -lt 2) { continue }
                    foreach ($fi in $esList) {
                        $nf = Get-NormalizedPath -Path $fi.FullName
                        if (-not $compSha256.ContainsKey($nf) -and [string]::IsNullOrWhiteSpace((& $getSnapProp $fi $nf "Sha256"))) {
                            if ($null -ne $StatusSync) { $StatusSync["Stage"] = "SHA256 (Stage2)"; $StatusSync["CurrentFile"] = $fi.Name }
                            $compSha256[$nf] = (Get-FileHash -LiteralPath $nf -Algorithm SHA256).Hash
                        }
                    }
                }
            }
        }
    }
    catch { $errMsg = $_.Exception.Message }

    $sw.Stop()
    return [PSCustomObject]@{
        DirectoryPath = $DirectoryPath; Files = $dirFiles.ToArray()
        ComputedSha256 = $compSha256; ComputedPayloadSha256 = $compPayload; ComputedPerceptualHash = $compPerceptual
        ElapsedMs = $sw.ElapsedMilliseconds; ErrorMessage = $errMsg
    }
}

# Groups candidate FileInfo items by cached Sha256, PayloadSha256, or PerceptualHash with 250-hash DB checkpoints.
function Invoke-HashCandidateGrouping {
    param(
        [Parameter(Mandatory = $true)][System.IO.FileInfo[]]$Candidates,
        [Parameter(Mandatory = $true)][ValidateSet("Sha256", "PayloadSha256", "PerceptualHash")][string]$HashMode,
        [Parameter(Mandatory = $true)][hashtable]$SessionCache,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Stats,
        [Parameter()][string]$ReferencePath = "",
        [Parameter()][bool]$NoDatabase = $false,
        [Parameter()][string]$DatabasePath = "",
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $groups = @{}
    foreach ($fileItem in $Candidates) {
        try {
            $normFilePath = Get-NormalizedPath -Path $fileItem.FullName
            $cacheHitsBefore = $Stats.CacheHits
            $wasInSessionCache = $SessionCache.ContainsKey($normFilePath)

            $hashVal = switch ($HashMode) {
                "PayloadSha256"  { Get-CachedImagePayloadHash -FilePath $normFilePath -PayloadCache $SessionCache -Database $Database -Stats $Stats -FileItem $fileItem -ReferenceRoot $ReferencePath }
                "PerceptualHash" { Get-CachedImagePerceptualHash -FilePath $normFilePath -PerceptualCache $SessionCache -Database $Database -Stats $Stats -FileItem $fileItem -ReferenceRoot $ReferencePath }
                default          { Get-CachedFileHash -FilePath $normFilePath -Cache $SessionCache -Database $Database -Stats $Stats -FileItem $fileItem -ReferenceRoot $ReferencePath }
            }
            if ([string]::IsNullOrWhiteSpace($hashVal)) { continue }

            if (-not $wasInSessionCache -and ($Stats.CacheHits -eq $cacheHitsBefore)) {
                switch ($HashMode) {
                    "PayloadSha256"  { $Stats.PayloadHashesComputed++ }
                    "PerceptualHash" { $Stats.PerceptualHashesComputed++ }
                    default          { $Stats.HashesComputed++ }
                }
                $totalNew = $Stats.HashesComputed + $Stats.PayloadHashesComputed + $Stats.PerceptualHashesComputed
                if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and ($totalNew % 250 -eq 0)) {
                    Export-SorterDatabase -Database $Database -DbFilePath $DatabasePath -LogFile $LogFile
                }
            }

            if (-not $groups.ContainsKey($hashVal)) { $groups[$hashVal] = [System.Collections.Generic.List[System.IO.FileInfo]]::new() }
            $groups[$hashVal].Add($fileItem)
        }
        catch {
            $Stats.Errors++
            $label = switch ($HashMode) { "PayloadSha256" { "image payload hash" } "PerceptualHash" { "perceptual hash" } default { "hash" } }
            Write-SorterLog -Message "Failed to compute $label for '$($fileItem.FullName)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogFile
        }
    }
    return $groups
}

# Returns $true if BaseName ends with an explicit OS copy marker (" (1)", " - kopia", "_copy", etc.).
function Test-HasOsCopyMarker {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$BaseName)
    if ([string]::IsNullOrWhiteSpace($BaseName)) { return $false }
    return ($BaseName -match '(?i)(\s*-\s*(copy|kopia)(\s*\(\d+\)|\s+\d+)?|\s*[_\-\s]+(copy|kopia)(\s*\(\d+\)|\s*_\d+|\s+\d+)?|\s*\(\d+\)|\s*\[\d+\])$')
}

# Moves a confirmed duplicate file and any exclusive sidecars (.xmp/.on1/.dop/.pp3) into its local _Duplicates folder.
function Move-SingleDuplicateToLocalSubfolder {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][System.IO.FileInfo]$DuplicateFile,
        [Parameter(Mandatory = $true)][string]$OriginalFileFullPath,
        [Parameter(Mandatory = $true)][string]$OriginalFileName,
        [Parameter(Mandatory = $true)][string]$Sha256Hash,
        [Parameter(Mandatory = $true)][string]$DetectionStage,
        [Parameter(Mandatory = $true)][string]$DupFolderName,
        [Parameter()][string]$ReferencePath = "",
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$PlannedTargets,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$QuarantinedFiles,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$SourceDirsToRefresh,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$DestDirsToRefresh,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Stats,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $normDupPath = Get-NormalizedPath -Path $DuplicateFile.FullName
    [void]$QuarantinedFiles.Add($normDupPath)
    $normDupDir = Get-NormalizedPath -Path $DuplicateFile.DirectoryName
    $normTargetDupFolder = Get-NormalizedPath -Path (Join-Path -Path $normDupDir -ChildPath $DupFolderName)

    $dupBase = [System.IO.Path]::GetFileNameWithoutExtension($DuplicateFile.Name)
    $candidateTargetName = $DuplicateFile.Name
    $candidateTargetPath = Get-NormalizedPath -Path (Join-Path -Path $normTargetDupFolder -ChildPath $candidateTargetName)
    $collisionIdx = 1
    while ((Test-Path -LiteralPath $candidateTargetPath -PathType Leaf) -or $PlannedTargets.Contains($candidateTargetPath)) {
        $candidateTargetName = "{0}_{1:D3}{2}" -f $dupBase, $collisionIdx, $DuplicateFile.Extension
        $candidateTargetPath = Get-NormalizedPath -Path (Join-Path -Path $normTargetDupFolder -ChildPath $candidateTargetName)
        $collisionIdx++
    }
    [void]$PlannedTargets.Add($candidateTargetPath)
    $shortHash = $Sha256Hash.Substring(0, [Math]::Min(12, $Sha256Hash.Length))

    if ($PSCmdlet.ShouldProcess("$normDupPath -> $candidateTargetPath", "Move duplicate ($DetectionStage) of '$OriginalFileName'")) {
        if (-not (Test-Path -LiteralPath $normTargetDupFolder -PathType Container)) {
            New-Item -Path $normTargetDupFolder -ItemType Directory -Force | Out-Null
        }
        Move-Item -LiteralPath $normDupPath -Destination $candidateTargetPath -Force

        $normOrigFull = Get-NormalizedPath -Path $OriginalFileFullPath
        $origBasePath = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($normOrigFull), [System.IO.Path]::GetFileNameWithoutExtension($normOrigFull))
        $dupBasePath = [System.IO.Path]::Combine($normDupDir, $dupBase)
        $targetBasePath = [System.IO.Path]::Combine($normTargetDupFolder, [System.IO.Path]::GetFileNameWithoutExtension($candidateTargetName))

        foreach ($scExt in @(".xmp", ".on1", ".dop", ".pp3")) {
            foreach ($pair in @(
                @(($normDupPath + $scExt), ($normOrigFull + $scExt), ($candidateTargetPath + $scExt)),
                @(($dupBasePath + $scExt), ($origBasePath + $scExt), ($targetBasePath + $scExt))
            )) {
                if ([System.IO.File]::Exists($pair[0]) -and (-not $pair[0].Equals($pair[1], [System.StringComparison]::OrdinalIgnoreCase))) {
                    Move-Item -LiteralPath $pair[0] -Destination $pair[2] -Force
                    Write-SorterLog -Message "Moved associated sidecar '$($pair[0])' -> '$($pair[2])'" -Level "MOVED" -LogFile $LogFile
                }
            }
        }

        $Database["SourceFiles"].Remove($normDupPath)
        $Database["DestinationFiles"].Remove($normDupPath)
        $isDestDir = $Database["DestinationDirectories"].ContainsKey($normDupDir) -or
            (-not [string]::IsNullOrWhiteSpace($ReferencePath) -and (Test-IsSameOrChildPath -CandidatePath $normDupDir -ParentPath $ReferencePath))
        if ($isDestDir) { [void]$DestDirsToRefresh.Add($normDupDir) } else { [void]$SourceDirsToRefresh.Add($normDupDir) }

        $Stats.DuplicatesMoved++
        Write-SorterLog -Message "Moved duplicate [$DetectionStage] '$normDupPath' -> '$candidateTargetPath' (Matches original '$OriginalFileFullPath', Hash=$shortHash...)" -Level "MOVED" -LogFile $LogFile
    }
    else {
        Write-SorterLog -Message "WhatIf: Would move duplicate [$DetectionStage] '$normDupPath' -> '$candidateTargetPath' (Matches original '$OriginalFileFullPath', Hash=$shortHash...)" -Level "WHATIF" -LogFile $LogFile
    }
}

# Selects the primary original file using 8-tier priority and moves remaining duplicates to local _Duplicates folders.
function Move-ConfirmedDuplicateGroup {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][System.IO.FileInfo[]]$IdenticalFiles,
        [Parameter(Mandatory = $true)][string]$Sha256Hash,
        [Parameter(Mandatory = $true)][string]$DetectionStage,
        [Parameter()][string]$PreferredStem = "",
        [Parameter(Mandatory = $true)][string]$DupFolderName,
        [Parameter()][string]$ReferencePath = "",
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$PlannedTargets,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$QuarantinedFiles,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$KeptOriginals,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$SourceDirsToRefresh,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$DestDirsToRefresh,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Stats,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $activeFiles = @($IdenticalFiles | Where-Object { -not $QuarantinedFiles.Contains((Get-NormalizedPath -Path $_.FullName)) })
    if ($activeFiles.Count -lt 2) { return }

    $Stats.DuplicateSetsFound++
    $fullQualityThreshold = [long]([long](($activeFiles | Measure-Object -Property Length -Maximum).Maximum) * 0.85)

    $sortedIdentical = @(
        $activeFiles | Sort-Object -Property @(
            @{ Expression = { if ($_.Length -ge $fullQualityThreshold) { 0 } else { 1 } }; Ascending = $true },
            @{ Expression = { if (Test-HasSidecarFile -FileItem $_) { 0 } else { 1 } }; Ascending = $true },
            @{ Expression = { $_.Length }; Ascending = $false },
            @{ Expression = { if (Test-HasOsCopyMarker -BaseName ([System.IO.Path]::GetFileNameWithoutExtension($_.Name).Trim())) { 1 } else { 0 } }; Ascending = $true },
            @{ Expression = { if ($KeptOriginals.Contains((Get-NormalizedPath -Path $_.FullName))) { 0 } else { 1 } }; Ascending = $true },
            @{ Expression = {
                $stem = [System.IO.Path]::GetFileNameWithoutExtension($_.Name).Trim().ToLowerInvariant()
                if ($stem -match '^\d{4}-\d{2}-\d{2}_\d{6}_000$' -or (-not [string]::IsNullOrWhiteSpace($PreferredStem) -and $stem -eq $PreferredStem)) { 0 } else { 1 }
            }; Ascending = $true },
            @{ Expression = { $_.Name.Length }; Ascending = $true },
            @{ Expression = { $_.FullName }; Ascending = $true }
        )
    )

    $originalFile = $sortedIdentical[0]
    [void]$KeptOriginals.Add((Get-NormalizedPath -Path $originalFile.FullName))

    foreach ($dupFile in @($sortedIdentical | Select-Object -Skip 1)) {
        try {
            Move-SingleDuplicateToLocalSubfolder `
                -DuplicateFile $dupFile -OriginalFileFullPath $originalFile.FullName -OriginalFileName $originalFile.Name `
                -Sha256Hash $Sha256Hash -DetectionStage $DetectionStage -DupFolderName $DupFolderName -ReferencePath $ReferencePath `
                -PlannedTargets $PlannedTargets -QuarantinedFiles $QuarantinedFiles -Database $Database `
                -SourceDirsToRefresh $SourceDirsToRefresh -DestDirsToRefresh $DestDirsToRefresh `
                -Stats $Stats -LogFile $LogFile -WhatIf:$WhatIfPreference
        }
        catch {
            $Stats.Errors++
            Write-SorterLog -Message "Error moving duplicate '$($dupFile.FullName)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogFile
        }
    }
}

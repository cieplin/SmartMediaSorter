#Requires -Version 7.0
<#
.SYNOPSIS
    Scans all directories recursively and builds/merges a single deduplicated central tags dictionary
    (.smartmediasorter_tags.json) from existing local dictionaries and/or photo EXIF/IPTC/XMP metadata.
.DESCRIPTION
    Collects tags, aliases, and immutable ProtectedPeopleTags from:
      1. An existing central dictionary at -TagsDictionaryPath (if present),
      2. All local .smartmediasorter_tags.json files found recursively under -Path,
      3. Existing EXIF/IPTC/XMP tags and .xmp sidecars on photo files under -Path (when ExifTool is available).

    Deduplicates tags across case, whitespace, aliases, and diacritics (preferring the variant with
    diacritics, e.g. 'zachód słońca' over 'zachod slonca'), sums usage counts, keeps the newest
    LastUsedUtc timestamp, and strictly excludes ProtectedPeopleTags from AI vocabulary Tags.
.EXAMPLE
    .\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -WhatIf
.EXAMPLE
    .\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -TagsDictionaryPath "X:\Pictures\.smartmediasorter_tags.json" -RemoveLocalDictionaries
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
    [Parameter()][switch]$MergeStemDuplicates,
    [Parameter()][switch]$RemoveLocalDictionaries,
    [Parameter()][ValidateNotNullOrEmpty()][string]$ExifToolPath = "exiftool",
    [Parameter()][string]$LogPath = "",
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

foreach ($relModule in @("SmartMediaCommon.ps1", "lib/TagVocabulary.ps1")) {
    $modPath = Join-Path -Path $PSScriptRoot -ChildPath $relModule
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

Write-SorterLog -Message "Starting Build-CentralTagsDictionary (Path='$resolvedPath', Target='$targetCentralPath' [$($tagsDictResolution.Source)], IncludeLocalDicts=$IncludeLocalDictionaries, IncludePhotoMetadata=$IncludePhotoMetadata, MergeStemDuplicates=$($MergeStemDuplicates.IsPresent), RemoveLocalDictionaries=$($RemoveLocalDictionaries.IsPresent), WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath

$resolvedExifTool = $null
if ($IncludePhotoMetadata) {
    $resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
    if ($null -eq $resolvedExifTool) {
        if (-not $IncludeLocalDictionaries) {
            throw "ExifTool ('$ExifToolPath') is required when -IncludePhotoMetadata is enabled and -IncludeLocalDictionaries is disabled."
        }
        Write-SorterLog -Message "ExifTool ('$ExifToolPath') not found; skipping photo metadata scan and merging local .smartmediasorter_tags.json files only." -Level "WARN" -LogFile $LogPath
    }
}

# 1. Scan directory tree for local .smartmediasorter_tags.json files and photo/XMP files
$localDictFiles = [System.Collections.Generic.List[string]]::new()
$seenDictPaths  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$photoAndXmpPaths = [System.Collections.Generic.List[string]]::new()
$seenMediaPaths   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
$dirStack.Push([System.IO.DirectoryInfo]::new($resolvedPath))
while ($dirStack.Count -gt 0) {
    $currDir = $dirStack.Pop()
    if ((Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) -or $currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
    try {
        foreach ($f in $currDir.GetFiles()) {
            $normFull = Get-NormalizedPath -Path $f.FullName
            if ($IncludeLocalDictionaries -and $f.Name.Equals(".smartmediasorter_tags.json", [System.StringComparison]::OrdinalIgnoreCase)) {
                if ($seenDictPaths.Add($normFull)) { $localDictFiles.Add($normFull) }
                continue
            }
            if ($null -ne $resolvedExifTool) {
                if ([bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System)) -or $f.Name.StartsWith('.')) { continue }
                $extL = $f.Extension.ToLowerInvariant()
                if (($extL -in $script:AllSupportedExts) -or ($extL -eq ".xmp")) {
                    if ($seenMediaPaths.Add($normFull)) { $photoAndXmpPaths.Add($normFull) }
                }
            }
        }
    }
    catch {
        Write-SorterLog -Message "Cannot list files in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
    }

    if ($Recurse) {
        try {
            $subDirs = $currDir.GetDirectories()
            for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
                $sub = $subDirs[$idx]
                if ((Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) -or $sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                if (-not [bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $dirStack.Push($sub) }
            }
        }
        catch {
            Write-SorterLog -Message "Cannot list subdirectories in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
        }
    }
}

# 2. Collect all source dictionaries (existing central dictionary first, then discovered local dictionaries)
$sourceDictList = [System.Collections.Generic.List[object]]::new()
$centralExisted = Test-Path -LiteralPath $targetCentralPath -PathType Leaf
if ($centralExisted) {
    $sourceDictList.Add([PSCustomObject]@{ Path = $targetCentralPath; Dict = (Import-TagDictionary -DictPath $targetCentralPath -Lang $Language -LogFile $LogPath); IsCentral = $true })
}
foreach ($df in @($localDictFiles | Sort-Object)) {
    if ($df.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
    $sourceDictList.Add([PSCustomObject]@{ Path = $df; Dict = (Import-TagDictionary -DictPath $df -Lang $Language -LogFile $LogPath); IsCentral = $false })
}

# 3. Read photo/XMP metadata in batch if enabled
$photoTagMap = @{}
if ($null -ne $resolvedExifTool -and $photoAndXmpPaths.Count -gt 0) {
    $photoTagMap = Get-BatchExistingPhotoTags -ExifToolBinary $resolvedExifTool -TargetPaths $photoAndXmpPaths.ToArray()
}

# 4. Build merged central dictionary:
#    Pass A: ProtectedPeopleTags & Aliases first so forbidden people names never leak into Tags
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

#    Pass B: Deduplicate & merge Tags (case, whitespace, alias, diacritic fold; prefer diacritic spelling)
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

#    Pass C (optional): collapse singular/plural stem variants into the highest-count canonical tag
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

# 5. Export central dictionary and optionally remove merged local sub-folder dictionaries
$written = $false
$removedLocalCount = 0
if ($PSCmdlet.ShouldProcess($targetCentralPath, "Write deduplicated central tags dictionary ($($merged['Tags'].Count) tags, $($merged['ProtectedPeopleTags'].Count) protected people)")) {
    Export-TagDictionary -Dictionary $merged -DictPath $targetCentralPath -LogFile $LogPath
    $written = $true
    Write-SorterLog -Message "Wrote central tags dictionary '$targetCentralPath': UniqueTags=$($merged['Tags'].Count), DuplicatesMerged=$duplicatesMerged, ProtectedPeople=$($merged['ProtectedPeopleTags'].Count), Aliases=$($merged['Aliases'].Count)." -Level "INFO" -LogFile $LogPath
}
else {
    Write-SorterLog -Message "WhatIf: Would write central tags dictionary '$targetCentralPath' (UniqueTags=$($merged['Tags'].Count), DuplicatesMerged=$duplicatesMerged, ProtectedPeople=$($merged['ProtectedPeopleTags'].Count))." -Level "WHATIF" -LogFile $LogPath
}

if ($RemoveLocalDictionaries) {
    foreach ($df in @($localDictFiles | Sort-Object)) {
        if ($df.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        if ($PSCmdlet.ShouldProcess($df, "Remove merged local tags dictionary")) {
            Remove-Item -LiteralPath $df -Force
            $removedLocalCount++
            Write-SorterLog -Message "Removed merged local dictionary '$df'." -Level "INFO" -LogFile $LogPath
        }
        else {
            Write-SorterLog -Message "WhatIf: Would remove merged local dictionary '$df'." -Level "WHATIF" -LogFile $LogPath
        }
    }
}

$stats = [PSCustomObject][ordered]@{
    ScanPath                   = $resolvedPath
    TagsDictionaryPath         = $targetCentralPath
    DictionarySource           = $tagsDictResolution.Source
    LocalDictionariesFound     = @($localDictFiles | Where-Object { -not $_.Equals($targetCentralPath, [System.StringComparison]::OrdinalIgnoreCase) }).Count
    PhotoAndXmpFilesScanned    = $photoAndXmpPaths.Count
    RawTagEntriesProcessed     = $rawTagEntriesSeen
    UniqueTags                 = $merged["Tags"].Count
    DuplicatesMerged           = $duplicatesMerged
    ProtectedPeopleTags        = $merged["ProtectedPeopleTags"].Count
    ProtectedTagsFilteredOut   = $protectedFiltered
    AliasesCount               = $merged["Aliases"].Count
    Written                    = $written
    LocalDictionariesRemoved   = $removedLocalCount
    LogPath                    = (Resolve-Path -LiteralPath $LogPath).Path
}

Write-Host ""
Write-Host "=== Build-CentralTagsDictionary Summary ===" -ForegroundColor Cyan
Write-Host "Scanned path              : $($stats.ScanPath)"
Write-Host "Central dictionary        : $($stats.TagsDictionaryPath) [$($stats.DictionarySource)]" -ForegroundColor Green
Write-Host "Local dictionaries merged : $($stats.LocalDictionariesFound)"
Write-Host "Photo/XMP files scanned   : $($stats.PhotoAndXmpFilesScanned)"
Write-Host "Unique tags               : $($stats.UniqueTags) (merged duplicates: $($stats.DuplicatesMerged), raw entries: $($stats.RawTagEntriesProcessed))" -ForegroundColor Cyan
Write-Host "Protected people tags     : $($stats.ProtectedPeopleTags) (filtered from AI tags: $($stats.ProtectedTagsFilteredOut))" -ForegroundColor Gray
Write-Host "Aliases                   : $($stats.AliasesCount)" -ForegroundColor Gray
if ($RemoveLocalDictionaries) {
    Write-Host "Local dicts removed       : $($stats.LocalDictionariesRemoved)" -ForegroundColor Yellow
}
Write-Host "Log file                  : $($stats.LogPath)"
Write-Host "===========================================" -ForegroundColor Cyan

if ($PassThru) { return $stats }

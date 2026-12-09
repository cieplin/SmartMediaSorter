#Requires -Version 7.0
# Tag normalization, Polish/multilingual morphology, immutable People-tag protection,
# .smartmediasorter_tags.json persistence, ExifTool batch tag I/O, and JPG+RAW PhotoUnit pairing.

$script:RasterExtensions       = @(".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".heic", ".heif")
$script:LocalLlmSafeRasterExts = @(".jpg", ".jpeg", ".png")
$script:RawExtensions          = @(".dng", ".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")
$script:AllSupportedExts       = $script:RasterExtensions + $script:RawExtensions
$script:LocalLlmSafeExts       = $script:LocalLlmSafeRasterExts + $script:RawExtensions
$script:PeopleRootTagNames     = @("people", "osoby", "faces", "twarze", "person", "osoba")

function Remove-Diacritics {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $normalized = $Text.Replace([char]0x0142, 'l').Replace([char]0x0141, 'L').Normalize([System.Text.NormalizationForm]::FormD)
    $sb = [System.Text.StringBuilder]::new($normalized.Length)
    foreach ($ch in $normalized.ToCharArray()) {
        if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
}

function Format-CleanTag {
    param([AllowEmptyString()][string]$RawTag)
    if ([string]::IsNullOrWhiteSpace($RawTag)) { return "" }
    $t = ($RawTag.Trim() -replace '^[#\-\*\•\d\.\)\s]+', '' -replace '[\r\n\t]+', ' ' -replace '\s{2,}', ' ')
    $t = $t.Trim(' ', '"', "'", ',', ';', '.', ':', '/', '\').ToLowerInvariant()
    if ($t.Length -lt 2 -or $t.Length -gt 64) { return "" }
    return $t
}

function Get-TagFoldKey {
    param([string]$CleanTag)
    return ((Remove-Diacritics -Text $CleanTag).ToLowerInvariant() -replace '[\-_]+', ' ' -replace '\s{2,}', ' ').Trim()
}

function Get-TagStemCandidate {
    param([string]$FoldedTag)
    if ([string]::IsNullOrWhiteSpace($FoldedTag) -or $FoldedTag.Contains(' ')) { return $FoldedTag }
    $s = $FoldedTag
    if ($s.Length -ge 5) {
        if ($s.EndsWith("ies")) { return $s.Substring(0, $s.Length - 3) + "y" }
        if ($s.EndsWith("ami") -or $s.EndsWith("ach") -or $s.EndsWith("owi")) { return $s.Substring(0, $s.Length - 3) }
        if ($s.EndsWith("ow") -or $s.EndsWith("om") -or $s.EndsWith("es")) { return $s.Substring(0, $s.Length - 2) }
    }
    if ($s.Length -ge 4 -and ($s.EndsWith("y") -or $s.EndsWith("i") -or $s.EndsWith("e") -or $s.EndsWith("a") -or $s.EndsWith("s"))) {
        return $s.Substring(0, $s.Length - 1)
    }
    return $s
}

function Test-IsPeopleRootTag {
    param([AllowEmptyString()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return $false }
    return ((Get-TagFoldKey -CleanTag ($Tag.Trim().ToLowerInvariant())) -in $script:PeopleRootTagNames)
}

function Test-IsHierarchicalPeopleTag {
    param([AllowEmptyString()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return $false }
    return ($Tag.Trim() -match '^(?i)(people|osoby|faces|twarze|person|osoba)\s*[|/\\]\s*(.+)$')
}

function Get-PersonNamesFromHierarchicalTag {
    param([AllowEmptyString()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return @() }
    $parts = @($Tag.Trim() -split '[|/\\]+' | ForEach-Object { $_.Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($parts.Count -ge 2 -and (Test-IsPeopleRootTag -Tag $parts[0])) { return @($parts[1..($parts.Count - 1)]) }
    return @()
}

function New-EmptyTagDictionary {
    param([string]$Lang = "pl")
    $protected = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($root in $script:PeopleRootTagNames) { [void]$protected.Add($root) }
    return [ordered]@{
        Version = 1; Language = $Lang; UpdatedUtc = [datetime]::UtcNow.ToString("o")
        ProtectedPeopleTags = $protected
        Aliases = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        Tags    = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    }
}

function Register-ProtectedPeopleTag {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary, [AllowEmptyString()][string]$TagValue)
    if ([string]::IsNullOrWhiteSpace($TagValue)) { return }
    $clean = Format-CleanTag -RawTag $TagValue
    if ([string]::IsNullOrWhiteSpace($clean)) { return }
    [void]$Dictionary["ProtectedPeopleTags"].Add($clean)
    $fold = Get-TagFoldKey -CleanTag $clean
    if (-not [string]::IsNullOrWhiteSpace($fold)) { [void]$Dictionary["ProtectedPeopleTags"].Add($fold) }
    $keysToRemove = @($Dictionary["Tags"].Keys | Where-Object {
        $_.Equals($clean, [System.StringComparison]::OrdinalIgnoreCase) -or
        (Get-TagFoldKey -CleanTag $_).Equals($fold, [System.StringComparison]::OrdinalIgnoreCase)
    })
    foreach ($rk in $keysToRemove) { $Dictionary["Tags"].Remove($rk) }
}

function Test-IsTagProtectedOrForbiddenForAi {
    param([AllowEmptyString()][string]$TagValue, [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary)
    if ([string]::IsNullOrWhiteSpace($TagValue)) { return $false }
    if ((Test-IsPeopleRootTag -Tag $TagValue) -or (Test-IsHierarchicalPeopleTag -Tag $TagValue)) { return $true }
    $clean = Format-CleanTag -RawTag $TagValue
    if ([string]::IsNullOrWhiteSpace($clean)) { return $false }
    $fold = Get-TagFoldKey -CleanTag $clean
    return ($Dictionary["ProtectedPeopleTags"].Contains($clean) -or $Dictionary["ProtectedPeopleTags"].Contains($fold))
}

function Resolve-DefaultTagsDictionaryPath {
    param(
        [Parameter()][string]$ConfiguredPath = "",
        [Parameter(Mandatory = $true)][string]$FallbackDirectory,
        [Parameter()][string]$EnvVarName = "SMARTMEDIA_TAGS_DICTIONARY_PATH",
        [Parameter()][string]$DefaultWindowsRoot = "X:\Pictures",
        [Parameter()][string]$DefaultLinuxRoot = "/photos",
        [Parameter()][string]$DefaultFileName = ".smartmediasorter_tags.json"
    )

    $resolveCandidate = {
        param([string]$RawPath)
        $trimmed = $RawPath.Trim()
        if ($trimmed.EndsWith('\') -or $trimmed.EndsWith('/') -or (Test-Path -LiteralPath $trimmed -PathType Container)) {
            return (Get-NormalizedPath -Path (Join-Path -Path $trimmed -ChildPath $DefaultFileName))
        }
        return (Get-NormalizedPath -Path $trimmed)
    }

    if (-not [string]::IsNullOrWhiteSpace($ConfiguredPath)) {
        return [PSCustomObject]@{
            Path   = (& $resolveCandidate $ConfiguredPath)
            Source = "CliParam"
        }
    }

    $envVal = if (-not [string]::IsNullOrWhiteSpace($EnvVarName)) { [Environment]::GetEnvironmentVariable($EnvVarName) } else { "" }
    if (-not [string]::IsNullOrWhiteSpace($envVal)) {
        return [PSCustomObject]@{
            Path   = (& $resolveCandidate $envVal)
            Source = "EnvVar:$EnvVarName"
        }
    }

    $centralRoot = if ($IsWindows) { $DefaultWindowsRoot } else { $DefaultLinuxRoot }
    if (-not [string]::IsNullOrWhiteSpace($centralRoot) -and (Test-Path -LiteralPath $centralRoot -PathType Container)) {
        return [PSCustomObject]@{
            Path   = (Get-NormalizedPath -Path (Join-Path -Path $centralRoot -ChildPath $DefaultFileName))
            Source = "CentralDefault"
        }
    }

    return [PSCustomObject]@{
        Path   = (Get-NormalizedPath -Path (Join-Path -Path $FallbackDirectory -ChildPath $DefaultFileName))
        Source = "LocalFallback"
    }
}

function Import-TagDictionary {
    param([Parameter(Mandatory = $true)][string]$DictPath, [Parameter(Mandatory = $true)][string]$Lang, [Parameter(Mandatory = $true)][string]$LogFile)
    $dict = New-EmptyTagDictionary -Lang $Lang
    if (-not (Test-Path -LiteralPath $DictPath -PathType Leaf)) { return $dict }
    try {
        $raw = Get-Content -LiteralPath $DictPath -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return $dict }
        $parsed = ConvertFrom-Json -InputObject $raw
        if ($null -eq $parsed) { return $dict }

        if ($null -ne $parsed.PSObject.Properties["ProtectedPeopleTags"] -and $null -ne $parsed.ProtectedPeopleTags) {
            foreach ($pt in $parsed.ProtectedPeopleTags) { Register-ProtectedPeopleTag -Dictionary $dict -TagValue ([string]$pt) }
        }
        if ($null -ne $parsed.PSObject.Properties["Aliases"] -and $null -ne $parsed.Aliases) {
            foreach ($p in $parsed.Aliases.PSObject.Properties) {
                $k = Format-CleanTag -RawTag $p.Name; $v = Format-CleanTag -RawTag ([string]$p.Value)
                if ($k -and $v) { $dict["Aliases"][$k] = $v }
            }
        }
        if ($null -ne $parsed.PSObject.Properties["Tags"] -and $null -ne $parsed.Tags) {
            foreach ($p in $parsed.Tags.PSObject.Properties) {
                $k = Format-CleanTag -RawTag $p.Name
                if ($k -and -not (Test-IsTagProtectedOrForbiddenForAi -TagValue $k -Dictionary $dict)) {
                    $cnt = if ($null -ne $p.Value -and $null -ne $p.Value.PSObject.Properties["Count"]) { [int]$p.Value.Count }
                           elseif ($p.Value -is [int] -or $p.Value -is [long]) { [int]$p.Value } else { 1 }
                    $lastUtc = if ($null -ne $p.Value -and $null -ne $p.Value.PSObject.Properties["LastUsedUtc"]) { [string]$p.Value.LastUsedUtc } else { [datetime]::UtcNow.ToString("o") }
                    $dict["Tags"][$k] = @{ Count = [Math]::Max(1, $cnt); LastUsedUtc = $lastUtc }
                }
            }
        }
    }
    catch {
        Write-SorterLog -Message "Failed to load tag dictionary '$DictPath': $($_.Exception.Message). Starting fresh." -Level "WARN" -LogFile $LogFile
        return (New-EmptyTagDictionary -Lang $Lang)
    }
    return $dict
}

function Export-TagDictionary {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary, [Parameter(Mandatory = $true)][string]$DictPath, [Parameter(Mandatory = $true)][string]$LogFile)
    try {
        $Dictionary["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $DictPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        $serializable = [ordered]@{
            Version = $Dictionary["Version"]; Language = $Dictionary["Language"]; UpdatedUtc = $Dictionary["UpdatedUtc"]
            ProtectedPeopleTags = @($Dictionary["ProtectedPeopleTags"] | Sort-Object)
            Aliases = $Dictionary["Aliases"]; Tags = $Dictionary["Tags"]
        }
        [System.IO.File]::WriteAllText($DictPath, (ConvertTo-Json -InputObject $serializable -Depth 6), [System.Text.Encoding]::UTF8)
    }
    catch { Write-SorterLog -Message "Failed to save tag dictionary '$DictPath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile }
}

function Build-VocabularyIndexes {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary)
    $foldedIndex = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $stemIndex   = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $orderedTags = @(
        $Dictionary["Tags"].Keys | Sort-Object `
            -Property @{ Expression = { [int]$Dictionary["Tags"][$_]["Count"] }; Descending = $true }, `
                      @{ Expression = { $_ }; Descending = $false }
    )
    foreach ($tag in $orderedTags) {
        $fold = Get-TagFoldKey -CleanTag $tag
        if ($fold -and -not $foldedIndex.ContainsKey($fold)) { $foldedIndex[$fold] = $tag }
        $stem = Get-TagStemCandidate -FoldedTag $fold
        if ($stem -and $stem.Length -ge 3 -and -not $stemIndex.ContainsKey($stem)) { $stemIndex[$stem] = $tag }
    }
    return [PSCustomObject]@{ OrderedTags = $orderedTags; FoldedIndex = $foldedIndex; StemIndex = $stemIndex }
}

function Resolve-CanonicalTags {
    param(
        [Parameter()][AllowEmptyCollection()][string[]]$CandidateTags = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ExistingTags = @(),
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary,
        [Parameter(Mandatory = $true)][int]$MaxCount,
        [Parameter()][bool]$KeepExistingFirst = $true,
        [Parameter()][bool]$OnlyVocabulary = $false
    )
    $indexes    = Build-VocabularyIndexes -Dictionary $Dictionary
    $result     = [System.Collections.Generic.List[string]]::new()
    $seenFolded = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $addCanonical = {
        param([string]$raw, [bool]$allowNew)
        $clean = Format-CleanTag -RawTag $raw
        if ([string]::IsNullOrWhiteSpace($clean)) { return }
        if ($Dictionary["Aliases"].ContainsKey($clean)) { $clean = Format-CleanTag -RawTag ([string]$Dictionary["Aliases"][$clean]) }
        $fold = Get-TagFoldKey -CleanTag $clean
        if ($Dictionary["Aliases"].ContainsKey($fold)) {
            $clean = Format-CleanTag -RawTag ([string]$Dictionary["Aliases"][$fold])
            $fold  = Get-TagFoldKey -CleanTag $clean
        }

        $resolved = $null
        if ($Dictionary["Tags"].ContainsKey($clean))      { $resolved = $clean }
        elseif ($indexes.FoldedIndex.ContainsKey($fold))  { $resolved = [string]$indexes.FoldedIndex[$fold] }
        else {
            $stem = Get-TagStemCandidate -FoldedTag $fold
            if ($stem -and $stem.Length -ge 3 -and $indexes.StemIndex.ContainsKey($stem)) {
                $cand = [string]$indexes.StemIndex[$stem]
                if ([Math]::Abs((Get-TagFoldKey -CleanTag $cand).Length - $fold.Length) -le 3) { $resolved = $cand }
            }
        }
        if ($null -eq $resolved) {
            if (-not $allowNew) { return }
            $resolved = $clean
        }
        $resFold = Get-TagFoldKey -CleanTag $resolved
        if (-not $allowNew -and (Test-IsTagProtectedOrForbiddenForAi -TagValue $resolved -Dictionary $Dictionary)) { return }
        if (-not $seenFolded.Contains($resFold) -and $result.Count -lt $MaxCount) {
            [void]$seenFolded.Add($resFold); $result.Add($resolved)
        }
    }

    if ($KeepExistingFirst) {
        foreach ($ex in $ExistingTags) {
            if (-not (Test-IsTagProtectedOrForbiddenForAi -TagValue $ex -Dictionary $Dictionary)) { & $addCanonical $ex $true }
        }
    }
    foreach ($cand in $CandidateTags) {
        if ($result.Count -ge $MaxCount) { break }
        if (-not (Test-IsTagProtectedOrForbiddenForAi -TagValue $cand -Dictionary $Dictionary)) { & $addCanonical $cand (-not $OnlyVocabulary) }
    }
    return $result.ToArray()
}

function Update-TagDictionaryCounts {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary, [Parameter()][AllowEmptyCollection()][string[]]$Tags = @())
    $now = [datetime]::UtcNow.ToString("o")
    foreach ($t in $Tags) {
        if (Test-IsTagProtectedOrForbiddenForAi -TagValue $t -Dictionary $Dictionary) { continue }
        $clean = Format-CleanTag -RawTag $t
        if ([string]::IsNullOrWhiteSpace($clean)) { continue }
        if ($Dictionary["Tags"].ContainsKey($clean)) {
            $Dictionary["Tags"][$clean]["Count"] = [int]$Dictionary["Tags"][$clean]["Count"] + 1
            $Dictionary["Tags"][$clean]["LastUsedUtc"] = $now
        } else { $Dictionary["Tags"][$clean] = @{ Count = 1; LastUsedUtc = $now } }
    }
}

function Get-BatchExistingPhotoTags {
    param([Parameter(Mandatory = $true)][string]$ExifToolBinary, [Parameter(Mandatory = $true)][string[]]$TargetPaths)
    $tagMap = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $TargetPaths -or $TargetPaths.Count -eq 0) { return $tagMap }

    $extractList = {
        param([object]$val, [bool]$splitSemicolons)
        $out = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $val) { return $out }
        if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) {
            foreach ($v in $val) { $s = ([string]$v).Trim(); if (-not [string]::IsNullOrWhiteSpace($s)) { $out.Add($s) } }
        } else {
            $rawStr = ([string]$val).Trim()
            if (-not [string]::IsNullOrWhiteSpace($rawStr)) {
                $pieces = if ($splitSemicolons) { $rawStr -split '[;,]+' } else { @($rawStr) }
                foreach ($part in $pieces) { $s = $part.Trim(); if (-not [string]::IsNullOrWhiteSpace($s)) { $out.Add($s) } }
            }
        }
        return $out
    }

    for ($offset = 0; $offset -lt $TargetPaths.Count; $offset += 400) {
        $end     = [Math]::Min($TargetPaths.Count - 1, $offset + 399)
        $argFile = [System.IO.Path]::GetTempFileName()
        try {
            $argLines = @(
                "-q", "-q", "-j", "-charset", "filename=UTF8", "-charset", "iptc=UTF8",
                "-XMP-dc:Subject", "-IPTC:Keywords", "-EXIF:XPKeywords",
                "-XMP-lr:HierarchicalSubject", "-XMP-digiKam:TagsList",
                "-XMP-mwg-rs:RegionName", "-XMP-iptcExt:PersonInImage"
            ) + @($TargetPaths[$offset..$end])
            [System.IO.File]::WriteAllLines($argFile, [string[]]$argLines, [System.Text.UTF8Encoding]::new($false))

            $prevEnc = [Console]::OutputEncoding; $prevEap = $ErrorActionPreference; $rawOut = $null
            try {
                $ErrorActionPreference = "Continue"; [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
                $rawOut = & $ExifToolBinary -@ $argFile 2>$null
            } finally { [Console]::OutputEncoding = $prevEnc; $ErrorActionPreference = $prevEap }

            if ($null -eq $rawOut) { continue }
            $jsonText = ($rawOut -join [Environment]::NewLine).Trim()
            if ([string]::IsNullOrWhiteSpace($jsonText) -or -not $jsonText.StartsWith("[")) { continue }

            foreach ($item in (ConvertFrom-Json -InputObject $jsonText)) {
                if ($null -eq $item -or $null -eq $item.PSObject.Properties["SourceFile"]) { continue }
                $norm          = Get-NormalizedPath -Path ([string]$item.SourceFile)
                $detectedPpl   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                $protHierList  = [System.Collections.Generic.List[string]]::new()
                $seenHier      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                $protFlatList  = [System.Collections.Generic.List[string]]::new()
                $seenProtFlat  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                $normalList    = [System.Collections.Generic.List[string]]::new()
                $seenNormal    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                $recordPerson  = { param([string]$n) [void]$detectedPpl.Add($n); [void]$detectedPpl.Add((Get-TagFoldKey -CleanTag $n.ToLowerInvariant())) }

                foreach ($personProp in @("RegionName", "PersonInImage")) {
                    if ($null -ne $item.PSObject.Properties[$personProp]) {
                        foreach ($pv in (& $extractList $item.$personProp $false)) { & $recordPerson $pv }
                    }
                }
                foreach ($hierProp in @("HierarchicalSubject", "TagsList")) {
                    if ($null -ne $item.PSObject.Properties[$hierProp]) {
                        foreach ($hv in (& $extractList $item.$hierProp $false)) {
                            if ((Test-IsHierarchicalPeopleTag -Tag $hv) -or (Test-IsPeopleRootTag -Tag $hv)) {
                                if ($seenHier.Add($hv)) { $protHierList.Add($hv) }
                                foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $hv)) { & $recordPerson $pn }
                            }
                        }
                    }
                }
                foreach ($propName in @("Subject", "Keywords", "XPKeywords")) {
                    if ($null -eq $item.PSObject.Properties[$propName]) { continue }
                    foreach ($rawPiece in (& $extractList $item.$propName ($propName -eq "XPKeywords"))) {
                        if (Test-IsHierarchicalPeopleTag -Tag $rawPiece) {
                            if ($seenHier.Add($rawPiece)) { $protHierList.Add($rawPiece) }
                            foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $rawPiece)) { & $recordPerson $pn }
                            continue
                        }
                        $fold = Get-TagFoldKey -CleanTag $rawPiece.ToLowerInvariant()
                        if ((Test-IsPeopleRootTag -Tag $rawPiece) -or $detectedPpl.Contains($rawPiece) -or $detectedPpl.Contains($fold)) {
                            if ($seenProtFlat.Add($rawPiece)) { $protFlatList.Add($rawPiece) }
                            continue
                        }
                        $clean = Format-CleanTag -RawTag $rawPiece
                        if ($clean -and $seenNormal.Add($clean)) { $normalList.Add($clean) }
                    }
                }
                $tagMap[$norm] = [PSCustomObject]@{
                    NormalTags = @($normalList.ToArray()); ProtectedFlatTags = @($protFlatList.ToArray())
                    ProtectedHierarchicalTags = @($protHierList.ToArray()); DetectedPeopleNames = @($detectedPpl | Sort-Object)
                }
            }
        }
        finally {
            if (Test-Path -LiteralPath $argFile -PathType Leaf) { Remove-Item -LiteralPath $argFile -Force -WhatIf:$false -ErrorAction SilentlyContinue }
        }
    }
    return $tagMap
}

function Write-TagsToPhotoFile {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$ExifSession,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string[]]$Tags,
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$ProtectedFlatTags = @(),
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$ProtectedHierarchicalTags = @(),
        [Parameter(Mandatory = $true)][bool]$IsRawFile,
        [Parameter(Mandatory = $true)][string]$RawWriteMode,
        [Parameter()][string]$RawSidecarNaming = "Auto",
        [Parameter(Mandatory = $true)][bool]$PreserveModifyDate
    )
    $mergeUnique = {
        param([string[]]$first, [string[]]$second)
        $list = [System.Collections.Generic.List[string]]::new()
        $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($v in (@($first) + @($second))) { if (-not [string]::IsNullOrWhiteSpace($v) -and $seen.Add($v)) { $list.Add($v) } }
        return $list
    }
    $allFlatTags = & $mergeUnique $ProtectedFlatTags $Tags
    $allHierTags = & $mergeUnique $ProtectedHierarchicalTags $Tags
    $baseArgs    = @("-charset", "filename=UTF8", "-charset", "iptc=UTF8", "-codedcharacterset=utf8", "-overwrite_original")
    if ($PreserveModifyDate) { $baseArgs += "-P" }

    $extLower = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    if ($IsRawFile -and $RawWriteMode -eq "SidecarXmp" -and $extLower -ne ".dng") {
        $xmpPaths = @(Resolve-RawSidecarXmpPaths -RawFilePath $FilePath -NamingMode $RawSidecarNaming)
        foreach ($xmpPath in $xmpPaths) {
            $args = [System.Collections.Generic.List[string]]::new([string[]]($baseArgs + @("-XMP-dc:Subject=", "-XMP-lr:HierarchicalSubject=")))
            foreach ($t in $allFlatTags)  { $args.Add("-XMP-dc:Subject=$t") }
            foreach ($ht in $allHierTags) { $args.Add("-XMP-lr:HierarchicalSubject=$ht") }
            $args.Add($xmpPath)
            [void](Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray())
        }
        return [PSCustomObject]@{ ModifiedPath = $xmpPaths[0]; IsSidecar = $true }
    }

    $args = [System.Collections.Generic.List[string]]::new([string[]]($baseArgs + @("-XMP-dc:Subject=", "-IPTC:Keywords=", "-EXIF:XPKeywords=", "-XMP-lr:HierarchicalSubject=")))
    foreach ($t in $allFlatTags)  { $args.Add("-XMP-dc:Subject=$t"); $args.Add("-IPTC:Keywords=$t") }
    foreach ($ht in $allHierTags) { $args.Add("-XMP-lr:HierarchicalSubject=$ht") }
    $args.Add("-EXIF:XPKeywords=$($allFlatTags -join ';')"); $args.Add($FilePath)
    [void](Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray())
    return [PSCustomObject]@{ ModifiedPath = (Get-NormalizedPath -Path $FilePath); IsSidecar = $false }
}

function Group-MediaPhotoUnits {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][System.IO.FileInfo[]]$Files, [Parameter()][System.Collections.IDictionary]$Database = $null)
    $unitsByKey = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($f in $Files) {
        $normDir = Get-NormalizedPath -Path $f.DirectoryName
        $stem    = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        $key     = "$normDir|$stem"
        if (-not $unitsByKey.ContainsKey($key)) {
            $unitsByKey[$key] = [PSCustomObject]@{
                UnitKey = $key; Directory = $normDir; BaseName = $stem
                RasterFiles = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
                RawFiles    = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
            }
        }
        if ($f.Extension.ToLowerInvariant() -in $script:RawExtensions) { $unitsByKey[$key].RawFiles.Add($f) }
        else { $unitsByKey[$key].RasterFiles.Add($f) }
    }

    $unpairedRawUnits    = @($unitsByKey.Values | Where-Object { $_.RawFiles.Count -gt 0 -and $_.RasterFiles.Count -eq 0 })
    $unpairedRasterUnits = @($unitsByKey.Values | Where-Object { $_.RasterFiles.Count -gt 0 -and $_.RawFiles.Count -eq 0 })
    if ($unpairedRawUnits.Count -gt 0 -and $unpairedRasterUnits.Count -gt 0) {
        $pHashCache = @{}; $rasterByDirTs = @{}
        foreach ($ru in $unpairedRasterUnits) {
            if ($ru.BaseName -match '^(\d{4}-\d{2}-\d{2}_\d{6})_') {
                $tsKey = "$($ru.Directory)|$($Matches[1])"
                if (-not $rasterByDirTs.ContainsKey($tsKey)) { $rasterByDirTs[$tsKey] = [System.Collections.Generic.List[object]]::new() }
                $rasterByDirTs[$tsKey].Add($ru)
            }
        }
        $mergedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($rawU in $unpairedRawUnits) {
            if ($rawU.BaseName -notmatch '^(\d{4}-\d{2}-\d{2}_\d{6})_') { continue }
            $tsKey = "$($rawU.Directory)|$($Matches[1])"
            if (-not $rasterByDirTs.ContainsKey($tsKey)) { continue }
            $rawFile  = $rawU.RawFiles[0]
            $rawPHash = Get-CachedImagePerceptualHash -FilePath $rawFile.FullName -PerceptualCache $pHashCache -Database $Database -FileItem $rawFile
            if ([string]::IsNullOrWhiteSpace($rawPHash)) { continue }
            foreach ($candRasterUnit in $rasterByDirTs[$tsKey]) {
                if ($candRasterUnit.RawFiles.Count -gt 0) { continue }
                $jpgFile  = $candRasterUnit.RasterFiles[0]
                $jpgPHash = Get-CachedImagePerceptualHash -FilePath $jpgFile.FullName -PerceptualCache $pHashCache -Database $Database -FileItem $jpgFile
                if (-not [string]::IsNullOrWhiteSpace($jpgPHash) -and (Get-PerceptualHashDistance -HashA $rawPHash -HashB $jpgPHash) -le 4) {
                    foreach ($rf in $rawU.RawFiles) { $candRasterUnit.RawFiles.Add($rf) }
                    [void]$mergedKeys.Add($rawU.UnitKey); break
                }
            }
        }
        foreach ($mk in $mergedKeys) { [void]$unitsByKey.Remove($mk) }
    }
    return @($unitsByKey.Values | Sort-Object -Property Directory, BaseName)
}

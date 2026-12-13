#Requires -Version 7.0
# Tag normalization, Polish/multilingual morphology, immutable People-tag protection,
# .smartmediasorter_tags.json persistence, ExifTool batch tag I/O, and JPG+RAW PhotoUnit pairing.

$script:TagVocabularyModulePath    = $PSCommandPath
$script:SmartMediaCommonModulePath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "SmartMediaCommon.ps1"
$script:RasterExtensions           = @(".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".heic", ".heif")
$script:LocalLlmSafeRasterExts     = @(".jpg", ".jpeg", ".png")
$script:RawExtensions              = @(".dng", ".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")
$script:AllSupportedExts           = $script:RasterExtensions + $script:RawExtensions
$script:LocalLlmSafeExts           = $script:LocalLlmSafeRasterExts + $script:RawExtensions
$script:PeopleRootTagNames         = @("people", "osoby", "faces", "twarze", "person", "osoba", "ludzie")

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
    return ($Tag.Trim() -match '^(?i)(people|osoby|faces|twarze|person|osoba|ludzie)\s*[|/\\]\s*(.+)$')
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
    $fold = Get-TagFoldKey -CleanTag $clean
    $addedClean = $Dictionary["ProtectedPeopleTags"].Add($clean)
    $addedFold  = if (-not [string]::IsNullOrWhiteSpace($fold)) { $Dictionary["ProtectedPeopleTags"].Add($fold) } else { $false }
    if (-not $addedClean -and -not $addedFold) { return }
    if ($Dictionary["Tags"].Count -gt 0) {
        $keysToRemove = @($Dictionary["Tags"].Keys | Where-Object {
            $_.Equals($clean, [System.StringComparison]::OrdinalIgnoreCase) -or
            (Get-TagFoldKey -CleanTag $_).Equals($fold, [System.StringComparison]::OrdinalIgnoreCase)
        })
        foreach ($rk in $keysToRemove) { $Dictionary["Tags"].Remove($rk) }
    }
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

$script:EmptyPhotoTagEntry = [PSCustomObject]@{
    NormalTags                = [string[]]@()
    ProtectedFlatTags         = [string[]]@()
    ProtectedHierarchicalTags = [string[]]@()
    DetectedPeopleNames       = [string[]]@()
}

function ConvertFrom-ExifToolTagJsonItem {
    param([Parameter(Mandatory = $true)][object]$Item)
    if ($null -eq $Item) { return $null }
    $props = $Item.PSObject.Properties
    $srcProp = $props["SourceFile"]
    if ($null -eq $srcProp) { return $null }

    $regionVal  = if ($null -ne $props["RegionName"])          { $props["RegionName"].Value }          else { $null }
    $personVal  = if ($null -ne $props["PersonInImage"])       { $props["PersonInImage"].Value }       else { $null }
    $hierVal    = if ($null -ne $props["HierarchicalSubject"]) { $props["HierarchicalSubject"].Value } else { $null }
    $tagsVal    = if ($null -ne $props["TagsList"])            { $props["TagsList"].Value }            else { $null }
    $subjVal    = if ($null -ne $props["Subject"])             { $props["Subject"].Value }             else { $null }
    $kwVal      = if ($null -ne $props["Keywords"])            { $props["Keywords"].Value }            else { $null }
    $xpKwVal    = if ($null -ne $props["XPKeywords"])          { $props["XPKeywords"].Value }          else { $null }

    $norm = Get-NormalizedPath -Path ([string]$srcProp.Value)
    if ($null -eq $regionVal -and $null -eq $personVal -and $null -eq $hierVal -and $null -eq $tagsVal -and $null -eq $subjVal -and $null -eq $kwVal -and $null -eq $xpKwVal) {
        return [PSCustomObject]@{
            SourceFile = $norm
            Entry      = $script:EmptyPhotoTagEntry
        }
    }

    $detectedPpl   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $protHierList  = [System.Collections.Generic.List[string]]::new()
    $seenHier      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $protFlatList  = [System.Collections.Generic.List[string]]::new()
    $seenProtFlat  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $normalList    = [System.Collections.Generic.List[string]]::new()
    $seenNormal    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($val in @($regionVal, $personVal)) {
        if ($null -eq $val) { continue }
        if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) {
            foreach ($v in $val) {
                $s = ([string]$v).Trim()
                if (-not [string]::IsNullOrWhiteSpace($s)) {
                    [void]$detectedPpl.Add($s)
                    [void]$detectedPpl.Add((Get-TagFoldKey -CleanTag $s.ToLowerInvariant()))
                }
            }
        } else {
            $s = ([string]$val).Trim()
            if (-not [string]::IsNullOrWhiteSpace($s)) {
                [void]$detectedPpl.Add($s)
                [void]$detectedPpl.Add((Get-TagFoldKey -CleanTag $s.ToLowerInvariant()))
            }
        }
    }

    foreach ($val in @($hierVal, $tagsVal)) {
        if ($null -eq $val) { continue }
        $items = if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) { $val } else { @($val) }
        foreach ($v in $items) {
            $hv = ([string]$v).Trim()
            if ([string]::IsNullOrWhiteSpace($hv)) { continue }
            if ((Test-IsHierarchicalPeopleTag -Tag $hv) -or (Test-IsPeopleRootTag -Tag $hv)) {
                if ($seenHier.Add($hv)) { $protHierList.Add($hv) }
                foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $hv)) {
                    [void]$detectedPpl.Add($pn)
                    [void]$detectedPpl.Add((Get-TagFoldKey -CleanTag $pn.ToLowerInvariant()))
                }
            }
        }
    }

    $flatSources = @(
        @{ Val = $subjVal; Split = $false },
        @{ Val = $kwVal;   Split = $false },
        @{ Val = $xpKwVal; Split = $true }
    )
    foreach ($fs in $flatSources) {
        $val = $fs.Val
        if ($null -eq $val) { continue }
        $pieces = [System.Collections.Generic.List[string]]::new()
        if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) {
            foreach ($v in $val) {
                $s = ([string]$v).Trim()
                if (-not [string]::IsNullOrWhiteSpace($s)) { $pieces.Add($s) }
            }
        } else {
            $rawStr = ([string]$val).Trim()
            if (-not [string]::IsNullOrWhiteSpace($rawStr)) {
                if ($fs.Split) {
                    foreach ($part in ($rawStr -split '[;,]+')) {
                        $s = $part.Trim()
                        if (-not [string]::IsNullOrWhiteSpace($s)) { $pieces.Add($s) }
                    }
                } else {
                    $pieces.Add($rawStr)
                }
            }
        }
        foreach ($rawPiece in $pieces) {
            if (Test-IsHierarchicalPeopleTag -Tag $rawPiece) {
                if ($seenHier.Add($rawPiece)) { $protHierList.Add($rawPiece) }
                foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $rawPiece)) {
                    [void]$detectedPpl.Add($pn)
                    [void]$detectedPpl.Add((Get-TagFoldKey -CleanTag $pn.ToLowerInvariant()))
                }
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

    return [PSCustomObject]@{
        SourceFile = $norm
        Entry      = [PSCustomObject]@{
            NormalTags                = @($normalList.ToArray())
            ProtectedFlatTags         = @($protFlatList.ToArray())
            ProtectedHierarchicalTags = @($protHierList.ToArray())
            DetectedPeopleNames       = @($detectedPpl | Sort-Object)
        }
    }
}

function Get-BatchExistingPhotoTags {
    param(
        [Parameter(Mandatory = $true)][string]$ExifToolBinary,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$TargetPaths,
        [Parameter()][ValidateRange(1, 64)][int]$ThrottleLimit = 8,
        [Parameter()][ValidateRange(10, 1000)][int]$BatchSize = 250,
        [Parameter()][bool]$FastRead = $true,
        [Parameter()][ValidateRange(15, 600)][int]$BatchTimeoutSeconds = 120,
        [Parameter()][bool]$ShowProgress = $false,
        [Parameter()][string]$ProgressActivity = "Reading photo/XMP tags via ExifTool",
        [Parameter()][string]$LogFile = "",
        [Parameter()][ValidateRange(1, 120)][int]$HeartbeatSeconds = 5
    )

    $tagMap = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $TargetPaths -or $TargetPaths.Count -eq 0) { return $tagMap }

    $totalFiles = $TargetPaths.Count
    $batches    = [System.Collections.Generic.List[object]]::new()
    for ($offset = 0; $offset -lt $totalFiles; $offset += $BatchSize) {
        $end = [Math]::Min($totalFiles - 1, $offset + $BatchSize - 1)
        $batches.Add([string[]]@($TargetPaths[$offset..$end]))
    }

    $baseReadArgs = [System.Collections.Generic.List[string]]::new()
    $baseReadArgs.Add("-q"); $baseReadArgs.Add("-q"); $baseReadArgs.Add("-j")
    if ($FastRead) { $baseReadArgs.Add("-fast2") }
    foreach ($a in @(
        "-charset", "filename=UTF8", "-charset", "iptc=UTF8",
        "-XMP-dc:Subject", "-IPTC:Keywords", "-EXIF:XPKeywords",
        "-XMP-lr:HierarchicalSubject", "-XMP-digiKam:TagsList",
        "-XMP-mwg-rs:RegionName", "-XMP-iptcExt:PersonInImage"
    )) { $baseReadArgs.Add($a) }
    [string[]]$baseArgsArr = $baseReadArgs.ToArray()

    $totalBatches     = $batches.Count
    $effectiveWorkers = [Math]::Max(1, [Math]::Min($ThrottleLimit, $totalBatches))
    $sw      = [System.Diagnostics.Stopwatch]::StartNew()
    $hbState = @{ LastSec = -1.0 }

    $emitProgress = {
        param([int]$filesDone, [int]$batchesDone, [int]$filesWithTags, [int]$errCount, [int]$activeWorkers, [bool]$forceHeartbeat)
        $elapsed = [Math]::Max(0.001, $sw.Elapsed.TotalSeconds)
        $rate    = [Math]::Round($filesDone / $elapsed, 1)
        $pct     = [Math]::Min(100, [int][Math]::Floor(($filesDone * 100.0) / [Math]::Max(1, $totalFiles)))
        $etaText = if ($filesDone -gt 0 -and $filesDone -lt $totalFiles) {
            $remSec = [int][Math]::Ceiling(($totalFiles - $filesDone) / ($filesDone / $elapsed))
            [TimeSpan]::FromSeconds($remSec).ToString("hh\:mm\:ss")
        } elseif ($filesDone -ge $totalFiles) { "00:00:00" } else { "--:--:--" }

        $statusLine = "{0}/{1} files ({2}%) | batch {3}/{4} | {5} files/s | ETA {6} | tagged: {7} | workers: {8}" -f `
            $filesDone, $totalFiles, $pct, $batchesDone, $totalBatches, $rate, $etaText, $filesWithTags, $activeWorkers
        if ($errCount -gt 0) { $statusLine += " | batch errors: $errCount" }

        if ($ShowProgress) {
            Write-Progress -Id 42 -Activity $ProgressActivity -Status $statusLine -PercentComplete $pct
        }
        if ($forceHeartbeat -or ($hbState["LastSec"] -lt 0.0) -or (($sw.Elapsed.TotalSeconds - $hbState["LastSec"]) -ge $HeartbeatSeconds)) {
            $hbState["LastSec"] = $sw.Elapsed.TotalSeconds
            if ($ShowProgress) {
                Write-Host "  [ExifTool] $statusLine" -ForegroundColor DarkGray
            }
            if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                Write-SorterLog -Message "ExifTool tag scan progress: $statusLine" -Level "INFO" -LogFile $LogFile
            }
        }
    }

    if ($effectiveWorkers -eq 1) {
        $session = $null
        $filesDone = 0; $batchesDone = 0; $filesWithTags = 0; $errCount = 0
        try {
            $session = Start-ExifToolStayOpenSession -ExifToolBinary $ExifToolBinary
            foreach ($batchPathsObj in $batches) {
                [string[]]$batchPaths = [string[]]$batchPathsObj
                try {
                    if ($null -eq $session -or $null -eq $session.Process -or $session.Process.HasExited) {
                        Stop-ExifToolStayOpenSession -Session $session
                        $session = Start-ExifToolStayOpenSession -ExifToolBinary $ExifToolBinary
                    }
                    $cmdArgs = [string[]]($baseArgsArr + $batchPaths)
                    $rawOut  = Invoke-ExifToolStayOpenCommand -Session $session -Arguments $cmdArgs -TimeoutSeconds $BatchTimeoutSeconds
                    $jsonText = if ($null -ne $rawOut) { $rawOut.Trim() } else { "" }
                    if (-not [string]::IsNullOrWhiteSpace($jsonText) -and $jsonText.StartsWith("[")) {
                        foreach ($item in (ConvertFrom-Json -InputObject $jsonText)) {
                            $parsed = ConvertFrom-ExifToolTagJsonItem -Item $item
                            if ($null -ne $parsed) {
                                $tagMap[$parsed.SourceFile] = $parsed.Entry
                                if ($parsed.Entry.NormalTags.Count -gt 0 -or $parsed.Entry.ProtectedFlatTags.Count -gt 0 -or $parsed.Entry.ProtectedHierarchicalTags.Count -gt 0 -or $parsed.Entry.DetectedPeopleNames.Count -gt 0) {
                                    $filesWithTags++
                                }
                            }
                        }
                    }
                }
                catch {
                    $errCount++
                    if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                        Write-SorterLog -Message "ExifTool batch error ($($batchPaths.Count) files): $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
                    }
                    Stop-ExifToolStayOpenSession -Session $session
                    $session = $null
                }
                $filesDone += $batchPaths.Count
                $batchesDone++
                & $emitProgress $filesDone $batchesDone $filesWithTags $errCount 1 ($batchesDone -eq $totalBatches)
            }
        }
        finally {
            Stop-ExifToolStayOpenSession -Session $session
            if ($ShowProgress) { Write-Progress -Id 42 -Activity $ProgressActivity -Completed }
        }
        return $tagMap
    }

    # Multi-threaded persistent ExifTool worker pool
    $workQueue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    foreach ($b in $batches) { $workQueue.Enqueue($b) }

    $sharedProgress = [hashtable]::Synchronized(@{ FilesDone = 0; BatchesDone = 0; FilesWithTags = 0; Errors = 0 })
    $warnQueue      = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()

    $workerScript = {
        param(
            [string]$commonModPath,
            [string]$vocabModPath,
            [string]$exifBin,
            [string[]]$baseArgs,
            [int]$timeoutSec,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$queue,
            [hashtable]$progressSync,
            [System.Collections.Concurrent.ConcurrentQueue[string]]$warnings
        )
        Set-StrictMode -Version Latest
        $ErrorActionPreference = "Stop"
        . $commonModPath
        . $vocabModPath

        $localMap = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        $session  = $null
        try {
            $session = Start-ExifToolStayOpenSession -ExifToolBinary $exifBin
            [object]$batchObj = $null
            while ($queue.TryDequeue([ref]$batchObj)) {
                [string[]]$batchPaths = [string[]]$batchObj
                $batchTagged = 0
                $batchFailed = $false
                try {
                    if ($null -eq $session -or $null -eq $session.Process -or $session.Process.HasExited) {
                        Stop-ExifToolStayOpenSession -Session $session
                        $session = Start-ExifToolStayOpenSession -ExifToolBinary $exifBin
                    }
                    $cmdArgs  = [string[]]($baseArgs + $batchPaths)
                    $rawOut   = Invoke-ExifToolStayOpenCommand -Session $session -Arguments $cmdArgs -TimeoutSeconds $timeoutSec
                    $jsonText = if ($null -ne $rawOut) { $rawOut.Trim() } else { "" }
                    if (-not [string]::IsNullOrWhiteSpace($jsonText) -and $jsonText.StartsWith("[")) {
                        foreach ($item in (ConvertFrom-Json -InputObject $jsonText)) {
                            $parsed = ConvertFrom-ExifToolTagJsonItem -Item $item
                            if ($null -ne $parsed) {
                                $localMap[$parsed.SourceFile] = $parsed.Entry
                                if ($parsed.Entry.NormalTags.Count -gt 0 -or $parsed.Entry.ProtectedFlatTags.Count -gt 0 -or $parsed.Entry.ProtectedHierarchicalTags.Count -gt 0 -or $parsed.Entry.DetectedPeopleNames.Count -gt 0) {
                                    $batchTagged++
                                }
                            }
                        }
                    }
                }
                catch {
                    $batchFailed = $true
                    $warnings.Enqueue("ExifTool worker batch error ($($batchPaths.Count) files): $($_.Exception.Message)")
                    Stop-ExifToolStayOpenSession -Session $session
                    $session = $null
                }

                [System.Threading.Monitor]::Enter($progressSync.SyncRoot)
                try {
                    $progressSync["FilesDone"]     = [int]$progressSync["FilesDone"] + $batchPaths.Count
                    $progressSync["BatchesDone"]   = [int]$progressSync["BatchesDone"] + 1
                    $progressSync["FilesWithTags"] = [int]$progressSync["FilesWithTags"] + $batchTagged
                    if ($batchFailed) { $progressSync["Errors"] = [int]$progressSync["Errors"] + 1 }
                }
                finally {
                    [System.Threading.Monitor]::Exit($progressSync.SyncRoot)
                }
            }
        }
        finally {
            Stop-ExifToolStayOpenSession -Session $session
        }
        return $localMap
    }

    $pool = [runspacefactory]::CreateRunspacePool(1, $effectiveWorkers)
    $pool.Open()
    $jobs = [System.Collections.Generic.List[object]]::new()

    try {
        for ($w = 0; $w -lt $effectiveWorkers; $w++) {
            $ps = [powershell]::Create()
            $ps.RunspacePool = $pool
            [void]$ps.AddScript($workerScript).
                AddArgument($script:SmartMediaCommonModulePath).
                AddArgument($script:TagVocabularyModulePath).
                AddArgument($ExifToolBinary).
                AddArgument($baseArgsArr).
                AddArgument($BatchTimeoutSeconds).
                AddArgument($workQueue).
                AddArgument($sharedProgress).
                AddArgument($warnQueue)
            $jobs.Add([PSCustomObject]@{ PowerShell = $ps; Handle = $ps.BeginInvoke(); Done = $false })
        }

        while ($true) {
            $runningCount = 0
            foreach ($j in $jobs) {
                if (-not $j.Done) {
                    if ($j.Handle.IsCompleted) {
                        $j.Done = $true
                        try {
                            $resCol = $j.PowerShell.EndInvoke($j.Handle)
                            if ($null -ne $resCol -and $resCol.Count -gt 0 -and $resCol[0] -is [System.Collections.IDictionary]) {
                                foreach ($kv in $resCol[0].GetEnumerator()) { $tagMap[$kv.Key] = $kv.Value }
                            }
                        }
                        catch {
                            $warnQueue.Enqueue("ExifTool worker terminated with error: $($_.Exception.Message)")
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

            [string]$wMsg = $null
            while ($warnQueue.TryDequeue([ref]$wMsg)) {
                if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                    Write-SorterLog -Message $wMsg -Level "WARN" -LogFile $LogFile
                }
            }

            & $emitProgress ([int]$sharedProgress["FilesDone"]) ([int]$sharedProgress["BatchesDone"]) ([int]$sharedProgress["FilesWithTags"]) ([int]$sharedProgress["Errors"]) $runningCount ($runningCount -eq 0)

            if ($runningCount -eq 0) { break }
            Start-Sleep -Milliseconds 250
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
        if ($ShowProgress) { Write-Progress -Id 42 -Activity $ProgressActivity -Completed }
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
    $lrHierTags  = @($allHierTags | ForEach-Object { $_ -replace '\s*[/\\]\s*', '|' })
    $dkTagsList  = @($allHierTags | ForEach-Object { $_ -replace '\s*\|\s*', '/' })
    $baseArgs    = @("-m", "-charset", "filename=UTF8", "-charset", "iptc=UTF8", "-codedcharacterset=utf8", "-overwrite_original")
    if ($PreserveModifyDate) { $baseArgs += "-P" }

    $assertExifWriteOk = {
        param([string]$Output, [string]$Target)
        $trimmed = if ($null -ne $Output) { $Output.Trim() } else { "" }
        if ($trimmed -match '(?i)weren''t updated due to errors' -or ($trimmed -notmatch '(?i)\b1 image files? (?:updated|created|unchanged)')) {
            throw "ExifTool failed to write tags to '$Target': $trimmed"
        }
    }

    $extLower = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    if ($IsRawFile -and $RawWriteMode -eq "SidecarXmp" -and $extLower -ne ".dng") {
        $xmpPaths = @(Resolve-RawSidecarXmpPaths -RawFilePath $FilePath -NamingMode $RawSidecarNaming)
        foreach ($xmpPath in $xmpPaths) {
            $args = [System.Collections.Generic.List[string]]::new([string[]]($baseArgs + @("-XMP-dc:Subject=", "-XMP-lr:HierarchicalSubject=", "-XMP-digiKam:TagsList=")))
            foreach ($t in $allFlatTags)  { $args.Add("-XMP-dc:Subject=$t") }
            foreach ($ht in $lrHierTags)  { $args.Add("-XMP-lr:HierarchicalSubject=$ht") }
            foreach ($dk in $dkTagsList)  { $args.Add("-XMP-digiKam:TagsList=$dk") }
            $args.Add($xmpPath)
            $exifOut = Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray()
            & $assertExifWriteOk $exifOut $xmpPath
        }
        return [PSCustomObject]@{ ModifiedPath = $xmpPaths[0]; IsSidecar = $true }
    }

    $args = [System.Collections.Generic.List[string]]::new([string[]]($baseArgs + @("-XMP-dc:Subject=", "-IPTC:Keywords=", "-EXIF:XPKeywords=", "-XMP-lr:HierarchicalSubject=", "-XMP-digiKam:TagsList=")))
    foreach ($t in $allFlatTags)  { $args.Add("-XMP-dc:Subject=$t"); $args.Add("-IPTC:Keywords=$t") }
    foreach ($ht in $lrHierTags)  { $args.Add("-XMP-lr:HierarchicalSubject=$ht") }
    foreach ($dk in $dkTagsList)  { $args.Add("-XMP-digiKam:TagsList=$dk") }
    $args.Add("-EXIF:XPKeywords=$($allFlatTags -join ';')"); $args.Add($FilePath)
    $exifOut = Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray()
    & $assertExifWriteOk $exifOut $FilePath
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

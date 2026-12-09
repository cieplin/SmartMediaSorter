#Requires -Version 7.0

<#
.SYNOPSIS
    Automatically tags photos (up to 8 consistent tags per photo / JPG+RAW pair) using AI vision
    with hybrid cloud-to-local routing, cross-project Google Cloud Billing budget tracking (65% cap),
    existing-tag reuse, and safe metadata writing via ExifTool.

.DESCRIPTION
    Tag-MediaPhotos.ps1 scans a photo library (default: X:\Pictures) and:
    1. Groups JPG + RAW pairs (e.g. DSC_0001.JPG + DSC_0001.ARW or 2025-08-30_114023_000.jpg + .arw)
       into single logical PhotoUnits so both files receive the exact same tag set from 1 AI call.
    2. Reuses existing tags from the library via a persistent vocabulary dictionary
       (.smartmediasorter_tags.json), injecting top tags into the AI prompt and normalizing
       returned tags (diacritics, aliases, simple plural/inflection matching) before capping at MaxTags (8).
    3. Routes AI requests with cascading fallback:
       - CloudWithLocalFallback (default): Google Gemini API (default: gemini-4-hydrogen with
         thinkingLevel=low) up to 65% of the monthly $10 Google AI Pro credit ($6.50), automatically
         syncing total cross-project spend from Google Cloud Billing (Pub/Sub Budget feed or BigQuery
         Export via native PowerShell Service Account JWT auth) + live usageMetadata token tracking.
         Once the 65% threshold is reached (or on HTTP 429/402/offline), seamlessly switches to
         the local PC GPU server (e.g. Radeon RX 9070 XT running llama-server / Ollama) and optionally
         falls back to a NAS CPU container (e.g. UGREEN DXP4800 Plus llama).
       - LocalFirst: Uses PC GPU -> NAS CPU with zero cloud spend (ideal for initial bulk tagging).
    4. Writes tags via a persistent ExifTool (-stay_open True) session:
       - Raster files (.jpg, .jpeg, .png, .webp, .tif, .tiff, .heic): embedded XMP-dc:Subject,
         IPTC:Keywords (UTF-8), and EXIF:XPKeywords, then refreshes Sha256 & DirectoryHash in
         .smartmediasorter_db.json.
       - RAW files (.arw, .cr2, .cr3, .nef, .dng, .orf, .rw2, .pef, .srw, .raf): non-destructive
         sidecar <BaseName>.xmp (preserving ON1/Lightroom edits and leaving RAW Sha256 untouched).

.EXAMPLE
    .\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2025\2025-08" -WhatIf -Verbose
    Simulates tagging a single month folder without modifying any files or databases.

.EXAMPLE
    .\Tag-MediaPhotos.ps1 -Path "X:\Pictures" -RoutingMode LocalFirst -LocalGpuEndpoint "http://localhost:8080"
    Bulk-tags the entire library locally on PC GPU (RX 9070 XT running llama-server) at $0 cloud cost.

.EXAMPLE
    .\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2026\2026-12" -RoutingMode CloudWithLocalFallback -CloudModel "gemini-4-hydrogen"
    Tags new photos with Gemini 4 Hydrogen (thinkingLevel=low) up to 65% ($6.50) of the $10 monthly credit,
    then automatically falls back to local GPU / NAS.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path = "X:\Pictures",

    [Parameter()]
    [bool]$Recurse = $true,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$DuplicateFolderName = "_Duplicates",

    [Parameter()]
    [ValidateSet("CloudWithLocalFallback", "LocalFirst", "CloudOnly", "LocalOnly")]
    [string]$RoutingMode = "CloudWithLocalFallback",

    # --- Cloud (Google Gemini API) ---
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$CloudModel = "gemini-4-hydrogen",

    [Parameter()]
    [ValidateSet("low", "medium", "high", "xhigh")]
    [string]$GeminiThinkingLevel = "low",

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$ApiKeyEnvVar = "GEMINI_API_KEY",

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$GeminiApiBaseUrl = "https://generativelanguage.googleapis.com",

    # --- Monthly Budget & Cross-Project Cloud Billing Sync ---
    [Parameter()]
    [ValidateRange(0.01, 100000.0)]
    [decimal]$MonthlyCloudBudgetUsd = 10.00,

    [Parameter()]
    [ValidateRange(1, 100)]
    [int]$CloudBudgetThresholdPercent = 65,

    [Parameter()]
    [decimal]$SyncMonthSpentUsd = -1,

    [Parameter()]
    [ValidateSet("Auto", "PubSubBudget", "BigQueryExport", "LocalLedgerOnly")]
    [string]$CloudSpendSyncMode = "Auto",

    [Parameter()]
    [string]$GcpServiceAccountKeyPath = $env:GOOGLE_APPLICATION_CREDENTIALS,

    [Parameter()]
    [string]$GcpBudgetPubSubSubscription = $env:SMARTMEDIA_BUDGET_SUBSCRIPTION,

    [Parameter()]
    [string]$GcpBigQueryBillingTable = $env:SMARTMEDIA_BQ_BILLING_TABLE,

    [Parameter()]
    [ValidateRange(60, 86400)]
    [int]$CloudSyncIntervalSeconds = 600,

    [Parameter()]
    [string]$GcpOAuthTokenUrl = "https://oauth2.googleapis.com/token",

    [Parameter()]
    [string]$GcpPubSubApiBaseUrl = "https://pubsub.googleapis.com",

    [Parameter()]
    [string]$GcpBigQueryApiBaseUrl = "https://bigquery.googleapis.com",

    [Parameter()]
    [string]$BudgetLedgerPath = "",

    # --- Local AI (PC GPU RX 9070 XT & Optional NAS CPU Fallback) ---
    [Parameter()]
    [ValidateSet("LlamaCpp", "Ollama", "OpenAICompatible")]
    [string]$LocalProvider = "LlamaCpp",

    [Parameter()]
    [string]$LocalGpuEndpoint = "http://localhost:8080",

    [Parameter()]
    [string]$LocalGpuModel = "qwen2.5-vl-7b",

    [Parameter()]
    [string]$NasFallbackEndpoint = "",

    [Parameter()]
    [string]$NasFallbackModel = "",

    [Parameter()]
    [string]$LocalApiKeyEnvVar = "",

    # --- Tagging & Metadata Options ---
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$Language = "pl",

    [Parameter()]
    [ValidateRange(1, 20)]
    [int]$MaxTags = 8,

    [Parameter()]
    [ValidateSet("Complete", "Skip", "Overwrite")]
    [string]$ExistingTagMode = "Complete",

    [Parameter()]
    [switch]$LockVocabulary,

    [Parameter()]
    [ValidateSet("SidecarXmp", "Embed")]
    [string]$RawWriteMode = "SidecarXmp",

    [Parameter()]
    [ValidateSet("Auto", "FullName", "BaseName", "Both")]
    [string]$RawSidecarNaming = "Auto",

    [Parameter()]
    [bool]$PreserveFileModifyDate = $false,

    [Parameter()]
    [string]$TagsDictionaryPath = "",

    [Parameter()]
    [string]$DatabasePath = "",

    [Parameter()]
    [switch]$NoDatabase,

    [Parameter()]
    [switch]$ForceRetag,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$ExifToolPath = "exiftool",

    [Parameter()]
    [ValidateRange(256, 4096)]
    [int]$MaxImageDimension = 1024,

    [Parameter()]
    [ValidateRange(0, 500)]
    [int]$MaxPromptVocabularyTags = 80,

    [Parameter()]
    [ValidateRange(0, 60000)]
    [int]$RequestDelayMs = 0,

    [Parameter()]
    [ValidateRange(10, 600)]
    [int]$HttpTimeoutSeconds = 120,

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

$script:RasterExtensions = @(".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".heic", ".heif")
$script:RawExtensions    = @(".dng", ".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")
$script:AllSupportedExts = $script:RasterExtensions + $script:RawExtensions
$script:SecretValuesToScrub = [System.Collections.Generic.List[string]]::new()

#region Security & Secret Scrubbing

function Register-SecretForScrubbing {
    param([AllowEmptyString()][string]$SecretValue)
    if (-not [string]::IsNullOrWhiteSpace($SecretValue) -and $SecretValue.Length -ge 6) {
        if (-not $script:SecretValuesToScrub.Contains($SecretValue)) {
            $script:SecretValuesToScrub.Add($SecretValue)
        }
    }
}

function Protect-SecretText {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) {
        return $Text
    }
    $clean = $Text
    foreach ($sec in $script:SecretValuesToScrub) {
        if (-not [string]::IsNullOrEmpty($sec)) {
            $clean = $clean.Replace($sec, "[REDACTED]")
        }
    }
    $clean = [regex]::Replace($clean, '(?i)(x-goog-api-key|authorization|bearer)\s*[:=]\s*[^\s,;''"]+', '$1: [REDACTED]')
    $clean = [regex]::Replace($clean, '(?i)([?&](?:key|api_key|token)=)[^&\s]+', '$1[REDACTED]')
    return $clean
}

#endregion Security & Secret Scrubbing

#region Tag Normalization & Vocabulary Dictionary

function ConvertTo-Base64Url {
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    return ([Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_'))
}

function Remove-Diacritics {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    # Handle Polish ł/Ł explicitly since FormD does not decompose U+0142
    $pre = $Text.Replace([char]0x0142, 'l').Replace([char]0x0141, 'L')
    $normalized = $pre.Normalize([System.Text.NormalizationForm]::FormD)
    $sb = [System.Text.StringBuilder]::new($normalized.Length)
    foreach ($ch in $normalized.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
}

function Format-CleanTag {
    param([AllowEmptyString()][string]$RawTag)
    if ([string]::IsNullOrWhiteSpace($RawTag)) { return "" }
    $t = $RawTag.Trim()
    $t = $t -replace '^[#\-\*\•\d\.\)\s]+', ''
    $t = $t -replace '[\r\n\t]+', ' '
    $t = $t -replace '\s{2,}', ' '
    $t = $t.Trim(' ', '"', "'", ',', ';', '.', ':', '/', '\')
    $t = $t.ToLowerInvariant()
    if ($t.Length -lt 2 -or $t.Length -gt 64) {
        return ""
    }
    return $t
}

function Get-TagFoldKey {
    param([string]$CleanTag)
    return ((Remove-Diacritics -Text $CleanTag).ToLowerInvariant() -replace '[\-_]+', ' ' -replace '\s{2,}', ' ').Trim()
}

function Get-TagStemCandidate {
    param([string]$FoldedTag)
    if ([string]::IsNullOrWhiteSpace($FoldedTag) -or $FoldedTag.Contains(' ')) {
        return $FoldedTag
    }
    # Light language-agnostic suffix trimming for matching singular/plural in PL & EN
    $s = $FoldedTag
    if ($s.Length -ge 5) {
        if ($s.EndsWith("ies")) { return $s.Substring(0, $s.Length - 3) + "y" }
        if ($s.EndsWith("ami") -or $s.EndsWith("ach") -or $s.EndsWith("owi")) { return $s.Substring(0, $s.Length - 3) }
        if ($s.EndsWith("ow") -or $s.EndsWith("om") -or $s.EndsWith("es")) { return $s.Substring(0, $s.Length - 2) }
    }
    if ($s.Length -ge 4) {
        if ($s.EndsWith("y") -or $s.EndsWith("i") -or $s.EndsWith("e") -or $s.EndsWith("a") -or $s.EndsWith("s")) {
            return $s.Substring(0, $s.Length - 1)
        }
    }
    return $s
}

$script:PeopleRootTagNames = @("people", "osoby", "faces", "twarze", "person", "osoba")

function Test-IsPeopleRootTag {
    param([AllowEmptyString()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return $false }
    $fold = Get-TagFoldKey -CleanTag ($Tag.Trim().ToLowerInvariant())
    return ($fold -in $script:PeopleRootTagNames)
}

function Test-IsHierarchicalPeopleTag {
    param([AllowEmptyString()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return $false }
    $trimmed = $Tag.Trim()
    if ($trimmed -match '^(?i)(people|osoby|faces|twarze|person|osoba)\s*[|/\\]\s*(.+)$') {
        return $true
    }
    return $false
}

function Get-PersonNamesFromHierarchicalTag {
    param([AllowEmptyString()][string]$Tag)
    $names = [System.Collections.Generic.List[string]]::new()
    if ([string]::IsNullOrWhiteSpace($Tag)) { return @() }
    $parts = @($Tag.Trim() -split '[|/\\]+' | ForEach-Object { $_.Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($parts.Count -ge 2 -and (Test-IsPeopleRootTag -Tag $parts[0])) {
        for ($i = 1; $i -lt $parts.Count; $i++) {
            $names.Add($parts[$i])
        }
    }
    return $names.ToArray()
}

function New-EmptyTagDictionary {
    param([string]$Lang = "pl")
    $protected = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($root in $script:PeopleRootTagNames) { [void]$protected.Add($root) }
    return [ordered]@{
        Version             = 1
        Language            = $Lang
        UpdatedUtc          = [datetime]::UtcNow.ToString("o")
        ProtectedPeopleTags = $protected
        Aliases             = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        Tags                = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    }
}

function Register-ProtectedPeopleTag {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary,
        [AllowEmptyString()][string]$TagValue
    )
    if ([string]::IsNullOrWhiteSpace($TagValue)) { return }
    $clean = Format-CleanTag -RawTag $TagValue
    if ([string]::IsNullOrWhiteSpace($clean)) { return }

    [void]$Dictionary["ProtectedPeopleTags"].Add($clean)
    $fold = Get-TagFoldKey -CleanTag $clean
    if (-not [string]::IsNullOrWhiteSpace($fold)) {
        [void]$Dictionary["ProtectedPeopleTags"].Add($fold)
    }

    # Remove from AI-reusable Tags dictionary so it is never injected into AI prompts
    $keysToRemove = [System.Collections.Generic.List[string]]::new()
    foreach ($k in $Dictionary["Tags"].Keys) {
        if ($k.Equals($clean, [System.StringComparison]::OrdinalIgnoreCase) -or
            (Get-TagFoldKey -CleanTag $k).Equals($fold, [System.StringComparison]::OrdinalIgnoreCase)) {
            $keysToRemove.Add($k)
        }
    }
    foreach ($rk in $keysToRemove) {
        $Dictionary["Tags"].Remove($rk)
    }
}

function Test-IsTagProtectedOrForbiddenForAi {
    param(
        [AllowEmptyString()][string]$TagValue,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary
    )
    if ([string]::IsNullOrWhiteSpace($TagValue)) { return $false }
    if ((Test-IsPeopleRootTag -Tag $TagValue) -or (Test-IsHierarchicalPeopleTag -Tag $TagValue)) {
        return $true
    }
    $clean = Format-CleanTag -RawTag $TagValue
    if ([string]::IsNullOrWhiteSpace($clean)) { return $false }
    $fold = Get-TagFoldKey -CleanTag $clean
    return ($Dictionary["ProtectedPeopleTags"].Contains($clean) -or $Dictionary["ProtectedPeopleTags"].Contains($fold))
}

function Import-TagDictionary {
    param(
        [Parameter(Mandatory = $true)][string]$DictPath,
        [Parameter(Mandatory = $true)][string]$Lang,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $dict = New-EmptyTagDictionary -Lang $Lang
    if (-not (Test-Path -LiteralPath $DictPath -PathType Leaf)) {
        return $dict
    }

    try {
        $raw = Get-Content -LiteralPath $DictPath -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return $dict }
        $parsed = ConvertFrom-Json -InputObject $raw
        if ($null -eq $parsed) { return $dict }

        if ($null -ne $parsed.PSObject.Properties["ProtectedPeopleTags"] -and $null -ne $parsed.ProtectedPeopleTags) {
            foreach ($pt in $parsed.ProtectedPeopleTags) {
                Register-ProtectedPeopleTag -Dictionary $dict -TagValue ([string]$pt)
            }
        }
        if ($null -ne $parsed.PSObject.Properties["Aliases"] -and $null -ne $parsed.Aliases) {
            foreach ($p in $parsed.Aliases.PSObject.Properties) {
                $k = Format-CleanTag -RawTag $p.Name
                $v = Format-CleanTag -RawTag ([string]$p.Value)
                if ($k -and $v) { $dict["Aliases"][$k] = $v }
            }
        }
        if ($null -ne $parsed.PSObject.Properties["Tags"] -and $null -ne $parsed.Tags) {
            foreach ($p in $parsed.Tags.PSObject.Properties) {
                $k = Format-CleanTag -RawTag $p.Name
                if ($k -and -not (Test-IsTagProtectedOrForbiddenForAi -TagValue $k -Dictionary $dict)) {
                    $cnt = 1
                    if ($null -ne $p.Value -and $null -ne $p.Value.PSObject.Properties["Count"]) {
                        $cnt = [int]$p.Value.Count
                    }
                    elseif ($p.Value -is [int] -or $p.Value -is [long]) {
                        $cnt = [int]$p.Value
                    }
                    $dict["Tags"][$k] = @{
                        Count       = [Math]::Max(1, $cnt)
                        LastUsedUtc = if ($null -ne $p.Value -and $null -ne $p.Value.PSObject.Properties["LastUsedUtc"]) { [string]$p.Value.LastUsedUtc } else { [datetime]::UtcNow.ToString("o") }
                    }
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
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary,
        [Parameter(Mandatory = $true)][string]$DictPath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    try {
        $Dictionary["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $DictPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        $serializable = [ordered]@{
            Version             = $Dictionary["Version"]
            Language            = $Dictionary["Language"]
            UpdatedUtc          = $Dictionary["UpdatedUtc"]
            ProtectedPeopleTags = @($Dictionary["ProtectedPeopleTags"] | Sort-Object)
            Aliases             = $Dictionary["Aliases"]
            Tags                = $Dictionary["Tags"]
        }
        $json = ConvertTo-Json -InputObject $serializable -Depth 6
        [System.IO.File]::WriteAllText($DictPath, $json, [System.Text.Encoding]::UTF8)
    }
    catch {
        Write-SorterLog -Message "Failed to save tag dictionary '$DictPath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
    }
}

function Build-VocabularyIndexes {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary)

    $foldedIndex = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $stemIndex   = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)

    # Sort descending by usage count so higher-frequency canonical tags win collisions
    $orderedTags = @(
        $Dictionary["Tags"].Keys | Sort-Object -Property @{
            Expression = { [int]$Dictionary["Tags"][$_]["Count"] }
            Descending = $true
        }, @{
            Expression = { $_ }
            Descending = $false
        }
    )

    foreach ($tag in $orderedTags) {
        $fold = Get-TagFoldKey -CleanTag $tag
        if ($fold -and -not $foldedIndex.ContainsKey($fold)) {
            $foldedIndex[$fold] = $tag
        }
        $stem = Get-TagStemCandidate -FoldedTag $fold
        if ($stem -and $stem.Length -ge 3 -and -not $stemIndex.ContainsKey($stem)) {
            $stemIndex[$stem] = $tag
        }
    }

    return [PSCustomObject]@{
        OrderedTags = $orderedTags
        FoldedIndex = $foldedIndex
        StemIndex   = $stemIndex
    }
}

function Resolve-CanonicalTags {
    <#
    .SYNOPSIS
        Normalizes AI-proposed tags, strongly prioritizing already existing tags from the
        vocabulary dictionary (via exact match, alias, diacritic-folded match, and stem match),
        merges with ExistingTags (in Complete mode), deduplicates, and caps at MaxTags.
    #>
    param(
        [Parameter()][AllowEmptyCollection()][string[]]$CandidateTags = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ExistingTags = @(),
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary,
        [Parameter(Mandatory = $true)][int]$MaxCount,
        [Parameter()][bool]$KeepExistingFirst = $true,
        [Parameter()][bool]$OnlyVocabulary = $false
    )

    $indexes = Build-VocabularyIndexes -Dictionary $Dictionary
    $result = [System.Collections.Generic.List[string]]::new()
    $seenFolded = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $addCanonical = {
        param([string]$raw, [bool]$allowNew)
        $clean = Format-CleanTag -RawTag $raw
        if ([string]::IsNullOrWhiteSpace($clean)) { return }

        # 1. Alias lookup (exact or folded)
        if ($Dictionary["Aliases"].ContainsKey($clean)) {
            $clean = Format-CleanTag -RawTag ([string]$Dictionary["Aliases"][$clean])
        }
        $fold = Get-TagFoldKey -CleanTag $clean
        if ($Dictionary["Aliases"].ContainsKey($fold)) {
            $clean = Format-CleanTag -RawTag ([string]$Dictionary["Aliases"][$fold])
            $fold = Get-TagFoldKey -CleanTag $clean
        }

        # 2. Exact match in dictionary
        $resolved = $null
        if ($Dictionary["Tags"].ContainsKey($clean)) {
            $resolved = $clean
        }
        # 3. Diacritic-folded match in dictionary (e.g. "zachod slonca" -> "zachód słońca")
        elseif ($indexes.FoldedIndex.ContainsKey($fold)) {
            $resolved = [string]$indexes.FoldedIndex[$fold]
        }
        # 4. Stem match in dictionary for single-word tags (e.g. "gora" -> "góry")
        else {
            $stem = Get-TagStemCandidate -FoldedTag $fold
            if ($stem -and $stem.Length -ge 3 -and $indexes.StemIndex.ContainsKey($stem)) {
                $candidateCanonical = [string]$indexes.StemIndex[$stem]
                $candFold = Get-TagFoldKey -CleanTag $candidateCanonical
                if ([Math]::Abs($candFold.Length - $fold.Length) -le 3) {
                    $resolved = $candidateCanonical
                }
            }
        }

        if ($null -eq $resolved) {
            if (-not $allowNew) { return }
            $resolved = $clean
        }

        $resFold = Get-TagFoldKey -CleanTag $resolved
        if (-not $allowNew -and (Test-IsTagProtectedOrForbiddenForAi -TagValue $resolved -Dictionary $Dictionary)) {
            return
        }
        if (-not $seenFolded.Contains($resFold) -and $result.Count -lt $MaxCount) {
            [void]$seenFolded.Add($resFold)
            $result.Add($resolved)
        }
    }

    if ($KeepExistingFirst) {
        foreach ($ex in $ExistingTags) {
            if (Test-IsTagProtectedOrForbiddenForAi -TagValue $ex -Dictionary $Dictionary) {
                continue
            }
            & $addCanonical $ex $true
        }
    }

    foreach ($cand in $CandidateTags) {
        if ($result.Count -ge $MaxCount) { break }
        if (Test-IsTagProtectedOrForbiddenForAi -TagValue $cand -Dictionary $Dictionary) {
            continue
        }
        & $addCanonical $cand (-not $OnlyVocabulary)
    }

    return $result.ToArray()
}

function Update-TagDictionaryCounts {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Dictionary,
        [Parameter()][AllowEmptyCollection()][string[]]$Tags = @()
    )
    $now = [datetime]::UtcNow.ToString("o")
    foreach ($t in $Tags) {
        if (Test-IsTagProtectedOrForbiddenForAi -TagValue $t -Dictionary $Dictionary) { continue }
        $clean = Format-CleanTag -RawTag $t
        if ([string]::IsNullOrWhiteSpace($clean)) { continue }
        if ($Dictionary["Tags"].ContainsKey($clean)) {
            $Dictionary["Tags"][$clean]["Count"] = [int]$Dictionary["Tags"][$clean]["Count"] + 1
            $Dictionary["Tags"][$clean]["LastUsedUtc"] = $now
        }
        else {
            $Dictionary["Tags"][$clean] = @{
                Count       = 1
                LastUsedUtc = $now
            }
        }
    }
}

#endregion Tag Normalization & Vocabulary Dictionary

#region Budget Ledger & Automatic Google Cloud Billing Sync

function Get-GeminiModelPricingPerMillion {
    param(
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter()][System.Collections.IDictionary]$CustomRates = $null
    )

    $m = $ModelName.ToLowerInvariant().Trim()
    if ($null -ne $CustomRates -and $CustomRates.ContainsKey($m)) {
        return $CustomRates[$m]
    }

    $is2027OrLater = ([datetime]::UtcNow.Year -ge 2027)

    if ($m -like "*gemini-4-hydrogen*") {
        return @{ Input = 1.50; CachedInput = 0.075; Output = 7.50 }
    }
    if ($m -like "*gemini-4-neon*") {
        return @{ Input = 3.00; CachedInput = 0.15; Output = 15.00 }
    }
    if ($m -like "*gemini-4-carbon*") {
        return @{ Input = 4.00; CachedInput = 0.20; Output = 20.00 }
    }
    if ($m -like "*gemini-3.8-flash*" -or $m -like "*gemini-3.7-flash*") {
        if ($is2027OrLater) {
            return @{ Input = 1.50; CachedInput = 0.15; Output = 7.50 }
        }
        return @{ Input = 0.75; CachedInput = 0.075; Output = 3.75 }
    }
    if ($m -like "*gemini-3.5-flash-lite*" -or $m -like "*flash-lite*") {
        return @{ Input = 0.30; CachedInput = 0.03; Output = 1.20 }
    }
    if ($m -like "*gemini-2.5-flash*") {
        return @{ Input = 0.30; CachedInput = 0.03; Output = 2.50 }
    }
    # Conservative default matching Hydrogen standard tier
    return @{ Input = 1.50; CachedInput = 0.075; Output = 7.50 }
}

function Get-GeminiRequestCostUsd {
    param(
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter()][long]$PromptTokens = 0,
        [Parameter()][long]$CachedTokens = 0,
        [Parameter()][long]$CandidatesTokens = 0,
        [Parameter()][long]$ThoughtsTokens = 0,
        [Parameter()][System.Collections.IDictionary]$CustomRates = $null
    )

    $rates = Get-GeminiModelPricingPerMillion -ModelName $ModelName -CustomRates $CustomRates
    $nonCachedPrompt = [Math]::Max(0L, $PromptTokens - $CachedTokens)
    $billableOutput  = [Math]::Max(0L, $CandidatesTokens + $ThoughtsTokens)

    [decimal]$cost =
        ([decimal]$nonCachedPrompt / 1000000.0) * [decimal]$rates["Input"] +
        ([decimal]$CachedTokens / 1000000.0)    * [decimal]$rates["CachedInput"] +
        ([decimal]$billableOutput / 1000000.0)  * [decimal]$rates["Output"]

    return [Math]::Round($cost, 6)
}

function New-EmptyBudgetLedger {
    param(
        [decimal]$BudgetUsd = 10.00,
        [int]$ThresholdPct = 65
    )
    return [ordered]@{
        Version          = 1
        Currency         = "USD"
        MonthlyBudgetUsd = [double]$BudgetUsd
        ThresholdPercent = $ThresholdPct
        CustomModelRates = @{}
        Months           = @{}
        UpdatedUtc       = [datetime]::UtcNow.ToString("o")
    }
}

function Import-BudgetLedger {
    param(
        [Parameter(Mandatory = $true)][string]$LedgerPath,
        [Parameter(Mandatory = $true)][decimal]$BudgetUsd,
        [Parameter(Mandatory = $true)][int]$ThresholdPct,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $ledger = New-EmptyBudgetLedger -BudgetUsd $BudgetUsd -ThresholdPct $ThresholdPct
    if (-not (Test-Path -LiteralPath $LedgerPath -PathType Leaf)) {
        return $ledger
    }

    try {
        $raw = Get-Content -LiteralPath $LedgerPath -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return $ledger }
        $parsed = ConvertFrom-Json -InputObject $raw
        if ($null -eq $parsed) { return $ledger }

        if ($null -ne $parsed.PSObject.Properties["CustomModelRates"] -and $null -ne $parsed.CustomModelRates) {
            foreach ($p in $parsed.CustomModelRates.PSObject.Properties) {
                $rateHash = @{}
                foreach ($rp in $p.Value.PSObject.Properties) {
                    $rateHash[$rp.Name] = [double]$rp.Value
                }
                $ledger["CustomModelRates"][$p.Name.ToLowerInvariant()] = $rateHash
            }
        }
        if ($null -ne $parsed.PSObject.Properties["Months"] -and $null -ne $parsed.Months) {
            foreach ($mp in $parsed.Months.PSObject.Properties) {
                $mHash = @{}
                foreach ($fp in $mp.Value.PSObject.Properties) {
                    $mHash[$fp.Name] = $fp.Value
                }
                $ledger["Months"][$mp.Name] = $mHash
            }
        }
    }
    catch {
        Write-SorterLog -Message "Failed to load budget ledger '$LedgerPath': $($_.Exception.Message). Reinitializing." -Level "WARN" -LogFile $LogFile
    }

    $ledger["MonthlyBudgetUsd"] = [double]$BudgetUsd
    $ledger["ThresholdPercent"] = $ThresholdPct
    return $ledger
}

function Export-BudgetLedger {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Ledger,
        [Parameter(Mandatory = $true)][string]$LedgerPath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    try {
        $Ledger["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $LedgerPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        $json = ConvertTo-Json -InputObject $Ledger -Depth 6
        [System.IO.File]::WriteAllText($LedgerPath, $json, [System.Text.Encoding]::UTF8)
    }
    catch {
        Write-SorterLog -Message "Failed to save budget ledger '$LedgerPath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
    }
}

function Get-OrCreateMonthBudgetRecord {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Ledger,
        [Parameter()][string]$MonthKey = ([datetime]::UtcNow.ToString("yyyy-MM"))
    )

    if (-not $Ledger["Months"].ContainsKey($MonthKey)) {
        $Ledger["Months"][$MonthKey] = @{
            PromptTokens              = [long]0
            CachedTokens              = [long]0
            OutputAndThoughtTokens    = [long]0
            LocalTrackedSpentUsd      = [double]0.0
            CloudReportedSpentUsd     = [double]0.0
            CloudReportedAtUtc        = ""
            CloudSyncSource           = "LocalLedgerOnly"
            EffectiveSpentUsd         = [double]0.0
            CloudPhotosTagged         = 0
            LocalGpuPhotosTagged      = 0
            NasFallbackPhotosTagged   = 0
            UpdatedUtc                = [datetime]::UtcNow.ToString("o")
        }
    }
    return $Ledger["Months"][$MonthKey]
}

function Get-GcpAccessTokenFromServiceAccount {
    <#
    .SYNOPSIS
        Generates an OAuth2 access token from a Google Cloud Service Account JSON key file
        using pure .NET RS256 JWT signing (no gcloud CLI required).
    #>
    param(
        [Parameter(Mandatory = $true)][string]$KeyFilePath,
        [Parameter(Mandatory = $true)][string]$Scope,
        [Parameter(Mandatory = $true)][string]$TokenUri,
        [Parameter()][hashtable]$TokenCache = $null,
        [Parameter()][int]$TimeoutSeconds = 30
    )

    $cacheKey = "$KeyFilePath|$Scope"
    if ($null -ne $TokenCache -and $TokenCache.ContainsKey($cacheKey)) {
        $entry = $TokenCache[$cacheKey]
        if ([datetime]::UtcNow -lt $entry.ExpiresUtc.AddSeconds(-60)) {
            return $entry.AccessToken
        }
    }

    if (-not (Test-Path -LiteralPath $KeyFilePath -PathType Leaf)) {
        throw "GCP Service Account key file not found: '$KeyFilePath'"
    }

    $sa = Get-Content -LiteralPath $KeyFilePath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([string]::IsNullOrWhiteSpace($sa.client_email) -or [string]::IsNullOrWhiteSpace($sa.private_key)) {
        throw "Invalid GCP Service Account JSON (missing client_email or private_key)."
    }

    $effectiveTokenUri = if (-not [string]::IsNullOrWhiteSpace($TokenUri)) {
        $TokenUri
    } elseif ($null -ne $sa.PSObject.Properties["token_uri"] -and -not [string]::IsNullOrWhiteSpace($sa.token_uri)) {
        [string]$sa.token_uri
    } else {
        "https://oauth2.googleapis.com/token"
    }

    $nowEpoch = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $headerJson = '{"alg":"RS256","typ":"JWT"}'
    $claimObj = [ordered]@{
        iss   = [string]$sa.client_email
        scope = $Scope
        aud   = $effectiveTokenUri
        iat   = $nowEpoch
        exp   = $nowEpoch + 3600
    }
    $claimJson = ConvertTo-Json -InputObject $claimObj -Compress

    $headerB64 = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($headerJson))
    $claimB64  = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($claimJson))
    $unsignedJwt = "$headerB64.$claimB64"

    $rsa = [System.Security.Cryptography.RSA]::Create()
    try {
        $rsa.ImportFromPem(([string]$sa.private_key).ToCharArray())
        $sigBytes = $rsa.SignData(
            [System.Text.Encoding]::UTF8.GetBytes($unsignedJwt),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
        )
    }
    finally {
        $rsa.Dispose()
    }

    $jwt = "$unsignedJwt.$(ConvertTo-Base64Url -Bytes $sigBytes)"

    $formBody = @{
        grant_type = "urn:ietf:params:oauth:grant-type:jwt-bearer"
        assertion  = $jwt
    }
    $resp = Invoke-RestMethod -Uri $effectiveTokenUri -Method Post -Body $formBody -ContentType "application/x-www-form-urlencoded" -TimeoutSec $TimeoutSeconds
    if ([string]::IsNullOrWhiteSpace($resp.access_token)) {
        throw "GCP OAuth2 token endpoint did not return an access_token."
    }

    Register-SecretForScrubbing -SecretValue ([string]$resp.access_token)

    $expiresIn = if ($null -ne $resp.PSObject.Properties["expires_in"] -and [int]$resp.expires_in -gt 0) { [int]$resp.expires_in } else { 3600 }
    if ($null -ne $TokenCache) {
        $TokenCache[$cacheKey] = [PSCustomObject]@{
            AccessToken = [string]$resp.access_token
            ExpiresUtc  = [datetime]::UtcNow.AddSeconds($expiresIn)
        }
    }

    return [string]$resp.access_token
}

function Sync-CloudBillingSpend {
    <#
    .SYNOPSIS
        Automatically fetches cross-project monthly spend from Google Cloud Billing via
        Pub/Sub Budget feed (recommended, ~20 min cadence) or BigQuery Billing Export,
        and merges it with real-time session usageMetadata deltas without double-counting.
    #>
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$MonthRecord,
        [Parameter(Mandatory = $true)][string]$MonthKey,
        [Parameter(Mandatory = $true)][string]$SyncMode,
        [Parameter()][string]$ServiceAccountKeyPath = "",
        [Parameter()][string]$PubSubSubscription = "",
        [Parameter()][string]$BigQueryTable = "",
        [Parameter()][string]$OAuthTokenUrl = "https://oauth2.googleapis.com/token",
        [Parameter()][string]$PubSubBaseUrl = "https://pubsub.googleapis.com",
        [Parameter()][string]$BigQueryBaseUrl = "https://bigquery.googleapis.com",
        [Parameter()][hashtable]$TokenCache = $null,
        [Parameter()][System.Collections.Generic.List[object]]$SessionCostEvents = $null,
        [Parameter()][int]$TimeoutSeconds = 30,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $effectiveMode = $SyncMode
    if ($effectiveMode -eq "Auto") {
        if (-not [string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -and -not [string]::IsNullOrWhiteSpace($PubSubSubscription)) {
            $effectiveMode = "PubSubBudget"
        }
        elseif (-not [string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -and -not [string]::IsNullOrWhiteSpace($BigQueryTable)) {
            $effectiveMode = "BigQueryExport"
        }
        else {
            $effectiveMode = "LocalLedgerOnly"
        }
    }

    $cloudSpent = $null
    $cloudTimestampUtc = $null

    if ($effectiveMode -eq "PubSubBudget") {
        if ([string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -or [string]::IsNullOrWhiteSpace($PubSubSubscription)) {
            Write-SorterLog -Message "PubSubBudget sync requested, but GcpServiceAccountKeyPath or GcpBudgetPubSubSubscription is empty. Falling back to local ledger." -Level "WARN" -LogFile $LogFile
        }
        else {
            try {
                $token = Get-GcpAccessTokenFromServiceAccount `
                    -KeyFilePath $ServiceAccountKeyPath `
                    -Scope "https://www.googleapis.com/auth/pubsub" `
                    -TokenUri $OAuthTokenUrl `
                    -TokenCache $TokenCache `
                    -TimeoutSeconds $TimeoutSeconds

                $subPath = $PubSubSubscription.TrimStart('/')
                $pullUri = "$($PubSubBaseUrl.TrimEnd('/'))/v1/${subPath}:pull"
                $headers = @{ Authorization = "Bearer $token" }
                $pullBody = '{"maxMessages":50}'

                $pullResp = Invoke-RestMethod -Uri $pullUri -Method Post -Headers $headers -Body $pullBody -ContentType "application/json" -TimeoutSec $TimeoutSeconds
                if ($null -ne $pullResp -and $null -ne $pullResp.PSObject.Properties["receivedMessages"] -and $null -ne $pullResp.receivedMessages) {
                    $ackIds = [System.Collections.Generic.List[string]]::new()
                    $latestPublishTime = [datetime]::MinValue

                    foreach ($rm in $pullResp.receivedMessages) {
                        if ($null -ne $rm.PSObject.Properties["ackId"] -and -not [string]::IsNullOrWhiteSpace($rm.ackId)) {
                            $ackIds.Add([string]$rm.ackId)
                        }
                        if ($null -eq $rm.message -or [string]::IsNullOrWhiteSpace($rm.message.data)) {
                            continue
                        }

                        $decodedJson = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$rm.message.data))
                        $payload = ConvertFrom-Json -InputObject $decodedJson

                        # Filter to current billing month if costIntervalStart is present
                        if ($null -ne $payload.PSObject.Properties["costIntervalStart"] -and $null -ne $payload.costIntervalStart) {
                            $rawInterval = $payload.costIntervalStart
                            $intervalMonth = if ($rawInterval -is [datetime]) {
                                $rawInterval.ToUniversalTime().ToString("yyyy-MM")
                            }
                            else {
                                $s = [string]$rawInterval
                                if ($s.Length -ge 7) { $s.Substring(0, 7) } else { $s }
                            }
                            if ($intervalMonth -ne $MonthKey) {
                                continue
                            }
                        }

                        $pubTime = [datetime]::UtcNow
                        if ($null -ne $rm.message.PSObject.Properties["publishTime"] -and $null -ne $rm.message.publishTime) {
                            $rawPub = $rm.message.publishTime
                            if ($rawPub -is [datetime]) {
                                $pubTime = $rawPub.ToUniversalTime()
                            }
                            elseif (-not [string]::IsNullOrWhiteSpace([string]$rawPub)) {
                                [void][datetime]::TryParse(
                                    [string]$rawPub,
                                    [System.Globalization.CultureInfo]::InvariantCulture,
                                    [System.Globalization.DateTimeStyles]::AdjustToUniversal,
                                    [ref]$pubTime
                                )
                            }
                        }

                        if ($null -ne $payload.PSObject.Properties["costAmount"] -and $pubTime -ge $latestPublishTime) {
                            $latestPublishTime = $pubTime
                            $cloudSpent = [decimal]$payload.costAmount
                            $cloudTimestampUtc = $pubTime
                        }
                    }

                    # Acknowledge consumed messages so the subscription queue stays clean
                    if ($ackIds.Count -gt 0) {
                        $ackUri = "$($PubSubBaseUrl.TrimEnd('/'))/v1/${subPath}:acknowledge"
                        $ackBody = ConvertTo-Json -InputObject @{ ackIds = $ackIds.ToArray() } -Compress
                        try {
                            [void](Invoke-RestMethod -Uri $ackUri -Method Post -Headers $headers -Body $ackBody -ContentType "application/json" -TimeoutSec $TimeoutSeconds)
                        }
                        catch {
                            Write-SorterLog -Message "Pub/Sub acknowledge warning: $(Protect-SecretText $_.Exception.Message)" -Level "WARN" -LogFile $LogFile
                        }
                    }
                }
            }
            catch {
                Write-SorterLog -Message "Failed to sync Google Cloud Pub/Sub billing spend: $(Protect-SecretText $_.Exception.Message). Using cached ledger." -Level "WARN" -LogFile $LogFile
            }
        }
    }
    elseif ($effectiveMode -eq "BigQueryExport") {
        if ([string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -or [string]::IsNullOrWhiteSpace($BigQueryTable)) {
            Write-SorterLog -Message "BigQueryExport sync requested, but GcpServiceAccountKeyPath or GcpBigQueryBillingTable is empty. Falling back to local ledger." -Level "WARN" -LogFile $LogFile
        }
        else {
            try {
                $token = Get-GcpAccessTokenFromServiceAccount `
                    -KeyFilePath $ServiceAccountKeyPath `
                    -Scope "https://www.googleapis.com/auth/bigquery.readonly" `
                    -TokenUri $OAuthTokenUrl `
                    -TokenCache $TokenCache `
                    -TimeoutSeconds $TimeoutSeconds

                $tableClean = $BigQueryTable.Trim('`', ' ')
                $bqProjectId = ($tableClean -split '\.')[0]
                $invoiceMonth = $MonthKey -replace '-', ''
                $sql = "SELECT COALESCE(SUM(cost), 0) AS gross_cost, COALESCE(SUM((SELECT SUM(c.amount) FROM UNNEST(credits) c)), 0) AS total_credits FROM ``$tableClean`` WHERE invoice.month = '$invoiceMonth'"

                $bqUri = "$($BigQueryBaseUrl.TrimEnd('/'))/bigquery/v2/projects/$bqProjectId/queries"
                $headers = @{ Authorization = "Bearer $token" }
                $bqBody = ConvertTo-Json -InputObject @{
                    query        = $sql
                    useLegacySql = $false
                } -Compress

                $bqResp = Invoke-RestMethod -Uri $bqUri -Method Post -Headers $headers -Body $bqBody -ContentType "application/json" -TimeoutSec $TimeoutSeconds
                if ($null -ne $bqResp -and $null -ne $bqResp.PSObject.Properties["rows"] -and $bqResp.rows.Count -gt 0) {
                    $rawGross = $bqResp.rows[0].f[0].v
                    if ($null -ne $rawGross -and -not [string]::IsNullOrWhiteSpace([string]$rawGross)) {
                        $cloudSpent = [decimal]::Parse([string]$rawGross, [System.Globalization.CultureInfo]::InvariantCulture)
                        $cloudTimestampUtc = [datetime]::UtcNow
                    }
                }
            }
            catch {
                Write-SorterLog -Message "Failed to sync Google Cloud BigQuery billing spend: $(Protect-SecretText $_.Exception.Message). Using cached ledger." -Level "WARN" -LogFile $LogFile
            }
        }
    }

    if ($null -ne $cloudSpent) {
        $MonthRecord["CloudReportedSpentUsd"] = [double][Math]::Round($cloudSpent, 6)
        $MonthRecord["CloudReportedAtUtc"]    = $cloudTimestampUtc.ToString("o")
        $MonthRecord["CloudSyncSource"]       = $effectiveMode
        Write-SorterLog -Message "Synced Google Cloud Billing spend ($effectiveMode) for ${MonthKey}: `$$([Math]::Round($cloudSpent, 4)) USD across all projects." -Level "INFO" -LogFile $LogFile
    }

    # Combine CloudReportedSpentUsd + live session events AFTER CloudReportedAtUtc without double-counting
    [decimal]$postReportDelta = 0
    $cutoffUtc = [datetime]::MinValue
    if (-not [string]::IsNullOrWhiteSpace([string]$MonthRecord["CloudReportedAtUtc"])) {
        [void][datetime]::TryParse(
            [string]$MonthRecord["CloudReportedAtUtc"],
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AdjustToUniversal,
            [ref]$cutoffUtc
        )
    }

    if ($null -ne $SessionCostEvents) {
        foreach ($ev in $SessionCostEvents) {
            if ($ev.TimestampUtc -gt $cutoffUtc) {
                $postReportDelta += [decimal]$ev.CostUsd
            }
        }
    }

    [decimal]$cloudBasedTotal = [decimal]$MonthRecord["CloudReportedSpentUsd"] + $postReportDelta
    [decimal]$localBasedTotal = [decimal]$MonthRecord["LocalTrackedSpentUsd"]
    [decimal]$prevEffective   = [decimal]$MonthRecord["EffectiveSpentUsd"]
    [decimal]$effectiveTotal  = [Math]::Max($prevEffective, [Math]::Max($cloudBasedTotal, $localBasedTotal))
    $MonthRecord["EffectiveSpentUsd"] = [double][Math]::Round($effectiveTotal, 6)
    $MonthRecord["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")

    return $effectiveTotal
}

#endregion Budget Ledger & Automatic Google Cloud Billing Sync

#region AI Vision Clients (Gemini 4 Hydrogen + LlamaCpp / Ollama / OpenAICompatible)

function Build-TaggingPrompt {
    param(
        [Parameter(Mandatory = $true)][string]$Lang,
        [Parameter(Mandatory = $true)][int]$TargetTotalTags,
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$ExistingPhotoTags = @(),
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$TopVocabularyTags = @(),
        [Parameter()][bool]$OnlyVocabulary = $false
    )

    $existingList = @($ExistingPhotoTags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $vocabList    = @($TopVocabularyTags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })

    $langLabel = switch ($Lang.ToLowerInvariant()) {
        "pl" { "Polish (język polski, lowercase, proper Polish diacritics)" }
        "en" { "English (lowercase)" }
        "de" { "German (Deutsch, lowercase)" }
        default { "$Lang (lowercase)" }
    }

    $neededCount = [Math]::Max(1, $TargetTotalTags - $existingList.Count)
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("Look carefully at this photograph. First write a brief, factual 1-sentence visual description of what is literally visible in the image (""scene""), and THEN list between 3 and $neededCount concise, concrete, searchable tags (""tags"") strictly grounded in what you actually see.")
    [void]$sb.AppendLine("Strict rules:")
    [void]$sb.AppendLine("- Language: $langLabel.")
    [void]$sb.AppendLine("- Output ONLY valid JSON in the exact format: {""scene"": ""krótki opis"", ""tags"": [""tag1"", ""tag2""]}")
    [void]$sb.AppendLine("- ONLY tag objects, subjects, places, or lighting that are UNAMBIGUOUSLY visible in the image. Returning 3-5 accurate tags is MUCH better than padding to $neededCount with guesses.")
    [void]$sb.AppendLine("- NEVER guess or invent personal names (e.g. first/last names). NEVER tag living people or portraits when the image shows a sculpture, bas-relief (płaskorzeźba), statue, painting, or monument — tag it as art/sculpture/architecture instead.")
    [void]$sb.AppendLine("- Each tag must be 1 to 3 words, lowercase, no hashtags (#), no generic filler like 'photo', 'image', 'picture', 'zdjęcie', 'fotografia'.")
    [void]$sb.AppendLine("- Do not output near-duplicates or morphological variants of the same concept (e.g. do not include both 'wewnątrz' and 'wnętrze').")
    if ($OnlyVocabulary) {
        [void]$sb.AppendLine("- STRICT VOCABULARY MODE: You MUST ONLY choose tags from the Existing Library Vocabulary list below that accurately match the image.")
    }
    else {
        [void]$sb.AppendLine("- Reuse a tag from the Existing Library Vocabulary below ONLY if that exact concept is clearly visible in this photo. NEVER force an unrelated vocabulary tag onto the photo.")
    }
    if ($existingList.Count -gt 0) {
        [void]$sb.AppendLine("- This photo ALREADY has these tags (do NOT repeat them): $($existingList -join ', '). Provide up to $neededCount NEW complementary tags describing other clearly visible elements of the scene.")
    }
    if ($vocabList.Count -gt 0) {
        [void]$sb.AppendLine("Existing Library Vocabulary (use ONLY if directly applicable to this photo):")
        [void]$sb.AppendLine(($vocabList -join ", "))
    }

    return $sb.ToString()
}

function Parse-TagsFromModelResponseText {
    param([AllowEmptyString()][string]$RawText)

    $tags = [System.Collections.Generic.List[string]]::new()
    if ([string]::IsNullOrWhiteSpace($RawText)) {
        return @()
    }

    $text = $RawText.Trim()
    # Strip optional markdown code fences
    if ($text -match '(?s)```(?:json)?\s*(\{.*?\})\s*```') {
        $text = $Matches[1]
    }
    elseif ($text -match '(?s)(\{.*"tags".*\})') {
        $text = $Matches[1]
    }

    try {
        $parsed = ConvertFrom-Json -InputObject $text
        if ($null -ne $parsed -and $null -ne $parsed.PSObject.Properties["tags"] -and $null -ne $parsed.tags) {
            foreach ($item in $parsed.tags) {
                $clean = Format-CleanTag -RawTag ([string]$item)
                if ($clean) { $tags.Add($clean) }
            }
            return $tags.ToArray()
        }
    }
    catch {
        # Fallback: parse comma/newline separated list if model ignored JSON mode
        foreach ($part in ($RawText -split '[,;\r\n]+')) {
            $clean = Format-CleanTag -RawTag $part
            if ($clean) { $tags.Add($clean) }
        }
    }

    return $tags.ToArray()
}

function Invoke-GeminiVisionTagging {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$ThinkingLevel,
        [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter(Mandatory = $true)][string]$MimeType,
        [Parameter()][int]$TimeoutSeconds = 120
    )

    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1beta/models/${ModelName}:generateContent"
    $headers = @{
        "x-goog-api-key" = $ApiKey
        "Content-Type"   = "application/json"
    }

    $genConfig = [ordered]@{
        temperature      = 0.1
        maxOutputTokens  = 512
        responseMimeType = "application/json"
        responseSchema   = [ordered]@{
            type       = "OBJECT"
            properties = [ordered]@{
                scene = [ordered]@{ type = "STRING" }
                tags  = [ordered]@{
                    type  = "ARRAY"
                    items = [ordered]@{ type = "STRING" }
                }
            }
            required   = @("scene", "tags")
        }
    }

    # Gemini 4 (Hydrogen/Neon/Carbon) supports thinkingLevel: low/medium/high/xhigh (never minimal)
    if ($ModelName -like "*gemini-4*" -or $ModelName -like "*gemini-3*") {
        $genConfig["thinkingConfig"] = [ordered]@{
            thinkingLevel = $ThinkingLevel.ToLowerInvariant()
        }
    }

    $bodyObj = [ordered]@{
        contents         = @(
            [ordered]@{
                role  = "user"
                parts = @(
                    [ordered]@{ text = $PromptText },
                    [ordered]@{
                        inlineData = [ordered]@{
                            mimeType = $MimeType
                            data     = $ImageBase64
                        }
                    }
                )
            }
        )
        generationConfig = $genConfig
    }

    $bodyJson = ConvertTo-Json -InputObject $bodyObj -Depth 10 -Compress
    $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $bodyJson -TimeoutSec $TimeoutSeconds

    $rawText = ""
    if ($null -ne $resp.candidates -and $resp.candidates.Count -gt 0) {
        $parts = $resp.candidates[0].content.parts
        if ($null -ne $parts) {
            foreach ($p in $parts) {
                if ($null -ne $p.PSObject.Properties["text"] -and -not [string]::IsNullOrWhiteSpace([string]$p.text)) {
                    $rawText += [string]$p.text
                }
            }
        }
    }

    $promptTokens     = [long]0
    $cachedTokens     = [long]0
    $candidatesTokens = [long]0
    $thoughtsTokens   = [long]0

    if ($null -ne $resp.PSObject.Properties["usageMetadata"] -and $null -ne $resp.usageMetadata) {
        $u = $resp.usageMetadata
        if ($null -ne $u.PSObject.Properties["promptTokenCount"] -and $null -ne $u.promptTokenCount) {
            $promptTokens = [long]$u.promptTokenCount
        }
        if ($null -ne $u.PSObject.Properties["cachedContentTokenCount"] -and $null -ne $u.cachedContentTokenCount) {
            $cachedTokens = [long]$u.cachedContentTokenCount
        }
        if ($null -ne $u.PSObject.Properties["candidatesTokenCount"] -and $null -ne $u.candidatesTokenCount) {
            $candidatesTokens = [long]$u.candidatesTokenCount
        }
        if ($null -ne $u.PSObject.Properties["thoughtsTokenCount"] -and $null -ne $u.thoughtsTokenCount) {
            $thoughtsTokens = [long]$u.thoughtsTokenCount
        }
    }

    return [PSCustomObject]@{
        Tags             = @(Parse-TagsFromModelResponseText -RawText $rawText)
        PromptTokens     = $promptTokens
        CachedTokens     = $cachedTokens
        CandidatesTokens = $candidatesTokens
        ThoughtsTokens   = $thoughtsTokens
        ProviderLabel    = "Gemini:$ModelName"
    }
}

function Invoke-LocalVisionTagging {
    param(
        [Parameter(Mandatory = $true)][string]$ProviderType,
        [Parameter(Mandatory = $true)][string]$Endpoint,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter(Mandatory = $true)][string]$MimeType,
        [Parameter()][string]$ApiKey = "",
        [Parameter()][int]$TimeoutSeconds = 120
    )

    $base = $Endpoint.TrimEnd('/')
    $headers = @{ "Content-Type" = "application/json" }
    if (-not [string]::IsNullOrWhiteSpace($ApiKey)) {
        $headers["Authorization"] = "Bearer $ApiKey"
    }

    if ($ProviderType -eq "Ollama") {
        $uri = "$base/api/chat"
        $bodyObj = [ordered]@{
            model    = $ModelName
            stream   = $false
            format   = "json"
            options  = @{ temperature = 0.1 }
            messages = @(
                [ordered]@{
                    role    = "user"
                    content = $PromptText
                    images  = @($ImageBase64)
                }
            )
        }
        $bodyJson = ConvertTo-Json -InputObject $bodyObj -Depth 8 -Compress
        $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $bodyJson -TimeoutSec $TimeoutSeconds
        $rawText = if ($null -ne $resp.message -and $null -ne $resp.message.content) { [string]$resp.message.content } else { "" }
        return [PSCustomObject]@{
            Tags          = @(Parse-TagsFromModelResponseText -RawText $rawText)
            ProviderLabel = "Ollama:$ModelName"
        }
    }
    else {
        # LlamaCpp (llama-server) & OpenAICompatible -> /v1/chat/completions
        $uri = "$base/v1/chat/completions"
        $dataUri = "data:$MimeType;base64,$ImageBase64"
        $bodyObj = [ordered]@{
            model           = $ModelName
            temperature     = 0.1
            max_tokens      = 320
            response_format = @{ type = "json_object" }
            messages        = @(
                [ordered]@{
                    role    = "user"
                    content = @(
                        [ordered]@{ type = "text"; text = $PromptText },
                        [ordered]@{
                            type      = "image_url"
                            image_url = [ordered]@{ url = $dataUri }
                        }
                    )
                }
            )
        }
        $bodyJson = ConvertTo-Json -InputObject $bodyObj -Depth 10 -Compress
        $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $bodyJson -TimeoutSec $TimeoutSeconds
        $rawText = ""
        if ($null -ne $resp.choices -and $resp.choices.Count -gt 0 -and $null -ne $resp.choices[0].message) {
            $rawText = [string]$resp.choices[0].message.content
        }
        $reportedModel = $ModelName
        if ($null -ne $resp.PSObject.Properties["model"] -and -not [string]::IsNullOrWhiteSpace([string]$resp.model)) {
            $reportedModel = [System.IO.Path]::GetFileName([string]$resp.model)
        }
        return [PSCustomObject]@{
            Tags          = @(Parse-TagsFromModelResponseText -RawText $rawText)
            ProviderLabel = "${ProviderType}:$reportedModel"
        }
    }
}

#endregion AI Vision Clients

#region ExifTool Batch Reading & Persistent -stay_open Writing

function Get-BatchExistingPhotoTags {
    <#
    .SYNOPSIS
        Reads existing XMP-dc:Subject, IPTC:Keywords, EXIF:XPKeywords, XMP-lr:HierarchicalSubject,
        XMP-digiKam:TagsList, XMP-mwg-rs:RegionName, and XMP-iptcExt:PersonInImage in batch using ExifTool
        for both media files and their associated .xmp sidecars, separating protected people/person-name
        tags from regular thematic tags.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$ExifToolBinary,
        [Parameter(Mandatory = $true)][string[]]$TargetPaths
    )

    $tagMap = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $TargetPaths -or $TargetPaths.Count -eq 0) {
        return $tagMap
    }

    $extractList = {
        param([object]$val, [bool]$splitSemicolons)
        $out = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $val) { return $out }
        if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) {
            foreach ($v in $val) {
                $s = ([string]$v).Trim()
                if (-not [string]::IsNullOrWhiteSpace($s)) { $out.Add($s) }
            }
        }
        else {
            $rawStr = ([string]$val).Trim()
            if (-not [string]::IsNullOrWhiteSpace($rawStr)) {
                if ($splitSemicolons) {
                    foreach ($part in ($rawStr -split '[;,]+')) {
                        $s = $part.Trim()
                        if (-not [string]::IsNullOrWhiteSpace($s)) { $out.Add($s) }
                    }
                }
                else {
                    $out.Add($rawStr)
                }
            }
        }
        return $out
    }

    # Process in chunks using an argfile so command-line length limits are never hit
    $chunkSize = 400
    for ($offset = 0; $offset -lt $TargetPaths.Count; $offset += $chunkSize) {
        $end = [Math]::Min($TargetPaths.Count - 1, $offset + $chunkSize - 1)
        $chunk = @($TargetPaths[$offset..$end])

        $argFile = [System.IO.Path]::GetTempFileName()
        try {
            $argLines = [System.Collections.Generic.List[string]]::new()
            $argLines.Add("-q")
            $argLines.Add("-q")
            $argLines.Add("-j")
            $argLines.Add("-charset")
            $argLines.Add("filename=UTF8")
            $argLines.Add("-charset")
            $argLines.Add("iptc=UTF8")
            $argLines.Add("-XMP-dc:Subject")
            $argLines.Add("-IPTC:Keywords")
            $argLines.Add("-EXIF:XPKeywords")
            $argLines.Add("-XMP-lr:HierarchicalSubject")
            $argLines.Add("-XMP-digiKam:TagsList")
            $argLines.Add("-XMP-mwg-rs:RegionName")
            $argLines.Add("-XMP-iptcExt:PersonInImage")
            foreach ($p in $chunk) {
                $argLines.Add($p)
            }
            [System.IO.File]::WriteAllLines($argFile, $argLines, [System.Text.UTF8Encoding]::new($false))

            $prevEncoding = [Console]::OutputEncoding
            $prevEap = $ErrorActionPreference
            $rawOut = $null
            try {
                $ErrorActionPreference = "Continue"
                [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
                $rawOut = & $ExifToolBinary -@ $argFile 2>$null
            }
            finally {
                [Console]::OutputEncoding = $prevEncoding
                $ErrorActionPreference = $prevEap
            }

            if ($null -ne $rawOut) {
                $jsonText = ($rawOut -join [Environment]::NewLine).Trim()
                if (-not [string]::IsNullOrWhiteSpace($jsonText) -and $jsonText.StartsWith("[")) {
                    $items = ConvertFrom-Json -InputObject $jsonText
                    foreach ($item in $items) {
                        if ($null -eq $item -or $null -eq $item.PSObject.Properties["SourceFile"]) { continue }
                        $norm = Get-NormalizedPath -Path ([string]$item.SourceFile)

                        $detectedPeople     = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        $protectedHierList  = [System.Collections.Generic.List[string]]::new()
                        $seenHier           = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        $protectedFlatList  = [System.Collections.Generic.List[string]]::new()
                        $seenProtFlat       = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        $normalList         = [System.Collections.Generic.List[string]]::new()
                        $seenNormal         = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

                        # 1. Explicit face/person metadata fields
                        foreach ($personProp in @("RegionName", "PersonInImage")) {
                            if ($null -eq $item.PSObject.Properties[$personProp]) { continue }
                            $vals = & $extractList $item.$personProp $false
                            foreach ($pv in $vals) {
                                [void]$detectedPeople.Add($pv)
                                [void]$detectedPeople.Add((Get-TagFoldKey -CleanTag $pv.ToLowerInvariant()))
                            }
                        }

                        # 2. Hierarchical subject / digiKam TagsList
                        foreach ($hierProp in @("HierarchicalSubject", "TagsList")) {
                            if ($null -eq $item.PSObject.Properties[$hierProp]) { continue }
                            $vals = & $extractList $item.$hierProp $false
                            foreach ($hv in $vals) {
                                if ((Test-IsHierarchicalPeopleTag -Tag $hv) -or (Test-IsPeopleRootTag -Tag $hv)) {
                                    if ($seenHier.Add($hv)) { $protectedHierList.Add($hv) }
                                    foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $hv)) {
                                        [void]$detectedPeople.Add($pn)
                                        [void]$detectedPeople.Add((Get-TagFoldKey -CleanTag $pn.ToLowerInvariant()))
                                    }
                                }
                            }
                        }

                        # 3. Flat keyword fields (Subject, Keywords, XPKeywords)
                        foreach ($propName in @("Subject", "Keywords", "XPKeywords")) {
                            if ($null -eq $item.PSObject.Properties[$propName]) { continue }
                            $vals = & $extractList $item.$propName ($propName -eq "XPKeywords")
                            foreach ($rawPiece in $vals) {
                                if (Test-IsHierarchicalPeopleTag -Tag $rawPiece) {
                                    if ($seenHier.Add($rawPiece)) { $protectedHierList.Add($rawPiece) }
                                    foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $rawPiece)) {
                                        [void]$detectedPeople.Add($pn)
                                        [void]$detectedPeople.Add((Get-TagFoldKey -CleanTag $pn.ToLowerInvariant()))
                                    }
                                    continue
                                }

                                $fold = Get-TagFoldKey -CleanTag $rawPiece.ToLowerInvariant()
                                if ((Test-IsPeopleRootTag -Tag $rawPiece) -or $detectedPeople.Contains($rawPiece) -or $detectedPeople.Contains($fold)) {
                                    if ($seenProtFlat.Add($rawPiece)) { $protectedFlatList.Add($rawPiece) }
                                    continue
                                }

                                $clean = Format-CleanTag -RawTag $rawPiece
                                if ($clean -and $seenNormal.Add($clean)) {
                                    $normalList.Add($clean)
                                }
                            }
                        }

                        $tagMap[$norm] = [PSCustomObject]@{
                            NormalTags                = @($normalList.ToArray())
                            ProtectedFlatTags         = @($protectedFlatList.ToArray())
                            ProtectedHierarchicalTags = @($protectedHierList.ToArray())
                            DetectedPeopleNames       = @($detectedPeople | Sort-Object)
                        }
                    }
                }
            }
        }
        finally {
            if (Test-Path -LiteralPath $argFile -PathType Leaf) {
                Remove-Item -LiteralPath $argFile -Force -WhatIf:$false -ErrorAction SilentlyContinue
            }
        }
    }

    return $tagMap
}

function Start-ExifToolStayOpenSession {
    param([Parameter(Mandatory = $true)][string]$ExifToolBinary)

    $psi = [System.Diagnostics.ProcessStartInfo]::new()
    $psi.FileName = $ExifToolBinary
    $psi.ArgumentList.Add("-stay_open")
    $psi.ArgumentList.Add("True")
    $psi.ArgumentList.Add("-@")
    $psi.ArgumentList.Add("-")
    $psi.UseShellExecute = $false
    $psi.RedirectStandardInput = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardInputEncoding = [System.Text.UTF8Encoding]::new($false)
    $psi.StandardOutputEncoding = [System.Text.UTF8Encoding]::new($false)
    $psi.CreateNoWindow = $true

    $proc = [System.Diagnostics.Process]::Start($psi)
    # Drain StandardError continuously so ExifTool warnings cannot fill the OS pipe buffer
    # (4 KB on Windows) and deadlock -stay_open before {readyN} is written to StandardOutput.
    $stderrDrainTask = $proc.StandardError.BaseStream.CopyToAsync([System.IO.Stream]::Null)
    return [PSCustomObject]@{
        Process         = $proc
        StderrDrainTask = $stderrDrainTask
        CommandSeq      = 0
    }
}

function Invoke-ExifToolStayOpenCommand {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string[]]$Arguments,
        [Parameter()][int]$TimeoutSeconds = 60
    )

    if ($null -eq $Session -or $null -eq $Session.Process -or $Session.Process.HasExited) {
        throw "ExifTool stay_open process is not running."
    }

    $Session.CommandSeq++
    $seq = $Session.CommandSeq
    $sentinel = "{ready$seq}"

    foreach ($arg in $Arguments) {
        $Session.Process.StandardInput.WriteLine($arg)
    }
    $Session.Process.StandardInput.WriteLine("-execute$seq")
    $Session.Process.StandardInput.Flush()

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $timeoutMs = [Math]::Max(5000, $TimeoutSeconds * 1000)
    $outputLines = [System.Collections.Generic.List[string]]::new()

    while ($true) {
        $remainingMs = $timeoutMs - [int]$stopwatch.ElapsedMilliseconds
        if ($remainingMs -le 0) {
            throw "ExifTool stay_open command timed out after ${TimeoutSeconds}s (seq=$seq)."
        }

        $readTask = $Session.Process.StandardOutput.ReadLineAsync()
        if (-not $readTask.Wait($remainingMs)) {
            throw "ExifTool stay_open command timed out after ${TimeoutSeconds}s (seq=$seq)."
        }

        $line = $readTask.GetAwaiter().GetResult()
        if ($null -eq $line) {
            throw "ExifTool stay_open process terminated unexpectedly."
        }
        if ($line.Trim() -eq $sentinel) {
            break
        }
        $outputLines.Add($line)
    }

    return ($outputLines -join [Environment]::NewLine)
}

function Stop-ExifToolStayOpenSession {
    param([AllowNull()][PSCustomObject]$Session)
    if ($null -eq $Session -or $null -eq $Session.Process) { return }
    try {
        if (-not $Session.Process.HasExited) {
            $Session.Process.StandardInput.WriteLine("-stay_open")
            $Session.Process.StandardInput.WriteLine("False")
            $Session.Process.StandardInput.Flush()
            [void]$Session.Process.WaitForExit(5000)
        }
    }
    catch {
        # Best effort shutdown
    }
    finally {
        try {
            if (-not $Session.Process.HasExited) { $Session.Process.Kill() }
        } catch {}
        if ($null -ne $Session.PSObject.Properties["StderrDrainTask"] -and $null -ne $Session.StderrDrainTask) {
            try { [void]$Session.StderrDrainTask.Wait(1000) } catch {}
        }
        $Session.Process.Dispose()
    }
}

function Resolve-RawSidecarXmpPaths {
    <#
    .SYNOPSIS
        Resolves the sidecar XMP path(s) for a native RAW file (.orf, .arw, .cr2, .cr3, .nef, etc.).
        - BaseName: "<BaseName>.xmp" (required by ON1 Photo RAW & Lightroom)
        - FullName: "<FullName>.xmp" (e.g. "photo.orf.xmp", used by digiKam/darktable/Immich)
        - Both:     writes both "<BaseName>.xmp" and "<FullName>.xmp"
        - Auto (default): always writes "<BaseName>.xmp" (for ON1/Lightroom compatibility), AND
                          also updates "<FullName>.xmp" if it already exists on disk so neither app drifts.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$RawFilePath,
        [Parameter()][string]$NamingMode = "Auto"
    )

    $dir     = Split-Path -Path $RawFilePath -Parent
    $stem    = [System.IO.Path]::GetFileNameWithoutExtension($RawFilePath)
    $fullXmp = Get-NormalizedPath -Path ($RawFilePath + ".xmp")
    $stemXmp = Get-NormalizedPath -Path (Join-Path -Path $dir -ChildPath ($stem + ".xmp"))

    switch ($NamingMode) {
        "FullName" { return @($fullXmp) }
        "BaseName" { return @($stemXmp) }
        "Both"     { return @($stemXmp, $fullXmp) }
        default {
            $paths = [System.Collections.Generic.List[string]]::new()
            $paths.Add($stemXmp)
            if ((Test-Path -LiteralPath $fullXmp -PathType Leaf) -and -not $paths.Contains($fullXmp)) {
                $paths.Add($fullXmp)
            }
            return $paths.ToArray()
        }
    }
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

    # Combine protected people tags (preserved verbatim) + AI thematic tags without duplicates
    $allFlatTags = [System.Collections.Generic.List[string]]::new()
    $seenFlat    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($pt in @($ProtectedFlatTags)) {
        if (-not [string]::IsNullOrWhiteSpace($pt) -and $seenFlat.Add($pt)) {
            $allFlatTags.Add($pt)
        }
    }
    foreach ($t in @($Tags)) {
        if (-not [string]::IsNullOrWhiteSpace($t) -and $seenFlat.Add($t)) {
            $allFlatTags.Add($t)
        }
    }

    $allHierTags = [System.Collections.Generic.List[string]]::new()
    $seenHier    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ht in @($ProtectedHierarchicalTags)) {
        if (-not [string]::IsNullOrWhiteSpace($ht) -and $seenHier.Add($ht)) {
            $allHierTags.Add($ht)
        }
    }
    foreach ($t in @($Tags)) {
        if (-not [string]::IsNullOrWhiteSpace($t) -and $seenHier.Add($t)) {
            $allHierTags.Add($t)
        }
    }

    $extLower = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    # Per Adobe DNG spec & ON1 Photo RAW / Lightroom behavior, .dng stores XMP/IPTC metadata embedded inside the file.
    $useSidecar = ($IsRawFile -and $RawWriteMode -eq "SidecarXmp" -and $extLower -ne ".dng")

    if ($useSidecar) {
        $xmpPaths = @(Resolve-RawSidecarXmpPaths -RawFilePath $FilePath -NamingMode $RawSidecarNaming)
        foreach ($xmpPath in $xmpPaths) {
            $args = [System.Collections.Generic.List[string]]::new()
            $args.Add("-charset")
            $args.Add("filename=UTF8")
            $args.Add("-charset")
            $args.Add("iptc=UTF8")
            $args.Add("-codedcharacterset=utf8")
            $args.Add("-overwrite_original")
            if ($PreserveModifyDate) { $args.Add("-P") }
            $args.Add("-XMP-dc:Subject=")
            $args.Add("-XMP-lr:HierarchicalSubject=")
            foreach ($t in $allFlatTags) {
                $args.Add("-XMP-dc:Subject=$t")
            }
            foreach ($ht in $allHierTags) {
                $args.Add("-XMP-lr:HierarchicalSubject=$ht")
            }
            $args.Add($xmpPath)
            [void](Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray())
        }

        return [PSCustomObject]@{
            ModifiedPath = $xmpPaths[0]
            IsSidecar    = $true
        }
    }
    else {
        $args = [System.Collections.Generic.List[string]]::new()
        $args.Add("-charset")
        $args.Add("filename=UTF8")
        $args.Add("-charset")
        $args.Add("iptc=UTF8")
        $args.Add("-codedcharacterset=utf8")
        $args.Add("-overwrite_original")
        if ($PreserveModifyDate) { $args.Add("-P") }
        $args.Add("-XMP-dc:Subject=")
        $args.Add("-IPTC:Keywords=")
        $args.Add("-EXIF:XPKeywords=")
        $args.Add("-XMP-lr:HierarchicalSubject=")
        foreach ($t in $allFlatTags) {
            $args.Add("-XMP-dc:Subject=$t")
            $args.Add("-IPTC:Keywords=$t")
        }
        foreach ($ht in $allHierTags) {
            $args.Add("-XMP-lr:HierarchicalSubject=$ht")
        }
        $args.Add("-EXIF:XPKeywords=$($allFlatTags -join ';')")
        $args.Add($FilePath)

        [void](Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments $args.ToArray())
        return [PSCustomObject]@{
            ModifiedPath = (Get-NormalizedPath -Path $FilePath)
            IsSidecar    = $false
        }
    }
}

#endregion ExifTool Batch Reading & Persistent -stay_open Writing

#region Logical PhotoUnit Grouping (JPG + RAW Pairing)

function Group-MediaPhotoUnits {
    <#
    .SYNOPSIS
        Groups raster (JPG/PNG/HEIC/WebP/TIFF) and RAW files in the same directory into logical
        PhotoUnits so JPG + RAW pairs share a single AI call and receive identical tags.
        Step 1: Exact Directory + BaseName pairing.
        Step 2: Safe PerceptualHash fallback for unpaired same-second burst files (YYYY-MM-DD_HHMMSS_*).
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.IO.FileInfo[]]$Files,
        [Parameter()][System.Collections.IDictionary]$Database = $null
    )

    $unitsByKey = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($f in $Files) {
        $normDir = Get-NormalizedPath -Path $f.DirectoryName
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        $ext = $f.Extension.ToLowerInvariant()
        $key = "$normDir|$stem"

        if (-not $unitsByKey.ContainsKey($key)) {
            $unitsByKey[$key] = [PSCustomObject]@{
                UnitKey     = $key
                Directory   = $normDir
                BaseName    = $stem
                RasterFiles = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
                RawFiles    = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
            }
        }

        if ($ext -in $script:RawExtensions) {
            $unitsByKey[$key].RawFiles.Add($f)
        }
        else {
            $unitsByKey[$key].RasterFiles.Add($f)
        }
    }

    # Step 2: Check unpaired same-second sorted files (YYYY-MM-DD_HHMMSS_XXX) in the same directory
    $unpairedRawUnits    = @($unitsByKey.Values | Where-Object { $_.RawFiles.Count -gt 0 -and $_.RasterFiles.Count -eq 0 })
    $unpairedRasterUnits = @($unitsByKey.Values | Where-Object { $_.RasterFiles.Count -gt 0 -and $_.RawFiles.Count -eq 0 })

    if ($unpairedRawUnits.Count -gt 0 -and $unpairedRasterUnits.Count -gt 0) {
        $pHashCache = @{}
        $rasterByDirTs = @{}
        foreach ($ru in $unpairedRasterUnits) {
            if ($ru.BaseName -match '^(\d{4}-\d{2}-\d{2}_\d{6})_') {
                $tsKey = "$($ru.Directory)|$($Matches[1])"
                if (-not $rasterByDirTs.ContainsKey($tsKey)) {
                    $rasterByDirTs[$tsKey] = [System.Collections.Generic.List[object]]::new()
                }
                $rasterByDirTs[$tsKey].Add($ru)
            }
        }

        $mergedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($rawU in $unpairedRawUnits) {
            if ($rawU.BaseName -match '^(\d{4}-\d{2}-\d{2}_\d{6})_') {
                $tsKey = "$($rawU.Directory)|$($Matches[1])"
                if (-not $rasterByDirTs.ContainsKey($tsKey)) { continue }

                $rawFile = $rawU.RawFiles[0]
                $rawPHash = Get-CachedImagePerceptualHash -FilePath $rawFile.FullName -PerceptualCache $pHashCache -Database $Database -FileItem $rawFile
                if ([string]::IsNullOrWhiteSpace($rawPHash)) { continue }

                foreach ($candRasterUnit in $rasterByDirTs[$tsKey]) {
                    if ($candRasterUnit.RawFiles.Count -gt 0) { continue }
                    $jpgFile = $candRasterUnit.RasterFiles[0]
                    $jpgPHash = Get-CachedImagePerceptualHash -FilePath $jpgFile.FullName -PerceptualCache $pHashCache -Database $Database -FileItem $jpgFile
                    if ([string]::IsNullOrWhiteSpace($jpgPHash)) { continue }

                    $dist = Get-PerceptualHashDistance -HashA $rawPHash -HashB $jpgPHash
                    if ($dist -le 4) {
                        foreach ($rf in $rawU.RawFiles) {
                            $candRasterUnit.RawFiles.Add($rf)
                        }
                        [void]$mergedKeys.Add($rawU.UnitKey)
                        break
                    }
                }
            }
        }

        foreach ($mk in $mergedKeys) {
            [void]$unitsByKey.Remove($mk)
        }
    }

    return @($unitsByKey.Values | Sort-Object -Property Directory, BaseName)
}

#endregion Logical PhotoUnit Grouping

#region Main Execution

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $runTimestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $LogPath = Join-Path -Path $scriptRoot -ChildPath "TagMediaPhotos_$runTimestamp.log"
}

$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
    New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null
}
if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) {
    New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null
}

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

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_db.json"
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

if ([string]::IsNullOrWhiteSpace($TagsDictionaryPath)) {
    $TagsDictionaryPath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_tags.json"
}
else {
    $TagsDictionaryPath = Get-NormalizedPath -Path $TagsDictionaryPath
}

if ([string]::IsNullOrWhiteSpace($BudgetLedgerPath)) {
    $BudgetLedgerPath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_budget.json"
}
else {
    $BudgetLedgerPath = Get-NormalizedPath -Path $BudgetLedgerPath
}

$geminiApiKey = if (-not [string]::IsNullOrWhiteSpace($ApiKeyEnvVar)) { [Environment]::GetEnvironmentVariable($ApiKeyEnvVar) } else { "" }
$localApiKey  = if (-not [string]::IsNullOrWhiteSpace($LocalApiKeyEnvVar)) { [Environment]::GetEnvironmentVariable($LocalApiKeyEnvVar) } else { "" }
Register-SecretForScrubbing -SecretValue $geminiApiKey
Register-SecretForScrubbing -SecretValue $localApiKey

$effectiveNasModel = if (-not [string]::IsNullOrWhiteSpace($NasFallbackModel)) { $NasFallbackModel } else { $LocalGpuModel }
$cloudBudgetCapUsd = [Math]::Round($MonthlyCloudBudgetUsd * ([decimal]$CloudBudgetThresholdPercent / 100.0), 4)
$currentMonthKey   = [datetime]::UtcNow.ToString("yyyy-MM")

Write-SorterLog -Message "Starting Tag-MediaPhotos (Path='$resolvedPath', RoutingMode=$RoutingMode, CloudModel=$CloudModel, Thinking=$GeminiThinkingLevel, BudgetCap=`$$cloudBudgetCapUsd/$MonthlyCloudBudgetUsd, Local=$LocalProvider@$LocalGpuEndpoint, Lang=$Language, MaxTags=$MaxTags, ExistingTagMode=$ExistingTagMode, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath

$sorterDb = if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath
}
else {
    New-EmptySorterDatabase
}

$tagDictionary = Import-TagDictionary -DictPath $TagsDictionaryPath -Lang $Language -LogFile $LogPath
$budgetLedger  = Import-BudgetLedger -LedgerPath $BudgetLedgerPath -BudgetUsd $MonthlyCloudBudgetUsd -ThresholdPct $CloudBudgetThresholdPercent -LogFile $LogPath
$monthBudget   = Get-OrCreateMonthBudgetRecord -Ledger $budgetLedger -MonthKey $currentMonthKey

if ($SyncMonthSpentUsd -ge 0) {
    $monthBudget["CloudReportedSpentUsd"] = [double][Math]::Round($SyncMonthSpentUsd, 6)
    $monthBudget["CloudReportedAtUtc"]    = [datetime]::UtcNow.ToString("o")
    $monthBudget["CloudSyncSource"]       = "ManualSyncParam"
    if ([decimal]$monthBudget["EffectiveSpentUsd"] -lt $SyncMonthSpentUsd) {
        $monthBudget["EffectiveSpentUsd"] = [double][Math]::Round($SyncMonthSpentUsd, 6)
    }
}

$gcpTokenCache     = @{}
$sessionCostEvents = [System.Collections.Generic.List[object]]::new()
$lastCloudSyncUtc  = [datetime]::UtcNow

if ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly")) {
    [void](Sync-CloudBillingSpend `
        -MonthRecord $monthBudget `
        -MonthKey $currentMonthKey `
        -SyncMode $CloudSpendSyncMode `
        -ServiceAccountKeyPath $GcpServiceAccountKeyPath `
        -PubSubSubscription $GcpBudgetPubSubSubscription `
        -BigQueryTable $GcpBigQueryBillingTable `
        -OAuthTokenUrl $GcpOAuthTokenUrl `
        -PubSubBaseUrl $GcpPubSubApiBaseUrl `
        -BigQueryBaseUrl $GcpBigQueryApiBaseUrl `
        -TokenCache $gcpTokenCache `
        -SessionCostEvents $sessionCostEvents `
        -TimeoutSeconds ([Math]::Min($HttpTimeoutSeconds, 45)) `
        -LogFile $LogPath)
}

# Scan supported media files
$scannedFilesList = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
$dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
$dirStack.Push([System.IO.DirectoryInfo]::new($resolvedPath))

while ($dirStack.Count -gt 0) {
    $currDir = $dirStack.Pop()
    if (Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) { continue }
    if ($currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

    try {
        foreach ($f in $currDir.GetFiles()) {
            if ([bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System)) -or
                $f.Name.StartsWith('.')) {
                continue
            }
            if ($f.Extension.ToLowerInvariant() -in $script:AllSupportedExts) {
                $scannedFilesList.Add($f)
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
                if (Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) { continue }
                if ($sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                if ([bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { continue }
                $dirStack.Push($sub)
            }
        }
        catch {
            Write-SorterLog -Message "Cannot list subdirectories in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
        }
    }
}

$allMediaFiles = @($scannedFilesList | Sort-Object -Property FullName)
$photoUnits    = @(Group-MediaPhotoUnits -Files $allMediaFiles -Database $sorterDb)

$stats = [ordered]@{
    TotalFilesScanned       = $allMediaFiles.Count
    PhotoUnitsTotal         = $photoUnits.Count
    PairsGrouped            = @($photoUnits | Where-Object { $_.RasterFiles.Count -gt 0 -and $_.RawFiles.Count -gt 0 }).Count
    CacheHits               = 0
    SkippedAlreadyTagged    = 0
    PairSyncedWithoutAi     = 0
    TaggedViaCloud          = 0
    TaggedViaLocalGpu       = 0
    TaggedViaNasFallback    = 0
    BudgetCapTriggered      = $false
    FilesUpdated            = 0
    SidecarsWritten         = 0
    Errors                  = 0
    CloudSpentMonthUsd      = [double]$monthBudget["EffectiveSpentUsd"]
    CloudBudgetCapUsd       = [double]$cloudBudgetCapUsd
    VocabularySize          = $tagDictionary["Tags"].Count
    LogPath                 = (Resolve-Path -LiteralPath $LogPath).Path
    DatabasePath            = if ($NoDatabase) { $null } else { $DatabasePath }
    TagsDictionaryPath      = $TagsDictionaryPath
    BudgetLedgerPath        = $BudgetLedgerPath
}

if ($photoUnits.Count -eq 0) {
    Write-SorterLog -Message "No supported photo files found in '$resolvedPath'." -Level "WARN" -LogFile $LogPath
    if ($PassThru) { return [PSCustomObject]$stats }
    return
}

# Batch-read existing tags from media files and any existing .xmp sidecars (both <FullName>.xmp and <BaseName>.xmp)
$pathsToReadTags = [System.Collections.Generic.List[string]]::new()
$seenReadPaths   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

foreach ($unit in $photoUnits) {
    foreach ($rf in $unit.RasterFiles) {
        $norm = Get-NormalizedPath -Path $rf.FullName
        if ($seenReadPaths.Add($norm)) { $pathsToReadTags.Add($norm) }
        $jpgSidecar = Get-NormalizedPath -Path ($rf.FullName + ".xmp")
        if ((Test-Path -LiteralPath $jpgSidecar -PathType Leaf) -and $seenReadPaths.Add($jpgSidecar)) {
            $pathsToReadTags.Add($jpgSidecar)
        }
    }
    foreach ($rawf in $unit.RawFiles) {
        $norm = Get-NormalizedPath -Path $rawf.FullName
        if ($seenReadPaths.Add($norm)) { $pathsToReadTags.Add($norm) }
        foreach ($candXmp in @(($rawf.FullName + ".xmp"), (Join-Path -Path $rawf.DirectoryName -ChildPath ($unit.BaseName + ".xmp")))) {
            $normXmp = Get-NormalizedPath -Path $candXmp
            if ((Test-Path -LiteralPath $normXmp -PathType Leaf) -and $seenReadPaths.Add($normXmp)) {
                $pathsToReadTags.Add($normXmp)
            }
        }
    }
}

$existingTagMap = Get-BatchExistingPhotoTags -ExifToolBinary $resolvedExifTool -TargetPaths $pathsToReadTags.ToArray()

# Pass 1: Register ALL detected people/person-name tags across the library as ProtectedPeopleTags
# so AI can NEVER invent or reuse them on other photos.
foreach ($k in $existingTagMap.Keys) {
    $entry = $existingTagMap[$k]
    foreach ($pn in $entry.DetectedPeopleNames) {
        Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn
    }
    foreach ($pf in $entry.ProtectedFlatTags) {
        Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pf
    }
    foreach ($ph in $entry.ProtectedHierarchicalTags) {
        foreach ($pn in (Get-PersonNamesFromHierarchicalTag -Tag $ph)) {
            Register-ProtectedPeopleTag -Dictionary $tagDictionary -TagValue $pn
        }
    }
}

# Pass 2: Seed AI-reusable tag dictionary ONLY with non-protected thematic tags
foreach ($k in $existingTagMap.Keys) {
    foreach ($t in $existingTagMap[$k].NormalTags) {
        if (-not (Test-IsTagProtectedOrForbiddenForAi -TagValue $t -Dictionary $tagDictionary)) {
            if (-not $tagDictionary["Tags"].ContainsKey($t)) {
                $tagDictionary["Tags"][$t] = @{
                    Count       = 1
                    LastUsedUtc = [datetime]::UtcNow.ToString("o")
                }
            }
        }
    }
}

$dirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$exifSession   = $null
$cloudDisabledForRun = $false
$localGpuDisabledForRun = $false

try {
    if (-not $WhatIfPreference) {
        $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
    }

    foreach ($unit in $photoUnits) {
        try {
            $allUnitFiles = @($unit.RasterFiles) + @($unit.RawFiles)

            # 1. Fast database cache check (skip if every file in unit is unchanged and already recorded as tagged)
            if (-not $ForceRetag -and -not $NoDatabase -and $ExistingTagMode -ne "Overwrite") {
                $allCached = $true
                foreach ($uf in $allUnitFiles) {
                    $normUf = Get-NormalizedPath -Path $uf.FullName
                    $rec = $null
                    if ($sorterDb["DestinationFiles"].ContainsKey($normUf)) { $rec = $sorterDb["DestinationFiles"][$normUf] }
                    elseif ($sorterDb["SourceFiles"].ContainsKey($normUf)) { $rec = $sorterDb["SourceFiles"][$normUf] }

                    $isFileCached = (
                        $null -ne $rec -and
                        $rec.ContainsKey("Length") -and $rec["Length"] -eq $uf.Length -and
                        $rec.ContainsKey("LastWriteTimeUtcTicks") -and $rec["LastWriteTimeUtcTicks"] -eq $uf.LastWriteTimeUtc.Ticks -and
                        $rec.ContainsKey("TaggedAtUtc") -and -not [string]::IsNullOrWhiteSpace([string]$rec["TaggedAtUtc"])
                    )
                    if ($isFileCached -and ($uf.Extension.ToLowerInvariant() -in $script:RawExtensions) -and ($uf.Extension.ToLowerInvariant() -ne ".dng") -and $RawWriteMode -eq "SidecarXmp") {
                        $expectedXmps = @(Resolve-RawSidecarXmpPaths -RawFilePath $uf.FullName -NamingMode $RawSidecarNaming)
                        foreach ($exXmp in $expectedXmps) {
                            if (-not (Test-Path -LiteralPath $exXmp -PathType Leaf)) {
                                $isFileCached = $false
                                break
                            }
                        }
                    }
                    if (-not $isFileCached) {
                        $allCached = $false
                        break
                    }
                }
                if ($allCached) {
                    $stats.CacheHits++
                    continue
                }
            }

            # 2. Collect existing thematic tags AND immutable protected people tags across all files + sidecars in this PhotoUnit
            $unitExistingTags      = [System.Collections.Generic.List[string]]::new()
            $seenUnitTags          = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $unitProtectedFlat     = [System.Collections.Generic.List[string]]::new()
            $seenUnitProtFlat      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $unitProtectedHier     = [System.Collections.Generic.List[string]]::new()
            $seenUnitProtHier      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $perFileTagCounts      = @{}

            foreach ($uf in $allUnitFiles) {
                $normUf = Get-NormalizedPath -Path $uf.FullName
                $fileNormalTags = [System.Collections.Generic.List[string]]::new()
                $sourcePathsForFile = [System.Collections.Generic.List[string]]::new()
                $sourcePathsForFile.Add($normUf)

                if ($uf.Extension.ToLowerInvariant() -in $script:RawExtensions) {
                    foreach ($candXmp in @(($uf.FullName + ".xmp"), (Join-Path -Path $uf.DirectoryName -ChildPath ($unit.BaseName + ".xmp")))) {
                        $normXmp = Get-NormalizedPath -Path $candXmp
                        if ($existingTagMap.ContainsKey($normXmp)) {
                            $sourcePathsForFile.Add($normXmp)
                        }
                    }
                }
                else {
                    $jpgXmp = Get-NormalizedPath -Path ($uf.FullName + ".xmp")
                    if ($existingTagMap.ContainsKey($jpgXmp)) {
                        $sourcePathsForFile.Add($jpgXmp)
                    }
                }

                foreach ($sp in $sourcePathsForFile) {
                    if (-not $existingTagMap.ContainsKey($sp)) { continue }
                    $metaEntry = $existingTagMap[$sp]

                    foreach ($pf in $metaEntry.ProtectedFlatTags) {
                        if ($seenUnitProtFlat.Add($pf)) { $unitProtectedFlat.Add($pf) }
                    }
                    foreach ($ph in $metaEntry.ProtectedHierarchicalTags) {
                        if ($seenUnitProtHier.Add($ph)) { $unitProtectedHier.Add($ph) }
                    }
                    foreach ($nt in $metaEntry.NormalTags) {
                        # Re-check against global library ProtectedPeopleTags (e.g. a person name that appeared flat on this file)
                        if (Test-IsTagProtectedOrForbiddenForAi -TagValue $nt -Dictionary $tagDictionary) {
                            if ($seenUnitProtFlat.Add($nt)) { $unitProtectedFlat.Add($nt) }
                        }
                        else {
                            if (-not $fileNormalTags.Contains($nt)) { $fileNormalTags.Add($nt) }
                            if ($seenUnitTags.Add($nt)) { $unitExistingTags.Add($nt) }
                        }
                    }
                }

                $perFileTagCounts[$normUf] = $fileNormalTags.Count
            }

            $existingArray       = @($unitExistingTags.ToArray())
            $protectedFlatArray  = @($unitProtectedFlat.ToArray())
            $protectedHierArray  = @($unitProtectedHier.ToArray())
            $needsAi = $true
            $pairSyncOnly = $false

            if ($ExistingTagMode -eq "Skip" -and $existingArray.Count -gt 0) {
                $needsAi = $false
                # If one side of a JPG+RAW pair has tags and the other doesn't, mirror them without calling AI
                $missingMember = $allUnitFiles | Where-Object { $perFileTagCounts[(Get-NormalizedPath -Path $_.FullName)] -lt $existingArray.Count }
                if ($missingMember) {
                    $pairSyncOnly = $true
                }
                else {
                    $stats.SkippedAlreadyTagged++
                    continue
                }
            }
            elseif ($ExistingTagMode -eq "Complete" -and $existingArray.Count -ge $MaxTags) {
                $needsAi = $false
                $missingMember = $allUnitFiles | Where-Object { $perFileTagCounts[(Get-NormalizedPath -Path $_.FullName)] -lt $MaxTags }
                if ($missingMember) {
                    $pairSyncOnly = $true
                }
                else {
                    $stats.SkippedAlreadyTagged++
                    continue
                }
            }

            $finalTags = $null
            $usedProviderLabel = "PairSync"

            if ($pairSyncOnly) {
                $finalTags = @(Resolve-CanonicalTags `
                    -CandidateTags @() `
                    -ExistingTags $existingArray `
                    -Dictionary $tagDictionary `
                    -MaxCount $MaxTags `
                    -KeepExistingFirst $true `
                    -OnlyVocabulary $false)
                $stats.PairSyncedWithoutAi++
            }
            elseif ($needsAi) {
                # Choose best preview source: prefer Raster (JPG) over RAW
                $previewFile = if ($unit.RasterFiles.Count -gt 0) { $unit.RasterFiles[0] } else { $unit.RawFiles[0] }
                $imgPayload = Get-ResizedImageBase64 -FilePath $previewFile.FullName -MaxDimension $MaxImageDimension -ExifToolBinary $resolvedExifTool
                if ($null -eq $imgPayload) {
                    throw "Could not extract or decode image preview for '$($previewFile.FullName)'."
                }

                # Periodic cloud billing refresh during long runs
                if ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly") -and
                    -not $cloudDisabledForRun -and
                    (([datetime]::UtcNow - $lastCloudSyncUtc).TotalSeconds -ge $CloudSyncIntervalSeconds)) {
                    [void](Sync-CloudBillingSpend `
                        -MonthRecord $monthBudget `
                        -MonthKey $currentMonthKey `
                        -SyncMode $CloudSpendSyncMode `
                        -ServiceAccountKeyPath $GcpServiceAccountKeyPath `
                        -PubSubSubscription $GcpBudgetPubSubSubscription `
                        -BigQueryTable $GcpBigQueryBillingTable `
                        -OAuthTokenUrl $GcpOAuthTokenUrl `
                        -PubSubBaseUrl $GcpPubSubApiBaseUrl `
                        -BigQueryBaseUrl $GcpBigQueryApiBaseUrl `
                        -TokenCache $gcpTokenCache `
                        -SessionCostEvents $sessionCostEvents `
                        -TimeoutSeconds ([Math]::Min($HttpTimeoutSeconds, 45)) `
                        -LogFile $LogPath)
                    $lastCloudSyncUtc = [datetime]::UtcNow
                }

                $vocabIndex = Build-VocabularyIndexes -Dictionary $tagDictionary
                $topVocab = if ($MaxPromptVocabularyTags -gt 0) { @($vocabIndex.OrderedTags | Select-Object -First $MaxPromptVocabularyTags) } else { @() }
                $promptExisting = if ($ExistingTagMode -eq "Complete") { $existingArray } else { @() }
                $promptText = Build-TaggingPrompt `
                    -Lang $Language `
                    -TargetTotalTags $MaxTags `
                    -ExistingPhotoTags $promptExisting `
                    -TopVocabularyTags $topVocab `
                    -OnlyVocabulary $LockVocabulary.IsPresent

                $aiResult = $null
                $effectiveSpentNow = [decimal]$monthBudget["EffectiveSpentUsd"]

                # Determine whether to try Cloud first
                $tryCloud = ($RoutingMode -in @("CloudWithLocalFallback", "CloudOnly")) -and (-not $cloudDisabledForRun)
                if ($tryCloud) {
                    if ([string]::IsNullOrWhiteSpace($geminiApiKey)) {
                        Write-SorterLog -Message "Environment variable '$ApiKeyEnvVar' is not set. Switching to local fallback." -Level "WARN" -LogFile $LogPath
                        $cloudDisabledForRun = $true
                        $tryCloud = $false
                    }
                    elseif ($effectiveSpentNow -ge $cloudBudgetCapUsd) {
                        if (-not $stats.BudgetCapTriggered) {
                            $stats.BudgetCapTriggered = $true
                            Write-SorterLog -Message "Monthly cloud budget cap reached (`$$([Math]::Round($effectiveSpentNow, 4)) >= `$$cloudBudgetCapUsd, ${CloudBudgetThresholdPercent}% of `$$MonthlyCloudBudgetUsd). Switching to local AI fallback to preserve remaining budget for other projects." -Level "WARN" -LogFile $LogPath
                        }
                        $cloudDisabledForRun = $true
                        $tryCloud = $false
                    }
                }

                if ($tryCloud) {
                    try {
                        $aiResult = Invoke-GeminiVisionTagging `
                            -ApiBaseUrl $GeminiApiBaseUrl `
                            -ModelName $CloudModel `
                            -ApiKey $geminiApiKey `
                            -ThinkingLevel $GeminiThinkingLevel `
                            -PromptText $promptText `
                            -ImageBase64 $imgPayload.Base64 `
                            -MimeType $imgPayload.MimeType `
                            -TimeoutSeconds $HttpTimeoutSeconds

                        $reqCost = Get-GeminiRequestCostUsd `
                            -ModelName $CloudModel `
                            -PromptTokens $aiResult.PromptTokens `
                            -CachedTokens $aiResult.CachedTokens `
                            -CandidatesTokens $aiResult.CandidatesTokens `
                            -ThoughtsTokens $aiResult.ThoughtsTokens `
                            -CustomRates $budgetLedger["CustomModelRates"]

                        $sessionCostEvents.Add([PSCustomObject]@{
                            TimestampUtc = [datetime]::UtcNow
                            CostUsd      = $reqCost
                        })

                        $monthBudget["PromptTokens"]           = [long]$monthBudget["PromptTokens"] + $aiResult.PromptTokens
                        $monthBudget["CachedTokens"]           = [long]$monthBudget["CachedTokens"] + $aiResult.CachedTokens
                        $monthBudget["OutputAndThoughtTokens"] = [long]$monthBudget["OutputAndThoughtTokens"] + $aiResult.CandidatesTokens + $aiResult.ThoughtsTokens
                        $monthBudget["LocalTrackedSpentUsd"]   = [double][Math]::Round(([decimal]$monthBudget["LocalTrackedSpentUsd"] + $reqCost), 6)
                        $monthBudget["EffectiveSpentUsd"]      = [double][Math]::Round(([decimal]$monthBudget["EffectiveSpentUsd"] + $reqCost), 6)
                        $monthBudget["CloudPhotosTagged"]      = [int]$monthBudget["CloudPhotosTagged"] + 1
                        $monthBudget["UpdatedUtc"]             = [datetime]::UtcNow.ToString("o")

                        $stats.TaggedViaCloud++
                        $usedProviderLabel = $aiResult.ProviderLabel
                    }
                    catch {
                        $safeErr = Protect-SecretText -Text $_.Exception.Message
                        if ($RoutingMode -eq "CloudOnly") {
                            throw "Cloud Gemini tagging failed (CloudOnly mode): $safeErr"
                        }
                        Write-SorterLog -Message "Cloud Gemini error for '$($unit.BaseName)': $safeErr. Falling back to local AI." -Level "WARN" -LogFile $LogPath
                        if ($safeErr -match '\b(402|429)\b') {
                            $cloudDisabledForRun = $true
                        }
                    }
                }
                elseif ($RoutingMode -eq "CloudOnly") {
                    Write-SorterLog -Message "CloudOnly mode halted for '$($unit.BaseName)': monthly budget cap reached or API key missing." -Level "WARN" -LogFile $LogPath
                    break
                }

                # Local GPU fallback (RX 9070 XT)
                if ($null -eq $aiResult -and $RoutingMode -ne "CloudOnly") {
                    if (-not $localGpuDisabledForRun -and -not [string]::IsNullOrWhiteSpace($LocalGpuEndpoint)) {
                        try {
                            $aiResult = Invoke-LocalVisionTagging `
                                -ProviderType $LocalProvider `
                                -Endpoint $LocalGpuEndpoint `
                                -ModelName $LocalGpuModel `
                                -PromptText $promptText `
                                -ImageBase64 $imgPayload.Base64 `
                                -MimeType $imgPayload.MimeType `
                                -ApiKey $localApiKey `
                                -TimeoutSeconds $HttpTimeoutSeconds

                            $monthBudget["LocalGpuPhotosTagged"] = [int]$monthBudget["LocalGpuPhotosTagged"] + 1
                            $stats.TaggedViaLocalGpu++
                            $usedProviderLabel = "$($aiResult.ProviderLabel)@GPU"
                        }
                        catch {
                            $safeErr = Protect-SecretText -Text $_.Exception.Message
                            Write-SorterLog -Message "Local GPU endpoint '$LocalGpuEndpoint' failed for '$($unit.BaseName)': $safeErr." -Level "WARN" -LogFile $LogPath
                            if ($safeErr -match 'Connection refused|No connection could be made|Name or service not known|No such host') {
                                $localGpuDisabledForRun = $true
                            }
                        }
                    }
                }

                # NAS CPU fallback (UGREEN DXP4800 Plus llama)
                if ($null -eq $aiResult -and $RoutingMode -ne "CloudOnly" -and -not [string]::IsNullOrWhiteSpace($NasFallbackEndpoint)) {
                    $aiResult = Invoke-LocalVisionTagging `
                        -ProviderType $LocalProvider `
                        -Endpoint $NasFallbackEndpoint `
                        -ModelName $effectiveNasModel `
                        -PromptText $promptText `
                        -ImageBase64 $imgPayload.Base64 `
                        -MimeType $imgPayload.MimeType `
                        -ApiKey $localApiKey `
                        -TimeoutSeconds $HttpTimeoutSeconds

                    $monthBudget["NasFallbackPhotosTagged"] = [int]$monthBudget["NasFallbackPhotosTagged"] + 1
                    $stats.TaggedViaNasFallback++
                    $usedProviderLabel = "$($aiResult.ProviderLabel)@NAS"
                }

                if ($null -eq $aiResult) {
                    throw "All configured AI providers failed for '$($unit.BaseName)'."
                }

                $finalTags = @(Resolve-CanonicalTags `
                    -CandidateTags $aiResult.Tags `
                    -ExistingTags $existingArray `
                    -Dictionary $tagDictionary `
                    -MaxCount $MaxTags `
                    -KeepExistingFirst ($ExistingTagMode -eq "Complete") `
                    -OnlyVocabulary $LockVocabulary.IsPresent)
            }

            if ($null -eq $finalTags -or $finalTags.Count -eq 0) {
                Write-SorterLog -Message "No valid tags produced for '$($unit.BaseName)' ($usedProviderLabel). Skipping write." -Level "WARN" -LogFile $LogPath
                continue
            }

            $tagListStr = $finalTags -join ", "
            $protDisplay = if ($protectedHierArray.Count -gt 0) {
                " | ProtectedPeople: [$($protectedHierArray -join ', ')]"
            } elseif ($protectedFlatArray.Count -gt 0) {
                " | ProtectedPeople: [$($protectedFlatArray -join ', ')]"
            } else { "" }
            $unitDesc = "$($unit.BaseName) (Raster=$($unit.RasterFiles.Count), RAW=$($unit.RawFiles.Count)) -> [$tagListStr]$protDisplay"

            if ($PSCmdlet.ShouldProcess($unitDesc, "Write AI tags ($usedProviderLabel)")) {
                $nowIso = [datetime]::UtcNow.ToString("o")

                foreach ($uf in $allUnitFiles) {
                    $isRaw = ($uf.Extension.ToLowerInvariant() -in $script:RawExtensions)
                    $writeRes = Write-TagsToPhotoFile `
                        -ExifSession $exifSession `
                        -FilePath $uf.FullName `
                        -Tags $finalTags `
                        -ProtectedFlatTags $protectedFlatArray `
                        -ProtectedHierarchicalTags $protectedHierArray `
                        -IsRawFile $isRaw `
                        -RawWriteMode $RawWriteMode `
                        -RawSidecarNaming $RawSidecarNaming `
                        -PreserveModifyDate $PreserveFileModifyDate

                    if ($writeRes.IsSidecar) {
                        $stats.SidecarsWritten++
                    }
                    else {
                        $stats.FilesUpdated++
                    }

                    # Refresh database hashes & tag metadata for this file
                    if (-not $NoDatabase) {
                        $refreshedItem = Get-Item -LiteralPath $uf.FullName
                        $newSha = if (-not $writeRes.IsSidecar) {
                            (Get-FileHash -LiteralPath $refreshedItem.FullName -Algorithm SHA256).Hash
                        } else {
                            $null
                        }
                        $rec = Set-DatabaseFileRecord `
                            -Database $sorterDb `
                            -FileItem $refreshedItem `
                            -ReferenceRoot $resolvedPath `
                            -Sha256 $newSha
                        $rec["Tags"]             = $finalTags
                        $rec["TaggedAtUtc"]      = $nowIso
                        $rec["TagProviderModel"] = $usedProviderLabel
                        [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshedItem.DirectoryName))
                    }
                }

                Update-TagDictionaryCounts -Dictionary $tagDictionary -Tags $finalTags
                Write-SorterLog -Message "Tagged '$($unit.BaseName)' [$usedProviderLabel] (Raster=$($unit.RasterFiles.Count), RAW=$($unit.RawFiles.Count)): $tagListStr$protDisplay" -Level "TAGGED" -LogFile $LogPath

                $totalTaggedSoFar = $stats.TaggedViaCloud + $stats.TaggedViaLocalGpu + $stats.TaggedViaNasFallback + $stats.PairSyncedWithoutAi
                if ($totalTaggedSoFar -gt 0 -and ($totalTaggedSoFar % 50) -eq 0) {
                    if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
                        $emptySrcDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                        Update-DirectoryHashesOnDisk `
                            -Database $sorterDb `
                            -SourceDirsToRefresh $emptySrcDirs `
                            -DestDirsToRefresh $dirsToRefresh
                        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
                        $dirsToRefresh.Clear()
                    }
                    Export-TagDictionary -Dictionary $tagDictionary -DictPath $TagsDictionaryPath -LogFile $LogPath
                    Export-BudgetLedger -Ledger $budgetLedger -LedgerPath $BudgetLedgerPath -LogFile $LogPath
                }
            }
            else {
                Write-SorterLog -Message "WhatIf: Would tag '$($unit.BaseName)' [$usedProviderLabel]: $tagListStr$protDisplay" -Level "WHATIF" -LogFile $LogPath
            }

            if ($RequestDelayMs -gt 0 -and $needsAi) {
                Start-Sleep -Milliseconds $RequestDelayMs
            }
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
                }
                catch {
                    $exifSession = $null
                    Write-SorterLog -Message "Failed to restart ExifTool stay_open session: $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                }
            }
        }
    }
}
finally {
    Stop-ExifToolStayOpenSession -Session $exifSession

    # Persist updated database, vocabulary dictionary, and budget ledger even if interrupted (Ctrl+C)
    if (-not $WhatIfPreference) {
        if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
            $emptySrcDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            Update-DirectoryHashesOnDisk `
                -Database $sorterDb `
                -SourceDirsToRefresh $emptySrcDirs `
                -DestDirsToRefresh $dirsToRefresh
            Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
        }
        Export-TagDictionary -Dictionary $tagDictionary -DictPath $TagsDictionaryPath -LogFile $LogPath
        Export-BudgetLedger -Ledger $budgetLedger -LedgerPath $BudgetLedgerPath -LogFile $LogPath
    }
}

$stats.CloudSpentMonthUsd = [double]$monthBudget["EffectiveSpentUsd"]
$stats.VocabularySize     = $tagDictionary["Tags"].Count

$summaryLine = "Completed Tag-MediaPhotos: Units=$($stats.PhotoUnitsTotal), Pairs=$($stats.PairsGrouped), Cloud=$($stats.TaggedViaCloud), LocalGPU=$($stats.TaggedViaLocalGpu), NAS=$($stats.TaggedViaNasFallback), CacheHits=$($stats.CacheHits), Skipped=$($stats.SkippedAlreadyTagged), CloudSpend=`$$([Math]::Round($stats.CloudSpentMonthUsd, 4))/`$$($stats.CloudBudgetCapUsd), Errors=$($stats.Errors)."
Write-SorterLog -Message $summaryLine -Level "INFO" -LogFile $LogPath

Write-Host ""
Write-Host "=== Tag-MediaPhotos Summary ===" -ForegroundColor Cyan
Write-Host "Photo units scanned : $($stats.PhotoUnitsTotal) (JPG+RAW pairs: $($stats.PairsGrouped), Total files: $($stats.TotalFilesScanned))"
Write-Host "Tagged via Cloud    : $($stats.TaggedViaCloud)" -ForegroundColor Green
Write-Host "Tagged via LocalGPU : $($stats.TaggedViaLocalGpu)" -ForegroundColor Cyan
Write-Host "Tagged via NAS CPU  : $($stats.TaggedViaNasFallback)" -ForegroundColor DarkCyan
Write-Host "Pair synced (no AI) : $($stats.PairSyncedWithoutAi)" -ForegroundColor Gray
Write-Host "Cache / Already OK  : $($stats.CacheHits) cache hits, $($stats.SkippedAlreadyTagged) already tagged" -ForegroundColor Gray
Write-Host ("Cloud budget ({0}): `${1:N4} / `${2:N2} cap ({3}% of `${4:N2}) [Sync: {5}]" -f $currentMonthKey, $stats.CloudSpentMonthUsd, $stats.CloudBudgetCapUsd, $CloudBudgetThresholdPercent, $MonthlyCloudBudgetUsd, $monthBudget["CloudSyncSource"]) -ForegroundColor $(if ($stats.BudgetCapTriggered) { "Yellow" } else { "Green" })
Write-Host "Vocabulary tags     : $($stats.VocabularySize) ($TagsDictionaryPath)" -ForegroundColor Gray
Write-Host "Errors              : $($stats.Errors)" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Log file            : $($stats.LogPath)"
Write-Host "===============================" -ForegroundColor Cyan

if ($PassThru) {
    return [PSCustomObject]$stats
}

#endregion Main Execution

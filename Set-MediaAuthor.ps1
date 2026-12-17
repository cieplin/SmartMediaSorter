#Requires -Version 7.0

<#
.SYNOPSIS
    Writes Author (Artist / Creator / By-line) and optional Copyright metadata to all RAW files,
    their corresponding paired JPG/JPEG files, and any existing XMP sidecars.

.DESCRIPTION
    Set-MediaAuthor.ps1 scans a photo directory (default: X:\Pictures) for RAW files
    (.cr2, .cr3, .nef, .arw, .orf, .rw2, .pef, .srw, .raf, .dng) and:
    - Writes author metadata directly into each RAW file (EXIF:Artist, XMP-dc:Creator).
    - Finds corresponding paired JPG/JPEG files in the same folder (matching base filename,
      case-insensitively) and writes identical author metadata (EXIF:Artist, XMP-dc:Creator,
      IPTC:By-line).
    - Updates any existing XMP sidecars (<BaseName>.xmp and <FullName>.xmp) with XMP-dc:Creator
      (and XMP-dc:Rights) WITHOUT creating new sidecars.
    - Optionally writes Copyright (EXIF:Copyright, XMP-dc:Rights, and IPTC:CopyrightNotice on JPG).
      When -IncludeCopyright is $true and -Copyright is empty, automatically formats
      "© <Year> <Author>" using the photo's EXIF DateTimeOriginal / CreateDate year
      (falling back to the file's LastWriteTime year).
    - By default only fills empty author/copyright fields, preserving existing values.
      Pass -Force to overwrite existing non-empty values (files already matching the target
      values are always skipped to avoid unnecessary disk writes).
    - Refreshes SHA-256 hashes in .smartmediasorter_db.json for all modified RAW/JPG files
      (unless -NoDatabase is specified).

    Uses persistent ExifTool (-stay_open True) worker sessions (parallelized via RunspacePool up to
    -ThrottleLimit) for fast bulk processing and supports -WhatIf simulation and -PassThru statistics.

.EXAMPLE
    .\Set-MediaAuthor.ps1 -Path "X:\Pictures\2026" -WhatIf
    Previews which RAW, paired JPG, and existing XMP files would receive author and copyright metadata.

.EXAMPLE
    .\Set-MediaAuthor.ps1 -Path "X:\Pictures"
    Writes default author ("Łukasz Ciepliński") and auto-dated copyright to all RAW files,
    paired JPGs, and existing XMP sidecars that do not already have those fields populated.

.EXAMPLE
    .\Set-MediaAuthor.ps1 -Path "X:\Pictures" -Author "Łukasz Ciepliński" -Force
    Overwrites existing author and copyright metadata on all RAW files, paired JPGs, and existing XMPs.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path = "X:\Pictures",

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$Author = "Łukasz Ciepliński",

    [Parameter()]
    [bool]$IncludeCopyright = $true,

    [Parameter()]
    [AllowEmptyString()]
    [string]$Copyright = "",

    [Parameter()]
    [bool]$Recurse = $true,

    [Parameter()]
    [switch]$Force,

    [Parameter()]
    [bool]$UpdatePairedJpg = $true,

    [Parameter()]
    [bool]$UpdateExistingXmp = $true,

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

$script:AllRawExtensions = @(".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf", ".dng")
$script:JpgExtensions    = @(".jpg", ".jpeg")

function Get-ExifScalarText {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return "" }
    if ($Value -is [System.Array] -or $Value -is [System.Collections.IList]) {
        $parts = @($Value | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        return ($parts -join ", ")
    }
    return ([string]$Value).Trim()
}

function Resolve-EffectiveCopyrightString {
    param(
        [Parameter(Mandatory = $true)][string]$AuthorName,
        [Parameter()][AllowEmptyString()][string]$ExplicitCopyright = "",
        [Parameter()][AllowNull()][object]$ExifRecord = $null,
        [Parameter(Mandatory = $true)][datetime]$FallbackDate,
        [Parameter()][AllowNull()][PSCustomObject]$Session = $null,
        [Parameter()][AllowEmptyString()][string]$ParentRawPath = ""
    )

    if (-not [string]::IsNullOrWhiteSpace($ExplicitCopyright)) {
        return $ExplicitCopyright.Trim()
    }

    $year = 0
    if ($null -ne $ExifRecord) {
        foreach ($propName in @("DateTimeOriginal", "CreateDate")) {
            if ($ExifRecord.PSObject.Properties.Match($propName).Count -gt 0) {
                $parsed = ConvertFrom-ExifDateString -RawValue $ExifRecord.$propName
                if ($null -ne $parsed) {
                    $year = $parsed.Year
                    break
                }
            }
        }
    }

    if ($year -eq 0 -and $null -ne $Session -and -not [string]::IsNullOrWhiteSpace($ParentRawPath)) {
        $rawOut = Invoke-ExifToolStayOpenCommand -Session $Session -Arguments @(
            "-q", "-q", "-j", "-charset", "filename=UTF8", "-DateTimeOriginal", "-CreateDate", $ParentRawPath
        )
        $trimRaw = if ($null -ne $rawOut) { $rawOut.Trim() } else { "" }
        if (-not [string]::IsNullOrWhiteSpace($trimRaw) -and $trimRaw.StartsWith("[")) {
            $rawArr = ConvertFrom-Json -InputObject $trimRaw
            if ($rawArr.Count -gt 0) {
                foreach ($propName in @("DateTimeOriginal", "CreateDate")) {
                    if ($rawArr[0].PSObject.Properties.Match($propName).Count -gt 0) {
                        $parsed = ConvertFrom-ExifDateString -RawValue $rawArr[0].$propName
                        if ($null -ne $parsed) {
                            $year = $parsed.Year
                            break
                        }
                    }
                }
            }
        }
    }

    if ($year -lt 1900 -or $year -gt 2100) {
        $year = $FallbackDate.Year
    }
    if ($year -lt 1900 -or $year -gt 2100) {
        $year = (Get-Date).Year
    }
    return ("© {0} {1}" -f $year, $AuthorName)
}

function Get-AuthorTargetPlan {
    <#
    .SYNOPSIS
        Reads current Author/Copyright/Date metadata from a target file via an active ExifTool
        stay_open session and computes which fields need to be written.
    #>
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][ValidateSet("RAW", "JPG", "XMP")][string]$TargetKind,
        [Parameter(Mandatory = $true)][string]$AuthorName,
        [Parameter(Mandatory = $true)][bool]$IncludeCopyrightFlag,
        [Parameter()][AllowEmptyString()][string]$ExplicitCopyright = "",
        [Parameter(Mandatory = $true)][bool]$ForceOverwrite,
        [Parameter(Mandatory = $true)][datetime]$FallbackDate,
        [Parameter()][AllowEmptyString()][string]$ParentRawPath = ""
    )

    $readArgs = [System.Collections.Generic.List[string]]::new()
    $readArgs.Add("-q"); $readArgs.Add("-q"); $readArgs.Add("-j")
    $readArgs.Add("-charset"); $readArgs.Add("filename=UTF8")
    $readArgs.Add("-charset"); $readArgs.Add("exif=UTF8")
    $readArgs.Add("-charset"); $readArgs.Add("iptc=UTF8")
    if ($TargetKind -eq "XMP") {
        $readArgs.Add("-XMP-dc:Creator")
        $readArgs.Add("-XMP-dc:Rights")
        $readArgs.Add("-DateTimeOriginal")
        $readArgs.Add("-CreateDate")
    }
    elseif ($TargetKind -eq "JPG") {
        $readArgs.Add("-EXIF:Artist")
        $readArgs.Add("-XMP-dc:Creator")
        $readArgs.Add("-IPTC:By-line")
        $readArgs.Add("-EXIF:Copyright")
        $readArgs.Add("-XMP-dc:Rights")
        $readArgs.Add("-IPTC:CopyrightNotice")
        $readArgs.Add("-DateTimeOriginal")
        $readArgs.Add("-CreateDate")
    }
    else {
        $readArgs.Add("-EXIF:Artist")
        $readArgs.Add("-XMP-dc:Creator")
        $readArgs.Add("-EXIF:Copyright")
        $readArgs.Add("-XMP-dc:Rights")
        $readArgs.Add("-DateTimeOriginal")
        $readArgs.Add("-CreateDate")
    }
    $readArgs.Add($FilePath)

    $jsonOut = Invoke-ExifToolStayOpenCommand -Session $Session -Arguments $readArgs.ToArray()
    $record = $null
    $trimmed = if ($null -ne $jsonOut) { $jsonOut.Trim() } else { "" }
    if (-not [string]::IsNullOrWhiteSpace($trimmed) -and $trimmed.StartsWith("[")) {
        $parsedArr = ConvertFrom-Json -InputObject $trimmed
        if ($parsedArr.Count -gt 0) {
            $record = $parsedArr[0]
        }
    }

    $getVal = {
        param([string]$Name)
        if ($null -eq $record) { return "" }
        if ($record.PSObject.Properties.Match($Name).Count -eq 0) { return "" }
        return (Get-ExifScalarText -Value $record.$Name)
    }

    $authorFields = switch ($TargetKind) {
        "XMP" { @("Creator") }
        "JPG" { @("Artist", "Creator", "By-line") }
        default { @("Artist", "Creator") }
    }
    $copyrightFields = switch ($TargetKind) {
        "XMP" { @("Rights") }
        "JPG" { @("Copyright", "Rights", "CopyrightNotice") }
        default { @("Copyright", "Rights") }
    }

    $existingAuthors = @($authorFields | ForEach-Object { & $getVal $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $allAuthorsMatch = $true
    foreach ($af in $authorFields) {
        if ((& $getVal $af) -cne $AuthorName) {
            $allAuthorsMatch = $false
            break
        }
    }
    $hasDifferentAuthor = $false
    foreach ($ea in $existingAuthors) {
        if ($ea -cne $AuthorName) {
            $hasDifferentAuthor = $true
            break
        }
    }

    $writeAuthor = $false
    $skippedAuthorExisting = $false
    if (-not $allAuthorsMatch) {
        if ($existingAuthors.Count -eq 0 -or -not $hasDifferentAuthor -or $ForceOverwrite) {
            $writeAuthor = $true
        }
        else {
            $skippedAuthorExisting = $true
        }
    }

    $effectiveCopyright = ""
    $writeCopyright = $false
    $skippedCopyrightExisting = $false
    if ($IncludeCopyrightFlag) {
        $effectiveCopyright = Resolve-EffectiveCopyrightString -AuthorName $AuthorName -ExplicitCopyright $ExplicitCopyright -ExifRecord $record -FallbackDate $FallbackDate -Session $Session -ParentRawPath $ParentRawPath
        $existingCopyrights = @($copyrightFields | ForEach-Object { & $getVal $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        $allCopyrightMatch = $true
        foreach ($cf in $copyrightFields) {
            if ((& $getVal $cf) -cne $effectiveCopyright) {
                $allCopyrightMatch = $false
                break
            }
        }
        $hasDifferentCopyright = $false
        foreach ($ec in $existingCopyrights) {
            if ($ec -cne $effectiveCopyright) {
                $hasDifferentCopyright = $true
                break
            }
        }

        if (-not $allCopyrightMatch) {
            if ($existingCopyrights.Count -eq 0 -or -not $hasDifferentCopyright -or $ForceOverwrite) {
                $writeCopyright = $true
            }
            else {
                $skippedCopyrightExisting = $true
            }
        }
    }

    return [PSCustomObject]@{
        WriteAuthor              = $writeAuthor
        WriteCopyright           = $writeCopyright
        EffectiveCopyright       = $effectiveCopyright
        SkippedExisting          = ($skippedAuthorExisting -or $skippedCopyrightExisting)
        ExistingAuthorSummary    = ($existingAuthors | Select-Object -Unique) -join " | "
    }
}

function Invoke-WriteAuthorMetadata {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][ValidateSet("RAW", "JPG", "XMP")][string]$TargetKind,
        [Parameter(Mandatory = $true)][bool]$WriteAuthor,
        [Parameter(Mandatory = $true)][string]$AuthorName,
        [Parameter(Mandatory = $true)][bool]$WriteCopyright,
        [Parameter()][AllowEmptyString()][string]$CopyrightValue = ""
    )

    $argsList = [System.Collections.Generic.List[string]]::new()
    $argsList.Add("-m")
    $argsList.Add("-charset"); $argsList.Add("filename=UTF8")
    $argsList.Add("-charset"); $argsList.Add("exif=UTF8")
    $argsList.Add("-charset"); $argsList.Add("iptc=UTF8")
    $argsList.Add("-codedcharacterset=utf8")
    $argsList.Add("-overwrite_original")

    if ($WriteAuthor) {
        if ($TargetKind -eq "XMP") {
            $argsList.Add("-XMP-dc:Creator=")
            $argsList.Add("-XMP-dc:Creator=$AuthorName")
        }
        elseif ($TargetKind -eq "JPG") {
            $argsList.Add("-EXIF:Artist=$AuthorName")
            $argsList.Add("-XMP-dc:Creator=")
            $argsList.Add("-XMP-dc:Creator=$AuthorName")
            $argsList.Add("-IPTC:By-line=$AuthorName")
        }
        else {
            $argsList.Add("-EXIF:Artist=$AuthorName")
            $argsList.Add("-XMP-dc:Creator=")
            $argsList.Add("-XMP-dc:Creator=$AuthorName")
        }
    }

    if ($WriteCopyright -and -not [string]::IsNullOrWhiteSpace($CopyrightValue)) {
        if ($TargetKind -eq "XMP") {
            $argsList.Add("-XMP-dc:Rights=$CopyrightValue")
        }
        elseif ($TargetKind -eq "JPG") {
            $argsList.Add("-EXIF:Copyright=$CopyrightValue")
            $argsList.Add("-XMP-dc:Rights=$CopyrightValue")
            $argsList.Add("-IPTC:CopyrightNotice=$CopyrightValue")
        }
        else {
            $argsList.Add("-EXIF:Copyright=$CopyrightValue")
            $argsList.Add("-XMP-dc:Rights=$CopyrightValue")
        }
    }

    $argsList.Add($FilePath)

    $exifOut = Invoke-ExifToolStayOpenCommand -Session $Session -Arguments $argsList.ToArray()
    $trimmed = if ($null -ne $exifOut) { $exifOut.Trim() } else { "" }
    if ($trimmed -match '(?i)weren''t updated due to errors' -or ($trimmed -notmatch '(?i)\b1 image files? (?:updated|created|unchanged)')) {
        throw "ExifTool failed to write author metadata to '$FilePath': $trimmed"
    }
}

$LogPath = Initialize-MediaLog -LogPath $LogPath -DefaultPrefix "SetMediaAuthor" -ScriptRoot $PSScriptRoot
if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    throw "Target directory does not exist: '$Path'"
}
$resolvedPath = Resolve-ValidatedMediaDirectory -Path $Path

$resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
if ($null -eq $resolvedExifTool) {
    throw "ExifTool ('$ExifToolPath') is required for Set-MediaAuthor.ps1."
}

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Join-Path -Path $resolvedPath -ChildPath ".smartmediasorter_db.json"
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

Write-SorterLog -Message "Starting Set-MediaAuthor (Path='$resolvedPath', Author='$Author', IncludeCopyright=$IncludeCopyright, Copyright='$Copyright', Force=$Force, UpdatePairedJpg=$UpdatePairedJpg, UpdateExistingXmp=$UpdateExistingXmp, ThrottleLimit=$ThrottleLimit, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath

$sorterDb = if (-not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath
}
else {
    New-EmptySorterDatabase
}

# Scan RAW files
$rawFiles = @(Get-MediaFilesSafe -RootPath $resolvedPath -Recurse ([bool]$Recurse) -IncludeExtensions $script:AllRawExtensions -DuplicateFolderName $DuplicateFolderName -LogFile $LogPath)

# Build deduplicated target list: RAW -> paired JPG/JPEG -> existing XMP sidecars
$seenTargets = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$workItems   = [System.Collections.Generic.List[PSCustomObject]]::new()

# Cache directory file listings per RAW directory for case-insensitive JPG & XMP lookup (Linux/NAS + Windows)
$dirFileCache = @{}

$pairedJpgDiscovered = 0
$existingXmpDiscovered = 0

foreach ($rf in $rawFiles) {
    $normRaw = Get-NormalizedPath -Path $rf.FullName
    if ($seenTargets.Add($normRaw)) {
        $workItems.Add([PSCustomObject]@{
            FilePath      = $normRaw
            TargetKind    = "RAW"
            FallbackDate  = $rf.LastWriteTime
            ParentRawPath = ""
        })
    }

    if (-not $UpdatePairedJpg -and -not $UpdateExistingXmp) { continue }

    $normDir = Get-NormalizedPath -Path $rf.DirectoryName
    if (-not $dirFileCache.ContainsKey($normDir)) {
        $byLowerName = @{}
        try {
            $dirInfo = [System.IO.DirectoryInfo]::new($normDir)
            foreach ($entry in $dirInfo.GetFiles()) {
                $extLow = $entry.Extension.ToLowerInvariant()
                if ($extLow -in @(".jpg", ".jpeg", ".xmp")) {
                    $key = $entry.Name.ToLowerInvariant()
                    if (-not $byLowerName.ContainsKey($key)) {
                        $byLowerName[$key] = $entry
                    }
                }
            }
        }
        catch {
            Write-SorterLog -Message "Cannot inspect directory '$normDir' for paired files: $($_.Exception.Message)" -Level "WARN" -LogFile $LogPath
        }
        $dirFileCache[$normDir] = $byLowerName
    }

    $dirMap = $dirFileCache[$normDir]
    $stemLower = [System.IO.Path]::GetFileNameWithoutExtension($rf.Name).ToLowerInvariant()

    if ($UpdatePairedJpg) {
        foreach ($jExt in $script:JpgExtensions) {
            $jpgKey = $stemLower + $jExt
            if ($dirMap.ContainsKey($jpgKey)) {
                $jpgFile = $dirMap[$jpgKey]
                $normJpg = Get-NormalizedPath -Path $jpgFile.FullName
                if ($seenTargets.Add($normJpg)) {
                    $pairedJpgDiscovered++
                    $workItems.Add([PSCustomObject]@{
                        FilePath      = $normJpg
                        TargetKind    = "JPG"
                        FallbackDate  = $jpgFile.LastWriteTime
                        ParentRawPath = $normRaw
                    })
                }
            }
        }
    }

    if ($UpdateExistingXmp) {
        foreach ($xmpKey in @(($stemLower + ".xmp"), ($rf.Name.ToLowerInvariant() + ".xmp"))) {
            if ($dirMap.ContainsKey($xmpKey)) {
                $xmpFile = $dirMap[$xmpKey]
                $normXmp = Get-NormalizedPath -Path $xmpFile.FullName
                if ($seenTargets.Add($normXmp)) {
                    $existingXmpDiscovered++
                    $workItems.Add([PSCustomObject]@{
                        FilePath      = $normXmp
                        TargetKind    = "XMP"
                        FallbackDate  = $rf.LastWriteTime
                        ParentRawPath = $normRaw
                    })
                }
            }
        }
    }
}

$stats = [ordered]@{
    RawFilesScanned       = $rawFiles.Count
    PairedJpgFound        = $pairedJpgDiscovered
    ExistingXmpFound      = $existingXmpDiscovered
    RawUpdated            = 0
    JpgUpdated            = 0
    XmpUpdated            = 0
    AlreadyUpToDate       = 0
    SkippedExisting       = 0
    WhatIfPlanned         = 0
    Errors                = 0
    LogPath               = $LogPath
}

$dirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$useParallel = (-not $WhatIfPreference) -and ($ThrottleLimit -gt 1) -and ($workItems.Count -gt 1)

if ($useParallel) {
    $effectiveWorkers = [Math]::Min($ThrottleLimit, $workItems.Count)
    Write-SorterLog -Message "Processing $($workItems.Count) target files across $effectiveWorkers parallel workers (RAW=$($rawFiles.Count), PairedJPG=$pairedJpgDiscovered, ExistingXMP=$existingXmpDiscovered)..." -Level "INFO" -LogFile $LogPath

    $buckets = [System.Collections.Generic.List[object]]::new()
    for ($w = 0; $w -lt $effectiveWorkers; $w++) {
        $buckets.Add([System.Collections.Generic.List[PSCustomObject]]::new())
    }
    for ($idx = 0; $idx -lt $workItems.Count; $idx++) {
        $buckets[$idx % $effectiveWorkers].Add($workItems[$idx])
    }

    $logQueue        = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $dbUpdatesQueue  = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $sharedProgress  = [hashtable]::Synchronized(@{
        FilesDone       = 0
        RawUpdated      = 0
        JpgUpdated      = 0
        XmpUpdated      = 0
        AlreadyUpToDate = 0
        SkippedExisting = 0
        Errors          = 0
    })

    $workerScript = {
        param(
            [string]$CommonModulePath,
            [string]$ExifToolBinary,
            [object[]]$AssignedItems,
            [string]$AuthorName,
            [bool]$IncludeCopyrightFlag,
            [string]$ExplicitCopyright,
            [bool]$ForceOverwrite,
            [bool]$ComputeDbHash,
            [int]$RecycleAfter,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$LogQueue,
            [System.Collections.Concurrent.ConcurrentQueue[object]]$DbUpdatesQueue,
            [hashtable]$SharedProgress
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = "Stop"
        . $CommonModulePath

        function Get-WorkerScalarText {
            param([AllowNull()][object]$Value)
            if ($null -eq $Value) { return "" }
            if ($Value -is [System.Array] -or $Value -is [System.Collections.IList]) {
                $parts = @($Value | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                return ($parts -join ", ")
            }
            return ([string]$Value).Trim()
        }

        function Resolve-WorkerCopyright {
            param([string]$AuthorVal, [string]$ExplicitVal, [AllowNull()][object]$Record, [datetime]$FallbackDt, [AllowNull()][PSCustomObject]$ExifSession = $null, [string]$ParentRaw = "")
            if (-not [string]::IsNullOrWhiteSpace($ExplicitVal)) { return $ExplicitVal.Trim() }
            $yr = 0
            if ($null -ne $Record) {
                foreach ($pn in @("DateTimeOriginal", "CreateDate")) {
                    if ($Record.PSObject.Properties.Match($pn).Count -gt 0) {
                        $p = ConvertFrom-ExifDateString -RawValue $Record.$pn
                        if ($null -ne $p) { $yr = $p.Year; break }
                    }
                }
            }
            if ($yr -eq 0 -and $null -ne $ExifSession -and -not [string]::IsNullOrWhiteSpace($ParentRaw)) {
                $rOut = Invoke-ExifToolStayOpenCommand -Session $ExifSession -Arguments @(
                    "-q", "-q", "-j", "-charset", "filename=UTF8", "-DateTimeOriginal", "-CreateDate", $ParentRaw
                )
                $tRaw = if ($null -ne $rOut) { $rOut.Trim() } else { "" }
                if (-not [string]::IsNullOrWhiteSpace($tRaw) -and $tRaw.StartsWith("[")) {
                    $rArr = ConvertFrom-Json -InputObject $tRaw
                    if ($rArr.Count -gt 0) {
                        foreach ($pn in @("DateTimeOriginal", "CreateDate")) {
                            if ($rArr[0].PSObject.Properties.Match($pn).Count -gt 0) {
                                $p = ConvertFrom-ExifDateString -RawValue $rArr[0].$pn
                                if ($null -ne $p) { $yr = $p.Year; break }
                            }
                        }
                    }
                }
            }
            if ($yr -lt 1900 -or $yr -gt 2100) { $yr = $FallbackDt.Year }
            if ($yr -lt 1900 -or $yr -gt 2100) { $yr = (Get-Date).Year }
            return ("© {0} {1}" -f $yr, $AuthorVal)
        }

        function Add-Counter {
            param([string]$Key)
            [System.Threading.Monitor]::Enter($SharedProgress.SyncRoot)
            try { $SharedProgress[$Key] = [int]$SharedProgress[$Key] + 1 }
            finally { [System.Threading.Monitor]::Exit($SharedProgress.SyncRoot) }
        }

        $session = Start-ExifToolStayOpenSession -ExifToolBinary $ExifToolBinary
        try {
            foreach ($item in $AssignedItems) {
                try {
                    if ($session.CommandSeq -ge $RecycleAfter) {
                        Stop-ExifToolStayOpenSession -Session $session
                        $session = Start-ExifToolStayOpenSession -ExifToolBinary $ExifToolBinary
                    }

                    $fp   = $item.FilePath
                    $kind = $item.TargetKind

                    $readArgs = [System.Collections.Generic.List[string]]::new()
                    $readArgs.Add("-q"); $readArgs.Add("-q"); $readArgs.Add("-j")
                    $readArgs.Add("-charset"); $readArgs.Add("filename=UTF8")
                    $readArgs.Add("-charset"); $readArgs.Add("exif=UTF8")
                    $readArgs.Add("-charset"); $readArgs.Add("iptc=UTF8")
                    if ($kind -eq "XMP") {
                        $readArgs.Add("-XMP-dc:Creator"); $readArgs.Add("-XMP-dc:Rights")
                        $readArgs.Add("-DateTimeOriginal"); $readArgs.Add("-CreateDate")
                    }
                    elseif ($kind -eq "JPG") {
                        $readArgs.Add("-EXIF:Artist"); $readArgs.Add("-XMP-dc:Creator"); $readArgs.Add("-IPTC:By-line")
                        $readArgs.Add("-EXIF:Copyright"); $readArgs.Add("-XMP-dc:Rights"); $readArgs.Add("-IPTC:CopyrightNotice")
                        $readArgs.Add("-DateTimeOriginal"); $readArgs.Add("-CreateDate")
                    }
                    else {
                        $readArgs.Add("-EXIF:Artist"); $readArgs.Add("-XMP-dc:Creator")
                        $readArgs.Add("-EXIF:Copyright"); $readArgs.Add("-XMP-dc:Rights")
                        $readArgs.Add("-DateTimeOriginal"); $readArgs.Add("-CreateDate")
                    }
                    $readArgs.Add($fp)

                    $jsonOut = Invoke-ExifToolStayOpenCommand -Session $session -Arguments $readArgs.ToArray()
                    $rec = $null
                    $trimJson = if ($null -ne $jsonOut) { $jsonOut.Trim() } else { "" }
                    if (-not [string]::IsNullOrWhiteSpace($trimJson) -and $trimJson.StartsWith("[")) {
                        $parsed = ConvertFrom-Json -InputObject $trimJson
                        if ($parsed.Count -gt 0) { $rec = $parsed[0] }
                    }

                    $getV = {
                        param([string]$N)
                        if ($null -eq $rec -or $rec.PSObject.Properties.Match($N).Count -eq 0) { return "" }
                        return (Get-WorkerScalarText -Value $rec.$N)
                    }

                    $aFields = switch ($kind) { "XMP" { @("Creator") } "JPG" { @("Artist", "Creator", "By-line") } default { @("Artist", "Creator") } }
                    $cFields = switch ($kind) { "XMP" { @("Rights") }  "JPG" { @("Copyright", "Rights", "CopyrightNotice") } default { @("Copyright", "Rights") } }

                    $existA = @($aFields | ForEach-Object { & $getV $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                    $allAMatch = $true
                    foreach ($af in $aFields) { if ((& $getV $af) -cne $AuthorName) { $allAMatch = $false; break } }
                    $diffA = $false
                    foreach ($ea in $existA) { if ($ea -cne $AuthorName) { $diffA = $true; break } }

                    $writeA = $false; $skipA = $false
                    if (-not $allAMatch) {
                        if ($existA.Count -eq 0 -or -not $diffA -or $ForceOverwrite) { $writeA = $true }
                        else { $skipA = $true }
                    }

                    $effCopy = ""; $writeC = $false; $skipC = $false
                    if ($IncludeCopyrightFlag) {
                        $effCopy = Resolve-WorkerCopyright -AuthorVal $AuthorName -ExplicitVal $ExplicitCopyright -Record $rec -FallbackDt $item.FallbackDate -ExifSession $session -ParentRaw $item.ParentRawPath
                        $existC = @($cFields | ForEach-Object { & $getV $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                        $allCMatch = $true
                        foreach ($cf in $cFields) { if ((& $getV $cf) -cne $effCopy) { $allCMatch = $false; break } }
                        $diffC = $false
                        foreach ($ec in $existC) { if ($ec -cne $effCopy) { $diffC = $true; break } }

                        if (-not $allCMatch) {
                            if ($existC.Count -eq 0 -or -not $diffC -or $ForceOverwrite) { $writeC = $true }
                            else { $skipC = $true }
                        }
                    }

                    if (-not $writeA -and -not $writeC) {
                        if ($skipA -or $skipC) {
                            Add-Counter -Key "SkippedExisting"
                            $LogQueue.Enqueue([PSCustomObject]@{ Level = "INFO"; Message = "Skipped [$kind] '$fp' (existing author/copyright preserved; use -Force to overwrite)." })
                        }
                        else {
                            Add-Counter -Key "AlreadyUpToDate"
                        }
                        continue
                    }

                    $wArgs = [System.Collections.Generic.List[string]]::new()
                    $wArgs.Add("-m")
                    $wArgs.Add("-charset"); $wArgs.Add("filename=UTF8")
                    $wArgs.Add("-charset"); $wArgs.Add("exif=UTF8")
                    $wArgs.Add("-charset"); $wArgs.Add("iptc=UTF8")
                    $wArgs.Add("-codedcharacterset=utf8")
                    $wArgs.Add("-overwrite_original")

                    if ($writeA) {
                        if ($kind -eq "XMP") {
                            $wArgs.Add("-XMP-dc:Creator="); $wArgs.Add("-XMP-dc:Creator=$AuthorName")
                        }
                        elseif ($kind -eq "JPG") {
                            $wArgs.Add("-EXIF:Artist=$AuthorName")
                            $wArgs.Add("-XMP-dc:Creator="); $wArgs.Add("-XMP-dc:Creator=$AuthorName")
                            $wArgs.Add("-IPTC:By-line=$AuthorName")
                        }
                        else {
                            $wArgs.Add("-EXIF:Artist=$AuthorName")
                            $wArgs.Add("-XMP-dc:Creator="); $wArgs.Add("-XMP-dc:Creator=$AuthorName")
                        }
                    }
                    if ($writeC -and -not [string]::IsNullOrWhiteSpace($effCopy)) {
                        if ($kind -eq "XMP") {
                            $wArgs.Add("-XMP-dc:Rights=$effCopy")
                        }
                        elseif ($kind -eq "JPG") {
                            $wArgs.Add("-EXIF:Copyright=$effCopy")
                            $wArgs.Add("-XMP-dc:Rights=$effCopy")
                            $wArgs.Add("-IPTC:CopyrightNotice=$effCopy")
                        }
                        else {
                            $wArgs.Add("-EXIF:Copyright=$effCopy")
                            $wArgs.Add("-XMP-dc:Rights=$effCopy")
                        }
                    }
                    $wArgs.Add($fp)

                    $outText = Invoke-ExifToolStayOpenCommand -Session $session -Arguments $wArgs.ToArray()
                    $trimOut = if ($null -ne $outText) { $outText.Trim() } else { "" }
                    if ($trimOut -match '(?i)weren''t updated due to errors' -or ($trimOut -notmatch '(?i)\b1 image files? (?:updated|created|unchanged)')) {
                        throw "ExifTool failed to write author metadata to '$fp': $trimOut"
                    }

                    if ($ComputeDbHash -and $kind -ne "XMP") {
                        $newSha = (Get-FileHash -LiteralPath $fp -Algorithm SHA256).Hash
                        $DbUpdatesQueue.Enqueue([PSCustomObject]@{ FilePath = $fp; Sha256 = $newSha })
                    }

                    $statKey = switch ($kind) { "RAW" { "RawUpdated" } "JPG" { "JpgUpdated" } default { "XmpUpdated" } }
                    Add-Counter -Key $statKey
                    $writtenDesc = @()
                    if ($writeA) { $writtenDesc += "Author='$AuthorName'" }
                    if ($writeC) { $writtenDesc += "Copyright='$effCopy'" }
                    $LogQueue.Enqueue([PSCustomObject]@{ Level = "TAGGED"; Message = "Updated [$kind] '$fp' ($($writtenDesc -join ', '))." })
                }
                catch {
                    Add-Counter -Key "Errors"
                    $LogQueue.Enqueue([PSCustomObject]@{ Level = "ERROR"; Message = "Error updating [$($item.TargetKind)] '$($item.FilePath)': $($_.Exception.Message)" })
                }
                finally {
                    Add-Counter -Key "FilesDone"
                }
            }
        }
        finally {
            Stop-ExifToolStayOpenSession -Session $session
        }
    }

    $pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, $effectiveWorkers)
    $pool.Open()
    $jobs = [System.Collections.Generic.List[PSCustomObject]]::new()

    try {
        for ($w = 0; $w -lt $effectiveWorkers; $w++) {
            $bucketArr = $buckets[$w].ToArray()
            if ($bucketArr.Count -eq 0) { continue }
            $ps = [System.Management.Automation.PowerShell]::Create()
            $ps.RunspacePool = $pool
            [void]$ps.AddScript($workerScript)
            [void]$ps.AddArgument($commonModulePath)
            [void]$ps.AddArgument($resolvedExifTool)
            [void]$ps.AddArgument($bucketArr)
            [void]$ps.AddArgument($Author)
            [void]$ps.AddArgument([bool]$IncludeCopyright)
            [void]$ps.AddArgument($Copyright)
            [void]$ps.AddArgument([bool]$Force)
            [void]$ps.AddArgument((-not [bool]$NoDatabase))
            [void]$ps.AddArgument($ExifToolRecycleAfter)
            [void]$ps.AddArgument($logQueue)
            [void]$ps.AddArgument($dbUpdatesQueue)
            [void]$ps.AddArgument($sharedProgress)

            $asyncHandle = $ps.BeginInvoke()
            $jobs.Add([PSCustomObject]@{ PowerShell = $ps; Handle = $asyncHandle; Done = $false })
        }

        $totalTargets = $workItems.Count
        while ($true) {
            $runningCount = 0
            foreach ($j in $jobs) {
                if (-not $j.Done) {
                    if ($j.Handle.IsCompleted) {
                        try { [void]$j.PowerShell.EndInvoke($j.Handle) }
                        catch {
                            [System.Threading.Monitor]::Enter($sharedProgress.SyncRoot)
                            try { $sharedProgress["Errors"] = [int]$sharedProgress["Errors"] + 1 }
                            finally { [System.Threading.Monitor]::Exit($sharedProgress.SyncRoot) }
                            Write-SorterLog -Message "Worker error: $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                        }
                        finally {
                            $j.PowerShell.Dispose()
                            $j.Done = $true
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

            if ($totalTargets -gt 0) {
                $done = [int]$sharedProgress["FilesDone"]
                $pct  = [Math]::Min(100, [int][Math]::Floor(($done * 100.0) / $totalTargets))
                Write-Progress -Id 44 -Activity "Setting author metadata (ThrottleLimit=$effectiveWorkers)" -Status "$done / $totalTargets files (active workers: $runningCount)" -PercentComplete $pct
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
        Write-Progress -Id 44 -Activity "Setting author metadata" -Completed
    }

    [object]$logEntry = $null
    while ($logQueue.TryDequeue([ref]$logEntry)) {
        Write-SorterLog -Message $logEntry.Message -Level $logEntry.Level -LogFile $LogPath
    }

    $stats.RawUpdated      = [int]$sharedProgress["RawUpdated"]
    $stats.JpgUpdated      = [int]$sharedProgress["JpgUpdated"]
    $stats.XmpUpdated      = [int]$sharedProgress["XmpUpdated"]
    $stats.AlreadyUpToDate = [int]$sharedProgress["AlreadyUpToDate"]
    $stats.SkippedExisting = [int]$sharedProgress["SkippedExisting"]
    $stats.Errors          = [int]$sharedProgress["Errors"]

    if (-not $NoDatabase) {
        [object]$dbUpdate = $null
        while ($dbUpdatesQueue.TryDequeue([ref]$dbUpdate)) {
            $refreshed = Get-Item -LiteralPath $dbUpdate.FilePath
            [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshed -ReferenceRoot $resolvedPath -Sha256 $dbUpdate.Sha256)
            [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshed.DirectoryName))
        }
    }
}
elseif ($workItems.Count -gt 0) {
    $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
    try {
        $processed = 0
        $totalTargets = $workItems.Count
        foreach ($item in $workItems) {
            try {
                if ($exifSession.CommandSeq -ge $ExifToolRecycleAfter) {
                    Stop-ExifToolStayOpenSession -Session $exifSession
                    $exifSession = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool
                }

                $plan = Get-AuthorTargetPlan `
                    -Session $exifSession `
                    -FilePath $item.FilePath `
                    -TargetKind $item.TargetKind `
                    -AuthorName $Author `
                    -IncludeCopyrightFlag ([bool]$IncludeCopyright) `
                    -ExplicitCopyright $Copyright `
                    -ForceOverwrite ([bool]$Force) `
                    -FallbackDate $item.FallbackDate `
                    -ParentRawPath $item.ParentRawPath

                if (-not $plan.WriteAuthor -and -not $plan.WriteCopyright) {
                    if ($plan.SkippedExisting) {
                        $stats.SkippedExisting++
                        Write-SorterLog -Message "Skipped [$($item.TargetKind)] '$($item.FilePath)' (existing author/copyright preserved; use -Force to overwrite)." -Level "INFO" -LogFile $LogPath
                    }
                    else {
                        $stats.AlreadyUpToDate++
                    }
                    continue
                }

                $writtenDesc = @()
                if ($plan.WriteAuthor) { $writtenDesc += "Author='$Author'" }
                if ($plan.WriteCopyright) { $writtenDesc += "Copyright='$($plan.EffectiveCopyright)'" }
                $actionDesc = $writtenDesc -join ", "

                if ($PSCmdlet.ShouldProcess($item.FilePath, "Write metadata ($actionDesc)")) {
                    Invoke-WriteAuthorMetadata `
                        -Session $exifSession `
                        -FilePath $item.FilePath `
                        -TargetKind $item.TargetKind `
                        -WriteAuthor $plan.WriteAuthor `
                        -AuthorName $Author `
                        -WriteCopyright $plan.WriteCopyright `
                        -CopyrightValue $plan.EffectiveCopyright

                    if (-not $NoDatabase -and $item.TargetKind -ne "XMP") {
                        $refreshed = Get-Item -LiteralPath $item.FilePath
                        $newSha = (Get-FileHash -LiteralPath $refreshed.FullName -Algorithm SHA256).Hash
                        [void](Set-DatabaseFileRecord -Database $sorterDb -FileItem $refreshed -ReferenceRoot $resolvedPath -Sha256 $newSha)
                        [void]$dirsToRefresh.Add((Get-NormalizedPath -Path $refreshed.DirectoryName))
                    }

                    switch ($item.TargetKind) {
                        "RAW" { $stats.RawUpdated++ }
                        "JPG" { $stats.JpgUpdated++ }
                        "XMP" { $stats.XmpUpdated++ }
                    }
                    Write-SorterLog -Message "Updated [$($item.TargetKind)] '$($item.FilePath)' ($actionDesc)." -Level "TAGGED" -LogFile $LogPath
                }
                else {
                    $stats.WhatIfPlanned++
                    Write-SorterLog -Message "WhatIf: Would update [$($item.TargetKind)] '$($item.FilePath)' ($actionDesc)." -Level "WHATIF" -LogFile $LogPath
                }
            }
            catch {
                $stats.Errors++
                Write-SorterLog -Message "Error updating [$($item.TargetKind)] '$($item.FilePath)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
            }
            finally {
                $processed++
                if ($totalTargets -gt 1) {
                    $pct = [Math]::Min(100, [int][Math]::Floor(($processed * 100.0) / $totalTargets))
                    Write-Progress -Id 44 -Activity "Setting author metadata" -Status "$processed / $totalTargets files" -PercentComplete $pct
                }
            }
        }
    }
    finally {
        Write-Progress -Id 44 -Activity "Setting author metadata" -Completed
        Stop-ExifToolStayOpenSession -Session $exifSession
    }
}

if (-not $WhatIfPreference -and -not $NoDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath) -and $dirsToRefresh.Count -gt 0) {
    $emptySrc = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    Update-DirectoryHashesOnDisk -Database $sorterDb -SourceDirsToRefresh $emptySrc -DestDirsToRefresh $dirsToRefresh
    Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
}

Write-Host ""
Write-Host "=== Set-MediaAuthor Summary ===" -ForegroundColor Cyan
Write-Host "Author                 : $Author"
Write-Host "RAW files scanned      : $($stats.RawFilesScanned)"
Write-Host "Paired JPGs found      : $($stats.PairedJpgFound)"
Write-Host "Existing XMPs found    : $($stats.ExistingXmpFound)"
Write-Host "RAW files updated      : $($stats.RawUpdated)" -ForegroundColor Green
Write-Host "Paired JPGs updated    : $($stats.JpgUpdated)" -ForegroundColor Cyan
Write-Host "Existing XMPs updated  : $($stats.XmpUpdated)" -ForegroundColor Cyan
Write-Host "Already up to date     : $($stats.AlreadyUpToDate)" -ForegroundColor Gray
Write-Host "Skipped (existing)     : $($stats.SkippedExisting)" -ForegroundColor Yellow
if ($WhatIfPreference) {
    Write-Host "WhatIf planned updates : $($stats.WhatIfPlanned)" -ForegroundColor Magenta
}
Write-Host "Errors                 : $($stats.Errors)" -ForegroundColor $(if ($stats.Errors -gt 0) { "Red" } else { "Gray" })
Write-Host "Log file               : $($stats.LogPath)"
Write-Host "===============================" -ForegroundColor Cyan

if ($PassThru) {
    return [PSCustomObject]$stats
}

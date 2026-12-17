#Requires -Version 7.0

<#
.SYNOPSIS
    Moves or copies photos from a source directory to a structured destination directory
    based on EXIF date metadata, renaming files, detecting duplicates, and maintaining
    a persistent directory/file hash database to accelerate subsequent runs.

.DESCRIPTION
    SmartMediaSorter scans a source directory (default: X:\Photos) for image files,
    extracts EXIF creation timestamps using ExifTool (with automatic fallback to
    native .NET EXIF header parsing and finally file LastWriteTime), and moves
    (or copies) them into a destination directory (default: X:\Pictures) organized as:
        \YYYY\YYYY-MM\YYYY-MM-DD_HHMMSS_XXX.<ext>

    Duplicate detection:
    When one or more files with the same timestamp (YYYY-MM-DD_HHMMSS) and extension
    already exist in the target month folder, the script compares file sizes and
    SHA-256 hashes:
    - If an identical SHA-256 hash is found, the file is skipped and left in the
      source directory, and the event is recorded in the log.
    - If the content differs (e.g., burst shots taken within the same second),
      the next available 3-digit sequence number (_000, _001, _002, ...) is assigned.

    Database acceleration:
    By default, SmartMediaSorter maintains a JSON database (.smartmediasorter_db.json
    in DestinationPath) storing SHA-256 state hashes of source and destination
    directories along with cached per-file EXIF dates and SHA-256 content hashes.
    On subsequent runs, unchanged directories and files reuse cached metadata and hashes,
    and moving/copying files updates the source and destination hashes automatically.

.PARAMETER SourcePath
    The root directory containing photos to process. Defaults to "X:\Photos".

.PARAMETER DestinationPath
    The root directory where organized photos will be stored. Defaults to "X:\Pictures".

.PARAMETER CopyOnly
    If specified, files are copied instead of moved. By default, files are moved.

.PARAMETER Recurse
    Whether to scan subdirectories within SourcePath. Defaults to $true.

.PARAMETER ExifToolPath
    Path or command name for the ExifTool executable. Defaults to "exiftool".

.PARAMETER LogPath
    Optional path to the log file. Defaults to "SmartMediaSorter_<timestamp>.log"
    in the script directory.

.PARAMETER DatabasePath
    Optional path to the persistent JSON database file. Defaults to
    "<DestinationPath>\.smartmediasorter_db.json".

.PARAMETER NoDatabase
    If specified, disables reading from and writing to the persistent hash database.

.PARAMETER RebuildDatabase
    If specified, ignores any existing database file and rebuilds all directory and
    file hashes from scratch.

.PARAMETER IncludeExtensions
    List of file extensions (with leading dot) to process.

.PARAMETER PassThru
    If specified, returns a summary object with processing statistics at the end.

.EXAMPLE
    .\SmartMediaSorter.ps1 -WhatIf
    Simulates moving photos from X:\Photos to X:\Pictures without modifying any files.

.EXAMPLE
    .\SmartMediaSorter.ps1 -SourcePath "X:\Photos" -DestinationPath "X:\Pictures"
    Moves photos from X:\Photos to X:\Pictures, renaming, skipping duplicates, and updating the database.

.EXAMPLE
    .\SmartMediaSorter.ps1 -RebuildDatabase
    Forces a full rescan and rebuilds the source and destination hash database.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$SourcePath = "X:\Photos",

    [Parameter(Position = 1)]
    [ValidateNotNullOrEmpty()]
    [string]$DestinationPath = "X:\Pictures",

    [Parameter()]
    [switch]$CopyOnly,

    [Parameter()]
    [bool]$Recurse = $true,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$ExifToolPath = "exiftool",

    [Parameter()]
    [string]$LogPath = "",

    [Parameter()]
    [string]$DatabasePath = "",

    [Parameter()]
    [switch]$NoDatabase,

    [Parameter()]
    [switch]$RebuildDatabase,

    [Parameter()]
    [string[]]$IncludeExtensions = @(
        ".jpg", ".jpeg", ".png", ".heic", ".heif", ".webp",
        ".tif", ".tiff", ".bmp", ".gif", ".dng", ".cr2",
        ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf"
    ),

    [Parameter()]
    [bool]$SetAuthor = $true,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$Author = "Łukasz Ciepliński",

    [Parameter()]
    [bool]$IncludeCopyright = $true,

    [Parameter()]
    [AllowEmptyString()]
    [string]$Copyright = "",

    [Parameter()]
    [switch]$ForceAuthor,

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
. (Join-Path -Path $PSScriptRoot -ChildPath "lib/SorterHelpers.ps1")


#region Main Execution

# Initialize log file and validate source/destination paths
$LogPath = Initialize-MediaLog -LogPath $LogPath -DefaultPrefix "SmartMediaSorter" -ScriptRoot $PSScriptRoot

if (-not (Test-Path -LiteralPath $SourcePath -PathType Container)) {
    Write-SorterLog -Message "Source directory does not exist: '$SourcePath'" -Level "ERROR" -LogFile $LogPath
    throw "Source directory does not exist: '$SourcePath'"
}

$resolvedSource = Resolve-ValidatedMediaDirectory -Path $SourcePath -LogFile $LogPath
$normalizedDest = Resolve-ValidatedMediaDirectory -Path $DestinationPath -MustExist $false -LogFile $LogPath
$normalizedExtensions = @($IncludeExtensions | ForEach-Object { $_.ToLowerInvariant() })

if (-not $NoDatabase -and [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Join-Path -Path $normalizedDest -ChildPath ".smartmediasorter_db.json"
}
elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    $DatabasePath = Get-NormalizedPath -Path $DatabasePath
}

$operationMode = if ($CopyOnly) { "COPY" } else { "MOVE" }
Write-SorterLog -Message "Starting SmartMediaSorter (Mode=$operationMode, WhatIf=$WhatIfPreference, Source='$resolvedSource', Destination='$normalizedDest', UseDatabase=$(-not $NoDatabase))" -Level "INFO" -LogFile $LogPath

# Load or initialize database
$sorterDb = if (-not $NoDatabase -and -not $RebuildDatabase -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    Import-SorterDatabase -DbFilePath $DatabasePath -LogFile $LogPath
}
else {
    New-EmptySorterDatabase
}

if ($RebuildDatabase -and -not $NoDatabase) {
    Write-SorterLog -Message "RebuildDatabase switch specified. Starting with a fresh hash database." -Level "INFO" -LogFile $LogPath
}

# Enumerate matching media files in SourcePath (skipping Recycle Bin, trash directories, and reparse points)
$allSourceFiles = @(Get-MediaFilesSafe -RootPath $resolvedSource -Recurse ([bool]$Recurse) -IncludeExtensions $normalizedExtensions -LogFile $LogPath)


$stats = [ordered]@{
    TotalScanned      = $allSourceFiles.Count
    Moved             = 0
    Copied            = 0
    DuplicatesSkipped = 0
    FallbackDateUsed  = 0
    CacheHits         = 0
    DirectoryHashHits = 0
    AuthorRawUpdated  = 0
    AuthorJpgUpdated  = 0
    AuthorXmpUpdated  = 0
    Errors            = 0
    LogPath           = (Resolve-Path -LiteralPath $LogPath).Path
    DatabasePath      = if ($NoDatabase) { $null } else { $DatabasePath }
}

if ($allSourceFiles.Count -eq 0) {
    Write-SorterLog -Message "No matching image files found in '$resolvedSource'." -Level "WARN" -LogFile $LogPath
    if (-not $NoDatabase -and -not $WhatIfPreference -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
        $sorterDb["SourceDirectories"][$resolvedSource] = @{
            DirectoryHash = (Get-DirectoryStateHash -Files @())
            FileCount     = 0
            UpdatedUtc    = [datetime]::UtcNow.ToString("o")
        }
        Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
    }
    if ($PassThru) {
        return [PSCustomObject]$stats
    }
    return
}

# Group source files by directory and evaluate source directory state hashes
$sourceFilesByDir = @{}
foreach ($f in $allSourceFiles) {
    $dirNorm = Get-NormalizedPath -Path $f.DirectoryName
    if (-not $sourceFilesByDir.ContainsKey($dirNorm)) {
        $sourceFilesByDir[$dirNorm] = [System.Collections.Generic.List[object]]::new()
    }
    $sourceFilesByDir[$dirNorm].Add($f)
}

$unchangedSourceDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$sourceDirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$destDirsToRefresh = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$currentSourceFileSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

foreach ($dirKey in $sourceFilesByDir.Keys) {
    $dirFiles = $sourceFilesByDir[$dirKey]
    $computedDirHash = Get-DirectoryStateHash -Files $dirFiles
    if ($sorterDb["SourceDirectories"].ContainsKey($dirKey)) {
        $prevDirEntry = $sorterDb["SourceDirectories"][$dirKey]
        if ($prevDirEntry.ContainsKey("DirectoryHash") -and $prevDirEntry["DirectoryHash"] -eq $computedDirHash) {
            [void]$unchangedSourceDirs.Add($dirKey)
            $stats.DirectoryHashHits++
        }
    }
    [void]$sourceDirsToRefresh.Add($dirKey)
}

# Hash cache and in-memory target registry
$hashCache = @{}
$sessionMonthIndex = @{}
$simulatedTargetsByPrefix = @{}

# Determine which source files already have valid cached metadata in the database
$filesNeedingExif = [System.Collections.Generic.List[object]]::new()
$cachedFileDates = @{}

foreach ($file in $allSourceFiles) {
    $normSourceFile = Get-NormalizedPath -Path $file.FullName
    [void]$currentSourceFileSet.Add($normSourceFile)

    if ($sorterDb["SourceFiles"].ContainsKey($normSourceFile)) {
        $cachedEntry = $sorterDb["SourceFiles"][$normSourceFile]
        if ($cachedEntry["Length"] -eq $file.Length -and $cachedEntry["LastWriteTimeUtcTicks"] -eq $file.LastWriteTimeUtc.Ticks) {
            if ($cachedEntry.ContainsKey("PhotoDateIso") -and -not [string]::IsNullOrWhiteSpace($cachedEntry["PhotoDateIso"])) {
                $parsedCachedDate = ConvertFrom-ExifDateString -RawValue $cachedEntry["PhotoDateIso"]
                if ($null -ne $parsedCachedDate) {
                    $cachedFileDates[$normSourceFile] = [PSCustomObject]@{
                        Date   = $parsedCachedDate
                        Source = [string]$cachedEntry["DateSource"]
                    }
                    $stats.CacheHits++
                    continue
                }
            }
        }
    }

    $filesNeedingExif.Add($file)
}

# Prune stale source file entries that no longer exist in SourcePath
$staleSourceKeys = @(
    $sorterDb["SourceFiles"].Keys | Where-Object { -not $currentSourceFileSet.Contains($_) }
)
foreach ($staleKey in $staleSourceKeys) {
    $sorterDb["SourceFiles"].Remove($staleKey)
}

$exifMap = @{}
$resolvedExifTool = $null
if ($filesNeedingExif.Count -gt 0) {
    $resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
    if ($null -ne $resolvedExifTool) {
        $targetPathsForExif = @($filesNeedingExif | ForEach-Object { $_.FullName })
        Write-SorterLog -Message "Extracting EXIF metadata via ExifTool for $($filesNeedingExif.Count) new/modified file(s) (Cached=$($cachedFileDates.Count))..." -Level "INFO" -LogFile $LogPath
        $exifMap = Get-BatchExifMetadata -BinaryPath $resolvedExifTool -TargetPaths $targetPathsForExif -Recursive $false
    }
    else {
        Write-SorterLog -Message "ExifTool binary ('$ExifToolPath') is unavailable or failed to initialize. Using native .NET EXIF reader with LastWriteTime fallback." -Level "WARN" -LogFile $LogPath
    }
}
else {
    Write-SorterLog -Message "All $($allSourceFiles.Count) source file(s) matched database cache. Skipping ExifTool scan." -Level "INFO" -LogFile $LogPath
}

foreach ($file in $allSourceFiles) {
    try {
        $normSourceFile = Get-NormalizedPath -Path $file.FullName
        $normSourceDir = Get-NormalizedPath -Path $file.DirectoryName

        $photoDate = $null
        $dateTagSource = $null

        # 0. Use cached EXIF/fallback date from database if file is unchanged
        if ($cachedFileDates.ContainsKey($normSourceFile)) {
            $photoDate = $cachedFileDates[$normSourceFile].Date
            $dateTagSource = $cachedFileDates[$normSourceFile].Source
            if ($dateTagSource -eq "Fallback:LastWriteTime") {
                $stats.FallbackDateUsed++
            }
        }
        else {
            $resolvedDate = Resolve-MediaPhotoDate -File $file -ExifEntry $(if ($exifMap.ContainsKey($normSourceFile)) { $exifMap[$normSourceFile] } else { $null }) -LogFile $LogPath
            $photoDate = $resolvedDate.Date
            $dateTagSource = $resolvedDate.Source
            if ($resolvedDate.IsFallback) { $stats.FallbackDateUsed++ }
        }

        $yearFolder = $photoDate.ToString("yyyy")
        $monthFolder = $photoDate.ToString("yyyy-MM")
        $targetMonthDir = Join-Path -Path $normalizedDest -ChildPath (Join-Path -Path $yearFolder -ChildPath $monthFolder)
        $normTargetMonthDir = Get-NormalizedPath -Path $targetMonthDir

        $timestampPrefix = $photoDate.ToString("yyyy-MM-dd_HHmmss")
        $extLower = $file.Extension.ToLowerInvariant()
        $bucketKey = ("{0}\{1}{2}" -f $normTargetMonthDir, $timestampPrefix, $extLower).ToLowerInvariant()

        # Gather existing files in target month directory via synchronized database cache
        $monthAllFiles = Sync-DestinationMonthDirectory `
            -MonthDirPath $normTargetMonthDir `
            -Database $sorterDb `
            -SessionMonthIndex $sessionMonthIndex `
            -HashCache $hashCache `
            -Stats $stats

        $existingCandidates = [System.Collections.Generic.List[object]]::new()
        $expectedPrefixWithUnderscore = "{0}_" -f $timestampPrefix

        foreach ($mf in $monthAllFiles) {
            if ($mf.Name.StartsWith($expectedPrefixWithUnderscore, [System.StringComparison]::OrdinalIgnoreCase) -and
                $mf.Name.EndsWith($extLower, [System.StringComparison]::OrdinalIgnoreCase)) {
                $existingCandidates.Add($mf)
            }
        }

        # Include files already planned/placed in this bucket during the current session (e.g., under -WhatIf)
        if ($simulatedTargetsByPrefix.ContainsKey($bucketKey)) {
            foreach ($simItem in $simulatedTargetsByPrefix[$bucketKey]) {
                $alreadyListed = $existingCandidates | Where-Object {
                    (Get-NormalizedPath -Path $_.FullName) -eq (Get-NormalizedPath -Path $simItem.DestinationFullName)
                }
                if (-not $alreadyListed) {
                    $existingCandidates.Add([PSCustomObject]@{
                        FullName   = $simItem.DestinationFullName
                        Name       = $simItem.DestinationName
                        Length     = $simItem.Length
                        SourcePath = $simItem.SourceFullName
                    })
                }
            }
        }

        # Check for duplicates among files sharing the same timestamp and extension
        $isDuplicate = $false
        $duplicateTargetPath = $null

        if ($existingCandidates.Count -gt 0) {
            foreach ($candidate in $existingCandidates) {
                if ((Get-NormalizedPath -Path $candidate.FullName) -eq $normSourceFile) {
                    $isDuplicate = $true
                    $duplicateTargetPath = $candidate.FullName
                    break
                }

                # Fast pre-check by byte size before computing/looking up SHA-256
                if ($candidate.Length -eq $file.Length) {
                    $sourceHash = Get-CachedFileHash -FilePath $file.FullName -Cache $hashCache -Database $sorterDb -Stats $stats
                    $hashLookupPath = if (Test-Path -LiteralPath $candidate.FullName -PathType Leaf) {
                        $candidate.FullName
                    } elseif ($null -ne $candidate.PSObject.Properties["SourcePath"] -and $candidate.SourcePath) {
                        $candidate.SourcePath
                    } else {
                        $candidate.FullName
                    }
                    $candidateHash = Get-CachedFileHash -FilePath $hashLookupPath -Cache $hashCache -Database $sorterDb -Stats $stats

                    if ($sourceHash -eq $candidateHash) {
                        $isDuplicate = $true
                        $duplicateTargetPath = $candidate.FullName
                        break
                    }
                }
            }
        }

        if ($isDuplicate) {
            $stats.DuplicatesSkipped++
            $knownSha = if ($hashCache.ContainsKey($normSourceFile)) { $hashCache[$normSourceFile] } else { $null }
            $sorterDb["SourceFiles"][$normSourceFile] = New-SorterSourceRecord -File $file -DirectoryPath $normSourceDir -PhotoDate $photoDate -DateSource $dateTagSource -Sha256 $knownSha -LastAction "Duplicate" -TargetPath (Get-NormalizedPath -Path $duplicateTargetPath)
            Write-SorterLog -Message "Duplicate detected: '$($file.FullName)' matches existing '$duplicateTargetPath'. Skipping (left in source)." -Level "DUPLICATE" -LogFile $LogPath
            continue
        }

        # Determine the lowest available 3-digit sequence number (_000, _001, _002, ...)
        $occupiedNames = [System.Collections.Generic.HashSet[string]]::new([string[]]@($existingCandidates | ForEach-Object { $_.Name }), [System.StringComparer]::OrdinalIgnoreCase)
        $nextTarget = Get-NextSequenceTarget -TimestampPrefix $timestampPrefix -Extension $extLower -MonthDirectory $normTargetMonthDir -OccupiedNames $occupiedNames
        $targetFileName = $nextTarget.Name
        $targetFilePath = $nextTarget.Path

        $normTarget = Get-NormalizedPath -Path $targetFilePath

        # Record in session bucket so subsequent files in the same second see this slot
        if (-not $simulatedTargetsByPrefix.ContainsKey($bucketKey)) {
            $simulatedTargetsByPrefix[$bucketKey] = [System.Collections.Generic.List[object]]::new()
        }
        $simulatedTargetsByPrefix[$bucketKey].Add([PSCustomObject]@{
            DestinationFullName = $normTarget
            DestinationName     = $targetFileName
            SourceFullName      = $file.FullName
            Length              = $file.Length
        })

        # Ensure destination directory exists and perform Move/Copy
        $actionVerb = if ($CopyOnly) { "Copy photo ($dateTagSource)" } else { "Move photo ($dateTagSource)" }
        if ($PSCmdlet.ShouldProcess("$($file.FullName) -> $normTarget", $actionVerb)) {
            if (-not (Test-Path -LiteralPath $normTargetMonthDir -PathType Container)) {
                New-Item -Path $normTargetMonthDir -ItemType Directory -Force | Out-Null
            }

            # Compute SHA-256 before/during transfer so the database always has the file hash ready
            $fileSha256 = Get-CachedFileHash -FilePath $file.FullName -Cache $hashCache -Database $sorterDb -Stats $stats
            $hashCache[$normTarget] = $fileSha256

            if ($CopyOnly) {
                Copy-Item -LiteralPath $file.FullName -Destination $normTarget -Force
                $copiedItem = Get-Item -LiteralPath $normTarget

                $sorterDb["SourceFiles"][$normSourceFile] = New-SorterSourceRecord -File $file -DirectoryPath $normSourceDir -PhotoDate $photoDate -DateSource $dateTagSource -Sha256 $fileSha256 -LastAction "Copied" -TargetPath $normTarget

                $sorterDb["DestinationFiles"][$normTarget] = New-SorterDestRecord -Name $targetFileName -DirectoryPath $normTargetMonthDir -Item $copiedItem -Sha256 $fileSha256

                $monthAllFiles.Add([PSCustomObject]@{
                    FullName = $normTarget
                    Name     = $targetFileName
                    Length   = [long]$copiedItem.Length
                })

                [void]$destDirsToRefresh.Add($normTargetMonthDir)
                $stats.Copied++
                Write-SorterLog -Message "Copied '$($file.FullName)' -> '$normTarget' [$dateTagSource]" -Level "COPIED" -LogFile $LogPath
            }
            else {
                Move-Item -LiteralPath $file.FullName -Destination $normTarget -Force
                $movedItem = Get-Item -LiteralPath $normTarget

                $sorterDb["SourceFiles"].Remove($normSourceFile)
                $sorterDb["DestinationFiles"][$normTarget] = New-SorterDestRecord -Name $targetFileName -DirectoryPath $normTargetMonthDir -Item $movedItem -Sha256 $fileSha256

                $monthAllFiles.Add([PSCustomObject]@{
                    FullName = $normTarget
                    Name     = $targetFileName
                    Length   = [long]$movedItem.Length
                })

                [void]$sourceDirsToRefresh.Add($normSourceDir)
                [void]$destDirsToRefresh.Add($normTargetMonthDir)
                $stats.Moved++
                Write-SorterLog -Message "Moved '$($file.FullName)' -> '$normTarget' [$dateTagSource]" -Level "MOVED" -LogFile $LogPath
            }
        }
        else {
            Write-SorterLog -Message "WhatIf: Would $($operationMode.ToLowerInvariant()) '$($file.FullName)' -> '$normTarget' [$dateTagSource]" -Level "WHATIF" -LogFile $LogPath
        }
    }
    catch {
        $stats.Errors++
        Write-SorterLog -Message "Error processing '$($file.FullName)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
    }
}

# Persist updated directory and file hashes to database (skip when running under -WhatIf)
if (-not $NoDatabase -and -not $WhatIfPreference -and -not [string]::IsNullOrWhiteSpace($DatabasePath)) {
    [void]$sourceDirsToRefresh.Add($resolvedSource)
    Update-DirectoryHashesOnDisk `
        -Database $sorterDb `
        -SourceDirsToRefresh $sourceDirsToRefresh `
        -DestDirsToRefresh $destDirsToRefresh `
        -NormalizedExtensions $normalizedExtensions

    Export-SorterDatabase -Database $sorterDb -DbFilePath $DatabasePath -LogFile $LogPath
    Write-SorterLog -Message "Updated hash database at '$DatabasePath' (SourceDirs=$($sorterDb['SourceDirectories'].Count), DestDirs=$($sorterDb['DestinationDirectories'].Count), DestFiles=$($sorterDb['DestinationFiles'].Count))." -Level "INFO" -LogFile $LogPath
}

# Standard post-sort step: write Author & Copyright metadata on sorted RAW files, paired JPGs, and existing XMP sidecars
if ($SetAuthor) {
    $rawExtSet = [System.Collections.Generic.HashSet[string]]::new(
        [string[]]@(".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf", ".dng"),
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $setAuthorScript = Join-Path -Path $PSScriptRoot -ChildPath "Set-MediaAuthor.ps1"

    if ($WhatIfPreference) {
        $hasRawInSource = @($allSourceFiles | Where-Object { $rawExtSet.Contains($_.Extension) }).Count -gt 0
        if ($hasRawInSource) {
            Write-SorterLog -Message "WhatIf: Would run Set-MediaAuthor.ps1 (Author='$Author', IncludeCopyright=$IncludeCopyright, Force=$ForceAuthor) on destination month folders after sorting." -Level "WHATIF" -LogFile $LogPath
        }
    }
    elseif ($destDirsToRefresh.Count -gt 0) {
        $dirsWithRaw = [System.Collections.Generic.List[string]]::new()
        foreach ($d in $destDirsToRefresh) {
            if (-not (Test-Path -LiteralPath $d -PathType Container)) { continue }
            $hasRaw = $false
            foreach ($fi in [System.IO.DirectoryInfo]::new($d).GetFiles()) {
                if ($rawExtSet.Contains($fi.Extension)) {
                    $hasRaw = $true
                    break
                }
            }
            if ($hasRaw) { $dirsWithRaw.Add($d) }
        }

        if ($dirsWithRaw.Count -gt 0) {
            if (-not (Test-Path -LiteralPath $setAuthorScript -PathType Leaf)) {
                Write-SorterLog -Message "Post-sort Set-MediaAuthor skipped: script not found at '$setAuthorScript'." -Level "WARN" -LogFile $LogPath
            }
            else {
                if ($null -eq $resolvedExifTool) {
                    $resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
                }
                if ($null -eq $resolvedExifTool) {
                    Write-SorterLog -Message "Post-sort Set-MediaAuthor skipped: ExifTool ('$ExifToolPath') is not available." -Level "WARN" -LogFile $LogPath
                }
                else {
                    Write-SorterLog -Message "Running post-sort Set-MediaAuthor on $($dirsWithRaw.Count) destination folder(s) (Author='$Author', IncludeCopyright=$IncludeCopyright)..." -Level "INFO" -LogFile $LogPath
                    foreach ($monthDir in $dirsWithRaw) {
                        try {
                            $authorParams = @{
                                Path             = $monthDir
                                Recurse          = $false
                                Author           = $Author
                                IncludeCopyright = [bool]$IncludeCopyright
                                Copyright        = $Copyright
                                ExifToolPath     = $resolvedExifTool
                                LogPath          = $LogPath
                                PassThru         = $true
                            }
                            if ($ForceAuthor) { $authorParams["Force"] = $true }
                            if ($NoDatabase) {
                                $authorParams["NoDatabase"] = $true
                            }
                            elseif (-not [string]::IsNullOrWhiteSpace($DatabasePath)) {
                                $authorParams["DatabasePath"] = $DatabasePath
                            }

                            $authorRes = & $setAuthorScript @authorParams
                            if ($null -ne $authorRes) {
                                $stats.AuthorRawUpdated += [int]$authorRes.RawUpdated
                                $stats.AuthorJpgUpdated += [int]$authorRes.JpgUpdated
                                $stats.AuthorXmpUpdated += [int]$authorRes.XmpUpdated
                                $stats.Errors           += [int]$authorRes.Errors
                            }
                        }
                        catch {
                            $stats.Errors++
                            Write-SorterLog -Message "Post-sort Set-MediaAuthor failed for '$monthDir': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
                        }
                    }
                }
            }
        }
    }
}

$summaryLine = "Completed SmartMediaSorter: Scanned=$($stats.TotalScanned), Moved=$($stats.Moved), Copied=$($stats.Copied), DuplicatesSkipped=$($stats.DuplicatesSkipped), FallbackDateUsed=$($stats.FallbackDateUsed), CacheHits=$($stats.CacheHits), DirHashHits=$($stats.DirectoryHashHits), AuthorUpdated=(RAW:$($stats.AuthorRawUpdated),JPG:$($stats.AuthorJpgUpdated),XMP:$($stats.AuthorXmpUpdated)), Errors=$($stats.Errors). Log='$($stats.LogPath)'"
Write-SorterLog -Message $summaryLine -Level "INFO" -LogFile $LogPath

Write-SorterSummary -Stats $stats -NoDatabase ([bool]$NoDatabase)

if ($PassThru) {
    return [PSCustomObject]$stats
}

#endregion Main Execution

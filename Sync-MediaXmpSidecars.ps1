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

    Uses a single persistent ExifTool (-stay_open True) session for fast bulk processing and
    supports -WhatIf simulation and -PassThru statistics.

.EXAMPLE
    .\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures\2026\2026-11" -WhatIf
    Previews all XMP sidecar conversions/synchronizations without modifying any files.

.EXAMPLE
    .\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures" -Mode SyncBoth
    Ensures every RAW file with an XMP sidecar has both <BaseName>.xmp and <FullName>.xmp in sync,
    and embeds sidecar keywords into .dng files for ON1 Photo RAW.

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

Write-SorterLog -Message "Starting Sync-MediaXmpSidecars (Path='$resolvedPath', Mode=$Mode, EmbedDngFromSidecar=$EmbedDngFromSidecar, RemoveSourceSidecar=$RemoveSourceSidecar, WhatIf=$WhatIfPreference)" -Level "INFO" -LogFile $LogPath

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
$exifSession   = Start-ExifToolStayOpenSession -ExifToolBinary $resolvedExifTool

try {
    foreach ($rf in $rawFiles) {
        try {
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

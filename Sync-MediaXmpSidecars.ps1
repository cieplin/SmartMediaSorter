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

function Start-SyncExifToolSession {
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
    return [PSCustomObject]@{
        Process    = [System.Diagnostics.Process]::Start($psi)
        CommandSeq = 0
    }
}

function Invoke-SyncExifToolCommand {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string[]]$Arguments
    )
    $Session.CommandSeq++
    $seq = $Session.CommandSeq
    $sentinel = "{ready$seq}"
    foreach ($a in $Arguments) {
        $Session.Process.StandardInput.WriteLine($a)
    }
    $Session.Process.StandardInput.WriteLine("-execute$seq")
    $Session.Process.StandardInput.Flush()

    $out = [System.Collections.Generic.List[string]]::new()
    while ($true) {
        $line = $Session.Process.StandardOutput.ReadLine()
        if ($null -eq $line) { throw "ExifTool stay_open process terminated unexpectedly." }
        if ($line.Trim() -eq $sentinel) { break }
        $out.Add($line)
    }
    return ($out -join [Environment]::NewLine)
}

function Stop-SyncExifToolSession {
    param([AllowNull()][PSCustomObject]$Session)
    if ($null -eq $Session -or $null -eq $Session.Process) { return }
    try {
        if (-not $Session.Process.HasExited) {
            $Session.Process.StandardInput.WriteLine("-stay_open")
            $Session.Process.StandardInput.WriteLine("False")
            $Session.Process.StandardInput.Flush()
            [void]$Session.Process.WaitForExit(5000)
        }
    } catch {}
    finally {
        try { if (-not $Session.Process.HasExited) { $Session.Process.Kill() } } catch {}
        $Session.Process.Dispose()
    }
}

function Read-XmpTagLists {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$FilePath
    )
    $jsonOut = Invoke-SyncExifToolCommand -Session $Session -Arguments @(
        "-q", "-q", "-j",
        "-charset", "filename=UTF8",
        "-XMP-dc:Subject",
        "-XMP-lr:HierarchicalSubject",
        $FilePath
    )
    $subjects = [System.Collections.Generic.List[string]]::new()
    $hiers    = [System.Collections.Generic.List[string]]::new()
    $trimmed  = $jsonOut.Trim()
    if (-not [string]::IsNullOrWhiteSpace($trimmed) -and $trimmed.StartsWith("[")) {
        $parsed = ConvertFrom-Json -InputObject $trimmed
        if ($parsed.Count -gt 0) {
            $item = $parsed[0]
            if ($null -ne $item.PSObject.Properties["Subject"] -and $null -ne $item.Subject) {
                foreach ($v in @($item.Subject)) {
                    $s = ([string]$v).Trim()
                    if ($s -and -not $subjects.Contains($s)) { $subjects.Add($s) }
                }
            }
            if ($null -ne $item.PSObject.Properties["HierarchicalSubject"] -and $null -ne $item.HierarchicalSubject) {
                foreach ($v in @($item.HierarchicalSubject)) {
                    $s = ([string]$v).Trim()
                    if ($s -and -not $hiers.Contains($s)) { $hiers.Add($s) }
                }
            }
        }
    }
    return [PSCustomObject]@{
        Subjects            = @($subjects.ToArray())
        HierarchicalSubject = @($hiers.ToArray())
    }
}

function Write-MergedTagsToXmp {
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$TargetXmpPath,
        [Parameter()][AllowEmptyCollection()][string[]]$Subjects = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$HierarchicalSubject = @()
    )
    $args = [System.Collections.Generic.List[string]]::new()
    $args.Add("-charset"); $args.Add("filename=UTF8")
    $args.Add("-charset"); $args.Add("iptc=UTF8")
    $args.Add("-codedcharacterset=utf8")
    $args.Add("-overwrite_original")
    $args.Add("-XMP-dc:Subject=")
    $args.Add("-XMP-lr:HierarchicalSubject=")
    foreach ($s in $Subjects) { $args.Add("-XMP-dc:Subject=$s") }
    foreach ($h in $HierarchicalSubject) { $args.Add("-XMP-lr:HierarchicalSubject=$h") }
    $args.Add($TargetXmpPath)
    [void](Invoke-SyncExifToolCommand -Session $Session -Arguments $args.ToArray())
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $runTimestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $LogPath = Join-Path -Path $scriptRoot -ChildPath "SyncMediaXmpSidecars_$runTimestamp.log"
}
$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
    New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null
}
if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) {
    New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null
}

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    throw "Target directory does not exist: '$Path'"
}
$resolvedPath = Get-NormalizedPath -Path (Resolve-Path -LiteralPath $Path).Path
if (Test-IsRecycleBinOrTrashPath -Path $resolvedPath) {
    throw "Refusing to run inside Recycle Bin or trash directory: '$resolvedPath'"
}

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
$rawFilesList = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
$dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
$dirStack.Push([System.IO.DirectoryInfo]::new($resolvedPath))

while ($dirStack.Count -gt 0) {
    $currDir = $dirStack.Pop()
    if (Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) { continue }
    if ($currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

    try {
        foreach ($f in $currDir.GetFiles()) {
            if ($f.Name.StartsWith('.')) { continue }
            if ($f.Extension.ToLowerInvariant() -in $script:AllRawExtensions) {
                $rawFilesList.Add($f)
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

$rawFiles = @($rawFilesList | Sort-Object -Property FullName)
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
$exifSession   = Start-SyncExifToolSession -ExifToolBinary $resolvedExifTool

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
                        [void](Invoke-SyncExifToolCommand -Session $exifSession -Arguments $dngArgs.ToArray())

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
                if (-not $hasFull) { continue }
                if ($PSCmdlet.ShouldProcess("$fullXmp -> $stemXmp", "Copy FullName XMP to BaseName XMP")) {
                    Copy-Item -LiteralPath $fullXmp -Destination $stemXmp -Force
                    $stats.CopiedToBaseNameXmp++
                    Write-SorterLog -Message "Copied '$fullXmp' -> '$stemXmp' (ON1/Lightroom format)." -Level "COPIED" -LogFile $LogPath
                    if ($RemoveSourceSidecar) {
                        Remove-Item -LiteralPath $fullXmp -Force
                        $stats.SourceSidecarsRemoved++
                    }
                }
                else {
                    Write-SorterLog -Message "WhatIf: Would copy '$fullXmp' -> '$stemXmp'." -Level "WHATIF" -LogFile $LogPath
                }
            }
            elseif ($Mode -eq "BaseNameToFullName") {
                if (-not $hasStem) { continue }
                if ($PSCmdlet.ShouldProcess("$stemXmp -> $fullXmp", "Copy BaseName XMP to FullName XMP")) {
                    Copy-Item -LiteralPath $stemXmp -Destination $fullXmp -Force
                    $stats.CopiedToFullNameXmp++
                    Write-SorterLog -Message "Copied '$stemXmp' -> '$fullXmp' (digiKam/Immich format)." -Level "COPIED" -LogFile $LogPath
                    if ($RemoveSourceSidecar) {
                        Remove-Item -LiteralPath $stemXmp -Force
                        $stats.SourceSidecarsRemoved++
                    }
                }
                else {
                    Write-SorterLog -Message "WhatIf: Would copy '$stemXmp' -> '$fullXmp'." -Level "WHATIF" -LogFile $LogPath
                }
            }
            else {
                # Mode = SyncBoth
                if ($hasFull -and -not $hasStem) {
                    if ($PSCmdlet.ShouldProcess("$fullXmp -> $stemXmp", "Create ON1 <BaseName>.xmp from <FullName>.xmp")) {
                        Copy-Item -LiteralPath $fullXmp -Destination $stemXmp -Force
                        $stats.CopiedToBaseNameXmp++
                        Write-SorterLog -Message "Synced '$fullXmp' -> '$stemXmp'." -Level "COPIED" -LogFile $LogPath
                    }
                    else {
                        Write-SorterLog -Message "WhatIf: Would create '$stemXmp' from '$fullXmp'." -Level "WHATIF" -LogFile $LogPath
                    }
                }
                elseif ($hasStem -and -not $hasFull) {
                    if ($PSCmdlet.ShouldProcess("$stemXmp -> $fullXmp", "Create <FullName>.xmp from <BaseName>.xmp")) {
                        Copy-Item -LiteralPath $stemXmp -Destination $fullXmp -Force
                        $stats.CopiedToFullNameXmp++
                        Write-SorterLog -Message "Synced '$stemXmp' -> '$fullXmp'." -Level "COPIED" -LogFile $LogPath
                    }
                    else {
                        Write-SorterLog -Message "WhatIf: Would create '$fullXmp' from '$stemXmp'." -Level "WHATIF" -LogFile $LogPath
                    }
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
    Stop-SyncExifToolSession -Session $exifSession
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

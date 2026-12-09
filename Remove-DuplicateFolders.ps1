#Requires -Version 7.0
<#
.SYNOPSIS
    Recursively finds all duplicate quarantine folders (default: "_Duplicates") created by
    Find-MediaDuplicates.ps1 below a given directory and removes them in a recoverable way
    (Windows Recycle Bin / XDG Trash or a dated trash folder on the same volume).
.DESCRIPTION
    Walks the directory tree below -Path without following junctions/symbolic links or descending
    into matched folders, ignored dot-folders, or Recycle Bin / trash directories.
    Removal strategy (-Mode): Auto (default), RecycleBin (fixed drives only), or TrashFolder.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Position = 0)][ValidateNotNullOrEmpty()][string]$Path = "X:\Pictures",
    [Parameter()][ValidateNotNullOrEmpty()][string]$DuplicateFolderName = "_Duplicates",
    [Parameter()][ValidateSet("Auto", "RecycleBin", "TrashFolder")][string]$Mode = "Auto",
    [Parameter()][string]$TrashPath = "",
    [Parameter()][switch]$Force,
    [Parameter()][string]$LogPath = "",
    [Parameter()][ValidateRange(1, 64)][int]$ThrottleLimit = 8,
    [Parameter()][switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath "SmartMediaCommon.ps1"
$dupEnginePath = [System.IO.Path]::Combine($PSScriptRoot, "lib", "DuplicateEngine.ps1")
foreach ($mod in @($commonModulePath, $dupEnginePath)) {
    if (-not (Test-Path -LiteralPath $mod -PathType Leaf)) { throw "Required shared module not found: '$mod'" }
    . $mod
}

$timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $LogPath = Join-Path -Path $PSScriptRoot -ChildPath "RemoveDuplicateFolders_$timestamp.log"
}
$logDir = Split-Path -Path $LogPath -Parent
if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
    New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null
}

if ($Force -and -not $PSBoundParameters.ContainsKey('Confirm')) {
    $ConfirmPreference = 'None'
}

$stats = [ordered]@{
    Path = ""; Mode = ""; TrashSession = ""
    FoldersFound = 0; FoldersRemoved = 0; FoldersSkipped = 0
    FilesRemoved = [long]0; BytesRemoved = [long]0; Errors = 0
}

if (-not (Test-Path -LiteralPath $Path -PathType Container)) { throw "Directory not found: '$Path'" }
$rootPath = Get-NormalizedPath -Path $Path
$stats.Path = $rootPath

if ((Split-Path -Path $rootPath -Leaf).Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) {
    Write-SorterLog -Message "Refusing to run: scan root '$rootPath' is itself a '$DuplicateFolderName' folder. Pass its parent directory instead." -Level "ERROR" -LogFile $LogPath
    throw "Scan root '$rootPath' is itself a '$DuplicateFolderName' folder."
}
if (Test-IsRecycleBinOrTrashPath -Path $rootPath) {
    Write-SorterLog -Message "Refusing to run: scan root '$rootPath' is inside a Recycle Bin or trash directory." -Level "ERROR" -LogFile $LogPath
    throw "Scan root '$rootPath' is inside a Recycle Bin or trash directory."
}

$volumeRoot = [System.IO.Path]::GetPathRoot($rootPath)
$driveType = Get-VolumeDriveType -TargetPath $rootPath
$hasRecycleBin = ($driveType -eq [System.IO.DriveType]::Fixed)
$effectiveMode = if ($Mode -eq "Auto") { if ($hasRecycleBin) { "RecycleBin" } else { "TrashFolder" } } else { $Mode }

if ($effectiveMode -eq "RecycleBin" -and -not $hasRecycleBin) {
    $msg = "Windows Recycle Bin is not available on '$volumeRoot' (DriveType=$driveType); files would be deleted permanently. Use -Mode Auto or -Mode TrashFolder."
    Write-SorterLog -Message $msg -Level "ERROR" -LogFile $LogPath
    throw $msg
}

if ([string]::IsNullOrWhiteSpace($TrashPath)) {
    $TrashPath = Join-Path -Path $volumeRoot -ChildPath "_DuplicatesTrash"
}
$TrashPath = Get-NormalizedPath -Path $TrashPath

$sessionFolder = ""
if ($effectiveMode -eq "TrashFolder") {
    $trashRoot = [System.IO.Path]::GetPathRoot($TrashPath)
    if (-not $trashRoot.Equals($volumeRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        $msg = "TrashPath '$TrashPath' must be on the same volume root as '$rootPath' ($volumeRoot)."
        Write-SorterLog -Message $msg -Level "ERROR" -LogFile $LogPath
        throw $msg
    }
    if (Test-IsSameOrChildPath -CandidatePath $TrashPath -ParentPath (Join-Path -Path $rootPath -ChildPath $DuplicateFolderName)) {
        throw "TrashPath '$TrashPath' must not be located inside a '$DuplicateFolderName' folder."
    }
    $sessionFolder = Join-Path -Path $TrashPath -ChildPath $timestamp
    $stats.TrashSession = $sessionFolder
}
elseif ($IsWindows) {
    Add-Type -AssemblyName Microsoft.VisualBasic
}
$stats.Mode = $effectiveMode

Write-SorterLog -Message "Remove-DuplicateFolders started. Path='$rootPath', Folder='$DuplicateFolderName', Mode=$effectiveMode (requested $Mode, DriveType=$driveType), ThrottleLimit=$ThrottleLimit$(if ($sessionFolder) { ", TrashSession='$sessionFolder'" })" -Level "INFO" -LogFile $LogPath
Write-Host "Scanning '$rootPath' for '$DuplicateFolderName' folders (mode: $effectiveMode, ThrottleLimit=$ThrottleLimit)..." -ForegroundColor Cyan

$excludedPathsList = @($TrashPath)
$measuredTargets = [System.Collections.Generic.List[object]]::new()

# Single-level scan of rootPath first so top-level subdirectories can be scanned in parallel
$topScan = Find-DuplicateFoldersInSubtree -RootDirectory ([System.IO.DirectoryInfo]::new($rootPath)) -FolderName $DuplicateFolderName -ExcludedPaths $excludedPathsList -Recurse $false
$stats.FoldersSkipped += $topScan.SkippedCount
$stats.Errors += $topScan.ErrorCount
foreach ($inf in $topScan.InfoMessages) { Write-SorterLog -Message $inf -Level "INFO" -LogFile $LogPath }
foreach ($w in $topScan.Warnings) { Write-SorterLog -Message $w -Level "WARN" -LogFile $LogPath }
foreach ($t in $topScan.Targets) { $measuredTargets.Add($t) }
$topLevelSubDirs = $topScan.SubDirs

if ($ThrottleLimit -gt 1 -and $topLevelSubDirs.Count -gt 1) {
    $totalSub = $topLevelSubDirs.Count
    $doneSub = 0
    $topLevelSubDirs | ForEach-Object -Parallel {
        . $using:commonModulePath
        . $using:dupEnginePath
        Find-DuplicateFoldersInSubtree -RootDirectory $_ -FolderName $using:DuplicateFolderName -ExcludedPaths ([string[]]$using:excludedPathsList) -Recurse $true
    } -ThrottleLimit $ThrottleLimit | ForEach-Object {
        $sr = $_; $doneSub++
        $stats.FoldersSkipped += $sr.SkippedCount; $stats.Errors += $sr.ErrorCount
        foreach ($w in $sr.Warnings) { Write-SorterLog -Message $w -Level "WARN" -LogFile $LogPath }
        foreach ($t in $sr.Targets) { $measuredTargets.Add($t) }
        Write-Host ("[{0}/{1}] Scanned '{2}' (found {3} '{4}' folder(s), {5} ms)" -f $doneSub, $totalSub, $sr.SubRoot, $sr.Targets.Count, $DuplicateFolderName, $sr.ElapsedMs) -ForegroundColor DarkCyan
    }
}
else {
    foreach ($subDir in $topLevelSubDirs) {
        $sr = Find-DuplicateFoldersInSubtree -RootDirectory $subDir -FolderName $DuplicateFolderName -ExcludedPaths $excludedPathsList -Recurse $true
        $stats.FoldersSkipped += $sr.SkippedCount; $stats.Errors += $sr.ErrorCount
        foreach ($inf in $sr.InfoMessages) { Write-SorterLog -Message $inf -Level "INFO" -LogFile $LogPath }
        foreach ($w in $sr.Warnings) { Write-SorterLog -Message $w -Level "WARN" -LogFile $LogPath }
        foreach ($t in $sr.Targets) { $measuredTargets.Add($t) }
    }
}

$stats.FoldersFound = $measuredTargets.Count
Write-SorterLog -Message "Found $($measuredTargets.Count) '$DuplicateFolderName' folder(s)." -Level "INFO" -LogFile $LogPath

foreach ($item in $measuredTargets) {
    $folder = $item.Directory
    $sizeMb = [math]::Round($item.Bytes / 1MB, 2)
    $description = "$($folder.FullName) ($($item.Files) files, $sizeMb MB)"
    $trashTarget = if ($effectiveMode -eq "TrashFolder") { Get-TrashTargetPath -SourceFolder $folder.FullName -SessionFolder $sessionFolder } else { "" }
    $action = if ($effectiveMode -eq "TrashFolder") { "Move to trash folder '$trashTarget'" } else { "Send to Recycle Bin" }

    if (-not $PSCmdlet.ShouldProcess($description, $action)) {
        Write-SorterLog -Message "WhatIf: Would remove [$effectiveMode] $description$(if ($trashTarget) { " -> '$trashTarget'" })" -Level "WHATIF" -LogFile $LogPath
        continue
    }

    try {
        if ($effectiveMode -eq "TrashFolder") {
            $parent = Split-Path -Path $trashTarget -Parent
            if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -Path $parent -ItemType Directory -Force -WhatIf:$false | Out-Null }
            [System.IO.Directory]::Move($folder.FullName, $trashTarget)
            Write-SorterLog -Message "Moved $description -> '$trashTarget'" -Level "MOVED" -LogFile $LogPath
        }
        elseif ($IsWindows) {
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
                $folder.FullName,
                [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
                [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
            )
            Write-SorterLog -Message "Sent to Recycle Bin: $description" -Level "DELETED" -LogFile $LogPath
        }
        else {
            $xdgBase = if ($env:XDG_DATA_HOME) { Join-Path -Path $env:XDG_DATA_HOME -ChildPath "Trash/files" }
                elseif ($HOME) { Join-Path -Path $HOME -ChildPath ".local/share/Trash/files" } else { "" }
            $movedToXdg = $false
            if (-not [string]::IsNullOrWhiteSpace($xdgBase)) {
                try {
                    if (-not (Test-Path -LiteralPath $xdgBase -PathType Container)) { New-Item -Path $xdgBase -ItemType Directory -Force -WhatIf:$false | Out-Null }
                    $xdgDest = Join-Path -Path $xdgBase -ChildPath ("{0}_{1}_{2}" -f $folder.Name, $timestamp, ([guid]::NewGuid().ToString("N").Substring(0, 8)))
                    Move-Item -LiteralPath $folder.FullName -Destination $xdgDest -Force -WhatIf:$false
                    $movedToXdg = $true
                }
                catch { $movedToXdg = $false }
            }
            if (-not $movedToXdg) {
                $fbTarget = Get-TrashTargetPath -SourceFolder $folder.FullName -SessionFolder (Join-Path -Path $TrashPath -ChildPath $timestamp)
                $fbParent = Split-Path -Path $fbTarget -Parent
                if (-not (Test-Path -LiteralPath $fbParent -PathType Container)) { New-Item -Path $fbParent -ItemType Directory -Force -WhatIf:$false | Out-Null }
                [System.IO.Directory]::Move($folder.FullName, $fbTarget)
            }
            Write-SorterLog -Message "Sent to Recycle Bin: $description" -Level "DELETED" -LogFile $LogPath
        }

        $stats.FoldersRemoved++
        $stats.FilesRemoved += $item.Files
        $stats.BytesRemoved += $item.Bytes
    }
    catch {
        $stats.Errors++
        Write-SorterLog -Message "Failed to remove '$($folder.FullName)': $($_.Exception.Message)" -Level "ERROR" -LogFile $LogPath
    }
}

$freedMb = [math]::Round($stats.BytesRemoved / 1MB, 2)
$summary = "Summary: Found=$($stats.FoldersFound), Removed=$($stats.FoldersRemoved), Skipped=$($stats.FoldersSkipped), Files=$($stats.FilesRemoved), Size=$freedMb MB, Errors=$($stats.Errors)"
Write-SorterLog -Message $summary -Level "INFO" -LogFile $LogPath
Write-Host $summary -ForegroundColor $(if ($stats.Errors -gt 0) { "Yellow" } else { "Green" })
if ($sessionFolder -and $stats.FoldersRemoved -gt 0) {
    Write-Host "Removed folders were moved to '$sessionFolder'. Delete it manually once verified." -ForegroundColor Yellow
}
Write-Host "Log file: $LogPath"

if ($PassThru) { return [PSCustomObject]$stats }

#Requires -Version 7.0

<#
.SYNOPSIS
    Core filesystem, path validation, logging, sidecar discovery, and safe directory traversal helpers
    shared across SmartMediaSorter scripts.
#>

Set-StrictMode -Version Latest

function Write-SorterLog {
    <#
    .SYNOPSIS
        Writes a timestamped entry to the log file and optionally to the console.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter()]
        [ValidateSet("INFO", "MOVED", "COPIED", "DELETED", "DUPLICATE", "FALLBACK", "TAGGED", "WHATIF", "WARN", "ERROR")]
        [string]$Level = "INFO",

        [Parameter(Mandatory = $true)]
        [string]$LogFile
    )

    $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $logLine = "[$timestamp] [$Level] $Message"

    Add-Content -LiteralPath $LogFile -Value $logLine -Encoding UTF8 -WhatIf:$false

    switch ($Level) {
        "ERROR"     { Write-Host $logLine -ForegroundColor Red }
        "WARN"      { Write-Host $logLine -ForegroundColor Yellow }
        "DUPLICATE" { Write-Host $logLine -ForegroundColor DarkYellow }
        "FALLBACK"  { Write-Verbose $logLine }
        "MOVED"     { Write-Host $logLine -ForegroundColor Green }
        "COPIED"    { Write-Host $logLine -ForegroundColor Cyan }
        "TAGGED"    { Write-Host $logLine -ForegroundColor Green }
        "DELETED"   { Write-Host $logLine -ForegroundColor DarkRed }
        "WHATIF"    { Write-Host $logLine -ForegroundColor Magenta }
        default     { Write-Verbose $logLine }
    }
}

function Get-NormalizedPath {
    <#
    .SYNOPSIS
        Returns a canonical full path without trailing directory separator for reliable dictionary lookups.
        Uses '\' on Windows and '/' on Linux/macOS.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    $sep = [System.IO.Path]::DirectorySeparatorChar
    if ($IsWindows) {
        $platformStyle = $Path -replace '/', '\'
        $full = [System.IO.Path]::GetFullPath($platformStyle)
        if ($full.Length -gt 3 -and $full.EndsWith('\')) {
            $full = $full.TrimEnd('\')
        }
        return $full
    }
    else {
        $platformStyle = $Path -replace '\\', '/'
        $full = [System.IO.Path]::GetFullPath($platformStyle)
        if ($full.Length -gt 1 -and $full.EndsWith($sep)) {
            $full = $full.TrimEnd($sep)
        }
        return $full
    }
}

function Initialize-MediaLog {
    <#
    .SYNOPSIS
        Resolves a log file path (generating a timestamped default when empty), ensures its parent
        directory and file exist even under -WhatIf, and returns the normalized full path.
    #>
    param(
        [Parameter()][AllowEmptyString()][string]$LogPath = "",
        [Parameter(Mandatory = $true)][string]$DefaultPrefix,
        [Parameter()][AllowEmptyString()][string]$ScriptRoot = ""
    )

    if ([string]::IsNullOrWhiteSpace($LogPath)) {
        $baseDir = if (-not [string]::IsNullOrWhiteSpace($ScriptRoot)) { $ScriptRoot } else { (Get-Location).Path }
        $runTimestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
        $LogPath = Join-Path -Path $baseDir -ChildPath ("{0}_{1}.log" -f $DefaultPrefix, $runTimestamp)
    }

    $logDir = Split-Path -Path $LogPath -Parent
    if ($logDir -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
        New-Item -Path $logDir -ItemType Directory -Force -WhatIf:$false | Out-Null
    }
    if (-not (Test-Path -LiteralPath $LogPath -PathType Leaf)) {
        New-Item -Path $LogPath -ItemType File -Force -WhatIf:$false | Out-Null
    }

    return (Get-NormalizedPath -Path (Resolve-Path -LiteralPath $LogPath).Path)
}

function Test-IsRecycleBinOrTrashDirectoryName {
    <#
    .SYNOPSIS
        Checks if a directory name matches Windows Recycle Bin, NAS recycle bins, or standard trash folder names.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$DirectoryName
    )

    if ([string]::IsNullOrWhiteSpace($DirectoryName)) {
        return $false
    }

    $trimmed = $DirectoryName.Trim()
    if ($trimmed.Equals('$RECYCLE.BIN', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('RECYCLER', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('RECYCLED', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('System Volume Information', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('#recycle', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('@Recycle', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('.Trash', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('.Trashes', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.Equals('_DuplicatesTrash', [System.StringComparison]::OrdinalIgnoreCase) -or
        $trimmed.StartsWith('.Trash-', [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    return $false
}

function Test-IsIgnoredDirectoryName {
    <#
    .SYNOPSIS
        Checks if a directory should be skipped during recursive traversal (dot-directories, Recycle Bin, NAS/OS trash).
    #>
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$DirectoryName
    )

    if ([string]::IsNullOrWhiteSpace($DirectoryName)) {
        return $false
    }

    $trimmed = $DirectoryName.Trim()
    if ($trimmed.StartsWith('.')) {
        return $true
    }

    return (Test-IsRecycleBinOrTrashDirectoryName -DirectoryName $trimmed)
}

function Test-IsRecycleBinOrTrashPath {
    <#
    .SYNOPSIS
        Checks if any path component in the given path belongs to a Recycle Bin or trash folder.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $false
    }

    try {
        $normalized = Get-NormalizedPath -Path $Path
    }
    catch {
        $normalized = $Path -replace '/', '\'
    }

    [char[]]$separators = @([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    $segments = $normalized.Split($separators, [System.StringSplitOptions]::RemoveEmptyEntries)

    foreach ($seg in $segments) {
        if (Test-IsRecycleBinOrTrashDirectoryName -DirectoryName $seg) {
            return $true
        }
    }

    return $false
}

function Resolve-ValidatedMediaDirectory {
    <#
    .SYNOPSIS
        Validates and normalizes a media directory path, enforcing optional existence, Recycle Bin / trash
        refusal, and optional rejected leaf directory name checks.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter()][bool]$MustExist = $true,
        [Parameter()][AllowEmptyString()][string]$RejectLeafName = "",
        [Parameter()][AllowEmptyString()][string]$LogFile = ""
    )

    if ($MustExist -and -not (Test-Path -LiteralPath $Path -PathType Container)) {
        $msg = "Directory does not exist: '$Path'"
        if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
            Write-SorterLog -Message $msg -Level "ERROR" -LogFile $LogFile
        }
        throw $msg
    }

    $rawTarget = if ($MustExist) { (Resolve-Path -LiteralPath $Path).Path } else { $Path }
    $normalized = Get-NormalizedPath -Path $rawTarget

    if (Test-IsRecycleBinOrTrashPath -Path $normalized) {
        $msg = "Refusing to run: path '$normalized' is inside a Recycle Bin or trash directory."
        if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
            Write-SorterLog -Message $msg -Level "ERROR" -LogFile $LogFile
        }
        throw $msg
    }

    if (-not [string]::IsNullOrWhiteSpace($RejectLeafName)) {
        $leaf = Split-Path -Path $normalized -Leaf
        if ($leaf -and $leaf.Equals($RejectLeafName, [System.StringComparison]::OrdinalIgnoreCase)) {
            $msg = "Refusing to run: path '$normalized' cannot target '$RejectLeafName' directly."
            if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                Write-SorterLog -Message $msg -Level "ERROR" -LogFile $LogFile
            }
            throw $msg
        }
    }

    return $normalized
}

function Get-MediaFilesSafe {
    <#
    .SYNOPSIS
        Iteratively enumerates media files under RootPath while safely skipping Recycle Bin / trash,
        dot-directories, optional DuplicateFolderName, reparse points, dot-files, and optional exclusions.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$RootPath,
        [Parameter()][bool]$Recurse = $true,
        [Parameter()][AllowEmptyCollection()][string[]]$IncludeExtensions = @(),
        [Parameter()][AllowEmptyString()][string]$DuplicateFolderName = "",
        [Parameter()][AllowEmptyCollection()][string[]]$ExcludedFileNames = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ExcludedExtensions = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$ExcludedFullPaths = @(),
        [Parameter()][bool]$SkipHiddenOrSystem = $true,
        [Parameter()][AllowEmptyString()][string]$LogFile = ""
    )

    $normRoot = Get-NormalizedPath -Path $RootPath
    $inclExts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $IncludeExtensions) { if (-not [string]::IsNullOrWhiteSpace($e)) { [void]$inclExts.Add($e.ToLowerInvariant()) } }

    $exclNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $ExcludedFileNames) { if (-not [string]::IsNullOrWhiteSpace($n)) { [void]$exclNames.Add($n) } }

    $exclExts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $ExcludedExtensions) { if (-not [string]::IsNullOrWhiteSpace($e)) { [void]$exclExts.Add($e.ToLowerInvariant()) } }

    $exclPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $ExcludedFullPaths) { if (-not [string]::IsNullOrWhiteSpace($p)) { [void]$exclPaths.Add((Get-NormalizedPath -Path $p)) } }

    $results = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
    $dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
    $dirStack.Push([System.IO.DirectoryInfo]::new($normRoot))

    while ($dirStack.Count -gt 0) {
        $currDir = $dirStack.Pop()
        if (Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) { continue }
        if (-not [string]::IsNullOrWhiteSpace($DuplicateFolderName) -and
            $currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

        try {
            foreach ($f in $currDir.GetFiles()) {
                if ($f.Name.StartsWith('.')) { continue }
                if ($SkipHiddenOrSystem -and [bool]($f.Attributes -band ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::System))) { continue }
                if ($exclNames.Count -gt 0 -and $exclNames.Contains($f.Name)) { continue }
                $ext = $f.Extension.ToLowerInvariant()
                if ($exclExts.Count -gt 0 -and $exclExts.Contains($ext)) { continue }
                if ($inclExts.Count -gt 0 -and -not $inclExts.Contains($ext)) { continue }
                if ($exclPaths.Count -gt 0 -and $exclPaths.Contains((Get-NormalizedPath -Path $f.FullName))) { continue }
                $results.Add($f)
            }
        }
        catch {
            if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                Write-SorterLog -Message "Cannot list files in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
            }
        }

        if ($Recurse) {
            try {
                $subDirs = $currDir.GetDirectories()
                for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
                    $sub = $subDirs[$idx]
                    if (Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) { continue }
                    if (-not [string]::IsNullOrWhiteSpace($DuplicateFolderName) -and
                        $sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                    if ([bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { continue }
                    $dirStack.Push($sub)
                }
            }
            catch {
                if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                    Write-SorterLog -Message "Cannot list subdirectories in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
                }
            }
        }
    }

    [System.IO.FileInfo[]]$sorted = @($results | Sort-Object -Property FullName)
    return $sorted
}

function Get-MediaDirectoriesSafe {
    <#
    .SYNOPSIS
        Iteratively enumerates normalized directory paths under RootPath while skipping ignored directories,
        optional DuplicateFolderName, and reparse points.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$RootPath,
        [Parameter()][bool]$Recurse = $true,
        [Parameter()][AllowEmptyString()][string]$DuplicateFolderName = "",
        [Parameter()][AllowEmptyString()][string]$LogFile = ""
    )

    $normRoot = Get-NormalizedPath -Path $RootPath
    $dirs = [System.Collections.Generic.List[string]]::new()
    $dirStack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
    $dirStack.Push([System.IO.DirectoryInfo]::new($normRoot))

    while ($dirStack.Count -gt 0) {
        $currDir = $dirStack.Pop()
        if (Test-IsIgnoredDirectoryName -DirectoryName $currDir.Name) { continue }
        if (-not [string]::IsNullOrWhiteSpace($DuplicateFolderName) -and
            $currDir.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

        $dirs.Add((Get-NormalizedPath -Path $currDir.FullName))

        if ($Recurse) {
            try {
                $subDirs = $currDir.GetDirectories()
                for ($idx = $subDirs.Length - 1; $idx -ge 0; $idx--) {
                    $sub = $subDirs[$idx]
                    if (Test-IsIgnoredDirectoryName -DirectoryName $sub.Name) { continue }
                    if (-not [string]::IsNullOrWhiteSpace($DuplicateFolderName) -and
                        $sub.Name.Equals($DuplicateFolderName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                    if ([bool]($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { continue }
                    $dirStack.Push($sub)
                }
            }
            catch {
                if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                    Write-SorterLog -Message "Cannot list subdirectories in '$($currDir.FullName)': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
                }
            }
        }
    }

    [string[]]$sorted = @($dirs | Sort-Object)
    return $sorted
}

function Get-NormalizedBaseName {
    <#
    .SYNOPSIS
        Normalizes a file's base name (without extension) by stripping OS copy markers and timestamp sequence suffixes.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$BaseName)

    $clean = $BaseName.Trim().ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($clean)) { return $clean }

    $timestampSeqPattern = '^(\d{4}-\d{2}-\d{2}[_\-]\d{6})(?:[_\-]\d{1,4})+$'
    $copyPattern = '(?i)(\s*-\s*(copy|kopia)(\s*\(\d+\)|\s+\d+)?|\s*[_\-\s]+(copy|kopia)(\s*\(\d+\)|\s*_\d+|\s+\d+)?|\s*\(\d+\)|\s*\[\d+\])$'

    $changed = $true
    while ($changed) {
        $changed = $false
        if ($clean -match $copyPattern) {
            $stripped = ($clean -replace $copyPattern, '').Trim()
            if (-not [string]::IsNullOrWhiteSpace($stripped) -and $stripped -ne $clean) {
                $clean = $stripped
                $changed = $true
            }
        }
        if ($clean -match $timestampSeqPattern) {
            $strippedTs = $Matches[1]
            if ($strippedTs -ne $clean) {
                $clean = $strippedTs
                $changed = $true
            }
        }
    }
    return $clean
}

function Get-AssociatedSidecarFiles {
    <#
    .SYNOPSIS
        Returns existing sidecar file paths (.xmp, .on1, .dop, .pp3) associated with a media file.
    #>
    param([Parameter(Mandatory = $true)][System.IO.FileInfo]$FileItem)

    $found = [System.Collections.Generic.List[string]]::new()
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($FileItem.Name)

    foreach ($scExt in @(".xmp", ".on1", ".dop", ".pp3")) {
        $exactSidecar = $FileItem.FullName + $scExt
        if ([System.IO.File]::Exists($exactSidecar)) {
            $found.Add((Get-NormalizedPath -Path $exactSidecar))
        }
        $stemSidecar = [System.IO.Path]::Combine($FileItem.DirectoryName, ($baseName + $scExt))
        if ([System.IO.File]::Exists($stemSidecar)) {
            $normStemSc = Get-NormalizedPath -Path $stemSidecar
            if (-not $found.Contains($normStemSc)) {
                $found.Add($normStemSc)
            }
        }
    }
    return ,$found
}

function Test-HasSidecarFile {
    param([Parameter(Mandatory = $true)][System.IO.FileInfo]$FileItem)
    return ((Get-AssociatedSidecarFiles -FileItem $FileItem).Count -gt 0)
}

function Get-StringSha256 {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$InputText)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($InputText))
        return ([System.BitConverter]::ToString($hashBytes) -replace '-', '')
    }
    finally {
        $sha.Dispose()
    }
}

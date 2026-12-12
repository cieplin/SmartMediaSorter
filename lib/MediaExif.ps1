#Requires -Version 7.0

<#
.SYNOPSIS
    ExifTool binary discovery, native .NET EXIF date parsing, batch EXIF extraction,
    deadlock-safe persistent ExifTool (-stay_open True) sessions, and XMP sidecar tag helpers.
#>

Set-StrictMode -Version Latest

function Test-ExifToolExecutable {
    <#
    .SYNOPSIS
        Verifies that an ExifTool binary path exists and can execute without OS loader errors.
    #>
    param([Parameter(Mandatory = $true)][string]$BinaryPath)

    $prevEap = $ErrorActionPreference
    try {
        $ErrorActionPreference = "Continue"
        $verOutput = & $BinaryPath -ver 2>$null
        if ($LASTEXITCODE -eq 0 -and -not [string]::IsNullOrWhiteSpace(($verOutput -join ""))) {
            return $true
        }
    }
    catch {
        return $false
    }
    finally {
        $ErrorActionPreference = $prevEap
    }
    return $false
}

function Resolve-ExifToolBinary {
    <#
    .SYNOPSIS
        Locates a working ExifTool executable from parameter, PATH, or common Windows/Linux install paths.
    #>
    param([string]$ConfiguredPath = "exiftool")

    $candidates = [System.Collections.Generic.List[string]]::new()

    $cmd = Get-Command -Name $ConfiguredPath -ErrorAction SilentlyContinue
    if ($null -ne $cmd -and $cmd.Source) {
        $candidates.Add($cmd.Source)
    }

    if (-not [string]::IsNullOrWhiteSpace($ConfiguredPath) -and (Test-Path -LiteralPath $ConfiguredPath -PathType Leaf)) {
        $candidates.Add((Resolve-Path -LiteralPath $ConfiguredPath).Path)
    }

    $fallbackPaths = [System.Collections.Generic.List[string]]::new()
    if ($IsWindows) {
        if ($env:LOCALAPPDATA) {
            $fallbackPaths.Add((Join-Path -Path $env:LOCALAPPDATA -ChildPath "Microsoft\WinGet\Links\exiftool.exe"))
            $fallbackPaths.Add((Join-Path -Path $env:LOCALAPPDATA -ChildPath "Programs\ExifToolGUI\exiftool.exe"))
        }
        $fallbackPaths.Add("C:\Windows\exiftool.exe")
    }
    else {
        $fallbackPaths.Add("/usr/bin/exiftool")
        $fallbackPaths.Add("/usr/local/bin/exiftool")
    }

    foreach ($fp in $fallbackPaths) {
        if ($fp -and (Test-Path -LiteralPath $fp -PathType Leaf)) {
            $candidates.Add($fp)
        }
    }

    foreach ($candidate in ($candidates | Select-Object -Unique)) {
        if (Test-ExifToolExecutable -BinaryPath $candidate) {
            return $candidate
        }
    }

    return $null
}

function ConvertFrom-ExifDateString {
    <#
    .SYNOPSIS
        Parses an EXIF date string into a [datetime] object, or returns $null if invalid.
    #>
    param([AllowNull()][object]$RawValue)

    if ($null -eq $RawValue) { return $null }

    $str = (([string]$RawValue) -replace '\x00', '').Trim()
    if ([string]::IsNullOrWhiteSpace($str) -or $str.StartsWith("0000")) { return $null }

    if ($str -match '^(\d{4}[-:]\d{2}[-:]\d{2}\s+\d{2}:\d{2}:\d{2})') {
        $str = $Matches[1] -replace '^(\d{4}):(\d{2}):(\d{2})', '$1-$2-$3'
    }

    $parsedDate = [datetime]::MinValue
    [string[]]$formats = @("yyyy-MM-dd HH:mm:ss", "yyyy:MM:dd HH:mm:ss")

    if ([datetime]::TryParseExact(
            $str,
            $formats,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None,
            [ref]$parsedDate
        )) {
        if ($parsedDate.Year -ge 1900 -and $parsedDate.Year -le 2100) {
            return $parsedDate
        }
    }

    return $null
}

function Get-DotNetExifDate {
    <#
    .SYNOPSIS
        Reads EXIF DateTimeOriginal (0x9003), CreateDate (0x9004), or ModifyDate (0x0132)
        directly from JPEG APP1 EXIF headers using shared Read-TiffUInt16 / Read-TiffUInt32 helpers.
    #>
    param([Parameter(Mandatory = $true)][string]$FilePath)

    $fs = $null
    try {
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $maxRead = [Math]::Min([int]$fs.Length, 131072)
        if ($maxRead -lt 16) { return $null }

        $buf = [byte[]]::new($maxRead)
        $bytesRead = $fs.Read($buf, 0, $maxRead)

        if ($buf[0] -eq 0xFF -and $buf[1] -eq 0xD8) {
            $pos = 2
            while ($pos + 4 -le $bytesRead) {
                if ($buf[$pos] -ne 0xFF) { break }
                $marker = $buf[$pos + 1]
                if ($marker -eq 0xFF) { $pos++; continue }
                if ($marker -eq 0xDA -or $marker -eq 0xD9) { break }

                $segLen = ([int]$buf[$pos + 2] -shl 8) -bor [int]$buf[$pos + 3]
                if ($segLen -lt 2) { break }

                if ($marker -eq 0xE1 -and ($pos + 10 -le $bytesRead) -and
                    $buf[$pos + 4] -eq 0x45 -and $buf[$pos + 5] -eq 0x78 -and
                    $buf[$pos + 6] -eq 0x69 -and $buf[$pos + 7] -eq 0x66 -and
                    $buf[$pos + 8] -eq 0x00 -and $buf[$pos + 9] -eq 0x00) {

                    $tiffStart = $pos + 10
                    if ($tiffStart + 8 -le $bytesRead) {
                        $isLe = ($buf[$tiffStart] -eq 0x49 -and $buf[$tiffStart + 1] -eq 0x49)
                        $ifd0RelOffset = Read-TiffUInt32 -Buffer $buf -Offset ($tiffStart + 4) -LittleEndian $isLe

                        $ifdOffsetsToScan = [System.Collections.Generic.Queue[int]]::new()
                        if ($ifd0RelOffset -ge 0 -and ($tiffStart + $ifd0RelOffset) -lt $bytesRead) {
                            $ifdOffsetsToScan.Enqueue([int]$ifd0RelOffset)
                        }
                        $foundDates = @{}

                        while ($ifdOffsetsToScan.Count -gt 0) {
                            $absIfd = $tiffStart + $ifdOffsetsToScan.Dequeue()
                            if ($absIfd + 2 -gt $bytesRead) { continue }

                            $entryCount = Read-TiffUInt16 -Buffer $buf -Offset $absIfd -LittleEndian $isLe
                            for ($i = 0; $i -lt $entryCount; $i++) {
                                $entryPos = $absIfd + 2 + ($i * 12)
                                if ($entryPos + 12 -gt $bytesRead) { break }

                                $tagId = Read-TiffUInt16 -Buffer $buf -Offset $entryPos -LittleEndian $isLe
                                $fieldType = Read-TiffUInt16 -Buffer $buf -Offset ($entryPos + 2) -LittleEndian $isLe
                                $valCount = Read-TiffUInt32 -Buffer $buf -Offset ($entryPos + 4) -LittleEndian $isLe
                                $valOffset = Read-TiffUInt32 -Buffer $buf -Offset ($entryPos + 8) -LittleEndian $isLe

                                if ($tagId -eq 0x08769 -and $valOffset -gt 0 -and ($tiffStart + $valOffset) -lt $bytesRead) {
                                    $ifdOffsetsToScan.Enqueue([int]$valOffset)
                                }
                                elseif (($tagId -eq 0x09003 -or $tagId -eq 0x09004 -or $tagId -eq 0x00132) -and $fieldType -eq 2 -and $valCount -ge 19) {
                                    $strAbsOffset = $tiffStart + $valOffset
                                    if ($strAbsOffset -ge 0 -and ($strAbsOffset + 19) -le $bytesRead) {
                                        $rawAscii = [System.Text.Encoding]::ASCII.GetString($buf, [int]$strAbsOffset, [int][Math]::Min($valCount, 20L))
                                        $parsed = ConvertFrom-ExifDateString -RawValue $rawAscii
                                        if ($null -ne $parsed) {
                                            $foundDates[[int]$tagId] = $parsed
                                        }
                                    }
                                }
                            }
                        }

                        if ($foundDates.ContainsKey(0x09003)) { return [PSCustomObject]@{ Date = $foundDates[0x09003]; Source = "EXIF:DateTimeOriginal" } }
                        if ($foundDates.ContainsKey(0x09004)) { return [PSCustomObject]@{ Date = $foundDates[0x09004]; Source = "EXIF:CreateDate" } }
                        if ($foundDates.ContainsKey(0x00132)) { return [PSCustomObject]@{ Date = $foundDates[0x00132]; Source = "EXIF:ModifyDate" } }
                    }
                }
                $pos += 2 + $segLen
            }
        }
    }
    catch {
        return $null
    }
    finally {
        if ($null -ne $fs) { $fs.Dispose() }
    }

    return $null
}

function Get-BatchExifMetadata {
    <#
    .SYNOPSIS
        Executes ExifTool once for the specified target paths and returns a hashtable mapping
        normalized file paths to EXIF date metadata objects.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$BinaryPath,
        [Parameter(Mandatory = $true)][string[]]$TargetPaths,
        [Parameter()][bool]$Recursive = $false
    )

    $metadataMap = @{}
    if ($null -eq $TargetPaths -or $TargetPaths.Count -eq 0) { return $metadataMap }

    $argsList = @("-q", "-q", "-j", "-d", "%Y-%m-%d %H:%M:%S", "-DateTimeOriginal", "-CreateDate", "-MediaCreateDate", "-TrackCreateDate")
    if ($Recursive) { $argsList += "-r" }
    $argsList += $TargetPaths

    $previousEncoding = [Console]::OutputEncoding
    $prevEap = $ErrorActionPreference
    $rawOutput = $null
    try {
        $ErrorActionPreference = "Continue"
        [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
        $rawOutput = & $BinaryPath @argsList 2>$null
    }
    catch {
        return $metadataMap
    }
    finally {
        [Console]::OutputEncoding = $previousEncoding
        $ErrorActionPreference = $prevEap
    }

    if ($null -eq $rawOutput) { return $metadataMap }

    $jsonText = ($rawOutput -join [Environment]::NewLine).Trim()
    if ([string]::IsNullOrWhiteSpace($jsonText) -or -not $jsonText.StartsWith("[")) { return $metadataMap }

    foreach ($item in (ConvertFrom-Json -InputObject $jsonText)) {
        if ($null -ne $item -and $null -ne $item.PSObject.Properties["SourceFile"] -and $item.SourceFile) {
            $metadataMap[(Get-NormalizedPath -Path ([string]$item.SourceFile))] = $item
        }
    }
    return $metadataMap
}

function Start-ExifToolStayOpenSession {
    <#
    .SYNOPSIS
        Starts a persistent ExifTool (-stay_open True) background process with continuous async
        StandardError draining to prevent OS pipe deadlocks.
    #>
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
    $stderrDrainTask = $proc.StandardError.BaseStream.CopyToAsync([System.IO.Stream]::Null)
    return [PSCustomObject]@{
        Process         = $proc
        StderrDrainTask = $stderrDrainTask
        CommandSeq      = 0
    }
}

function Invoke-ExifToolStayOpenCommand {
    <#
    .SYNOPSIS
        Executes a single command batch against a persistent ExifTool stay_open session with timeout protection.
    #>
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
    $sb = [System.Text.StringBuilder]::new(4096)
    $nl = [Environment]::NewLine

    while ($true) {
        $readTask = $Session.Process.StandardOutput.ReadLineAsync()
        if (-not $readTask.IsCompleted) {
            $remainingMs = $timeoutMs - [int]$stopwatch.ElapsedMilliseconds
            if ($remainingMs -le 0 -or -not $readTask.Wait($remainingMs)) {
                throw "ExifTool stay_open command timed out after ${TimeoutSeconds}s (seq=$seq)."
            }
        }

        $line = $readTask.GetAwaiter().GetResult()
        if ($null -eq $line) {
            throw "ExifTool stay_open process terminated unexpectedly."
        }
        if ($line.Trim() -eq $sentinel) {
            break
        }
        if ($sb.Length -gt 0) { [void]$sb.Append($nl) }
        [void]$sb.Append($line)
    }

    return $sb.ToString()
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
    catch {}
    finally {
        try { if (-not $Session.Process.HasExited) { $Session.Process.Kill() } } catch {}
        if ($null -ne $Session.PSObject.Properties["StderrDrainTask"] -and $null -ne $Session.StderrDrainTask) {
            try { [void]$Session.StderrDrainTask.Wait(1000) } catch {}
        }
        $Session.Process.Dispose()
    }
}

function Resolve-RawSidecarXmpPaths {
    <#
    .SYNOPSIS
        Resolves sidecar XMP path(s) for a native RAW file (BaseName, FullName, Both, or Auto).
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

function Read-XmpTagLists {
    <#
    .SYNOPSIS
        Reads XMP-dc:Subject and XMP-lr:HierarchicalSubject arrays from an XMP sidecar via stay_open session.
    #>
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$FilePath
    )

    $jsonOut = Invoke-ExifToolStayOpenCommand -Session $Session -Arguments @(
        "-q", "-q", "-j", "-charset", "filename=UTF8", "-XMP-dc:Subject", "-XMP-lr:HierarchicalSubject", $FilePath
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
    <#
    .SYNOPSIS
        Replaces XMP-dc:Subject and XMP-lr:HierarchicalSubject in a target XMP sidecar via stay_open session.
    #>
    param(
        [Parameter(Mandatory = $true)][PSCustomObject]$Session,
        [Parameter(Mandatory = $true)][string]$TargetXmpPath,
        [Parameter()][AllowEmptyCollection()][string[]]$Subjects = @(),
        [Parameter()][AllowEmptyCollection()][string[]]$HierarchicalSubject = @()
    )

    $args = [System.Collections.Generic.List[string]]::new()
    $args.Add("-m")
    $args.Add("-charset"); $args.Add("filename=UTF8")
    $args.Add("-charset"); $args.Add("iptc=UTF8")
    $args.Add("-codedcharacterset=utf8")
    $args.Add("-overwrite_original")
    $args.Add("-XMP-dc:Subject=")
    $args.Add("-XMP-lr:HierarchicalSubject=")
    foreach ($s in $Subjects) { $args.Add("-XMP-dc:Subject=$s") }
    foreach ($h in $HierarchicalSubject) { $args.Add("-XMP-lr:HierarchicalSubject=$h") }
    $args.Add($TargetXmpPath)
    $exifOut = Invoke-ExifToolStayOpenCommand -Session $Session -Arguments $args.ToArray()
    $trimmed = if ($null -ne $exifOut) { $exifOut.Trim() } else { "" }
    if ($trimmed -match '(?i)weren''t updated due to errors' -or ($trimmed -notmatch '(?i)\b1 image files? (?:updated|created|unchanged)')) {
        throw "ExifTool failed to write XMP tags to '$TargetXmpPath': $trimmed"
    }
}

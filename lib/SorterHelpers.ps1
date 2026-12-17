#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Pure helper functions used by SmartMediaSorter.ps1 (date resolution, DB record builders,
    sequence-name allocation, console summary).
#>

function Resolve-MediaPhotoDate {
    <#
    .SYNOPSIS
        Resolves the photo date: ExifTool batch entry -> native .NET EXIF reader -> LastWriteTime fallback.
        Returns an object with Date, Source and IsFallback.
    #>
    param(
        [Parameter(Mandatory = $true)][System.IO.FileInfo]$File,
        [Parameter()][AllowNull()][object]$ExifEntry,
        [Parameter(Mandatory = $true)][string]$LogFile
    )
    if ($null -ne $ExifEntry) {
        foreach ($tagName in @("DateTimeOriginal", "CreateDate", "MediaCreateDate", "TrackCreateDate")) {
            if ($null -ne $ExifEntry.PSObject.Properties[$tagName]) {
                $candidate = ConvertFrom-ExifDateString -RawValue $ExifEntry.$tagName
                if ($null -ne $candidate) {
                    return [PSCustomObject]@{ Date = $candidate; Source = "EXIF:$tagName"; IsFallback = $false }
                }
            }
        }
    }
    $dotNetExif = Get-DotNetExifDate -FilePath $File.FullName
    if ($null -ne $dotNetExif) {
        return [PSCustomObject]@{ Date = $dotNetExif.Date; Source = $dotNetExif.Source; IsFallback = $false }
    }
    Write-SorterLog -Message "No EXIF date found for '$($File.FullName)'. Using LastWriteTime ($($File.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')))." -Level "FALLBACK" -LogFile $LogFile
    return [PSCustomObject]@{ Date = $File.LastWriteTime; Source = "Fallback:LastWriteTime"; IsFallback = $true }
}

function New-SorterSourceRecord {
    param($File, [string]$DirectoryPath, [datetime]$PhotoDate, [string]$DateSource, $Sha256, [string]$LastAction, [string]$TargetPath)
    return @{
        DirectoryPath         = $DirectoryPath
        Length                = [long]$File.Length
        LastWriteTimeUtcTicks = [long]$File.LastWriteTimeUtc.Ticks
        PhotoDateIso          = $PhotoDate.ToString("yyyy-MM-dd HH:mm:ss")
        DateSource            = $DateSource
        Sha256                = $Sha256
        LastAction            = $LastAction
        TargetPath            = $TargetPath
    }
}

function New-SorterDestRecord {
    param([string]$Name, [string]$DirectoryPath, $Item, $Sha256)
    return @{
        Name                  = $Name
        DirectoryPath         = $DirectoryPath
        Length                = [long]$Item.Length
        LastWriteTimeUtcTicks = [long]$Item.LastWriteTimeUtc.Ticks
        Sha256                = $Sha256
    }
}

function Get-NextSequenceTarget {
    <#
    .SYNOPSIS
        Returns the lowest free "<prefix>_NNN<ext>" name (and path) in the month directory.
    #>
    param(
        [string]$TimestampPrefix, [string]$Extension, [string]$MonthDirectory,
        [System.Collections.Generic.HashSet[string]]$OccupiedNames
    )
    $seq = 0
    while ($true) {
        $name = "{0}_{1:D3}{2}" -f $TimestampPrefix, $seq, $Extension
        $path = Join-Path -Path $MonthDirectory -ChildPath $name
        if (-not $OccupiedNames.Contains($name) -and -not (Test-Path -LiteralPath $path -PathType Leaf)) {
            return [PSCustomObject]@{ Name = $name; Path = $path }
        }
        $seq++
    }
}

function Write-SorterSummary {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Stats, [bool]$NoDatabase)
    Write-Host ""
    Write-Host "=== SmartMediaSorter Summary ===" -ForegroundColor Cyan
    Write-Host "Total scanned       : $($Stats.TotalScanned)"
    Write-Host "Moved               : $($Stats.Moved)" -ForegroundColor Green
    Write-Host "Copied              : $($Stats.Copied)" -ForegroundColor Cyan
    Write-Host "Duplicates skipped  : $($Stats.DuplicatesSkipped)" -ForegroundColor Yellow
    Write-Host "Fallback date used  : $($Stats.FallbackDateUsed)"
    Write-Host "Database cache hits : $($Stats.CacheHits) (DirHash hits: $($Stats.DirectoryHashHits))" -ForegroundColor Gray
    if ($Stats.Contains("AuthorRawUpdated") -and (($Stats.AuthorRawUpdated + $Stats.AuthorJpgUpdated + $Stats.AuthorXmpUpdated) -gt 0)) {
        Write-Host "Author updated      : RAW=$($Stats.AuthorRawUpdated), JPG=$($Stats.AuthorJpgUpdated), XMP=$($Stats.AuthorXmpUpdated)" -ForegroundColor Cyan
    }
    Write-Host "Errors              : $($Stats.Errors)" -ForegroundColor $(if ($Stats.Errors -gt 0) { "Red" } else { "Gray" })
    Write-Host "Database file       : $(if ($NoDatabase) { '(disabled)' } else { $Stats.DatabasePath })"
    Write-Host "Log file            : $($Stats.LogPath)"
    Write-Host "================================" -ForegroundColor Cyan
}

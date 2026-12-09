#Requires -Version 7.0

<#
.SYNOPSIS
    Persistent JSON hash database (.smartmediasorter_db.json), directory state fingerprinting,
    and unified cached file hash lookup/update helpers.
#>

Set-StrictMode -Version Latest

function Set-DatabaseFileRecord {
    <#
    .SYNOPSIS
        Inserts or updates a file record in the persistent database (DestinationFiles if under
        ReferenceRoot or already in DestinationFiles, otherwise SourceFiles), preserving existing
        cached hashes and EXIF/tag metadata when Length and LastWriteTimeUtcTicks match.
    #>
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][System.IO.FileInfo]$FileItem,
        [Parameter()][string]$ReferenceRoot = "",
        [Parameter()][string]$Sha256 = $null,
        [Parameter()][string]$PayloadSha256 = $null,
        [Parameter()][string]$PerceptualHash = $null
    )

    $normFile = Get-NormalizedPath -Path $FileItem.FullName
    $normDir = Get-NormalizedPath -Path $FileItem.DirectoryName

    $isDest = $Database["DestinationFiles"].ContainsKey($normFile)
    if (-not $isDest -and -not [string]::IsNullOrWhiteSpace($ReferenceRoot)) {
        $normRef = Get-NormalizedPath -Path $ReferenceRoot
        $sepStr = [string][System.IO.Path]::DirectorySeparatorChar
        if ($normFile.StartsWith($normRef + $sepStr, [System.StringComparison]::OrdinalIgnoreCase) -or
            $normDir.Equals($normRef, [System.StringComparison]::OrdinalIgnoreCase)) {
            $isDest = $true
        }
    }

    $targetTableName = if ($isDest) { "DestinationFiles" } else { "SourceFiles" }
    $otherTableName = if ($isDest) { "SourceFiles" } else { "DestinationFiles" }
    $targetTable = $Database[$targetTableName]
    $otherTable = $Database[$otherTableName]

    $existingRec = $null
    if ($targetTable.ContainsKey($normFile)) {
        $existingRec = $targetTable[$normFile]
    }
    elseif ($otherTable.ContainsKey($normFile)) {
        $existingRec = $otherTable[$normFile]
        $otherTable.Remove($normFile)
    }

    $newRec = @{
        Name                  = $FileItem.Name
        DirectoryPath         = $normDir
        Length                = [long]$FileItem.Length
        LastWriteTimeUtcTicks = [long]$FileItem.LastWriteTimeUtc.Ticks
        Sha256                = $null
        PayloadSha256         = $null
        PerceptualHash        = $null
    }

    if ($null -ne $existingRec) {
        $sameState = (
            $existingRec.ContainsKey("Length") -and ($existingRec["Length"] -eq $FileItem.Length) -and
            $existingRec.ContainsKey("LastWriteTimeUtcTicks") -and ($existingRec["LastWriteTimeUtcTicks"] -eq $FileItem.LastWriteTimeUtc.Ticks)
        )
        if ($sameState) {
            foreach ($preservedKey in @("Sha256", "PayloadSha256", "PerceptualHash", "PhotoDateIso", "DateSource", "LastAction", "TargetPath", "Tags", "TaggedAtUtc", "TagProviderModel")) {
                if ($existingRec.ContainsKey($preservedKey) -and $null -ne $existingRec[$preservedKey]) {
                    $newRec[$preservedKey] = $existingRec[$preservedKey]
                }
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($Sha256)) { $newRec["Sha256"] = $Sha256 }
    if (-not [string]::IsNullOrWhiteSpace($PayloadSha256)) { $newRec["PayloadSha256"] = $PayloadSha256 }
    if (-not [string]::IsNullOrWhiteSpace($PerceptualHash)) { $newRec["PerceptualHash"] = $PerceptualHash }

    $targetTable[$normFile] = $newRec
    return $newRec
}

function Get-OrComputeCachedFileProperty {
    <#
    .SYNOPSIS
        Internal generic cache lookup/compute helper backing Get-CachedFileHash,
        Get-CachedImagePayloadHash, and Get-CachedImagePerceptualHash.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][hashtable]$SessionCache,
        [Parameter(Mandatory = $true)][ValidateSet("Sha256", "PayloadSha256", "PerceptualHash")][string]$PropertyName,
        [Parameter(Mandatory = $true)][scriptblock]$ComputeScript,
        [Parameter()][bool]$AllowNullSessionHit = $true,
        [Parameter()][System.Collections.IDictionary]$Database = $null,
        [Parameter()][System.Collections.IDictionary]$Stats = $null,
        [Parameter()][System.IO.FileInfo]$FileItem = $null,
        [Parameter()][string]$ReferenceRoot = ""
    )

    $norm = Get-NormalizedPath -Path $FilePath
    if ($SessionCache.ContainsKey($norm)) {
        if ($AllowNullSessionHit -or -not [string]::IsNullOrWhiteSpace($SessionCache[$norm])) {
            return $SessionCache[$norm]
        }
    }

    $preKey = "__precomputed__:$norm"
    if ($SessionCache.ContainsKey($preKey) -and -not [string]::IsNullOrWhiteSpace($SessionCache[$preKey])) {
        $preVal = [string]$SessionCache[$preKey]
        $SessionCache[$norm] = $preVal
        if ($null -ne $Database -and $null -ne $FileItem) {
            $recParams = @{ Database = $Database; FileItem = $FileItem; ReferenceRoot = $ReferenceRoot; $PropertyName = $preVal }
            [void](Set-DatabaseFileRecord @recParams)
        }
        return $preVal
    }

    if ($null -ne $Database) {
        foreach ($tableName in @("DestinationFiles", "SourceFiles")) {
            if ($Database[$tableName].ContainsKey($norm)) {
                $rec = $Database[$tableName][$norm]
                if ($rec.ContainsKey($PropertyName) -and -not [string]::IsNullOrWhiteSpace($rec[$PropertyName])) {
                    $isMatch = $true
                    if ($null -ne $FileItem -and $rec.ContainsKey("Length") -and $rec.ContainsKey("LastWriteTimeUtcTicks")) {
                        if ($rec["Length"] -ne $FileItem.Length -or $rec["LastWriteTimeUtcTicks"] -ne $FileItem.LastWriteTimeUtc.Ticks) {
                            $isMatch = $false
                        }
                    }
                    if ($isMatch) {
                        $SessionCache[$norm] = [string]$rec[$PropertyName]
                        if ($null -ne $Stats) { $Stats.CacheHits++ }
                        return $SessionCache[$norm]
                    }
                }
            }
        }
    }

    $computed = & $ComputeScript $norm
    $SessionCache[$norm] = $computed

    if (-not [string]::IsNullOrWhiteSpace($computed) -and $null -ne $Database) {
        if ($null -ne $FileItem) {
            $recParams = @{ Database = $Database; FileItem = $FileItem; ReferenceRoot = $ReferenceRoot; $PropertyName = $computed }
            [void](Set-DatabaseFileRecord @recParams)
        }
        else {
            if ($Database["DestinationFiles"].ContainsKey($norm)) {
                $Database["DestinationFiles"][$norm][$PropertyName] = $computed
            }
            if ($Database["SourceFiles"].ContainsKey($norm)) {
                $Database["SourceFiles"][$norm][$PropertyName] = $computed
            }
        }
    }

    return $computed
}

function Get-CachedImagePerceptualHash {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][hashtable]$PerceptualCache,
        [Parameter()][System.Collections.IDictionary]$Database = $null,
        [Parameter()][System.Collections.IDictionary]$Stats = $null,
        [Parameter()][System.IO.FileInfo]$FileItem = $null,
        [Parameter()][string]$ReferenceRoot = ""
    )

    return (Get-OrComputeCachedFileProperty `
        -FilePath $FilePath `
        -SessionCache $PerceptualCache `
        -PropertyName "PerceptualHash" `
        -ComputeScript { param($p) Get-ImagePerceptualHash -FilePath $p } `
        -AllowNullSessionHit $true `
        -Database $Database `
        -Stats $Stats `
        -FileItem $FileItem `
        -ReferenceRoot $ReferenceRoot)
}

function Get-CachedImagePayloadHash {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][hashtable]$PayloadCache,
        [Parameter()][System.Collections.IDictionary]$Database = $null,
        [Parameter()][System.Collections.IDictionary]$Stats = $null,
        [Parameter()][System.IO.FileInfo]$FileItem = $null,
        [Parameter()][string]$ReferenceRoot = ""
    )

    return (Get-OrComputeCachedFileProperty `
        -FilePath $FilePath `
        -SessionCache $PayloadCache `
        -PropertyName "PayloadSha256" `
        -ComputeScript { param($p) Get-ImagePayloadSha256 -FilePath $p } `
        -AllowNullSessionHit $true `
        -Database $Database `
        -Stats $Stats `
        -FileItem $FileItem `
        -ReferenceRoot $ReferenceRoot)
}

function Get-CachedFileHash {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][hashtable]$Cache,
        [Parameter()][System.Collections.IDictionary]$Database = $null,
        [Parameter()][System.Collections.IDictionary]$Stats = $null,
        [Parameter()][System.IO.FileInfo]$FileItem = $null,
        [Parameter()][string]$ReferenceRoot = ""
    )

    return (Get-OrComputeCachedFileProperty `
        -FilePath $FilePath `
        -SessionCache $Cache `
        -PropertyName "Sha256" `
        -ComputeScript { param($p) (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash } `
        -AllowNullSessionHit $false `
        -Database $Database `
        -Stats $Stats `
        -FileItem $FileItem `
        -ReferenceRoot $ReferenceRoot)
}

function Get-DirectoryStateHash {
    param([Parameter()][AllowNull()][object[]]$Files)

    if ($null -eq $Files -or $Files.Count -eq 0) {
        return (Get-StringSha256 -InputText "EMPTY_DIR")
    }

    $sortedEntries = @(
        $Files |
        Sort-Object -Property @{ Expression = { $_.Name.ToLowerInvariant() } } |
        ForEach-Object { "{0}|{1}|{2}" -f $_.Name.ToLowerInvariant(), $_.Length, $_.LastWriteTimeUtc.Ticks }
    )
    return (Get-StringSha256 -InputText ($sortedEntries -join "`n"))
}

function New-EmptySorterDatabase {
    return [ordered]@{
        Version                = 1
        UpdatedUtc             = [datetime]::UtcNow.ToString("o")
        SourceDirectories      = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        SourceFiles            = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        DestinationDirectories = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        DestinationFiles       = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    }
}

function Import-SorterDatabase {
    param(
        [Parameter(Mandatory = $true)][string]$DbFilePath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    $db = New-EmptySorterDatabase
    if (-not (Test-Path -LiteralPath $DbFilePath -PathType Leaf)) { return $db }

    try {
        $rawJson = Get-Content -LiteralPath $DbFilePath -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($rawJson)) { return $db }

        $parsed = ConvertFrom-Json -InputObject $rawJson
        if ($null -eq $parsed) { return $db }

        foreach ($sectionName in @("SourceDirectories", "SourceFiles", "DestinationDirectories", "DestinationFiles")) {
            $prop = $parsed.PSObject.Properties[$sectionName]
            if ($null -ne $prop -and $null -ne $prop.Value) {
                $targetTable = $db[$sectionName]
                foreach ($entryProp in $prop.Value.PSObject.Properties) {
                    $normKey = Get-NormalizedPath -Path $entryProp.Name
                    $entryHash = @{}
                    foreach ($subProp in $entryProp.Value.PSObject.Properties) {
                        $entryHash[$subProp.Name] = $subProp.Value
                    }
                    $targetTable[$normKey] = $entryHash
                }
            }
        }
    }
    catch {
        Write-SorterLog -Message "Failed to load database '$DbFilePath' ($($_.Exception.Message)). Rebuilding database in memory." -Level "WARN" -LogFile $LogFile
        return (New-EmptySorterDatabase)
    }

    return $db
}

function Export-SorterDatabase {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][string]$DbFilePath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )

    try {
        $Database["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $DbFilePath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        $jsonOutput = ConvertTo-Json -InputObject $Database -Depth 6
        [System.IO.File]::WriteAllText($DbFilePath, $jsonOutput, [System.Text.Encoding]::UTF8)
    }
    catch {
        Write-SorterLog -Message "Failed to save database to '$DbFilePath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile
    }
}

function Sync-DestinationMonthDirectory {
    param(
        [Parameter(Mandatory = $true)][string]$MonthDirPath,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][hashtable]$SessionMonthIndex,
        [Parameter(Mandatory = $true)][hashtable]$HashCache,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Stats
    )

    $normMonthDir = Get-NormalizedPath -Path $MonthDirPath
    if ($SessionMonthIndex.ContainsKey($normMonthDir)) {
        return ,$SessionMonthIndex[$normMonthDir]
    }

    $monthEntries = [System.Collections.Generic.List[object]]::new()
    if (-not (Test-Path -LiteralPath $normMonthDir -PathType Container)) {
        $SessionMonthIndex[$normMonthDir] = $monthEntries
        return ,$monthEntries
    }

    $diskFiles = @(Get-ChildItem -LiteralPath $normMonthDir -File -ErrorAction SilentlyContinue)
    $currentDirHash = Get-DirectoryStateHash -Files $diskFiles

    $dbDestDirs = $Database["DestinationDirectories"]
    $dbDestFiles = $Database["DestinationFiles"]

    $isDirHashMatch = $false
    if ($dbDestDirs.ContainsKey($normMonthDir)) {
        $savedDirInfo = $dbDestDirs[$normMonthDir]
        if ($savedDirInfo.ContainsKey("DirectoryHash") -and $savedDirInfo["DirectoryHash"] -eq $currentDirHash) {
            $isDirHashMatch = $true
            $Stats.DirectoryHashHits++
        }
    }

    $currentFileSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($df in $diskFiles) {
        $normDf = Get-NormalizedPath -Path $df.FullName
        [void]$currentFileSet.Add($normDf)
        [void](Set-DatabaseFileRecord -Database $Database -FileItem $df -ReferenceRoot $normMonthDir)

        $monthEntries.Add([PSCustomObject]@{
            FullName = $normDf
            Name     = $df.Name
            Length   = [long]$df.Length
        })
    }

    if (-not $isDirHashMatch) {
        $staleKeys = @(
            $dbDestFiles.Keys | Where-Object {
                $rec = $dbDestFiles[$_]
                $rec.ContainsKey("DirectoryPath") -and ($rec["DirectoryPath"] -eq $normMonthDir) -and (-not $currentFileSet.Contains($_))
            }
        )
        foreach ($sk in $staleKeys) { $dbDestFiles.Remove($sk) }
    }

    $dbDestDirs[$normMonthDir] = @{
        DirectoryHash = $currentDirHash
        FileCount     = $diskFiles.Count
        UpdatedUtc    = [datetime]::UtcNow.ToString("o")
    }

    $SessionMonthIndex[$normMonthDir] = $monthEntries
    return ,$monthEntries
}

function Update-DirectoryHashesOnDisk {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Database,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$SourceDirsToRefresh,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$DestDirsToRefresh,
        [Parameter()][string[]]$NormalizedExtensions = @()
    )

    foreach ($srcDir in $SourceDirsToRefresh) {
        if (Test-Path -LiteralPath $srcDir -PathType Container) {
            $remainingFiles = @(
                Get-ChildItem -LiteralPath $srcDir -File -ErrorAction SilentlyContinue |
                Where-Object { $NormalizedExtensions.Count -eq 0 -or ($NormalizedExtensions -contains $_.Extension.ToLowerInvariant()) }
            )
            $Database["SourceDirectories"][$srcDir] = @{
                DirectoryHash = (Get-DirectoryStateHash -Files $remainingFiles)
                FileCount     = $remainingFiles.Count
                UpdatedUtc    = [datetime]::UtcNow.ToString("o")
            }
        }
        else {
            $Database["SourceDirectories"].Remove($srcDir)
        }
    }

    foreach ($dstDir in $DestDirsToRefresh) {
        if (Test-Path -LiteralPath $dstDir -PathType Container) {
            $destFiles = @(Get-ChildItem -LiteralPath $dstDir -File -ErrorAction SilentlyContinue)
            $Database["DestinationDirectories"][$dstDir] = @{
                DirectoryHash = (Get-DirectoryStateHash -Files $destFiles)
                FileCount     = $destFiles.Count
                UpdatedUtc    = [datetime]::UtcNow.ToString("o")
            }
        }
        else {
            $Database["DestinationDirectories"].Remove($dstDir)
        }
    }
}

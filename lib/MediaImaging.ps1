#Requires -Version 7.0

<#
.SYNOPSIS
    Binary TIFF readers, metadata-stripped image payload SHA-256 hashing, 64-bit dHash perceptual
    signatures, RAW embedded JPEG preview extraction, and image resizing for AI vision APIs.
#>

Set-StrictMode -Version Latest

[System.AppContext]::SetSwitch("System.Drawing.EnableUnixSupport", $true)
Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue

function Read-TiffUInt16 {
    param([byte[]]$Buffer, [int]$Offset, [bool]$LittleEndian)
    if ($LittleEndian) { return [int][System.BitConverter]::ToUInt16($Buffer, $Offset) }
    return ([int]$Buffer[$Offset] -shl 8) -bor [int]$Buffer[$Offset + 1]
}

function Read-TiffUInt32 {
    param([byte[]]$Buffer, [int]$Offset, [bool]$LittleEndian)
    if ($LittleEndian) { return [long][System.BitConverter]::ToUInt32($Buffer, $Offset) }
    return ([long]$Buffer[$Offset] -shl 24) -bor ([long]$Buffer[$Offset + 1] -shl 16) -bor ([long]$Buffer[$Offset + 2] -shl 8) -bor [long]$Buffer[$Offset + 3]
}

function Read-TiffUIntArray {
    param(
        [byte[]]$Buffer,
        [int]$EntryOffset,
        [int]$FieldType,
        [long]$Count,
        [bool]$LittleEndian
    )

    $result = [System.Collections.Generic.List[long]]::new()
    if ($Count -le 0 -or $Count -gt 65536) { return ,$result }

    $elemSize = if ($FieldType -eq 3) { 2 } elseif ($FieldType -eq 4 -or $FieldType -eq 13) { 4 } else { 0 }
    if ($elemSize -eq 0) { return ,$result }

    $totalBytes = $Count * $elemSize
    $dataOffset = if ($totalBytes -le 4) { $EntryOffset + 8 } else {
        [int](Read-TiffUInt32 -Buffer $Buffer -Offset ($EntryOffset + 8) -LittleEndian $LittleEndian)
    }
    if ($dataOffset -lt 0 -or ($dataOffset + $totalBytes) -gt $Buffer.Length) { return ,$result }

    for ($i = 0; $i -lt $Count; $i++) {
        $pos = $dataOffset + ($i * $elemSize)
        $val = if ($elemSize -eq 2) { [long](Read-TiffUInt16 -Buffer $Buffer -Offset $pos -LittleEndian $LittleEndian) }
               else { Read-TiffUInt32 -Buffer $Buffer -Offset $pos -LittleEndian $LittleEndian }
        $result.Add($val)
    }
    return ,$result
}

function Get-ImagePayloadSha256 {
    <#
    .SYNOPSIS
        Computes a metadata-insensitive SHA-256 hash of the compressed/raw image stream for
        JPEG, WebP, PNG, and TIFF/DNG/RAW containers by skipping metadata segments.
    #>
    param([Parameter(Mandatory = $true)][string]$FilePath)

    $ext = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    $tiffBasedExts = @(".dng", ".tif", ".tiff", ".cr2", ".nef", ".arw", ".orf", ".pef")
    if ($ext -notin (@(".jpg", ".jpeg", ".webp", ".png") + $tiffBasedExts)) { return $null }

    try {
        $bytes = [System.IO.File]::ReadAllBytes($FilePath)
        if ($bytes.Length -lt 16) { return $null }

        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            # 1. JPEG (.jpg, .jpeg)
            if (($ext -eq ".jpg" -or $ext -eq ".jpeg") -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xD8) {
                $pos = 2
                $hashedAny = $false
                while ($pos + 2 -le $bytes.Length) {
                    if ($bytes[$pos] -ne 0xFF) { break }
                    while ($pos -lt $bytes.Length -and $bytes[$pos] -eq 0xFF) { $pos++ }
                    if ($pos -ge $bytes.Length) { break }

                    $marker = $bytes[$pos]; $pos++
                    if ($marker -eq 0xD9) { break }
                    if ($marker -eq 0xD8 -or $marker -eq 0x01 -or ($marker -ge 0xD0 -and $marker -le 0xD7)) { continue }
                    if ($pos + 2 -gt $bytes.Length) { break }

                    $segLen = ([int]$bytes[$pos] -shl 8) -bor [int]$bytes[$pos + 1]
                    if ($segLen -lt 2 -or ($pos + $segLen) -gt $bytes.Length) { break }

                    if ($marker -eq 0xDA) {
                        $scanDataStart = $pos + $segLen
                        $scanEnd = $bytes.Length
                        if ($bytes.Length -ge ($scanDataStart + 2) -and $bytes[$bytes.Length - 2] -eq 0xFF -and $bytes[$bytes.Length - 1] -eq 0xD9) {
                            $scanEnd = $bytes.Length - 2
                        }
                        else {
                            $searchIdx = $scanDataStart + 1
                            while ($searchIdx -lt $bytes.Length) {
                                $d9Pos = [Array]::IndexOf($bytes, [byte]0xD9, $searchIdx)
                                if ($d9Pos -lt 0) { break }
                                if ($bytes[$d9Pos - 1] -eq 0xFF) { $scanEnd = $d9Pos - 1; break }
                                $searchIdx = $d9Pos + 1
                            }
                        }
                        $totalScanBytes = $scanEnd - ($pos - 2)
                        if ($totalScanBytes -gt 0) {
                            [void]$sha.TransformBlock($bytes, $pos - 2, $totalScanBytes, $null, 0)
                            $hashedAny = $true
                        }
                        break
                    }

                    if (-not (($marker -ge 0xE0 -and $marker -le 0xEF) -or ($marker -eq 0xFE))) {
                        [void]$sha.TransformBlock($bytes, $pos - 2, $segLen + 2, $null, 0)
                        $hashedAny = $true
                    }
                    $pos += $segLen
                }
                if ($hashedAny) {
                    [void]$sha.TransformFinalBlock($bytes, 0, 0)
                    return ([System.BitConverter]::ToString($sha.Hash) -replace '-', '')
                }
                return $null
            }

            # 2. WebP (.webp)
            if ($ext -eq ".webp" -and $bytes.Length -ge 20 -and
                $bytes[0] -eq 0x52 -and $bytes[1] -eq 0x49 -and $bytes[2] -eq 0x46 -and $bytes[3] -eq 0x46 -and
                $bytes[8] -eq 0x57 -and $bytes[9] -eq 0x45 -and $bytes[10] -eq 0x42 -and $bytes[11] -eq 0x50) {
                $pos = 12; $hashedAny = $false
                while ($pos + 8 -le $bytes.Length) {
                    $chunkFourCC = [System.Text.Encoding]::ASCII.GetString($bytes, $pos, 4)
                    $chunkSize = [System.BitConverter]::ToInt32($bytes, $pos + 4)
                    if ($chunkSize -lt 0 -or ($pos + 8 + $chunkSize) -gt $bytes.Length) { break }
                    if ($chunkFourCC -in @("VP8 ", "VP8L", "ALPH", "ANMF")) {
                        [void]$sha.TransformBlock($bytes, $pos, 8 + $chunkSize, $null, 0)
                        $hashedAny = $true
                    }
                    $pos += 8 + $chunkSize + ($chunkSize % 2)
                }
                if ($hashedAny) {
                    [void]$sha.TransformFinalBlock($bytes, 0, 0)
                    return ([System.BitConverter]::ToString($sha.Hash) -replace '-', '')
                }
                return $null
            }

            # 3. PNG (.png)
            if ($ext -eq ".png" -and $bytes.Length -ge 24 -and
                $bytes[0] -eq 0x89 -and $bytes[1] -eq 0x50 -and $bytes[2] -eq 0x4E -and $bytes[3] -eq 0x47) {
                $pos = 8; $hashedAny = $false
                while ($pos + 12 -le $bytes.Length) {
                    $chunkLen = ([int]$bytes[$pos] -shl 24) -bor ([int]$bytes[$pos + 1] -shl 16) -bor ([int]$bytes[$pos + 2] -shl 8) -bor [int]$bytes[$pos + 3]
                    $chunkType = [System.Text.Encoding]::ASCII.GetString($bytes, $pos + 4, 4)
                    if ($chunkLen -lt 0 -or ($pos + 12 + $chunkLen) -gt $bytes.Length) { break }
                    if ($chunkType -in @("IHDR", "PLTE", "tRNS", "IDAT")) {
                        [void]$sha.TransformBlock($bytes, $pos + 4, 4 + $chunkLen, $null, 0)
                        $hashedAny = $true
                    }
                    if ($chunkType -eq "IEND") { break }
                    $pos += 12 + $chunkLen
                }
                if ($hashedAny) {
                    [void]$sha.TransformFinalBlock($bytes, 0, 0)
                    return ([System.BitConverter]::ToString($sha.Hash) -replace '-', '')
                }
                return $null
            }

            # 4. TIFF / DNG / RAW
            if ($ext -in $tiffBasedExts -and $bytes.Length -ge 16 -and
                (($bytes[0] -eq 0x49 -and $bytes[1] -eq 0x49 -and $bytes[2] -eq 0x2A -and $bytes[3] -eq 0x00) -or
                 ($bytes[0] -eq 0x4D -and $bytes[1] -eq 0x4D -and $bytes[2] -eq 0x00 -and $bytes[3] -eq 0x2A))) {
                $isLe = ($bytes[0] -eq 0x49)
                $ifd0Offset = [int](Read-TiffUInt32 -Buffer $bytes -Offset 4 -LittleEndian $isLe)
                $ifdQueue = [System.Collections.Generic.Queue[int]]::new()
                $visitedIfds = [System.Collections.Generic.HashSet[int]]::new()
                if ($ifd0Offset -ge 8 -and $ifd0Offset -lt $bytes.Length) { $ifdQueue.Enqueue($ifd0Offset) }

                $bestOffsets = $null; $bestByteCounts = $null; $bestTotalBytes = 0L
                while ($ifdQueue.Count -gt 0) {
                    $ifdOff = $ifdQueue.Dequeue()
                    if (-not $visitedIfds.Add($ifdOff) -or $ifdOff -lt 8 -or ($ifdOff + 2) -gt $bytes.Length) { continue }

                    $entryCount = Read-TiffUInt16 -Buffer $bytes -Offset $ifdOff -LittleEndian $isLe
                    if ($entryCount -le 0 -or $entryCount -gt 512) { continue }

                    $stripOffsets = $null; $stripCounts = $null; $tileOffsets = $null; $tileCounts = $null
                    for ($i = 0; $i -lt $entryCount; $i++) {
                        $ePos = $ifdOff + 2 + ($i * 12)
                        if (($ePos + 12) -gt $bytes.Length) { break }
                        $tag = Read-TiffUInt16 -Buffer $bytes -Offset $ePos -LittleEndian $isLe
                        $fType = Read-TiffUInt16 -Buffer $bytes -Offset ($ePos + 2) -LittleEndian $isLe
                        $vCount = Read-TiffUInt32 -Buffer $bytes -Offset ($ePos + 4) -LittleEndian $isLe

                        if ($tag -eq 0x014A) {
                            foreach ($so in (Read-TiffUIntArray -Buffer $bytes -EntryOffset $ePos -FieldType $fType -Count $vCount -LittleEndian $isLe)) {
                                if ($so -ge 8 -and $so -lt $bytes.Length) { $ifdQueue.Enqueue([int]$so) }
                            }
                        }
                        elseif ($tag -eq 0x0111) { $stripOffsets = Read-TiffUIntArray -Buffer $bytes -EntryOffset $ePos -FieldType $fType -Count $vCount -LittleEndian $isLe }
                        elseif ($tag -eq 0x0117) { $stripCounts  = Read-TiffUIntArray -Buffer $bytes -EntryOffset $ePos -FieldType $fType -Count $vCount -LittleEndian $isLe }
                        elseif ($tag -eq 0x0144) { $tileOffsets  = Read-TiffUIntArray -Buffer $bytes -EntryOffset $ePos -FieldType $fType -Count $vCount -LittleEndian $isLe }
                        elseif ($tag -eq 0x0145) { $tileCounts   = Read-TiffUIntArray -Buffer $bytes -EntryOffset $ePos -FieldType $fType -Count $vCount -LittleEndian $isLe }
                    }

                    $nextIfdPos = $ifdOff + 2 + ($entryCount * 12)
                    if (($nextIfdPos + 4) -le $bytes.Length) {
                        $nextIfdOff = [int](Read-TiffUInt32 -Buffer $bytes -Offset $nextIfdPos -LittleEndian $isLe)
                        if ($nextIfdOff -ge 8 -and $nextIfdOff -lt $bytes.Length) { $ifdQueue.Enqueue($nextIfdOff) }
                    }

                    foreach ($pair in @(@{ Offsets = $stripOffsets; Counts = $stripCounts }, @{ Offsets = $tileOffsets; Counts = $tileCounts })) {
                        $offs = $pair.Offsets; $cnts = $pair.Counts
                        if ($null -ne $offs -and $null -ne $cnts -and $offs.Count -gt 0 -and $offs.Count -eq $cnts.Count) {
                            $sumBytes = 0L; $validBlocks = $true
                            for ($j = 0; $j -lt $offs.Count; $j++) {
                                if ($offs[$j] -lt 8 -or $cnts[$j] -le 0 -or ($offs[$j] + $cnts[$j]) -gt $bytes.Length) { $validBlocks = $false; break }
                                $sumBytes += $cnts[$j]
                            }
                            if ($validBlocks -and $sumBytes -gt $bestTotalBytes) {
                                $bestTotalBytes = $sumBytes; $bestOffsets = $offs; $bestByteCounts = $cnts
                            }
                        }
                    }
                }

                if ($bestTotalBytes -gt 0 -and $null -ne $bestOffsets) {
                    for ($k = 0; $k -lt $bestOffsets.Count; $k++) {
                        [void]$sha.TransformBlock($bytes, [int]$bestOffsets[$k], [int]$bestByteCounts[$k], $null, 0)
                    }
                    [void]$sha.TransformFinalBlock($bytes, 0, 0)
                    return ([System.BitConverter]::ToString($sha.Hash) -replace '-', '')
                }
                return $null
            }
        }
        finally {
            $sha.Dispose()
        }
    }
    catch {
        return $null
    }
    return $null
}

function Get-BitmapPerceptualSignature {
    <#
    .SYNOPSIS
        Computes perceptual signature "<Orient>:<RGB3>:<dHash16>" from a System.Drawing.Image.
    #>
    param([Parameter(Mandatory = $true)][System.Drawing.Image]$Image)

    $w = $Image.Width; $h = $Image.Height
    if ($w -le 0 -or $h -le 0) { return $null }

    $diffRatio = [Math]::Abs($w - $h) / [double][Math]::Max($w, $h)
    $orient = if ($diffRatio -le 0.05) { "S" } elseif ($w -gt $h) { "L" } else { "P" }

    $smallBmp = [System.Drawing.Bitmap]::new(9, 8, [System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
    try {
        $gfx = [System.Drawing.Graphics]::FromImage($smallBmp)
        try {
            $gfx.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBilinear
            $gfx.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighSpeed
            $gfx.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
            $gfx.DrawImage($Image, 0, 0, 9, 8)
        }
        finally {
            $gfx.Dispose()
        }

        $lumGrid = [int[]]::new(72)
        [long]$sumR = 0; [long]$sumG = 0; [long]$sumB = 0
        for ($y = 0; $y -lt 8; $y++) {
            for ($x = 0; $x -lt 9; $x++) {
                $px = $smallBmp.GetPixel($x, $y)
                $r = [int]$px.R; $g = [int]$px.G; $b = [int]$px.B
                $sumR += $r; $sumG += $g; $sumB += $b
                $lumGrid[$y * 9 + $x] = (299 * $r + 587 * $g + 114 * $b)
            }
        }

        $avgR4 = [Math]::Min(15, [Math]::Max(0, [int](($sumR / 72) -shr 4)))
        $avgG4 = [Math]::Min(15, [Math]::Max(0, [int](($sumG / 72) -shr 4)))
        $avgB4 = [Math]::Min(15, [Math]::Max(0, [int](($sumB / 72) -shr 4)))

        [uint64]$dHash = 0UL; [uint64]$oneBit = 1UL; $bitIdx = 0
        for ($y = 0; $y -lt 8; $y++) {
            $rowOffset = $y * 9
            for ($x = 0; $x -lt 8; $x++) {
                if ($lumGrid[$rowOffset + $x] -gt $lumGrid[$rowOffset + $x + 1]) {
                    $dHash = $dHash -bor ($oneBit -shl $bitIdx)
                }
                $bitIdx++
            }
        }
        return ("{0}:{1:X1}{2:X1}{3:X1}:{4:X16}" -f $orient, $avgR4, $avgG4, $avgB4, $dHash)
    }
    finally {
        $smallBmp.Dispose()
    }
}

function Test-JpegHasEoiMarker {
    <#
    .SYNOPSIS
        Verifies that a JPEG byte range contains an End-Of-Image (FF D9) marker after SearchStart.
        Scans backwards from SearchEnd so valid JPEGs complete in 1 iteration while still supporting
        Motion Photos / trailing metadata after FF D9.
    #>
    param(
        [Parameter(Mandatory = $true)][byte[]]$Buffer,
        [Parameter()][int]$SearchStart = 2,
        [Parameter()][int]$SearchEnd = -1
    )
    $end = if ($SearchEnd -lt 0 -or $SearchEnd -gt $Buffer.Length) { $Buffer.Length } else { $SearchEnd }
    $start = [Math]::Max(0, $SearchStart)
    if (($end - $start) -lt 2) { return $false }
    for ($i = $end - 2; $i -ge $start; $i--) {
        if ($Buffer[$i] -eq 0xFF -and $Buffer[$i + 1] -eq 0xD9) {
            return $true
        }
    }
    return $false
}

function Test-IsStandardJpegStream {
    <#
    .SYNOPSIS
        Validates that a byte range is a standard 8-bit baseline/progressive JPEG (1-channel grayscale
        or 3-channel YCbCr with IDs 1,2,3) with a valid EOI marker before passing to GDI+/libjpeg.
    #>
    param(
        [Parameter(Mandatory = $true)][byte[]]$Buffer,
        [Parameter(Mandatory = $true)][int]$Start,
        [Parameter(Mandatory = $true)][int]$Length
    )

    $end = $Start + $Length
    if ($Start -lt 0 -or $Length -lt 32 -or $end -gt $Buffer.Length) { return $false }
    if ($Buffer[$Start] -ne 0xFF -or $Buffer[$Start + 1] -ne 0xD8) { return $false }

    $pos = $Start + 2; $foundValidSof = $false
    while (($pos + 4) -le $end) {
        if ($Buffer[$pos] -ne 0xFF) { return $false }
        while ($pos -lt $end -and $Buffer[$pos] -eq 0xFF) { $pos++ }
        if ($pos -ge $end) { return $false }

        $marker = $Buffer[$pos]; $pos++
        if ($marker -eq 0xD9) { return $false }
        if ($marker -eq 0xD8 -or $marker -eq 0x01 -or ($marker -ge 0xD0 -and $marker -le 0xD7)) { continue }
        if (($pos + 2) -gt $end) { return $false }

        $segLen = ([int]$Buffer[$pos] -shl 8) -bor [int]$Buffer[$pos + 1]
        if ($segLen -lt 2 -or ($pos + $segLen) -gt $end) { return $false }

        if ($marker -ge 0xC0 -and $marker -le 0xCF -and $marker -ne 0xC4 -and $marker -ne 0xC8 -and $marker -ne 0xCC) {
            if (($marker -ne 0xC0 -and $marker -ne 0xC2) -or $segLen -lt 11) { return $false }
            $precision = $Buffer[$pos + 2]
            $height = ([int]$Buffer[$pos + 3] -shl 8) -bor [int]$Buffer[$pos + 4]
            $width  = ([int]$Buffer[$pos + 5] -shl 8) -bor [int]$Buffer[$pos + 6]
            $nComp  = $Buffer[$pos + 7]
            if ($precision -ne 8 -or $height -lt 16 -or $width -lt 16) { return $false }
            if ($nComp -eq 1) { $foundValidSof = $true }
            elseif ($nComp -eq 3 -and $segLen -ge 17 -and $Buffer[$pos + 8] -eq 1 -and $Buffer[$pos + 11] -eq 2 -and $Buffer[$pos + 14] -eq 3) {
                $foundValidSof = $true
            }
            else { return $false }
        }
        elseif ($marker -eq 0xEE -and $segLen -ge 14) {
            if ($Buffer[$pos + 2] -eq 0x41 -and $Buffer[$pos + 3] -eq 0x64 -and $Buffer[$pos + 4] -eq 0x6F -and
                $Buffer[$pos + 5] -eq 0x62 -and $Buffer[$pos + 6] -eq 0x65 -and $Buffer[$pos + 13] -ne 1) {
                return $false
            }
        }
        elseif ($marker -eq 0xDA) {
            if (-not $foundValidSof) { return $false }
            $sosComp = $Buffer[$pos + 2]
            if ($sosComp -ne 1 -and $sosComp -ne 3) { return $false }
            return (Test-JpegHasEoiMarker -Buffer $Buffer -SearchStart ($pos + $segLen) -SearchEnd $end)
        }
        $pos += $segLen
    }
    return $false
}

function Invoke-SafeGdiPerceptualSignature {
    param(
        [Parameter(Mandatory = $true)][byte[]]$Buffer,
        [Parameter(Mandatory = $true)][int]$Start,
        [Parameter(Mandatory = $true)][int]$Length
    )

    $lockTarget = [System.Drawing.Bitmap]
    $lockTaken = $false
    try {
        [System.Threading.Monitor]::TryEnter($lockTarget, 30000, [ref]$lockTaken)
        if (-not $lockTaken) { return $null }

        $ms = [System.IO.MemoryStream]::new($Buffer, $Start, $Length, $false)
        try {
            $img = [System.Drawing.Image]::FromStream($ms, $false, $false)
            try { return (Get-BitmapPerceptualSignature -Image $img) }
            finally { $img.Dispose() }
        }
        finally { $ms.Dispose() }
    }
    catch { return $null }
    finally {
        if ($lockTaken) { [System.Threading.Monitor]::Exit($lockTarget) }
    }
}

function Find-EmbeddedJpegSlices {
    <#
    .SYNOPSIS
        Scans a RAW/DNG/TIFF byte buffer for valid embedded standard JPEG streams (>= MinLength bytes),
        returning [PSCustomObject]@{ Start; Length } slices sorted by Length descending.
        Safely terminates when encountering unclosed 0xFF 0xD8 0xFF sequences without 0xFF 0xD9.
    #>
    param(
        [Parameter(Mandatory = $true)][byte[]]$Buffer,
        [Parameter()][int]$MinLength = 2048
    )

    $candidates = [System.Collections.Generic.List[object]]::new()
    if ($null -eq $Buffer -or $Buffer.Length -lt [Math]::Max(32, $MinLength)) {
        return ,$candidates
    }

    $searchIdx = 0
    while ($searchIdx -lt ($Buffer.Length - 4)) {
        $ffPos = [Array]::IndexOf($Buffer, [byte]0xFF, $searchIdx)
        if ($ffPos -lt 0 -or ($ffPos + 3) -ge $Buffer.Length) { break }

        # Strictly advance outer cursor so unclosed markers never loop
        $searchIdx = $ffPos + 1

        if ($Buffer[$ffPos + 1] -eq 0xD8 -and $Buffer[$ffPos + 2] -eq 0xFF -and $Buffer[$ffPos + 3] -ge 0xC0 -and $Buffer[$ffPos + 3] -le 0xFE) {
            $searchIdx = $ffPos + 2
            $eoiSearch = $ffPos + 4
            $noMoreD9 = $false
            while ($eoiSearch -lt $Buffer.Length) {
                $d9Pos = [Array]::IndexOf($Buffer, [byte]0xD9, $eoiSearch)
                if ($d9Pos -lt 0) { $noMoreD9 = $true; break }
                if ($Buffer[$d9Pos - 1] -eq 0xFF) {
                    $candLen = ($d9Pos - $ffPos) + 1
                    if ($candLen -ge $MinLength -and (Test-IsStandardJpegStream -Buffer $Buffer -Start $ffPos -Length $candLen)) {
                        $candidates.Add([PSCustomObject]@{ Start = $ffPos; Length = $candLen })
                    }
                    $searchIdx = $d9Pos + 1
                    break
                }
                $eoiSearch = $d9Pos + 1
            }
            if ($noMoreD9 -or $eoiSearch -ge $Buffer.Length) { break }
        }
    }

    if ($candidates.Count -gt 1) {
        $sorted = [System.Collections.Generic.List[object]]::new()
        foreach ($item in ($candidates | Sort-Object -Property Length -Descending)) { $sorted.Add($item) }
        return ,$sorted
    }
    return ,$candidates
}

function Get-ImagePerceptualHash {
    param([Parameter(Mandatory = $true)][string]$FilePath)

    $ext = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    $directExts = @(".jpg", ".jpeg", ".png", ".bmp", ".gif")
    $rawPreviewExts = @(".dng", ".cr2", ".nef", ".arw", ".orf", ".pef", ".tif", ".tiff")
    if ($ext -notin ($directExts + $rawPreviewExts)) { return $null }

    try {
        $bytes = [System.IO.File]::ReadAllBytes($FilePath)
        if ($ext -in $directExts) {
            if (($ext -eq ".jpg" -or $ext -eq ".jpeg") -and -not (Test-IsStandardJpegStream -Buffer $bytes -Start 0 -Length $bytes.Length)) {
                return $null
            }
            return (Invoke-SafeGdiPerceptualSignature -Buffer $bytes -Start 0 -Length $bytes.Length)
        }

        $candidates = Find-EmbeddedJpegSlices -Buffer $bytes -MinLength 2048
        foreach ($cand in ($candidates | Select-Object -First 6)) {
            $sig = Invoke-SafeGdiPerceptualSignature -Buffer $bytes -Start $cand.Start -Length $cand.Length
            if (-not [string]::IsNullOrWhiteSpace($sig)) { return $sig }
        }
    }
    catch { return $null }
    return $null
}

function Get-PerceptualHashDistance {
    param(
        [Parameter(Mandatory = $true)][string]$HashA,
        [Parameter(Mandatory = $true)][string]$HashB
    )

    if ([string]::IsNullOrWhiteSpace($HashA) -or [string]::IsNullOrWhiteSpace($HashB)) { return 64 }
    if ($HashA.Equals($HashB, [System.StringComparison]::OrdinalIgnoreCase)) { return 0 }

    $partsA = $HashA -split ':'; $partsB = $HashB -split ':'
    if ($partsA.Count -ne 3 -or $partsB.Count -ne 3 -or $partsA[0] -ne $partsB[0]) { return 64 }

    $rgbA = $partsA[1]; $rgbB = $partsB[1]
    if ($rgbA.Length -eq 3 -and $rgbB.Length -eq 3) {
        $rDiff = [Math]::Abs([Convert]::ToInt32($rgbA.Substring(0, 1), 16) - [Convert]::ToInt32($rgbB.Substring(0, 1), 16))
        $gDiff = [Math]::Abs([Convert]::ToInt32($rgbA.Substring(1, 1), 16) - [Convert]::ToInt32($rgbB.Substring(1, 1), 16))
        $bDiff = [Math]::Abs([Convert]::ToInt32($rgbA.Substring(2, 1), 16) - [Convert]::ToInt32($rgbB.Substring(2, 1), 16))
        if ($rDiff -gt 2 -or $gDiff -gt 2 -or $bDiff -gt 2) { return 64 }
    }

    try {
        [uint64]$xor = [Convert]::ToUInt64($partsA[2], 16) -bxor [Convert]::ToUInt64($partsB[2], 16)
        $dist = 0
        while ($xor -ne 0UL) { $dist++; $xor = $xor -band ($xor - 1UL) }
        return $dist
    }
    catch { return 64 }
}

#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    RAW embedded-JPEG extraction and downscaled base64 preview helpers (split from MediaImaging.ps1).
#>

function Extract-EmbeddedJpegBytesFromRaw {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter()][string]$ExifToolBinary = ""
    )

    if (-not [string]::IsNullOrWhiteSpace($ExifToolBinary)) {
        foreach ($previewTag in @("-PreviewImage", "-JpgFromRaw", "-ThumbnailImage")) {
            $psi = [System.Diagnostics.ProcessStartInfo]::new()
            $psi.FileName = $ExifToolBinary
            $psi.ArgumentList.Add("-b"); $psi.ArgumentList.Add($previewTag); $psi.ArgumentList.Add($FilePath)
            $psi.UseShellExecute = $false
            $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true

            $proc = $null
            try {
                $proc = [System.Diagnostics.Process]::Start($psi)
                $stderrDrainTask = $proc.StandardError.BaseStream.CopyToAsync([System.IO.Stream]::Null)
                $ms = [System.IO.MemoryStream]::new()
                try {
                    $copyTask = $proc.StandardOutput.BaseStream.CopyToAsync($ms)
                    if (-not $copyTask.Wait(15000)) {
                        try { if (-not $proc.HasExited) { $proc.Kill() } } catch {}
                        continue
                    }
                    $proc.WaitForExit(5000) | Out-Null
                    try { [void]$stderrDrainTask.Wait(1000) } catch {}
                    $bytes = $ms.ToArray()
                    if ($bytes.Length -ge 2048 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xD8) { return ,$bytes }
                }
                finally {
                    try { if (-not $proc.HasExited) { $proc.Kill() } } catch {}
                    $ms.Dispose()
                }
            }
            catch {}
            finally { if ($null -ne $proc) { $proc.Dispose() } }
        }
    }

    try {
        $bytes = [System.IO.File]::ReadAllBytes($FilePath)
        $candidates = Find-EmbeddedJpegSlices -Buffer $bytes -MinLength 2048
        if ($candidates.Count -gt 0) {
            $best = $candidates[0]
            $slice = [byte[]]::new($best.Length)
            [Array]::Copy($bytes, $best.Start, $slice, 0, $best.Length)
            return ,$slice
        }
    }
    catch { return $null }
    return $null
}

function Get-ImageBytesFormat {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][byte[]]$Bytes)

    if ($null -eq $Bytes -or $Bytes.Length -lt 4) {
        return [PSCustomObject]@{ Format = "UNKNOWN"; MimeType = "application/octet-stream"; IsLocalLlmSafe = $false }
    }

    # JPEG: FF D8 FF (must also contain EOI marker FF D9 to catch truncated/corrupt files before libjpeg/Ollama)
    if ($Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xD8 -and $Bytes[2] -eq 0xFF) {
        if (-not (Test-JpegHasEoiMarker -Buffer $Bytes -SearchStart 2 -SearchEnd $Bytes.Length)) {
            return [PSCustomObject]@{ Format = "CORRUPT_JPEG"; MimeType = "application/octet-stream"; IsLocalLlmSafe = $false }
        }
        return [PSCustomObject]@{ Format = "JPEG"; MimeType = "image/jpeg"; IsLocalLlmSafe = $true }
    }
    # PNG: 89 50 4E 47 0D 0A 1A 0A
    if ($Bytes.Length -ge 8 -and $Bytes[0] -eq 0x89 -and $Bytes[1] -eq 0x50 -and $Bytes[2] -eq 0x4E -and $Bytes[3] -eq 0x47 -and
        $Bytes[4] -eq 0x0D -and $Bytes[5] -eq 0x0A -and $Bytes[6] -eq 0x1A -and $Bytes[7] -eq 0x0A) {
        return [PSCustomObject]@{ Format = "PNG"; MimeType = "image/png"; IsLocalLlmSafe = $true }
    }
    # GIF: GIF8
    if ($Bytes[0] -eq 0x47 -and $Bytes[1] -eq 0x49 -and $Bytes[2] -eq 0x46 -and $Bytes[3] -eq 0x38) {
        return [PSCustomObject]@{ Format = "GIF"; MimeType = "image/gif"; IsLocalLlmSafe = $true }
    }
    # BMP: BM
    if ($Bytes[0] -eq 0x42 -and $Bytes[1] -eq 0x4D) {
        return [PSCustomObject]@{ Format = "BMP"; MimeType = "image/bmp"; IsLocalLlmSafe = $true }
    }
    # RIFF containers: WebP vs AVI video
    if ($Bytes.Length -ge 12 -and $Bytes[0] -eq 0x52 -and $Bytes[1] -eq 0x49 -and $Bytes[2] -eq 0x46 -and $Bytes[3] -eq 0x46) {
        $fourCc = [System.Text.Encoding]::ASCII.GetString($Bytes, 8, 4)
        if ($fourCc -eq "WEBP") {
            return [PSCustomObject]@{ Format = "WEBP"; MimeType = "image/webp"; IsLocalLlmSafe = $false }
        }
        if ($fourCc -eq "AVI ") {
            return [PSCustomObject]@{ Format = "VIDEO"; MimeType = "video/x-msvideo"; IsLocalLlmSafe = $false }
        }
    }
    # TIFF: II*\0 or MM\0*
    if (($Bytes[0] -eq 0x49 -and $Bytes[1] -eq 0x49 -and $Bytes[2] -eq 0x2A -and $Bytes[3] -eq 0x00) -or
        ($Bytes[0] -eq 0x4D -and $Bytes[1] -eq 0x4D -and $Bytes[2] -eq 0x00 -and $Bytes[3] -eq 0x2A)) {
        return [PSCustomObject]@{ Format = "TIFF"; MimeType = "image/tiff"; IsLocalLlmSafe = $false }
    }
    # EBML (MKV / WebM video)
    if ($Bytes[0] -eq 0x1A -and $Bytes[1] -eq 0x45 -and $Bytes[2] -eq 0xDF -and $Bytes[3] -eq 0xA3) {
        return [PSCustomObject]@{ Format = "VIDEO"; MimeType = "video/x-matroska"; IsLocalLlmSafe = $false }
    }
    # ISOBMFF: ftyp at offset 4..7 (HEIC/HEIF/AVIF images vs MP4/MOV/M4V video)
    if ($Bytes.Length -ge 12 -and $Bytes[4] -eq 0x66 -and $Bytes[5] -eq 0x74 -and $Bytes[6] -eq 0x79 -and $Bytes[7] -eq 0x70) {
        $brand = [System.Text.Encoding]::ASCII.GetString($Bytes, 8, 4).ToLowerInvariant()
        if ($brand -in @("heic", "heix", "hevc", "hevx", "heim", "heis", "mif1", "msf1", "avif", "avis")) {
            return [PSCustomObject]@{ Format = "HEIC"; MimeType = "image/heic"; IsLocalLlmSafe = $false }
        }
        return [PSCustomObject]@{ Format = "VIDEO"; MimeType = "video/mp4"; IsLocalLlmSafe = $false }
    }

    return [PSCustomObject]@{ Format = "UNKNOWN"; MimeType = "application/octet-stream"; IsLocalLlmSafe = $false }
}

function Get-ResizedImageBase64 {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter()][int]$MaxDimension = 1024,
        [Parameter()][int]$JpegQuality = 85,
        [Parameter()][string]$ExifToolBinary = ""
    )

    $ext = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    $rawExts = @(".dng", ".cr2", ".cr3", ".nef", ".arw", ".orf", ".rw2", ".pef", ".srw", ".raf")

    [byte[]]$sourceBytes = $null
    $sourceKind = "Direct"
    if ($ext -in $rawExts) {
        $sourceBytes = Extract-EmbeddedJpegBytesFromRaw -FilePath $FilePath -ExifToolBinary $ExifToolBinary
        $sourceKind = "RawEmbeddedPreview"
        if ($null -eq $sourceBytes -or $sourceBytes.Length -eq 0) { return $null }
    }
    else {
        $sourceBytes = [System.IO.File]::ReadAllBytes($FilePath)
    }

    $sourceFmt = Get-ImageBytesFormat -Bytes $sourceBytes
    if ($sourceFmt.Format -in @("UNKNOWN", "VIDEO", "CORRUPT_JPEG")) {
        return $null
    }

    $mimeType = $sourceFmt.MimeType
    $resizedBytes = $null

    if ($IsWindows -and $MaxDimension -gt 0) {
        $lockTarget = [System.Drawing.Bitmap]; $lockTaken = $false
        $inMs = $null; $img = $null; $bmp = $null; $g = $null; $outMs = $null; $encParams = $null
        try {
            [System.Threading.Monitor]::TryEnter($lockTarget, 30000, [ref]$lockTaken)
            if ($lockTaken) {
                $inMs = [System.IO.MemoryStream]::new($sourceBytes)
                $img = [System.Drawing.Image]::FromStream($inMs, $false, $false)
                $longest = [Math]::Max($img.Width, $img.Height)
                if ($longest -gt $MaxDimension -or $mimeType -ne "image/jpeg") {
                    $scale = if ($longest -gt $MaxDimension) { [double]$MaxDimension / [double]$longest } else { 1.0 }
                    $newW = [Math]::Max(1, [int][Math]::Round($img.Width * $scale))
                    $newH = [Math]::Max(1, [int][Math]::Round($img.Height * $scale))
                    $bmp = [System.Drawing.Bitmap]::new($newW, $newH)
                    $g = [System.Drawing.Graphics]::FromImage($bmp)
                    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                    $g.DrawImage($img, 0, 0, $newW, $newH)

                    $outMs = [System.IO.MemoryStream]::new()
                    $jpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() |
                        Where-Object { $_.MimeType -eq "image/jpeg" } | Select-Object -First 1
                    if ($null -ne $jpegCodec) {
                        $encParams = [System.Drawing.Imaging.EncoderParameters]::new(1)
                        $encParams.Param[0] = [System.Drawing.Imaging.EncoderParameter]::new([System.Drawing.Imaging.Encoder]::Quality, [long]$JpegQuality)
                        $bmp.Save($outMs, $jpegCodec, $encParams)
                    }
                    else {
                        $bmp.Save($outMs, [System.Drawing.Imaging.ImageFormat]::Jpeg)
                    }
                    $resizedBytes = $outMs.ToArray()
                    $mimeType = "image/jpeg"
                }
            }
        }
        catch { $resizedBytes = $null }
        finally {
            if ($null -ne $encParams) { $encParams.Dispose() }
            if ($null -ne $outMs) { $outMs.Dispose() }
            if ($null -ne $g) { $g.Dispose() }
            if ($null -ne $bmp) { $bmp.Dispose() }
            if ($null -ne $img) { $img.Dispose() }
            if ($null -ne $inMs) { $inMs.Dispose() }
            if ($lockTaken) { [System.Threading.Monitor]::Exit($lockTarget) }
        }
    }

    $finalBytes = if ($null -ne $resizedBytes -and $resizedBytes.Length -gt 0) { $resizedBytes } else { $sourceBytes }
    $finalFmt = Get-ImageBytesFormat -Bytes $finalBytes
    if ($finalFmt.Format -in @("UNKNOWN", "VIDEO", "CORRUPT_JPEG")) {
        return $null
    }

    return [PSCustomObject]@{
        Base64         = [Convert]::ToBase64String($finalBytes)
        MimeType       = $finalFmt.MimeType
        DetectedFormat = $finalFmt.Format
        IsLocalLlmSafe = $finalFmt.IsLocalLlmSafe
        ByteLength     = $finalBytes.Length
        Source         = $sourceKind
    }
}

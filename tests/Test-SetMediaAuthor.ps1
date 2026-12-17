#Requires -Version 7.0

<#
.SYNOPSIS
    Automated integration tests for Set-MediaAuthor.ps1.

.DESCRIPTION
    Verifies:
      1. -WhatIf mode plans updates without modifying any RAW, JPG, or XMP files.
      2. Writes UTF-8 Author ("Łukasz Ciepliński") and auto-dated Copyright ("© <Year> Łukasz Ciepliński")
         directly to RAW (.dng, .nef), paired JPG/JPEG files, and existing XMP sidecars (<Base>.xmp & <Full>.xmp).
      3. Does NOT create new XMP sidecars when none exist, and does NOT touch unpaired standalone JPG files.
      4. Preserves existing non-empty author/copyright by default and overwrites only when -Force is passed.
      5. Idempotent on second run (AlreadyUpToDate, 0 writes).
      6. Parallel execution (-ThrottleLimit 4) and .smartmediasorter_db.json SHA-256 refresh.
#>

[CmdletBinding()]
param(
    [string]$ExifToolPath = "exiftool"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$repoRoot     = Split-Path -Path $PSScriptRoot -Parent
$authorScript = Join-Path -Path $repoRoot -ChildPath "Set-MediaAuthor.ps1"
. (Join-Path $repoRoot "SmartMediaCommon.ps1")

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "ASSERTION FAILED: $Message" }
    Write-Host "[PASS] $Message" -ForegroundColor Green
}

function New-MinimalJpegFile {
    param([string]$FilePath)
    $b64 = "/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA="
    $bytes = [byte[]]([Convert]::FromBase64String($b64) + [byte[]](0xFF, 0xD9))
    [System.IO.File]::WriteAllBytes($FilePath, $bytes)
}

function New-MinimalTiffRawFile {
    param([string]$FilePath)
    # Valid minimal 1x1 8-bit grayscale little-endian TIFF (ExifTool writes EXIF/XMP cleanly to .dng/.nef/.arw)
    $ms = [System.IO.MemoryStream]::new()
    $bw = [System.IO.BinaryWriter]::new($ms)
    try {
        # Header: II, 42, IFD0 offset = 8
        $bw.Write([byte]0x49); $bw.Write([byte]0x49)
        $bw.Write([uint16]42)
        $bw.Write([uint32]8)

        # 8 IFD entries (8 * 12 = 96 bytes) + 2 count + 4 nextIFD = 102 bytes -> pixel data at offset 110
        $bw.Write([uint16]8)
        # 256 ImageWidth = 1
        $bw.Write([uint16]256); $bw.Write([uint16]4); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # 257 ImageLength = 1
        $bw.Write([uint16]257); $bw.Write([uint16]4); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # 258 BitsPerSample = 8
        $bw.Write([uint16]258); $bw.Write([uint16]3); $bw.Write([uint32]1); $bw.Write([uint32]8)
        # 259 Compression = 1 (None)
        $bw.Write([uint16]259); $bw.Write([uint16]3); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # 262 PhotometricInterpretation = 1 (BlackIsZero)
        $bw.Write([uint16]262); $bw.Write([uint16]3); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # 273 StripOffsets = 110
        $bw.Write([uint16]273); $bw.Write([uint16]4); $bw.Write([uint32]1); $bw.Write([uint32]110)
        # 277 SamplesPerPixel = 1
        $bw.Write([uint16]277); $bw.Write([uint16]3); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # 279 StripByteCounts = 1
        $bw.Write([uint16]279); $bw.Write([uint16]4); $bw.Write([uint32]1); $bw.Write([uint32]1)
        # Next IFD = 0
        $bw.Write([uint32]0)
        # 1-byte pixel
        $bw.Write([byte]0x80)

        [System.IO.File]::WriteAllBytes($FilePath, $ms.ToArray())
    }
    finally {
        $bw.Dispose()
        $ms.Dispose()
    }
}

function Read-TagsJson {
    param([string]$ExifToolBin, [string]$FilePath)
    $prevEnc = [Console]::OutputEncoding
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    try {
        $out = & $ExifToolBin -q -q -j -charset filename=UTF8 -charset exif=UTF8 -charset iptc=UTF8 `
            -EXIF:Artist -XMP-dc:Creator -IPTC:By-line -EXIF:Copyright -XMP-dc:Rights -IPTC:CopyrightNotice $FilePath
        return ($out -join "`n" | ConvertFrom-Json)[0]
    }
    finally {
        [Console]::OutputEncoding = $prevEnc
    }
}

$resolvedExifTool = Resolve-ExifToolBinary -ConfiguredPath $ExifToolPath
if ($null -eq $resolvedExifTool) {
    throw "ExifTool is required to run Test-SetMediaAuthor.ps1."
}

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("SetMediaAuthor_Tests_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -Path $testRoot -ItemType Directory -Force | Out-Null

try {
    $subDir = Join-Path $testRoot "2021-07"
    New-Item -Path $subDir -ItemType Directory -Force | Out-Null

    # Pair 1: RAW (.dng) + paired .JPG + existing <BaseName>.xmp sidecar, dated 2021
    $raw1 = Join-Path $subDir "IMG_0001.dng"
    $jpg1 = Join-Path $subDir "IMG_0001.JPG"
    $xmp1 = Join-Path $subDir "IMG_0001.xmp"
    $testLog = Join-Path $testRoot "test_set_author.log"
    New-MinimalTiffRawFile -FilePath $raw1
    New-MinimalJpegFile -FilePath $jpg1
    & $resolvedExifTool -m -overwrite_original "-DateTimeOriginal=2021:07:15 10:20:30" $raw1 $jpg1 | Out-Null
    $xmpSkeleton = @'
<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">
   <dc:subject><rdf:Bag><rdf:li>wakacje</rdf:li></rdf:Bag></dc:subject>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>
'@
    [System.IO.File]::WriteAllText($xmp1, $xmpSkeleton, [System.Text.UTF8Encoding]::new($false))

    # Pair 2: RAW (.nef) + paired .jpeg, NO existing XMP sidecar, already has another Author
    $raw2 = Join-Path $subDir "IMG_0002.nef"
    $jpg2 = Join-Path $subDir "IMG_0002.jpeg"
    New-MinimalTiffRawFile -FilePath $raw2
    New-MinimalJpegFile -FilePath $jpg2
    & $resolvedExifTool -m -overwrite_original "-DateTimeOriginal=2023:05:10 12:00:00" "-EXIF:Artist=Jan Kowalski" "-XMP-dc:Creator=Jan Kowalski" "-EXIF:Copyright=© 2023 Jan Kowalski" "-XMP-dc:Rights=© 2023 Jan Kowalski" $raw2 | Out-Null
    & $resolvedExifTool -m -overwrite_original "-DateTimeOriginal=2023:05:10 12:00:00" "-EXIF:Artist=Jan Kowalski" "-XMP-dc:Creator=Jan Kowalski" "-IPTC:By-line=Jan Kowalski" "-EXIF:Copyright=© 2023 Jan Kowalski" "-XMP-dc:Rights=© 2023 Jan Kowalski" "-IPTC:CopyrightNotice=© 2023 Jan Kowalski" $jpg2 | Out-Null

    # Unpaired standalone JPG (must NOT be modified)
    $unpairedJpg = Join-Path $subDir "STANDALONE_0003.jpg"
    New-MinimalJpegFile -FilePath $unpairedJpg
    $unpairedShaBefore = (Get-FileHash -LiteralPath $unpairedJpg -Algorithm SHA256).Hash

    # Test 1: -WhatIf simulation
    Write-Host "`nTest 1: -WhatIf simulation leaves all files untouched..." -ForegroundColor Cyan
    $raw1ShaBefore = (Get-FileHash -LiteralPath $raw1 -Algorithm SHA256).Hash
    $jpg1ShaBefore = (Get-FileHash -LiteralPath $jpg1 -Algorithm SHA256).Hash
    $resWhatIf = & $authorScript -Path $testRoot -LogPath $testLog -WhatIf -PassThru
    Assert-True ($resWhatIf.RawFilesScanned -eq 2) "WhatIf scanned 2 RAW files"
    Assert-True ($resWhatIf.PairedJpgFound -eq 2) "WhatIf found 2 paired JPG/JPEG files (case-insensitive)"
    Assert-True ($resWhatIf.ExistingXmpFound -eq 1) "WhatIf found 1 existing XMP sidecar"
    Assert-True ($resWhatIf.WhatIfPlanned -eq 3) "WhatIf planned 3 updates (Pair 1: RAW + JPG + XMP)"
    Assert-True ($resWhatIf.SkippedExisting -eq 2) "WhatIf skipped 2 files with existing author (Pair 2)"
    Assert-True ((Get-FileHash -LiteralPath $raw1 -Algorithm SHA256).Hash -eq $raw1ShaBefore) "WhatIf did not modify RAW 1"
    Assert-True ((Get-FileHash -LiteralPath $jpg1 -Algorithm SHA256).Hash -eq $jpg1ShaBefore) "WhatIf did not modify JPG 1"

    # Test 2: Live run (parallel ThrottleLimit=4, default fill-empty-only)
    Write-Host "`nTest 2: Live run writes UTF-8 Author & auto-year Copyright, skips existing, ignores unpaired JPG..." -ForegroundColor Cyan
    $resLive = & $authorScript -Path $testRoot -LogPath $testLog -ThrottleLimit 4 -PassThru
    Assert-True ($resLive.Errors -eq 0) "Live run completed with 0 errors"
    Assert-True ($resLive.RawUpdated -eq 1) "Live run updated 1 RAW file (Pair 1)"
    Assert-True ($resLive.JpgUpdated -eq 1) "Live run updated 1 paired JPG file (Pair 1)"
    Assert-True ($resLive.XmpUpdated -eq 1) "Live run updated 1 existing XMP file (Pair 1)"
    Assert-True ($resLive.SkippedExisting -eq 2) "Live run preserved existing author on Pair 2 (2 files)"

    $tRaw1 = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $raw1
    $tJpg1 = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $jpg1
    $tXmp1 = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $xmp1
    Assert-True ($tRaw1.Artist -eq "Łukasz Ciepliński" -and $tRaw1.Creator -eq "Łukasz Ciepliński") "RAW 1 has UTF-8 EXIF:Artist and XMP-dc:Creator"
    Assert-True ($tRaw1.Copyright -eq "© 2021 Łukasz Ciepliński" -and $tRaw1.Rights -eq "© 2021 Łukasz Ciepliński") "RAW 1 has auto-dated 2021 Copyright"
    Assert-True ($tJpg1.Artist -eq "Łukasz Ciepliński" -and $tJpg1.Creator -eq "Łukasz Ciepliński" -and $tJpg1.'By-line' -eq "Łukasz Ciepliński") "JPG 1 has UTF-8 EXIF/XMP/IPTC Author"
    Assert-True ($tJpg1.Copyright -eq "© 2021 Łukasz Ciepliński" -and $tJpg1.Rights -eq "© 2021 Łukasz Ciepliński" -and $tJpg1.CopyrightNotice -eq "© 2021 Łukasz Ciepliński") "JPG 1 has auto-dated 2021 EXIF/XMP/IPTC Copyright"
    Assert-True ($tXmp1.Creator -eq "Łukasz Ciepliński" -and $tXmp1.Rights -eq "© 2021 Łukasz Ciepliński") "Existing XMP 1 has updated XMP-dc:Creator and inherited 2021 XMP-dc:Rights"

    # Verify Pair 2 was preserved, no new XMP created for Pair 2, and standalone JPG untouched
    $tRaw2 = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $raw2
    Assert-True ($tRaw2.Artist -eq "Jan Kowalski") "Pair 2 existing author was preserved without -Force"
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $subDir "IMG_0002.xmp"))) "No new <BaseName>.xmp sidecar created for Pair 2"
    Assert-True (-not (Test-Path -LiteralPath ($raw2 + ".xmp"))) "No new <FullName>.xmp sidecar created for Pair 2"
    Assert-True ((Get-FileHash -LiteralPath $unpairedJpg -Algorithm SHA256).Hash -eq $unpairedShaBefore) "Unpaired standalone JPG was not modified"

    # Verify .smartmediasorter_db.json was updated with fresh SHA-256
    $dbPath = Join-Path $testRoot ".smartmediasorter_db.json"
    Assert-True (Test-Path -LiteralPath $dbPath -PathType Leaf) ".smartmediasorter_db.json was written"
    $db = Import-SorterDatabase -DbFilePath $dbPath -LogFile $testLog
    $raw1ShaAfter = (Get-FileHash -LiteralPath $raw1 -Algorithm SHA256).Hash
    $normRaw1 = Get-NormalizedPath -Path $raw1
    Assert-True ($db["DestinationFiles"].ContainsKey($normRaw1) -and $db["DestinationFiles"][$normRaw1]["Sha256"] -eq $raw1ShaAfter) "Database contains refreshed SHA-256 for modified RAW 1"

    # Test 3: Idempotency check (re-run without -Force)
    Write-Host "`nTest 3: Idempotent re-run makes 0 writes..." -ForegroundColor Cyan
    $resIdem = & $authorScript -Path $testRoot -LogPath $testLog -ThrottleLimit 4 -PassThru
    Assert-True ($resIdem.RawUpdated -eq 0 -and $resIdem.JpgUpdated -eq 0 -and $resIdem.XmpUpdated -eq 0) "Idempotent re-run performed 0 writes"
    Assert-True ($resIdem.AlreadyUpToDate -eq 3) "Pair 1 (RAW + JPG + XMP) reported as AlreadyUpToDate"
    Assert-True ($resIdem.SkippedExisting -eq 2) "Pair 2 still reported as SkippedExisting"

    # Test 4: -Force overwrites existing author/copyright on Pair 2
    Write-Host "`nTest 4: -Force overwrites existing author/copyright on Pair 2..." -ForegroundColor Cyan
    $resForce = & $authorScript -Path $testRoot -LogPath $testLog -Force -ThrottleLimit 1 -PassThru
    Assert-True ($resForce.Errors -eq 0) "-Force run completed with 0 errors"
    Assert-True ($resForce.RawUpdated -eq 1 -and $resForce.JpgUpdated -eq 1) "-Force updated Pair 2 RAW + JPG"
    Assert-True ($resForce.AlreadyUpToDate -eq 3) "Pair 1 remained AlreadyUpToDate under -Force"

    $tRaw2After = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $raw2
    $tJpg2After = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $jpg2
    Assert-True ($tRaw2After.Artist -eq "Łukasz Ciepliński" -and $tRaw2After.Copyright -eq "© 2023 Łukasz Ciepliński") "Pair 2 RAW overwritten with Łukasz Ciepliński and © 2023"
    Assert-True ($tJpg2After.Artist -eq "Łukasz Ciepliński" -and $tJpg2After.'By-line' -eq "Łukasz Ciepliński" -and $tJpg2After.CopyrightNotice -eq "© 2023 Łukasz Ciepliński") "Pair 2 JPG overwritten with Łukasz Ciepliński and © 2023"

    # Test 5: SmartMediaSorter.ps1 automatically runs Set-MediaAuthor as standard post-sort step
    Write-Host "`nTest 5: SmartMediaSorter.ps1 runs Set-MediaAuthor automatically after sorting RAW + JPG..." -ForegroundColor Cyan
    $sorterScript = Join-Path -Path $repoRoot -ChildPath "SmartMediaSorter.ps1"
    $sortSrc = Join-Path $testRoot "sort_src"
    $sortDst = Join-Path $testRoot "sort_dst"
    New-Item -Path $sortSrc, $sortDst -ItemType Directory -Force | Out-Null

    $srcRaw = Join-Path $sortSrc "P1000100.dng"
    $srcJpg = Join-Path $sortSrc "P1000100.jpg"
    New-MinimalTiffRawFile -FilePath $srcRaw
    New-MinimalJpegFile -FilePath $srcJpg
    & $resolvedExifTool -m -overwrite_original "-DateTimeOriginal=2022:08:20 14:30:05" $srcRaw $srcJpg | Out-Null

    $sortStats = & $sorterScript -SourcePath $sortSrc -DestinationPath $sortDst -ExifToolPath $resolvedExifTool -LogPath $testLog -PassThru
    Assert-True ($sortStats.Errors -eq 0 -and $sortStats.Moved -eq 2) "SmartMediaSorter moved 2 files (RAW + JPG) with 0 errors"
    Assert-True ($sortStats.AuthorRawUpdated -eq 1 -and $sortStats.AuthorJpgUpdated -eq 1) "Post-sort Set-MediaAuthor updated 1 RAW and 1 paired JPG automatically"

    $sortedRaw = Join-Path $sortDst "2022/2022-08/2022-08-20_143005_000.dng"
    $sortedJpg = Join-Path $sortDst "2022/2022-08/2022-08-20_143005_000.jpg"
    $tSortedRaw = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $sortedRaw
    $tSortedJpg = Read-TagsJson -ExifToolBin $resolvedExifTool -FilePath $sortedJpg
    Assert-True ($tSortedRaw.Artist -eq "Łukasz Ciepliński" -and $tSortedRaw.Copyright -eq "© 2022 Łukasz Ciepliński") "Sorted RAW received automatic Author & 2022 Copyright"
    Assert-True ($tSortedJpg.Artist -eq "Łukasz Ciepliński" -and $tSortedJpg.'By-line' -eq "Łukasz Ciepliński" -and $tSortedJpg.CopyrightNotice -eq "© 2022 Łukasz Ciepliński") "Sorted paired JPG received automatic Author & 2022 Copyright"

    $sortDb = Import-SorterDatabase -DbFilePath (Join-Path $sortDst ".smartmediasorter_db.json") -LogFile $testLog
    $normSortedRaw = Get-NormalizedPath -Path $sortedRaw
    $sortedRawSha = (Get-FileHash -LiteralPath $sortedRaw -Algorithm SHA256).Hash
    Assert-True ($sortDb["DestinationFiles"].ContainsKey($normSortedRaw) -and $sortDb["DestinationFiles"][$normSortedRaw]["Sha256"] -eq $sortedRawSha) "Post-sort database SHA-256 matches updated RAW"

    Write-Host "`nALL SET-MEDIAAUTHOR TESTS PASSED SUCCESSFULLY!" -ForegroundColor Green
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}

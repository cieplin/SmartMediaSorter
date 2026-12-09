#Requires -Version 7.0

<#
.SYNOPSIS
    Thin facade preserving the historical SmartMediaCommon.ps1 API.
    The implementation lives in lib/Media*.ps1 (core, database, imaging, EXIF).
    Dot-source this file exactly as before: . "$PSScriptRoot/SmartMediaCommon.ps1"
#>

Set-StrictMode -Version Latest

$script:SmartMediaLibDir = Join-Path -Path $PSScriptRoot -ChildPath 'lib'
foreach ($__module in 'MediaCore.ps1', 'MediaDatabase.ps1', 'MediaImaging.ps1', 'MediaRawPreview.ps1', 'MediaExif.ps1') {
    . (Join-Path -Path $script:SmartMediaLibDir -ChildPath $__module)
}

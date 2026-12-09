#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Interactive directory navigator for the TUI (split from TuiEngine.ps1).
#>

function Select-TuiDirectory {
    param(
        [Parameter(Mandatory = $true)][string]$InitialPath,
        [Parameter()][string]$Title = "",
        [Parameter(Mandatory = $true)][hashtable]$Config
    )

    $currentDir = $InitialPath
    while (-not [string]::IsNullOrWhiteSpace($currentDir) -and -not (Test-Path -LiteralPath $currentDir -PathType Container)) {
        $parentCandidate = Split-Path -Path $currentDir -Parent
        if ([string]::IsNullOrWhiteSpace($parentCandidate) -or $parentCandidate -eq $currentDir) { break }
        $currentDir = $parentCandidate
    }
    if ([string]::IsNullOrWhiteSpace($currentDir) -or -not (Test-Path -LiteralPath $currentDir -PathType Container)) {
        $currentDir = (Get-Location).Path
    }
    $currentDir = (Resolve-Path -LiteralPath $currentDir).Path
    $selectedIdx = 0

    while ($true) {
        Clear-TuiScreen
        $hdrTitle = if ([string]::IsNullOrWhiteSpace($Title)) { $currentDir } else { $Title }
        Write-TuiHeader -Config $Config -Subtitle (Get-TuiText -Key "DirPickerHeader" -FormatArgs @($hdrTitle))
        Write-Host ("  {0}: " -f (Get-TuiText -Key "DirCurrent")) -NoNewline -ForegroundColor Gray
        Write-Host $currentDir -ForegroundColor Cyan
        Write-Host ""

        $entries = [System.Collections.Generic.List[hashtable]]::new()
        $dirInfo = [System.IO.DirectoryInfo]::new($currentDir)
        if ($null -ne $dirInfo.Parent) {
            $entries.Add(@{ IsParent = $true; Label = (Get-TuiText -Key "DirParent"); Path = $dirInfo.Parent.FullName })
        }

        try {
            $subDirs = @($dirInfo.EnumerateDirectories() | Where-Object {
                -not (Test-IsIgnoredDirectoryName -DirectoryName $_.Name)
            } | Sort-Object -Property Name)
            foreach ($sd in $subDirs) {
                $entries.Add(@{ IsParent = $false; Label = ("[{0}]" -f $sd.Name); Path = $sd.FullName })
            }
        }
        catch { }

        if ($entries.Count -eq 0) {
            Write-Host ("    {0}" -f (Get-TuiText -Key "DirNoSubfolders")) -ForegroundColor DarkGray
        }
        else {
            if ($selectedIdx -ge $entries.Count) { $selectedIdx = $entries.Count - 1 }
            if ($selectedIdx -lt 0) { $selectedIdx = 0 }
            $windowSize = 14
            $startIdx = [Math]::Max(0, [Math]::Min($selectedIdx - 6, $entries.Count - $windowSize))
            $endIdx = [Math]::Min($entries.Count - 1, $startIdx + $windowSize - 1)
            for ($i = $startIdx; $i -le $endIdx; $i++) {
                $marker = if ($i -eq $selectedIdx) { " >" } else { "  " }
                $fg = if ($i -eq $selectedIdx) { "Cyan" } else { "Gray" }
                Write-Host ("{0} {1,2}. {2}" -f $marker, ($i + 1), $entries[$i].Label) -ForegroundColor $fg
            }
        }

        Write-Host ""
        Write-Host ("  {0}" -f (Get-TuiText -Key "DirPickerFooter")) -ForegroundColor DarkYellow
        $act = Read-TuiInputAction

        if ($act.Kind -in @("Back", "EOF") -or ($act.Kind -eq "Hotkey" -and $act.Key -eq "Q")) {
            return $InitialPath
        }
        elseif ($act.Kind -eq "Up" -and $entries.Count -gt 0) {
            $selectedIdx = ($selectedIdx - 1 + $entries.Count) % $entries.Count
        }
        elseif ($act.Kind -eq "Down" -and $entries.Count -gt 0) {
            $selectedIdx = ($selectedIdx + 1) % $entries.Count
        }
        elseif ($act.Kind -in @("Enter", "Space") -and $entries.Count -gt 0) {
            $currentDir = $entries[$selectedIdx].Path
            $selectedIdx = 0
        }
        elseif ($act.Kind -eq "Number" -and $act.Number -ge 1 -and $act.Number -le $entries.Count) {
            $currentDir = $entries[$act.Number - 1].Path
            $selectedIdx = 0
        }
        elseif ($act.Kind -eq "Hotkey") {
            switch ($act.Key) {
                ".." {
                    if ($null -ne $dirInfo.Parent) { $currentDir = $dirInfo.Parent.FullName; $selectedIdx = 0 }
                }
                "S" { return (Get-NormalizedPath -Path $currentDir) }
                "D" {
                    $roots = Get-TuiDriveRoots
                    Write-Host ""
                    for ($r = 0; $r -lt $roots.Count; $r++) {
                        Write-Host ("    {0}. {1}" -f ($r + 1), $roots[$r]) -ForegroundColor Cyan
                    }
                    $pick = Read-TuiLine -Prompt (Get-TuiText -Key "DirDrivePrompt" -FormatArgs @($roots.Count))
                    if (-not [string]::IsNullOrWhiteSpace($pick) -and $pick.Trim() -match '^\d+$') {
                        $rIdx = [int]$pick.Trim() - 1
                        if ($rIdx -ge 0 -and $rIdx -lt $roots.Count) {
                            $currentDir = $roots[$rIdx]; $selectedIdx = 0
                        }
                    }
                }
                "E" {
                    $typed = Read-TuiLine -Prompt (Get-TuiText -Key "DirManualPrompt")
                    if (-not [string]::IsNullOrWhiteSpace($typed)) {
                        $cleaned = $typed.Trim().Trim('"').Trim("'")
                        if (Test-IsRecycleBinOrTrashPath -Path $cleaned) {
                            Write-Host ("  {0}" -f (Get-TuiText -Key "DirTrashBlocked")) -ForegroundColor Red
                            Read-TuiPause
                        }
                        elseif (Test-Path -LiteralPath $cleaned -PathType Container) {
                            return (Get-NormalizedPath -Path $cleaned)
                        }
                        else {
                            $ans = Read-TuiLine -Prompt (Get-TuiText -Key "DirCreatePrompt" -FormatArgs @($cleaned))
                            $choice = if ($null -eq $ans) { "N" } else { $ans.Trim().ToUpperInvariant() }
                            if ($choice -eq "Y") {
                                [void](New-Item -ItemType Directory -Path $cleaned -Force)
                                Write-Host ("  {0}" -f (Get-TuiText -Key "DirCreatedOk" -FormatArgs @($cleaned))) -ForegroundColor Green
                                return (Get-NormalizedPath -Path $cleaned)
                            }
                            elseif ($choice -eq "U") {
                                return (Get-NormalizedPath -Path $cleaned)
                            }
                        }
                    }
                }
            }
        }
    }
}

<#
.SYNOPSIS
    Main menu for the Automations repo.

.DESCRIPTION
    Finds every *.ps1 script inside the category folders (Okta, Weekly Report)
    and lists them as numbered options. Pick a number to run that script.
    New scripts appear automatically - just drop them into a category folder
    and press R to rescan.

.NOTES
    Launch with menu.bat (double-click) or:
    powershell -NoProfile -ExecutionPolicy Bypass -File .\menu.ps1
#>

$ErrorActionPreference = 'Stop'
$Root = $PSScriptRoot

# Category folders under the repo root. Add a new folder name here to expose it in the menu.
$Categories = @('Okta', 'Weekly Report')

function Get-AutomationScripts {
    $found = @()
    foreach ($cat in $Categories) {
        $dir = Join-Path $Root $cat
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        Get-ChildItem -LiteralPath $dir -Filter '*.ps1' -File |
            Sort-Object Name |
            ForEach-Object {
                $found += [pscustomobject]@{
                    Category = $cat
                    Name     = $_.BaseName
                    Path     = $_.FullName
                }
            }
    }
    return ,$found
}

function Show-Menu {
    param($Scripts)
    Clear-Host
    Write-Host '=== Automation Menu ===' -ForegroundColor Cyan
    Write-Host ''
    if ($Scripts.Count -eq 0) {
        Write-Host '  No scripts found yet. Add .ps1 files to the Okta or Weekly Report folders.' -ForegroundColor Yellow
    }
    for ($i = 0; $i -lt $Scripts.Count; $i++) {
        $s = $Scripts[$i]
        Write-Host ('  {0,2}. [{1}] {2}' -f ($i + 1), $s.Category, $s.Name)
    }
    Write-Host ''
    Write-Host '  R. Rescan folders'
    Write-Host '  Q. Quit'
    Write-Host ''
}

$scripts = Get-AutomationScripts

while ($true) {
    Show-Menu -Scripts $scripts
    $choice = (Read-Host 'Select an option').Trim()

    if ($choice -match '^[Qq]$') {
        break
    }
    elseif ($choice -match '^[Rr]$') {
        $scripts = Get-AutomationScripts
    }
    elseif ($choice -match '^\d+$' -and [int]$choice -ge 1 -and [int]$choice -le $scripts.Count) {
        $selected = $scripts[[int]$choice - 1]
        Write-Host ''
        Write-Host "Running [$($selected.Category)] $($selected.Name)..." -ForegroundColor Green
        Write-Host ''
        try {
            & $selected.Path
        }
        catch {
            Write-Host "Script failed: $($_.Exception.Message)" -ForegroundColor Red
        }
        Read-Host "`nPress Enter to return to the menu" | Out-Null
    }
    else {
        Write-Host 'Invalid choice.' -ForegroundColor Red
        Start-Sleep -Seconds 1
    }
}

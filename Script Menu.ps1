<#
.SYNOPSIS
  Menu for the automation scripts. Right-click > Run with PowerShell.
    1 = Okta      -> Okta\Send-RITMEmails.ps1
    2 = Weekly Report -> Weekly Report\Weekly-TicketReport.ps1
    3 = RSA Exemption -> Server Tools\Set-RSAExemption.ps1 (opens a window)

  Each menu item opens its own submenu. Pick Back to return here, Q to close.
  Sending always asks you to type SEND first.
#>

$oktaScript   = Join-Path $PSScriptRoot 'Okta\Send-RITMEmails.ps1'
$weeklyScript = Join-Path $PSScriptRoot 'Weekly Report\Weekly-TicketReport.ps1'
$rsaScript    = Join-Path $PSScriptRoot 'Server Tools\Set-RSAExemption.ps1'

# Shows the mode choices and returns Preview, Draft, Send, or $null for Back
function Read-EmailMode {
    Write-Host '1 = Preview (print only, nothing is created)'
    Write-Host '2 = Draft (save in Outlook Drafts)'
    Write-Host '3 = Send (sends the email now)'
    Write-Host 'B = back'
    $answer = (Read-Host 'Pick 1, 2, 3, or B').Trim().ToUpper()
    switch ($answer) {
        '1' { 'Preview' }
        '2' { 'Draft' }
        '3' {
            if ((Read-Host 'This SENDS the email. Type SEND to confirm') -ceq 'SEND') { 'Send' }
            else { Write-Host 'Not confirmed. Nothing sent.'; $null }
        }
        'B' { $null }
        default { Write-Warning 'Enter 1, 2, 3, or B.'; $null }
    }
}

function Show-OktaMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Okta' -ForegroundColor Cyan
        Write-Host '1 = New accounts (uses 1 - Import List.csv)'
        Write-Host '2 = Re-enabled accounts (uses Re-Enable List.csv)'
        Write-Host 'B = back'
        $answer = (Read-Host 'Pick 1, 2, or B').Trim().ToUpper()
        if ($answer -eq 'B') { return }
        $type = switch ($answer) { '1' { 'New' } '2' { 'ReEnable' } default { $null } }
        if (-not $type) { Write-Warning 'Enter 1, 2, or B.'; continue }

        $mode = Read-EmailMode
        if (-not $mode) { continue }

        # Optional: only these tickets. Press Enter for all of them.
        $ticketsText = Read-Host 'Only these tickets? Enter RITM/INC numbers separated by commas, or press Enter for all'
        $params = @{ Type = $type; EmailMode = $mode }
        $tickets = @($ticketsText -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($tickets.Count -gt 0) { $params['Tickets'] = $tickets }

        & $oktaScript @params
    }
}

function Show-WeeklyMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Weekly Report' -ForegroundColor Cyan
        Write-Host 'Uses the task.xlsx in the Weekly Report folder. Window is the last Saturday-to-Saturday week.'
        $mode = Read-EmailMode
        if (-not $mode) { return }
        & $weeklyScript -EmailMode $mode
    }
}

while ($true) {
    Write-Host ''
    Write-Host 'Script Menu' -ForegroundColor Green
    Write-Host '1 = Okta'
    Write-Host '2 = Weekly Report'
    Write-Host '3 = RSA Exemption (opens a window)'
    Write-Host 'Q = close'
    $answer = (Read-Host 'Pick 1, 2, 3, or Q').Trim().ToUpper()
    switch ($answer) {
        '1' { Show-OktaMenu }
        '2' { Show-WeeklyMenu }
        '3' { & $rsaScript }
        'Q' { return }
        default { Write-Warning 'Enter 1, 2, 3, or Q.' }
    }
}

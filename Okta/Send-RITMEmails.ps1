<#
.SYNOPSIS
  Creates one Outlook email per RITM or INC ticket. Each email lists every user on that ticket,
  so ServiceNow adds the message to the ticket notes.

  Run this after the accounts are created in Okta and assigned to their groups.

  CC: the service desk address (-CcAddress) plus any address in the CC_Email column for that ticket.
  CC_Email is optional. To add several client addresses, separate them with semicolons (not commas).
  Every row on the same ticket must have the same CC_Email value, or that ticket is skipped.

.EXAMPLE
  # Menu: pick 1 (new accounts), 2 (re-enabled accounts), or Q. Batches run until you pick Q.
  .\Send-RITMEmails.ps1 -EmailMode Draft

.EXAMPLE
  # Preview only: prints what would be sent, touches nothing
  .\Send-RITMEmails.ps1 -Type New -EmailMode Preview

.EXAMPLE
  # Re-enabled accounts, saved as drafts
  .\Send-RITMEmails.ps1 -Type ReEnable -EmailMode Draft

.EXAMPLE
  # Sends only the RITMs you list
  .\Send-RITMEmails.ps1 -Type New -EmailMode Send -Tickets RITM10961887
#>
[CmdletBinding()]
param(
    [string]$InputCsv,                                       # optional: overrides the sheet for the chosen Type
    [string[]]$Tickets,                                      # optional: limit to these tickets
    [string]$CcAddress = 'usservicedesk@deloitte.com',
    [ValidateSet('New', 'ReEnable')][string]$Type,           # picks the subject, banner and sheet. Menu is shown if omitted
    [string]$Heading,                                        # optional: overrides the banner text for the chosen Type
    [string]$SubjectText,                                    # optional: overrides the subject for the chosen Type
    [ValidateSet('Preview', 'Draft', 'Send')][string]$EmailMode = 'Draft'
)

$ErrorActionPreference = 'Stop'

# Wording for each request type. Edit these if the standard text changes.
$presets = @{
    New      = @{ Subject = 'Okta Account Creation'; Heading = 'Okta account creation is complete and activation is sent to their email:' }
    ReEnable = @{ Subject = 'Okta Re-Enable';        Heading = "Okta's Re-enabled. Please have them log in before 8 AM CST tomorrow." }
}

$emailPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

function Get-Trimmed([object]$Value) { ([string]$Value).Trim() }

# Reads the sheet into hashtables. Import-Csv fails in Windows PowerShell 5.1 on some files,
# so this does the same job without it. The sheet must not contain commas inside a field.
function Read-Sheet([string]$Path) {
    $lines = @(Get-Content -LiteralPath $Path | Where-Object { $_.Trim() })
    $headers = @($lines[0].Split(',') | ForEach-Object { $_.Trim().Trim('"') })
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $values = $lines[$i].Split(',')
        $row = @{}
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $row[$headers[$c]] = if ($c -lt $values.Count) { $values[$c].Trim().Trim('"') } else { '' }
        }
        $row
    }
}

# Builds and saves/sends the emails for one batch. Runs in this same process, so keys typed
# while a batch is running are kept for the next menu prompt.
function Send-Batch([string]$BatchType) {
    $sheet = if ($InputCsv) { $InputCsv }
             elseif ($BatchType -eq 'ReEnable') { Join-Path $PSScriptRoot 'Re-Enable List.csv' }
             else { Join-Path $PSScriptRoot '1 - Import List.csv' }
    $subjectWording = if ($SubjectText) { $SubjectText } else { $presets[$BatchType].Subject }
    $headingWording = if ($Heading) { $Heading } else { $presets[$BatchType].Heading }

    Write-Host "Reading $sheet"
    $rows = @(Read-Sheet $sheet | Where-Object { Get-Trimmed $_.login })

    # One group per ticket number
    $ticketGroups = $rows | Group-Object { Get-Trimmed $_.Ticket_Number }

    $outlook = $null
    foreach ($ticket in $ticketGroups) {
        $ticketNumber = $ticket.Name

        if ($Tickets -and ($ticketNumber -notin $Tickets)) { continue }
        if ($ticketNumber -notmatch '^(RITM|INC)\d+$') {
            Write-Warning "Skipped rows with ticket '$ticketNumber': not a RITM or INC number."
            continue
        }

        $requesters = @($ticket.Group | ForEach-Object { Get-Trimmed $_.Requester_Email } | Where-Object { $_ } | Sort-Object -Unique)
        if ($requesters.Count -ne 1) {
            Write-Warning "Skipped $ticketNumber : needs exactly one requester email, found $($requesters.Count) ($($requesters -join ', '))."
            continue
        }
        $to = $requesters[0]

        # Optional client CC from the CC_Email column: one address, or several separated by semicolons.
        # Every row on the ticket must have the same value.
        $ccValues = @($ticket.Group | ForEach-Object { Get-Trimmed $_.CC_Email } | Where-Object { $_ } | Sort-Object -Unique)
        if ($ccValues.Count -gt 1) {
            Write-Warning "Skipped $ticketNumber : CC_Email differs between rows ($($ccValues -join ' | ')). Make them the same."
            continue
        }
        $clientCc = @()
        if ($ccValues.Count -eq 1) {
            $clientCc = @($ccValues[0].Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $badCc = @($clientCc | Where-Object { $_ -notmatch $emailPattern })
            if ($badCc.Count -gt 0) {
                Write-Warning "Skipped $ticketNumber : CC_Email is not a valid address: $($badCc -join ', ')."
                continue
            }
        }
        $ccText = (@(@($CcAddress) + $clientCc | Where-Object { $_ } | Select-Object -Unique)) -join ';'

        # Re-enable emails never include the password. It stays in the list for you to send in Teams.
        $tableRows = $ticket.Group | ForEach-Object {
            if ($BatchType -eq 'ReEnable') {
                "<tr><td>$ticketNumber</td><td>$(Get-Trimmed $_.login)</td><td>$to</td></tr>"
            } else {
                "<tr><td>$(Get-Trimmed $_.login)</td><td>$(Get-Trimmed $_.EmployeeType)</td><td>$ticketNumber</td><td>$to</td></tr>"
            }
        }
        $tableHtml = $tableRows -join "`n"
        $colspan = if ($BatchType -eq 'ReEnable') { 3 } else { 4 }
        $subject = "RE: $subjectWording SNow# $ticketNumber"

        if ($EmailMode -eq 'Preview') {
            Write-Host "$ticketNumber | To: $to | CC: $ccText | Users: $(@($ticket.Group).Count)"
            Write-Host "   Subject: $subject"
            continue
        }

        if (-not $outlook) { $outlook = New-Object -ComObject Outlook.Application }
        $mail = $outlook.CreateItem(0)   # 0 = olMailItem
        $mail.To       = $to
        $mail.CC       = $ccText
        $mail.Subject  = $subject
        $mail.HTMLBody = @"
<table border="1" cellpadding="4" style="border-collapse:collapse">
<tr><td colspan="$colspan" align="center">$headingWording</td></tr>
$tableHtml
</table>
<p>Thank you,<br>
<b>Tony Truong</b><br>
System Administrator | GPS Technology Center - Federal<br>
Deloitte Services LP<br>
111 S Wacker Dr, Ste 1800<br>
Chicago, IL 60606</p>
"@
        if ($EmailMode -eq 'Send') { $mail.Send() } else { $mail.Save() }
        Write-Host "$ticketNumber -> $to ($EmailMode)"
    }
    Write-Host "Batch finished."
}

if ($Type) {
    Send-Batch $Type
}
else {
    # No -Type given: show a menu and run each chosen batch until Q is entered.
    while ($true) {
        Write-Host ''
        Write-Host '1 = New accounts (uses 1 - Import List.csv)'
        Write-Host '2 = Re-enabled accounts (uses Re-Enable List.csv)'
        Write-Host 'Q = close'
        $answer = Read-Host 'Pick 1, 2, or Q'
        if ($null -eq $answer) { break }                     # input closed
        $choice = $answer.Trim().ToUpper()
        if ($choice -eq 'Q') { break }
        elseif ($choice -eq '1') { Send-Batch 'New' }
        elseif ($choice -eq '2') { Send-Batch 'ReEnable' }
        else { Write-Warning 'Enter 1, 2, or Q.' }
    }
}

# Keep the window open when the script is double-clicked or run with "Run with PowerShell"
if ($Host.Name -eq 'ConsoleHost') { Read-Host 'Done. Press Enter to close' | Out-Null }

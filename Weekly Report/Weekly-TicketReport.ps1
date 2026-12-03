<#
.SYNOPSIS
  Reads the weekly ServiceNow ticket export (.xlsx) and builds the "Weekly Ticket Report" email.
  Default is a draft in Outlook with the workbook attached. Nothing is sent unless -EmailMode Send.

  Reads the .xlsx directly (no Excel needed). Prints the numbers to the console every run.

.EXAMPLE
  # Print the numbers only, touch nothing
  .\Weekly-TicketReport.ps1 -EmailMode Preview

.EXAMPLE
  # Draft for the week ending 10/17/2026, adding the Dynatrace count from its separate export
  .\Weekly-TicketReport.ps1 -WeekEnding 2026-10-17 -DynatraceCount 968 -To 'a@deloitte.com','b@deloitte.com'

.EXAMPLE
  # Send for real
  .\Weekly-TicketReport.ps1 -EmailMode Send -To 'a@deloitte.com'
#>
[CmdletBinding()]
param(
    [string]$ReportPath = (Join-Path $PSScriptRoot 'task.xlsx'),   # the export sits next to the script
    [datetime]$WeekEnding,                                   # Saturday that ends the report. Default: most recent Saturday
    [int]$DynatraceCount,                                    # optional: Dynatrace tickets are not in the export, pass the count here
    [int]$LowDiskAlertCount,                                 # optional: same for Low Disk Alert
    [string[]]$To = @('aessayyad@deloitte.com', 'ambdaniels@deloitte.com', 'assaleh@deloitte.com', 'eduagonzalez@deloitte.com'),
    [string]$CcAddress,
    [ValidateSet('Preview', 'Draft', 'Send')][string]$EmailMode = 'Draft'
)

$ErrorActionPreference = 'Stop'

# Keep the window open on an error when the script is double-clicked or run with "Run with PowerShell"
trap {
    Write-Host "ERROR: $_" -ForegroundColor Red
    if ($Host.Name -eq 'ConsoleHost') { Read-Host 'Press Enter to close' | Out-Null }
    break
}

# Edit these if the report wording or the ServiceNow filters change.
$coreTypes  = @('Incident', 'Requested Item', 'Change Task')   # Catalog Task is left out: it is a sub-task of an RITM
$teamGroups = [ordered]@{
    'SM Team Closures'       = 'CSD-ClientSolutions-Federal'
    'Solutions Team Closures' = 'CSD-ClientSolutions-Federal Solutions'
}
$smGroup = $teamGroups['SM Team Closures']
$signature = @"
Thank you,<br>
<b>Tony Truong</b><br>
System Administrator | GPS Technology Center - Federal<br>
Deloitte Services LP<br>
111 S Wacker Dr, Ste 1800<br>
Chicago, IL 60606</p>
"@

# Reads one entry of the .xlsx (a zip) as XML
function Read-ZipXml([System.IO.Compression.ZipArchive]$Zip, [string]$Name) {
    $entry = $Zip.GetEntry($Name)
    $reader = New-Object System.IO.StreamReader($entry.Open())
    try { [xml]($reader.ReadToEnd()) } finally { $reader.Dispose() }
}

# Returns one object per data row, with the fields this report needs. Columns are found by header name.
function Read-Workbook([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $shared = @()
        if ($zip.GetEntry('xl/sharedStrings.xml')) {
            $shared = @((Read-ZipXml $zip 'xl/sharedStrings.xml').sst.si | ForEach-Object { $_.InnerText })
        }
        $sheetRows = @((Read-ZipXml $zip 'xl/worksheets/sheet1.xml').worksheet.sheetData.row)

        # Cell letter -> value for one row
        function Get-RowValues($RowNode) {
            $values = @{}
            foreach ($c in @($RowNode.c)) {
                $letter = $c.r -replace '\d', ''
                $values[$letter] = switch ($c.t) {
                    'inlineStr' { if ($c.is) { $c.is.InnerText } }
                    's'         { $shared[[int]$c.v] }
                    default     { if ($c.v) { [double]$c.v } }
                }
            }
            $values
        }

        $headerValues = Get-RowValues $sheetRows[0]
        $col = @{}
        foreach ($k in $headerValues.Keys) { $col[[string]$headerValues[$k]] = $k }

        # Blank cells come back as $null. Turn them into '' before trimming.
        function Get-Text($Value) { if ($null -eq $Value) { '' } else { ([string]$Value).Trim() } }

        foreach ($rowNode in @($sheetRows | Select-Object -Skip 1)) {
            $v = Get-RowValues $rowNode
            $closedSerial = $v[$col['Closed']]
            $record = [ordered]@{}
            $record['Number']   = Get-Text $v[$col['Number']]
            $record['Short']    = Get-Text $v[$col['Short description']]
            $record['Group']    = Get-Text $v[$col['Assignment group']]
            $record['Assigned'] = Get-Text $v[$col['Assigned to']]
            $record['TaskType'] = Get-Text $v[$col['Task type']]
            $record['OpenedBy'] = Get-Text $v[$col['Opened by']]
            $record['Closed']   = if ($closedSerial -is [double]) { [DateTime]::FromOADate($closedSerial) } else { $null }
            [pscustomobject]$record
        }
    }
    finally { $zip.Dispose() }
}

# One bold title, then one "Label: value" line per entry
function Format-Section([string]$Title, $Lines) {
    $rows = foreach ($line in $Lines.GetEnumerator()) { "$($line.Key): $($line.Value)<br>" }
    "<p style=`"margin:16px 0 0 0`"><b>$Title</b><br>`n$($rows -join "`n")</p>"
}

# ---- Build the numbers ----
if (-not (Test-Path -LiteralPath $ReportPath)) { throw "Report not found: $ReportPath" }

$today = (Get-Date).Date
if (-not $WeekEnding) { $WeekEnding = $today.AddDays(-(([int]$today.DayOfWeek + 1) % 7)) }   # most recent Saturday
$WeekEnding = $WeekEnding.Date
$weekStart  = $WeekEnding.AddDays(-7)                                                       # both ends included, like the sent emails

$all    = @(Read-Workbook $ReportPath)
$inWeek = @($all | Where-Object { $_.Closed -and $_.Closed.Date -ge $weekStart -and $_.Closed.Date -le $WeekEnding })

# Dynatrace tickets are opened by the "Servicenow Dynatrace" account. Low Disk tickets have "Low disk space" in the short description.
$dynRows  = @($inWeek | Where-Object { $_.OpenedBy -match 'Dynatrace' })
$diskRows = @($inWeek | Where-Object { $_.Short -match 'Low disk' })
$core     = @($inWeek | Where-Object { $_.OpenedBy -notmatch 'Dynatrace' -and $_.Short -notmatch 'Low disk' -and $_.TaskType -in $coreTypes })

$dynCount  = if ($DynatraceCount -gt 0)      { $DynatraceCount }      else { $dynRows.Count }
$diskCount = if ($LowDiskAlertCount -gt 0)   { $LowDiskAlertCount }   else { $diskRows.Count }
$total     = $dynCount + $core.Count

$teamLines = [ordered]@{}
foreach ($label in $teamGroups.Keys) { $teamLines[$label] = @($core | Where-Object { $_.Group -eq $teamGroups[$label] }).Count }

# Techs are the SM team's closed tickets. Blank "Assigned to" is counted as Unassigned.
$smRows = @($core | Where-Object { $_.Group -eq $smGroup })
$techLines = [ordered]@{}
foreach ($t in @($smRows | Where-Object { $_.Assigned } | Group-Object Assigned | Sort-Object -Property @{Expression = 'Count'; Descending = $true }, Name)) {
    $techLines[$t.Name] = $t.Count
}
$techLines['Unassigned'] = @($smRows | Where-Object { -not $_.Assigned }).Count

# Incidents include the Dynatrace and Low Disk tickets, as in the sent email
$incCore  = @($core | Where-Object { $_.TaskType -eq 'Incident' }).Count
$typeLines = [ordered]@{}
$typeLines['Incidents']      = "$($incCore + $dynCount + $diskCount) ($dynCount are Dynatrace, $diskCount Low Disk Space Tickets)"
$typeLines['Request Item']   = @($core | Where-Object { $_.TaskType -eq 'Requested Item' }).Count
$typeLines['Change Tasks']   = @($core | Where-Object { $_.TaskType -eq 'Change Task' }).Count

$countLines = [ordered]@{ 'Total' = $total; 'Dynatrace' = $dynCount }

# ---- Console summary (check these before drafting) ----
Write-Host "Report:   $ReportPath"
Write-Host "Window:   $($weekStart.ToString('MM/dd/yyyy')) to $($WeekEnding.ToString('MM/dd/yyyy'))"
Write-Host "Rows in workbook: $($all.Count)  |  closed in window: $($inWeek.Count)  |  counted (Total excl. Dynatrace/Low Disk): $($core.Count)"
Write-Host ''
Write-Host "Total: $total   Dynatrace: $dynCount   Low Disk Alert: $diskCount"
foreach ($l in $teamLines.GetEnumerator()) { Write-Host "  $($l.Key): $($l.Value)" }
foreach ($l in $typeLines.GetEnumerator()) { Write-Host "  $($l.Key): $($l.Value)" }
foreach ($l in $techLines.GetEnumerator()) { Write-Host "  SM tech $($l.Key): $($l.Value)" }

if ($dynRows.Count -eq 0 -and -not $DynatraceCount) {
    Write-Warning 'No Dynatrace tickets in this export. Dynatrace shows 0 unless you pass -DynatraceCount.'
}
if ($diskRows.Count -eq 0 -and -not $LowDiskAlertCount) {
    Write-Warning 'No Low Disk Alert tickets in this export. Low Disk Alert shows 0 unless you pass -LowDiskAlertCount.'
}
if ($inWeek.Count -eq 0) {
    Write-Warning 'No tickets closed in this window. Check -WeekEnding and the Closed column.'
}

if ($EmailMode -eq 'Preview') {
    if ($Host.Name -eq 'ConsoleHost') { Read-Host 'Done. Press Enter to close' | Out-Null }
    return
}

# ---- Build and save/send the email ----
$subject    = "Weekly Ticket Report - Week Ending $($WeekEnding.ToString('MM/dd/yyyy'))"
$attachName = "Weekly Ticket Report $($weekStart.ToString('MM-dd-yyyy')) to $($WeekEnding.ToString('MM-dd-yyyy')).xlsx"
$attachPath = Join-Path $env:TEMP $attachName
Copy-Item -LiteralPath $ReportPath -Destination $attachPath -Force

$body = @(
    (Format-Section 'Ticket Number Count:' $countLines)
    (Format-Section 'Ticket Breakdown:' $teamLines)
    (Format-Section 'Tickets closed by SM Tech:' $techLines)
    (Format-Section 'Type of Tickets:' $typeLines)
) -join "`n"

$html = @"
<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">
$body
<p style="margin-top:24px">$signature
</div>
"@

if ($EmailMode -eq 'Send' -and -not $To) { throw 'Pass -To before using -EmailMode Send.' }

$outlook = New-Object -ComObject Outlook.Application
$mail = $outlook.CreateItem(0)   # 0 = olMailItem
if ($To)        { $mail.To = ($To -join ';') }
if ($CcAddress) { $mail.CC = $CcAddress }
$mail.Subject  = $subject
$mail.HTMLBody = $html
[void]$mail.Attachments.Add($attachPath)
if ($EmailMode -eq 'Send') { $mail.Send() } else { $mail.Save() }
Write-Host "$EmailMode done: $subject"

# Keep the window open when the script is double-clicked or run with "Run with PowerShell"
if ($Host.Name -eq 'ConsoleHost') { Read-Host 'Done. Press Enter to close' | Out-Null }

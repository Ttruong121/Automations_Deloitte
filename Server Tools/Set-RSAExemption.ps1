<#
.SYNOPSIS
  GUI to add, remove, or check the RSA exemption service account on a list of servers.

.DESCRIPTION
  Paste servers, enter the service account, then:
    Check  - read-only. Shows whether the account is in each server's local group.
    Apply  - adds or removes the account (asks you to confirm first), then reads the
             group back on every server to verify it.
  Servers run in parallel. Each server is retried, so one run should cover everything.
  Anything that still fails shows the reason and which ports are open (WinRM 5985/5986,
  RPC 135, SMB 445). "Failed -> list" puts only the failed servers back in the box.
  Runs as the signed-in user, so run it from an account that is admin on the servers.

.NOTES
  Input : servers pasted in the box (or loaded from a text file), one per line.
          '#' starts a comment line. Use full FQDNs for servers in other regions.
  Output: results grid. "Export CSV" writes to output\ (git-ignored) in the repo root.
  Saved : last domain / account / group are kept in RSAExemption.settings.json next to
          this script (git-ignored). Servers are never saved.
  Needs : Windows PowerShell 5.1. WinRM enabled on the servers is preferred; if it is not
          available the tool falls back to remote ADSI, the method the old script used.
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

. (Join-Path $PSScriptRoot 'RSAExemption.Core.ps1')

$settingsPath = Join-Path $PSScriptRoot 'RSAExemption.settings.json'
$script:jobs = New-Object System.Collections.ArrayList
$script:pool = $null
$script:mode = ''
$script:running = $false

# ---------- controls ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = 'RSA Exemption Tool'
$form.Size = New-Object System.Drawing.Size(1020, 740)
$form.MinimumSize = New-Object System.Drawing.Size(900, 600)
$form.StartPosition = 'CenterScreen'

function New-Label($text, $x, $y, $w) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, 20)
    $l
}
function New-TextBox($x, $y, $w) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($x, $y); $t.Size = New-Object System.Drawing.Size($w, 22)
    $t
}
function New-Button($text, $x, $y, $w) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Location = New-Object System.Drawing.Point($x, $y)
    $b.Size = New-Object System.Drawing.Size($w, 30)
    $b
}

# Servers
$grpServers = New-Object System.Windows.Forms.GroupBox
$grpServers.Text = 'Servers (one per line)'
$grpServers.Location = New-Object System.Drawing.Point(12, 10)
$grpServers.Size = New-Object System.Drawing.Size(420, 300)
$grpServers.Anchor = 'Top,Left'
$txtServers = New-Object System.Windows.Forms.TextBox
$txtServers.Multiline = $true; $txtServers.ScrollBars = 'Vertical'; $txtServers.AcceptsReturn = $true
$txtServers.Location = New-Object System.Drawing.Point(10, 22); $txtServers.Size = New-Object System.Drawing.Size(400, 232)
$txtServers.Font = New-Object System.Drawing.Font('Consolas', 9.5)
$btnLoad = New-Button 'Load file...' 10 260 100
$btnClear = New-Button 'Clear' 118 260 70
$lblCount = New-Label '0 servers' 200 266 200
$grpServers.Controls.AddRange(@($txtServers, $btnLoad, $btnClear, $lblCount))

# Exemption settings
$grpEx = New-Object System.Windows.Forms.GroupBox
$grpEx.Text = 'Exemption'
$grpEx.Location = New-Object System.Drawing.Point(444, 10)
$grpEx.Size = New-Object System.Drawing.Size(550, 300)
$grpEx.Anchor = 'Top,Left,Right'
$txtDomain = New-TextBox 150 28 380
$txtAccount = New-TextBox 150 60 380
$cboType = New-Object System.Windows.Forms.ComboBox
$cboType.DropDownStyle = 'DropDownList'; [void]$cboType.Items.AddRange(@('Group', 'User', 'Auto'))
$cboType.SelectedIndex = 0
$cboType.Location = New-Object System.Drawing.Point(150, 92); $cboType.Size = New-Object System.Drawing.Size(120, 22)
$txtGroup = New-TextBox 150 124 380
$txtGroup.Text = 'SVC Accounts ONLY'
$rbAdd = New-Object System.Windows.Forms.RadioButton
$rbAdd.Text = 'Add the account'; $rbAdd.Checked = $true
$rbAdd.Location = New-Object System.Drawing.Point(150, 158); $rbAdd.Size = New-Object System.Drawing.Size(160, 22)
$rbRemove = New-Object System.Windows.Forms.RadioButton
$rbRemove.Text = 'Remove the account'
$rbRemove.Location = New-Object System.Drawing.Point(320, 158); $rbRemove.Size = New-Object System.Drawing.Size(200, 22)
$numRetries = New-Object System.Windows.Forms.NumericUpDown
$numRetries.Minimum = 1; $numRetries.Maximum = 10; $numRetries.Value = 3
$numRetries.Location = New-Object System.Drawing.Point(150, 192); $numRetries.Size = New-Object System.Drawing.Size(60, 22)
$numParallel = New-Object System.Windows.Forms.NumericUpDown
$numParallel.Minimum = 1; $numParallel.Maximum = 50; $numParallel.Value = 10
$numParallel.Location = New-Object System.Drawing.Point(380, 192); $numParallel.Size = New-Object System.Drawing.Size(60, 22)
$btnCheck = New-Button 'Check (read-only)' 150 232 140
$btnApply = New-Button 'Apply: ADD' 300 232 140
$btnStop = New-Button 'Stop' 450 232 80
$btnStop.Enabled = $false
$grpEx.Controls.AddRange(@(
    (New-Label 'Domain (FQDN):' 12 31 130), $txtDomain,
    (New-Label 'Account name:' 12 63 130), $txtAccount,
    (New-Label 'Account type:' 12 95 130), $cboType,
    (New-Label 'Local group:' 12 127 130), $txtGroup,
    (New-Label 'Action:' 12 160 130), $rbAdd, $rbRemove,
    (New-Label 'Tries per server:' 12 194 130), $numRetries,
    (New-Label 'At once:' 300 194 70), $numParallel,
    $btnCheck, $btnApply, $btnStop))

# Results
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Location = New-Object System.Drawing.Point(12, 320)
$grid.Size = New-Object System.Drawing.Size(982, 300)
$grid.Anchor = 'Top,Bottom,Left,Right'
$grid.AllowUserToAddRows = $false; $grid.ReadOnly = $true; $grid.RowHeadersVisible = $false
$grid.SelectionMode = 'FullRowSelect'; $grid.AutoSizeColumnsMode = 'None'
foreach ($c in @(@('Server', 170), @('Status', 110), @('InGroup', 70), @('Method', 70), @('Tries', 50), @('Detail', 480))) {
    $i = $grid.Columns.Add($c[0], $c[0]); $grid.Columns[$i].Width = $c[1]
}
$grid.Columns['Detail'].AutoSizeMode = 'Fill'

$btnFailed = New-Button 'Failed -> list' 12 630 120
$btnFailed.Anchor = 'Bottom,Left'
$btnExport = New-Button 'Export CSV' 140 630 110
$btnExport.Anchor = 'Bottom,Left'
$bar = New-Object System.Windows.Forms.ProgressBar
$bar.Location = New-Object System.Drawing.Point(270, 636); $bar.Size = New-Object System.Drawing.Size(300, 18)
$bar.Anchor = 'Bottom,Left'
$lblStatus = New-Label 'Ready.' 580 634 410
$lblStatus.Anchor = 'Bottom,Left,Right'

$form.Controls.AddRange(@($grpServers, $grpEx, $grid, $btnFailed, $btnExport, $bar, $lblStatus))

# ---------- settings ----------
if (Test-Path $settingsPath) {
    try {
        $s = Get-Content $settingsPath -Raw | ConvertFrom-Json
        if ($s.Domain) { $txtDomain.Text = $s.Domain }
        if ($s.Account) { $txtAccount.Text = $s.Account }
        if ($s.Group) { $txtGroup.Text = $s.Group }
        if ($s.AccountType -and $cboType.Items.Contains($s.AccountType)) { $cboType.SelectedItem = $s.AccountType }
    }
    catch { }
}
function Save-Settings {
    try {
        [pscustomobject]@{
            Domain = $txtDomain.Text.Trim(); Account = $txtAccount.Text.Trim()
            Group = $txtGroup.Text.Trim(); AccountType = [string]$cboType.SelectedItem
        } | ConvertTo-Json | Set-Content -Path $settingsPath -Encoding UTF8
    }
    catch { }
}

# ---------- helpers ----------
function Update-Count {
    $n = @(ConvertTo-ServerList $txtServers.Text).Count
    $word = 'servers'; if ($n -eq 1) { $word = 'server' }
    $lblCount.Text = "$n $word"
}

function Update-ApplyButton {
    if ($rbRemove.Checked) {
        $btnApply.Text = 'Apply: REMOVE'; $btnApply.BackColor = [System.Drawing.Color]::MistyRose
    }
    else {
        $btnApply.Text = 'Apply: ADD'; $btnApply.BackColor = [System.Drawing.Color]::Honeydew
    }
}

function Set-Busy($busy) {
    $script:running = $busy
    $btnCheck.Enabled = -not $busy; $btnApply.Enabled = -not $busy
    $btnStop.Enabled = $busy; $btnFailed.Enabled = -not $busy; $btnExport.Enabled = -not $busy
    $grpServers.Enabled = -not $busy; $grpEx.Enabled = $true
    foreach ($c in @($txtDomain, $txtAccount, $cboType, $txtGroup, $rbAdd, $rbRemove, $numRetries, $numParallel)) { $c.Enabled = -not $busy }
}

function Set-RowResult($row, $r) {
    $row.Cells['Status'].Value = $r.Status
    $row.Cells['InGroup'].Value = $r.InGroup
    $row.Cells['Method'].Value = $r.Method
    $row.Cells['Tries'].Value = $r.Attempts
    $row.Cells['Detail'].Value = $r.Detail
    $color = [System.Drawing.Color]::White
    switch -Regex ($r.Status) {
        '^(Added|Removed|Exempt)$' { $color = [System.Drawing.Color]::Honeydew }
        '^(Already|Not exempt)'    { $color = [System.Drawing.Color]::LemonChiffon }
        '^FAILED$'                 { $color = [System.Drawing.Color]::MistyRose }
        '^Cancelled$'              { $color = [System.Drawing.Color]::Gainsboro }
    }
    $row.DefaultCellStyle.BackColor = $color
}

function Start-Batch($mode) {
    $domain = $txtDomain.Text.Trim(); $account = $txtAccount.Text.Trim(); $group = $txtGroup.Text.Trim()
    $servers = @(ConvertTo-ServerList $txtServers.Text)
    $problems = @()
    if ($servers.Count -eq 0) { $problems += 'Paste at least one server.' }
    if (-not $domain) { $problems += 'Enter the domain.' }
    if (-not $account) { $problems += 'Enter the account name.' }
    if (-not $group) { $problems += 'Enter the local group.' }
    $bad = @($servers | Where-Object { -not (Test-ServerName $_) })
    if ($bad.Count -gt 0) { $problems += ('These are not valid server names: ' + ($bad -join ', ')) }
    if ($problems.Count -gt 0) {
        [void][System.Windows.Forms.MessageBox]::Show(($problems -join "`r`n"), 'Check your input', 'OK', 'Warning')
        return
    }

    $action = $mode
    if ($mode -eq 'Apply') { if ($rbRemove.Checked) { $action = 'Remove' } else { $action = 'Add' } }

    if ($action -ne 'Check') {
        $verb = $action.ToUpper()
        $msg = "$verb  $domain\$account  (type: $($cboType.SelectedItem))`r`nin local group '$group'`r`non $($servers.Count) server(s)?"
        $icon = 'Question'; if ($action -eq 'Remove') { $icon = 'Warning' }
        if ([System.Windows.Forms.MessageBox]::Show($msg, "Confirm $verb", 'YesNo', $icon, 'Button2') -ne 'Yes') { return }
    }

    Save-Settings
    $script:mode = $action
    $grid.Rows.Clear()
    $script:jobs.Clear()
    $script:pool = [runspacefactory]::CreateRunspacePool(1, [int]$numParallel.Value)
    $script:pool.Open()
    $workerText = $script:ExemptionWorker.ToString()

    foreach ($srv in $servers) {
        $ri = $grid.Rows.Add()
        $grid.Rows[$ri].Cells['Server'].Value = $srv
        $grid.Rows[$ri].Cells['Status'].Value = 'Pending'
        $ps = [powershell]::Create()
        $ps.RunspacePool = $script:pool
        [void]$ps.AddScript($workerText)
        foreach ($a in @($srv, $domain, $account, [string]$cboType.SelectedItem, $group, $action, [int]$numRetries.Value, 5)) {
            [void]$ps.AddArgument($a)
        }
        $handle = $ps.BeginInvoke()
        [void]$script:jobs.Add(@{ Ps = $ps; Handle = $handle; Row = $ri; Done = $false })
    }

    $bar.Minimum = 0; $bar.Maximum = $servers.Count; $bar.Value = 0
    $lblStatus.Text = "$action running on $($servers.Count) server(s)..."
    Set-Busy $true
    $timer.Start()
}

function Complete-Batch {
    $timer.Stop()
    if ($script:pool) { $script:pool.Close(); $script:pool.Dispose(); $script:pool = $null }
    Set-Busy $false
    $ok = 0; $fail = 0
    foreach ($row in $grid.Rows) {
        $st = [string]$row.Cells['Status'].Value
        if ($st -eq 'FAILED') { $fail++ } elseif ($st -ne 'Cancelled') { $ok++ }
    }
    $lblStatus.Text = "$($script:mode) finished: $ok ok, $fail failed."
}

# ---------- events ----------
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 300
$timer.Add_Tick({
    $done = 0
    foreach ($j in @($script:jobs)) {
        if ($j.Done) { $done++; continue }
        if (-not $j.Handle.IsCompleted) { continue }
        $row = $grid.Rows[$j.Row]
        $r = $null; $err = ''
        try {
            $out = @($j.Ps.EndInvoke($j.Handle))
            $r = $out | Where-Object { $_ -and $_.PSObject.Properties['Status'] } | Select-Object -Last 1
        }
        catch { $err = $_.Exception.Message }
        if (-not $r) {
            $detail = $err
            if ($j.Ps.Streams.Error.Count -gt 0) { $detail = [string]$j.Ps.Streams.Error[0] }
            $r = [pscustomobject]@{ Status = 'FAILED'; InGroup = '?'; Method = ''; Attempts = ''; Detail = "Worker error: $detail" }
        }
        Set-RowResult $row $r
        $j.Ps.Dispose()
        $j.Done = $true
        $done++
    }
    $bar.Value = [Math]::Min($done, $bar.Maximum)
    if ($done -ge $script:jobs.Count) { Complete-Batch }
})

$btnCheck.Add_Click({ Start-Batch 'Check' })
$btnApply.Add_Click({ Start-Batch 'Apply' })
$btnStop.Add_Click({
    foreach ($j in @($script:jobs)) {
        if ($j.Done) { continue }
        [void]$j.Ps.BeginStop($null, $null)
        $j.Done = $true
        Set-RowResult $grid.Rows[$j.Row] ([pscustomobject]@{ Status = 'Cancelled'; InGroup = '?'; Method = ''; Attempts = ''; Detail = 'Stopped by user. State unknown, run Check.' })
    }
    Complete-Batch
})
$rbAdd.Add_CheckedChanged({ Update-ApplyButton })
$txtServers.Add_TextChanged({ Update-Count })
$btnClear.Add_Click({ $txtServers.Clear(); $grid.Rows.Clear() })
$btnLoad.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = 'Text files (*.txt)|*.txt|All files (*.*)|*.*'
    if ($dlg.ShowDialog() -eq 'OK') { $txtServers.Text = (Get-Content $dlg.FileName -Raw) }
})
$btnFailed.Add_Click({
    $failed = @()
    foreach ($row in $grid.Rows) { if ($row.Cells['Status'].Value -eq 'FAILED') { $failed += [string]$row.Cells['Server'].Value } }
    if ($failed.Count -eq 0) { $lblStatus.Text = 'No failed servers in the grid.'; return }
    $txtServers.Text = ($failed -join "`r`n")
    $lblStatus.Text = "$($failed.Count) failed server(s) are back in the box. Press Apply or Check."
})
$btnExport.Add_Click({
    if ($grid.Rows.Count -eq 0) { $lblStatus.Text = 'Nothing to export.'; return }
    $dir = Join-Path (Split-Path $PSScriptRoot -Parent) 'output'
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
    $file = Join-Path $dir ("RSAExemption_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $rows = foreach ($row in $grid.Rows) {
        [pscustomobject]@{
            Server = $row.Cells['Server'].Value; Status = $row.Cells['Status'].Value
            InGroup = $row.Cells['InGroup'].Value; Method = $row.Cells['Method'].Value
            Tries = $row.Cells['Tries'].Value; Detail = $row.Cells['Detail'].Value
        }
    }
    $rows | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8
    $lblStatus.Text = "Exported: $file"
})
$form.Add_FormClosing({
    param($s, $e)
    if ($script:running) {
        if ([System.Windows.Forms.MessageBox]::Show('A run is in progress. Stop it and close?', 'Close', 'YesNo', 'Warning') -ne 'Yes') {
            $e.Cancel = $true; return
        }
        foreach ($j in @($script:jobs)) { if (-not $j.Done) { [void]$j.Ps.BeginStop($null, $null) } }
        $timer.Stop()
    }
})

Update-ApplyButton
Update-Count
[void]$form.ShowDialog()

<#
.SYNOPSIS
  Shared logic for the RSA exemption tool (Set-RSAExemption.ps1).

.DESCRIPTION
  Dot-source this file. It defines:
    ConvertTo-ServerList   Turns pasted text into a clean, de-duplicated server list.
    Test-ServerName        True if a name looks like a valid host name.
    $script:ExemptionWorker
                           A script block that checks, adds, or removes ONE account in ONE
                           server's local group, retries on failure, and verifies the result
                           by reading the group back. It returns one result object.

  How the worker reaches a server:
    1. PowerShell remoting (WinRM). The group change runs ON the server against its own
       local group (WinNT://./Group). This needs one port (5985/5986) and avoids the
       RPC/SMB "The handle is invalid" errors the old remote ADSI call hit.
    2. Fallback: remote ADSI (WinNT://Server/Group), the same method as the old script.
    A change counts as done only when the group is read back and confirms it.

.NOTES
  PowerShell 5.1 compatible. No input or output files.
  Result properties: Server, Status, InGroup, Method, Attempts, Detail.
#>

function ConvertTo-ServerList {
    param([string]$Text)
    $seen = @{}
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($Text -split "`r?`n")) {
        $line = $line.Trim()
        if (-not $line -or $line.StartsWith('#')) { continue }
        foreach ($name in ($line -split '[,;\s]+')) {
            if (-not $name) { continue }
            $key = $name.ToLowerInvariant()
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            $list.Add($name)
        }
    }
    return $list.ToArray()
}

function Test-ServerName {
    param([string]$Name)
    return ($Name -match '^[A-Za-z0-9]([A-Za-z0-9._-]*[A-Za-z0-9])?$')
}

# One server, start to finish. Runs inside a runspace, so it must not depend on anything outside itself.
$script:ExemptionWorker = {
    param(
        [string]$Server,
        [string]$Domain,
        [string]$Account,
        [string]$AccountType,   # Group, User, or Auto
        [string]$GroupName,     # local group on the server
        [string]$Action,        # Check, Add, or Remove
        [int]$Retries,
        [int]$DelaySeconds
    )

    # Runs on the server (WinRM) or in this process (ADSI fallback).
    $memberBlock = {
        param($GroupPath, $Domain, $Account, $AccountType, $Action, $ServerShort)
        $ErrorActionPreference = 'Stop'

        $suffix = ''
        if ($AccountType -eq 'Group') { $suffix = ',group' }
        elseif ($AccountType -eq 'User') { $suffix = ',user' }
        $memberPath = "WinNT://$Domain/$Account$suffix"

        # Reads the group fresh every time. A local account with the same name does not count.
        $isMember = {
            param($path)
            $g = [ADSI]$path
            foreach ($m in @($g.psbase.Invoke('Members'))) {
                $adsPath = $m.GetType().InvokeMember('AdsPath', 'GetProperty', $null, $m, $null)
                $parts = $adsPath -split '/'
                $leaf = $parts[$parts.Count - 1]
                $scope = ''
                if ($parts.Count -ge 2) { $scope = $parts[$parts.Count - 2] }
                if ($leaf -ieq $Account -and $scope -ine $ServerShort) { return $true }
            }
            return $false
        }

        $before = & $isMember $GroupPath
        $opError = ''
        try {
            if ($Action -eq 'Add' -and -not $before) { ([ADSI]$GroupPath).Add($memberPath) }
            elseif ($Action -eq 'Remove' -and $before) { ([ADSI]$GroupPath).Remove($memberPath) }
        }
        catch { $opError = $_.Exception.Message }
        $after = & $isMember $GroupPath

        [pscustomobject]@{ Before = [bool]$before; After = [bool]$after; OpError = $opError }
    }

    $clean = {
        param($text)
        $t = (($text -as [string]) -replace '\s+', ' ').Trim()
        if ($t.Length -gt 220) { $t = $t.Substring(0, 220) + '...' }
        $t
    }

    # Shown only when every attempt failed: which doors are open on that server.
    $probe = {
        param($server)
        try { [void][System.Net.Dns]::GetHostAddresses($server) }
        catch { return 'DNS: cannot resolve this name (try the full FQDN)' }
        $out = @()
        foreach ($p in 5985, 5986, 135, 445) {
            $open = $false
            $c = New-Object System.Net.Sockets.TcpClient
            try {
                $ar = $c.BeginConnect($server, $p, $null, $null)
                if ($ar.AsyncWaitHandle.WaitOne(2000) -and $c.Connected) { $open = $true }
            }
            catch { $open = $false }
            finally { $c.Close() }
            $state = 'closed'
            if ($open) { $state = 'open' }
            $out += "$p $state"
        }
        'Ports: ' + ($out -join ', ')
    }

    $serverShort = ($Server -split '\.')[0]
    if ($Retries -lt 1) { $Retries = 1 }
    $errors = @()
    $attempt = 0

    for ($attempt = 1; $attempt -le $Retries; $attempt++) {
        $errors = @()
        $res = $null
        $method = ''

        try {
            $so = New-PSSessionOption -OpenTimeout 30000 -OperationTimeout 60000
            $res = Invoke-Command -ComputerName $Server -SessionOption $so -ScriptBlock $memberBlock `
                -ArgumentList ("WinNT://./$GroupName,group"), $Domain, $Account, $AccountType, $Action, $serverShort `
                -ErrorAction Stop
            $method = 'WinRM'
        }
        catch { $errors += 'WinRM: ' + (& $clean $_.Exception.Message) }

        if (-not $res) {
            try {
                $res = & $memberBlock "WinNT://$Server/$GroupName,group" $Domain $Account $AccountType $Action $serverShort
                $method = 'ADSI'
            }
            catch { $errors += 'ADSI: ' + (& $clean $_.Exception.Message) }
        }

        if ($res) {
            $res = @($res)[-1]
            $ok = $true
            if ($Action -eq 'Add' -and -not $res.After) { $ok = $false }
            if ($Action -eq 'Remove' -and $res.After) { $ok = $false }

            if ($ok) {
                $status = ''
                switch ($Action) {
                    'Check'  { if ($res.After)  { $status = 'Exempt' } else { $status = 'Not exempt' } }
                    'Add'    { if ($res.Before) { $status = 'Already present' } else { $status = 'Added' } }
                    'Remove' { if ($res.Before) { $status = 'Removed' } else { $status = 'Already absent' } }
                }
                $inGroup = 'No'
                if ($res.After) { $inGroup = 'Yes' }
                return [pscustomobject]@{
                    Server = $Server; Status = $status; InGroup = $inGroup
                    Method = $method; Attempts = $attempt; Detail = ''
                }
            }
            $errors += "$method`: change ran but the group read-back did not confirm it. " + (& $clean $res.OpError)
        }

        if ($attempt -lt $Retries) { Start-Sleep -Seconds ($DelaySeconds * $attempt) }
    }

    return [pscustomobject]@{
        Server = $Server; Status = 'FAILED'; InGroup = '?'
        Method = ''; Attempts = $Retries
        Detail = (($errors -join ' | ') + ' | ' + (& $probe $Server))
    }
}

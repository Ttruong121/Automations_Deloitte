# Server Tools

## RSA exemption GUI

`Set-RSAExemption.ps1` opens a window that adds, removes, or checks a service account in the local group (default `SVC Accounts ONLY`) on a list of servers. Servers in that group are exempt from RSA prompts. It replaces the old script that needed `Servers.txt` and hand-commented Add/Remove lines.

Start it from `Script Menu.ps1` option 3, or right-click the script > Run with PowerShell. Run it as an account that is admin on the servers.

### Using it

1. Paste servers, one per line (or **Load file...**). `#` lines are ignored, duplicates are removed. Use full FQDNs for servers in the other region.
2. Enter the domain (FQDN), the account name, and the account type. Use `Group` if the exemption account is a domain group, as in the old script (`,group`).
3. **Check** is read-only. It shows whether the account is in each server's group.
4. Pick Add or Remove, then **Apply**. A confirmation shows the action, account, group, and server count. The button turns red for Remove.
5. Every server is read back after the change. Status is based on that read-back, not on the call succeeding:

| Status | Meaning |
| --- | --- |
| `Added` / `Removed` | Changed and confirmed in the group |
| `Already present` / `Already absent` | Nothing to do |
| `Exempt` / `Not exempt` | Result of Check |
| `FAILED` | Not confirmed after all tries. Detail has the reasons and open ports |

6. **Failed -> list** puts only the failed servers back in the box for another run. **Export CSV** saves the grid to `output/` (git-ignored).

### Why the old script failed on some servers

`The handle is invalid` comes from the remote ADSI (`WinNT://Server/...`) call, which depends on RPC and SMB (ports 135, 445, and dynamic RPC) staying healthy between you and each server. That is fragile across regions and security groups, and the old script never retried or checked. This tool:

- Runs the change on the server through PowerShell remoting (WinRM, 5985/5986), so only one port matters.
- Falls back to remote ADSI if WinRM fails.
- Retries each server (default 3 tries, with a growing delay) and runs servers in parallel.
- Verifies by reading the group back.
- On failure, reports DNS problems and which of ports 5985, 5986, 135, and 445 are open. If East servers show WinRM and RPC closed, the cause is network or security-group rules, not the script.

### Files

- `Set-RSAExemption.ps1`: the window.
- `RSAExemption.Core.ps1`: server list parsing and the per-server worker.
- `RSAExemption.settings.json`: remembers the last domain, account, and group. Created locally, git-ignored. Servers are never saved.

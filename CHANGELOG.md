# Changelog

All notable changes to this repo are documented here. Format is loosely based on [Keep a Changelog](https://keepachangelog.com/).

## [Unreleased]

### Added
- `Server Tools/Set-RSAExemption.ps1`: GUI to add, remove, or check the RSA exemption service account in each server's local group. Paste servers, Check (read-only) or Apply (confirmation required), per-server retries, parallel runs, read-back verification, failure diagnostics (DNS and open ports), "Failed -> list" re-run, and CSV export to `output/`. Uses WinRM with a remote ADSI fallback. Shared logic is in `Server Tools/RSAExemption.Core.ps1`. Menu option 3.
- `templates/`: blank, header-only versions of `1 - Import List.csv`, `Re-Enable List.csv`, `2 - Group List.csv`, and `task.xlsx`. The import template adds a `CC_Email` column.
- `Okta/Send-RITMEmails.ps1`: optional `CC_Email` column. Client addresses are added to CC along with the service desk address. Several addresses are separated by semicolons. Invalid or conflicting values skip the ticket with a warning.
- Repo structure with `Okta/` and `Weekly Report/` folders and per-folder READMEs.
- `Script Menu.ps1` and `menu.bat` launcher (main menu for Okta and Weekly Report).
- `Okta/Send-RITMEmails.ps1`: one email per RITM/INC ticket, for new and re-enabled accounts.
- `Weekly Report/Weekly-TicketReport.ps1`: weekly ticket report email from the ServiceNow export.
- `README.md`, `CLAUDE.md`, and this changelog.
- `.gitignore` for input CSV/XLSX files, generated output, secrets, and Windows/OneDrive artifacts.

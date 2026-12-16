# Automations

PowerShell scripts that draft (and, when explicitly confirmed, send) recurring Outlook emails for Okta account work and the weekly ticket report.

## Structure

```
Automations/
├── menu.bat                       # Double-click to open the Script Menu
├── Script Menu.ps1                # Main menu: Okta, Weekly Report, RSA Exemption
├── templates/                     # Blank input files with the correct headers (tracked)
│   ├── Okta/
│   └── Weekly Report/
├── Okta/
│   ├── README.md                  # Okta scripts, CC behavior, and input file formats
│   └── Send-RITMEmails.ps1        # One email per RITM/INC ticket
├── Weekly Report/
│   ├── README.md                  # Weekly report script notes
│   └── Weekly-TicketReport.ps1    # Weekly ticket report email
├── Server Tools/
│   ├── README.md                  # RSA exemption GUI notes
│   ├── Set-RSAExemption.ps1       # GUI: add/remove/check the exemption account
│   └── RSAExemption.Core.ps1      # Shared worker logic
├── CHANGELOG.md
├── CLAUDE.md                      # Guidance for Claude Code
└── README.md
```

Input data (`*.csv`, `*.xlsx` in the script folders) is git-ignored. Use the blank files in `templates/` as a starting point. See `.gitignore`.

## Requirements

- Windows with PowerShell 5.1 (included with Windows 10 and 11)
- Microsoft Outlook (desktop), for the email scripts
- Claude Code (optional)

## Running

1. Double-click `menu.bat` (or right-click `Script Menu.ps1` > Run with PowerShell).
2. Pick `1` for Okta or `2` for Weekly Report, then pick a mode. Pick `3` for the RSA Exemption window (see `Server Tools/README.md`).
3. `Preview` prints only. `Draft` saves to Outlook Drafts. `Send` sends the emails and requires typing `SEND`.

## Adding a script

1. Put the script in the matching folder.
2. Add a comment-based help header (`.SYNOPSIS`, `.DESCRIPTION`, `.EXAMPLE`).
3. Add a menu entry in `Script Menu.ps1` (the menu lists scripts explicitly, so new scripts are not discovered automatically).
4. Add a line to `CHANGELOG.md` under "Unreleased".

## Setting up on another machine

```bash
git clone https://github.com/Ttruong121/Automations_Deloitte.git
```

Then copy your input files (CSV and XLSX) into the matching folders. They are not stored in Git. Start from the blank files in `templates/` if you need a fresh sheet.

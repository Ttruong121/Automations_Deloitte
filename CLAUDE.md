# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this repo is

A set of Windows PowerShell scripts that draft emails for recurring work. Each script formats its draft for one use case. Scripts are launched through `Script Menu.ps1` in the repo root.

## Layout

- `Script Menu.ps1` - the main menu. Option 1 runs the Okta scripts, option 2 runs the Weekly Report script. The menu lists its scripts explicitly, so a new script needs a menu entry.
- `menu.bat` - double-click launcher for the menu.
- `Okta/Send-RITMEmails.ps1` - one Outlook email per RITM/INC ticket (types `New` and `ReEnable`). Reads the optional `CC_Email` column for client CCs.
- `Weekly Report/Weekly-TicketReport.ps1` - weekly ticket report email built from `task.xlsx`.
- `templates/` - blank, header-only versions of the input files (`Okta/*.csv`, `Weekly Report/task.xlsx`). These are tracked. Never put real data in them.
- `CHANGELOG.md` - update this for every notable change.

## Conventions

- **Language:** PowerShell 5.1 compatible. Do not use PowerShell 7-only syntax (such as `??`, `?.`, or ternary operators) unless the script says it requires PowerShell 7.
- **Paths:** use `$PSScriptRoot` or `Join-Path`, never hard-coded absolute paths like `C:\Users\...`. The repo lives in OneDrive and may be moved.
- **Names:** new scripts use `Verb-Noun.ps1` (for example, `Draft-WeeklyStatus.ps1`), with no spaces. Existing script names stay as they are.
- **Headers:** each script starts with a comment-based help block (`.SYNOPSIS`, `.DESCRIPTION`, `.NOTES` for inputs and outputs).
- **Output:** the current scripts create Outlook items directly and do not write files. If a script writes output, use `output/` (git-ignored).
- **Shared logic:** formatting used by more than one script goes in a shared helper, not copy-pasted.

## Security and privacy

- Never commit credentials, passwords, API tokens, Okta org URLs with tenant details, user lists, or report data. `.gitignore` covers the input CSV and XLSX files in the script folders, plus `output/`, `data/`, `drafts/`, `.env`, and `credentials*`. Do not work around it.
- `Okta/Re-Enable List.csv` contains plaintext passwords. Never read its contents into chat, logs, or commits. Check only row counts.
- **Known exceptions:** `Send-RITMEmails.ps1` and `Weekly-TicketReport.ps1` currently hard-code a CC address, recipient addresses, and a signature block with a real name and office address. Do not add more of these. Moving them to a local config file is an open decision.
- Read secrets from environment variables (for example, `$env:OKTA_TOKEN`) or a secure store. Never hard-code them.
- Scripts create drafts by default. Sending must stay behind an explicit mode and confirmation (the menu requires typing `SEND`). Do not add code that sends email without that confirmation.
- Do not add real names, email addresses, or company data to example files or comments. Use placeholders such as `user@example.com`.

## Testing

- There is no automated test suite yet. Check changes with `Preview` mode first, then `Draft`. Never test with `Send` against real data.
- Outlook is not available outside Windows. To test Draft or Send logic, stub the Outlook COM object (see the approach in the changelog entry) and use placeholder `example.com` addresses.
- Before finishing a change to a script, run it with sample input and confirm the output format matches what the use case requires.
- If you cannot run PowerShell in the environment, say so and verify by reading the code.

## Git

- Work on a feature branch, not directly on `main`.
- Keep commits focused. Update `CHANGELOG.md` under "Unreleased" in the same commit as the change.
- Do not create pull requests unless asked.

## When adding a new script

1. Confirm which category it belongs to. If it fits neither, ask before creating a new category.
2. Add the comment-based help header.
3. Add a menu entry in `Script Menu.ps1`.
4. Add a line under "Unreleased" in `CHANGELOG.md`.
5. If the script introduces a new formatting rule or input file, document it in that category's `README.md`.

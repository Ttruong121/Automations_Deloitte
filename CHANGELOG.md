# Changelog

All notable changes to this repo are documented here. Format is loosely based on [Keep a Changelog](https://keepachangelog.com/).

## [Unreleased]

### Added
- Repo structure with `Okta/` and `Weekly Report/` folders and per-folder READMEs.
- `Script Menu.ps1` and `menu.bat` launcher (main menu for Okta and Weekly Report).
- `Okta/Send-RITMEmails.ps1`: one email per RITM/INC ticket, for new and re-enabled accounts.
- `Weekly Report/Weekly-TicketReport.ps1`: weekly ticket report email from the ServiceNow export.
- `README.md`, `CLAUDE.md`, and this changelog.
- `.gitignore` for input CSV/XLSX files, generated output, secrets, and Windows/OneDrive artifacts.

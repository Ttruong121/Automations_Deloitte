# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this repo is

A set of Windows PowerShell scripts that draft emails for recurring work. Each script formats its draft for one use case. Scripts are launched through `menu.ps1`, which discovers them in the category folders.

## Layout

- `menu.ps1` - the menu. It scans `Okta/` and `Weekly Report/` for `*.ps1` files. Category names are in the `$Categories` array.
- `menu.bat` - double-click launcher for the menu.
- `Okta/` - Okta-related drafting scripts.
- `Weekly Report/` - weekly report drafting scripts.
- `CHANGELOG.md` - update this for every notable change.

## Conventions

- **Language:** PowerShell 5.1 compatible. Do not use PowerShell 7-only syntax (such as `??`, `?.`, or ternary operators) unless the script says it requires PowerShell 7.
- **Paths:** use `$PSScriptRoot` or `Join-Path`, never hard-coded absolute paths like `C:\Users\...`. The repo lives in OneDrive and may be moved.
- **Names:** scripts use `Verb-Noun.ps1` (for example, `Draft-WeeklyStatus.ps1`), with no spaces.
- **Headers:** each script starts with a comment-based help block (`.SYNOPSIS`, `.DESCRIPTION`, `.NOTES` for inputs and outputs).
- **Output:** write generated content to `output/` (git-ignored). Never write generated email text into tracked files.
- **Shared logic:** formatting used by more than one script goes in a shared helper, not copy-pasted.

## Security and privacy

- Never commit credentials, API tokens, Okta org URLs with tenant details, recipient lists, client names, or report data. `.gitignore` covers `output/`, `data/`, `drafts/`, `.env`, and `credentials*`; do not work around it.
- Read secrets from environment variables (for example, `$env:OKTA_TOKEN`) or a secure store. Never hard-code them.
- Scripts must create drafts for human review. Do not add any code that sends email automatically.
- Do not add real names, email addresses, or company data to example files or comments. Use placeholders such as `user@example.com`.

## Testing

- There is no automated test suite yet. Check changes by running `menu.ps1`, selecting the script, and confirming the draft output.
- Before finishing a change to a script, run it with sample input and confirm the output format matches what the use case requires.
- If you cannot run PowerShell in the environment, say so and verify by reading the code.

## Git

- Work on a feature branch, not directly on `main`.
- Keep commits focused. Update `CHANGELOG.md` under "Unreleased" in the same commit as the change.
- Do not create pull requests unless asked.

## When adding a new script

1. Confirm which category it belongs to. If it fits neither, ask before creating a new category.
2. Add the comment-based help header.
3. Add a line under "Unreleased" in `CHANGELOG.md`.
4. If the script introduces a new formatting rule, document it in that category's `README.md`.

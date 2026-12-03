# Weekly Report

Scripts for weekly report automation (for example, drafting the weekly status email in the agreed format for each use case).

## Adding a script

1. Save the script here as a `.ps1` file, using a short, descriptive name with no spaces (for example, `Draft-WeeklyStatus.ps1`).
2. Open the menu (`menu.bat` in the repo root) and press `R` to rescan. The script appears under `[Weekly Report]`.
3. Add a short header comment to the script describing what it does, its inputs, and where its output goes.

## Conventions

- Keep one script per use case, so the formatting for each use case stays separate and easy to change.
- Do not commit report data, recipient lists, or anything containing client or personal information. Those belong in the ignored `data/` or `output/` folders.
- Drafts should be created for review, not sent automatically.

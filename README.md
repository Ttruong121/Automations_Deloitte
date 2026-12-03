# Automations

A collection of PowerShell scripts that automate email drafting for recurring work. Each script formats its draft for a specific use case. A single menu launches all of them.

## Structure

```
Automations/
├── menu.bat              # Double-click to open the menu (launches menu.ps1)
├── menu.ps1              # Lists and runs every script in the category folders
├── Okta/                 # Okta-related email drafting scripts
│   └── README.md
├── Weekly Report/        # Weekly report email drafting scripts
│   └── README.md
├── CHANGELOG.md          # History of notable changes
├── CLAUDE.md             # Instructions for Claude Code working in this repo
└── README.md
```

Ignored by Git (see `.gitignore`): `output/`, `data/`, `drafts/`, logs, and any secrets or `.env` files.

## Requirements

- Windows with PowerShell 5.1 or later (included with Windows 10 and 11)
- Git for Windows (optional, for version control)
- Claude Code (optional, for working on the repo with Claude)

## Running the menu

1. Double-click `menu.bat`, or run from PowerShell:
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\menu.ps1
   ```
2. Enter the number of the script to run.
3. Press `R` to rescan after adding new scripts. Press `Q` to quit.

## Adding a new script

1. Put the `.ps1` file in the matching category folder (`Okta` or `Weekly Report`).
2. Start the script with a comment header covering its purpose, inputs, and output.
3. Press `R` in the menu, or restart it.

To add a new category, create the folder under the repo root and add its name to the `$Categories` list at the top of `menu.ps1`.

## Setting up on your machine

This repo is kept in Git so that changes are tracked and can be shared. To get it working on your Windows machine:

```bash
git clone https://github.com/Ttruong121/Automations_Deloitte.git
```

If you are working inside your OneDrive folder (`Claude\Automation`), clone it there or copy the scripts in. Keep `output/` and `data/` local, since they are excluded from Git.

## Working with Claude

`CLAUDE.md` tells Claude Code how this repo is organized, its conventions, and what it should and should not do. Start Claude Code from the repo root so it picks up that file automatically.

## Contributing

1. Make changes on a feature branch.
2. Update `CHANGELOG.md` under "Unreleased".
3. Open a pull request for review.

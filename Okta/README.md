# Okta

Scripts for Okta-related automation (for example, drafting account, access, or provisioning emails that follow the Okta formatting).

## Adding a script

1. Save the script here as a `.ps1` file, using a short, descriptive name with no spaces (for example, `Draft-AccessRequest.ps1`).
2. Open the menu (`menu.bat` in the repo root) and press `R` to rescan. The script appears under `[Okta]`.
3. Add a short header comment to the script describing what it does, its inputs, and where its output goes.

## Conventions

- Do not hard-code credentials, API tokens, or Okta org URLs. Read them from environment variables or a secure store (for example, `$env:OKTA_ORG_URL`, `$env:OKTA_TOKEN`).
- Drafts should be created for review, not sent automatically.
- Put shared email formatting in a single helper rather than copying it into each script.

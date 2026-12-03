# Okta

## Scripts

- `Send-RITMEmails.ps1` - creates one Outlook email per RITM/INC ticket, listing every user on that ticket so ServiceNow adds it to the ticket notes.
  - Type `New` uses `1 - Import List.csv` (subject "Okta Account Creation").
  - Type `ReEnable` uses `Re-Enable List.csv` (subject "Okta Re-Enable").
  - Modes: `Preview` (print only), `Draft` (save to Outlook Drafts), `Send` (requires typing `SEND`).
  - Run after the accounts are created in Okta and assigned to groups.

## Input files (not in Git)

Place these next to `Send-RITMEmails.ps1` on your machine. They are git-ignored because they contain user data.

| File | Columns |
| --- | --- |
| `1 - Import List.csv` | login, firstName, lastName, email, EmployeeType, Ticket_Number, Requester_Email, secondEmail, PhysicalOfficeName, URL |
| `Re-Enable List.csv` | Ticket_Number, login, Password, Requester_Email |
| `2 - Group List.csv` | userIdOrLogin (not used by the script yet) |

**Warning:** `Re-Enable List.csv` contains plaintext passwords. Delete the rows after sending, and do not copy the file to shared or synced locations.

## Conventions

- Do not commit the CSV files.
- Sheets must not contain commas inside a field (the script splits on commas).

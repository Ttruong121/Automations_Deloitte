# Okta

## Script

`Send-RITMEmails.ps1` creates one Outlook email per RITM/INC ticket. Each email lists every user on that ticket, so ServiceNow adds it to the ticket notes.

- Type `New` uses `1 - Import List.csv` (subject "Okta Account Creation").
- Type `ReEnable` uses `Re-Enable List.csv` (subject "Okta Re-Enable").
- Modes:
  - `Preview`: prints the To, CC, and subject for each ticket. Creates nothing.
  - `Draft` (default): saves each email to Outlook Drafts.
  - `Send`: sends each email. The menu asks you to type `SEND` before it runs.
- Run it after the accounts are created in Okta and assigned to their groups.

### CC behavior

Each email is sent To the ticket's requester. CC is always the service desk address (`-CcAddress`). If the requester wants a client copied, add the address to the `CC_Email` column:

- One address, or several separated by **semicolons** (not commas). Example: `client.a@example.com;client.b@example.com`
- Put the same value on every row for that ticket. If the rows on one ticket have different values, the ticket is skipped with a warning.
- An invalid address skips the ticket with a warning, so nothing is drafted or sent with a bad CC.
- Leave the column blank to CC only the service desk.

## Input files (not in Git)

Keep these next to `Send-RITMEmails.ps1` on your machine. They contain user data, so they are git-ignored. Start from the blank versions in `templates/Okta/`.

| File | Columns | Template |
| --- | --- | --- |
| `1 - Import List.csv` | login, firstName, lastName, email, EmployeeType, Ticket_Number, Requester_Email, secondEmail, PhysicalOfficeName, URL, **CC_Email** | `templates/Okta/1 - Import List.csv` |
| `Re-Enable List.csv` | Ticket_Number, login, Password, Requester_Email | `templates/Okta/Re-Enable List.csv` |
| `2 - Group List.csv` | userIdOrLogin (not used by the script) | `templates/Okta/2 - Group List.csv` |

`CC_Email` is the last column, so the existing columns keep their order for the Okta upload. The script reads it by name, and sheets without it still work.

**Warnings**

- `Re-Enable List.csv` contains plaintext passwords. Delete the rows after sending, and do not keep the file in a synced location.
- Sheets must not contain commas inside a field, because the script splits on commas.
- Okta's bulk upload has not been tested with the new `CC_Email` column. Run one small upload to confirm it accepts the file before using it for a full batch.

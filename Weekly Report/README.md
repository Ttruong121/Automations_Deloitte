# Weekly Report

## Script

`Weekly-TicketReport.ps1` reads the weekly ServiceNow export and builds the "Weekly Ticket Report" email with the workbook attached.

- Default window: the Saturday-to-Saturday week ending on the most recent Saturday (`-WeekEnding` overrides this).
- Modes: `Preview` (prints the numbers only), `Draft` (default), `Send`.
- Dynatrace and Low Disk Alert tickets are not in the export. Pass their counts with `-DynatraceCount` and `-LowDiskAlertCount`.

## Input file (not in Git)

Save the ServiceNow export as `task.xlsx` next to `Weekly-TicketReport.ps1`. It contains ticket data, so it is git-ignored. A blank version with the correct headers is in `templates/Weekly Report/task.xlsx`.

## Notes

- The script reads the .xlsx directly and does not need Excel.
- Recipients and the signature are currently hard-coded in the script.

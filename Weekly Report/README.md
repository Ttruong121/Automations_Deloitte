# Weekly Report

## Scripts

- `Weekly-TicketReport.ps1` - reads the weekly ServiceNow export and builds the "Weekly Ticket Report" email with the workbook attached.
  - Default window: the Saturday-to-Saturday week ending on the most recent Saturday (`-WeekEnding` overrides).
  - Modes: `Preview` (print numbers only), `Draft` (default), `Send`.
  - Dynatrace and Low Disk Alert tickets are not in the export. Pass their counts with `-DynatraceCount` and `-LowDiskAlertCount`.

## Input files (not in Git)

Place `task.xlsx` (the ServiceNow export) next to `Weekly-TicketReport.ps1`. It is git-ignored because it contains ticket data.

## Notes

- The script reads the .xlsx directly and does not need Excel.
- Recipients and the signature are currently hard-coded in the script.

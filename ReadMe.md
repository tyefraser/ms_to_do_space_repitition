# Microsoft To Do Spaced-Repetition Generator

Creates a configurable series of Microsoft To Do review tasks from learning topics stored in a CSV file. Each topic can link directly to a OneNote page or paragraph.

## Quick start

1. Place these files in the same folder:

   - `space_rep_code.ps1`
   - `spaced_reviews.csv`
   - `repetition_schedule.txt`

2. Open `spaced_reviews.csv` in Excel and retain either the four-column header:

   ```text
   ListName,Title,StartDate,OneNoteLink
   ```

   or the five-column header when task notes are required:

   ```text
   ListName,Title,StartDate,OneNoteLink,Notes
   ```

3. Add one row for each learning topic. Save the file as **CSV UTF-8**.

4. Open PowerShell in the folder containing the files.

5. Check the CSV, schedule and links without creating tasks:

   ```powershell
   .\space_rep_code.ps1 c
   ```

6. Check the inputs and manually confirm each OneNote link:

   ```powershell
   .\space_rep_code.ps1 c -OpenLinks
   ```

7. Validate, preview and create the tasks:

   ```powershell
   .\space_rep_code.ps1 fr -OpenLinks
   ```

   The full run is also selected when no mode is supplied:

   ```powershell
   .\space_rep_code.ps1
   ```

## Quick error fix: running scripts is disabled

If PowerShell reports that `space_rep_code.ps1 cannot be loaded because running scripts is disabled on this system`, run:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
Unblock-File -LiteralPath .\space_rep_code.ps1
.\space_rep_code.ps1 c -OpenLinks
```

The `Process` setting applies only to the current PowerShell window and disappears when that window is closed.

## Commands

Check only; no Microsoft To Do tasks are created:

```powershell
.\space_rep_code.ps1 c
```

Check only and open each task's OneNote link for sequential Y/N confirmation:

```powershell
.\space_rep_code.ps1 c -OpenLinks
```

Run all validation, show the task preview, confirm links and then request final approval before creating tasks:

```powershell
.\space_rep_code.ps1 fr -OpenLinks
```

Run the full process without opening links:

```powershell
.\space_rep_code.ps1 fr
```

Run the full process using the default mode:

```powershell
.\space_rep_code.ps1
```

Use different input files:

```powershell
.\space_rep_code.ps1 c -CsvPath ".\other.csv" -SchedulePath ".\other_schedule.txt"
```

## CSV structure

The first four columns are required and must remain in this order:

```text
ListName,Title,StartDate,OneNoteLink
```

`Notes` may be added as an optional fifth column:

```text
ListName,Title,StartDate,OneNoteLink,Notes
```

### ListName

The Microsoft To Do list that will contain the review tasks. The script creates the list if it does not already exist.

### Title

The base task title. The script adds ` - Review N` to each generated review task.

### StartDate

Accepted values include:

- `YYYY-MM-DD`, such as `2026-08-02`
- `DD/MM/YYYY`, such as `02/08/2026`
- `DD-MM-YYYY`, such as `02-08-2026`
- `DD-MM-YY`, such as `02-08-26`
- An Excel serial date
- Blank, which uses today's local date

Dates in the past or more than 365 days into the future produce warnings but do not automatically stop the run.

### OneNoteLink

In OneNote, use **Copy Link to Page** or **Copy Link to Paragraph**. The field accepts:

- An HTTPS OneNote or OneDrive link
- A `onenote:` application link
- Both links in a quoted multiline CSV field

When both are supplied, manual link checking prefers the `onenote:` link so the OneNote application opens. The HTTPS link remains available as a browser and cross-device fallback.

Fields containing commas or line breaks must be enclosed in double quotes.

### Notes

The optional `Notes` field is copied into the editable body of every generated review task. OneNote links are added below the notes.

Example with four columns:

```csv
Legal Learning,Navigating Credit,2026-08-02,"onenote:https://d.docs.live.net/EXAMPLE"
Financial Spreading,Lease Liabilities,,"https://onedrive.live.com/view.aspx?resid=EXAMPLE"
```

Example with notes:

```csv
ListName,Title,StartDate,OneNoteLink,Notes
Legal Learning,Navigating Credit,2026-08-02,"onenote:https://d.docs.live.net/EXAMPLE","Focus on the security structure and repayment sources."
```

## Repetition schedule

Every interval in `repetition_schedule.txt` is measured from the topic's individual start date.

Examples:

```text
0     Start date; bare numbers mean days
1d    One day after the start date
2w    Two weeks after the start date
3m    Three calendar months after the start date
1y    One calendar year after the start date
```

Comments begin with `#`. Entries can appear on separate lines or be comma-separated. Review dates must be strictly increasing.

## Validation

Errors stop the run. Examples include:

- Missing CSV or schedule files
- Missing, incorrectly ordered or unexpected CSV columns
- Rows containing a different number of fields from the header
- Malformed CSV quotation
- Blank list names, titles or OneNote links
- Invalid or impossible dates
- Invalid, duplicate or non-increasing schedule entries

Warnings do not automatically stop the run. Examples include:

- Start dates in the past
- Start dates more than 365 days ahead
- Private web links requiring Microsoft sign-in
- `onenote:` links that cannot be tested through an HTTP request
- Duplicate CSV topics

## OneNote link testing

The automated check validates link syntax. It can attempt an HTTP request only for HTTPS links. Private links may require an authenticated Microsoft session, so an HTTP response cannot prove that the intended page or paragraph was reached.

Use this command for reliable manual confirmation:

```powershell
.\space_rep_code.ps1 c -OpenLinks
```

The script processes one CSV task at a time. It displays the CSV row, list name and task title, opens the preferred OneNote link, and waits for Y/N confirmation. `Y` continues to the next task. `N` stops the run so the CSV link can be corrected.

## Created task details

Each generated task contains:

- The learning title and review number
- Its individual review due date
- Optional notes from the CSV
- A linked OneNote resource
- The OneNote application and web links when both were supplied

Reminder alerts are not added. The tasks use due dates and therefore appear in the relevant Microsoft To Do planned and due-date views.

## Duplicate protection

Before creating tasks, the script reads the existing tasks in each target list. It skips a task with the same generated title and due date. This prevents duplicate creation when a run is repeated or resumes after a partial failure.

Existing matching tasks are not updated with later CSV changes to notes or links. Delete the existing tasks before rerunning if they must be recreated with revised details.

## First full run

The script may install the Microsoft Graph authentication module and request Microsoft sign-in. It requests the delegated `Tasks.ReadWrite` permission required to create and read Microsoft To Do lists and tasks in the signed-in account.

## PowerShell execution policy

### Current PowerShell window only

Use this temporary setting:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
Unblock-File -LiteralPath .\space_rep_code.ps1
```

The setting is removed when the PowerShell window closes.

### Persistent setting for the current Windows user

Use:

```powershell
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
Unblock-File -LiteralPath .\space_rep_code.ps1
```

This normally does not require an administrator PowerShell window. `RemoteSigned` permits local scripts while downloaded scripts must be signed or individually unblocked.

### Check which policy is effective

Use:

```powershell
Get-ExecutionPolicy -List
```

A `MachinePolicy` or `UserPolicy` imposed through Windows Group Policy takes precedence over `Process` and `CurrentUser` settings.

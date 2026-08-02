MICROSOFT TO DO SPACED-REPETITION GENERATOR

FILES
  space_rep_code.ps1          Main script
  spaced_reviews.csv          Learning topics to process
  repetition_schedule.txt    Review offsets measured from each start date

QUICK START
  1. Extract or place all three files in the same folder.
  2. Open spaced_reviews.csv in Excel.
  3. Keep the exact four-column header:
       ListName,Title,StartDate,OneNoteLink
  4. Add one row per learning topic.
  5. In OneNote, use Copy Link to Page or Copy Link to Paragraph.
  6. Put the first HTTPS line into OneNoteLink.
  7. Save the CSV as CSV UTF-8.
  8. Run a check:
       .\space_rep_code.ps1 c
  9. Run the full process:
       .\space_rep_code.ps1 fr
     The full process is also the default:
       .\space_rep_code.ps1

  Example CSV rows:
    Legal Learning,Navigating Credit,2026-08-02,"https://onedrive.live.com/view.aspx?resid=YOUR_LINK"
    Financial Spreading,Lease Liabilities,,"https://onedrive.live.com/view.aspx?resid=YOUR_LINK"

COMMANDS
  Check only; never creates tasks:
    .\space_rep_code.ps1 c

  Check and open each unique link for manual confirmation:
    .\space_rep_code.ps1 c -OpenLinks

  Full run; validates, previews, and asks for Y/N confirmation:
    .\space_rep_code.ps1 fr

  Full run is selected when no mode is supplied:
    .\space_rep_code.ps1

  Use different input files:
    .\space_rep_code.ps1 c -CsvPath ".\other.csv" -SchedulePath ".\other_schedule.txt"

CSV RULES
  Required columns, in this exact order:
    ListName,Title,StartDate,OneNoteLink

  ListName:
    The Microsoft To Do list to use. The script creates it if needed.

  Title:
    The base task title. The script adds " - Review N".

  StartDate:
    Preferred format: YYYY-MM-DD.
    DD/MM/YYYY is also accepted.
    A blank value uses today's local date.

  OneNoteLink:
    Use the first HTTPS line produced by OneNote's Copy Link command.
    The script also accepts a quoted multiline CSV field containing both the
    HTTPS and onenote: links, but the HTTPS line alone is simpler.

SCHEDULE RULES
  Every interval is measured from StartDate.

  Examples:
    0       Start date; bare numbers mean days
    1d      One day after the start date
    2w      Two weeks after the start date
    3m      Three calendar months after the start date
    1y      One calendar year after the start date

  Comments begin with #. Entries can be on separate lines or comma-separated.
  Review dates must be strictly increasing.

VALIDATION
  Errors stop the run. Examples:
    Missing files or headers
    Incorrect column counts
    Malformed quoted CSV fields
    Blank list names, titles, or links
    Invalid dates
    Invalid or non-increasing schedule entries

  Warnings do not stop the run. Examples:
    Start date in the past
    Start date more than 365 days ahead
    Link requires sign-in or cannot be tested automatically
    Duplicate CSV topics

LINK TESTING
  The automated check tests URL syntax and attempts an HTTP request. A private
  OneNote link may require an authenticated browser, so the automated result
  cannot prove that the intended page or paragraph is displayed.

  Use this command for the reliable manual check:
    .\space_rep_code.ps1 c -OpenLinks

DUPLICATE PROTECTION
  Before creation, the script reads existing tasks in each target list. It
  skips any task having the same generated title and due date. This makes a
  rerun safe after a partial failure.

FIRST FULL RUN
  Microsoft Graph may install a Microsoft module and request sign-in and
  Tasks.ReadWrite permission. This allows the script to create Microsoft To Do
  lists and tasks in the signed-in account.

POWERSHELL EXECUTION POLICY
  If Windows blocks the script, use this for the current PowerShell window:
    Set-ExecutionPolicy -Scope Process Bypass

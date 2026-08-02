[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet("c", "fr")]
    [string]$Mode = "fr",

    [switch]$OpenLinks,

    [string]$CsvPath = (Join-Path $PSScriptRoot "spaced_reviews.csv"),

    [string]$SchedulePath = (Join-Path $PSScriptRoot "repetition_schedule.txt")
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$ScriptVersion = "1.4.1"

$RequiredHeaders = @("ListName", "Title", "StartDate", "OneNoteLink")
$OptionalHeader = "Notes"
$FutureStartWarningDays = 365
$MaximumCsvRows = 1000

$script:ValidationErrors = @()
$script:ValidationWarnings = @()

function Add-ValidationError {
    param([string]$Message)
    $script:ValidationErrors += $Message
}

function Add-ValidationWarning {
    param([string]$Message)
    $script:ValidationWarnings += $Message
}

function Get-ObjectValue {
    param(
        [object]$Object,
        [string]$Name
    )

    if ($null -eq $Object) {
        return $null
    }

    if ($Object -is [System.Collections.IDictionary]) {
        return $Object[$Name]
    }

    $Property = $Object.PSObject.Properties[$Name]
    if ($null -ne $Property) {
        return $Property.Value
    }

    return $null
}

function Read-StrictCsv {
    param([string]$Path)

    $Records = @()

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Add-ValidationError "CSV file not found: $Path. Create spaced_reviews.csv in the script folder or pass -CsvPath."
        return $Records
    }

    try {
        Add-Type -AssemblyName Microsoft.VisualBasic

        $Parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($Path)
        $Parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
        $Parser.SetDelimiters(",")
        $Parser.HasFieldsEnclosedInQuotes = $true
        $Parser.TrimWhiteSpace = $false

        try {
            if ($Parser.EndOfData) {
                Add-ValidationError "The CSV file is empty. Add the header row and at least one data row."
                return $Records
            }

            $Headers = @($Parser.ReadFields())
            if ($Headers.Count -gt 0) {
                $Headers[0] = $Headers[0].TrimStart([char]0xFEFF)
            }

            $HeaderCountIsValid = ($Headers.Count -eq 4 -or $Headers.Count -eq 5)
            $HasNotesColumn = ($Headers.Count -eq 5)

            if (-not $HeaderCountIsValid) {
                Add-ValidationError (
                    "The CSV header has {0} columns. Use either four columns ({1}) or five columns ({1}, {2})." -f
                    $Headers.Count,
                    ($RequiredHeaders -join ", "),
                    $OptionalHeader
                )
            }
            else {
                for ($Index = 0; $Index -lt $RequiredHeaders.Count; $Index++) {
                    if ($Headers[$Index].Trim() -cne $RequiredHeaders[$Index]) {
                        Add-ValidationError (
                            "CSV column {0} must be named '{1}', but it is '{2}'." -f
                            ($Index + 1),
                            $RequiredHeaders[$Index],
                            $Headers[$Index]
                        )
                    }
                }

                if ($HasNotesColumn -and $Headers[4].Trim() -cne $OptionalHeader) {
                    Add-ValidationError "CSV column 5 must be named 'Notes', but it is '$($Headers[4])'."
                }
            }

            $DataRowNumber = 0

            while (-not $Parser.EndOfData) {
                $DataRowNumber++
                $ApproximateFileLine = $Parser.LineNumber

                try {
                    $Fields = @($Parser.ReadFields())
                }
                catch [Microsoft.VisualBasic.FileIO.MalformedLineException] {
                    Add-ValidationError (
                        "CSV data row {0}, near file line {1}, is malformed. Check commas and matching double quotes." -f
                        $DataRowNumber,
                        $ApproximateFileLine
                    )
                    continue
                }

                if ($Fields.Count -ne $Headers.Count) {
                    Add-ValidationError (
                        "CSV data row {0}, near file line {1}, has {2} columns; the header has {3}. Put fields containing commas or line breaks inside double quotes." -f
                        $DataRowNumber,
                        $ApproximateFileLine,
                        $Fields.Count,
                        $Headers.Count
                    )
                    continue
                }

                $NonBlankFields = @($Fields | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
                if ($NonBlankFields.Count -eq 0) {
                    Add-ValidationWarning "CSV data row $DataRowNumber is blank and will be ignored."
                    continue
                }

                $Records += [pscustomobject][ordered]@{
                    CsvRowNumber = $DataRowNumber
                    FileLine     = $ApproximateFileLine
                    ListName     = [string]$Fields[0]
                    Title        = [string]$Fields[1]
                    StartDate    = [string]$Fields[2]
                    OneNoteLink  = [string]$Fields[3]
                    Notes        = $(if ($HasNotesColumn) { [string]$Fields[4] } else { "" })
                }
            }
        }
        finally {
            $Parser.Close()
        }
    }
    catch {
        Add-ValidationError "The CSV could not be read: $($_.Exception.Message)"
    }

    if ($Records.Count -eq 0) {
        Add-ValidationError "The CSV contains no usable data rows. Add at least one learning topic."
    }

    if ($Records.Count -gt $MaximumCsvRows) {
        Add-ValidationError "The CSV contains $($Records.Count) rows. The maximum supported in one run is $MaximumCsvRows. Split it into smaller files."
    }
    elseif ($Records.Count -gt 100) {
        Add-ValidationWarning "The CSV contains $($Records.Count) topics and will create many tasks. Consider processing it in smaller batches."
    }

    return $Records
}

function Read-RepetitionSchedule {
    param([string]$Path)

    $Schedule = @()

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Add-ValidationError "Schedule file not found: $Path. Create repetition_schedule.txt in the script folder or pass -SchedulePath."
        return $Schedule
    }

    try {
        $Lines = @(Get-Content -LiteralPath $Path -Encoding UTF8)
    }
    catch {
        Add-ValidationError "The schedule file could not be read: $($_.Exception.Message)"
        return $Schedule
    }

    $EntryNumber = 0

    for ($LineIndex = 0; $LineIndex -lt $Lines.Count; $LineIndex++) {
        $WithoutComment = ($Lines[$LineIndex] -split "#", 2)[0]
        $Tokens = $WithoutComment -split ","

        foreach ($Token in $Tokens) {
            $CleanToken = $Token.Trim()
            if ([string]::IsNullOrWhiteSpace($CleanToken)) {
                continue
            }

            $EntryNumber++
            $Pattern = "^\+?(?<Value>\d+)\s*(?<Unit>d|day|days|w|week|weeks|m|month|months|y|year|years)?$"
            $Match = [regex]::Match($CleanToken, $Pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)

            if (-not $Match.Success) {
                Add-ValidationError (
                    "Invalid schedule entry '{0}' on schedule line {1}. Use values such as 0, 1d, 2w, 3m, or 1y." -f
                    $CleanToken,
                    ($LineIndex + 1)
                )
                continue
            }

            [int]$Value = $Match.Groups["Value"].Value
            $RawUnit = $Match.Groups["Unit"].Value.ToLowerInvariant()

            switch -Regex ($RawUnit) {
                "^$|^d|^day" { $Unit = "d"; $Maximum = 36500; break }
                "^w|^week"   { $Unit = "w"; $Maximum = 5200; break }
                "^m|^month"  { $Unit = "m"; $Maximum = 1200; break }
                "^y|^year"   { $Unit = "y"; $Maximum = 100; break }
                default       { $Unit = $null; $Maximum = 0 }
            }

            if ($Value -gt $Maximum) {
                Add-ValidationError "Schedule entry '$CleanToken' is too large. The maximum for unit '$Unit' is $Maximum."
                continue
            }

            $Schedule += [pscustomobject]@{
                ReviewNumber = $EntryNumber
                Value        = $Value
                Unit         = $Unit
                Source       = $CleanToken
            }
        }
    }

    if ($Schedule.Count -eq 0) {
        Add-ValidationError "The schedule contains no review intervals. Add at least one value, such as 0."
    }

    $DuplicateEntries = @(
        $Schedule |
        Group-Object -Property { "{0}{1}" -f $_.Value, $_.Unit } |
        Where-Object { $_.Count -gt 1 }
    )

    foreach ($Duplicate in $DuplicateEntries) {
        Add-ValidationError "The schedule contains duplicate interval '$($Duplicate.Name)'. Remove the duplicate."
    }

    if ($Schedule.Count -gt 0) {
        $First = $Schedule[0]
        if (-not ($First.Value -eq 0 -and $First.Unit -eq "d")) {
            Add-ValidationWarning "The first schedule entry is not 0. No review task will be due on the topic's start date."
        }
    }

    return $Schedule
}

function Convert-ToStartDate {
    param(
        [string]$Text,
        [int]$CsvRowNumber
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return (Get-Date).Date
    }

    $CleanText = $Text.Trim().TrimStart([char]39)
    $Year = $null
    $Month = $null
    $Day = $null

    if ($CleanText -match "^(?<Year>\d{4})[-/](?<Month>\d{1,2})[-/](?<Day>\d{1,2})$") {
        $Year = [int]$Matches["Year"]
        $Month = [int]$Matches["Month"]
        $Day = [int]$Matches["Day"]
    }
    elseif ($CleanText -match "^(?<Day>\d{1,2})[-/](?<Month>\d{1,2})[-/](?<Year>\d{4})$") {
        $Year = [int]$Matches["Year"]
        $Month = [int]$Matches["Month"]
        $Day = [int]$Matches["Day"]
    }
    elseif ($CleanText -match "^(?<Day>\d{1,2})[-/](?<Month>\d{1,2})[-/](?<Year>\d{2})$") {
        $Year = 2000 + [int]$Matches["Year"]
        $Month = [int]$Matches["Month"]
        $Day = [int]$Matches["Day"]
        Add-ValidationWarning "CSV data row $CsvRowNumber uses a two-digit year in StartDate '$Text'. It has been interpreted as $Year."
    }
    elseif ($CleanText -match "^\d{5}(\.\d+)?$") {
        try {
            $SerialNumber = [double]::Parse(
                $CleanText,
                [System.Globalization.CultureInfo]::InvariantCulture
            )
            $SerialDate = [datetime]::FromOADate($SerialNumber).Date
            Add-ValidationWarning "CSV data row $CsvRowNumber contains Excel serial date '$Text'. It has been interpreted as $($SerialDate.ToString('dd MMM yyyy'))."
            return $SerialDate
        }
        catch {
            Add-ValidationError "CSV data row $CsvRowNumber contains invalid Excel serial date '$Text'."
            return $null
        }
    }
    else {
        Add-ValidationError "CSV data row $CsvRowNumber has invalid StartDate '$Text'. Use YYYY-MM-DD, DD-MM-YY, DD/MM/YYYY, an Excel serial date, or leave it blank for today."
        return $null
    }

    try {
        $ConstructedDate = Get-Date `
            -Year $Year `
            -Month $Month `
            -Day $Day `
            -Hour 0 `
            -Minute 0 `
            -Second 0

        return $ConstructedDate.Date
    }
    catch {
        Add-ValidationError "CSV data row $CsvRowNumber has an impossible StartDate '$Text'. Check the day, month, and leap year."
        return $null
    }
}

function Get-DateFromScheduleEntry {
    param(
        [datetime]$StartDate,
        [object]$Entry,
        [int]$CsvRowNumber
    )

    try {
        switch ($Entry.Unit) {
            "d" { return $StartDate.AddDays($Entry.Value) }
            "w" { return $StartDate.AddDays(7 * $Entry.Value) }
            "m" { return $StartDate.AddMonths($Entry.Value) }
            "y" { return $StartDate.AddYears($Entry.Value) }
            default {
                Add-ValidationError "CSV data row $CsvRowNumber encountered unsupported schedule unit '$($Entry.Unit)'."
                return $null
            }
        }
    }
    catch {
        Add-ValidationError "CSV data row $CsvRowNumber could not calculate schedule entry '$($Entry.Source)': $($_.Exception.Message)"
        return $null
    }
}

function Get-OneNoteLinks {
    param(
        [string]$LinkText,
        [int]$CsvRowNumber
    )

    if ([string]::IsNullOrWhiteSpace($LinkText)) {
        Add-ValidationError "CSV data row $CsvRowNumber has a blank OneNoteLink. Paste an HTTPS link, a onenote: app link, or both lines copied from OneNote."
        return $null
    }

    if ($LinkText -match "REPLACE_WITH_YOUR_LINK") {
        Add-ValidationError "CSV data row $CsvRowNumber still contains the sample link placeholder. Replace it with a link copied from OneNote."
        return $null
    }

    $Lines = @(
        $LinkText -split "\r?\n" |
        ForEach-Object { $_.Trim() } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    )

    $WebLink = $Lines |
        Where-Object { $_ -match "^https://" } |
        Select-Object -First 1

    $AppLink = $Lines |
        Where-Object { $_ -match "^onenote:" } |
        Select-Object -First 1

    if (
        [string]::IsNullOrWhiteSpace([string]$WebLink) -and
        [string]::IsNullOrWhiteSpace([string]$AppLink)
    ) {
        Add-ValidationError "CSV data row $CsvRowNumber does not contain an HTTPS or onenote: link. Copy the page or paragraph link from OneNote again."
        return $null
    }

    if (-not [string]::IsNullOrWhiteSpace([string]$WebLink)) {
        [System.Uri]$WebUri = $null
        if (-not [System.Uri]::TryCreate([string]$WebLink, [System.UriKind]::Absolute, [ref]$WebUri)) {
            Add-ValidationError "CSV data row $CsvRowNumber contains an invalid HTTPS link. Copy the link from OneNote again."
            return $null
        }

        if ($WebUri.Scheme -ne "https") {
            Add-ValidationError "CSV data row $CsvRowNumber contains an invalid web-link scheme '$($WebUri.Scheme)'."
            return $null
        }

        $HostLooksExpected = (
            $WebUri.Host -eq "onedrive.live.com" -or
            $WebUri.Host -eq "1drv.ms" -or
            $WebUri.Host -eq "www.onenote.com" -or
            $WebUri.Host -eq "onenote.com" -or
            $WebUri.Host -like "*.sharepoint.com"
        )

        if (-not $HostLooksExpected) {
            Add-ValidationWarning "CSV data row $CsvRowNumber uses link host '$($WebUri.Host)', which is not a usual OneNote, OneDrive, or SharePoint host. Confirm it manually."
        }
    }

    if (-not [string]::IsNullOrWhiteSpace([string]$AppLink)) {
        [System.Uri]$AppUri = $null
        if (-not [System.Uri]::TryCreate([string]$AppLink, [System.UriKind]::Absolute, [ref]$AppUri)) {
            Add-ValidationError "CSV data row $CsvRowNumber contains an invalid onenote: app link. Copy the link from OneNote again."
            return $null
        }

        if ($AppUri.Scheme -ne "onenote") {
            Add-ValidationError "CSV data row $CsvRowNumber contains an invalid OneNote app-link scheme '$($AppUri.Scheme)'."
            return $null
        }
    }

    return [pscustomobject]@{
        WebLink = [string]$WebLink
        AppLink = [string]$AppLink
        OpenLink = $(
            if (-not [string]::IsNullOrWhiteSpace([string]$AppLink)) {
                [string]$AppLink
            }
            else {
                [string]$WebLink
            }
        )
    }
}

function Test-WebLinkReachability {
    param(
        [string]$WebLink,
        [int]$CsvRowNumber
    )

    try {
        $Response = Invoke-WebRequest `
            -Uri $WebLink `
            -Method Head `
            -MaximumRedirection 5 `
            -TimeoutSec 15 `
            -UseBasicParsing

        if ($Response.StatusCode -lt 200 -or $Response.StatusCode -ge 400) {
            Add-ValidationWarning "CSV data row $CsvRowNumber returned HTTP status $($Response.StatusCode). Open the link manually to confirm access."
        }
    }
    catch {
        $StatusCode = $null
        if ($null -ne $_.Exception.Response) {
            try {
                $StatusCode = [int]$_.Exception.Response.StatusCode
            }
            catch {
                $StatusCode = $null
            }
        }

        if ($StatusCode -eq 401 -or $StatusCode -eq 403) {
            Add-ValidationWarning "CSV data row $CsvRowNumber requires Microsoft sign-in or permission. This can be normal for a private OneNote link; use -OpenLinks to confirm it manually."
        }
        elseif ($null -ne $StatusCode) {
            Add-ValidationWarning "CSV data row $CsvRowNumber link check returned HTTP status $StatusCode. Use -OpenLinks to confirm it manually."
        }
        else {
            Add-ValidationWarning "CSV data row $CsvRowNumber link could not be tested automatically: $($_.Exception.Message). Use -OpenLinks to confirm it manually."
        }
    }
}

function Show-ValidationMessages {
    if ($script:ValidationErrors.Count -gt 0) {
        Write-Host ""
        Write-Host "ERRORS" -ForegroundColor Red
        for ($Index = 0; $Index -lt $script:ValidationErrors.Count; $Index++) {
            Write-Host ("  {0}. {1}" -f ($Index + 1), $script:ValidationErrors[$Index]) -ForegroundColor Red
        }
    }

    if ($script:ValidationWarnings.Count -gt 0) {
        Write-Host ""
        Write-Host "WARNINGS" -ForegroundColor Yellow
        for ($Index = 0; $Index -lt $script:ValidationWarnings.Count; $Index++) {
            Write-Host ("  {0}. {1}" -f ($Index + 1), $script:ValidationWarnings[$Index]) -ForegroundColor Yellow
        }
    }
}

function Convert-GraphDueDate {
    param([object]$Value)

    if ($null -eq $Value) {
        return $null
    }

    if ($Value -is [datetime]) {
        return $Value.Date
    }

    if ($Value -is [datetimeoffset]) {
        return $Value.Date
    }

    $Text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $null
    }

    $Year = $null
    $Month = $null
    $Day = $null

    if ($Text -match "^(?<Year>\d{4})-(?<Month>\d{1,2})-(?<Day>\d{1,2})(?:T|\s|$)") {
        $Year = [int]$Matches["Year"]
        $Month = [int]$Matches["Month"]
        $Day = [int]$Matches["Day"]
    }
    elseif ($Text -match "^(?<Day>\d{1,2})[-/](?<Month>\d{1,2})[-/](?<Year>\d{4})(?:\s|$)") {
        $Year = [int]$Matches["Year"]
        $Month = [int]$Matches["Month"]
        $Day = [int]$Matches["Day"]
    }
    else {
        return $null
    }

    try {
        $Date = Get-Date `
            -Year $Year `
            -Month $Month `
            -Day $Day `
            -Hour 0 `
            -Minute 0 `
            -Second 0

        return $Date.Date
    }
    catch {
        return $null
    }
}

function Get-TaskKey {
    param(
        [string]$Title,
        [datetime]$DueDate
    )

    return "{0}|{1}" -f $Title.Trim().ToLowerInvariant(), $DueDate.ToString("yyyy-MM-dd")
}

function Get-AllGraphCollectionItems {
    param([string]$InitialUri)

    $Items = @()
    $NextUri = $InitialUri

    while (-not [string]::IsNullOrWhiteSpace($NextUri)) {
        $Page = Invoke-MgGraphRequest -Method GET -Uri $NextUri
        $PageItems = @(Get-ObjectValue -Object $Page -Name "value")
        if ($PageItems.Count -gt 0 -and $null -ne $PageItems[0]) {
            $Items += $PageItems
        }

        $NextUriValue = Get-ObjectValue -Object $Page -Name "@odata.nextLink"
        if ($null -eq $NextUriValue) {
            $NextUri = $null
        }
        else {
            $NextUri = [string]$NextUriValue
        }
    }

    return $Items
}

Write-Host "Microsoft To Do spaced-repetition task generator"
Write-Host "Script version: $ScriptVersion"
Write-Host "Mode: $Mode"
Write-Host "CSV: $CsvPath"
Write-Host "Schedule: $SchedulePath"

$CsvRecords = @(Read-StrictCsv -Path $CsvPath)
$Schedule = @(Read-RepetitionSchedule -Path $SchedulePath)
$Today = (Get-Date).Date
$Jobs = @()
$SeenCsvJobs = @{}

foreach ($Row in $CsvRecords) {
    $ListName = $Row.ListName.Trim()
    $Title = $Row.Title.Trim()

    if ([string]::IsNullOrWhiteSpace($ListName)) {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) has a blank ListName."
    }
    elseif ($ListName.Length -gt 255) {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) ListName exceeds 255 characters. Shorten it."
    }
    elseif ($ListName -match "[\x00-\x1F]") {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) ListName contains a control character or line break."
    }

    if ([string]::IsNullOrWhiteSpace($Title)) {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) has a blank Title."
    }
    elseif ($Title.Length -gt 240) {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) Title exceeds 240 characters. Shorten it so the review suffix can be added."
    }
    elseif ($Title -match "[\x00-\x1F]") {
        Add-ValidationError "CSV data row $($Row.CsvRowNumber) Title contains a control character or line break."
    }

    if ($Row.ListName -cne $ListName) {
        Add-ValidationWarning "CSV data row $($Row.CsvRowNumber) ListName has leading or trailing spaces; they will be removed."
    }

    if ($Row.Title -cne $Title) {
        Add-ValidationWarning "CSV data row $($Row.CsvRowNumber) Title has leading or trailing spaces; they will be removed."
    }

    $StartDate = Convert-ToStartDate -Text $Row.StartDate -CsvRowNumber $Row.CsvRowNumber
    $OneNoteLinks = Get-OneNoteLinks -LinkText $Row.OneNoteLink -CsvRowNumber $Row.CsvRowNumber

    if ($null -ne $StartDate) {
        if ($StartDate -lt $Today) {
            Add-ValidationWarning "CSV data row $($Row.CsvRowNumber) StartDate $($StartDate.ToString('dd MMM yyyy')) is in the past. Some generated tasks may be immediately overdue."
        }
        elseif ($StartDate -gt $Today.AddDays($FutureStartWarningDays)) {
            Add-ValidationWarning "CSV data row $($Row.CsvRowNumber) StartDate $($StartDate.ToString('dd MMM yyyy')) is more than $FutureStartWarningDays days in the future. Confirm the year and date."
        }
    }

    $ReviewDates = @()
    if ($null -ne $StartDate) {
        foreach ($Entry in $Schedule) {
            $CalculatedDate = Get-DateFromScheduleEntry `
                -StartDate $StartDate `
                -Entry $Entry `
                -CsvRowNumber $Row.CsvRowNumber

            if ($null -ne $CalculatedDate) {
                $ReviewDates += [pscustomobject]@{
                    ReviewNumber = $Entry.ReviewNumber
                    Schedule     = $Entry.Source
                    Date         = $CalculatedDate.Date
                }
            }
        }

        for ($Index = 1; $Index -lt $ReviewDates.Count; $Index++) {
            if ($ReviewDates[$Index].Date -le $ReviewDates[$Index - 1].Date) {
                Add-ValidationError (
                    "CSV data row {0} schedule is not strictly increasing: review {1} ({2}) is not after review {3} ({4}). Reorder or change repetition_schedule.txt." -f
                    $Row.CsvRowNumber,
                    $ReviewDates[$Index].ReviewNumber,
                    $ReviewDates[$Index].Date.ToString("dd MMM yyyy"),
                    $ReviewDates[$Index - 1].ReviewNumber,
                    $ReviewDates[$Index - 1].Date.ToString("dd MMM yyyy")
                )
            }
        }
    }

    $CsvJobKey = "{0}|{1}|{2}" -f $ListName.ToLowerInvariant(), $Title.ToLowerInvariant(), $(
        if ($null -ne $StartDate) { $StartDate.ToString("yyyy-MM-dd") } else { "invalid" }
    )

    if ($SeenCsvJobs.ContainsKey($CsvJobKey)) {
        Add-ValidationWarning "CSV data row $($Row.CsvRowNumber) duplicates an earlier ListName, Title, and StartDate. Exact To Do task duplicates will be skipped during a full run."
    }
    else {
        $SeenCsvJobs[$CsvJobKey] = $true
    }

    $Jobs += [pscustomobject]@{
        CsvRowNumber = $Row.CsvRowNumber
        ListName     = $ListName
        Title        = $Title
        StartDate    = $StartDate
        OneNoteLink  = $Row.OneNoteLink.Trim()
        WebLink      = $(if ($null -ne $OneNoteLinks) { $OneNoteLinks.WebLink } else { "" })
        AppLink      = $(if ($null -ne $OneNoteLinks) { $OneNoteLinks.AppLink } else { "" })
        OpenLink     = $(if ($null -ne $OneNoteLinks) { $OneNoteLinks.OpenLink } else { "" })
        Notes        = $Row.Notes.Trim()
        ReviewDates  = $ReviewDates
    }
}

if ($script:ValidationErrors.Count -eq 0) {
    $CheckedLinks = @{}
    foreach ($Job in $Jobs) {
        if (-not [string]::IsNullOrWhiteSpace([string]$Job.WebLink)) {
            if (-not $CheckedLinks.ContainsKey($Job.WebLink)) {
                Write-Host "Checking link for CSV row $($Job.CsvRowNumber)..."
                Test-WebLinkReachability -WebLink $Job.WebLink -CsvRowNumber $Job.CsvRowNumber
                $CheckedLinks[$Job.WebLink] = $true
            }
        }
        elseif (-not [string]::IsNullOrWhiteSpace([string]$Job.AppLink)) {
            Add-ValidationWarning "CSV data row $($Job.CsvRowNumber) contains only a onenote: app link. It cannot be tested with an HTTP request; use -OpenLinks for manual confirmation."
        }
    }
}

Show-ValidationMessages

if ($script:ValidationErrors.Count -gt 0) {
    Write-Host ""
    Write-Host "Validation failed. No Microsoft To Do tasks were created." -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "VALIDATION PASSED" -ForegroundColor Green
Write-Host "CSV topics: $($Jobs.Count)"
Write-Host "Reviews per topic: $($Schedule.Count)"
Write-Host "Total proposed tasks: $($Jobs.Count * $Schedule.Count)"

Write-Host ""
Write-Host "TASK PREVIEW"

foreach ($Job in $Jobs) {
    Write-Host ""
    Write-Host "List name : $($Job.ListName)" -ForegroundColor Cyan
    Write-Host "Task title: $($Job.Title)"
    Write-Host "Start date: $($Job.StartDate.ToString('dd MMM yyyy'))"
    Write-Host "CSV row   : $($Job.CsvRowNumber)"
    Write-Host "Reviews:"

    foreach ($Review in $Job.ReviewDates) {
        Write-Host (
            "  Review {0,2}: {1}  [offset {2}]" -f
            $Review.ReviewNumber,
            $Review.Date.ToString("ddd dd MMM yyyy"),
            $Review.Schedule
        )
    }
}

if ($OpenLinks) {
    Write-Host ""
    Write-Host "MANUAL ONENOTE LINK CONFIRMATION" -ForegroundColor Cyan
    Write-Host "Each CSV task will be shown and its OneNote link opened separately."

    foreach ($Job in $Jobs) {
        Write-Host ""
        Write-Host "CSV row   : $($Job.CsvRowNumber)"
        Write-Host "List name : $($Job.ListName)" -ForegroundColor Cyan
        Write-Host "Task title: $($Job.Title)"
        if (-not [string]::IsNullOrWhiteSpace([string]$Job.AppLink)) {
            Write-Host "Opening OneNote app link..."
        }
        else {
            Write-Host "Opening OneNote web link..."
        }

        try {
            Start-Process -FilePath $Job.OpenLink
        }
        catch {
            Write-Host "Could not open the link for CSV row $($Job.CsvRowNumber): $($_.Exception.Message)" -ForegroundColor Red
            Write-Host "No Microsoft To Do tasks were created." -ForegroundColor Red
            exit 1
        }

        while ($true) {
            $LinkConfirmation = Read-Host "Does this link open the correct OneNote page or paragraph? Enter Y or N"

            if ($LinkConfirmation -match "^(y|yes)$") {
                Write-Host "Link confirmed." -ForegroundColor Green
                break
            }

            if ($LinkConfirmation -match "^(n|no)$") {
                Write-Host "Link rejected for CSV row $($Job.CsvRowNumber). Correct OneNoteLink in the CSV and run the check again." -ForegroundColor Red
                Write-Host "No Microsoft To Do tasks were created." -ForegroundColor Red
                exit 1
            }

            Write-Host "Invalid response. Enter Y or N." -ForegroundColor Yellow
        }
    }

    Write-Host ""
    Write-Host "All OneNote links were manually confirmed." -ForegroundColor Green
}

if ($Mode -eq "c") {
    Write-Host ""
    Write-Host "Check-only mode complete. No Microsoft To Do tasks were created." -ForegroundColor Green
    exit 0
}

Write-Host ""
$Confirmation = Read-Host "Create the proposed Microsoft To Do tasks? Enter Y to continue or N to stop"

if ($Confirmation -notmatch "^(y|yes)$") {
    Write-Host "Creation cancelled. No Microsoft To Do tasks were created."
    exit 0
}

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    Write-Host "Installing the Microsoft Graph connection module..."
    Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
}

Import-Module Microsoft.Graph.Authentication
Connect-MgGraph -Scopes "Tasks.ReadWrite" -NoWelcome

$TimeZone = [System.TimeZoneInfo]::Local.Id
$CreatedCount = 0
$SkippedCount = 0
$FailedCount = 0
$FailureMessages = @()
$ListCache = @{}
$ExistingKeysByListId = @{}

try {
    $ExistingLists = Get-AllGraphCollectionItems `
        -InitialUri "https://graph.microsoft.com/v1.0/me/todo/lists?`$top=100"

    foreach ($ExistingList in $ExistingLists) {
        $ExistingListName = [string](Get-ObjectValue -Object $ExistingList -Name "displayName")
        if (-not [string]::IsNullOrWhiteSpace($ExistingListName)) {
            $ListCache[$ExistingListName] = $ExistingList
        }
    }

    foreach ($Job in $Jobs) {
        try {
            if ($ListCache.ContainsKey($Job.ListName)) {
                $TargetList = $ListCache[$Job.ListName]
            }
            else {
                $ListPayload = @{
                    displayName = $Job.ListName
                } | ConvertTo-Json -Compress

                $TargetList = Invoke-MgGraphRequest `
                    -Method POST `
                    -Uri "https://graph.microsoft.com/v1.0/me/todo/lists" `
                    -Body $ListPayload `
                    -ContentType "application/json"

                $ListCache[$Job.ListName] = $TargetList
                Write-Host "Created To Do list: $($Job.ListName)" -ForegroundColor Cyan
            }

            $ListId = [string](Get-ObjectValue -Object $TargetList -Name "id")
            if ([string]::IsNullOrWhiteSpace($ListId)) {
                throw "Microsoft Graph returned a list without an ID."
            }

            $EncodedListId = [System.Uri]::EscapeDataString($ListId)
            $ListBaseUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$EncodedListId"

            if (-not $ExistingKeysByListId.ContainsKey($ListId)) {
                $ExistingTaskKeys = @{}
                $ExistingTasks = Get-AllGraphCollectionItems `
                    -InitialUri "$ListBaseUri/tasks?`$top=100"

                foreach ($ExistingTask in $ExistingTasks) {
                    $ExistingTitle = [string](Get-ObjectValue -Object $ExistingTask -Name "title")
                    $ExistingDueObject = Get-ObjectValue -Object $ExistingTask -Name "dueDateTime"
                    $ExistingDueValue = Get-ObjectValue -Object $ExistingDueObject -Name "dateTime"
                    $ExistingDueDate = Convert-GraphDueDate -Value $ExistingDueValue

                    if (-not [string]::IsNullOrWhiteSpace($ExistingTitle) -and $null -ne $ExistingDueDate) {
                        $ExistingKey = Get-TaskKey -Title $ExistingTitle -DueDate $ExistingDueDate
                        $ExistingTaskKeys[$ExistingKey] = $true
                    }
                    elseif (
                        -not [string]::IsNullOrWhiteSpace($ExistingTitle) -and
                        -not [string]::IsNullOrWhiteSpace([string]$ExistingDueValue)
                    ) {
                        Write-Warning "Existing task '$ExistingTitle' has an unrecognised due date '$ExistingDueValue'. It will be ignored during duplicate checking."
                    }
                }

                $ExistingKeysByListId[$ListId] = $ExistingTaskKeys
            }

            $TaskKeys = $ExistingKeysByListId[$ListId]

            foreach ($Review in $Job.ReviewDates) {
                $TaskTitle = "$($Job.Title) - Review $($Review.ReviewNumber)"
                $TaskKey = Get-TaskKey -Title $TaskTitle -DueDate $Review.Date

                if ($TaskKeys.ContainsKey($TaskKey)) {
                    Write-Host "Skipped existing task: $TaskTitle [$($Review.Date.ToString('dd MMM yyyy'))]" -ForegroundColor Yellow
                    $SkippedCount++
                    continue
                }

                $DueDateTime = $Review.Date.Date.AddHours(19)

                $BodySections = @()
                if (-not [string]::IsNullOrWhiteSpace([string]$Job.Notes)) {
                    $BodySections += $Job.Notes
                }

                $LinkLines = @("OneNote source:")
                if (-not [string]::IsNullOrWhiteSpace([string]$Job.AppLink)) {
                    $LinkLines += "Open in OneNote app: $($Job.AppLink)"
                }
                if (-not [string]::IsNullOrWhiteSpace([string]$Job.WebLink)) {
                    $LinkLines += "Open in browser: $($Job.WebLink)"
                }
                $BodySections += ($LinkLines -join "`r`n")

                $LinkedResources = @()
                if (-not [string]::IsNullOrWhiteSpace([string]$Job.AppLink)) {
                    $LinkedResources += @{
                        webUrl          = $Job.AppLink
                        applicationName = "Microsoft OneNote"
                        displayName     = "Open in OneNote app"
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace([string]$Job.WebLink)) {
                    $LinkedResources += @{
                        webUrl          = $Job.WebLink
                        applicationName = "Microsoft OneNote"
                        displayName     = "Open in OneNote for the web"
                    }
                }

                $TaskPayload = @{
                    title = $TaskTitle
                    body = @{
                        contentType = "text"
                        content     = ($BodySections -join "`r`n`r`n")
                    }
                    dueDateTime = @{
                        dateTime = $DueDateTime.ToString("yyyy-MM-ddTHH:mm:ss")
                        timeZone = $TimeZone
                    }
                    linkedResources = $LinkedResources
                }

                $TaskJson = $TaskPayload | ConvertTo-Json -Depth 5 -Compress

                try {
                    Invoke-MgGraphRequest `
                        -Method POST `
                        -Uri "$ListBaseUri/tasks" `
                        -Body $TaskJson `
                        -ContentType "application/json" |
                        Out-Null

                    $TaskKeys[$TaskKey] = $true
                    $CreatedCount++
                    Write-Host "Created: $TaskTitle [$($Review.Date.ToString('dd MMM yyyy'))]" -ForegroundColor Green
                }
                catch {
                    $FailedCount++
                    $Message = "Failed: $TaskTitle [$($Review.Date.ToString('dd MMM yyyy'))] - $($_.Exception.Message)"
                    $FailureMessages += $Message
                    Write-Host $Message -ForegroundColor Red
                }
            }
        }
        catch {
            $RemainingCount = $Job.ReviewDates.Count
            $FailedCount += $RemainingCount
            $Message = "Failed topic '$($Job.Title)' in list '$($Job.ListName)': $($_.Exception.Message)"
            $FailureMessages += $Message
            Write-Host $Message -ForegroundColor Red
        }
    }
}
finally {
    Disconnect-MgGraph -ErrorAction SilentlyContinue -WarningAction SilentlyContinue | Out-Null
}

Write-Host ""
Write-Host "RUN SUMMARY"
Write-Host "Created: $CreatedCount"
Write-Host "Skipped as existing: $SkippedCount"
Write-Host "Failed: $FailedCount"

if ($FailureMessages.Count -gt 0) {
    Write-Host ""
    Write-Host "FAILURES" -ForegroundColor Red
    foreach ($Message in $FailureMessages) {
        Write-Host "  $Message" -ForegroundColor Red
    }

    Write-Host "Rerun the script after correcting the failure. Exact existing tasks will be skipped."
    exit 1
}

Write-Host "Full run completed successfully." -ForegroundColor Green

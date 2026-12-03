# Export calendars from the signed-in Classic Outlook profile.
#requires -Version 5.1
$ErrorActionPreference = 'Stop'

function Get-OutlookSession {
    if ($env:OS -ne 'Windows_NT') {
        throw 'Run this script in Windows PowerShell with Classic Outlook installed.'
    }

    Write-Host 'Connecting to the signed-in Classic Outlook profile...'
    try {
        $application = New-Object -ComObject Outlook.Application
        $session = $application.GetNamespace('MAPI')
        $storeCount = $session.Stores.Count
        if ($storeCount -eq 0) { throw 'The Outlook profile has no open stores.' }
        Write-Host "Outlook profile ready with $storeCount store(s)."
        return $session
    }
    catch {
        throw "Could not open the Classic Outlook profile. Open Classic Outlook, sign in, and try again. $($_.Exception.Message)"
    }
}

function Read-OutputDirectory {
    $defaultPath = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OutlookExports'
    $answer = (Read-Host "Local output directory [Enter for $defaultPath]").Trim()
    if (-not $answer) { $answer = $defaultPath }

    $provider = $null
    $drive = $null
    $path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
        [Environment]::ExpandEnvironmentVariables($answer.Trim('"')), [ref]$provider, [ref]$drive
    )
    if ($provider.Name -ne 'FileSystem') { throw 'Choose a local filesystem directory.' }
    $root = [IO.Path]::GetPathRoot($path)
    if ($path.StartsWith('\\') -or [IO.DriveInfo]::new($root).DriveType -eq [IO.DriveType]::Network) {
        throw 'Choose a local output directory.'
    }
    return $path
}

function Add-ExportError($Errors, [string]$Source, [string]$Operation, [string]$Message) {
    $Errors.Add([pscustomobject][ordered]@{
        source = $Source
        operation = $Operation
        message = $Message
    })
    Write-Warning "[$Source] $Operation - $Message"
}

function Write-Export {
    param($Kind, $Directory, $Source, $Bounds, $Records, $Errors, [string[]]$Columns)

    $now = [DateTimeOffset]::Now
    $suffix = [Guid]::NewGuid().ToString('N').Substring(0, 8)
    $name = '{0}_{1}_{2}' -f $Kind, $now.ToString('yyyyMMdd_HHmmss_fff', [cultureinfo]::InvariantCulture), $suffix
    $final = Join-Path $Directory $name
    $temporary = Join-Path $Directory ".$name.tmp"
    $invariant = [cultureinfo]::InvariantCulture
    $payload = [ordered]@{
        schemaVersion = '1.0'
        utility = $Kind
        exportedAt = $now.UtcDateTime.ToString('o', $invariant)
        timeZone = [ordered]@{
            id = [TimeZoneInfo]::Local.Id
            offsetAtExport = $now.ToString('zzz', $invariant)
        }
        source = $Source
        dateBounds = $Bounds
        records = $Records.ToArray()
        errors = $Errors.ToArray()
    }

    Write-Host "Writing JSON and CSV files..."
    try {
        [void][IO.Directory]::CreateDirectory($temporary)
        $json = ConvertTo-Json -InputObject $payload -Depth 12
        [IO.File]::WriteAllText((Join-Path $temporary "$Kind.json"), $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))

        $csv = if ($Records.Count -eq 0) {
            $header = [ordered]@{}
            foreach ($name in $Columns) { $header[$name] = $null }
            [pscustomobject]$header | ConvertTo-Csv -NoTypeInformation | Select-Object -First 1
        }
        else {
            $Records | ForEach-Object {
                $row = [ordered]@{}
                foreach ($column in $Columns) {
                    $value = $_.$column
                    if ($value -is [array]) {
                        $value = ConvertTo-Json -InputObject $value -Depth 6 -Compress
                    }
                    # Keep spreadsheet formulas inert. JSON retains the original values.
                    if ($value -is [string] -and $value -match '(^\s*[=+@-])|(^[\t\r\n])') {
                        $value = "'" + $value
                    }
                    $row[$column] = $value
                }
                [pscustomobject]$row
            } | ConvertTo-Csv -NoTypeInformation
        }
        [IO.File]::WriteAllLines((Join-Path $temporary "$Kind.csv"), [string[]]@($csv), [Text.UTF8Encoding]::new($true))
        [IO.Directory]::Move($temporary, $final)
    }
    finally {
        if ([IO.Directory]::Exists($temporary)) {
            try { [IO.Directory]::Delete($temporary, $true) }
            catch { Write-Warning "Could not remove temporary files in $temporary." }
        }
    }

    Write-Host "Exported $($Records.Count) record(s) with $($Errors.Count) issue(s)."
    Write-Host "Output directory $final"
}

function Read-Yes([string]$Prompt) {
    while ($true) {
        $answer = (Read-Host "$Prompt [y/N]").Trim()
        if ($answer -in @('', 'n', 'no')) { return $false }
        if ($answer -in @('y', 'yes')) { return $true }
        Write-Host 'Enter Y or N.'
    }
}

function Read-Date([string]$Prompt) {
    while ($true) {
        $answer = (Read-Host "$Prompt (YYYY-MM-DD)").Trim()
        $value = [datetime]::MinValue
        if ([datetime]::TryParseExact($answer, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$value) -and $value -lt [datetime]::MaxValue.Date) {
            return $value
        }
        Write-Host 'Enter a valid date such as 2026-11-15.'
    }
}

function Read-DateRange {
    $startDate = Read-Date 'Start date'
    do {
        $endDate = Read-Date 'End date, inclusive'
        if ($endDate -lt $startDate) { Write-Host 'The end date must be on or after the start date.' }
    } while ($endDate -lt $startDate)

    return [pscustomobject]@{
        Start = $startDate
        EndExclusive = $endDate.AddDays(1)
        Metadata = [ordered]@{
            startDate = $startDate.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
            endDate = $endDate.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
            endExclusiveLocal = $endDate.AddDays(1).ToString("yyyy-MM-dd'T'HH:mm:ss", [cultureinfo]::InvariantCulture)
        }
    }
}

function Format-OutlookFilterDate([datetime]$Date) {
    # Jet compares named date properties in the Windows local time zone.
    return $Date.ToString('g', [cultureinfo]::CurrentCulture).Replace("'", "''")
}

function Format-LocalTimestamp([datetime]$Date) {
    $local = [datetime]::SpecifyKind($Date, [DateTimeKind]::Unspecified)
    $zone = [TimeZoneInfo]::Local
    if ($zone.IsAmbiguousTime($local) -or $zone.IsInvalidTime($local)) {
        return $local.ToString('o', [cultureinfo]::InvariantCulture)
    }
    return [DateTimeOffset]::new($local, $zone.GetUtcOffset($local)).ToString('o', [cultureinfo]::InvariantCulture)
}

function Format-UtcAsLocalTimestamp([datetime]$Date) {
    $utc = [DateTimeOffset]::new([datetime]::SpecifyKind($Date, [DateTimeKind]::Utc))
    return [TimeZoneInfo]::ConvertTime($utc, [TimeZoneInfo]::Local).ToString('o', [cultureinfo]::InvariantCulture)
}

function Visit-OutlookFolder {
    param($Folder, $Store, $ParentId, [string]$Context, $Errors, [scriptblock]$Visit, [ref]$FoldersVisited)

    $FoldersVisited.Value++
    if (($FoldersVisited.Value % 100) -eq 0) {
        Write-Host "Inspecting folder $($FoldersVisited.Value) in $($Store.name)..."
    }

    try { $folderId = [string]$Folder.EntryID }
    catch {
        $folderId = $null
        Add-ExportError $Errors $Context 'Read folder ID' $_.Exception.Message
    }

    & $Visit $Folder $Store $folderId $ParentId $Context

    try {
        $children = $Folder.Folders
        $count = $children.Count
    }
    catch {
        Add-ExportError $Errors $Context 'List subfolders' $_.Exception.Message
        return
    }

    for ($index = 1; $index -le $count; $index++) {
        $childContext = "$Context / child #$index"
        try {
            $child = $children.Item($index)
            try { $childContext = [string]$child.FolderPath } catch { }
        }
        catch {
            Add-ExportError $Errors $childContext 'Open subfolder' $_.Exception.Message
            continue
        }
        Visit-OutlookFolder $child $Store $folderId $childContext $Errors $Visit $FoldersVisited
    }
}

function Visit-OutlookStores {
    param($Session, $Errors, [scriptblock]$Visit)

    $stores = $Session.Stores
    $storeCount = $stores.Count
    for ($index = 1; $index -le $storeCount; $index++) {
        $context = "Store #$index"
        try {
            $outlookStore = $stores.Item($index)
            $context = [string]$outlookStore.DisplayName
            Write-Host "Scanning store $index of $storeCount - $context..."
            $store = [pscustomobject]@{ name = $context; id = [string]$outlookStore.StoreID }
            $root = $outlookStore.GetRootFolder()
        }
        catch {
            Add-ExportError $Errors $context 'Open store root' $_.Exception.Message
            continue
        }

        $foldersVisited = 0
        $rootPath = $context
        try { $rootPath = [string]$root.FolderPath } catch { }
        Visit-OutlookFolder $root $store $null $rootPath $Errors $Visit ([ref]$foldersVisited)
        Write-Host "Finished $context. Inspected $foldersVisited folder(s)."
    }
}

function Add-CalendarFolder {
    param($Folder, [string]$Context, $Catalog, $ById, $Errors, [bool]$IsDefault = $false)

    try {
        $storeId = [string]$Folder.StoreID
        $folderId = [string]$Folder.EntryID
        if (-not $storeId -or -not $folderId) { throw 'Outlook did not supply the store and folder IDs.' }
        $key = "$storeId|$folderId"
        if (-not $ById.ContainsKey($key)) {
            $calendar = [pscustomobject]@{
                name = [string]$Folder.Name
                path = [string]$Folder.FolderPath
                entryId = $folderId
                storeId = $storeId
                isDefault = $IsDefault
                colleagueAddress = $null
                recipient = $null
                folder = $Folder
            }
            $Catalog.Add($calendar)
            $ById[$key] = $calendar
        }
        return $ById[$key]
    }
    catch { Add-ExportError $Errors $Context 'Read calendar folder identity' $_.Exception.Message }
}

function Find-NavigationCalendars($Session, $Catalog, $ById, $Errors) {
    try {
        $explorer = $Session.Application.ActiveExplorer()
        if ($null -eq $explorer) { throw 'Open the main Outlook window to include calendars from its navigation pane.' }
        $modules = $explorer.NavigationPane.Modules
        $groups = $modules.GetNavigationModule(1).NavigationGroups # olModuleCalendar
        $groupCount = $groups.Count
    }
    catch {
        Add-ExportError $Errors 'Calendar navigation pane' 'List calendar groups' $_.Exception.Message
        return
    }
    for ($groupIndex = 1; $groupIndex -le $groupCount; $groupIndex++) {
        $context = "Calendar group #$groupIndex"
        try {
            $group = $groups.Item($groupIndex)
            $context = [string]$group.Name
            $folders = $group.NavigationFolders
            $folderCount = $folders.Count
        }
        catch {
            Add-ExportError $Errors $context 'List navigation folders' $_.Exception.Message
            continue
        }
        for ($index = 1; $index -le $folderCount; $index++) {
            try {
                $folder = $folders.Item($index).Folder
                if ($null -eq $folder) { throw 'Outlook did not expose a calendar folder for this navigation entry.' }
                if ($folder.DefaultItemType -eq 1) {
                    $null = Add-CalendarFolder $folder $context $Catalog $ById $Errors
                }
            }
            catch { Add-ExportError $Errors "$context / calendar #$index" 'Open navigation calendar' $_.Exception.Message }
        }
    }
}

function Add-ColleagueCalendar {
    param($Session, [string]$Address, $Catalog, $ById, $Errors)

    $calendar = [pscustomobject]@{
        name = $Address
        path = $null
        entryId = $null
        storeId = $null
        isDefault = $false
        colleagueAddress = $Address
        recipient = $null
        folder = $null
    }
    try {
        $recipient = $Session.CreateRecipient($Address)
        if (-not $recipient.Resolve()) { throw 'Outlook could not resolve this address.' }
        $calendar.recipient = $recipient
    }
    catch {
        Add-ExportError $Errors $Address 'Resolve colleague' $_.Exception.Message
        $Catalog.Add($calendar)
        return
    }

    try {
        $folder = $Session.GetSharedDefaultFolder($recipient, 9) # olFolderCalendar
        if ($null -eq $folder) { throw 'Outlook returned no shared calendar folder.' }
        $shared = Add-CalendarFolder $folder $Address $Catalog $ById $Errors
        if ($null -ne $shared) {
            $shared.recipient = $recipient
            $shared.colleagueAddress = $Address
            return
        }
    }
    catch { Add-ExportError $Errors $Address 'Open shared calendar' $_.Exception.Message }
    $Catalog.Add($calendar)
}

function Read-CalendarSelection($Catalog) {
    if ($Catalog.Count -eq 0) {
        Write-Host 'Outlook returned no selectable calendars.'
        return
    }
    Write-Host 'Calendars'
    for ($index = 0; $index -lt $Catalog.Count; $index++) {
        $calendar = $Catalog[$index]
        $label = $calendar.path
        if (-not $label) {
            $label = "$($calendar.name) (free/busy lookup)"
            if ($null -eq $calendar.recipient) { $label = "$($calendar.name) (unavailable)" }
        }
        elseif ($calendar.isDefault) { $label += ' (default)' }
        if ($calendar.path -and $calendar.colleagueAddress) { $label += " ($($calendar.colleagueAddress))" }
        Write-Host ("  {0}. {1}" -f ($index + 1), $label)
    }

    while ($true) {
        $answer = (Read-Host 'Calendar numbers, comma-separated [Enter for 1]').Trim()
        if (-not $answer) { $answer = '1' }
        $selection = [Collections.Generic.List[int]]::new()
        $valid = $true
        foreach ($part in ($answer -split ',')) {
            $number = 0
            if (-not [int]::TryParse($part.Trim(), [ref]$number) -or $number -lt 1 -or $number -gt $Catalog.Count) {
                $valid = $false
                break
            }
            if (-not $selection.Contains($number)) { $selection.Add($number) }
        }
        if ($valid) {
            foreach ($number in $selection) { $Catalog[$number - 1] }
            return
        }
        Write-Host 'Enter one or more valid calendar numbers separated by commas.'
    }
}

function Add-CalendarRecord {
    param($Records, $Calendar, [string]$Mode, [string]$Start, [string]$End, $AllDay, [string]$Status,
        [bool]$IncludeDetails, $Subject, $Location)

    $record = [ordered]@{
        calendarName = $Calendar.name
        calendarPath = $Calendar.path
        calendarEntryId = $Calendar.entryId
        storeId = $Calendar.storeId
        colleagueAddress = $Calendar.colleagueAddress
        sourceType = $Mode
        start = $Start
        end = $End
        allDay = $AllDay
        busyStatus = $Status
    }
    if ($IncludeDetails) {
        $record.subject = $Subject
        $record.location = $Location
    }
    $Records.Add([pscustomobject]$record)
}

function Read-AppointmentRecords {
    param($Calendar, $Range, [bool]$IncludeDetails, $Records, $Errors)

    $items = $Calendar.folder.Items
    $items.Sort('[Start]', $false)
    $items.IncludeRecurrences = $true # This affects only this in-memory Items collection.
    $start = Format-OutlookFilterDate $Range.Start
    $end = Format-OutlookFilterDate $Range.EndExclusive
    $matches = $items.Restrict("[Start] < '$end' AND [End] >= '$start'")
    $checked = 0
    $initialCount = $Records.Count
    # A series can repeat forever. Use the date restriction and the sorted start bound, never Count.
    for ($item = $matches.GetFirst(); $null -ne $item; $item = $matches.GetNext()) {
        $checked++
        if (($checked % 250) -eq 0) {
            Write-Host "Checking matching event $checked in $($Calendar.path). Collected $($Records.Count - $initialCount) occurrence(s) so far."
        }
        $context = "$($Calendar.path) / occurrence #$checked"
        try {
            if ($item.Class -ne 26) { continue } # olAppointment
            $itemStart = [datetime]$item.Start
            if ($itemStart -ge $Range.EndExclusive) { break }
            $itemEnd = [datetime]$item.End
            if ($itemEnd -lt $Range.Start -or ($itemEnd -eq $Range.Start -and $itemStart -lt $Range.Start)) { continue }
            $allDay = $item.AllDayEvent
        }
        catch {
            Add-ExportError $Errors $context 'Read occurrence times' $_.Exception.Message
            continue
        }

        $startAt = Format-LocalTimestamp $itemStart
        $endAt = Format-LocalTimestamp $itemEnd
        try {
            $startUtc = $item.StartUTC
            if ($startUtc -is [datetime]) { $startAt = Format-UtcAsLocalTimestamp $startUtc }
            $endUtc = $item.EndUTC
            if ($endUtc -is [datetime]) { $endAt = Format-UtcAsLocalTimestamp $endUtc }
        }
        catch { Add-ExportError $Errors $context 'Read UTC occurrence times' $_.Exception.Message }

        $status = 'Unknown'
        try {
            $value = [string]$item.BusyStatus
            if ($busyNames.ContainsKey($value)) { $status = $busyNames[$value] }
            else { Add-ExportError $Errors $context 'Read busy status' 'Outlook returned no recognized status.' }
        }
        catch { Add-ExportError $Errors $context 'Read busy status' $_.Exception.Message }

        $subject = $null
        $location = $null
        if ($IncludeDetails) {
            try { $subject = $item.Subject }
            catch { Add-ExportError $Errors $context 'Read subject' $_.Exception.Message }
            try { $location = $item.Location }
            catch { Add-ExportError $Errors $context 'Read location' $_.Exception.Message }
        }
        Add-CalendarRecord $Records $Calendar 'Appointments' $startAt $endAt $allDay $status $IncludeDetails $subject $location
    }
}

function Test-RegularLocalDay([datetime]$Day) {
    $zone = [TimeZoneInfo]::Local
    $next = $Day.AddDays(1)
    return -not ($zone.IsInvalidTime($Day) -or $zone.IsInvalidTime($next) -or
        $zone.IsAmbiguousTime($Day) -or $zone.IsAmbiguousTime($next) -or
        $zone.GetUtcOffset($Day) -ne $zone.GetUtcOffset($next))
}

function Read-FreeBusyRecords {
    param($Calendar, $Range, [bool]$IncludeDetails, $Records, $Errors)

    $known = $false
    $start = $Range.Start
    while ($start -lt $Range.EndExclusive) {
        if (-not (Test-RegularLocalDay $start)) {
            $next = $start.AddDays(1)
            Add-ExportError $Errors $Calendar.colleagueAddress 'Align free/busy slots' "Local clock change on $($start.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture))."
            Add-CalendarRecord $Records $Calendar 'FreeBusy' (Format-LocalTimestamp $start) (Format-LocalTimestamp $next) $null 'Unknown' $IncludeDetails $null $null
            $start = $next
            continue
        }

        # Outlook returns up to one month. Request at most 28 days per response and stop at a clock change.
        $end = $start.AddDays(1)
        while ($end -lt $Range.EndExclusive -and ($end - $start).Days -lt 28 -and (Test-RegularLocalDay $end)) {
            $end = $end.AddDays(1)
        }

        $date = $start.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
        $lastDay = $end.AddDays(-1).ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
        Write-Host "Requesting free/busy for $date through $lastDay..."
        $response = ''
        $lookupFailed = $false
        try { $response = [string]$Calendar.recipient.FreeBusy($start, 30, $true) }
        catch {
            $lookupFailed = $true
            Add-ExportError $Errors $Calendar.colleagueAddress 'Retrieve free/busy' $_.Exception.Message
        }
        $unknown = $false
        $slotCount = [int](($end - $start).TotalMinutes / 30)
        $previous = $null
        $runStart = $start
        for ($index = 0; $index -le $slotCount; $index++) {
            $status = $null
            if ($index -lt $slotCount) {
                $status = 'Unknown'
                if ($index -lt $response.Length) {
                    $code = [string]$response[$index]
                    if ($busyNames.ContainsKey($code)) { $status = $busyNames[$code] }
                }
                if ($status -eq 'Unknown') { $unknown = $true }
                else { $known = $true }
            }
            if ($status -eq $previous) { continue }

            $boundary = $start.AddMinutes(30 * $index)
            if ($null -ne $previous) {
                Add-CalendarRecord $Records $Calendar 'FreeBusy' (Format-LocalTimestamp $runStart) (Format-LocalTimestamp $boundary) $null $previous $IncludeDetails $null $null
            }
            $runStart = $boundary
            $previous = $status
        }
        if ($unknown -and -not $lookupFailed) {
            Add-ExportError $Errors $Calendar.colleagueAddress 'Decode free/busy' "Missing or unrecognized slots in the response starting $date."
        }
        $start = $end
    }
    return $known
}

$session = Get-OutlookSession
$errors = [Collections.Generic.List[object]]::new()
$records = [Collections.Generic.List[object]]::new()
$catalog = [Collections.Generic.List[object]]::new()
$calendarById = @{}
$busyNames = @{ '0' = 'Free'; '1' = 'Tentative'; '2' = 'Busy'; '3' = 'OutOfOffice'; '4' = 'WorkingElsewhere' }

Write-Host 'Looking for calendars in the signed-in Outlook profile...'
try {
    $primary = $session.DefaultStore.GetDefaultFolder(9)
    if ($null -eq $primary) { throw 'The default store has no accessible calendar.' }
    $null = Add-CalendarFolder $primary 'Default calendar' $catalog $calendarById $errors $true
}
catch { Add-ExportError $errors 'Default calendar' 'Open calendar folder' $_.Exception.Message }

Visit-OutlookStores $session $errors {
    param($Folder, $Store, $FolderId, $ParentId, $Context)
    try {
        if ($Folder.DefaultItemType -eq 1) {
            $null = Add-CalendarFolder $Folder $Context $catalog $calendarById $errors
        }
    }
    catch { Add-ExportError $errors $Context 'Identify calendar folder' $_.Exception.Message }
}
Write-Host 'Checking the Outlook calendar navigation pane...'
Find-NavigationCalendars $session $catalog $calendarById $errors

$address = (Read-Host 'Colleague email address for shared calendar or free/busy [Enter to skip]').Trim()
if ($address) {
    Write-Host "Looking up $address in Outlook..."
    Add-ColleagueCalendar $session $address $catalog $calendarById $errors
}
$selected = @(Read-CalendarSelection $catalog)
$range = Read-DateRange
$directory = Read-OutputDirectory
$includeDetails = Read-Yes 'Include subject and location when Outlook provides them'

Write-Host "Exporting $($selected.Count) selected calendar(s) for $($range.Metadata.startDate) through $($range.Metadata.endDate), inclusive."
$sources = [Collections.Generic.List[object]]::new()
foreach ($calendar in $selected) {
    $source = [pscustomobject][ordered]@{
        name = $calendar.name
        path = $calendar.path
        entryId = $calendar.entryId
        storeId = $calendar.storeId
        isDefault = $calendar.isDefault
        colleagueAddress = $calendar.colleagueAddress
        readMode = $null
        status = 'Unavailable'
        recordCount = 0
    }
    $sources.Add($source)
    $firstRecord = $records.Count
    $firstError = $errors.Count
    if ($null -ne $calendar.folder) {
        $label = $calendar.path
        if (-not $label) { $label = $calendar.name }
        Write-Host "Reading calendar $label"
        $source.readMode = 'Appointments'
        try {
            Read-AppointmentRecords $calendar $range $includeDetails $records $errors
            $source.status = 'Complete'
            if ($errors.Count -gt $firstError) { $source.status = 'Partial' }
        }
        catch {
            Add-ExportError $errors $label 'Retrieve appointments' $_.Exception.Message
            if ($records.Count -gt $firstRecord) { $source.status = 'Partial' }
        }
    }

    if ($source.status -eq 'Unavailable' -and $null -ne $calendar.recipient) {
        Write-Host "Reading free/busy for $($calendar.colleagueAddress)"
        $source.readMode = 'FreeBusy'
        $beforeFreeBusy = $errors.Count
        if (Read-FreeBusyRecords $calendar $range $includeDetails $records $errors) {
            $source.status = 'Complete'
            if ($errors.Count -gt $beforeFreeBusy) { $source.status = 'Partial' }
        }
    }
    $source.recordCount = $records.Count - $firstRecord
    Write-Host "$($calendar.name) - $($source.recordCount) record(s), $($source.status)"
}

$sourceSummary = [ordered]@{
    type = 'Calendars'
    subjectAndLocationIncluded = $includeDetails
    freeBusySlotMinutes = 30
    calendars = $sources.ToArray()
}
$columns = @('calendarName', 'calendarPath', 'calendarEntryId', 'storeId', 'colleagueAddress', 'sourceType',
    'start', 'end', 'allDay', 'busyStatus')
if ($includeDetails) { $columns += @('subject', 'location') }
Write-Export -Kind 'calendars' -Directory $directory -Source $sourceSummary -Bounds $range.Metadata -Records $records -Errors $errors -Columns $columns

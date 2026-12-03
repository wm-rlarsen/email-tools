# Export calendars from the signed-in Classic Outlook profile.
#requires -Version 5.1
$ErrorActionPreference = 'Stop'

function Get-DefaultOutlookStore {
    if ($env:OS -ne 'Windows_NT') {
        throw 'Run this script in Windows PowerShell with Classic Outlook installed.'
    }

    Write-Host 'Connecting to the signed-in Classic Outlook profile...'
    try {
        $application = New-Object -ComObject Outlook.Application
        $session = $application.GetNamespace('MAPI')
        $store = $session.DefaultStore
        if ($null -eq $store) { throw 'The Outlook profile has no default store.' }
        # Only a primary Exchange mailbox or a non-Exchange default store is eligible.
        if ($store.ExchangeStoreType -notin @(0, 3)) {
            throw 'The default store is not a personal mailbox store.'
        }
        Write-Host "Using default Outlook store $($store.DisplayName)."
        return $store
    }
    catch {
        throw "Could not open the default Classic Outlook mailbox store. Check the active Outlook profile. $($_.Exception.Message)"
    }
}

function Test-OutlookFolderVisible($Folder) {
    try {
        $hidden = $Folder.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x10F4000B')
    }
    catch {
        # Some providers omit PR_ATTR_HIDDEN for visible folders.
        for ($cause = $_.Exception; $null -ne $cause; $cause = $cause.InnerException) {
            if ($cause.HResult -eq -2147221233) { return $true } # MAPI_E_NOT_FOUND
        }
        throw
    }

    if ($hidden -isnot [bool]) { throw 'Outlook did not return a folder visibility flag.' }
    return -not $hidden
}

function Read-OutputDirectory([string]$Kind) {
    $defaultPath = Join-Path '.' $Kind
    $answer = (Read-Host "Local output base directory [Enter for .\$Kind]").Trim()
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

function Write-ExportCsv([string]$Path, $Records, [string[]]$Columns) {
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
    [IO.File]::WriteAllLines($Path, [string[]]@($csv), [Text.UTF8Encoding]::new($true))
}

function Write-Export {
    param($Kind, $Directory, $Source, $Bounds, $Records, $Errors, [string[]]$Columns, $CalendarCsvs)

    $now = [DateTimeOffset]::Now
    $invariant = [cultureinfo]::InvariantCulture
    $temporary = Join-Path $Directory ('.export_{0}.tmp' -f [Guid]::NewGuid().ToString('N'))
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

        Write-ExportCsv (Join-Path $temporary "$Kind.csv") $Records $Columns
        foreach ($entry in $CalendarCsvs.GetEnumerator()) {
            Write-ExportCsv (Join-Path $temporary $entry.Key) $entry.Value $Columns
        }
        $stamp = $now
        while ($true) {
            $final = Join-Path $Directory $stamp.ToString('yyyyMMdd_HHmmss_fff', $invariant)
            try {
                [IO.Directory]::Move($temporary, $final)
                break
            }
            catch [IO.IOException] {
                if (-not ([IO.Directory]::Exists($final) -or [IO.File]::Exists($final))) { throw }
                # Keep both exports if another run claimed the same timestamp.
                $stamp = $stamp.AddMilliseconds(1)
            }
        }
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

    try {
        if ($Folder.StoreID -ne $Store.id -or -not (Test-OutlookFolderVisible $Folder)) { return }
    }
    catch {
        Add-ExportError $Errors $Context 'Check folder scope and visibility' $_.Exception.Message
        return
    }

    try { $Context = [string]$Folder.FolderPath } catch { }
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
        }
        catch {
            Add-ExportError $Errors $childContext 'Open subfolder' $_.Exception.Message
            continue
        }
        Visit-OutlookFolder $child $Store $folderId $childContext $Errors $Visit $FoldersVisited
    }
}

function Visit-DefaultOutlookStore {
    param($OutlookStore, $Errors, [scriptblock]$Visit)

    $context = 'Default Outlook store'
    try {
        $context = [string]$OutlookStore.DisplayName
        $store = [pscustomobject]@{ name = $context; id = [string]$OutlookStore.StoreID }
        Write-Host "Scanning visible folders in $context..."
        $root = $OutlookStore.GetRootFolder()
    }
    catch {
        Add-ExportError $Errors $context 'Open store root' $_.Exception.Message
        return
    }

    $foldersVisited = 0
    Visit-OutlookFolder $root $store $null $context $Errors $Visit ([ref]$foldersVisited)
    Write-Host "Finished $context. Inspected $foldersVisited visible folder(s)."
}

function Get-MyCalendarGroups($Store, $Errors) {
    try {
        $explorer = $Store.Application.ActiveExplorer()
        if ($null -eq $explorer) { throw 'Open the main Outlook window to use calendar groups.' }
        $module = $explorer.NavigationPane.Modules.GetNavigationModule(1) # olModuleCalendar
        $groups = $module.NavigationGroups
        $count = $groups.Count
    }
    catch {
        Add-ExportError $Errors 'Outlook calendar groups' 'Open calendar navigation pane' $_.Exception.Message
        return
    }

    for ($index = 1; $index -le $count; $index++) {
        try {
            $group = $groups.Item($index)
            # Outlook's My Calendars group and user-defined groups.
            if ($group.GroupType -in @(0, 1)) {
                [pscustomobject]@{ name = [string]$group.Name; navigationGroup = $group }
            }
        }
        catch { Add-ExportError $Errors "Calendar group #$index" 'Read calendar group' $_.Exception.Message }
    }
}

function Test-GroupCalendarVisible($Folder) {
    $folderStore = $Folder.Store
    if ($null -ne $folderStore -and $folderStore.ExchangeStoreType -eq 2) { return $false } # Public Folders
    if (-not (Test-OutlookFolderVisible $Folder)) { return $false }

    # Outlook can expose an unmounted delegated default folder without a Store or accessible parents.
    if ($null -ne $folderStore) {
        for ($parent = $Folder.Parent; $null -ne $parent -and $parent.Class -eq 2; $parent = $parent.Parent) {
            if (-not (Test-OutlookFolderVisible $parent)) { return $false }
        }
    }
    return $true
}

function Get-GroupCalendars($Group, [string]$DefaultStoreId, [string]$DefaultCalendarId, $Errors) {
    Write-Host "Reading calendar group $($Group.name)..."
    try {
        $links = $Group.navigationGroup.NavigationFolders
        $count = $links.Count
    }
    catch {
        Add-ExportError $Errors $Group.name 'List calendars in group' $_.Exception.Message
        return
    }

    for ($index = 1; $index -le $count; $index++) {
        $context = "$($Group.name) / calendar #$index"
        try {
            $link = $links.Item($index)
            $name = [string]$link.DisplayName
            if ($name) { $context = "$($Group.name) / $name" }
            $folder = $link.Folder
            if ($null -eq $folder) { throw 'Outlook did not expose a calendar folder for this group entry.' }
            if (-not (Test-GroupCalendarVisible $folder) -or $folder.DefaultItemType -ne 1) { continue }

            $storeId = [string]$folder.StoreID
            $entryId = [string]$folder.EntryID
            if (-not $storeId -or -not $entryId) { throw 'Outlook did not supply both calendar IDs.' }
            if (-not $name) { $name = [string]$folder.Name }
            [pscustomobject]@{
                name = $name
                path = [string]$folder.FolderPath
                entryId = $entryId
                storeId = $storeId
                isDefault = ($storeId -eq $DefaultStoreId -and $entryId -eq $DefaultCalendarId)
                folder = $folder
            }
        }
        catch { Add-ExportError $Errors $context 'Open calendar from group' $_.Exception.Message }
    }
}

function Read-CalendarSelection($Calendars, $Groups) {
    $options = @(
        foreach ($calendar in $Calendars) {
            $label = $calendar.path
            if ($calendar.isDefault) { $label += ' (default)' }
            [pscustomobject]@{ label = $label; calendar = $calendar; group = $null }
        }
        foreach ($group in $Groups) {
            [pscustomobject]@{ label = "$($group.name) (group)"; calendar = $null; group = $group }
        }
    )
    if ($options.Count -eq 0) {
        Write-Host 'Outlook returned no selectable calendars or groups.'
        return
    }
    Write-Host 'Calendars and my calendar groups'
    for ($index = 0; $index -lt $options.Count; $index++) {
        Write-Host ("  {0}. {1}" -f ($index + 1), $options[$index].label)
    }

    $prompt = 'Calendar and group numbers, comma-separated'
    if ($Calendars.Count -gt 0) { $prompt += ' [Enter for 1]' }
    while ($true) {
        $answer = (Read-Host $prompt).Trim()
        if (-not $answer -and $Calendars.Count -gt 0) { $answer = '1' }
        $selection = [Collections.Generic.List[int]]::new()
        $valid = $true
        foreach ($part in ($answer -split ',')) {
            $number = 0
            if (-not [int]::TryParse($part.Trim(), [ref]$number) -or $number -lt 1 -or $number -gt $options.Count) {
                $valid = $false
                break
            }
            if (-not $selection.Contains($number)) { $selection.Add($number) }
        }
        if ($valid) {
            foreach ($number in $selection) { $options[$number - 1] }
            return
        }
        Write-Host 'Enter one or more valid calendar or group numbers separated by commas.'
    }
}

function Get-CalendarCsvName([int]$Number, [string]$Name) {
    $safeName = ($Name -replace '[<>:"/\\|?*\x00-\x1F]+', '-').Trim([char[]]' .')
    if ($safeName.Length -gt 80) {
        $length = 80
        if ([char]::IsHighSurrogate($safeName[$length - 1])) { $length-- }
        $safeName = $safeName.Substring(0, $length).TrimEnd([char[]]' .')
    }
    if (-not $safeName) { $safeName = 'Calendar' }
    return ('calendar_{0:D2}_{1}.csv' -f $Number, $safeName)
}

function Add-CalendarRecord {
    param($Records, $Calendar, [string]$Start, [string]$End, $AllDay, [string]$Status,
        [bool]$IncludeDetails, $Subject, $Location)

    $record = [ordered]@{
        calendarName = $Calendar.name
        calendarPath = $Calendar.path
        calendarEntryId = $Calendar.entryId
        storeId = $Calendar.storeId
        colleagueAddress = $null
        sourceType = 'Appointments'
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
    # A series can repeat forever. Use the date restriction and the sorted start bound, never Count.
    for ($item = $matches.GetFirst(); $null -ne $item; $item = $matches.GetNext()) {
        $checked++
        if (($checked % 250) -eq 0) {
            Write-Host "Checking matching event $checked in $($Calendar.path). Collected $($Records.Count) occurrence(s) so far."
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
        Add-CalendarRecord $Records $Calendar $startAt $endAt $allDay $status $IncludeDetails $subject $location
    }
}

$store = Get-DefaultOutlookStore
$errors = [Collections.Generic.List[object]]::new()
$records = [Collections.Generic.List[object]]::new()
$catalog = [Collections.Generic.List[object]]::new()
$busyNames = @{ '0' = 'Free'; '1' = 'Tentative'; '2' = 'Busy'; '3' = 'OutOfOffice'; '4' = 'WorkingElsewhere' }

$defaultCalendarId = $null
try {
    $primary = $store.GetDefaultFolder(9) # olFolderCalendar
    if ($null -ne $primary) { $defaultCalendarId = [string]$primary.EntryID }
}
catch { Add-ExportError $errors 'Default calendar' 'Identify default calendar' $_.Exception.Message }

Write-Host 'Looking for visible calendars in the default Outlook store...'
Visit-DefaultOutlookStore $store $errors {
    param($Folder, $Store, $FolderId, $ParentId, $Context)
    try {
        if ($Folder.DefaultItemType -ne 1) { return } # olAppointmentItem
        if (-not $FolderId) { return }
        $calendar = [pscustomobject]@{
            name = [string]$Folder.Name
            path = [string]$Folder.FolderPath
            entryId = $FolderId
            storeId = $Store.id
            isDefault = ($FolderId -eq $defaultCalendarId)
            folder = $Folder
        }
        if ($calendar.isDefault) { $catalog.Insert(0, $calendar) }
        else { $catalog.Add($calendar) }
    }
    catch { Add-ExportError $errors $Context 'Read calendar metadata' $_.Exception.Message }
}

Write-Host 'Looking for your calendar groups in the Outlook navigation pane...'
$groups = @(Get-MyCalendarGroups $store $errors)
$choices = @(Read-CalendarSelection $catalog $groups)
$selectedGroups = [Collections.Generic.List[string]]::new()
$selected = [Collections.Generic.List[object]]::new()
$seen = @{}
$defaultStoreId = [string]$store.StoreID
foreach ($choice in $choices) {
    $candidates = @($choice.calendar)
    if ($null -ne $choice.group) {
        $selectedGroups.Add($choice.group.name)
        $candidates = @(Get-GroupCalendars $choice.group $defaultStoreId $defaultCalendarId $errors)
    }
    foreach ($calendar in $candidates) {
        $key = "$($calendar.storeId)|$($calendar.entryId)"
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $selected.Add($calendar)
    }
}
$range = Read-DateRange
$directory = Read-OutputDirectory 'calendars'
$includeDetails = Read-Yes 'Include subject and location when Outlook provides them'

Write-Host "Exporting $($selected.Count) selected calendar(s) for $($range.Metadata.startDate) through $($range.Metadata.endDate), inclusive."
$sources = [Collections.Generic.List[object]]::new()
$calendarCsvs = [ordered]@{}
foreach ($calendar in $selected) {
    $source = [pscustomobject][ordered]@{
        name = $calendar.name
        path = $calendar.path
        entryId = $calendar.entryId
        storeId = $calendar.storeId
        isDefault = $calendar.isDefault
        colleagueAddress = $null
        readMode = 'Appointments'
        status = 'Unavailable'
        recordCount = 0
        csvFile = Get-CalendarCsvName ($sources.Count + 1) $calendar.name
    }
    $sources.Add($source)
    $calendarRecords = [Collections.Generic.List[object]]::new()
    $firstError = $errors.Count
    Write-Host "Reading calendar $($calendar.path)"
    try {
        Read-AppointmentRecords $calendar $range $includeDetails $calendarRecords $errors
        $source.status = 'Complete'
        if ($errors.Count -gt $firstError) { $source.status = 'Partial' }
    }
    catch {
        Add-ExportError $errors $calendar.path 'Retrieve appointments' $_.Exception.Message
        if ($calendarRecords.Count -gt 0) { $source.status = 'Partial' }
    }
    $source.recordCount = $calendarRecords.Count
    $records.AddRange($calendarRecords)
    $calendarCsvs[$source.csvFile] = $calendarRecords
    Write-Host "$($calendar.name) - $($source.recordCount) record(s), $($source.status)"
}

$sourceSummary = [ordered]@{
    type = 'Calendars'
    subjectAndLocationIncluded = $includeDetails
    freeBusySlotMinutes = $null
    selectedGroups = $selectedGroups.ToArray()
    calendars = $sources.ToArray()
}
$columns = @('calendarName', 'calendarPath', 'calendarEntryId', 'storeId', 'colleagueAddress', 'sourceType',
    'start', 'end', 'allDay', 'busyStatus')
if ($includeDetails) { $columns += @('subject', 'location') }
Write-Export -Kind 'calendars' -Directory $directory -Source $sourceSummary -Bounds $range.Metadata -Records $records -Errors $errors -Columns $columns -CalendarCsvs $calendarCsvs

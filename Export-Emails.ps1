# Export emails from the signed-in Classic Outlook profile.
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
    param($Kind, $Directory, $Source, $Bounds, $Records, $Errors, [string[]]$Columns)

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

function Get-MailFolder($Store, [string]$Path) {
    if ($Path -eq 'Inbox') {
        $inbox = $Store.GetDefaultFolder(6) # olFolderInbox
        if ($null -eq $inbox) { throw 'The default store has no accessible Inbox.' }
        $Path = [string]$inbox.FolderPath
    }
    if (-not $Path.StartsWith('\\')) {
        throw 'Enter Inbox or a full Outlook folder path beginning with two backslashes.'
    }

    $parts = $Path.Trim('\') -split '\\'
    $folder = $Store.GetRootFolder()
    if ($parts[0] -ne ([string]$folder.FolderPath).Trim('\')) { throw 'Enter a folder path in your default Outlook store.' }

    for ($index = 0; $index -lt $parts.Length; $index++) {
        if ($index -gt 0) { $folder = $folder.Folders.Item($parts[$index]) }
        if ($folder.StoreID -ne $Store.StoreID) { throw 'The requested folder is outside your default Outlook store.' }
        if (-not (Test-OutlookFolderVisible $folder)) { throw 'The requested path enters a hidden folder.' }
    }
    if ($folder.DefaultItemType -ne 0) { throw 'The specified path does not resolve to a mail folder.' }
    return $folder
}

function Get-ExchangeSmtpAddress($AddressEntry) {
    if ($null -eq $AddressEntry) { return }
    try {
        $address = [string]$AddressEntry.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001E')
        if ($address) { return $address }
    }
    catch { }
    try {
        $user = $AddressEntry.GetExchangeUser()
        if ($null -ne $user -and $user.PrimarySmtpAddress) { return [string]$user.PrimarySmtpAddress }
    }
    catch { }
}

function Get-MailRecipients($Item, $Errors, [string]$Context) {
    try {
        $recipients = $Item.Recipients
        $count = $recipients.Count
    }
    catch {
        Add-ExportError $Errors $Context 'Read recipients' $_.Exception.Message
        return
    }
    $types = @{ 0 = 'Originator'; 1 = 'To'; 2 = 'Cc'; 3 = 'Bcc' }
    for ($index = 1; $index -le $count; $index++) {
        try {
            $recipient = $recipients.Item($index)
            $name = [string]$recipient.Name
            $type = $types[[int]$recipient.Type]
            if (-not $type) { $type = 'Unknown' }
        }
        catch {
            Add-ExportError $Errors $Context "Read recipient #$index" $_.Exception.Message
            continue
        }

        $address = $null
        try {
            $address = [string]$recipient.Address
            if (-not $address -or $address.StartsWith('/')) {
                $smtp = Get-ExchangeSmtpAddress $recipient.AddressEntry
                if ($smtp) { $address = $smtp }
            }
        }
        catch { Add-ExportError $Errors $Context "Read address for recipient #$index" $_.Exception.Message }

        [pscustomobject][ordered]@{ type = $type; name = $name; address = $address }
    }
}

function Get-ReceivedTimestamp($Item, [datetime]$Received) {
    if ([TimeZoneInfo]::Local.IsAmbiguousTime($Received)) {
        try {
            $utc = $Item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x0E060040')
            if ($utc -is [datetime]) { return Format-UtcAsLocalTimestamp $utc }
        }
        catch { }
    }
    return Format-LocalTimestamp $Received
}

function Get-MailFlagStatus($Item, $Errors, [string]$Context) {
    # PR_FLAG_STATUS is missing on unflagged items in many stores.
    try {
        $status = $Item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x10900003')
        switch ($status) {
            0 { return 'None' }
            1 { return 'Complete' }
            2 { return 'Marked' }
        }
    }
    catch { }
    try {
        if ($Item.IsMarkedAsTask -eq $false) { return 'None' }
    }
    catch { }
    Add-ExportError $Errors $Context 'Read flag status' 'Outlook did not supply a recognized follow-up flag status.'
    return 'Unknown'
}

function Read-MailRecords {
    param($Folder, $Range, [bool]$IncludeExcerpt, $Source, $Records, $Errors)

    $start = Format-OutlookFilterDate $Range.Start
    $end = Format-OutlookFilterDate $Range.EndExclusive
    $items = $Folder.Items.Restrict("[ReceivedTime] >= '$start' AND [ReceivedTime] < '$end'")
    $inspected = 0
    for ($item = $items.GetFirst(); $null -ne $item; $item = $items.GetNext()) {
        $inspected++
        if (($inspected % 250) -eq 0) {
            Write-Host "Checking matching folder item $inspected. Collected $($Records.Count) email(s) so far."
        }
        $context = "$($Source.folderPath) / item #$inspected"

        try {
            if ($item.Class -ne 43) { continue } # olMail
            $received = [datetime]$item.ReceivedTime
            if ($received -lt $Range.Start -or $received -ge $Range.EndExclusive) { continue }

            $entryId = [string]$item.EntryID
            if ($entryId) { $context = "$($Source.folderPath) / $entryId" }

            $record = [ordered]@{
                entryId = $entryId
                storeId = $Source.storeId
                folderPath = $Source.folderPath
                subject = [string]$item.Subject
                senderName = $null
                senderAddress = $null
                recipients = @()
                receivedAt = Get-ReceivedTimestamp $item $received
                conversationId = [string]$item.ConversationID
                unread = [bool]$item.UnRead
                flagStatus = Get-MailFlagStatus $item $Errors $context
                categories = [string]$item.Categories
                attachmentCount = [int]$item.Attachments.Count
            }
        }
        catch {
            Add-ExportError $Errors $context 'Read message metadata' $_.Exception.Message
            continue
        }

        try { $record.senderName = [string]$item.SenderName }
        catch { Add-ExportError $Errors $context 'Read sender name' $_.Exception.Message }
        try {
            $record.senderAddress = [string]$item.SenderEmailAddress
            if ($item.SenderEmailType -eq 'EX') {
                $smtp = Get-ExchangeSmtpAddress $item.Sender
                if ($smtp) { $record.senderAddress = $smtp }
            }
        }
        catch { Add-ExportError $Errors $context 'Read sender address' $_.Exception.Message }
        $record.recipients = @(Get-MailRecipients $item $Errors $context)

        if ($IncludeExcerpt) {
            $record.bodyExcerpt = $null
            try {
                $body = [string]$item.Body
                # A short message is still a partial excerpt.
                $length = [Math]::Min([Math]::Max(0, $body.Length - 1), 500)
                if ($length -gt 0 -and [char]::IsHighSurrogate($body[$length - 1])) { $length-- }
                $record.bodyExcerpt = $body.Substring(0, $length)
            }
            catch { Add-ExportError $Errors $context 'Read body excerpt' $_.Exception.Message }
        }
        $Records.Add([pscustomobject]$record)
    }
    Write-Host "Mail scan finished. Checked $inspected matching folder item(s)."
}

$store = Get-DefaultOutlookStore
$range = Read-DateRange
$path = (Read-Host 'Source folder [Enter for Inbox, or use \\Store\Folder]').Trim()
if (-not $path) { $path = 'Inbox' }
$directory = Read-OutputDirectory 'emails'
$includeExcerpt = Read-Yes 'Include a plain-text body excerpt up to 500 UTF-16 code units'

$errors = [Collections.Generic.List[object]]::new()
$records = [Collections.Generic.List[object]]::new()
$source = [ordered]@{
    type = 'MailFolder'
    requestedPath = $path
    folderPath = $null
    folderEntryId = $null
    storeId = $null
    bodyExcerptIncluded = $includeExcerpt
}
Write-Host "Opening mail folder $path..."
try {
    $folder = Get-MailFolder $store $path
    $source.folderPath = [string]$folder.FolderPath
    $source.folderEntryId = [string]$folder.EntryID
    $source.storeId = [string]$folder.StoreID
    Write-Host "Searching $($source.folderPath) for mail received $($range.Metadata.startDate) through $($range.Metadata.endDate), inclusive..."
    Read-MailRecords $folder $range $includeExcerpt $source $records $errors
}
catch { Add-ExportError $errors $path 'Retrieve mail' $_.Exception.Message }

$columns = @('entryId', 'storeId', 'folderPath', 'subject', 'senderName', 'senderAddress', 'recipients',
    'receivedAt', 'conversationId', 'unread', 'flagStatus', 'categories', 'attachmentCount')
if ($includeExcerpt) { $columns += 'bodyExcerpt' }
Write-Export -Kind 'emails' -Directory $directory -Source $source -Bounds $range.Metadata -Records $records -Errors $errors -Columns $columns

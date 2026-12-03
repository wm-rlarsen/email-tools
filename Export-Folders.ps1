# Export folders from the signed-in Classic Outlook profile.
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

$store = Get-DefaultOutlookStore
$directory = Read-OutputDirectory 'folders'
$errors = [Collections.Generic.List[object]]::new()
$records = [Collections.Generic.List[object]]::new()

Write-Host 'Looking for mail folders and their item counts...'
Visit-DefaultOutlookStore $store $errors {
    param($Folder, $Store, $FolderId, $ParentId, $Context)

    try {
        if ($Folder.DefaultItemType -ne 0) { return } # olMailItem
        $folderName = [string]$Folder.Name
        $folderPath = [string]$Folder.FolderPath
    }
    catch {
        Add-ExportError $errors $Context 'Read folder metadata' $_.Exception.Message
        return
    }

    $count = $null
    try { $count = [int]$Folder.Items.Count }
    catch { Add-ExportError $errors $Context 'Read item count' $_.Exception.Message }

    $records.Add([pscustomobject][ordered]@{
        storeName = $Store.name
        storeId = $Store.id
        folderName = $folderName
        folderPath = $folderPath
        entryId = $FolderId
        parentId = $ParentId
        itemCount = $count
    })
}

$source = [ordered]@{ type = 'ProfileStores'; folderType = 'Mail'; storeCount = 1 }
$columns = @('storeName', 'storeId', 'folderName', 'folderPath', 'entryId', 'parentId', 'itemCount')
Write-Export -Kind 'folders' -Directory $directory -Source $source -Bounds $null -Records $records -Errors $errors -Columns $columns

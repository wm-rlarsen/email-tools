# Export folders from the signed-in Classic Outlook profile.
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

$session = Get-OutlookSession
$directory = Read-OutputDirectory
$errors = [Collections.Generic.List[object]]::new()
$records = [Collections.Generic.List[object]]::new()

Write-Host 'Looking for mail folders and their item counts...'
Visit-OutlookStores $session $errors {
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

$source = [ordered]@{ type = 'ProfileStores'; folderType = 'Mail'; storeCount = $session.Stores.Count }
$columns = @('storeName', 'storeId', 'folderName', 'folderPath', 'entryId', 'parentId', 'itemCount')
Write-Export -Kind 'folders' -Directory $directory -Source $source -Bounds $null -Records $records -Errors $errors -Columns $columns

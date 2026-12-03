Outlook retrieval utilities
===========================

Run on Windows with Classic Outlook and Windows PowerShell 5.1. Open Classic
Outlook and sign in to the profile you want to export. Leave the main Outlook
window open to use calendar groups. Each script runs independently, uses
existing Outlook permissions through COM, and needs no PowerShell modules or
app registration.

Email and folder exports use the profile's default personal mail store.
Calendar discovery starts in that store. Selecting a calendar group also
includes accessible calendars linked directly in that group. Public folders
and hidden folder branches are skipped.
When Outlook returns an error checking visibility, the export skips the branch
and reports the error. Known visible default folders such as Inbox and Calendar
remain eligible.

Unzip the download. Open Windows PowerShell, change to the extracted folder,
and run one command at a time:

    powershell.exe -NoProfile -STA -File .\Export-Emails.ps1
    powershell.exe -NoProfile -STA -File .\Export-Folders.ps1
    powershell.exe -NoProfile -STA -File .\Export-Calendars.ps1

Follow the prompts. Enter dates as YYYY-MM-DD, with both days included in
Windows local time. Press Enter at the output prompt to save under the current
terminal directory in .\emails\<timestamp>\, .\folders\<timestamp>\, or
.\calendars\<timestamp>\. Enter another local base directory if you prefer.
Choose a folder outside OneDrive or another sync directory if you want to keep
the files on this computer. If Windows blocks a downloaded script under a policy that
allows local scripts, review the file and use its Properties > Unblock option
when available. Outlook may prompt before granting access to protected
properties such as email addresses.

Export-Emails.ps1
-----------------
Enter Inbox for the profile's default Inbox, or copy an exact folderPath from
the folder export (for example, \\Demo Mailbox\Inbox\Projects). Checks mail
items in that folder by Outlook's ReceivedTime. Includes sender, subject,
recipients (type, name, and address), receivedAt, conversationId, unread,
flagStatus (None, Marked, Complete, or Unknown), categories, and attachmentCount
(which can include inline attachments). Exchange addresses use SMTP when
available and may be legacy Outlook addresses otherwise. entryId, storeId,
and folderPath identify the message and its location. If you opt in,
bodyExcerpt contains up to 500 UTF-16 code units of plain text. Short
messages are also truncated. The script exports counts for attachments.

Export-Folders.ps1
------------------
Scans visible nested mail folders in the default store, including empty mail
folders. Each row includes storeName, storeId, folderName, folderPath, entryId (the folder
ID), parentId (an Outlook folder ID), and itemCount (all items in that folder
only, or null when unavailable). A root has no parent ID. A parent may be
absent from the export if Outlook reports it as a non-mail folder or denies
access to it.

Export-Calendars.ps1
--------------------
Choose numbers separated by commas from a menu of individual calendars and
calendar groups. The menu lists visible calendars from your default store,
plus Outlook's My Calendars group and your custom groups. A group adds its
accessible calendar entries, including explicitly linked shared calendars.
Selecting the same calendar through multiple choices adds it once. Events
that overlap the range keep their original start and end times, including
recurring occurrences. Rows identify the calendar by name, path, and IDs, and
include start, end, allDay, busyStatus, and sourceType. Subject and location
are optional. Appointment rows describe events. Empty time between rows has
unknown availability.

The export includes calendars.json and calendars.csv for the full selection
and one CSV per calendar, including a header-only CSV when it has no rows.
Check source.calendars for each calendar's status (Complete, Partial, or
Unavailable), recordCount, and csvFile. source.selectedGroups lists the groups
you selected.

Output
------
Each run writes a dated local directory with UTF-8 JSON and a CSV companion.
JSON includes schemaVersion, exportedAt (UTC), timeZone (the system ID and
offset at export), source, dateBounds (null for folders), records, and errors.
Each error gives its source, operation, and message. Timestamps include a
local offset when it can be determined. Calendar ends are exclusive. Empty
exports have a CSV header and an empty records array. CSV stores recipients as
JSON in a cell and prefixes formula-like text with an apostrophe. JSON retains
the original text. Keep store and entry IDs together and recheck the Outlook
IDs and folder path before relying on an old export for any later write.

The files in samples/ come from synthetic data. These scripts were exercised
with Outlook objects mocked in PowerShell 7.4. Live Outlook COM and Windows
PowerShell 5.1 behavior remain unverified.

Manual smoke test in Classic Outlook
-----------------------------------
1. Note an Inbox's item and unread counts and a few messages' flags. Run a
   one-day email export and compare its count and timestamps against Outlook
   for mail received that day. Check a midnight boundary, a Unicode subject,
   an empty range, and an opt-in excerpt.
2. Compare folder paths and counts against Outlook for a parent, a nested
   folder, and an empty folder. If the profile exposes public, shared, or
   hidden folders, check they are absent from the export. If a branch fails
   to open, check errors and confirm accessible siblings still export.
3. Compare two selected calendars against Outlook for a recurring event, an
   all-day event, and an event crossing the start date. Check an event ending
   at the opening midnight or starting at the closing midnight is excluded.
   Select a custom group and one of its calendars if both are in the menu.
   Check that its calendars appear once each and that each gets its own CSV.
4. Check the original Outlook counts, read states, flags, folder locations,
   and calendar events after running the exports.

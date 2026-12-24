# Vicu portable (fork-only): write tasks to a calendar of their own in classic Outlook
# (src/main/outlook-mirror/service.ts runs this). ASCII only: Windows PowerShell 5.1 reads a file
# without a byte order mark in the system's code page.
#
# It attaches to a running Outlook and never starts one. It writes only inside its own calendar, and
# changes or removes only items that carry its hidden key and match it. One JSON object on stdout:
# { results | items | id } or { error: missing | closed | no-folder | failed, message }.
#
#   -Command apply -FolderName X -Payload ops.json    UTF-8 JSON: { server, ops: [...] }; makes the calendar
#   -Command list  -FolderName X                      its items, for tests
#
# op: { op: upsert|complete|remove, taskId, due (ms), previousDue, entryId (a hint, always checked),
#       hash, subject, body, allDay, day (yyyy-MM-dd) or start and end (ms), reminderMinutes (null: none) }
param(
  [string]$Command = 'list',
  [Parameter(Mandatory = $true)][string]$FolderName,
  [string]$Payload = ''
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$NS = 'http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/'
$P_KEY = $NS + 'VicuMirrorKey'
$P_HASH = $NS + 'VicuMirrorHash'
# Outlook refuses custom properties on folders (tested 2026-12-24): the folder's description holds the mark.
$FOLDER_MARK = '[vicu-mirror:1]'

function Write-Answer($value) { [Console]::Out.WriteLine(($value | ConvertTo-Json -Depth 6 -Compress)) }
function Get-Prop($object, [string]$name) { try { return [string]$object.PropertyAccessor.GetProperty($name) } catch { return '' } }
function Set-Prop($object, [string]$name, [string]$value) { $object.PropertyAccessor.SetProperty($name, $value) }
function ConvertFrom-Ms([long]$ms) { return [DateTimeOffset]::FromUnixTimeMilliseconds($ms).LocalDateTime }

try { $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch {
  if ([Type]::GetTypeFromProgID('Outlook.Application')) { Write-Answer @{ error = 'closed' } } else { Write-Answer @{ error = 'missing' } }
  exit 0
}

function Get-MirrorFolder([bool]$create) {
  $calendar = $outlook.GetNamespace('MAPI').GetDefaultFolder(9)
  foreach ($sub in $calendar.Folders) {
    if ($sub.Name -eq $FolderName) {
      # A folder of that name that Vicu did not make is somebody else's: never adopt it.
      if (-not ([string]$sub.Description).Contains($FOLDER_MARK)) { throw "folder-not-ours: $FolderName" }
      return $sub
    }
  }
  if (-not $create) { return $null }
  $made = $calendar.Folders.Add($FolderName, 9)
  # Marked at once; a calendar that cannot be marked would never be recognised, so it is taken back.
  try {
    $made.Description = "Tasks written by Vicu. Changes here are not sent back. $FOLDER_MARK"
  } catch { $made.Delete(); throw }
  return $made
}

# Key -> entry ids of our items, from one table read of the whole mirror folder. The column needs the
# type suffix (0x0000001f = Unicode string); without it Outlook silently finds nothing (2026-12-24).
# A read that does not cover the folder throws, so a failed lookup can never lead to a duplicate.
function Read-Index($folder) {
  $index = @{}
  $table = $folder.GetTable(); $table.Columns.RemoveAll()
  [void]$table.Columns.Add('EntryID'); [void]$table.Columns.Add($P_KEY + '/0x0000001f')
  $rows = 0
  while (-not $table.EndOfTable) {
    $row = $table.GetNextRow(); $rows++
    $key = [string]$row.Item(2)
    if ($key) { if (-not $index.ContainsKey($key)) { $index[$key] = @() }; $index[$key] += [string]$row.Item(1) }
  }
  if ($rows -ne $folder.Items.Count) { throw 'lookup-incomplete' }
  return $index
}

function Find-Mine($folder, $index, [string]$key) {
  $found = @()
  foreach ($id in $index[$key]) {
    if (-not $id) { continue }
    $item = $outlook.GetNamespace('MAPI').GetItemFromID($id)
    Assert-Mine $item $folder $key
    $found += $item
  }
  return ,$found
}

function Assert-Mine($item, $folder, [string]$key) {
  if ($item.Class -ne 26) { throw 'refused: not an appointment' }
  if ($item.Parent.EntryID -ne $folder.EntryID) { throw 'refused: outside the mirror folder' }
  if ((Get-Prop $item $P_KEY) -ne $key) { throw 'refused: not marked as this task' }
}

function Set-Fields($item, $op) {
  $item.Subject = [string]$op.subject
  $item.Body = [string]$op.body
  if ($op.allDay) {
    $day = [DateTime]::ParseExact([string]$op.day, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    $item.AllDayEvent = $true
    $item.Start = $day
    $item.End = $day.AddDays(1)
  } else {
    $item.AllDayEvent = $false
    $item.Start = ConvertFrom-Ms $op.start
    $item.End = ConvertFrom-Ms $op.end
  }
  $item.BusyStatus = 0
  if ($null -eq $op.reminderMinutes) { $item.ReminderSet = $false }
  else { $item.ReminderSet = $true; $item.ReminderMinutesBeforeStart = [int]$op.reminderMinutes }
}

try {
  $folder = Get-MirrorFolder ($Command -eq 'apply')
  if (-not $folder) { Write-Answer @{ error = 'no-folder' }; exit 0 }

  if ($Command -eq 'list') {
    $list = @()
    foreach ($item in $folder.Items) {
      $list += @{ entryId = $item.EntryID; key = (Get-Prop $item $P_KEY); hash = (Get-Prop $item $P_HASH); subject = $item.Subject
        start = $item.Start.ToString('s'); end = $item.End.ToString('s'); allDay = $item.AllDayEvent; reminderSet = $item.ReminderSet
        reminderMinutes = $item.ReminderMinutesBeforeStart; recurring = $item.IsRecurring; busy = [int]$item.BusyStatus; modified = $item.LastModificationTime.ToString('s') }
    }
    Write-Answer @{ items = @($list) }
    exit 0
  }

  if ($Command -eq 'apply') {
    $data = [IO.File]::ReadAllText($Payload, [Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($data.server -notmatch '^[A-Za-z0-9.:-]+$') { throw 'bad server' }
    $results = @()
    $index = Read-Index $folder
    foreach ($op in $data.ops) {
      $key = '{0}|{1}|{2}' -f $data.server, [long]$op.taskId, [long]$op.due
      $result = @{ op = $op.op; key = $key }
      try {
        $oldKey = $key
        if ($op.previousDue) { $oldKey = '{0}|{1}|{2}' -f $data.server, [long]$op.taskId, [long]$op.previousDue }
        $mine = @()
        if ($op.entryId) {
          # A hint from the ledger. Deleted, moved to another calendar or changed: it is not used, and
          # whatever it points to stays untouched.
          try {
            $hinted = $outlook.GetNamespace('MAPI').GetItemFromID([string]$op.entryId)
            Assert-Mine $hinted $folder $oldKey
            $mine = @($hinted)
          } catch { $mine = @() }
        }
        if ($mine.Count -eq 0) { $mine = Find-Mine $folder $index $oldKey }
        if ($mine.Count -eq 0 -and $oldKey -ne $key) { $mine = Find-Mine $folder $index $key }
        if ($mine.Count -gt 1) { $result.duplicates = $mine.Count }
        if ($op.op -eq 'upsert') {
          if ($mine.Count -gt 0 -and (Get-Prop $mine[0] $P_HASH) -eq [string]$op.hash) { $result.result = 'unchanged'; $result.entryId = $mine[0].EntryID }
          elseif ($mine.Count -gt 0) {
            $item = $mine[0]
            Set-Fields $item $op
            Set-Prop $item $P_KEY $key
            Set-Prop $item $P_HASH ([string]$op.hash)
            $item.Save()
            $result.result = 'updated'; $result.entryId = $item.EntryID
            [void]$index.Remove($oldKey); $index[$key] = @($item.EntryID)
          } else {
            $item = $folder.Items.Add(1)
            Set-Fields $item $op
            Set-Prop $item $P_KEY $key
            Set-Prop $item $P_HASH ([string]$op.hash)
            $item.Save()
            $result.result = 'created'; $result.entryId = $item.EntryID; $index[$key] = @($item.EntryID)
          }
        } elseif ($mine.Count -eq 0) { $result.result = 'absent' }
        elseif ($op.op -eq 'complete') {
          $item = $mine[0]; Assert-Mine $item $folder $key
          $check = [string][char]0x2714 + ' '
          if (([string]$item.Subject).StartsWith($check)) { $result.result = 'unchanged' }
          else { $item.Subject = $check + $item.Subject; $item.ReminderSet = $false; Set-Prop $item $P_HASH 'done'; $item.Save(); $result.result = 'completed' }
          $result.entryId = $item.EntryID
        } elseif ($op.op -eq 'remove') {
          Assert-Mine $mine[0] $folder $key
          $mine[0].Delete(); $result.result = 'removed'
        } else { throw 'unknown op' }
      } catch { $result.result = 'error'; $result.message = [string]$_.Exception.Message }
      $results += $result
    }
    Write-Answer @{ results = @($results) }
    exit 0
  }
  Write-Answer @{ error = 'unknown-command' }
} catch { Write-Answer @{ error = 'failed'; message = [string]$_.Exception.Message } }

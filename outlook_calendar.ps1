# Work To-Do: Outlook calendar bridge (classic Outlook COM). Called hidden by todo_calendar.py with a 20 second timeout.
#   status : is classic Outlook installed and signed in? (never starts Outlook)
#   fetch  : READ-ONLY list of calendar items for a date range. Changes nothing. WTD_FROM / WTD_TO (yyyy-MM-dd, inclusive) win if both are set; otherwise today (or WTD_FROM) for WTD_DAYS days (1-14, default 1).
#   create : makes ONE appointment in your own default calendar with NO attendees. It is only ever Save()d, never sent,
#            so no invitation goes to anyone. It is tagged with a WorkToDoTaskId user property so the app knows it made it.
#   delete : deletes ONE appointment, and only if this app created it (tag matches, no attendees, not a meeting,
#            still in the default calendar). Meetings and anything else are never edited or deleted.
# Inputs come from environment variables (never pasted into the script): WTD_ACTION, WTD_DAYS, WTD_FROM, WTD_TO, WTD_START, WTD_MINUTES,
# WTD_REMINDER, WTD_SUBJECT, WTD_BODY, WTD_TASKID, WTD_ENTRYID. Output: one JSON line on stdout.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
function Out-Json($o) { [Console]::Out.WriteLine(($o | ConvertTo-Json -Depth 5 -Compress)) }
function Clip($s, $n) { if ($null -eq $s) { return '' }; $s = [string]$s; if ($s.Length -gt $n) { return $s.Substring(0, $n) }; return $s }
function Iso($d) { return ([datetime]$d).ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) }
$Tag = 'WorkToDoTaskId'
$JoinHosts = '(?i)(teams\.microsoft\.com|teams\.live\.com|zoom\.us|zoomgov\.com|meet\.google\.com|webex\.com|safelinks\.protection\.outlook\.com)'

$action = $env:WTD_ACTION
if (-not $action) { $action = 'status' }

# 1) Checks that never start Outlook: is it installed / registered, and is there a mail profile?
$exe = $null
foreach ($p in @("$env:ProgramFiles\Microsoft Office\Root\Office16\OUTLOOK.EXE", "${env:ProgramFiles(x86)}\Microsoft Office\Root\Office16\OUTLOOK.EXE",
                 "$env:ProgramFiles\Microsoft Office\Office16\OUTLOOK.EXE", "${env:ProgramFiles(x86)}\Microsoft Office\Office16\OUTLOOK.EXE")) {
  if ($p -and (Test-Path -LiteralPath $p)) { $exe = $p; break }
}
$registered = Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\Outlook.Application\CLSID'
$profiles = @()
$pk = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
if (Test-Path -LiteralPath $pk) { $profiles = @(Get-ChildItem -LiteralPath $pk -ErrorAction SilentlyContinue | ForEach-Object { $_.PSChildName }) }
$base = @{ registered = $registered; profiles = $profiles.Count; running = [bool](Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) }

if (-not $exe -or -not $registered) { $base.state = 'not_installed'; Out-Json $base; exit 0 }
if ($profiles.Count -eq 0) { $base.state = 'no_profile'; Out-Json $base; exit 0 }
if ($action -eq 'status') { $base.state = 'ready'; Out-Json $base; exit 0 }

# 2) COM (this starts classic Outlook in the background if it isn't running; there is a profile at this point)
try {
  $ol = New-Object -ComObject Outlook.Application
  $ns = $ol.GetNamespace('MAPI')
} catch {
  $base.state = 'busy'; $base.error = Clip $_.Exception.Message 200; Out-Json $base; exit 0
}

function Get-Prop($item, $name) {
  try { return [string]$item.PropertyAccessor.GetProperty($name) } catch { return '' }
}

function Find-Mine($id, $tid) {
  # Returns @(state, item). Only an appointment this app created (tag + no attendees + not a meeting + in the calendar) is 'ok'.
  if ($id -notmatch '^[0-9A-Fa-f]{20,1024}$' -or $tid -notmatch '^[0-9A-Za-z_-]{6,40}$') { return @('error', $null) }
  try { $ap = $ns.GetItemFromID($id) } catch { return @('gone', $null) }
  if ($null -eq $ap) { return @('gone', $null) }
  if ($ap.Class -ne 26) { return @('not_ours', $null) }   # 26 = olAppointment
  $up = $null; try { $up = $ap.UserProperties.Find($Tag) } catch {}
  if ($null -eq $up -or [string]$up.Value -ne $tid) { return @('not_ours', $null) }
  if ($ap.MeetingStatus -ne 0 -or $ap.Recipients.Count -gt 0) { return @('not_ours', $null) }
  try { if ($ap.Parent.EntryID -ne $ns.GetDefaultFolder(9).EntryID) { return @('gone', $null) } } catch {}   # e.g. already in Deleted Items
  return @('ok', $ap)
}

try {
  if ($action -eq 'fetch') {
    $today = (Get-Date).Date
    $d0 = $today
    $days = 1; if ($env:WTD_DAYS -match '^([1-9]|1[0-4])$') { $days = [int]$env:WTD_DAYS }
    $fromOk = $env:WTD_FROM -match '^\d{4}-\d{2}-\d{2}$'
    $toOk = $env:WTD_TO -match '^\d{4}-\d{2}-\d{2}$'
    if ($fromOk -and $toOk) {
      $d0 = [datetime]::ParseExact($env:WTD_FROM, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
      $dTo = [datetime]::ParseExact($env:WTD_TO, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
      if ($dTo -lt $d0) { $tmp = $d0; $d0 = $dTo; $dTo = $tmp }
      $days = ($dTo - $d0).Days + 1
      if ($days -lt 1) { $days = 1 }
      if ($days -gt 14) { $dTo = $d0.AddDays(13); $days = 14 }
    } elseif ($fromOk) {
      $d0 = [datetime]::ParseExact($env:WTD_FROM, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    }
    $d1 = $d0.AddDays($days)   # exclusive end for Restrict
    $cal = $ns.GetDefaultFolder(9)   # olFolderCalendar, read only
    $items = $cal.Items
    $items.IncludeRecurrences = $true
    $items.Sort('[Start]')
    $found = $items.Restrict("[Start] < '" + $d1.ToString('g') + "' AND [End] > '" + $d0.ToString('g') + "'")
    $out = @(); $n = 0
    $it = $found.GetFirst()
    while ($null -ne $it -and $n -lt 250) {
      $n++
      try {
        if ($it.Class -eq 26) {
          $loc = ''; try { $loc = [string]$it.Location } catch {}
          $txt = ''; try { $txt = [string]$it.Body } catch {}
          $urls = @()
          foreach ($m in [regex]::Matches($loc + ' ' + $txt, 'https?://[^\s<>"'']+')) {
            if ($urls.Count -ge 12) { break }
            if ($m.Value -match $JoinHosts) { $urls += (Clip $m.Value 1500) }
          }
          $online = @()
          try { $w = [string]$it.MeetingWorkspaceURL; if ($w) { $online += (Clip $w 1500) } } catch {}
          foreach ($pn in @('http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/SkypeTeamsMeetingUrl',
                            'http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/OnlineMeetingExternalLink')) {
            $v = Get-Prop $it $pn; if ($v) { $online += (Clip $v 1500) }
          }
          $org = ''; try { $org = [string]$it.Organizer } catch {}
          $mine = $false; try { $mine = ($null -ne $it.UserProperties.Find($Tag)) } catch {}
          $out += @{
            entry_id = (Clip $it.EntryID 600); subject = (Clip $it.Subject 300); start = (Iso $it.Start); end = (Iso $it.End)
            location = (Clip $loc 300); organizer = (Clip $org 160); all_day = [bool]$it.AllDayEvent; busy = [int]$it.BusyStatus
            recurring = [bool]$it.IsRecurring; meeting_status = [int]$it.MeetingStatus; response = [int]$it.ResponseStatus
            online = $online; urls = $urls; wtd = $mine
          }
        }
      } catch { }
      $it = $found.GetNext()
    }
    Out-Json @{ state = 'ok'; items = $out; scanned = $n; days = $days; from = $d0.ToString('yyyy-MM-dd'); to = $d0.AddDays($days - 1).ToString('yyyy-MM-dd') }
  } elseif ($action -eq 'create') {
    $start = [datetime]::ParseExact([string]$env:WTD_START, 'yyyy-MM-ddTHH:mm', [Globalization.CultureInfo]::InvariantCulture)
    $mins = 0; if ($env:WTD_MINUTES -match '^\d{1,3}$') { $mins = [int]$env:WTD_MINUTES }
    if ($mins -lt 5 -or $mins -gt 720) { Out-Json @{ state = 'error'; error = 'bad length' }; exit 0 }
    $tid = [string]$env:WTD_TASKID
    if ($tid -notmatch '^[0-9A-Za-z_-]{6,40}$') { Out-Json @{ state = 'error'; error = 'bad task id' }; exit 0 }
    $ap = $ol.CreateItem(1)   # 1 = olAppointmentItem: a plain appointment in your own default calendar
    $ap.MeetingStatus = 0     # 0 = olNonMeeting: no attendees, nothing to send
    $ap.Subject = Clip $env:WTD_SUBJECT 250
    $ap.Start = $start
    $ap.Duration = $mins
    $ap.BusyStatus = 2        # olBusy
    $rem = -1; if ($env:WTD_REMINDER -match '^\d{1,3}$') { $rem = [int]$env:WTD_REMINDER }
    if ($rem -ge 0) { $ap.ReminderSet = $true; $ap.ReminderMinutesBeforeStart = $rem } else { $ap.ReminderSet = $false }
    $ap.Body = Clip $env:WTD_BODY 2000
    $up = $ap.UserProperties.Add($Tag, 1, $false)   # 1 = olText; $false = don't add a column to the folder
    $up.Value = $tid
    if ($ap.Recipients.Count -ne 0) { Out-Json @{ state = 'error'; error = 'unexpected attendees, nothing saved' }; exit 0 }
    $ap.Save()                # saved to your calendar only. This script never calls Send().
    Out-Json @{ state = 'ok'; entry_id = [string]$ap.EntryID; start = (Iso $ap.Start); end = (Iso $ap.End) }
  } elseif ($action -eq 'delete') {
    $r = Find-Mine ([string]$env:WTD_ENTRYID) ([string]$env:WTD_TASKID)
    if ($r[0] -ne 'ok') { Out-Json @{ state = $r[0] }; exit 0 }
    $r[1].Delete()            # only the appointment this app created for this task
    Out-Json @{ state = 'ok' }
  } else {
    Out-Json @{ state = 'error'; error = 'unknown action' }
  }
} catch {
  $msg = Clip $_.Exception.Message 200
  $st = 'error'
  if ($msg -match '80010001|8001010A|RPC_E_CALL_REJECTED|busy') { $st = 'busy' }
  Out-Json @{ state = $st; error = $msg }
}

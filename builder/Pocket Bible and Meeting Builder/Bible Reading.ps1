<#
  Bible Reading - the third part of Pocket Bible & Meeting Builder.
  Follows your Bible reading schedule through the 66 books: the day's chapters, ticking them off,
  playing each chapter's recording, what's coming up, and your earlier reading plans.

  Everything is kept in one file:  %APPDATA%\Pocket Bible and Meeting Builder\Bible reading.json
  (made from "Bible Reading Schedule Dates - Revised.xlsx"; the spreadsheet itself is no longer needed).

  Loaded by Pocket Bible and Meeting Builder.ps1 into its "Bible Reading" tab:  param($HostForm, $HostPanel)
#>
param($HostForm, $HostPanel)

$AppVersion = '1.5'; $AppDate = '24 December 2026'
$ErrorActionPreference = 'Stop'

$DataDir = Join-Path $env:APPDATA 'Pocket Bible and Meeting Builder'
$DataFile = Join-Path $DataDir 'Bible reading.json'
$Books = @('Genesis', 'Exodus', 'Leviticus', 'Numbers', 'Deuteronomy', 'Joshua', 'Judges', 'Ruth', '1Samuel', '2Samuel', '1Kings', '2Kings',
  '1Chronicles', '2Chronicles', 'Ezra', 'Nehemiah', 'Esther', 'Job', 'Psalms', 'Proverbs', 'Ecclesiastes', 'Song of Solomon', 'Isaiah',
  'Jeremiah', 'Lamentations', 'Ezekiel', 'Daniel', 'Hosea', 'Joel', 'Amos', 'Obadiah', 'Jonah', 'Micah', 'Nahum', 'Habakkuk', 'Zephaniah',
  'Haggai', 'Zechariah', 'Malachi', 'Matthew', 'Mark', 'Luke', 'John', 'Acts', 'Romans', '1Corinthians', '2Corinthians', 'Galatians',
  'Ephesians', 'Philippians', 'Colossians', '1Thessalonians', '2Thessalonians', '1Timothy', '2Timothy', 'Titus', 'Philemon', 'Hebrews',
  'James', '1Peter', '2Peter', '1John', '2John', '3John', 'Jude', 'Revelation')
# verses in each chapter (NWT), for pairing short chapters
$Verses = @{
  'Genesis' = @(31,25,24,26,32,22,24,22,29,32,32,20,18,24,21,16,27,33,38,18,34,24,20,67,34,35,46,22,35,43,55,32,20,31,29,43,36,30,23,23,57,38,34,34,28,34,31,22,33,26)
  'Exodus' = @(22,25,22,31,23,30,25,32,35,29,10,51,22,31,27,36,16,27,25,26,36,31,33,18,40,37,21,43,46,38,18,35,23,35,35,38,29,31,43,38)
  'Leviticus' = @(17,16,17,35,19,30,38,36,24,20,47,8,59,57,33,34,16,30,37,27,24,33,44,23,55,46,34)
  'Numbers' = @(54,34,51,49,31,27,89,26,23,36,35,16,33,45,41,50,13,32,22,29,35,41,30,25,18,65,23,31,40,16,54,42,56,29,34,13)
  'Deuteronomy' = @(46,37,29,49,33,25,26,20,29,22,32,32,18,29,23,22,20,22,21,20,23,30,25,22,19,19,26,69,28,20,30,52,29,12)
  'Joshua' = @(18,24,17,24,15,27,26,35,27,43,23,24,33,15,63,10,18,28,51,9,45,34,16,33)
  'Judges' = @(36,23,31,24,31,40,25,35,57,18,40,15,25,20,20,31,13,31,30,48,25)
  'Ruth' = @(22,23,18,22)
  '1Samuel' = @(28,36,21,22,12,21,17,22,27,27,15,25,23,52,35,23,58,30,24,42,15,23,29,22,44,25,12,25,11,31,13)
  '2Samuel' = @(27,32,39,12,25,23,29,18,13,19,27,31,39,33,37,23,29,33,43,26,22,51,39,25)
  '1Kings' = @(53,46,28,34,18,38,51,66,28,29,43,33,34,31,34,34,24,46,21,43,29,53)
  '2Kings' = @(18,25,27,44,27,33,20,29,37,36,21,21,25,29,38,20,41,37,37,21,26,20,37,20,30)
  '1Chronicles' = @(54,55,24,43,26,81,40,40,44,14,47,40,14,17,29,43,27,17,19,8,30,19,32,31,31,32,34,21,30)
  '2Chronicles' = @(17,18,17,22,14,42,22,18,31,19,23,16,22,15,19,14,19,34,11,37,20,12,21,27,28,23,9,27,36,27,21,33,25,33,27,23)
  'Ezra' = @(11,70,13,24,17,22,28,36,15,44)
  'Nehemiah' = @(11,20,32,23,19,19,73,18,38,39,36,47,31)
  'Esther' = @(22,23,15,17,14,14,10,17,32,3)
  'Job' = @(22,13,26,21,27,30,21,22,35,22,20,25,28,22,35,22,16,21,29,29,34,30,17,25,6,14,23,28,25,31,40,22,33,37,16,33,24,41,30,24,34,17)
  'Psalms' = @(6,12,8,8,12,10,17,9,20,18,7,8,6,7,5,11,15,50,14,9,13,31,7,10,22,12,14,9,11,12,24,11,22,22,28,12,40,22,13,17,13,11,5,26,17,11,9,14,20,23,19,9,6,7,23,13,11,11,17,12,8,12,11,10,13,20,7,35,36,5,24,20,28,23,10,12,20,72,13,19,16,8,18,12,13,17,7,18,52,17,16,15,5,23,11,13,12,9,9,5,8,28,22,35,45,48,43,13,31,7,10,10,9,8,18,19,2,29,176,7,8,9,4,8,5,6,5,6,8,8,3,18,3,3,21,26,9,8,24,13,10,7,12,15,21,10,20,14,9,6)
  'Proverbs' = @(33,22,35,27,23,35,27,36,18,32,31,28,25,35,33,33,28,24,29,30,31,29,35,34,28,28,27,28,27,33,31)
  'Ecclesiastes' = @(18,26,22,16,20,12,29,17,18,20,10,14)
  'Song of Solomon' = @(17,17,11,16,16,13,13,14)
  'Isaiah' = @(31,22,26,6,30,13,25,22,21,34,16,6,22,32,9,14,14,7,25,6,17,25,18,23,12,21,13,29,24,33,9,20,24,17,10,22,38,22,8,31,29,25,28,28,25,13,15,22,26,11,23,15,12,17,13,12,21,14,21,22,11,12,19,12,25,24)
  'Jeremiah' = @(19,37,25,31,31,30,34,22,26,25,23,17,27,22,21,21,27,23,15,18,14,30,40,10,38,24,22,17,32,24,40,44,26,22,19,32,21,28,18,16,18,22,13,30,5,28,7,47,39,46,64,34)
  'Lamentations' = @(22,22,66,22,22)
  'Ezekiel' = @(28,10,27,17,17,14,27,18,11,22,25,28,23,23,8,63,24,32,14,49,32,31,49,27,17,21,36,26,21,26,18,32,33,31,15,38,28,23,29,49,26,20,27,31,25,24,23,35)
  'Daniel' = @(21,49,30,37,31,28,28,27,27,21,45,13)
  'Hosea' = @(11,23,5,19,15,11,16,14,17,15,12,14,16,9)
  'Joel' = @(20,32,21)
  'Amos' = @(15,16,15,13,27,14,17,14,15)
  'Obadiah' = @(21)
  'Jonah' = @(17,10,10,11)
  'Micah' = @(16,13,12,13,15,16,20)
  'Nahum' = @(15,13,19)
  'Habakkuk' = @(17,20,19)
  'Zephaniah' = @(18,15,20)
  'Haggai' = @(15,23)
  'Zechariah' = @(21,13,10,14,11,15,14,23,17,12,17,14,9,21)
  'Malachi' = @(14,17,18,6)
  'Matthew' = @(25,23,17,25,48,34,29,34,38,42,30,50,58,36,39,28,27,35,30,34,46,46,39,51,46,75,66,20)
  'Mark' = @(45,28,35,41,43,56,37,38,50,52,33,44,37,72,47,20)
  'Luke' = @(80,52,38,44,39,49,50,56,62,42,54,59,35,35,32,31,37,43,48,47,38,71,56,53)
  'John' = @(51,25,36,54,47,71,53,59,41,42,57,50,38,31,27,33,26,40,42,31,25)
  'Acts' = @(26,47,26,37,42,15,60,40,43,48,30,25,52,28,41,40,34,28,41,38,40,30,35,27,27,32,44,31)
  'Romans' = @(32,29,31,25,21,23,25,39,33,21,36,21,14,23,33,27)
  '1Corinthians' = @(31,16,23,21,13,20,40,13,27,33,34,31,13,40,58,24)
  '2Corinthians' = @(24,17,18,18,21,18,16,24,15,18,33,21,14)
  'Galatians' = @(24,21,29,31,26,18)
  'Ephesians' = @(23,22,21,32,33,24)
  'Philippians' = @(30,30,21,23)
  'Colossians' = @(29,23,25,18)
  '1Thessalonians' = @(10,20,13,18,28)
  '2Thessalonians' = @(12,17,18)
  '1Timothy' = @(20,15,16,16,25,21)
  '2Timothy' = @(18,26,17,22)
  'Titus' = @(16,15,15)
  'Philemon' = @(25)
  'Hebrews' = @(14,18,19,16,14,20,28,13,28,39,40,29,25)
  'James' = @(27,26,18,17,20)
  '1Peter' = @(25,25,22,19,14)
  '2Peter' = @(21,22,18)
  '1John' = @(10,29,24,21,21)
  '2John' = @(13)
  '3John' = @(15)
  'Jude' = @(25)
  'Revelation' = @(20,29,22,11,14,17,17,13,21,11,19,17,18,20,8,21,18,24,21,15,27,21)
}
function Get-Verses([string]$b, [int]$c) { $v = $Verses[$b]; if ($v -and $c -ge 1 -and $c -le $v.Count) { [int]$v[$c - 1] } else { 0 } }
# how many days before and after the day are listed
$WinBack = 5; $WinAhead = 5
$AudioExt = @('.mp3', '.m4a', '.m4b', '.wav', '.wma', '.aac', '.ogg', '.flac')

# ------------------------------------------------------------------ the data
function Get-BookIndex([string]$b) { [Array]::IndexOf($Books, $b) }
# "1Samuel" -> "1 Samuel", for showing
function Get-BookName([string]$b) { $b -replace '^(\d)(\D)', '$1 $2' }
function Format-Day([string]$iso) { if (-not $iso) { return '' }; ([datetime]::ParseExact($iso, 'yyyy-MM-dd', $null)).ToString('ddd d MMM yyyy') }
function Get-Iso([datetime]$d) { $d.ToString('yyyy-MM-dd') }

function Read-Data {
  if (-not (Test-Path -LiteralPath $DataFile)) { return $null }
  $j = [IO.File]::ReadAllText($DataFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
  foreach ($p in $j.plans) {
    $list = New-Object 'System.Collections.Generic.List[object]'
    foreach ($x in $p.readings) { $list.Add([pscustomobject]@{ b = [string]$x.b; c = [int]$x.c; d = [string]$x.d; r = $(if ($x.r) { [string]$x.r } else { $null }); w = $(if ($x.w) { [string]$x.w } else { $null }); t = $(if ($x.t) { [long]$x.t } else { [long]0 }); n = 0; k = '' }) }
    $p.readings = $list
    Set-Keys $p
  }
  $j
}
# 1.5: each reading's name for syncing - plan, book, chapter, and which time round for a chapter that comes twice
function Set-Keys($p) {
  $seen = @{}
  foreach ($x in $p.readings) { $kk = "$($x.b)|$($x.c)"; $n = [int]$seen[$kk]; $seen[$kk] = $n + 1; $x.n = $n; $x.k = "$($p.name)|$kk|$n" }
}
function Get-Now { [long]([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()) }
# what each reading was when last saved or synced, so a change can be given the time it was made
$script:Snap = @{}
function Reset-Snap { $script:Snap = @{}; foreach ($p in $script:Data.plans) { foreach ($x in $p.readings) { $script:Snap[$x.k] = "$($x.d)|$($x.r)" } } }
$script:SavedBackup = $false
function Save-Data([switch]$NoSync) {
  if (-not (Test-Path -LiteralPath $DataDir)) { [void](New-Item -ItemType Directory -Path $DataDir) }
  # give every changed reading the time of the change (that is how devices agree which change is newest)
  $now = Get-Now
  foreach ($p in $script:Data.plans) { foreach ($x in $p.readings) { $sig = "$($x.d)|$($x.r)"; if ($script:Snap.ContainsKey($x.k) -and $script:Snap[$x.k] -ne $sig) { $x.t = $now }; $script:Snap[$x.k] = $sig } }
  # once a session, keep the previous copy as a backup
  if (-not $script:SavedBackup -and (Test-Path -LiteralPath $DataFile)) { Copy-Item -LiteralPath $DataFile -Destination ($DataFile -replace '\.json$', ' - backup.json') -Force; $script:SavedBackup = $true }
  $plans = foreach ($p in $script:Data.plans) {
    [ordered]@{ name = $p.name; title = $p.title; start = $p.start; finish = $p.finish
      readings = @(foreach ($x in $p.readings) { $o = [ordered]@{ b = $x.b; c = $x.c; d = $x.d; r = $x.r }; if ($x.w) { $o['w'] = $x.w }; if ($x.t) { $o['t'] = $x.t }; $o }) }
  }
  $o = [ordered]@{ format = 'bible-reading'; v = 1; audioFolder = $script:Data.audioFolder; current = $script:Data.current; shortUnder = (Get-ShortUnder); fixed141 = [bool]$script:Data.fixed141; syncedOnce = [bool]$script:Data.syncedOnce; plans = @($plans) }
  $tmp = $DataFile + '.saving'
  [IO.File]::WriteAllText($tmp, ($o | ConvertTo-Json -Depth 6 -Compress), (New-Object Text.UTF8Encoding($false)))
  Move-Item -LiteralPath $tmp -Destination $DataFile -Force
  if (-not $NoSync -and $script:SyncTimer) { $script:SyncTimer.Stop(); $script:SyncTimer.Start() }
}

# ------------------------------------------------------------------ 1.5: keeping all your devices in step (GitHub)
$SyncName = 'bible-reading.json'
$syncLib = Join-Path $env:LOCALAPPDATA 'Programs\Pocket Bible and Meeting Builder\Pocket Sync.ps1'
if (Test-Path -LiteralPath $syncLib) { . $syncLib }
function ConvertTo-JsonText($v) {
  if ($null -eq $v) { return 'null' }
  if ($v -is [string]) { return '"' + ($v.Replace('\', '\\').Replace('"', '\"')) + '"' }
  [string]$v
}
# the shared file: {"format":"bible-reading-sync","v":1,"current":...,"plans":[{"name","title","r":[[book,chapter,n,planned,read,changed],...]}]}
function Get-SyncText {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('{"format":"bible-reading-sync","v":1,"updated":' + (ConvertTo-JsonText ((Get-Date).ToUniversalTime().ToString('o'))) + ',"by":' + (ConvertTo-JsonText $env:COMPUTERNAME))
  [void]$sb.Append(',"current":' + (ConvertTo-JsonText ([string]$script:Data.current)) + ',"shortUnder":' + (Get-ShortUnder) + ',"plans":[')
  $first = $true
  foreach ($p in $script:Data.plans) {
    if (-not $first) { [void]$sb.Append(',') }; $first = $false
    [void]$sb.Append('{"name":' + (ConvertTo-JsonText $p.name) + ',"title":' + (ConvertTo-JsonText $p.title) + ',"r":[')
    $f2 = $true
    foreach ($x in $p.readings) {
      if (-not $f2) { [void]$sb.Append(',') }; $f2 = $false
      [void]$sb.Append('[' + (ConvertTo-JsonText $x.b) + ',' + $x.c + ',' + $x.n + ',' + (ConvertTo-JsonText $x.d) + ',' + (ConvertTo-JsonText $x.r) + ',' + [long]$x.t + ']')
    }
    [void]$sb.Append(']}')
  }
  [void]$sb.Append(']}')
  $sb.ToString()
}
# bring in what the other devices changed: for each reading, the newest change wins
function Merge-SyncText([string]$text) {
  $script:SyncChanged = 0
  if (-not $text) { return }
  $j = $text | ConvertFrom-Json
  if ($j.format -ne 'bible-reading-sync') { return }
  foreach ($rp in @($j.plans)) {
    $lp = Get-Plan ([string]$rp.name)
    if (-not $lp) {
      $lp = [pscustomobject]@{ name = [string]$rp.name; title = [string]$rp.title; start = ''; finish = ''; readings = (New-Object 'System.Collections.Generic.List[object]') }
      $script:Data.plans = @($script:Data.plans) + $lp
    }
    $byKey = @{}; foreach ($x in $lp.readings) { $byKey[$x.k] = $x }
    $added = $false
    foreach ($a in @($rp.r)) {
      $b = [string]$a[0]; $c = [int]$a[1]; $n = [int]$a[2]; $d = [string]$a[3]; $r = $(if ($a[4]) { [string]$a[4] } else { $null }); $t = [long]$a[5]
      $k = "$($lp.name)|$b|$c|$n"
      $x = $byKey[$k]
      if ($x) {
        # newest change wins; the first time this device syncs, earlier unchanged readings take the shared ones
        # (but a chapter ticked here is never unticked by that)
        $fresh = (-not $script:Data.syncedOnce) -and $t -eq $x.t -and "$d|$r" -ne "$($x.d)|$($x.r)" -and ($r -or -not $x.r)
        if ($t -gt $x.t -or $fresh) { $x.d = $d; $x.r = $r; $x.t = $t; $x.w = $null; $script:Snap[$k] = "$d|$r"; $script:SyncChanged++ }
      } else {
        $x = [pscustomobject]@{ b = $b; c = $c; d = $d; r = $r; w = $null; t = $t; n = $n; k = $k }
        $lp.readings.Add($x); $script:Snap[$k] = "$d|$r"; $script:SyncChanged++; $added = $true
      }
    }
    if ($added) { Set-Keys $lp; foreach ($x in $lp.readings) { $script:Snap[$x.k] = "$($x.d)|$($x.r)" } }
    Update-PlanDates $lp
  }
  if (-not $script:Data.current -and $j.current) { $script:Data.current = [string]$j.current }
}
$script:SyncText = ''
function Sync-Reading([switch]$Quiet) {
  if (-not (Get-Command Get-SyncCfg -ErrorAction SilentlyContinue)) { return }
  $cfg = Get-SyncCfg
  if (-not $cfg) { $script:SyncText = 'Sync is off - use Sync settings... to keep your other devices in step.'; return }
  try {
    if ($HostForm) { $HostForm.Cursor = "WaitCursor" }
    $script:got = 0
    Sync-GhFile $cfg $SyncName { param($remote) Merge-SyncText $remote; $script:got += $script:SyncChanged; Get-SyncText } "Bible reading from $env:COMPUTERNAME"
    $first = -not $script:Data.syncedOnce
    if ($first) { $script:Data | Add-Member -NotePropertyName syncedOnce -NotePropertyValue $true -Force }
    if ($script:got -or $first) { Save-Data -NoSync }
    $script:SyncText = 'In step with your other devices - ' + (Get-Date).ToString('HH:mm')
    return $true
  } catch {
    $script:SyncText = "Couldn't sync: " + $_.Exception.Message
    if (-not $Quiet) { [void][Windows.Forms.MessageBox]::Show($HostForm, $script:SyncText, 'Bible Reading') }
  } finally { if ($HostForm) { $HostForm.Cursor = "Default" } }
}
# "if a chapter has fewer than 20 verses I read two" - 0 means off
function Get-ShortUnder { $v = 20; try { if ($null -ne $script:Data.shortUnder) { $v = [int]$script:Data.shortUnder } } catch { }; $v }
function Get-Plan([string]$name) { foreach ($p in $script:Data.plans) { if ($p.name -eq $name) { return $p } }; $null }
function Update-PlanDates($p) {
  $ds = @($p.readings | ForEach-Object { $_.d } | Sort-Object)
  if ($ds.Count) { $p.start = $ds[0]; $p.finish = $ds[-1] }
}

# ------------------------------------------------------------------ the recordings
$script:AudioCache = @{}
function Get-BookFolder([string]$b) {
  $root = [string]$script:Data.audioFolder
  if (-not $root -or -not (Test-Path -LiteralPath $root)) { return $null }
  $want = ($b -replace '\s', '').ToLower()
  $n = '{0:00}' -f ((Get-BookIndex $b) + 1)
  foreach ($d in [IO.Directory]::GetDirectories($root)) {
    $name = [IO.Path]::GetFileName($d)
    $bare = ($name -replace '^\d+\.?\s*', '' -replace '\s', '').ToLower()
    if ($bare -eq $want) { return $d }
  }
  foreach ($d in [IO.Directory]::GetDirectories($root)) { if ([IO.Path]::GetFileName($d).StartsWith($n)) { return $d } }
  $null
}
# the recording of one chapter: the file whose last number is the chapter (e.g. "nwt_01_Ge_E_03.mp3" or
# "Genesis 3.mp3"); failing that, the file in that place when the files are sorted by name
function Find-Audio([string]$b, [int]$c) {
  $key = $b.ToLower()
  if (-not $script:AudioCache.ContainsKey($key)) {
    $dir = Get-BookFolder $b
    $files = @()
    if ($dir) { $files = @([IO.Directory]::GetFiles($dir, '*', 'AllDirectories') | Where-Object { $AudioExt -contains [IO.Path]::GetExtension($_).ToLower() } | Sort-Object) }
    $script:AudioCache[$key] = $files
  }
  $files = @($script:AudioCache[$key])
  if (-not $files.Count) { return $null }
  $hits = @($files | Where-Object { $m = [regex]::Matches([IO.Path]::GetFileNameWithoutExtension($_), '\d+'); $m.Count -and [int]$m[$m.Count - 1].Value -eq $c })
  if ($hits.Count -eq 1) { return $hits[0] }
  if ($files.Count -eq 1 -and $c -eq 1) { return $files[0] }
  if ($c -ge 1 -and $c -le $files.Count) { return $files[$c - 1] }
  $null
}
function Start-Audio($rows) {
  $paths = @(foreach ($x in $rows) { $f = Find-Audio $x.b $x.c; if ($f) { $f } })
  if (-not $paths.Count) {
    [void][Windows.Forms.MessageBox]::Show($HostForm, "No recording was found for that chapter in:`n$($script:Data.audioFolder)`n`nUse 'Audio folder...' if the recordings have moved.", 'Bible Reading', 'OK', 'Information'); return
  }
  if ($paths.Count -eq 1) { Start-Process -FilePath $paths[0]; return }
  # more than one chapter: a playlist, so they play one after another
  $pl = Join-Path $env:TEMP 'Bible reading.m3u8'
  [IO.File]::WriteAllLines($pl, (@('#EXTM3U') + $paths), (New-Object Text.UTF8Encoding($false)))
  Start-Process -FilePath $pl
}

# 1.4.2: keep the list exactly where it was scrolled to when it is filled again after a tick
if (-not ('PrLvScroll' -as [type])) {
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class PrLvScroll {
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    public static void By(IntPtr h, int dy) { SendMessage(h, 0x1014, IntPtr.Zero, (IntPtr)dy); }  // LVM_SCROLL
}
'@
}
# ------------------------------------------------------------------ the window
$script:Data = Read-Data
$script:Day = (Get-Date).Date
$script:Filling = $false

$font = $HostForm.Font
$bold = New-Object Drawing.Font($font.FontFamily, ($font.Size + 3), [Drawing.FontStyle]::Bold)
$mid = New-Object Drawing.Font($font.FontFamily, ($font.Size + 1))

$root = New-Object Windows.Forms.Panel; $root.Dock = 'Fill'; $root.Padding = New-Object Windows.Forms.Padding(12, 8, 12, 8)
$root.BackColor = [Drawing.Color]::FromArgb(238, 236, 225)

function New-Btn([string]$t) { $b = New-Object Windows.Forms.Button; $b.Text = $t; $b.AutoSize = $true; $b.Margin = New-Object Windows.Forms.Padding(0, 0, 8, 6); $b.Height = 32; $b }

$bar = New-Object Windows.Forms.FlowLayoutPanel; $bar.Dock = 'Top'; $bar.Height = 44; $bar.WrapContents = $false
$lblPlan = New-Object Windows.Forms.Label; $lblPlan.Text = 'Reading plan'; $lblPlan.AutoSize = $true; $lblPlan.Margin = New-Object Windows.Forms.Padding(0, 9, 6, 0)
$cmbPlan = New-Object Windows.Forms.ComboBox; $cmbPlan.DropDownStyle = 'DropDownList'; $cmbPlan.Width = 380; $cmbPlan.Margin = New-Object Windows.Forms.Padding(0, 5, 18, 0)
$btnPrev = New-Btn '< Day before'; $btnToday = New-Btn 'Today'; $btnNext = New-Btn 'Day after >'
$dtp = New-Object Windows.Forms.DateTimePicker; $dtp.Format = 'Long'; $dtp.Width = 230; $dtp.Margin = New-Object Windows.Forms.Padding(6, 6, 0, 0)
$rbDay = New-Object Windows.Forms.RadioButton; $rbDay.Text = 'The day'; $rbDay.AutoSize = $true; $rbDay.Checked = $true; $rbDay.Margin = New-Object Windows.Forms.Padding(18, 9, 6, 0)
$rbHist = New-Object Windows.Forms.RadioButton; $rbHist.Text = 'History'; $rbHist.AutoSize = $true; $rbHist.Margin = New-Object Windows.Forms.Padding(0, 9, 0, 0)
$bar.Controls.AddRange(@($lblPlan, $cmbPlan, $btnPrev, $btnToday, $btnNext, $dtp, $rbDay, $rbHist))

$lblDay = New-Object Windows.Forms.Label; $lblDay.Dock = 'Top'; $lblDay.Height = 40; $lblDay.Font = $bold; $lblDay.Padding = New-Object Windows.Forms.Padding(0, 8, 0, 0)
$lblProg = New-Object Windows.Forms.Label; $lblProg.Dock = 'Top'; $lblProg.Height = 52; $lblProg.Font = $mid

$lvDay = New-Object Windows.Forms.ListView; $lvDay.View = 'Details'; $lvDay.CheckBoxes = $true; $lvDay.FullRowSelect = $true; $lvDay.Dock = 'Fill'
$lvDay.HideSelection = $false; $lvDay.Font = $mid; $lvDay.ShowGroups = $true
[void]$lvDay.Columns.Add('Read?  Chapter', 240); [void]$lvDay.Columns.Add('Verses', 70); [void]$lvDay.Columns.Add('Planned for', 230); [void]$lvDay.Columns.Add('Read on', 170); [void]$lvDay.Columns.Add('Recording', 380)

$btns = New-Object Windows.Forms.FlowLayoutPanel; $btns.Dock = 'Bottom'; $btns.Height = 44; $btns.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$btnPlay = New-Btn 'Play the recording'; $btnPlayAll = New-Btn "Play the day's chapters"; $btnDone = New-Btn 'Mark the day as read'
$btnMore = New-Btn '+ Read the next chapter too'
$btnLater = New-Btn 'Move to the next day'
$btnReplan = New-Btn 'Re-plan the rest...'; $btnFolder = New-Btn 'Audio folder...'; $btnOpenDir = New-Btn 'Open the folder'
$btnSync = New-Btn 'Sync now'; $btnSyncSet = New-Btn 'Sync settings...'
$btns.Controls.AddRange(@($btnPlay, $btnPlayAll, $btnDone, $btnMore, $btnLater, $btnReplan, $btnFolder, $btnOpenDir, $btnSync, $btnSyncSet))
$btns.Height = 84; $btns.WrapContents = $true

$dayBox = New-Object Windows.Forms.Panel; $dayBox.Dock = 'Fill'
$lblHint = New-Object Windows.Forms.Label; $lblHint.Dock = 'Bottom'; $lblHint.Height = 26; $lblHint.ForeColor = [Drawing.Color]::FromArgb(47, 93, 80); $lblHint.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$dayBox.Controls.Add($lvDay); $dayBox.Controls.Add($lblHint); $dayBox.Controls.Add($btns)

$lblNext = New-Object Windows.Forms.Label; $lblNext.Text = 'Coming up'; $lblNext.Dock = 'Top'; $lblNext.Height = 28; $lblNext.Font = New-Object Drawing.Font($font, [Drawing.FontStyle]::Bold); $lblNext.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$lvNext = New-Object Windows.Forms.ListView; $lvNext.View = 'Details'; $lvNext.FullRowSelect = $true; $lvNext.Dock = 'Fill'
[void]$lvNext.Columns.Add('Day', 200); [void]$lvNext.Columns.Add('Chapters', 700)
$nextBox = New-Object Windows.Forms.Panel; $nextBox.Dock = 'Fill'
$nextBox.Controls.Add($lvNext); $nextBox.Controls.Add($lblNext)

$split = New-Object Windows.Forms.SplitContainer; $split.Dock = 'Fill'; $split.Orientation = 'Horizontal'
$split.Panel1.Controls.Add($dayBox); $split.Panel2.Controls.Add($nextBox)

$root.Controls.Add($split); $root.Controls.Add($lblProg); $root.Controls.Add($lblDay); $root.Controls.Add($bar)
$HostPanel.Controls.Add($root)
try { $split.SplitterDistance = [int]($HostPanel.Height * 0.55) } catch { }

# ------------------------------------------------------------------ showing it
$script:PlanNames = @()
function Get-CurPlan { $i = $cmbPlan.SelectedIndex; if ($i -ge 0 -and $i -lt $script:PlanNames.Count) { Get-Plan $script:PlanNames[$i] } else { $null } }
function Get-Sorted($rows) { @($rows | Sort-Object @{ e = { $_.d } }, @{ e = { Get-BookIndex $_.b } }, @{ e = { $_.c } }) }
# "Genesis 1-3, Exodus 1"
function Format-Chapters($rows) {
  $out = @(); $cur = $null
  foreach ($x in (Get-Sorted $rows)) {
    if ($cur -and $cur.b -eq $x.b -and $x.c -eq $cur.last + 1) { $cur.last = $x.c; continue }
    if ($cur) { $out += $cur }
    $cur = @{ b = $x.b; first = $x.c; last = $x.c }
  }
  if ($cur) { $out += $cur }
  (@($out | ForEach-Object { (Get-BookName $_.b) + ' ' + $(if ($_.first -eq $_.last) { $_.first } else { "$($_.first)-$($_.last)" }) }) -join ', ')
}

function Fill-Plans {
  $cmbPlan.Items.Clear(); $script:PlanNames = @()
  $sel = 0
  foreach ($p in @($script:Data.plans | Sort-Object { $_.start } -Descending)) {
    $label = '{0}  ({1} - {2})' -f $p.title, (Format-Day $p.start), (Format-Day $p.finish)
    if ($p.name -eq $script:Data.current) { $label = 'Now: ' + $label; $sel = $script:PlanNames.Count }
    [void]$cmbPlan.Items.Add($label); $script:PlanNames += $p.name
  }
  if ($cmbPlan.Items.Count) { $cmbPlan.SelectedIndex = $sel }
}

function Format-Read([string]$r) { if (-not $r) { return '' }; if ($r -eq (Get-Iso (Get-Date).Date)) { return 'Today' }; Format-Day $r }
function Add-Row($x, [string]$iso, [bool]$hist) {
  $it = New-Object Windows.Forms.ListViewItem(((Get-BookName $x.b) + ' ' + $x.c))
  $a = Find-Audio $x.b $x.c
  $v = Get-Verses $x.b $x.c
  [void]$it.SubItems.Add($(if ($v) { [string]$v } else { '' }))
  $late = (-not $hist) -and $x.d -lt $iso -and -not $x.r
  $early = (-not $hist) -and $x.d -gt $iso
  [void]$it.SubItems.Add((Format-Day $x.d) + $(if ($late) { '   (to catch up)' } else { '' }))
  [void]$it.SubItems.Add((Format-Read $x.r))
  [void]$it.SubItems.Add($(if ($a) { [IO.Path]::GetFileName($a) } else { 'not found' }))
  $it.Checked = [bool]$x.r; $it.Tag = $x
  if ($late) { $it.ForeColor = [Drawing.Color]::Firebrick }
  [void]$lvDay.Items.Add($it)
}
# History: everything read in this plan, the latest first
function Show-History {
  $p = Get-CurPlan; if (-not $p) { return }
  $script:Filling = $true
  try {
    $done = @($p.readings | Where-Object { $_.r } | Sort-Object @{ e = { $_.r }; Descending = $true }, @{ e = { Get-BookIndex $_.b }; Descending = $true }, @{ e = { $_.c }; Descending = $true })
    $lblDay.Text = "History  -  $($done.Count) chapter$(if ($done.Count -ne 1) { 's' }) read in this plan"
    $lvDay.BeginUpdate(); $lvDay.Items.Clear()
    foreach ($x in $done) { Add-Row $x '' $true }
    $lvDay.EndUpdate()
    $days = @($done | Group-Object r).Count
    $lblHint.Text = $(if ($days) { "$days day$(if ($days -ne 1) { 's' }) of reading.  Untick a chapter if it wasn't read." } else { '' })
    foreach ($c in @($btnDone, $btnMore, $btnLater, $btnPrev, $btnNext, $btnToday, $dtp)) { $c.Enabled = $false }
  } finally { $script:Filling = $false }
}
function Show-Day {
  $p = Get-CurPlan; if (-not $p) { return }
  if ($rbHist.Checked) { Show-History; return }
  foreach ($c in @($btnPrev, $btnNext, $btnToday, $dtp)) { $c.Enabled = $true }
  $iso = Get-Iso $script:Day
  $isNow = ($p.name -eq $script:Data.current)
  $script:Filling = $true
  try {
    $dtp.Value = $script:Day
    # the day's chapters: planned for it, or read on it (e.g. a chapter read early)
    $todays = @($p.readings | Where-Object { $_.d -eq $iso -or $_.r -eq $iso })
    # chapters planned for earlier days that haven't been read yet (only in the plan you're on now)
    $late = @(); if ($isNow) { $late = @($p.readings | Where-Object { $_.d -lt $iso -and -not $_.r }) }
    $lblDay.Text = $script:Day.ToString('dddd d MMMM yyyy') + '  -  ' + $(if ($todays.Count) { Format-Chapters $todays } else { 'nothing planned for this day' })
    # where the list is scrolled to now: the top chapter showing, and how far down it sits
    $anchor = $null; $anchorY = 0
    if ($script:KeepInView) { try { $t = $lvDay.TopItem; if ($t) { $anchor = $t.Tag; $anchorY = $t.Bounds.Top } } catch { } }
    $lvDay.BeginUpdate(); $lvDay.Items.Clear(); $lvDay.Groups.Clear()
    # 1.4: a window of days - the last $WinBack days (what you read) and the next $WinAhead (what's to read),
    # grouped under each day. Ticking a later chapter counts it as read today and the plan moves up.
    $lo = Get-Iso ($script:Day.AddDays(-$WinBack)); $hi = Get-Iso ($script:Day.AddDays($WinAhead))
    $show = @($p.readings | Where-Object { ($_.r -and $_.r -ge $lo -and $_.r -le $iso) -or ((-not $_.r) -and $_.d -ge $iso -and $_.d -le $hi) -or ($_.r -and $_.d -eq $iso) })
    $groups = @{}
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($x in @(Get-Sorted $late)) { $rows.Add($x) }
    foreach ($x in @(Get-Sorted $show)) { if (-not $rows.Contains($x)) { $rows.Add($x) } }
    $first = $null
    foreach ($x in $rows) {
      $key = $(if ($x.r) { $x.r } elseif ($x.d -lt $iso) { 'late' } else { $x.d })
      if (-not $groups.ContainsKey($key)) {
        $head = $(if ($key -eq 'late') { 'To catch up' } else {
          $dd = [datetime]::ParseExact($key, 'yyyy-MM-dd', $null); $rel = ($dd - (Get-Date).Date).Days
          $dd.ToString('dddd d MMMM') + $(if ($rel -eq 0) { '  -  today' } elseif ($rel -eq -1) { '  -  yesterday' } elseif ($rel -eq 1) { '  -  tomorrow' } else { '' }) })
        $groups[$key] = New-Object Windows.Forms.ListViewGroup($key, $head)
      }
    }
    foreach ($k in @($groups.Keys | Sort-Object { if ($_ -eq 'late') { '0' } else { $_ } })) { [void]$lvDay.Groups.Add($groups[$k]) }
    foreach ($x in $rows) {
      $key = $(if ($x.r) { $x.r } elseif ($x.d -lt $iso) { 'late' } else { $x.d })
      Add-Row $x $iso $false
      $it = $lvDay.Items[$lvDay.Items.Count - 1]; $it.Group = $groups[$key]
      if ($key -eq $iso -and -not $first) { $first = $it }
      if ($x.r) { $it.ForeColor = [Drawing.Color]::DimGray }
    }
    $keep = $null; $anc = $null
    if ($script:KeepInView) { foreach ($it in $lvDay.Items) { if ($it.Tag -eq $script:KeepInView) { $keep = $it }; if ($anchor -and $it.Tag -eq $anchor) { $anc = $it } } }
    $wasTick = [bool]$script:KeepInView
    $script:KeepInView = $null
    if ($keep) { $keep.Selected = $true; $keep.Focused = $true }
    elseif ($first) { $first.Selected = $true }
    elseif ($lvDay.Items.Count) { $lvDay.Items[0].Selected = $true }
    $lvDay.EndUpdate()
    if ($wasTick) {
      # after a tick: scroll back to exactly where you were
      if ($anc) { try { $dy = $anc.Bounds.Top - $anchorY; if ($dy) { [PrLvScroll]::By($lvDay.Handle, $dy) } } catch { } }
    } else {
      # a new day: show today's chapters
      $sel = @($lvDay.SelectedItems); if ($sel.Count) { $sel[0].EnsureVisible() }
    }
    $lvDay.Enabled = $true
    # coming up: the next 14 days that have reading
    $lvNext.BeginUpdate(); $lvNext.Items.Clear()
    $days = @($p.readings | Where-Object { $_.d -gt $hi } | Group-Object d | Sort-Object Name | Select-Object -First 14)
    foreach ($g in $days) {
      $it = New-Object Windows.Forms.ListViewItem((Format-Day $g.Name))
      [void]$it.SubItems.Add((Format-Chapters $g.Group)); $it.Tag = $g.Name
      [void]$lvNext.Items.Add($it)
    }
    $lvNext.EndUpdate()
    $lblNext.Text = $(if ($days.Count) { "Further on, after the next $WinAhead days  (double-click a day to go to it)" } else { 'Nothing more is planned after this day.' })
    # how it's going
    $all = $p.readings.Count; $read = @($p.readings | Where-Object { $_.r }).Count
    $due = @($p.readings | Where-Object { $_.d -le $iso }).Count
    $pct = $(if ($all) { [Math]::Round(100.0 * $read / $all) } else { 0 })
    $t = "Read $read of $all chapters ($pct%).   "
    if ($isNow) {
      $behind = @($p.readings | Where-Object { $_.d -lt $iso -and -not $_.r }).Count
      $ahead = @($p.readings | Where-Object { $_.d -gt $iso -and $_.r }).Count
      $t += $(if ($behind) { "$behind chapter$(if ($behind -ne 1) { 's' }) to catch up.   " } elseif ($ahead) { "$ahead chapter$(if ($ahead -ne 1) { 's' }) ahead of the plan.   " } else { "On schedule.   " })
      $t += "Planned to finish on " + (Format-Day $p.finish) + '.'
    } else {
      $t += "An earlier plan: " + (Format-Day $p.start) + ' to ' + (Format-Day $p.finish) + " (" + ((([datetime]::ParseExact($p.finish, 'yyyy-MM-dd', $null)) - ([datetime]::ParseExact($p.start, 'yyyy-MM-dd', $null))).Days + 1) + " days)."
    }
    $lblProg.Text = $t + $(if ($script:SyncText) { "`n" + $script:SyncText + '.   ' } else { "`n" }) + "Recordings: " + $(if ($script:Data.audioFolder -and (Test-Path -LiteralPath $script:Data.audioFolder)) { $script:Data.audioFolder } else { "the folder $($script:Data.audioFolder) can't be found - use 'Audio folder...'" })
    $btnDone.Enabled = $isNow -and $todays.Count; $btnReplan.Enabled = $isNow
    $nx = Get-NextChapter $p $iso
    $btnMore.Enabled = $isNow -and [bool]$nx
    $btnLater.Enabled = $isNow
    $btnMore.Text = $(if ($nx) { '+ Read ' + (Get-BookName $nx.b) + ' ' + $nx.c + ' too' } else { '+ Read the next chapter too' })
    # your rule: a short chapter goes with the next one
    $lblHint.Text = ''
    if ($script:Moved) { $lblHint.Text = "You read ahead, so the rest of the plan has moved $($script:Moved) day$(if ($script:Moved -ne 1) { 's' }) earlier - now finishing on $(Format-Day $p.finish)."; $script:Moved = 0 }
    $su = Get-ShortUnder
    if ($isNow -and $su -and $nx -and $todays.Count -and -not $lblHint.Text) {
      $tot = 0; foreach ($x in $todays) { $tot += Get-Verses $x.b $x.c }
      if ($tot -and $tot -lt $su) { $lblHint.Text = "The day's reading is only $tot verse$(if ($tot -ne 1) { 's' }) (under $su) - you could read $(Get-BookName $nx.b) $($nx.c) too ($((Get-Verses $nx.b $nx.c)) verses)." }
    }
  } finally { $script:Filling = $false }
}

# the first chapter after this day that hasn't been read yet
function Get-NextChapter($p, [string]$iso) {
  $n = @(Get-Sorted @($p.readings | Where-Object { -not $_.r -and $_.d -gt $iso }))
  if ($n.Count) { $n[0] } else { $null }
}
# After reading ahead, bring the rest of the plan forward so that tomorrow has the next chapter:
# every chapter not read yet, planned after today, moves earlier by the number of empty days in between.
function Close-Gap($p) {
  if (-not $p -or $p.name -ne $script:Data.current) { return }
  $today = (Get-Date).Date; $tom = Get-Iso ($today.AddDays(1))
  $future = @($p.readings | Where-Object { -not $_.r -and $_.d -ge $tom })
  if (-not $future.Count) { return }
  $first = ($future | ForEach-Object { $_.d } | Sort-Object)[0]
  $gap = ([datetime]::ParseExact($first, 'yyyy-MM-dd', $null) - $today.AddDays(1)).Days
  if ($gap -le 0) { return }
  foreach ($x in $future) { $x.d = Get-Iso ([datetime]::ParseExact($x.d, 'yyyy-MM-dd', $null).AddDays(-$gap)) }
  Update-PlanDates $p
  $script:Moved = $gap
}
# Put a chapter on a later day (e.g. it wasn't read after all): it goes to that day, and if that day
# already has reading, everything not read yet from that day on moves one day later to make room.
function Move-Later($p, $x, [string]$toIso) {
  $x.d = $toIso; $x.w = $null
  $busy = @($p.readings | Where-Object { $_ -ne $x -and -not $_.r -and $_.d -eq $toIso })
  if ($busy.Count) {
    foreach ($y in @($p.readings | Where-Object { $_ -ne $x -and -not $_.r -and $_.d -ge $toIso })) {
      $y.d = Get-Iso ([datetime]::ParseExact($y.d, 'yyyy-MM-dd', $null).AddDays(1))
    }
  }
  Update-PlanDates $p
}
# ------------------------------------------------------------------ what the buttons do
function Set-Read($x, [bool]$on) {
  if ($on) { if (-not $x.r) { $x.r = Get-Iso $(if ($script:Day -lt (Get-Date).Date) { $script:Day } else { (Get-Date).Date }) } } else { $x.r = $null }
}
# 1.4.1: only a tick you make with the mouse or the space bar counts. (Windows also sends "ticked" and
# "unticked" by itself when the list is redrawn - those used to be taken as your ticks.)
$script:UserTick = $false
$lvDay.Add_MouseDown({ param($s, $e) $h = $lvDay.HitTest($e.Location); $script:UserTick = ($h.Item -and $h.Location -eq 'StateImage') })
$lvDay.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Space') { $script:UserTick = $true } })
$lvDay.Add_ItemCheck({
  param($s, $e)
  $it = $lvDay.Items[$e.Index]; $x = $it.Tag
  $want = ($e.NewValue -eq 'Checked')
  if ($script:Filling -or -not $script:UserTick) { $e.NewValue = $(if ($x -and $x.r) { 'Checked' } else { 'Unchecked' }); return }
  $script:UserTick = $false
  $p = Get-CurPlan
  if (-not $p -or $p.name -ne $script:Data.current -or -not $x) { $e.NewValue = $(if ($x -and $x.r) { 'Checked' } else { 'Unchecked' }); return }
  Set-Read $x $want
  if ($want) { Close-Gap $p }
  elseif ($x.w) {
    # it was brought forward with "+ Read ... too" but wasn't read after all: back to the next day
    $base = $(if ($x.d -gt (Get-Iso (Get-Date).Date)) { [datetime]::ParseExact($x.d, 'yyyy-MM-dd', $null) } else { (Get-Date).Date })
    Move-Later $p $x (Get-Iso ($base.AddDays(1)))
  }
  elseif ($x.d -gt (Get-Iso (Get-Date).Date)) {
    # read early by ticking, but not after all: back on its planned day, the rest moving on a day if needed
    Move-Later $p $x $x.d
  }
  try { Save-Data } catch { [void][Windows.Forms.MessageBox]::Show($HostForm, "Couldn't save your reading: $($_.Exception.Message)", 'Bible Reading') }
  # redraw once the click has finished, keeping this chapter in view
  $script:KeepInView = $x
  [void]$lvDay.BeginInvoke([Windows.Forms.MethodInvoker]{ Show-Day })
})
$btnDone.Add_Click({
  $p = Get-CurPlan; if (-not $p) { return }
  $iso = Get-Iso $script:Day
  foreach ($x in @($p.readings | Where-Object { $_.d -eq $iso })) { Set-Read $x $true }
  Close-Gap $p
  Save-Data; Show-Day
})
# read the next chapter as well: it moves to this day (ticked, if this day isn't in the future)
$btnMore.Add_Click({
  $p = Get-CurPlan; if (-not $p) { return }
  $iso = Get-Iso $script:Day
  $nx = Get-NextChapter $p $iso; if (-not $nx) { return }
  $nx.w = $nx.d; $nx.d = $iso
  if ($script:Day -le (Get-Date).Date) { $nx.r = $iso }
  Close-Gap $p
  Save-Data; Show-Day
})
# not read on this day after all: the chosen chapter(s) go to the next day, and the rest of the plan moves on
$btnLater.Add_Click({
  $p = Get-CurPlan; if (-not $p -or $p.name -ne $script:Data.current) { return }
  $sel = @($lvDay.SelectedItems | ForEach-Object { $_.Tag } | Where-Object { -not $_.r })
  if (-not $sel.Count) { [void][Windows.Forms.MessageBox]::Show($HostForm, 'Select a chapter that is not ticked as read.', 'Move to the next day'); return }
  $base = $(if ($script:Day -gt (Get-Date).Date) { $script:Day } else { (Get-Date).Date })
  $to = Get-Iso ($base.AddDays(1))
  # last one first, so they keep their order
  $ordered = @(Get-Sorted $sel); [array]::Reverse($ordered)
  foreach ($x in $ordered) { Move-Later $p $x $to }
  Save-Data; Show-Day
})
$btnPlay.Add_Click({ if ($lvDay.SelectedItems.Count) { Start-Audio @($lvDay.SelectedItems | ForEach-Object { $_.Tag }) } })
$lvDay.Add_DoubleClick({ if ($lvDay.SelectedItems.Count) { Start-Audio @($lvDay.SelectedItems[0].Tag) } })
$btnPlayAll.Add_Click({
  $p = Get-CurPlan; if (-not $p) { return }
  $iso = Get-Iso $script:Day
  $rows = @(Get-Sorted @($p.readings | Where-Object { $_.d -eq $iso }))
  if (-not $rows.Count) { $rows = @($lvDay.Items | ForEach-Object { $_.Tag }) }
  if ($rows.Count) { Start-Audio $rows }
})
$btnFolder.Add_Click({
  $d = New-Object Windows.Forms.FolderBrowserDialog
  $d.Description = 'The folder with the 66 books of recordings (01. Genesis, 02. Exodus ...)'
  if ($script:Data.audioFolder -and (Test-Path -LiteralPath $script:Data.audioFolder)) { $d.SelectedPath = $script:Data.audioFolder }
  if ($d.ShowDialog($HostForm) -eq 'OK') { $script:Data.audioFolder = $d.SelectedPath; $script:AudioCache = @{}; Save-Data; Show-Day }
})
$btnOpenDir.Add_Click({
  $x = $(if ($lvDay.SelectedItems.Count) { $lvDay.SelectedItems[0].Tag } else { $null })
  $f = $(if ($x) { Get-BookFolder $x.b } else { $null })
  if (-not $f) { $f = $script:Data.audioFolder }
  if ($f -and (Test-Path -LiteralPath $f)) { Start-Process explorer.exe -ArgumentList ('"' + $f + '"') }
})
# Re-plan the chapters not read yet, from this day: either one day's reading each day (short chapters
# put together, as you read them), or spread evenly up to a finish date.
function Get-DayGroups($left, [int]$su) {
  $groups = New-Object 'System.Collections.Generic.List[object]'
  $i = 0
  while ($i -lt $left.Count) {
    $g = @($left[$i]); $tot = Get-Verses $left[$i].b $left[$i].c; $i++
    while ($su -and $tot -lt $su -and $i -lt $left.Count) { $g += $left[$i]; $tot += Get-Verses $left[$i].b $left[$i].c; $i++ }
    $groups.Add($g)
  }
  ,$groups
}
$btnReplan.Add_Click({
  $p = Get-CurPlan; if (-not $p) { return }
  $from = $script:Day
  $left = @(Get-Sorted @($p.readings | Where-Object { -not $_.r }))
  if (-not $left.Count) { return }
  $fin = [datetime]::ParseExact($p.finish, 'yyyy-MM-dd', $null); if ($fin -lt $from) { $fin = $from }
  $d = New-Object Windows.Forms.Form; $d.Text = 'Re-plan the rest'; $d.Font = $HostForm.Font; $d.StartPosition = 'CenterParent'
  $d.FormBorderStyle = 'FixedDialog'; $d.MaximizeBox = $false; $d.MinimizeBox = $false; $d.ClientSize = New-Object Drawing.Size(620, 300)
  $l = New-Object Windows.Forms.Label; $l.Location = New-Object Drawing.Point(16, 14); $l.Size = New-Object Drawing.Size(590, 40)
  $l.Text = "$($left.Count) chapters aren't read yet. Plan them from $($from.ToString('dddd d MMMM yyyy')):"
  $r1 = New-Object Windows.Forms.RadioButton; $r1.Location = New-Object Drawing.Point(18, 60); $r1.AutoSize = $true; $r1.Checked = $true
  $r1.Text = 'One day''s reading each day'
  $chk = New-Object Windows.Forms.CheckBox; $chk.Location = New-Object Drawing.Point(40, 92); $chk.AutoSize = $true; $chk.Text = 'Put a chapter with the next one when it has fewer than'
  $num = New-Object Windows.Forms.NumericUpDown; $num.Location = New-Object Drawing.Point(430, 90); $num.Width = 60; $num.Minimum = 1; $num.Maximum = 200
  $su0 = Get-ShortUnder; $chk.Checked = [bool]$su0; $num.Value = $(if ($su0) { $su0 } else { 20 })
  $lv = New-Object Windows.Forms.Label; $lv.Location = New-Object Drawing.Point(496, 93); $lv.AutoSize = $true; $lv.Text = 'verses'
  $r2 = New-Object Windows.Forms.RadioButton; $r2.Location = New-Object Drawing.Point(18, 136); $r2.AutoSize = $true; $r2.Text = 'Spread them evenly up to'
  $dt = New-Object Windows.Forms.DateTimePicker; $dt.Location = New-Object Drawing.Point(250, 133); $dt.Width = 230; $dt.Format = 'Long'; $dt.Value = $fin
  $res = New-Object Windows.Forms.Label; $res.Location = New-Object Drawing.Point(16, 180); $res.Size = New-Object Drawing.Size(590, 60); $res.ForeColor = [Drawing.Color]::FromArgb(47, 93, 80)
  $ok = New-Object Windows.Forms.Button; $ok.Text = 'Re-plan'; $ok.Location = New-Object Drawing.Point(400, 250); $ok.Size = New-Object Drawing.Size(100, 32); $ok.DialogResult = 'OK'
  $no = New-Object Windows.Forms.Button; $no.Text = 'Cancel'; $no.Location = New-Object Drawing.Point(508, 250); $no.Size = New-Object Drawing.Size(100, 32); $no.DialogResult = 'Cancel'
  $d.AcceptButton = $ok; $d.CancelButton = $no
  $d.Controls.AddRange(@($l, $r1, $chk, $num, $lv, $r2, $dt, $res, $ok, $no))
  # (the dialog's own events can't see this click's variables, so they're kept in $script:RP)
  $script:RP = @{ r1 = $r1; r2 = $r2; chk = $chk; num = $num; dt = $dt; res = $res; left = $left; from = $from }
  $show = {
    $q = $script:RP
    if ($q.r1.Checked) {
      $su = $(if ($q.chk.Checked) { [int]$q.num.Value } else { 0 })
      $g = Get-DayGroups $q.left $su
      $q.res.Text = "$($g.Count) days of reading - you'd finish on $($q.from.AddDays($g.Count - 1).ToString('dddd d MMMM yyyy'))."
    } else {
      $days = ($q.dt.Value.Date - $q.from).Days + 1
      $q.res.Text = $(if ($days -lt 1) { 'Pick a day after the one you are re-planning from.' } else { "About $([Math]::Round($q.left.Count / [double]$days, 1)) chapters a day for $days days." })
    }
    $q.chk.Enabled = $q.r1.Checked; $q.num.Enabled = $q.r1.Checked; $q.dt.Enabled = $q.r2.Checked
  }
  foreach ($c in @($r1, $r2, $chk)) { $c.Add_CheckedChanged($show) }; $num.Add_ValueChanged($show); $dt.Add_ValueChanged($show)
  & $show
  if ($d.ShowDialog($HostForm) -ne 'OK') { return }
  if ($r1.Checked) {
    $su = $(if ($chk.Checked) { [int]$num.Value } else { 0 }); $script:Data | Add-Member -NotePropertyName shortUnder -NotePropertyValue $su -Force
    $g = Get-DayGroups $left $su
    for ($i = 0; $i -lt $g.Count; $i++) { foreach ($x in $g[$i]) { $x.d = Get-Iso ($from.AddDays($i)) } }
  } else {
    $days = ($dt.Value.Date - $from).Days + 1; if ($days -lt 1) { return }
    for ($i = 0; $i -lt $left.Count; $i++) { $left[$i].d = Get-Iso ($from.AddDays([Math]::Floor($i * $days / [double]$left.Count))) }
  }
  Update-PlanDates $p
  Save-Data; Fill-Plans; Show-Day
})
$btnPrev.Add_Click({ $script:Day = $script:Day.AddDays(-1); Show-Day })
$btnNext.Add_Click({ $script:Day = $script:Day.AddDays(1); Show-Day })
$btnToday.Add_Click({ $script:Day = (Get-Date).Date; Show-Day })
$dtp.Add_ValueChanged({ if ($script:Filling) { return }; $script:Day = $dtp.Value.Date; Show-Day })
$lvNext.Add_DoubleClick({ if ($lvNext.SelectedItems.Count) { $script:Day = [datetime]::ParseExact([string]$lvNext.SelectedItems[0].Tag, 'yyyy-MM-dd', $null); Show-Day } })
$rbDay.Add_CheckedChanged({ if ($rbDay.Checked) { Show-Day } })
$rbHist.Add_CheckedChanged({ if ($rbHist.Checked) { Show-Day } })
$cmbPlan.Add_SelectedIndexChanged({
  if ($script:Filling) { return }
  $p = Get-CurPlan
  # looking at an earlier plan: start at its last day
  if ($p -and $p.name -ne $script:Data.current) { $script:Day = [datetime]::ParseExact($p.finish, 'yyyy-MM-dd', $null) } else { $script:Day = (Get-Date).Date }
  Show-Day
})

if (-not $script:Data) {
  $lblDay.Text = "Your reading plan wasn't found."
  $lblProg.Text = "Expected it in: $DataFile"
  foreach ($c in @($btnPlay, $btnPlayAll, $btnDone, $btnMore, $btnLater, $btnReplan, $btnFolder, $btnOpenDir, $btnPrev, $btnNext, $btnToday, $dtp, $cmbPlan, $rbDay, $rbHist)) { $c.Enabled = $false }
} else {
  # 1.4.1: put right what the list redraw did on 24 December 2026 - chapters from earlier days were stamped
  # "read today", and 2 Timothy 3 (brought forward, then unticked) stayed on that day
  try {
    if (-not $script:Data.fixed141) {
      $cp = Get-Plan $script:Data.current; $n = 0
      if ($cp) {
        foreach ($x in $cp.readings) { if ($x.r -eq '2026-12-24' -and $x.d -lt '2026-12-24') { $x.r = $x.d; $n++ } }
        $t3 = @($cp.readings | Where-Object { $_.b -eq '2Timothy' -and $_.c -eq 3 -and -not $_.r -and $_.d -eq '2026-12-24' })
        if ($t3.Count -and (Get-Date).Date -le [datetime]'2026-12-25') { Move-Later $cp $t3[0] '2026-12-25'; $n++ }
      }
      $script:Data | Add-Member -NotePropertyName fixed141 -NotePropertyValue $true -Force
      if ($n) { Save-Data }
    }
  } catch { }
  # if you read ahead last time, make sure tomorrow has the next chapter
  try { $cp = Get-Plan $script:Data.current; $script:Moved = 0; Close-Gap $cp; if ($script:Moved) { Save-Data } } catch { }
  Reset-Snap
  # sync a few seconds after a change, and when the tab opens
  $script:SyncTimer = New-Object Windows.Forms.Timer; $script:SyncTimer.Interval = 4000
  $script:SyncTimer.Add_Tick({ $script:SyncTimer.Stop(); if (Sync-Reading -Quiet) { $script:Filling = $true; Fill-Plans; $script:Filling = $false }; Show-Day })
  $first = New-Object Windows.Forms.Timer; $first.Interval = 1500
  $first.Add_Tick({ $this.Stop(); if (Sync-Reading -Quiet) { $script:Filling = $true; Fill-Plans; $script:Filling = $false }; Show-Day })
  $first.Start()
  $btnSync.Add_Click({ if (Sync-Reading) { $script:Filling = $true; Fill-Plans; $script:Filling = $false }; Show-Day })
  $btnSyncSet.Add_Click({ $r = Show-SyncSettings $HostForm; if ($r -eq 'on') { if (Sync-Reading) { $script:Filling = $true; Fill-Plans; $script:Filling = $false } } elseif ($r -eq 'off') { $script:SyncText = 'Sync is off.' }; Show-Day })
  $script:Filling = $true; Fill-Plans; $script:Filling = $false
  Show-Day
}

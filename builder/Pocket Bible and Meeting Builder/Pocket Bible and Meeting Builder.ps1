<#
  Pocket Bible & Meeting Builder
  One window for both of your programs:
    - Reader books            = Pocket Bible Reader Builder
    - Meetings & Watchtower   = Meeting Workbook & Watchtower Builder
  A switch at the top flips between them.

  Both programs are loaded from where they are installed, so updates to either one show up
  here by themselves, and each still works on its own (your nightly build and "watch for
  changes" carry on using Pocket Bible Reader Builder directly). Each is loaded as its own
  sealed-off part, so their settings and routines never mix.
#>
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Open)

$ErrorActionPreference = 'Stop'
$HostVersion = '1.5'
$HostName = 'Pocket Bible & Meeting Builder'
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()

$Progs = Join-Path $env:LOCALAPPDATA 'Programs'
$PbrFile = Join-Path $Progs 'Pocket Bible Reader Builder\Pocket Bible Reader Builder.ps1'
$MwbFile = Join-Path $Progs 'Meeting Workbook and Watchtower Builder\Meeting Workbook and Watchtower Builder.ps1'
$HostDir = Join-Path $env:APPDATA 'Pocket Bible and Meeting Builder'
$HostState = Join-Path $HostDir 'last half.txt'

# ---------------------------------------------------------------- the window
$form = New-Object Windows.Forms.Form
$UiFont = New-Object Drawing.Font('Segoe UI', 10)
$form.Font = $UiFont
$form.AutoScaleMode = 'Dpi'

$top = New-Object Windows.Forms.Panel
$top.Dock = 'Top'; $top.Height = 50; $top.BackColor = [Drawing.Color]::FromArgb(52, 64, 92)
$top.Padding = New-Object Windows.Forms.Padding(10, 8, 10, 6)
function New-Switch([string]$text, [int]$x) {
  $r = New-Object Windows.Forms.RadioButton
  $r.Appearance = 'Button'; $r.Text = $text; $r.TextAlign = 'MiddleCenter'
  $r.Size = New-Object Drawing.Size(250, 36); $r.Location = New-Object Drawing.Point($x, 7)
  $r.FlatStyle = 'Flat'; $r.FlatAppearance.BorderSize = 0
  $r.FlatAppearance.CheckedBackColor = [Drawing.Color]::FromArgb(238, 236, 225)
  $r.BackColor = [Drawing.Color]::FromArgb(70, 84, 118); $r.ForeColor = [Drawing.Color]::White
  $r.Font = New-Object Drawing.Font('Segoe UI Semibold', 11)
  $r.Cursor = 'Hand'
  $top.Controls.Add($r)
  $r
}
$swReader = New-Switch 'Reader books' 10
$swMeet = New-Switch 'Meetings && Watchtower' 268
$swBible = New-Switch 'Bible Reading' 526
# 1.3: load updates without closing the program yourself - it opens again, on the same tab
$btnUpd = New-Object Windows.Forms.Button
$btnUpd.Text = 'Load updates'; $btnUpd.Size = New-Object Drawing.Size(150, 36); $btnUpd.Anchor = 'Top, Right'
$btnUpd.FlatStyle = 'Flat'; $btnUpd.FlatAppearance.BorderSize = 1; $btnUpd.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(120, 134, 168)
$btnUpd.BackColor = [Drawing.Color]::FromArgb(70, 84, 118); $btnUpd.ForeColor = [Drawing.Color]::White; $btnUpd.Cursor = 'Hand'
$btnUpd.Font = New-Object Drawing.Font('Segoe UI', 10)
$top.Controls.Add($btnUpd)
$top.Add_Resize({ $btnUpd.Location = New-Object Drawing.Point(($top.ClientSize.Width - $btnUpd.Width - 10), 7) })
# 1.5: updates come from the internet - the newest program files are published with the Pocket Bible Reader
# (hullsquashboy.github.io/pocket-reader/builder). Only files that differ from yours are downloaded, each one
# checked against the list before it replaces yours; the replaced files are kept in "Previous versions".
$UpdBase = 'https://hullsquashboy.github.io/pocket-reader/builder/'
function Get-UpdateList {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  $r = Invoke-WebRequest -UseBasicParsing -Uri ($UpdBase + 'manifest.json?' + [DateTime]::UtcNow.Ticks) -TimeoutSec 20
  $m = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray()) | ConvertFrom-Json
  $need = @()
  foreach ($f in @($m.files)) {
    $local = Join-Path (Join-Path $Progs $f.folder) $f.name
    $h = ''; if (Test-Path -LiteralPath $local) { $h = (Get-FileHash -LiteralPath $local -Algorithm SHA256).Hash }
    if ($h -ne ([string]$f.sha256).ToUpper()) { $need += $f }
  }
  @{ manifest = $m; need = $need }
}
function Install-Updates($files) {
  $keep = Join-Path $HostDir ('Previous versions\' + (Get-Date -Format 'yyyy-MM-dd HHmm'))
  $got = @()
  foreach ($f in $files) {
    $url = $UpdBase + [Uri]::EscapeDataString($f.folder) + '/' + [Uri]::EscapeDataString($f.name) + '?' + $f.sha256
    $r = Invoke-WebRequest -UseBasicParsing -Uri $url -TimeoutSec 60
    $bytes = $r.RawContentStream.ToArray()
    $sha = [Security.Cryptography.SHA256]::Create(); $h = ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '')
    if ($h -ne ([string]$f.sha256).ToUpper()) { throw "The download of $($f.name) didn't match - nothing was changed. Try again in a few minutes." }
    $got += , @($f, $bytes)
  }
  # everything downloaded and checked: now put the files in place
  foreach ($g in $got) {
    $f = $g[0]; $dir = Join-Path $Progs $f.folder; $to = Join-Path $dir $f.name
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
    if (Test-Path -LiteralPath $to) { $kd = Join-Path $keep $f.folder; if (-not (Test-Path -LiteralPath $kd)) { [void](New-Item -ItemType Directory -Path $kd -Force) }; Copy-Item -LiteralPath $to -Destination $kd -Force }
    [IO.File]::WriteAllBytes($to, $g[1])
  }
  $got.Count
}
$script:UpdReady = $null
$btnUpd.Add_Click({
  # don't stop a build that is running
  $busy = $false
  foreach ($m in @($script:readerMod, $script:meetMod)) { if ($m) { try { if (& $m { [bool]$script:busy }) { $busy = $true } } catch { } } }
  if ($busy) { [void][Windows.Forms.MessageBox]::Show($form, 'A build is running - load the updates when it has finished.', $HostName, 'OK', 'Information'); return }
  $form.Cursor = 'WaitCursor'
  try {
    $u = Get-UpdateList
    if ($u.need.Count) {
      $names = ($u.need | ForEach-Object { $_.name } | Select-Object -Unique) -join "`n  "
      $v = $u.manifest.versions
      $q = "New versions are ready:`n  $names`n`n" + $(if ($v) { "Reader Builder $($v.reader), Meeting Builder $($v.meeting), Bible Reading $($v.bible), this window $($v.host)`n`n" } else { '' }) + "Install them and open again?"
      if ([Windows.Forms.MessageBox]::Show($form, $q, $HostName, 'OKCancel', 'Question') -ne 'OK') { return }
      [void](Install-Updates $u.need)
    } elseif ([Windows.Forms.MessageBox]::Show($form, "You have the newest versions.`n`nOpen again anyway (to load anything installed since you opened it)?", $HostName, 'YesNo', 'Question') -ne 'Yes') { return }
  } catch {
    $form.Cursor = 'Default'
    if ([Windows.Forms.MessageBox]::Show($form, "Couldn't check for updates: $($_.Exception.Message)`n`nOpen again anyway (to load anything already installed)?", $HostName, 'YesNo', 'Warning') -ne 'Yes') { return }
  } finally { $form.Cursor = 'Default' }
  # (it starts again once this window has closed and sent its settings)
  $script:Relaunch = Join-Path $PSScriptRoot 'Pocket Bible and Meeting Builder.cmd'
  $form.Close()
})
# a few seconds after opening, see whether there are updates, and say so on the button
$updTimer = New-Object Windows.Forms.Timer; $updTimer.Interval = 4000
$updTimer.Add_Tick({
  $updTimer.Stop()
  try { $u = Get-UpdateList; if ($u.need.Count) { $btnUpd.Text = 'Updates ready'; $btnUpd.BackColor = [Drawing.Color]::FromArgb(201, 106, 22) } } catch { }
})
$updTimer.Start()

$body = New-Object Windows.Forms.Panel
$body.Dock = 'Fill'
$pReader = New-Object Windows.Forms.Panel; $pReader.Dock = 'Fill'
$pMeet = New-Object Windows.Forms.Panel; $pMeet.Dock = 'Fill'
$pBible = New-Object Windows.Forms.Panel; $pBible.Dock = 'Fill'
$body.Controls.Add($pReader); $body.Controls.Add($pMeet); $body.Controls.Add($pBible)
$form.Controls.Add($body); $form.Controls.Add($top)

function Show-Half([string]$which) {
  $panel = $(if ($which -eq 'meet') { $pMeet } elseif ($which -eq 'bible') { $pBible } else { $pReader })
  $panel.BringToFront()
  foreach ($s in @($swReader, $swMeet, $swBible)) { $s.ForeColor = [Drawing.Color]::White }
  $sw = $(if ($which -eq 'meet') { $swMeet } elseif ($which -eq 'bible') { $swBible } else { $swReader })
  $sw.Checked = $true; $sw.ForeColor = [Drawing.Color]::Black
  # 1.1: the title shows the version of the half you're looking at, and of the other one
  try { $form.Text = Get-HostTitle $which } catch { }
  try {
    if (-not (Test-Path -LiteralPath $HostDir)) { [void](New-Item -ItemType Directory -Path $HostDir) }
    [IO.File]::WriteAllText($HostState, $which)
  } catch { }
}
# 1.1: each half's own version, read from the program as it is loaded (so it is always the installed one)
function Get-HalfVersion($mod) { if (-not $mod) { return '' }; try { [string](& $mod { $AppVersion }) } catch { '' } }
function Get-HostTitle([string]$which) {
  $r = Get-HalfVersion $script:readerMod; $m = Get-HalfVersion $script:meetMod
  $parts = @()
  if ($which -eq 'bible') { $v = Get-HalfVersion $script:bibleMod; return "$HostName $HostVersion   -   Bible Reading $v" }
  if ($which -eq 'meet') { if ($m) { $parts += "Meeting Workbook & Watchtower Builder $m" }; if ($r) { $parts += "Reader Builder $r" } }
  else { if ($r) { $parts += "Pocket Bible Reader Builder $r" }; if ($m) { $parts += "Meeting Builder $m" } }
  "$HostName $HostVersion" + $(if ($parts.Count) { '   -   ' + ($parts -join '   |   ') } else { '' })
}
$swReader.Add_Click({ Show-Half 'reader' })
$swMeet.Add_Click({ Show-Half 'meet' })
$swBible.Add_Click({ Show-Half 'bible' })

# A half that can't be loaded shows why, with a button to open that program on its own.
function Show-LoadProblem($panel, [string]$name, [string]$file, [string]$why) {
  $panel.Controls.Clear()
  $l = New-Object Windows.Forms.Label
  $l.Dock = 'Top'; $l.Height = 130; $l.Padding = New-Object Windows.Forms.Padding(20)
  $l.Text = "$name could not be shown here.`n`n$why"
  $panel.Controls.Add($l)
  if ($file -and (Test-Path -LiteralPath $file)) {
    $b = New-Object Windows.Forms.Button
    $b.Text = "Open $name on its own"; $b.AutoSize = $true; $b.Location = New-Object Drawing.Point(20, 140)
    $f = $file
    $b.Add_Click({ Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + $f + '"')) -WindowStyle Hidden }.GetNewClosure())
    $panel.Controls.Add($b); $b.BringToFront()
  }
}

# ------------------------------------------------- loading a program into a half
# The program's own file is read and lightly adapted so that it builds its window
# into this one instead of opening its own:
#   $form = New-Object Windows.Forms.Form  ->  $form = $HostForm   (dialogs still belong to this window)
#   $form.Controls.Add($vsplit)            ->  $HostPanel.Controls.Add($vsplit)
#   [void]$form.ShowDialog()               ->  (left out - this window is shown once, below)
#   $PSScriptRoot / $PSCommandPath         ->  the program's own folder / file
# If a future version of a program no longer has one of these lines, that half says so and
# offers to open the program on its own instead.
function Import-Half([string]$file, $panel, [string]$name, [string]$paramLine, $hooks) {
  if (-not (Test-Path -LiteralPath $file)) { throw "It is not installed (looked for $file)." }
  $code = [IO.File]::ReadAllText($file)
  $need = @(
    @($paramLine, 'param($HostForm, $HostPanel, $HostFile, $HostHooks, $BuildAll = $false, $Watch = $false, [string[]]$Open = @())'),
    @('$form = New-Object Windows.Forms.Form', '$form = $HostForm'),
    @('$form.Controls.Add($vsplit)', '$HostPanel.Controls.Add($vsplit)'),
    @('[void]$form.ShowDialog()', '')
  )
  foreach ($pair in $need) {
    $i = $code.IndexOf($pair[0])
    if ($i -lt 0) { throw "This version of $name doesn't have the line: $($pair[0])" }
    $code = $code.Substring(0, $i) + $pair[1] + $code.Substring($i + $pair[0].Length)
  }
  $code = $code.Replace('$PSScriptRoot', '$HostRoot').Replace('$PSCommandPath', '$HostFile')
  # file drops only go to the half that is showing
  $code = $code.Replace('$form.Add_DragDrop({', '$form.Add_DragDrop({ if ($HostPanel.Parent.Controls.GetChildIndex($HostPanel) -ne 0) { return }; ')
  $code = $code + "`r`nExport-ModuleMember -Function @() -Variable @()`r`n"
  $prefix = '$HostRoot = Split-Path -Parent $HostFile' + "`r`n"
  # put $HostRoot right after the param line
  $p = $code.IndexOf('param($HostForm')
  $e = $code.IndexOf("`n", $p)
  $code = $code.Substring(0, $e + 1) + $prefix + $code.Substring($e + 1)
  $sb = [scriptblock]::Create($code)
  New-Module -Name ($name -replace '[^A-Za-z]', '') -ScriptBlock $sb -ArgumentList @($form, $panel, $file, $hooks)
}

# 1.4: keep the book list and Meeting Builder settings in step with your other devices (GitHub) - before the
# two halves read them, and again when the window closes
$script:SyncNote = ''
$syncLib = Join-Path $PSScriptRoot 'Pocket Sync.ps1'
if (Test-Path -LiteralPath $syncLib) {
  . $syncLib
  try { Sync-Settings 'start' } catch { $script:SyncNote = "Couldn't sync the settings: " + $_.Exception.Message }
}

# Hook for the Meetings half: "Rebuild reader" runs the Reader half's own build here.
$script:readerMod = $null
$hooks = @{
  BuildReader = {
    if (-not $script:readerMod) { return $false }
    Show-Half 'reader'
    & $script:readerMod {
      if ($script:busy) { Write-Log 'A build is already running - the reader book will include the new pages next time.' 'DarkOrange'; return }
      if ($script:Data.books.Count) { Run-Builds @($script:Data.books) }
    }
    return $true
  }
}

try {
  $script:readerMod = Import-Half $PbrFile $pReader 'Pocket Bible Reader Builder' 'param([switch]$BuildAll, [switch]$Watch, [Parameter(ValueFromRemainingArguments = $true)][string[]]$Open)' $null
} catch {
  Show-LoadProblem $pReader 'Pocket Bible Reader Builder' $PbrFile $_.Exception.Message
}
try {
  $script:meetMod = Import-Half $MwbFile $pMeet 'Meeting Workbook & Watchtower Builder' 'param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Open)' $hooks
} catch {
  Show-LoadProblem $pMeet 'Meeting Workbook & Watchtower Builder' $MwbFile $_.Exception.Message
}

# 1.2: Bible Reading - kept beside this program (Bible Reading.ps1); its reading plan is in
# %APPDATA%\Pocket Bible and Meeting Builder\Bible reading.json (the first time, the copy made from your
# spreadsheet is taken from this folder)
$script:bibleMod = $null
try {
  $bf = Join-Path $PSScriptRoot 'Bible Reading.ps1'
  if (-not (Test-Path -LiteralPath $bf)) { throw "It is not installed (looked for $bf)." }
  $bj = Join-Path $HostDir 'Bible reading.json'; $seed = Join-Path $PSScriptRoot 'Bible reading from spreadsheet.json'
  if (-not (Test-Path -LiteralPath $bj) -and (Test-Path -LiteralPath $seed)) {
    if (-not (Test-Path -LiteralPath $HostDir)) { [void](New-Item -ItemType Directory -Path $HostDir) }
    Copy-Item -LiteralPath $seed -Destination $bj
  }
  $bcode = [IO.File]::ReadAllText($bf) + "`r`nExport-ModuleMember -Function @() -Variable @()`r`n"
  $script:bibleMod = New-Module -Name 'BibleReading' -ScriptBlock ([scriptblock]::Create($bcode)) -ArgumentList @($form, $pBible)
} catch {
  Show-LoadProblem $pBible 'Bible Reading' $null $_.Exception.Message
}

# the window's own look, set after both halves (each sets its own title and size)
$form.Text = "$HostName $HostVersion"
$ico = Join-Path $PSScriptRoot 'Pocket Bible and Meeting Builder.ico'
if (Test-Path -LiteralPath $ico) { try { $form.Icon = New-Object Drawing.Icon($ico) } catch { } }
$form.Size = New-Object Drawing.Size(1180, 800)
$form.MinimumSize = New-Object Drawing.Size(900, 640)
$form.StartPosition = 'CenterScreen'

$last = 'reader'
try { if (Test-Path -LiteralPath $HostState) { $last = ([IO.File]::ReadAllText($HostState)).Trim() } } catch { }
Show-Half $(if ($last -eq 'meet') { 'meet' } elseif ($last -eq 'bible') { 'bible' } else { 'reader' })
$form.Add_FormClosed({
  if (Get-Command Sync-Settings -ErrorAction SilentlyContinue) { try { Sync-Settings 'close' } catch { } }
  if ($script:Relaunch) {
    if (Test-Path -LiteralPath $script:Relaunch) { Start-Process -FilePath $script:Relaunch -WindowStyle Hidden }
    else { Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + $PSCommandPath + '"')) -WindowStyle Hidden }
  }
})
[void]$form.ShowDialog()

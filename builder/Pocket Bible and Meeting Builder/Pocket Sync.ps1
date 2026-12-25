# Pocket Sync - keeps Pocket Bible & Meeting Builder's data in step on all your devices, through the same
# private GitHub repository that the Pocket Bible Reader uses for your highlights.
#   sync.json (in %APPDATA%\Pocket Bible and Meeting Builder) holds the repository and the access key;
#   the key is locked to your Windows account on this computer (it can't be read on another computer).
# Used by Pocket Bible and Meeting Builder.ps1 (settings) and Bible Reading.ps1 (your reading).

$SyncDir = Join-Path $env:APPDATA 'Pocket Bible and Meeting Builder'
$SyncCfgFile = Join-Path $SyncDir 'sync.json'

function Get-SyncCfg {
  if (-not (Test-Path -LiteralPath $SyncCfgFile)) { return $null }
  try {
    $j = [IO.File]::ReadAllText($SyncCfgFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
    if (-not $j.repo -or -not $j.key) { return $null }
    $sec = ConvertTo-SecureString ([string]$j.key)
    $tok = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec))
    if (-not $tok) { return $null }
    @{ repo = [string]$j.repo; token = $tok; device = $(if ($j.device) { [string]$j.device } else { $env:COMPUTERNAME }) }
  } catch { $null }
}
function Set-SyncCfg([string]$repo, [string]$token) {
  if (-not (Test-Path -LiteralPath $SyncDir)) { [void](New-Item -ItemType Directory -Path $SyncDir) }
  $repo = ($repo.Trim() -replace '^https?://github\.com/', '' -replace '\.git$', '').Trim('/')
  if (-not $repo) { if (Test-Path -LiteralPath $SyncCfgFile) { Remove-Item -LiteralPath $SyncCfgFile -Force }; return }
  $key = ''
  if ($token) { $key = ConvertTo-SecureString $token.Trim() -AsPlainText -Force | ConvertFrom-SecureString }
  elseif (Test-Path -LiteralPath $SyncCfgFile) { try { $key = [string](([IO.File]::ReadAllText($SyncCfgFile) | ConvertFrom-Json).key) } catch { } }
  $o = [ordered]@{ repo = $repo; key = $key; device = $env:COMPUTERNAME }
  [IO.File]::WriteAllText($SyncCfgFile, ($o | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
}

function Invoke-Gh($cfg, [string]$method, [string]$path, $body, [switch]$raw) {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  $h = @{ Authorization = 'Bearer ' + $cfg.token; 'User-Agent' = 'Pocket-Bible-and-Meeting-Builder'; 'X-GitHub-Api-Version' = '2022-11-28'
          Accept = $(if ($raw) { 'application/vnd.github.raw' } else { 'application/vnd.github+json' }) }
  $base = $(if ($env:PR_GH_BASE) { $env:PR_GH_BASE } else { "https://api.github.com" })
  $p = @{ UseBasicParsing = $true; Uri = "$base/repos/$($cfg.repo)/$path"; Method = $method; Headers = $h; TimeoutSec = 40 }
  if ($null -ne $body) { $p.Body = [Text.Encoding]::UTF8.GetBytes(($body | ConvertTo-Json -Depth 4 -Compress)); $p.ContentType = 'application/json; charset=utf-8' }
  try {
    $r = Invoke-WebRequest @p
    $txt = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
    if ($raw) { return $txt }
    if (-not $txt) { return $null }
    return ($txt | ConvertFrom-Json)
  } catch {
    $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch { }
    if ($code -eq 404 -and $method -eq 'GET') { return $null }
    if ($code -eq 409 -or $code -eq 422) { throw 'PRCONFLICT' }
    if ($code -eq 401) { throw 'GitHub refused the access key (it may have expired) - use Sync settings to enter a new one.' }
    if ($code -eq 403) { throw "The access key isn't allowed to change $($cfg.repo) - it needs 'Contents: Read and write'." }
    if ($code -eq 404) { throw "GitHub can't find the repository $($cfg.repo) (or the key can't see it)." }
    if ($code) { throw "GitHub answered $code." }
    throw "Couldn't reach GitHub: $($_.Exception.Message)"
  }
}
# a file in the repository: its text and its version (sha), or $null if it isn't there yet
function Get-GhFile($cfg, [string]$name) {
  $r = Invoke-Gh $cfg 'GET' ("contents/" + [Uri]::EscapeDataString($name))
  if (-not $r) { return $null }
  $txt = $null
  if ($r.content) { $txt = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(($r.content -replace '\s', ''))) }
  else { $txt = Invoke-Gh $cfg 'GET' ("contents/" + [Uri]::EscapeDataString($name)) $null -raw }   # over 1 MB
  @{ sha = [string]$r.sha; text = $txt }
}
function Set-GhFile($cfg, [string]$name, [string]$text, [string]$sha, [string]$message) {
  $b = [ordered]@{ message = $message; content = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($text)) }
  if ($sha) { $b.sha = $sha }
  $r = Invoke-Gh $cfg 'PUT' ("contents/" + [Uri]::EscapeDataString($name)) $b
  [string]$r.content.sha
}
# read, merge, write back; tries again if another device wrote in between
function Sync-GhFile($cfg, [string]$name, [scriptblock]$merge, [string]$message) {
  for ($try = 1; $try -le 4; $try++) {
    $cur = Get-GhFile $cfg $name
    $out = & $merge $(if ($cur) { $cur.text } else { $null })
    if ($null -eq $out) { return }
    if ($cur -and $out -eq $cur.text) { return }
    try { [void](Set-GhFile $cfg $name $out $(if ($cur) { $cur.sha } else { '' }) $message); return }
    catch { if ($_.Exception.Message -ne 'PRCONFLICT' -or $try -eq 4) { throw }; Start-Sleep -Milliseconds (400 * $try) }
  }
}
function Show-SyncSettings($owner) {
  $cfg = Get-SyncCfg
  $d = New-Object Windows.Forms.Form; $d.Text = 'Sync settings'; $d.Font = $owner.Font; $d.StartPosition = 'CenterParent'
  $d.FormBorderStyle = 'FixedDialog'; $d.MaximizeBox = $false; $d.MinimizeBox = $false; $d.ClientSize = New-Object Drawing.Size(640, 330)
  $l = New-Object Windows.Forms.Label; $l.Location = New-Object Drawing.Point(16, 12); $l.Size = New-Object Drawing.Size(610, 92)
  $l.Text = "Your Bible reading, book list and Meeting Builder settings are kept in step on every device through a private GitHub repository - the same one the Pocket Bible Reader can use for your highlights.`n`nThe access key needs 'Contents: Read and write' for that repository. It is kept locked to your Windows account on this computer."
  $l1 = New-Object Windows.Forms.Label; $l1.Text = 'Repository (you/name)'; $l1.Location = New-Object Drawing.Point(16, 116); $l1.AutoSize = $true
  $t1 = New-Object Windows.Forms.TextBox; $t1.Location = New-Object Drawing.Point(200, 112); $t1.Width = 420; $t1.Text = $(if ($cfg) { $cfg.repo } else { '' })
  $l2 = New-Object Windows.Forms.Label; $l2.Text = 'Access key (token)'; $l2.Location = New-Object Drawing.Point(16, 156); $l2.AutoSize = $true
  $t2 = New-Object Windows.Forms.TextBox; $t2.Location = New-Object Drawing.Point(200, 152); $t2.Width = 420; $t2.UseSystemPasswordChar = $true
  $l3 = New-Object Windows.Forms.Label; $l3.Location = New-Object Drawing.Point(200, 180); $l3.Size = New-Object Drawing.Size(420, 40); $l3.ForeColor = [Drawing.Color]::DimGray
  $l3.Text = $(if ($cfg) { 'A key is saved. Leave this empty to keep it.' } else { 'Paste the key here (it starts github_pat_ or ghp_).' })
  $ok = New-Object Windows.Forms.Button; $ok.Text = 'Save and sync'; $ok.Location = New-Object Drawing.Point(380, 280); $ok.Size = New-Object Drawing.Size(130, 34); $ok.DialogResult = 'OK'
  $off = New-Object Windows.Forms.Button; $off.Text = 'Turn sync off'; $off.Location = New-Object Drawing.Point(16, 280); $off.Size = New-Object Drawing.Size(130, 34); $off.DialogResult = 'Abort'
  $no = New-Object Windows.Forms.Button; $no.Text = 'Cancel'; $no.Location = New-Object Drawing.Point(518, 280); $no.Size = New-Object Drawing.Size(104, 34); $no.DialogResult = 'Cancel'
  $d.AcceptButton = $ok; $d.CancelButton = $no
  $d.Controls.AddRange(@($l, $l1, $t1, $l2, $t2, $l3, $ok, $off, $no))
  $res = $d.ShowDialog($owner)
  if ($res -eq 'Abort') { Set-SyncCfg '' ''; return 'off' }
  if ($res -ne 'OK') { return $null }
  if (-not $t1.Text.Trim()) { return $null }
  if (-not $cfg -and -not $t2.Text.Trim()) { [void][Windows.Forms.MessageBox]::Show($owner, 'Paste the access key too.', 'Sync settings'); return $null }
  Set-SyncCfg $t1.Text $t2.Text
  'on'
}

# ---------------------------------------------------------------- builder settings (book list, Meeting Builder)
# Kept in builder-settings.json in the repository. A folder or file that doesn't exist on this computer is left as
# this computer has it, so each laptop keeps its own places where they differ.
$SettingsFiles = [ordered]@{
  books   = Join-Path $env:APPDATA 'Pocket Reader Builder\books.json'
  meeting = Join-Path $env:APPDATA 'Meeting Workbook and Watchtower Builder\settings.json'
}
$SyncStateFile = Join-Path $SyncDir 'sync state.json'
function Get-TextHash([string]$t) { if ($null -eq $t) { return '' }; $sha = [Security.Cryptography.SHA1]::Create(); ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($t)))).Replace('-', '') }
function Read-SyncState { try { if (Test-Path -LiteralPath $SyncStateFile) { return ([IO.File]::ReadAllText($SyncStateFile) | ConvertFrom-Json) } } catch { }; [pscustomobject]@{} }
function Save-SyncState($st) { [IO.File]::WriteAllText($SyncStateFile, ($st | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false))) }
function Test-IsPath($v) { ($v -is [string]) -and ($v -match '^[A-Za-z]:\\|^\\\\') }
# the other device's settings, but keeping this computer's folders where the other device's don't exist here
function Merge-LocalPaths($remote, $local) {
  if ($null -eq $remote -or $null -eq $local) { return $remote }
  if ($remote -is [System.Management.Automation.PSCustomObject] -and $local -is [System.Management.Automation.PSCustomObject]) {
    foreach ($pr in @($remote.PSObject.Properties)) {
      $lp = $local.PSObject.Properties[$pr.Name]; if (-not $lp) { continue }
      $rv = $pr.Value; $lv = $lp.Value
      if ((Test-IsPath $rv) -and -not (Test-Path -LiteralPath $rv) -and $lv) { $pr.Value = $lv }
      elseif ($rv -is [array] -or $rv -is [System.Management.Automation.PSCustomObject]) { $pr.Value = Merge-LocalPaths $rv $lv }
    }
    return $remote
  }
  if ($remote -is [array] -and $local -is [array]) {
    $out = @()
    for ($i = 0; $i -lt $remote.Count; $i++) {
      $r = $remote[$i]; $l = $null
      if ($r -is [System.Management.Automation.PSCustomObject] -and $r.PSObject.Properties['name']) { $l = @($local | Where-Object { $_ -is [System.Management.Automation.PSCustomObject] -and $_.name -eq $r.name })[0] }
      elseif ($i -lt $local.Count) { $l = $local[$i] }
      if ((Test-IsPath $r) -and -not (Test-Path -LiteralPath $r) -and $l) { $r = $l }
      elseif ($l) { $r = Merge-LocalPaths $r $l }
      $out += , $r
    }
    return , $out
  }
  $remote
}
# start: bring in settings changed on another device.  close: send this device's changes.
function Sync-Settings([string]$when) {
  $cfg = Get-SyncCfg; if (-not $cfg) { return }
  $st = Read-SyncState
  Sync-GhFile $cfg 'builder-settings.json' {
    param($remoteText)
    $doc = $null; if ($remoteText) { try { $doc = $remoteText | ConvertFrom-Json } catch { } }
    if (-not $doc -or $doc.format -ne 'builder-settings-sync') { $doc = [pscustomobject]@{ format = 'builder-settings-sync'; v = 1; files = [pscustomobject]@{} } }
    $changedRemote = $false
    foreach ($key in $SettingsFiles.Keys) {
      $path = $SettingsFiles[$key]
      $local = $null; if (Test-Path -LiteralPath $path) { $local = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) }
      $lh = Get-TextHash $local
      $last = $st.PSObject.Properties[$key]; $lastHash = $(if ($last) { [string]$last.Value.hash } else { '' }); $lastRemote = $(if ($last) { [string]$last.Value.remote } else { '' })
      $re = $doc.files.PSObject.Properties[$key]
      $rText = $(if ($re) { [string]$re.Value.text } else { $null }); $rHash = Get-TextHash $rText
      $localChanged = $local -and ($lh -ne $lastHash)
      $remoteChanged = $rText -and ($rHash -ne $lastRemote)
      $lt = $(if ($local) { [long]([DateTimeOffset](Get-Item -LiteralPath $path).LastWriteTimeUtc).ToUnixTimeMilliseconds() } else { 0 })
      $rt = $(if ($re) { [long]$re.Value.t } else { 0 })
      if ($remoteChanged -and (-not $localChanged -or $rt -gt $lt) -and $when -eq 'start') {
        # take the other device's settings (keeping this computer's own folders)
        $merged = $rText
        try { $m = Merge-LocalPaths ($rText | ConvertFrom-Json) $(if ($local) { $local | ConvertFrom-Json } else { $null }); $merged = $m | ConvertTo-Json -Depth 30 } catch { }
        $dir = Split-Path $path; if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
        if ($local) { Copy-Item -LiteralPath $path -Destination ($path -replace '\.json$', ' - before sync.json') -Force }
        [IO.File]::WriteAllText($path, $merged, (New-Object Text.UTF8Encoding($false)))
        $local = $merged; $lh = Get-TextHash $merged
        $st | Add-Member -NotePropertyName $key -NotePropertyValue ([pscustomobject]@{ hash = $lh; remote = $rHash }) -Force
      } elseif ($localChanged -and (-not $remoteChanged -or $lt -ge $rt)) {
        # send this device's settings
        $entry = [pscustomobject]@{ t = $lt; by = $env:COMPUTERNAME; text = $local }
        $doc.files | Add-Member -NotePropertyName $key -NotePropertyValue $entry -Force; $changedRemote = $true
        $st | Add-Member -NotePropertyName $key -NotePropertyValue ([pscustomobject]@{ hash = $lh; remote = (Get-TextHash $local) }) -Force
      }
    }
    if (-not $changedRemote) { return $remoteText }
    $doc | ConvertTo-Json -Depth 6
  } "Builder settings from $env:COMPUTERNAME"
  Save-SyncState $st
}

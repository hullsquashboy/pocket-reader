<#
  Meeting Workbook & Watchtower Builder   (called Watchtower Study Builder before 3.9)
  A Windows program, in the same style as Pocket Bible Reader Builder, that downloads a
  Watchtower Study article from jw.org and saves it as a Word file laid out like your
  study documents (green questions, linked scriptures and songs, the review box, footnotes).

  - Paste the article's address (or a whole magazine issue's address) and click "Make Word file".
  - The articles you have made are listed on the left; double-click one to open it in Word.
  - The work itself is done by jw_study_to_docx.py (Python), which sits next to this file.

  Start it with "Meeting Workbook and Watchtower Builder.cmd" or from the Start menu.
  Settings are kept in %APPDATA%\Meeting Workbook and Watchtower Builder\settings.json
#>
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Open)

$ErrorActionPreference = 'Stop'
$AppVersion = '5.4'; $AppDate = '12 December 2026'
$AppName = 'Meeting Workbook & Watchtower Builder'
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

# Runs Python in the background and collects what it prints, so the window never freezes.
if (-not ('WsbRunner' -as [type])) {
  Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.Text;
using System.Collections.Concurrent;

public class WsbRunner {
    public ConcurrentQueue<string> Lines = new ConcurrentQueue<string>();
    public Process P;
    public void Start(string exe, string args, string workDir) {
        ProcessStartInfo psi = new ProcessStartInfo(exe, args);
        psi.UseShellExecute = false;
        psi.RedirectStandardOutput = true;
        psi.RedirectStandardError = true;
        psi.CreateNoWindow = true;
        psi.StandardOutputEncoding = Encoding.UTF8;
        psi.StandardErrorEncoding = Encoding.UTF8;
        psi.WorkingDirectory = workDir;
        psi.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";
        psi.EnvironmentVariables["PYTHONUNBUFFERED"] = "1";
        P = new Process();
        P.StartInfo = psi;
        P.OutputDataReceived += (s, e) => { if (e.Data != null) Lines.Enqueue(e.Data); };
        P.ErrorDataReceived += (s, e) => { if (e.Data != null) Lines.Enqueue("STDERR\t" + e.Data); };
        P.Start();
        P.BeginOutputReadLine();
        P.BeginErrorReadLine();
    }
    public bool Finished() {
        if (!P.HasExited) return false;
        P.WaitForExit();          // lets the last lines arrive
        return true;
    }
    public string Next() { string s; return Lines.TryDequeue(out s) ? s : null; }
    public void Stop() { try { if (!P.HasExited) P.Kill(); } catch { } }
}
'@
}
[System.Windows.Forms.Application]::EnableVisualStyles()
# The window has no console, so show any start-up problem in a message box.
trap {
  [void][Windows.Forms.MessageBox]::Show("$AppName ran into a problem:`n`n$($_.Exception.Message)`n`n(line $($_.InvocationInfo.ScriptLineNumber))", $AppName)
  break
}

# =====================================================================================
#  Settings
# =====================================================================================
$AppDir = Join-Path $env:APPDATA 'Meeting Workbook and Watchtower Builder'
# settings from before the rename (Watchtower Study Builder) are carried over once
$OldAppDir = Join-Path $env:APPDATA 'Watchtower Study Builder'
if (-not (Test-Path -LiteralPath (Join-Path $AppDir 'settings.json')) -and (Test-Path -LiteralPath (Join-Path $OldAppDir 'settings.json'))) {
  try { if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }; Copy-Item -LiteralPath (Join-Path $OldAppDir 'settings.json') -Destination (Join-Path $AppDir 'settings.json') } catch { }
}
$SettingsFile = Join-Path $AppDir 'settings.json'
$Engine = Join-Path $PSScriptRoot 'jw_study_to_docx.py'
$Libraries = 'requests beautifulsoup4 python-docx'

function Load-Settings {
  $script:Data = [pscustomobject]@{
    address = ''; savedPage = ''
    outDir = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Watchtower Study')
    outDirMwb = ''
    openWord = $true; openFolder = $false; links = $true; saveHtm = $true; pdf = $false; epub = $false
    bibleDir = 'W:\SkyDrive\Docs\Theocratic\Bible 2013\Bible Books'
    songDir = 'W:\SkyDrive\Docs\Theocratic\Bible 2013\Books\Sing Out Joyfully to Jehovah'
    pythonExe = ''; bottomHeight = 260
    monthDir = 'W:\Skydrive\Docs\Theocratic\Bible 2013\Months\2027'; lastMonth = ''; contentsFile = ''; bookUrl = ''; bookCode = ''; bookDir = ''; bookReplace = $false; readerAuto = $true; readerPs1 = ''; bookNumbers = ''; browseStart = 'W:\Skydrive\Docs\Theocratic'; pageUrl = ''; pageDir = ''; pageName = ''; pageAdd = $true; pageSection = ''; pageLabel = ''; pageToc = ''
    made = New-Object System.Collections.ArrayList
    bookLinks = @([pscustomobject]@{ code = 'gwt'; folder = ('God' + [char]0x2019 + 's Word Is Truth' + [char]0x2014 + 'A Handbook to the Bible'); file = 'BIBLE BOOK {n} - {Book}.htm'; bookmark = 'BOX_{n}{x}* | par_{p}' })
  }
  if (Test-Path -LiteralPath $SettingsFile) {
    try {
      $j = [IO.File]::ReadAllText($SettingsFile) | ConvertFrom-Json
      foreach ($k in @('address', 'savedPage', 'outDir', 'outDirMwb', 'bibleDir', 'songDir', 'pythonExe', 'monthDir', 'lastMonth', 'contentsFile', 'bookUrl', 'bookCode', 'bookDir', 'readerPs1', 'bookNumbers', 'browseStart', 'pageUrl', 'pageDir', 'pageName', 'pageSection', 'pageLabel', 'pageToc')) { if ($null -ne $j.$k) { $script:Data.$k = [string]$j.$k } }
      foreach ($k in @('openWord', 'openFolder', 'links', 'saveHtm', 'pdf', 'epub', 'bookReplace', 'readerAuto', 'pageAdd')) { if ($null -ne $j.$k) { $script:Data.$k = [bool]$j.$k } }
      if ($j.bottomHeight) { $script:Data.bottomHeight = [int]$j.bottomHeight }
      if ($j.PSObject.Properties['bookLinks']) { $script:Data.bookLinks = @($j.bookLinks | Where-Object { $_ -and $_.code } | ForEach-Object { [pscustomobject]@{ code = [string]$_.code; folder = [string]$_.folder; file = [string]$_.file; bookmark = [string]$_.bookmark } }) }
      foreach ($m in @($j.made)) { if ($m -and $m.path) { [void]$script:Data.made.Add([pscustomobject]@{ title = [string]$m.title; path = [string]$m.path; url = [string]$m.url; made = [string]$m.made }) } }
    } catch {
      [void][Windows.Forms.MessageBox]::Show("Your settings could not be read, so new ones were started.`n`n$($_.Exception.Message)", $AppName)
    }
  }
  # before 2.1 there was one folder for both kinds: start the workbook folder from it
  if (-not $script:Data.outDirMwb) { $script:Data.outDirMwb = $script:Data.outDir }
}
function Save-Settings {
  try {
    if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }
    $o = [pscustomobject]@{
      address = $script:Data.address; savedPage = $script:Data.savedPage; outDir = $script:Data.outDir; outDirMwb = $script:Data.outDirMwb; monthDir = $script:Data.monthDir; lastMonth = $script:Data.lastMonth; contentsFile = $script:Data.contentsFile; bookUrl = $script:Data.bookUrl; bookCode = $script:Data.bookCode; bookDir = $script:Data.bookDir; bookReplace = $script:Data.bookReplace; readerAuto = $script:Data.readerAuto; readerPs1 = $script:Data.readerPs1; bookNumbers = $script:Data.bookNumbers; browseStart = $script:Data.browseStart; pageUrl = $script:Data.pageUrl; pageDir = $script:Data.pageDir; pageName = $script:Data.pageName; pageAdd = $script:Data.pageAdd; pageSection = $script:Data.pageSection; pageLabel = $script:Data.pageLabel; pageToc = $script:Data.pageToc
      openWord = $script:Data.openWord; openFolder = $script:Data.openFolder; links = $script:Data.links; saveHtm = $script:Data.saveHtm; pdf = $script:Data.pdf; epub = $script:Data.epub
      bibleDir = $script:Data.bibleDir; songDir = $script:Data.songDir; pythonExe = $script:Data.pythonExe
      bottomHeight = $script:Data.bottomHeight; made = @($script:Data.made); bookLinks = @($script:Data.bookLinks)
    }
    [IO.File]::WriteAllText($SettingsFile, ($o | ConvertTo-Json -Depth 4), [Text.Encoding]::UTF8)
  } catch { }
}

# =====================================================================================
#  Finding Python
# =====================================================================================
function Find-Python {
  # Returns @(exe, extra arguments) or $null.
  if ($script:Data.pythonExe -and (Test-Path -LiteralPath $script:Data.pythonExe)) { return @($script:Data.pythonExe, '-u') }
  $py = Get-Command 'py.exe' -ErrorAction SilentlyContinue
  if ($py) { return @($py.Source, '-3 -u') }
  $found = @(Get-ChildItem -Path (Join-Path $env:LOCALAPPDATA 'Programs\Python') -Filter 'python.exe' -Recurse -Depth 1 -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
  if ($found.Count) { return @($found[0].FullName, '-u') }
  foreach ($c in @(Get-Command 'python.exe' -All -ErrorAction SilentlyContinue)) {
    if ($c.Source -notmatch 'WindowsApps') { return @($c.Source, '-u') }   # skip the Microsoft Store stub
  }
  $null
}
function Q([string]$s) {
  # Quote one command-line argument (a trailing backslash would swallow the closing quote).
  '"' + ($s.TrimEnd('\') -replace '"', '\"') + '"'
}

# =====================================================================================
#  The window
# =====================================================================================
Load-Settings

$UiFont = New-Object Drawing.Font('Segoe UI', 10)
$form = New-Object Windows.Forms.Form
$form.Text = "$AppName $AppVersion"
$icoFile = Join-Path $PSScriptRoot 'Meeting Workbook and Watchtower Builder.ico'
if (Test-Path -LiteralPath $icoFile) { try { $form.Icon = New-Object Drawing.Icon($icoFile) } catch { } }
$form.Font = $UiFont
$form.Size = New-Object Drawing.Size(1000, 700)
$form.MinimumSize = New-Object Drawing.Size(820, 560)
$form.StartPosition = 'CenterScreen'
$form.AutoScaleMode = 'Dpi'

function New-Button([string]$text, [int]$w = 0) {
  $b = New-Object Windows.Forms.Button
  $b.Text = $text; $b.AutoSize = $true; $b.Height = 32
  $b.Padding = New-Object Windows.Forms.Padding(6, 0, 6, 0)
  if ($w) { $b.AutoSize = $false; $b.Width = $w }
  $b
}
function New-Grid {
  $t = New-Object Windows.Forms.TableLayoutPanel
  $t.Dock = 'Fill'; $t.ColumnCount = 3; $t.AutoScroll = $true
  $t.Padding = New-Object Windows.Forms.Padding(14)
  [void]$t.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle([Windows.Forms.SizeType]::AutoSize)))
  [void]$t.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle([Windows.Forms.SizeType]::Percent, 100)))
  [void]$t.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle([Windows.Forms.SizeType]::AutoSize)))
  $t
}
function Add-Row($grid, [string]$label, $control, $button) {
  $r = $grid.RowCount; $grid.RowCount = $r + 1
  [void]$grid.RowStyles.Add((New-Object Windows.Forms.RowStyle([Windows.Forms.SizeType]::AutoSize)))
  if ($label) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $label; $l.AutoSize = $true; $l.Anchor = 'Left'
    $l.Margin = New-Object Windows.Forms.Padding(3, 8, 12, 3)
    $grid.Controls.Add($l, 0, $r)
  }
  if ($control) {
    $control.Margin = New-Object Windows.Forms.Padding(3, 5, 3, 5)
    if ($control -is [Windows.Forms.TextBox] -or $control -is [Windows.Forms.ComboBox]) { $control.Anchor = 'Left, Right' } else { $control.Anchor = 'Left' }
    if ($label) { $grid.Controls.Add($control, 1, $r) } else { $grid.Controls.Add($control, 0, $r); $grid.SetColumnSpan($control, 2) }
  }
  if ($button) { $grid.Controls.Add($button, 2, $r) }
}
function Add-Note($grid, [string]$text) {
  $r = $grid.RowCount; $grid.RowCount = $r + 1
  [void]$grid.RowStyles.Add((New-Object Windows.Forms.RowStyle([Windows.Forms.SizeType]::AutoSize)))
  $l = New-Object Windows.Forms.Label
  $l.Text = $text; $l.AutoSize = $true; $l.ForeColor = [Drawing.Color]::DimGray
  $l.MaximumSize = New-Object Drawing.Size(560, 0)
  $l.Margin = New-Object Windows.Forms.Padding(3, 0, 3, 12)
  $grid.Controls.Add($l, 0, $r); $grid.SetColumnSpan($l, 3)
  $l
}
function Add-Heading($grid, [string]$text) {
  $l = Add-Note $grid $text
  $l.ForeColor = [Drawing.Color]::Black
  $l.Font = New-Object Drawing.Font('Segoe UI Semibold', 10.5)
  $l.Margin = New-Object Windows.Forms.Padding(3, 14, 3, 4)
}
function New-Check([string]$text) { $c = New-Object Windows.Forms.CheckBox; $c.Text = $text; $c.AutoSize = $true; $c }
function New-Text { $t = New-Object Windows.Forms.TextBox; $t.MinimumSize = New-Object Drawing.Size(300, 0); $t }

# ---------------- left: the articles made so far
$split = New-Object Windows.Forms.SplitContainer
$split.Dock = 'Fill'; $split.FixedPanel = 'Panel1'

$lblMade = New-Object Windows.Forms.Label
$lblMade.Text = 'Made so far'; $lblMade.Dock = 'Top'; $lblMade.Height = 28
$lblMade.Font = New-Object Drawing.Font('Segoe UI Semibold', 11)
$lblMade.Padding = New-Object Windows.Forms.Padding(4, 4, 0, 0)
$lst = New-Object Windows.Forms.ListBox
$lst.Dock = 'Fill'; $lst.IntegralHeight = $false; $lst.HorizontalScrollbar = $true
$leftBtns = New-Object Windows.Forms.FlowLayoutPanel
$leftBtns.Dock = 'Bottom'; $leftBtns.AutoSize = $true; $leftBtns.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$btnLOpen  = New-Button 'Open'
$btnLShow  = New-Button 'Show file'
$btnLAgain = New-Button 'Make again'
$btnLDel   = New-Button 'Remove'
$btnLHtm   = New-Button 'Save web page'
$leftBtns.Controls.AddRange(@($btnLOpen, $btnLShow, $btnLAgain, $btnLHtm, $btnLDel))
$split.Panel1.Padding = New-Object Windows.Forms.Padding(8)
$split.Panel1.Controls.Add($lst); $split.Panel1.Controls.Add($leftBtns); $split.Panel1.Controls.Add($lblMade)

# ---------------- right: options in tabs
$tabs = New-Object Windows.Forms.TabControl
$tabs.Dock = 'Fill'; $tabs.Padding = New-Object Drawing.Point(14, 6)
function New-Tab([string]$name) { $p = New-Object Windows.Forms.TabPage; $p.Text = $name; $p.UseVisualStyleBackColor = $true; $g = New-Grid; $p.Controls.Add($g); [void]$tabs.TabPages.Add($p); $g }

# ---- Article
$gArt = New-Tab 'Article'
$tabArticle = $tabs.TabPages[0]
$txtUrl = New-Text
$txtUrl.Multiline = $true; $txtUrl.Height = 58; $txtUrl.ScrollBars = 'Vertical'; $txtUrl.WordWrap = $true
$btnPaste = New-Button 'Paste'
Add-Row $gArt 'jw.org address' $txtUrl $btnPaste
Add-Note $gArt 'The address of a Watchtower Study article or of a week in the Life and Ministry Meeting Workbook - the kind is recognised by itself. Give the address of a whole issue to make every article or week in it, e.g. https://www.jw.org/en/library/magazines/watchtower-study-january-2027/ and https://www.jw.org/en/library/jw-meeting-workbook/march-april-2027-mwb/ . Put several addresses one under the other (Paste adds the copied one on a new line) and they are all made in one go, each into its own folder.' | Out-Null
$chkPdf = New-Check 'Also download the PDF of the magazine / workbook issue'
Add-Row $gArt '' $chkPdf $null
$chkEpub = New-Check 'Also download the EPUB of the magazine / workbook issue'
Add-Row $gArt '' $chkEpub $null
Add-Note $gArt 'Saved once per issue next to its articles or weeks, e.g. "Watchtower January 2027.pdf" / ".epub" in your Watchtower folder and "Meeting Workbook March-April 2027.pdf" / ".epub" in your Workbook folder. If one is already there it is not downloaded again.' | Out-Null
$btnJw = New-Button 'Open Watchtower Study issues'
$btnMwb = New-Button 'Open Meeting Workbooks'
$flowJw = New-Object Windows.Forms.FlowLayoutPanel; $flowJw.AutoSize = $true; $flowJw.WrapContents = $false
$flowJw.Controls.AddRange(@($btnJw, $btnMwb))
Add-Row $gArt '' $flowJw $null
Add-Heading $gArt 'Or use a page you saved'
$txtSaved = New-Text
$btnSaved = New-Button 'Browse...'
Add-Row $gArt 'Saved page' $txtSaved $btnSaved
Add-Note $gArt 'Only if jw.org refuses the download: open the article in your browser, press Ctrl+S, save it as "Webpage, Complete", and choose that .htm file here. Leave this empty to download from jw.org. A saved page is used instead of the address while it is filled in.' | Out-Null

# ---- Save
$gSave = New-Tab 'Save'
Add-Heading $gSave 'Watchtower Study magazine'
$txtOut = New-Text
$btnOut = New-Button 'Browse...'
Add-Row $gSave 'Save articles in' $txtOut $btnOut
$btnOutOpen = New-Button 'Open this folder'
Add-Row $gSave '' $btnOutOpen $null
Add-Note $gSave 'Each article is named after its date and title, like MARCH 1-7, 2027 - What a Simple Meal Teaches Us About a Heavenly King.docx, so Save As Web Page gives the name the month page links to.' | Out-Null
Add-Heading $gSave 'Life and Christian Ministry Meeting Workbook'
$txtOutMwb = New-Text
$btnOutMwb = New-Button 'Browse...'
Add-Row $gSave 'Save weeks in' $txtOutMwb $btnOutMwb
$btnOutMwbOpen = New-Button 'Open this folder'
Add-Row $gSave '' $btnOutMwbOpen $null
Add-Note $gSave 'Each week is named after its dates, like March 1-7.docx. The right folder is chosen by itself from the address you paste. Making the same article or week again replaces its file, so close it in Word first.' | Out-Null
Add-Heading $gSave 'When it is finished'
$chkWord = New-Check 'Open it in Word when it is finished'
Add-Row $gSave '' $chkWord $null
$chkFolder = New-Check 'Show the folder when it is finished'
Add-Row $gSave '' $chkFolder $null
$chkHtm = New-Check 'Also save it as a web page (Web Page, Filtered .htm)'
Add-Row $gSave '' $chkHtm $null
Add-Note $gSave 'Word itself saves the .htm (and its .files folder of pictures) next to the Word file, with the same name - the same as File > Save As > Web Page, Filtered. Word is used in the background, so it does not matter whether Word is open.' | Out-Null
Add-Heading $gSave 'Pocket Bible Reader'
$chkReader = New-Check 'Then rebuild my Pocket Bible Reader book(s)'
Add-Row $gSave '' $chkReader $null
Add-Note $gSave 'Runs your Pocket Bible Reader Builder in the background, as its nightly build does: only books whose pages changed are rebuilt, and its messages appear in the log here. "Rebuild reader" at the bottom does it any time.' | Out-Null

# ---- Links
$gLinks = New-Tab 'Links'
$chkLinks = New-Check 'Link scriptures and songs to my own files'
Add-Row $gLinks '' $chkLinks $null
Add-Note $gLinks 'Every scripture is written out in full (2 Tim. 3:1, 2 becomes 2Timothy 3:1, 2) and each verse links to Bible Books\2Timothy.htm#chpt_3_1. Song numbers link to the song files, e.g. 46.htm. Untick to get plain text without links.' | Out-Null
$txtBible = New-Text
$btnBible = New-Button 'Browse...'
Add-Row $gLinks 'Bible books folder' $txtBible $btnBible
$txtSong = New-Text
$btnSong = New-Button 'Browse...'
Add-Row $gLinks 'Songs folder' $txtSong $btnSong
$btnCheckLinks = New-Button 'Check these folders'
Add-Row $gLinks '' $btnCheckLinks $null
Add-Note $gLinks 'The check looks for all 66 Bible book files and the song files, and in the Books folder (the one holding the Songs folder) for the workbook''s books: Apply Yourself to Reading and Teaching, Love People - Make Disciples, Walk Courageously With God, Enjoy Life Forever - Introductory Bible Lessons and Abbreviations Of Publication Titles.' | Out-Null

# ---- Book links: your own publications
$tabBooks = New-Object Windows.Forms.TabPage; $tabBooks.Text = 'Book links'; $tabBooks.UseVisualStyleBackColor = $true
$tabBooks.Padding = New-Object Windows.Forms.Padding(12)
$booksNote = New-Object Windows.Forms.Label
$booksNote.Dock = 'Top'; $booksNote.Height = 132; $booksNote.ForeColor = [Drawing.Color]::DimGray
$booksNote.Text = 'Add a row for each publication you keep as web pages, and its references are linked (th, lmd, wcg and lff are built in). ' +
  'Code: the abbreviation, e.g. gwt.  Folder: its folder inside your Books folder.  File: the page name.  Bookmark: where in the page (optional). ' +
  'In File and Bookmark you can use values from the reference:  {n} first number (26)   {nn} the same with two digits (08)   {n2} second number   {p} the paragraph after ' + [char]0x00B6 + '   {x} the letter in 26-A   {Book} / {BOOK} the Bible book numbered {n} (Ezekiel / EZEKIEL). ' +
  'Bookmark: put several choices between | and the first one that fits is used; * at the end means "any bookmark starting with this". A paragraph without a bookmark of its own uses the one before it.'
$gridBooks = New-Object Windows.Forms.DataGridView
$gridBooks.Dock = 'Fill'; $gridBooks.AllowUserToAddRows = $true; $gridBooks.AllowUserToDeleteRows = $true
$gridBooks.AutoSizeColumnsMode = 'Fill'; $gridBooks.RowHeadersWidth = 28; $gridBooks.BackgroundColor = [Drawing.Color]::White
[void]$gridBooks.Columns.Add('code', 'Code')
[void]$gridBooks.Columns.Add('folder', 'Folder (inside Books)')
[void]$gridBooks.Columns.Add('file', 'File')
[void]$gridBooks.Columns.Add('bookmark', 'Bookmark')
$gridBooks.Columns[0].FillWeight = 10; $gridBooks.Columns[1].FillWeight = 38; $gridBooks.Columns[2].FillWeight = 27; $gridBooks.Columns[3].FillWeight = 25
$tryPanel = New-Object Windows.Forms.FlowLayoutPanel; $tryPanel.Dock = 'Bottom'; $tryPanel.AutoSize = $true; $tryPanel.WrapContents = $false
$tryPanel.Padding = New-Object Windows.Forms.Padding(0, 8, 0, 0)
$lblTry = New-Object Windows.Forms.Label; $lblTry.Text = 'Try a reference'; $lblTry.AutoSize = $true; $lblTry.Margin = New-Object Windows.Forms.Padding(0, 7, 6, 0)
$txtTry = New-Object Windows.Forms.TextBox; $txtTry.Width = 300; $txtTry.Text = 'gwt book 26 ' + [char]0x00B6 + '1-6'
$btnTry = New-Button 'Show where it links'
$tryPanel.Controls.AddRange(@($lblTry, $txtTry, $btnTry))
$tabBooks.Controls.Add($gridBooks); $tabBooks.Controls.Add($tryPanel); $tabBooks.Controls.Add($booksNote)
[void]$tabs.TabPages.Add($tabBooks)
$script:loadingBooks = $false
function Show-BookLinks {
  $script:loadingBooks = $true
  $gridBooks.Rows.Clear()
  foreach ($r in @($script:Data.bookLinks)) { [void]$gridBooks.Rows.Add($r.code, $r.folder, $r.file, $r.bookmark) }
  $script:loadingBooks = $false
}
function Store-BookLinks {
  if ($script:loadingBooks) { return }
  $list = @()
  foreach ($r in $gridBooks.Rows) {
    if ($r.IsNewRow) { continue }
    $c = ([string]$r.Cells[0].Value).Trim(); $f = ([string]$r.Cells[2].Value).Trim()
    if ($c -and $f) { $list += [pscustomobject]@{ code = $c; folder = ([string]$r.Cells[1].Value).Trim(); file = $f; bookmark = ([string]$r.Cells[3].Value).Trim() } }
  }
  $script:Data.bookLinks = $list
  Save-Settings
}
$gridBooks.Add_CellEndEdit({ Store-BookLinks })
$gridBooks.Add_UserDeletedRow({ Store-BookLinks })

# ---- Create a Book
$gBook = New-Tab 'Create a Book'
$tabBook = $tabs.TabPages[$tabs.TabPages.Count - 1]
Add-Note $gBook 'Makes every chapter or lesson of a book on jw.org as a Word file (and web page, if ticked on the Save tab) in the same layout as your study documents, plus a contents page linking them all. Its abbreviation is added to Book links, so references to it are linked in your articles and workbook weeks.' | Out-Null
$txtBookUrl = New-Text
$btnBookPaste = New-Button 'Paste'
Add-Row $gBook 'Book address' $txtBookUrl $btnBookPaste
Add-Note $gBook 'The book''s contents page, e.g. https://www.jw.org/en/library/books/gods-word-is-truth/ - or a series such as Bible Verses Explained, https://www.jw.org/en/bible-teachings/bible-verses/' | Out-Null
$txtBookCode = New-Object Windows.Forms.TextBox; $txtBookCode.Width = 90
Add-Row $gBook 'Abbreviation' $txtBookCode $null
Add-Note $gBook 'As jw.org writes it in references, e.g. gwt, lff, ia.' | Out-Null
$txtBookDir = New-Text
$btnBookDir = New-Button 'Browse...'
Add-Row $gBook 'Save in' $txtBookDir $btnBookDir
Add-Note $gBook 'Leave empty to use a folder named after the book inside your Books folder (the folder that holds your Songs folder). Books are only ever saved here - never in your Watchtower or Workbook folders.' | Out-Null
$txtBookNumbers = New-Text
$btnBookNumbers = New-Button 'Browse...'
Add-Row $gBook 'Numbered list' $txtBookNumbers $btnBookNumbers
Add-Note $gBook 'Optional: a text file numbering the chapters, one per line, e.g. "ijwbv article 31 Philippians 4:8 ...". Each chapter is then saved as e.g. "Article 31 - Philippians 4.8 ..." and listed in that order, so references like "ijwbv article 31" find it. For ijwbv (Bible Verses Explained) your list is built in - leave this empty.' | Out-Null
$chkBookReplace = New-Check 'Make chapters that are already there again (otherwise they are skipped, keeping your own edits)'
Add-Row $gBook '' $chkBookReplace $null
$btnBook = New-Button 'Create book'
$btnBook.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
Add-Row $gBook '' $btnBook $null
Add-Note $gBook 'Each chapter is named from jw.org''s heading and title, e.g. "BIBLE BOOK 26 - Ezekiel", and its boxes are bookmarked like BOX_26ACONNECTIONSTOOTHERBIBLEBOOKS so references such as "box 26-A" find them.' | Out-Null

# ---- Single page
$gPage = New-Tab 'Single page'
$tabPage = $tabs.TabPages[$tabs.TabPages.Count - 1]
Add-Note $gPage 'Makes one page from jw.org or wol.jw.org - an article, a Bible Questions Answered page, an Insight or research page - as a Word file (and web page, if ticked on the Save tab) in your study layout, and adds a link to it in a section of your Contents page.' | Out-Null
$txtPageUrl = New-Text
$btnPagePaste = New-Button 'Paste'
Add-Row $gPage 'Page address' $txtPageUrl $btnPagePaste
Add-Note $gPage 'e.g. https://www.jw.org/en/bible-teachings/questions/... or https://wol.jw.org/en/wol/d/r1/lp-e/...' | Out-Null
$txtPageDir = New-Text
$btnPageDir = New-Button 'Browse...'
Add-Row $gPage 'Save in' $txtPageDir $btnPageDir
$txtPageName = New-Text
Add-Row $gPage 'File name' $txtPageName $null
Add-Note $gPage 'Optional. Leave empty to name it from the page''s title.' | Out-Null
$txtPageToc = New-Text
Add-Row $gPage 'List (TOC)' $txtPageToc $null
Add-Note $gPage 'Optional, e.g. Bible Phrase. The page is added to "Bible Phrase-TOC" in the Save in folder, in alphabetical order (the list page is made the first time), and your Contents page gets one link to the list instead of a link to each page. Leave empty for a page linked straight from the Contents page.' | Out-Null
$chkPageAdd = New-Check 'Add a link to it on my Contents page'
Add-Row $gPage '' $chkPageAdd $null
$lblPageContents = New-Object Windows.Forms.Label; $lblPageContents.AutoSize = $true; $lblPageContents.ForeColor = [Drawing.Color]::DimGray
$btnPageContents = New-Button 'Browse...'
Add-Row $gPage 'Contents' $lblPageContents $btnPageContents
$cboPageSection = New-Object Windows.Forms.ComboBox; $cboPageSection.DropDownStyle = 'DropDownList'; $cboPageSection.Width = 220
$btnPageSections = New-Button 'Refresh'
Add-Row $gPage 'Section' $cboPageSection $btnPageSections
$txtPageLabel = New-Text
Add-Row $gPage 'Link words' $txtPageLabel $null
Add-Note $gPage 'Optional. Leave empty to use the page''s title, or the list''s name when the page goes in a list. The link goes in the first empty box of the section, looking like its other links; if the section is full, a new row is added to it. A copy of your Contents document is kept in the Backups folder first.' | Out-Null
$btnPage = New-Button 'Make page'
$btnPage.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
Add-Row $gPage '' $btnPage $null

# ---- Month page
$gMonth = New-Tab 'Month page'
$tabMonth = $tabs.TabPages[$tabs.TabPages.Count - 1]
Add-Note $gMonth 'Makes the month page (e.g. March 2027.htm): a row for each week with its dates, a link to that week''s Life & Christian Ministry Meeting page, the Public Talk line and a link to the Watchtower study article. The dates and titles come from jw.org.' | Out-Null
$cboMonth = New-Object Windows.Forms.ComboBox; $cboMonth.DropDownStyle = 'DropDownList'; $cboMonth.Width = 140
[void]$cboMonth.Items.AddRange([string[]](1..12 | ForEach-Object { (Get-Culture).DateTimeFormat.GetMonthName($_) }))
$numYear = New-Object Windows.Forms.NumericUpDown; $numYear.Minimum = 2020; $numYear.Maximum = 2099; $numYear.Width = 80
$flowM = New-Object Windows.Forms.FlowLayoutPanel; $flowM.AutoSize = $true; $flowM.WrapContents = $false
$flowM.Controls.AddRange(@($cboMonth, $numYear))
Add-Row $gMonth 'Month' $flowM $null
$txtMonthDir = New-Text
$btnMonthDir = New-Button 'Browse...'
Add-Row $gMonth 'Save month pages in' $txtMonthDir $btnMonthDir
Add-Note $gMonth 'For another year the year in this folder and in your two save folders changes by itself (Months\2027 becomes Months\2028, LCMM2027 becomes LCMM2028).' | Out-Null
$btnMonth = New-Button 'Make month page'
$btnMonth.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
$btnMonthOpen = New-Button 'Open this folder'
$flowMB = New-Object Windows.Forms.FlowLayoutPanel; $flowMB.AutoSize = $true; $flowMB.WrapContents = $false
$flowMB.Controls.AddRange(@($btnMonth, $btnMonthOpen))
Add-Row $gMonth '' $flowMB $null
Add-Heading $gMonth 'Contents document'
$txtContents = New-Text
$btnContents = New-Button 'Browse...'
Add-Row $gMonth 'Contents' $txtContents $btnContents
$btnRoll = New-Button 'Update Meetings months'
$btnRoll.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
Add-Row $gMonth '' $btnRoll $null
Add-Note $gMonth 'Rolls the Meetings row of your Contents document on so it starts with this month: the month that has passed drops off the front and the next one is added at the end, linked to its month page (e.g. Months\2027\July 2027.htm). Only the month names and links change - the table keeps its look. A copy of the document as it was is kept in the settings folder (Backups). Close the document in Word first. With "Also save it as a web page" ticked it is saved as .htm too.' | Out-Null
Add-Heading $gMonth 'About the links'
Add-Note $gMonth 'The links point to the web pages you save from the Word files, named like "March 1-7.htm" (in your Workbook folder) and "MARCH 1-7, 2027 - What a Simple Meal Teaches Us About a Heavenly King.htm" (in your Watchtower folder). Making the page again keeps any Public Talk you typed in. The log lists the pages that are not there yet; the links work as soon as you save them.' | Out-Null

# ---- Python
$gPy = New-Tab 'Python'
Add-Note $gPy 'The articles are made by a Python program that comes with this one. Python is already on your laptop; the program also needs three add-ons (requests, beautifulsoup4 and python-docx). If they are missing you are asked whether to install them.' | Out-Null
$lblPy = New-Object Windows.Forms.Label; $lblPy.AutoSize = $true; $lblPy.MaximumSize = New-Object Drawing.Size(560, 0)
Add-Row $gPy 'Python used' $lblPy $null
$txtPy = New-Text
$btnPy = New-Button 'Browse...'
Add-Row $gPy 'Use this python.exe' $txtPy $btnPy
Add-Note $gPy 'Leave empty to find Python automatically.' | Out-Null
$btnLibs = New-Button 'Install or update the add-ons'
$btnTestPy = New-Button 'Test Python'
$flowPy = New-Object Windows.Forms.FlowLayoutPanel; $flowPy.AutoSize = $true; $flowPy.WrapContents = $false
$flowPy.Controls.AddRange(@($btnTestPy, $btnLibs))
Add-Row $gPy '' $flowPy $null

# ---- About and Help
function New-InfoTab([string]$name) {
  $p = New-Object Windows.Forms.TabPage; $p.Text = $name; $p.UseVisualStyleBackColor = $true
  $p.Padding = New-Object Windows.Forms.Padding(10)
  $box = New-Object Windows.Forms.RichTextBox
  $box.Dock = 'Fill'; $box.ReadOnly = $true; $box.BorderStyle = 'None'; $box.BackColor = [Drawing.Color]::White
  $box.Font = New-Object Drawing.Font('Segoe UI', 10); $box.DetectUrls = $true
  $box.Add_LinkClicked({ param($s, $e) try { Start-Process $e.LinkText } catch { } })
  $p.Controls.Add($box); [void]$tabs.TabPages.Add($p)
  [pscustomobject]@{ Page = $p; Box = $box }
}
function Add-Text($box, [string]$text, [string]$style = 'body') {
  $box.SelectionStart = $box.TextLength; $box.SelectionLength = 0
  switch ($style) {
    'title' { $box.SelectionFont = New-Object Drawing.Font('Segoe UI Semibold', 15); $box.SelectionColor = [Drawing.Color]::FromArgb(47, 93, 80) }
    'head'  { $box.SelectionFont = New-Object Drawing.Font('Segoe UI Semibold', 11.5); $box.SelectionColor = [Drawing.Color]::FromArgb(52, 64, 92) }
    'dim'   { $box.SelectionFont = New-Object Drawing.Font('Segoe UI', 9.5); $box.SelectionColor = [Drawing.Color]::DimGray }
    'mono'  { $box.SelectionFont = New-Object Drawing.Font('Consolas', 9.5); $box.SelectionColor = [Drawing.Color]::Black }
    default { $box.SelectionFont = New-Object Drawing.Font('Segoe UI', 10); $box.SelectionColor = [Drawing.Color]::Black }
  }
  $box.AppendText($text + "`n")
}

$about = New-InfoTab 'About'
$aboutBtns = New-Object Windows.Forms.FlowLayoutPanel
$aboutBtns.Dock = 'Bottom'; $aboutBtns.AutoSize = $true; $aboutBtns.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$btnAbFolder = New-Button 'Open settings folder'
$btnAbProg   = New-Button 'Open program folder'
$aboutBtns.Controls.AddRange(@($btnAbFolder, $btnAbProg))
$about.Page.Controls.Add($aboutBtns)
$help = New-InfoTab 'Help'

function Show-About {
  $box = $about.Box; $box.Clear()
  Add-Text $box "$AppName $AppVersion" 'title'
  Add-Text $box "Released $AppDate. Makes Word documents from Watchtower Study articles and Meeting Workbook weeks on jw.org." 'dim'
  Add-Text $box ''
  Add-Text $box 'This computer' 'head'
  Add-Text $box ("Program:     " + $PSCommandPath) 'mono'
  Add-Text $box ("Engine:      " + $Engine) 'mono'
  $py = Find-Python
  Add-Text $box ("Python:      " + $(if ($py) { $py[0] } else { 'not found' })) 'mono'
  Add-Text $box ("Settings:    " + $SettingsFile) 'mono'
  $rb = Find-ReaderBuilder
  Add-Text $box ("Reader:      " + $(if ($rb) { $rb } else { 'Pocket Bible Reader Builder not found' })) 'mono'
  Add-Text $box ("Watchtower:  " + $script:Data.outDir) 'mono'
  Add-Text $box ("Workbook:    " + $script:Data.outDirMwb) 'mono'
  Add-Text $box ''
  Add-Text $box ("Articles made so far: " + $script:Data.made.Count)
}
function Show-Help {
  $box = $help.Box; $box.Clear()
  Add-Text $box 'How to use it' 'title'
  Add-Text $box 'Making an article' 'head'
  Add-Text $box '1. On jw.org, open the Watchtower Study article and copy its address from the address bar.'
  Add-Text $box '2. Come back here. The address is filled in for you (or click Paste).'
  Add-Text $box '3. Click "Make Word file". The log shows each step; the Word file opens when it is done.'
  Add-Text $box 'Paste the address of a whole magazine issue to make every study article in it at once.'
  Add-Text $box ''
  Add-Text $box 'Month pages' 'head'
  Add-Text $box 'On the Month page tab choose the month and click "Make month page". It makes e.g. March 2027.htm with a row for each week linking that week''s meeting page and Watchtower article. Save the Word files as web pages with the same names (March 1-7.htm, MARCH 1-7, 2027 - ... .htm) in the same folders and the links work. Making it again keeps the Public Talks you typed.'
  Add-Text $box ''
  Add-Text $box 'Meeting Workbook weeks' 'head'
  Add-Text $box 'Paste the address of a week (e.g. Life and Ministry Meeting Schedule for March 1-7, 2027) the same way. It is saved as March 1-7.docx with the date bar, the KH Attendants, AV Video, Platform and Microphones lines, the coloured section bars, each part with a red " -", and scriptures, songs, th, lmd, wcg and lff references linked to your own files. Paste the address of a whole workbook issue (e.g. March-April 2027) to make every week.'
  Add-Text $box ''
  Add-Text $box 'What goes into the Word file' 'head'
  Add-Text $box 'The bold date and title line, the songs (linked to your song files), the theme scripture in capitals, a BOX link and the FOCUS, green questions bookmarked par_1, par_2 ..., the numbered paragraphs, the pictures with their descriptions and captions, the review box with " - par N" links back to each section and a Return link, and the footnotes at the end.'
  Add-Text $box 'Your own highlighting is not added - that stays yours to do.' 'dim'
  Add-Text $box ''
  Add-Text $box 'Single page' 'head'
  Add-Text $box 'On the Single page tab paste the address of one page on jw.org or wol.jw.org, choose where to save it and click Make page. It is made in your study layout. With "Add a link to it on my Contents page" ticked, choose a section (Bible, Elders, Ministry, Research...): the link goes in the first empty box of that section, looking like its other links, and the Contents web page is saved again so the reader picks it up after its next build. Fill in List (TOC), e.g. Bible Phrase, to put the page in a list page (Bible Phrase-TOC) in alphabetical order: the Contents page then has one link to the list, and a box already called Bible Phrase is pointed at the list.'
  Add-Text $box 'Create a Book' 'head'
  Add-Text $box 'On the Create a Book tab paste the address of a book''s contents page on jw.org (e.g. .../books/gods-word-is-truth/), type its abbreviation (gwt) and click Create book. Every chapter is made in your study layout, with a contents page, and the abbreviation is added to Book links. Chapters already there are skipped unless you tick "Make chapters that are already there again".'
  Add-Text $box ''
  Add-Text $box 'Book links' 'head'
  Add-Text $box 'To link a new publication, add a row on the Book links tab: its code (e.g. gwt), its folder inside your Books folder, the page name and the bookmark, using {n}, {p}, {x}, {Book} etc. for the numbers in the reference. Type a reference into "Try a reference" and click "Show where it links" to check it before making the article again.'
  Add-Text $box ''
  Add-Text $box 'Pocket Bible Reader' 'head'
  Add-Text $box 'With "Then rebuild my Pocket Bible Reader book(s)" ticked (Save tab), your reader books are rebuilt after each make, so new articles, weeks and month pages are in the reader straight away. "Rebuild reader" at the bottom does it any time. Only books whose pages changed are rebuilt; the messages from Pocket Bible Reader Builder appear in the log.'
  Add-Text $box ''
  Add-Text $box 'Web pages' 'head'
  Add-Text $box 'With "Also save it as a web page" ticked (Save tab), each Word file is also saved as Web Page, Filtered (.htm) with the same name in the same folder. "Save web page" on the left does it for a file you made earlier.'
  Add-Text $box ''
  Add-Text $box 'The articles list' 'head'
  Add-Text $box 'Double-click an article to open it in Word. "Make again" fetches it fresh from jw.org with your current settings. "Remove" only takes it off the list; the Word file is kept.'
  Add-Text $box ''
  Add-Text $box 'If something goes wrong' 'head'
  Add-Text $box 'jw.org answered 403 or 429 - jw.org refused the download. Wait a minute and try again, or save the page in your browser (Ctrl+S) and use "Saved page" on the Article tab.'
  Add-Text $box 'Permission denied when saving - the file is open in Word. Close it and make it again.'
  Add-Text $box 'Python or its add-ons are missing - see the Python tab.'
  Add-Text $box 'The review box says " - par" with no number - the box questions did not line up with the section headings, so type the numbers in yourself.'
  Add-Text $box 'Anything else - copy the red lines from the log and send them to Claude.'
}
$tabs.Add_SelectedIndexChanged({
  if ($tabs.SelectedTab -eq $about.Page) { Show-About } elseif ($tabs.SelectedTab -eq $help.Page) { Show-Help }
  if ($tabBook) { $btnMake.Text = $(if ($tabs.SelectedTab -eq $tabBook) { 'Create book' } elseif ($tabs.SelectedTab -eq $tabPage) { 'Make page' } else { 'Make Word file' }) }
  if ($tabs.SelectedTab -eq $tabPage -and $cboPageSection.Items.Count -eq 0) { Load-Sections }
})

$split.Panel2.Padding = New-Object Windows.Forms.Padding(0, 8, 8, 0)
$split.Panel2.Controls.Add($tabs)

# ---------------- bottom: buttons, progress and log
$bottom = New-Object Windows.Forms.Panel
$bottom.Dock = 'Fill'
$bottom.Padding = New-Object Windows.Forms.Padding(8)
$bar = New-Object Windows.Forms.FlowLayoutPanel
$bar.Dock = 'Top'; $bar.AutoSize = $true; $bar.WrapContents = $false
$btnMake  = New-Button 'Make Word file'
$btnWord  = New-Button 'Open in Word'
$btnShow  = New-Button 'Show file'
$btnWeb   = New-Button 'Open on jw.org'
$btnStop  = New-Button 'Stop'
$btnReader = New-Button 'Rebuild reader'
$btnMake.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
$btnStop.Enabled = $false
$bar.Controls.AddRange(@($btnMake, $btnWord, $btnShow, $btnWeb, $btnReader, $btnStop))
$lblPct = New-Object Windows.Forms.Label
$lblPct.Dock = 'Top'; $lblPct.Height = 30; $lblPct.TextAlign = 'BottomLeft'
$lblPct.Font = New-Object Drawing.Font('Segoe UI Semibold', 11)
$lblPct.Text = 'Ready'
$prog = New-Object Windows.Forms.ProgressBar
$prog.Dock = 'Top'; $prog.Height = 26; $prog.Style = 'Continuous'; $prog.Minimum = 0; $prog.Maximum = 100
$status = New-Object Windows.Forms.Label
$status.Dock = 'Top'; $status.Height = 24; $status.AutoEllipsis = $true; $status.ForeColor = [Drawing.Color]::DimGray
$log = New-Object Windows.Forms.RichTextBox
$log.Dock = 'Fill'; $log.ReadOnly = $true; $log.BackColor = [Drawing.Color]::White
$log.Font = New-Object Drawing.Font('Consolas', 9.5)
$bottom.Controls.Add($log); $bottom.Controls.Add($status); $bottom.Controls.Add($prog); $bottom.Controls.Add($lblPct); $bottom.Controls.Add($bar)

# The options (top) and the log (bottom) share the window; drag the bar between them to resize.
$vsplit = New-Object Windows.Forms.SplitContainer
$vsplit.Dock = 'Fill'; $vsplit.Orientation = 'Horizontal'; $vsplit.FixedPanel = 'Panel2'
$vsplit.SplitterWidth = 8; $vsplit.BackColor = [Drawing.Color]::Gainsboro
$vsplit.Panel1.BackColor = [Drawing.SystemColors]::Control; $vsplit.Panel2.BackColor = [Drawing.SystemColors]::Control
$vsplit.Panel1.Controls.Add($split)
$vsplit.Panel2.Controls.Add($bottom)
$form.Controls.Add($vsplit)
$script:sizing = $true
$form.Add_Shown({
  $split.SplitterDistance = 290
  try {
    $vsplit.Panel1MinSize = 220; $vsplit.Panel2MinSize = 150
    $h = [Math]::Min([Math]::Max(150, [int]$script:Data.bottomHeight), $vsplit.Height - 220 - $vsplit.SplitterWidth)
    $vsplit.SplitterDistance = $vsplit.Height - $vsplit.SplitterWidth - $h
  } catch { }
  $script:sizing = $false
  Fill-FromClipboard
  Write-Log "$AppName $AppVersion - ready." 'Navy'
  $py = Find-Python
  if (-not $py) { Write-Log 'Python was not found. See the Python tab.' 'Firebrick' }
  if (-not (Test-Path -LiteralPath $Engine)) { Write-Log "The engine file is missing: $Engine - run Install.cmd again." 'Firebrick' }
})
$vsplit.Add_SplitterMoved({ if (-not $script:sizing) { $script:Data.bottomHeight = $vsplit.Panel2.Height; Save-Settings } })

# ---------------- log and progress
function Write-Log([string]$text, [string]$color = 'Black') {
  $log.SelectionStart = $log.TextLength; $log.SelectionLength = 0
  $log.SelectionColor = [Drawing.Color]::FromName($color)
  $log.AppendText($text + "`r`n")
  $log.ScrollToCaret()
}
function Format-Span($ts) { '{0:00}:{1:00}' -f [int][Math]::Floor($ts.TotalMinutes), $ts.Seconds }
$script:watch = $null; $script:pct = 0
function Update-Clock {
  if (-not $script:watch) { return }
  $lblPct.Text = ("{0}% done      Time: {1}" -f $script:pct, (Format-Span $script:watch.Elapsed))
}
function Set-Progress([string]$text, [int]$pct) {
  $pct = [Math]::Min(100, [Math]::Max(0, $pct))
  if ($pct -gt $script:pct) { $script:pct = $pct; $prog.Value = $pct }
  if ($text) { $status.Text = $text }
  Update-Clock
}

# ---------------- showing and storing the settings
function Show-Settings {
  $script:loading = $true
  $txtUrl.Text = $script:Data.address; $txtSaved.Text = $script:Data.savedPage
 $txtOut.Text = $script:Data.outDir; $txtOutMwb.Text = $script:Data.outDirMwb; $chkWord.Checked = $script:Data.openWord; $chkFolder.Checked = $script:Data.openFolder; $chkHtm.Checked = $script:Data.saveHtm; $chkPdf.Checked = $script:Data.pdf; $chkEpub.Checked = $script:Data.epub; $chkReader.Checked = $script:Data.readerAuto
  $chkLinks.Checked = $script:Data.links; $txtBible.Text = $script:Data.bibleDir; $txtSong.Text = $script:Data.songDir
  $txtPy.Text = $script:Data.pythonExe
  Show-BookLinks
  $txtMonthDir.Text = $script:Data.monthDir
  $txtContents.Text = $script:Data.contentsFile
  $txtPageUrl.Text = $script:Data.pageUrl; $txtPageDir.Text = $script:Data.pageDir; $txtPageName.Text = $script:Data.pageName; $chkPageAdd.Checked = $script:Data.pageAdd; $txtPageLabel.Text = $script:Data.pageLabel; $txtPageToc.Text = $script:Data.pageToc
  Show-PageContents
  $txtBookUrl.Text = $script:Data.bookUrl; $txtBookCode.Text = $script:Data.bookCode; $txtBookDir.Text = $script:Data.bookDir; $txtBookNumbers.Text = $script:Data.bookNumbers; $chkBookReplace.Checked = $script:Data.bookReplace
  $mo = $null
  if ($script:Data.lastMonth -match '^(\d{4})-(\d{1,2})$') { $mo = Get-Date -Year ([int]$Matches[1]) -Month ([int]$Matches[2]) -Day 1 }
  else { $mo = (Get-Date -Day 1).AddMonths(3) }
  $numYear.Value = $mo.Year; $cboMonth.SelectedIndex = $mo.Month - 1
  $txtBible.Enabled = $chkLinks.Checked; $txtSong.Enabled = $chkLinks.Checked; $btnBible.Enabled = $chkLinks.Checked; $btnSong.Enabled = $chkLinks.Checked
  Show-PythonInfo
  $script:loading = $false
}
function Store-Settings {
  if ($script:loading) { return }
  $script:Data.address = $txtUrl.Text.Trim(); $script:Data.savedPage = $txtSaved.Text.Trim()
  $script:Data.outDir = $txtOut.Text.Trim(); $script:Data.outDirMwb = $txtOutMwb.Text.Trim(); $script:Data.openWord = $chkWord.Checked; $script:Data.openFolder = $chkFolder.Checked; $script:Data.saveHtm = $chkHtm.Checked; $script:Data.pdf = $chkPdf.Checked; $script:Data.epub = $chkEpub.Checked; $script:Data.readerAuto = $chkReader.Checked
  $script:Data.links = $chkLinks.Checked; $script:Data.bibleDir = $txtBible.Text.Trim(); $script:Data.songDir = $txtSong.Text.Trim()
  $script:Data.pythonExe = $txtPy.Text.Trim()
  $script:Data.monthDir = $txtMonthDir.Text.Trim()
  $script:Data.contentsFile = $txtContents.Text.Trim()
  $script:Data.pageUrl = $txtPageUrl.Text.Trim(); $script:Data.pageDir = $txtPageDir.Text.Trim(); $script:Data.pageName = $txtPageName.Text.Trim(); $script:Data.pageAdd = $chkPageAdd.Checked; $script:Data.pageLabel = $txtPageLabel.Text.Trim(); $script:Data.pageToc = $txtPageToc.Text.Trim()
  if ($cboPageSection.SelectedIndex -ge 0) { $script:Data.pageSection = [string]$cboPageSection.SelectedItem }
  Show-PageContents
  $script:Data.bookUrl = $txtBookUrl.Text.Trim(); $script:Data.bookCode = $txtBookCode.Text.Trim(); $script:Data.bookDir = $txtBookDir.Text.Trim(); $script:Data.bookNumbers = $txtBookNumbers.Text.Trim(); $script:Data.bookReplace = $chkBookReplace.Checked
  if ($cboMonth.SelectedIndex -ge 0) { $script:Data.lastMonth = ('{0}-{1:00}' -f [int]$numYear.Value, ($cboMonth.SelectedIndex + 1)) }
  $txtBible.Enabled = $chkLinks.Checked; $txtSong.Enabled = $chkLinks.Checked; $btnBible.Enabled = $chkLinks.Checked; $btnSong.Enabled = $chkLinks.Checked
  Save-Settings
}
function Show-PythonInfo {
  $py = Find-Python
  if ($py) { $lblPy.Text = $py[0]; $lblPy.ForeColor = [Drawing.Color]::Black }
  else { $lblPy.Text = 'Not found - install Python from python.org (tick "Add python.exe to PATH"), or choose python.exe below.'; $lblPy.ForeColor = [Drawing.Color]::Firebrick }
}
foreach ($t in @($txtUrl, $txtSaved, $txtOut, $txtOutMwb, $txtBible, $txtSong, $txtMonthDir, $txtContents, $txtBookUrl, $txtBookCode, $txtBookDir, $txtBookNumbers)) { $t.Add_Leave({ Store-Settings }) }
$txtPy.Add_Leave({ Store-Settings; Show-PythonInfo })
foreach ($c in @($chkWord, $chkFolder, $chkLinks, $chkHtm, $chkPdf, $chkEpub, $chkBookReplace, $chkReader)) { $c.Add_CheckedChanged({ Store-Settings }) }

function Refresh-List {
  $lst.BeginUpdate(); $lst.Items.Clear()
  foreach ($m in $script:Data.made) {
    $mark = $(if (Test-Path -LiteralPath $m.path) { '' } else { '  (file moved or deleted)' })
    [void]$lst.Items.Add($m.title + $mark)
  }
  $lst.EndUpdate()
}
function Current-Made { if ($lst.SelectedIndex -ge 0) { $script:Data.made[$lst.SelectedIndex] } else { $null } }
function Remember-Made([string]$path, [string]$title, [string]$url) {
  if (-not $title) { $title = [IO.Path]::GetFileNameWithoutExtension($path) }
  for ($i = $script:Data.made.Count - 1; $i -ge 0; $i--) { if ($script:Data.made[$i].path -eq $path) { $script:Data.made.RemoveAt($i) } }
  $script:Data.made.Insert(0, [pscustomobject]@{ title = $title; path = $path; url = $url; made = (Get-Date -Format 'yyyy-MM-dd HH:mm') })
  while ($script:Data.made.Count -gt 300) { $script:Data.made.RemoveAt($script:Data.made.Count - 1) }
  Save-Settings; Refresh-List
  $lst.SelectedIndex = 0
}

function Is-JwLink([string]$s) { $s -match '^https?://(www\.|wol\.)?jw\.org/\S+$' }
function Get-Addresses([string]$text) { @($text -split '\s+' | Where-Object { Is-JwLink $_ }) }
function Fill-FromClipboard {
  try {
    $c = [Windows.Forms.Clipboard]::GetText().Trim()
    # only a link copied since last time, so an address you typed is not overwritten
    if ($c -eq $script:lastClip) { return }
    $script:lastClip = $c
    if ((Is-JwLink $c) -and $c -match '/library/books/|/bible-teachings/bible-verses/') {
      if ($c -ne $txtBookUrl.Text.Trim()) { $txtBookUrl.Text = $c; Store-Settings; $status.Text = 'Filled in the book address you copied (Create a Book tab).' }
      return
    }
    $have = @(Get-Addresses $txtUrl.Text)
    if ((Is-JwLink $c) -and ($have -notcontains $c)) {
      # a fresh start after the last Make; otherwise add it under the ones already there
      if (-not $have.Count -or $txtUrl.Text -eq $script:lastMadeText) { $txtUrl.Text = $c; $status.Text = 'Filled in the jw.org address you copied.' }
      else { $txtUrl.Text = ($have + $c) -join "`r`n"; $status.Text = 'Added the jw.org address you copied (' + ($have.Count + 1) + ' addresses).' }
      Store-Settings
    }
  } catch { }
}
$form.Add_Activated({ if (-not $script:running) { Fill-FromClipboard } })

# =====================================================================================
#  Running Python
# =====================================================================================
$script:running = $false; $script:runner = $null; $script:stopAsked = $false; $script:lastClip = $null; $script:lastMadeText = $null
function Invoke-Python([string]$arguments, [scriptblock]$onLine) {
  # Runs Python with the arguments; calls $onLine for each line it prints. Returns the exit code.
  $py = Find-Python
  if (-not $py) { throw 'Python was not found. See the Python tab.' }
  $script:runner = New-Object WsbRunner
  $script:runner.Start($py[0], ($py[1] + ' ' + $arguments), $PSScriptRoot)
  while ($true) {
    $done = $script:runner.Finished()
    $line = $script:runner.Next()
    while ($null -ne $line) { & $onLine $line; $line = $script:runner.Next() }
    if ($done) { break }
    [Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 40
  }
  $code = $script:runner.P.ExitCode
  $script:runner = $null
  $code
}
function Set-Busy([bool]$busy) {
  $script:running = $busy
  foreach ($c in @($btnMake, $btnLAgain, $btnLibs, $btnTestPy, $btnReader)) { $c.Enabled = -not $busy }
  $btnStop.Enabled = $busy
  $form.Cursor = $(if ($busy) { 'AppStarting' } else { 'Default' })
}

function Install-Libraries {
  $py = Find-Python
  if (-not $py) { Write-Log 'Python was not found, so the add-ons cannot be installed. See the Python tab.' 'Firebrick'; return $false }
  Write-Log "Installing the add-ons: $Libraries" 'Navy'
  $status.Text = 'Installing the Python add-ons (this needs the internet and can take a minute)...'
  Set-Busy $true
  try {
    $code = Invoke-Python ("-m pip install --upgrade --disable-pip-version-check $Libraries") {
      param($l)
      $l = $l -replace '^STDERR\t', ''
      if ($l -match 'Successfully installed|Requirement already satisfied: (requests|beautifulsoup4|python-docx) ') { Write-Log ('  ' + $l) 'DarkGreen' }
      elseif ($l -match 'ERROR|error:') { Write-Log ('  ' + $l) 'Firebrick' }
      elseif ($l -match '^(Collecting|Installing)') { Write-Log ('  ' + $l) 'DimGray' }
    }
  } finally { Set-Busy $false }
  if ($code -eq 0) { Write-Log 'The add-ons are installed.' 'DarkGreen'; $status.Text = 'Add-ons installed.'; return $true }
  Write-Log "pip stopped with code $code - see the red lines above." 'Firebrick'
  $false
}

function Make-Article([string]$url, [string]$savedPage, [string]$month = '', [string]$book = '', [string]$bookPage = '', [string]$page = '') {
  if ($script:running) { return }
  Store-Settings
  if (-not (Test-Path -LiteralPath $Engine)) { Write-Log "The engine file is missing: $Engine - run Install.cmd again." 'Firebrick'; return }
  $script:pageContents = $false
  if ($page) {
    if (-not (Is-JwLink $page)) { $tabs.SelectedTab = $tabPage; $txtPageUrl.Focus(); [void][Windows.Forms.MessageBox]::Show($form, 'Paste the address of the page on jw.org or wol.jw.org first.', $AppName); return }
    if (-not $script:Data.pageDir) { $tabs.SelectedTab = $tabPage; [void][Windows.Forms.MessageBox]::Show($form, 'Choose the "Save in" folder for the page first.', $AppName); return }
    if ($script:Data.pageAdd) {
      if (-not $script:Data.contentsFile -or -not (Test-Path -LiteralPath $script:Data.contentsFile)) { $tabs.SelectedTab = $tabPage; [void][Windows.Forms.MessageBox]::Show($form, 'Choose your Contents document (Browse... next to Contents), or untick "Add a link to it on my Contents page".', $AppName); return }
      if ($cboPageSection.SelectedIndex -lt 0) { $tabs.SelectedTab = $tabPage; [void][Windows.Forms.MessageBox]::Show($form, 'Choose the section of your Contents page for the link.', $AppName); return }
    }
    if (-not (Test-Path -LiteralPath $script:Data.pageDir)) { try { [void](New-Item -ItemType Directory -Path $script:Data.pageDir) } catch { Write-Log "Can't make the folder $($script:Data.pageDir) : $($_.Exception.Message)" 'Firebrick'; return } }
  } elseif ($bookPage) {
  } elseif ($book) {
    if (-not (Is-JwLink $book)) { $tabs.SelectedTab = $tabBook; [void][Windows.Forms.MessageBox]::Show($form, 'Paste the jw.org address of the book''s contents page first.', $AppName); return }
  } elseif ($month) {
    if (-not $script:Data.monthDir) { $tabs.SelectedTab = $tabMonth; [void][Windows.Forms.MessageBox]::Show($form, 'Choose the folder for the month pages first.', $AppName); return }
  } elseif ($savedPage) {
    if (-not (Test-Path -LiteralPath $savedPage)) { [void][Windows.Forms.MessageBox]::Show($form, "The saved page can't be found:`n$savedPage", $AppName); return }
  } elseif (-not (Get-Addresses $url).Count) {
    $tabs.SelectedTab = $tabArticle; $txtUrl.Focus()
    [void][Windows.Forms.MessageBox]::Show($form, 'Paste the jw.org address of the study article or workbook week (or of a whole issue) first.', $AppName); return
  }
  $out = $script:Data.outDir
  if (-not $out) { $out = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Watchtower Study'; $txtOut.Text = $out; Store-Settings }
  $outMwb = $script:Data.outDirMwb
  if (-not $outMwb) { $outMwb = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Meeting Workbook'; $txtOutMwb.Text = $outMwb; Store-Settings }
  $script:bookInfo = $null
  if ($page) {
    $a = (Q $Engine) + ' --progress --page ' + (Q $page) + ' --page-dir ' + (Q $script:Data.pageDir) + ' --rules ' + (Q $SettingsFile)
    if ($script:Data.pageName) { $a += ' --page-name ' + (Q $script:Data.pageName) }
    if ($script:Data.pageToc) { $a += ' --toc ' + (Q $script:Data.pageToc) }
    if ($script:Data.pageAdd) {
      $a += ' --add-to ' + (Q $script:Data.contentsFile) + ' --section ' + (Q ([string]$cboPageSection.SelectedItem)) + ' --backup-dir ' + (Q (Join-Path $AppDir 'Backups'))
      if ($script:Data.pageLabel) { $a += ' --label ' + (Q $script:Data.pageLabel) }
    }
    if ($script:Data.links) { $a += ' --bible-dir ' + (Q $script:Data.bibleDir) + ' --song-dir ' + (Q $script:Data.songDir) } else { $a += ' --no-links --song-dir ' + (Q $script:Data.songDir) }
    $url = $page; $out = $script:Data.pageDir
  } elseif ($bookPage) {
    $a = (Q $Engine) + ' --progress --book-page ' + (Q $bookPage) + ' --book-dir ' + (Q $savedPage) + ' --rules ' + (Q $SettingsFile)
    # the chapter keeps its numbered name (Bible Verses Explained uses the built-in ijwbv list)
    $codeFor = $(if ($bookPage -match '/bible-teachings/bible-verses/') { 'ijwbv' } else { $script:Data.bookCode })
    if ($codeFor) { $a += ' --code ' + (Q $codeFor) }
    if ($script:Data.bookNumbers -and $codeFor -eq $script:Data.bookCode) { $a += ' --numbers ' + (Q $script:Data.bookNumbers) }
    if ($script:Data.links) { $a += ' --bible-dir ' + (Q $script:Data.bibleDir) + ' --song-dir ' + (Q $script:Data.songDir) } else { $a += ' --no-links --song-dir ' + (Q $script:Data.songDir) }
    $url = $bookPage; $savedPage = ''
  } elseif ($book) {
    $a = (Q $Engine) + ' --progress --book ' + (Q $book) + ' --rules ' + (Q $SettingsFile)
    if ($script:Data.bookCode) { $a += ' --code ' + (Q $script:Data.bookCode) }
    if ($script:Data.bookNumbers) { $a += ' --numbers ' + (Q $script:Data.bookNumbers) }
    if ($script:Data.bookDir) { $a += ' --book-dir ' + (Q $script:Data.bookDir) }
    if ($script:Data.bookReplace) { $a += ' --replace' }
    if ($script:Data.links) { $a += ' --bible-dir ' + (Q $script:Data.bibleDir) + ' --song-dir ' + (Q $script:Data.songDir) } else { $a += ' --no-links --song-dir ' + (Q $script:Data.songDir) }
    $url = $book
  } elseif ($month) {
    $a = (Q $Engine) + ' --progress --month ' + $month + ' --month-dir ' + (Q $script:Data.monthDir) + ' --out ' + (Q $out) + ' --out-mwb ' + (Q $outMwb)
    $url = 'month:' + $month
  } else {
  # make only the folders these addresses will use
  $urls = @(Get-Addresses $url)
  $isMwb = $(if ($savedPage) { $savedPage -match '(?i)meeting|mwb|workbook' } else { @($urls | Where-Object { $_ -notmatch 'jw-meeting-workbook' }).Count -eq 0 })
  $anyMwb = @($urls | Where-Object { $_ -match 'jw-meeting-workbook' }).Count -gt 0
  $need = $(if ($savedPage) { @($out, $outMwb) } elseif ($isMwb) { $outMwb } elseif ($anyMwb) { @($out, $outMwb) } else { $out })
  foreach ($o in @($need)) {
    if (-not (Test-Path -LiteralPath $o)) { try { [void](New-Item -ItemType Directory -Path $o) } catch { Write-Log "Can't make the folder $o : $($_.Exception.Message)" 'Firebrick'; return } }
  }
  if ($isMwb) { $out = $outMwb }

  $a = (Q $Engine) + ' --progress --out ' + (Q $script:Data.outDir) + ' --out-mwb ' + (Q $outMwb)
  if ($script:Data.pdf -and -not $savedPage) { $a += ' --pdf' }
  if ($script:Data.epub -and -not $savedPage) { $a += ' --epub' }
  $a += ' --rules ' + (Q $SettingsFile)
  if ($script:Data.links) { $a += ' --bible-dir ' + (Q $script:Data.bibleDir) + ' --song-dir ' + (Q $script:Data.songDir) } else { $a += ' --no-links' }
  if ($savedPage) { $a += ' --html ' + (Q $savedPage); if ($urls.Count) { $a += ' ' + (Q $urls[0]) } } else { $a += ' ' + (($urls | ForEach-Object { Q $_ }) -join ' ') }
  }

  if (-not $month -and -not $book -and -not $bookPage -and -not $page) { $script:lastMadeText = $txtUrl.Text }
  $log.Clear()
  Write-Log ("Making: " + $(if ($page) { $page } elseif ($bookPage) { $bookPage } elseif ($book) { 'the book at ' + $book } elseif ($month) { 'the month page for ' + $cboMonth.Text + ' ' + $numYear.Value } elseif ($savedPage) { $savedPage } else { $urls -join '  +  ' })) 'Navy'
  $prog.Value = 0; $script:pct = 0; $script:watch = [Diagnostics.Stopwatch]::StartNew()
  $script:saved = New-Object System.Collections.ArrayList
  $script:missing = ''; $script:errorText = ''; $script:stopAsked = $false
  $clock.Start(); Set-Busy $true
  try {
    $code = Invoke-Python $a {
      param($l)
      $parts = $l -split "`t"
      switch ($parts[0]) {
        'PROGRESS' { Set-Progress $parts[2] ([int]$parts[1]) }
        'LOG'      { Write-Log ($parts[1..($parts.Count - 1)] -join ' ') 'Black' }
        'SAVED'    {
          $p = [IO.Path]::GetFullPath($(if ([IO.Path]::IsPathRooted($parts[1])) { $parts[1] } else { Join-Path $out $parts[1] }))
          $t = $(if ($parts.Count -gt 2) { $parts[2] } else { '' })
          [void]$script:saved.Add($p)
          $src = $(if ($parts.Count -gt 3 -and $parts[3]) { $parts[3] } elseif ($savedPage) { '' } else { $url })
          Remember-Made $p $t $src
          Write-Log ("Saved: " + [IO.Path]::GetFileName($p)) 'DarkGreen'
        }
        'PDF'      { }
        'BOOK'     { $script:bookInfo = $parts }
        'CONTENTS' { $script:pageContents = $true }
        'MISSING'  { $script:missing = $parts[1] }
        'ERROR'    { $script:errorText = ($parts[1..($parts.Count - 1)] -join ' '); Write-Log $script:errorText 'Firebrick' }
        'STDERR'   { $e = ($parts[1..($parts.Count - 1)] -join ' '); if ($e.Trim()) { Write-Log $e 'Firebrick' } }
        default    { if ($l.Trim()) { Write-Log $l 'DimGray' } }
      }
    }
  } catch {
    Write-Log $_.Exception.Message 'Firebrick'; $code = -1
  } finally {
    $clock.Stop(); Set-Busy $false
  }

  if ($script:missing) {
    Write-Log "Python is missing the add-on '$($script:missing)'." 'Firebrick'
    $ans = [Windows.Forms.MessageBox]::Show($form, "Python needs some add-ons before it can make articles (requests, beautifulsoup4 and python-docx).`n`nInstall them now? This needs the internet and takes about a minute.", $AppName, 'YesNo', 'Question')
    if ($ans -eq 'Yes' -and (Install-Libraries)) { if ($page) { Make-Article '' '' '' '' '' $page } else { Make-Article $(if ($month -or $book) { '' } else { $url }) $savedPage $month $book } }
    return
  }
  if ($script:stopAsked) { $lblPct.Text = 'Stopped'; $status.Text = ''; Write-Log 'Stopped.' 'DarkOrange'; return }
  if ($code -ne 0 -or $script:saved.Count -eq 0) {
    $lblPct.Text = 'Not finished - see the log'; $status.Text = ''
    if (-not $script:errorText) { Write-Log "It stopped without saving a file (code $code)." 'Firebrick' }
    return
  }
  $prog.Value = 100; $script:pct = 100; Update-Clock
  $lblPct.Text = ('Done - {0} Word file{1} in {2}' -f $script:saved.Count, $(if ($script:saved.Count -eq 1) { '' } else { 's' }), (Format-Span $script:watch.Elapsed))
  $status.Text = $out
  if ($book -and $script:bookInfo) { Add-BookLinksRow $script:bookInfo[1] $script:bookInfo[2] }
  if ($script:Data.saveHtm) {
    $docs = @($script:saved | Where-Object { $_ -match '\.docx$' })
    # the Contents page's web page too, so its new link is in the .htm the reader uses
    if ($page -and $script:pageContents) { $docs += $script:Data.contentsFile }
    if ($docs.Count) { Save-WebPages $docs }
  }
  if ($page -and $script:pageContents) { Write-Log ('Link added to the ' + [string]$cboPageSection.SelectedItem + ' section of ' + [IO.Path]::GetFileName($script:Data.contentsFile)) 'DarkGreen' }
  if ($script:Data.openFolder) { try { Start-Process explorer.exe ('/select,"' + $script:saved[0] + '"') } catch { } }
  if ($script:Data.openWord) {
    if ($script:saved.Count -le 3) { foreach ($p in $script:saved) { try { Start-Process -FilePath $p } catch { Write-Log "Couldn't open $p : $($_.Exception.Message)" 'Firebrick' } } }
    else { Write-Log "$($script:saved.Count) files made - open them from the list on the left." 'Navy' }
  }
  if ($script:Data.readerAuto) { Start-ReaderBuild }
}
# Save Word files as "Web Page, Filtered" (.htm), using Word in the background.
function Save-WebPages([string[]]$paths) {
  $wdFormatFilteredHTML = 10
  $missing = [Type]::Missing
  $word = $null; $ours = $false
  try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { }
  if (-not $word) {
    try { $word = New-Object -ComObject Word.Application; $ours = $true }
    catch { Write-Log "Word could not be started, so no web pages were saved: $($_.Exception.Message)" 'Firebrick'; return }
    $word.Visible = $false
    $word.DisplayAlerts = 0
  }
  $status.Text = 'Saving web pages with Word...'
  Set-Busy $true
  try {
    foreach ($p in $paths) {
      [Windows.Forms.Application]::DoEvents()
      $htm = [IO.Path]::ChangeExtension($p, '.htm')
      $doc = $null
      try {
        # a file you have open in Word is left alone (it may have changes you haven't saved)
        $open = $false
        foreach ($d in @($word.Documents)) { if ($d.FullName -eq $p) { $open = $true } }
        if ($open) { Write-Log ("Skipped " + [IO.Path]::GetFileName($p) + " - it is open in Word. Close it and click 'Save web page'.") 'DarkOrange'; continue }
        $mine = $true
        # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, ... Visible (12th)
        $doc = $word.Documents.Open($p, $false, $true, $false, $missing, $missing, $missing, $missing, $missing, $missing, $missing, $false)
        $doc.SaveAs2($htm, $wdFormatFilteredHTML)
        $doc.Close(0)
        $doc = $null
        Write-Log ("Web page saved: " + [IO.Path]::GetFileName($htm)) 'DarkGreen'
      } catch {
        Write-Log ("Couldn't save " + [IO.Path]::GetFileName($htm) + ": " + $_.Exception.Message) 'Firebrick'
        if ($doc -and $mine) { try { $doc.Close(0) } catch { } }
      }
    }
  } finally {
    if ($ours) { try { $word.Quit(0) } catch { } }
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch { }
    Set-Busy $false
    $status.Text = ''
  }
}
# =====================================================================================
#  Pocket Bible Reader Builder: rebuild the reader book(s) with its -BuildAll switch
# =====================================================================================
function Find-ReaderBuilder {
  foreach ($c in @($script:Data.readerPs1, (Join-Path $env:LOCALAPPDATA 'Programs\Pocket Bible Reader Builder\Pocket Bible Reader Builder.ps1'))) {
    if ($c -and (Test-Path -LiteralPath $c)) { return $c }
  }
  $null
}
function Start-ReaderBuild {
  if ($script:running) { return }
  # inside Pocket Bible & Meeting Builder: the Reader half builds, in its own half of the window
  if ($HostHooks -and $HostHooks.BuildReader) { if (& $HostHooks.BuildReader) { return } }
  $ps1 = Find-ReaderBuilder
  if (-not $ps1) { Write-Log 'Pocket Bible Reader Builder was not found, so the reader book was not rebuilt. (Expected in %LOCALAPPDATA%\Programs\Pocket Bible Reader Builder.)' 'Firebrick'; return }
  $logFile = Join-Path $env:APPDATA 'Pocket Reader Builder\automatic builds.log'
  $start = $(if (Test-Path -LiteralPath $logFile) { (Get-Item -LiteralPath $logFile).Length } else { 0 })
  Write-Log 'Rebuilding your Pocket Bible Reader book(s)...' 'Navy'
  $status.Text = 'Pocket Bible Reader Builder is rebuilding the reader book(s)...'
  $prog.Style = 'Marquee'
  Set-Busy $true
  $script:readerProc = $null
  try {
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:readerProc = Start-Process -FilePath $psExe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + $ps1 + '"'), '-BuildAll') -WindowStyle Hidden -PassThru
    $pos = $start
    $show = {
      if (-not (Test-Path -LiteralPath $logFile)) { return }
      try {
        $fs = New-Object IO.FileStream($logFile, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
        try {
          if ($fs.Length -lt $script:readerPos) { $script:readerPos = 0 }
          [void]$fs.Seek($script:readerPos, 'Begin')
          $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
          $txt = $sr.ReadToEnd(); $script:readerPos = $fs.Position
        } finally { $fs.Dispose() }
        foreach ($ln in ($txt -split "`r?`n")) {
          if (-not $ln.Trim()) { continue }
          $msg = $ln -replace '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}\s+', ''
          Write-Log ('  ' + $msg) $(if ($msg -match '(?i)failed|missing|error') { 'Firebrick' } elseif ($msg -match '(?i) built|finished') { 'DarkGreen' } else { 'DimGray' })
        }
      } catch { }
    }
    $script:readerPos = $pos
    while (-not $script:readerProc.HasExited) {
      & $show
      [Windows.Forms.Application]::DoEvents()
      Start-Sleep -Milliseconds 200
    }
    & $show
    if ($script:readerStopped) { Write-Log 'Reader rebuild stopped.' 'DarkOrange' }
    elseif ($script:readerProc.ExitCode -eq 0) { Write-Log 'Pocket Bible Reader book(s) up to date.' 'DarkGreen'; $status.Text = 'Reader book(s) up to date.' }
    else { Write-Log ("Pocket Bible Reader Builder stopped with code " + $script:readerProc.ExitCode + " - open it to see more.") 'Firebrick' }
  } catch {
    Write-Log ("Could not start Pocket Bible Reader Builder: " + $_.Exception.Message) 'Firebrick'
  } finally {
    $prog.Style = 'Continuous'
    $script:readerProc = $null; $script:readerStopped = $false
    Set-Busy $false
  }
}
$btnReader.Add_Click({ Start-ReaderBuild })

$clock = New-Object Windows.Forms.Timer
$clock.Interval = 1000
$clock.Add_Tick({ Update-Clock })

# =====================================================================================
#  Buttons
# =====================================================================================
$btnMake.Add_Click({
  Store-Settings
  if ($tabs.SelectedTab -eq $tabBook) { Make-Article '' '' '' $txtBookUrl.Text.Trim(); return }
  if ($tabs.SelectedTab -eq $tabPage) { Make-Article '' '' '' '' '' $txtPageUrl.Text.Trim(); return }
  $books = @(Get-Addresses $txtUrl.Text | Where-Object { $_ -match '/library/books/|/bible-teachings/bible-verses/' })
  if ($books.Count) {
    $rest = @(Get-Addresses $txtUrl.Text | Where-Object { $_ -notmatch '/library/books/|/bible-teachings/bible-verses/' })
    $txtUrl.Text = $rest -join "`r`n"
    $txtBookUrl.Text = $books[0]; Store-Settings
    $tabs.SelectedTab = $tabBook
    [void][Windows.Forms.MessageBox]::Show($form, "That address is a book:`n$($books[0])`n`nIt has been moved to the Create a Book tab. Check the abbreviation and the Save in folder there, then click Create book.", $AppName)
    return
  }
  Make-Article $txtUrl.Text.Trim() $txtSaved.Text.Trim()
})
$txtUrl.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; $btnMake.PerformClick() } })
$btnStop.Add_Click({
  if ($script:runner) { $script:stopAsked = $true; $script:runner.Stop() }
  if ($script:readerProc -and -not $script:readerProc.HasExited) { $script:readerStopped = $true; try { $script:readerProc.Kill() } catch { } }
})
$btnPaste.Add_Click({
  try {
    $c = [Windows.Forms.Clipboard]::GetText().Trim()
    if (-not $c) { return }
    $have = @(Get-Addresses $txtUrl.Text)
    if ($have.Count -and (Is-JwLink $c) -and ($have -notcontains $c)) { $txtUrl.Text = ($have + $c) -join "`r`n" }
    else { $txtUrl.Text = $c }
    Store-Settings
  } catch { }
})
$btnJw.Add_Click({ Start-Process 'https://www.jw.org/en/library/magazines/' })
$btnMwb.Add_Click({ Start-Process 'https://www.jw.org/en/library/jw-meeting-workbook/' })
$btnSaved.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Saved web pages (*.htm;*.html)|*.htm;*.html'; $d.InitialDirectory = Get-BrowseStart
  if ($d.ShowDialog($form) -eq 'OK') { $txtSaved.Text = $d.FileName; Store-Settings }
})
# Browse... always opens at your Theocratic folder (browseStart in the settings), from where you can go anywhere.
function Get-BrowseStart {
  foreach ($c in @($script:Data.browseStart, 'W:\Skydrive\Docs\Theocratic')) { if ($c -and (Test-Path -LiteralPath $c)) { return $c } }
  [Environment]::GetFolderPath('MyDocuments')
}
function Pick-Folder($textBox, [string]$what) {
  $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = $what
  $d.ShowNewFolderButton = $true
  $d.SelectedPath = Get-BrowseStart
  if ($d.ShowDialog($form) -eq 'OK') { $textBox.Text = $d.SelectedPath; Store-Settings }
}
$btnOut.Add_Click({ Pick-Folder $txtOut 'Where should Watchtower Study articles be saved?' })
$btnOutMwb.Add_Click({ Pick-Folder $txtOutMwb 'Where should Meeting Workbook weeks be saved?' })
$btnBible.Add_Click({ Pick-Folder $txtBible 'The folder with Genesis.htm ... Revelation.htm' })
$btnSong.Add_Click({ Pick-Folder $txtSong 'The folder with the song files 1.htm, 2.htm ...' })
function Open-Folder([string]$o) {
  $o = $o.Trim()
  if ($o -and (Test-Path -LiteralPath $o)) { Start-Process explorer.exe ('"' + $o + '"') }
  else { [void][Windows.Forms.MessageBox]::Show($form, 'That folder does not exist yet. It is made with the first file saved there.', $AppName) }
}
$btnOutOpen.Add_Click({ Open-Folder $txtOut.Text })
$btnOutMwbOpen.Add_Click({ Open-Folder $txtOutMwb.Text })
$btnPy.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'python.exe|python.exe'
  if ($d.ShowDialog($form) -eq 'OK') { $txtPy.Text = $d.FileName; Store-Settings; Show-PythonInfo }
})
$btnLibs.Add_Click({ [void](Install-Libraries) })
$btnTestPy.Add_Click({
  Set-Busy $true
  try {
    $script:pyLines = @()
    $code = Invoke-Python ((Q $Engine) + ' --version') { param($l) $script:pyLines += $l }
    $joined = ($script:pyLines -join ' ')
    if ($joined -match 'VERSION\t(\S+)') { Write-Log ("Python works, the add-ons are installed, and the engine is version " + $Matches[1] + '.') 'DarkGreen' }
    elseif ($joined -match 'MISSING') { Write-Log 'Python works, but the add-ons are missing. Click "Install or update the add-ons".' 'Firebrick' }
    else { Write-Log ("Python answered: " + $joined + " (code $code)") 'Firebrick' }
  } catch { Write-Log $_.Exception.Message 'Firebrick' } finally { Set-Busy $false }
})
$btnCheckLinks.Add_Click({
  Store-Settings
  $bd = $script:Data.bibleDir; $sd = $script:Data.songDir; $ok = $true
  if (-not (Test-Path -LiteralPath $bd)) { Write-Log "Bible books folder not found: $bd" 'Firebrick'; $ok = $false }
  else {
    $books = @('Genesis', 'Exodus', 'Leviticus', 'Numbers', 'Deuteronomy', 'Joshua', 'Judges', 'Ruth', '1Samuel', '2Samuel', '1Kings', '2Kings', '1Chronicles', '2Chronicles', 'Ezra', 'Nehemiah', 'Esther', 'Job', 'Psalms', 'Proverbs', 'Ecclesiastes', 'Song of Solomon', 'Isaiah', 'Jeremiah', 'Lamentations', 'Ezekiel', 'Daniel', 'Hosea', 'Joel', 'Amos', 'Obadiah', 'Jonah', 'Micah', 'Nahum', 'Habakkuk', 'Zephaniah', 'Haggai', 'Zechariah', 'Malachi', 'Matthew', 'Mark', 'Luke', 'John', 'Acts', 'Romans', '1Corinthians', '2Corinthians', 'Galatians', 'Ephesians', 'Philippians', 'Colossians', '1Thessalonians', '2Thessalonians', '1Timothy', '2Timothy', 'Titus', 'Philemon', 'Hebrews', 'James', '1Peter', '2Peter', '1John', '2John', '3John', 'Jude', 'Revelation')
    $miss = @($books | Where-Object { -not (Test-Path -LiteralPath (Join-Path $bd ($_ + '.htm'))) })
    if ($miss.Count) { Write-Log ("Bible book files the links would point to but are not in that folder: " + ($miss -join ', ')) 'Firebrick'; $ok = $false }
    else { Write-Log 'All 66 Bible book files are there.' 'DarkGreen' }
  }
  if (-not (Test-Path -LiteralPath (Join-Path $sd '1.htm'))) { Write-Log "Song file 1.htm not found in: $sd" 'Firebrick'; $ok = $false }
  else { Write-Log ("Song files found (" + @(Get-ChildItem -LiteralPath $sd -Filter '*.htm' -ErrorAction SilentlyContinue).Count + " .htm files).") 'DarkGreen' }
  $booksDir = Split-Path -Parent $sd
  $lmd = 'Love People' + [char]0x2014 + 'Make Disciples'
  $lff = 'Enjoy Life Forever' + [char]0x2014 + 'Introductory Bible Lessons'
  foreach ($c in @(@('Apply Yourself to Reading and Teaching', 'Apply Yourself to Reading and Teaching.htm'), @($lmd, 'lesson 3.htm'), @('Walk Courageously With God', '1.htm'), @($lff, 'lesson 01.htm'), @('', 'Abbreviations Of Publication Titles.htm'))) {
    $f = $(if ($c[0]) { Join-Path (Join-Path $booksDir $c[0]) $c[1] } else { Join-Path $booksDir $c[1] })
    if (Test-Path -LiteralPath $f) { Write-Log ("Workbook link target found: " + $f) 'DarkGreen' } else { Write-Log ("Workbook link target not found: " + $f) 'Firebrick'; $ok = $false }
  }
  if ($ok) { $status.Text = 'Links: all the folders look right.' }
})

$btnWord.Add_Click({
  $m = Current-Made
  if (-not $m) { [void][Windows.Forms.MessageBox]::Show($form, 'Make an article first, or choose one in the list.', $AppName); return }
  if (Test-Path -LiteralPath $m.path) { Start-Process -FilePath $m.path } else { Write-Log "That file is no longer there: $($m.path)" 'Firebrick' }
})
$btnShow.Add_Click({
  $m = Current-Made
  if ($m -and (Test-Path -LiteralPath $m.path)) { Start-Process explorer.exe ('/select,"' + $m.path + '"') }
  elseif (Test-Path -LiteralPath $script:Data.outDir) { Start-Process explorer.exe ('"' + $script:Data.outDir + '"') }
})
$btnWeb.Add_Click({
  $m = Current-Made
  $u = $(if ($m -and $m.url -and $m.url -notmatch '^month:') { $m.url } else { $txtUrl.Text.Trim() })
  if (Is-JwLink $u) { Start-Process $u } else { Start-Process 'https://www.jw.org/en/library/magazines/' }
})
$btnLOpen.Add_Click({ $btnWord.PerformClick() })
$lst.Add_DoubleClick({ $btnWord.PerformClick() })
$btnLShow.Add_Click({ $btnShow.PerformClick() })
$btnMonth.Add_Click({
  if ($cboMonth.SelectedIndex -lt 0) { return }
  Store-Settings
  Make-Article '' '' ('{0}-{1:00}' -f [int]$numYear.Value, ($cboMonth.SelectedIndex + 1))
})
# After Create book: a Book links row for the abbreviation, unless there is one already.
function Add-BookLinksRow([string]$folder, [string]$code) {
  if (-not $code) { return }
  if (@($script:Data.bookLinks | Where-Object { $_.code -eq $code }).Count) { Write-Log "Book links already has a row for '$code' - left as it is." 'DimGray'; return }
  $booksDir = Split-Path -Parent $script:Data.songDir
  $rel = $(if ($folder.StartsWith($booksDir + '\', [StringComparison]::OrdinalIgnoreCase)) { $folder.Substring($booksDir.Length + 1) } else { $folder })
  $script:Data.bookLinks = @($script:Data.bookLinks) + [pscustomobject]@{ code = $code; folder = $rel; file = '* {n} - *.htm'; bookmark = 'BOX_{n}{x}* | par_{p}' }
  Save-Settings; Show-BookLinks
  Write-Log "Added '$code' to Book links (file '* {n} - *.htm'). Check it with Try a reference on the Book links tab." 'DarkGreen'
}
$btnBookNumbers.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Text files (*.txt)|*.txt|All files (*.*)|*.*'; $d.InitialDirectory = Get-BrowseStart
  if ($d.ShowDialog($form) -eq 'OK') { $txtBookNumbers.Text = $d.FileName; Store-Settings }
})
$btnBook.Add_Click({ Store-Settings; Make-Article '' '' '' $txtBookUrl.Text.Trim() })
$btnBookPaste.Add_Click({ try { $c = [Windows.Forms.Clipboard]::GetText().Trim(); if ($c) { $txtBookUrl.Text = $c; Store-Settings } } catch { } })
$btnBookDir.Add_Click({ Pick-Folder $txtBookDir 'Where should this book''s chapters be saved?' })
$btnContents.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Word documents (*.docx)|*.docx'; $d.InitialDirectory = Get-BrowseStart
  if ($d.ShowDialog($form) -eq 'OK') { $txtContents.Text = $d.FileName; Store-Settings }
})
$btnRoll.Add_Click({
  Store-Settings
  $cf = $script:Data.contentsFile
  if (-not $cf -or -not (Test-Path -LiteralPath $cf)) { [void][Windows.Forms.MessageBox]::Show($form, 'Choose your Contents document first (Browse...).', $AppName); return }
  if (-not $script:Data.monthDir) { [void][Windows.Forms.MessageBox]::Show($form, 'Choose the folder for the month pages first.', $AppName); return }
  $log.Clear()
  $script:rollOk = $false
  Set-Busy $true
  try {
    $code = Invoke-Python ((Q $Engine) + ' --progress --contents ' + (Q $cf) + ' --month-dir ' + (Q $script:Data.monthDir) + ' --backup-dir ' + (Q (Join-Path $AppDir 'Backups'))) {
      param($l)
      $parts = $l -split "`t"
      switch ($parts[0]) {
        'LOG'     { Write-Log ($parts[1..($parts.Count - 1)] -join ' ') 'Black' }
        'SAVED'   { $script:rollOk = $true; Write-Log ('Updated: ' + $parts[2]) 'DarkGreen' }
        'ERROR'   { Write-Log ($parts[1..($parts.Count - 1)] -join ' ') 'Firebrick' }
        'MISSING' { Write-Log 'Python is missing its add-ons - see the Python tab.' 'Firebrick' }
        'STDERR'  { $e = ($parts[1..($parts.Count - 1)] -join ' '); if ($e.Trim()) { Write-Log $e 'Firebrick' } }
      }
    }
  } catch { Write-Log $_.Exception.Message 'Firebrick' } finally { Set-Busy $false }
  if ($script:rollOk) {
    if ($script:Data.saveHtm) { Save-WebPages @($cf) }
    if ($script:Data.openWord) { try { Start-Process -FilePath $cf } catch { } }
    if ($script:Data.readerAuto) { Start-ReaderBuild }
  }
})
function Show-PageContents {
  $cf = $script:Data.contentsFile
  $lblPageContents.Text = $(if ($cf) { [IO.Path]::GetFileName($cf) } else { 'Not chosen yet (the same document as on the Month page tab)' })
  foreach ($c in @($cboPageSection, $btnPageSections, $txtPageLabel, $btnPageContents)) { $c.Enabled = $chkPageAdd.Checked }
}
# the sections down the left of your Contents document, read by the engine
function Load-Sections {
  $cboPageSection.Items.Clear()
  $cf = $script:Data.contentsFile
  if (-not $cf -or -not (Test-Path -LiteralPath $cf) -or $script:running) { return }
  $found = New-Object System.Collections.ArrayList
  try {
    [void](Invoke-Python ((Q $Engine) + ' --progress --list-sections ' + (Q $cf)) {
      param($l)
      $parts = $l -split "`t"
      if ($parts[0] -eq 'SECTION') { [void]$found.Add($parts[1]) }
      elseif ($parts[0] -eq 'ERROR') { Write-Log ($parts[1..($parts.Count - 1)] -join ' ') 'Firebrick' }
    })
  } catch { Write-Log $_.Exception.Message 'Firebrick' }
  foreach ($n in $found) { [void]$cboPageSection.Items.Add($n) }
  $i = $cboPageSection.Items.IndexOf($script:Data.pageSection)
  if ($i -ge 0) { $cboPageSection.SelectedIndex = $i } elseif ($cboPageSection.Items.Count) { $cboPageSection.SelectedIndex = 0 }
}
$btnPage.Add_Click({ Store-Settings; Make-Article '' '' '' '' '' $txtPageUrl.Text.Trim() })
$btnPagePaste.Add_Click({ try { $c = [Windows.Forms.Clipboard]::GetText().Trim(); if ($c) { $txtPageUrl.Text = $c; Store-Settings } } catch { } })
$btnPageDir.Add_Click({ Pick-Folder $txtPageDir 'Where should this page be saved?' })
$btnPageContents.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Word documents (*.docx)|*.docx'; $d.InitialDirectory = Get-BrowseStart
  if ($d.ShowDialog($form) -eq 'OK') { $txtContents.Text = $d.FileName; Store-Settings; Load-Sections }
})
$btnPageSections.Add_Click({ Load-Sections })
$chkPageAdd.Add_CheckedChanged({ Store-Settings })
$cboPageSection.Add_SelectedIndexChanged({ Store-Settings })
$txtPageUrl.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; $btnPage.PerformClick() } })
$btnMonthDir.Add_Click({ Pick-Folder $txtMonthDir 'Where should the month pages be saved?' })
$btnMonthOpen.Add_Click({ Open-Folder $txtMonthDir.Text })
$cboMonth.Add_SelectedIndexChanged({ Store-Settings })
$numYear.Add_ValueChanged({ Store-Settings })
$btnLAgain.Add_Click({
  $m = Current-Made
  if (-not $m) { return }
  if ($m.url -match '^month:(\d{4}-\d{2})$') { Make-Article '' '' $Matches[1]; return }
  if ($m.url -match '/library/books/|/bible-teachings/bible-verses/' -and $m.title -notmatch ' - contents$') {
    $dir = Split-Path -Parent $m.path
    # never back into the Watchtower or Workbook folder: use the Create a Book folder
    if (@($script:Data.outDir, $script:Data.outDirMwb) -contains $dir) {
      $dir = $script:Data.bookDir
      if (-not $dir) { $tabs.SelectedTab = $tabBook; [void][Windows.Forms.MessageBox]::Show($form, 'Choose the "Save in" folder for the book on the Create a Book tab first.', $AppName); return }
    }
    Make-Article '' $dir '' '' $m.url; return
  }
  if ($m.title -match ' - contents$') { [void][Windows.Forms.MessageBox]::Show($form, 'Use Create book on the Create a Book tab to make the contents page again.', $AppName); return }
  if (-not $m.url) { [void][Windows.Forms.MessageBox]::Show($form, 'That one was made from a saved page, so it has no jw.org address to fetch again.', $AppName); return }
  $txtUrl.Text = $m.url; $txtSaved.Text = ''; Store-Settings
  Make-Article $m.url ''
})
$btnTry.Add_Click({
  Store-BookLinks
  $t = $txtTry.Text.Trim()
  if (-not $t) { return }
  Set-Busy $true
  try {
    $code = Invoke-Python ((Q $Engine) + ' --progress --rules ' + (Q $SettingsFile) + ' --song-dir ' + (Q $script:Data.songDir) + ' --try ' + (Q $t)) {
      param($l)
      $parts = $l -split "`t"
      if ($parts[0] -eq 'LOG') { $x = ($parts[1..($parts.Count - 1)] -join ' '); Write-Log $x $(if ($x -match 'NOT|no Book links|Nothing|No matching') { 'Firebrick' } else { 'Black' }) }
      elseif ($parts[0] -eq 'MISSING') { Write-Log 'Python is missing its add-ons - see the Python tab.' 'Firebrick' }
    }
  } catch { Write-Log $_.Exception.Message 'Firebrick' } finally { Set-Busy $false }
})
$txtTry.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; $btnTry.PerformClick() } })
$btnLHtm.Add_Click({
  $m = Current-Made
  if (-not $m) { return }
  if ($m.path -notmatch '\.docx$') { [void][Windows.Forms.MessageBox]::Show($form, 'That one is already a web page.', $AppName); return }
  if (-not (Test-Path -LiteralPath $m.path)) { Write-Log "That file is no longer there: $($m.path)" 'Firebrick'; return }
  Save-WebPages @($m.path)
})
$btnLDel.Add_Click({
  $i = $lst.SelectedIndex
  if ($i -lt 0) { return }
  $ans = [Windows.Forms.MessageBox]::Show($form, "Remove '$($script:Data.made[$i].title)' from this list?`n`nThe Word file is not deleted - only the entry in this list.", 'Remove', 'YesNo', 'Question')
  if ($ans -ne 'Yes') { return }
  $script:Data.made.RemoveAt($i); Save-Settings; Refresh-List
  if ($lst.Items.Count) { $lst.SelectedIndex = [Math]::Min($i, $lst.Items.Count - 1) }
})
$lst.Add_SelectedIndexChanged({ $m = Current-Made; if ($m) { $status.Text = $m.path + $(if ($m.made) { '   (made ' + $m.made + ')' } else { '' }) } })
$btnAbFolder.Add_Click({ if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }; Start-Process explorer.exe ('"' + $AppDir + '"') })
$btnAbProg.Add_Click({ Start-Process explorer.exe ('"' + $PSScriptRoot + '"') })

# Drag a jw.org link or a saved .htm page onto the window.
$form.AllowDrop = $true
$form.Add_DragEnter({ if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop) -or $_.Data.GetDataPresent([Windows.Forms.DataFormats]::Text)) { $_.Effect = 'Copy' } })
$form.Add_DragDrop({
  if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) {
    $f = @([string[]]$_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) | Where-Object { $_ -match '\.html?$' } | Select-Object -First 1
    if ($f) { $txtSaved.Text = $f; Store-Settings; $tabs.SelectedTab = $tabArticle }
  } else {
    $t = ([string]$_.Data.GetData([Windows.Forms.DataFormats]::Text)).Trim()
    if (Is-JwLink $t) { $txtUrl.Text = $t; $txtSaved.Text = ''; Store-Settings; $tabs.SelectedTab = $tabArticle }
  }
})

$form.Add_FormClosing({
  if ($script:running) {
    $ans = [Windows.Forms.MessageBox]::Show($form, 'An article is still being made. Stop it and close?', $AppName, 'YesNo', 'Question')
    if ($ans -ne 'Yes') { $_.Cancel = $true; return }
    if ($script:runner) { $script:runner.Stop() }
  }
  Store-Settings
})

# Anything passed on the command line (a link, or a saved page dragged onto the .cmd)
foreach ($o in @($Open)) {
  if (-not $o) { continue }
  if ($o -match '\.html?$' -and (Test-Path -LiteralPath $o)) { $script:Data.savedPage = $o }
  elseif (Is-JwLink $o) { $script:Data.address = $o; $script:Data.savedPage = '' }
}

Show-Settings
Refresh-List
if ($lst.Items.Count) { $lst.SelectedIndex = 0 }
[void]$form.ShowDialog()

<#
  Pocket Bible Reader Builder
  A Windows program, like iSiloX, that turns Word web pages (.htm) into one book file
  for Pocket Bible Reader on iPhone, iPad, Android and Windows.

  - Keep a list of books, each with its own options (start page, link depth, pictures,
    reading font and layout, where to save).
  - Import your existing iSiloX lists (.ixl).
  - Build one book, or all of them.

  Start it with "Pocket Bible Reader Builder.cmd". You can also drag an .ixl or .htm file onto that.
  Your book list is kept in %APPDATA%\Pocket Reader Builder\books.json (same place as before)
#>
param([switch]$BuildAll, [switch]$Watch, [Parameter(ValueFromRemainingArguments = $true)][string[]]$Open)

$ErrorActionPreference = 'Stop'
# The builder's version. It is raised every time the builder changes; it shows in the window title
# and is written into every book, so Pocket Bible Reader's library shows which builder made it.
$AppVersion = '2.7.2'; $AppDate = '24 December 2026'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
# Fast ZIP writing and ready-made entries (compiled once when the builder starts)
if (-not ('PrZip' -as [type])) {
  Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Collections.Generic;

public class PrEntry { public int Method; public uint Crc; public long Size; public byte[] Data; }

public static class PrZip {
    static readonly uint[] Table = MakeTable();
    static uint[] MakeTable() {
        uint[] t = new uint[256];
        for (uint i = 0; i < 256; i++) { uint c = i; for (int k = 0; k < 8; k++) c = ((c & 1) != 0) ? (0xEDB88320u ^ (c >> 1)) : (c >> 1); t[i] = c; }
        return t;
    }
    public static uint Crc(byte[] d) {
        uint c = 0xFFFFFFFFu;
        for (int i = 0; i < d.Length; i++) c = Table[(c ^ d[i]) & 0xFF] ^ (c >> 8);
        return c ^ 0xFFFFFFFFu;
    }
    public static byte[] Deflate(byte[] d) {
        using (MemoryStream ms = new MemoryStream()) {
            using (DeflateStream ds = new DeflateStream(ms, CompressionLevel.Optimal, true)) { ds.Write(d, 0, d.Length); }
            return ms.ToArray();
        }
    }
    // Make a ready-to-store entry: compressed when that is smaller (pages), stored as is otherwise (photos)
    public static PrEntry Make(byte[] raw, bool pack) {
        PrEntry e = new PrEntry(); e.Crc = Crc(raw); e.Size = raw.LongLength;
        if (pack) { byte[] c = Deflate(raw); if (c.Length < raw.Length) { e.Method = 8; e.Data = c; return e; } }
        e.Method = 0; e.Data = raw; return e;
    }
    // Cache file: "PRZ1", method (1 byte), crc (4), size (8), data
    public static void Save(string path, PrEntry e) {
        string tmp = path + ".tmp";
        using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
        using (BinaryWriter w = new BinaryWriter(fs)) {
            w.Write(new byte[] { 80, 82, 90, 49 }); w.Write((byte)e.Method); w.Write(e.Crc); w.Write(e.Size); w.Write(e.Data);
        }
        if (File.Exists(path)) File.Delete(path);
        File.Move(tmp, path);
    }
    public static PrEntry Load(string path) {
        try {
            if (!File.Exists(path)) return null;
            byte[] b = File.ReadAllBytes(path);
            if (b.Length < 17 || b[0] != 80 || b[1] != 82 || b[2] != 90 || b[3] != 49) return null;
            PrEntry e = new PrEntry(); e.Method = b[4]; e.Crc = BitConverter.ToUInt32(b, 5); e.Size = BitConverter.ToInt64(b, 9);
            e.Data = new byte[b.Length - 17]; Buffer.BlockCopy(b, 17, e.Data, 0, e.Data.Length);
            return e;
        } catch { return null; }
    }
}

// Writes a standard ZIP file from ready-made entries, without compressing anything again
public class PrZipWriter : IDisposable {
    class Rec { public byte[] Name; public int Method; public uint Crc; public uint CSize; public uint USize; public uint Offset; }
    FileStream fs; BinaryWriter w; List<Rec> recs = new List<Rec>(); ushort dosTime, dosDate; bool done;
    public PrZipWriter(string path) {
        fs = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 20);
        w = new BinaryWriter(fs);
        DateTime n = DateTime.Now;
        dosTime = (ushort)((n.Hour << 11) | (n.Minute << 5) | (n.Second / 2));
        dosDate = (ushort)(((n.Year - 1980) << 9) | (n.Month << 5) | n.Day);
    }
    public void Add(string name, PrEntry e) {
        if (fs.Position > 0xFFFFFFF0L || e.Data.LongLength > 0xFFFFFFF0L) throw new IOException("The book is larger than 4 GB, which the book file format cannot hold.");
        if (recs.Count >= 65535) throw new IOException("The book has more than 65,535 files, which the book file format cannot hold.");
        Rec r = new Rec(); r.Name = Encoding.UTF8.GetBytes(name); r.Method = e.Method; r.Crc = e.Crc;
        r.CSize = (uint)e.Data.Length; r.USize = (uint)e.Size; r.Offset = (uint)fs.Position;
        w.Write(0x04034b50u); w.Write((ushort)20); w.Write((ushort)0x0800); w.Write((ushort)r.Method);
        w.Write(dosTime); w.Write(dosDate); w.Write(r.Crc); w.Write(r.CSize); w.Write(r.USize);
        w.Write((ushort)r.Name.Length); w.Write((ushort)0); w.Write(r.Name); w.Write(e.Data);
        recs.Add(r);
    }
    public void Finish() {
        if (done) return;
        long cdStart = fs.Position;
        foreach (Rec r in recs) {
            w.Write(0x02014b50u); w.Write((ushort)20); w.Write((ushort)20); w.Write((ushort)0x0800); w.Write((ushort)r.Method);
            w.Write(dosTime); w.Write(dosDate); w.Write(r.Crc); w.Write(r.CSize); w.Write(r.USize);
            w.Write((ushort)r.Name.Length); w.Write((ushort)0); w.Write((ushort)0); w.Write((ushort)0); w.Write((ushort)0);
            w.Write(0u); w.Write(r.Offset); w.Write(r.Name);
        }
        long cdSize = fs.Position - cdStart;
        w.Write(0x06054b50u); w.Write((ushort)0); w.Write((ushort)0); w.Write((ushort)recs.Count); w.Write((ushort)recs.Count);
        w.Write((uint)cdSize); w.Write((uint)cdStart); w.Write((ushort)0);
        w.Flush(); done = true;
    }
    public void Dispose() { try { w.Flush(); } catch { } fs.Dispose(); }
}
'@
}
# 2.7: the plain text of a page for the reader's search, and a quick JSON writer for it
if (-not ('PrText' -as [type])) {
  Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Text.RegularExpressions;
using System.Collections.Generic;

public static class PrText {
    static readonly Regex Drop = new Regex(@"<head\b.*?</head\s*>|<script\b.*?</script\s*>|<style\b.*?</style\s*>|<!--.*?-->", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);
    static readonly Regex Block = new Regex(@"</?(?:p|div|br|li|ul|ol|td|th|tr|table|h[1-6]|blockquote|hr)\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    static readonly Regex Tag = new Regex(@"<[^>]*>", RegexOptions.Compiled);
    static readonly Regex Space = new Regex(@"[\s\u00a0]+", RegexOptions.Compiled);
    public static string Of(string html) {
        if (string.IsNullOrEmpty(html)) return "";
        int b = html.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
        string t = b >= 0 ? html.Substring(b) : html;
        t = Drop.Replace(t, " ");
        t = Block.Replace(t, " ");
        t = Tag.Replace(t, "");
        t = System.Net.WebUtility.HtmlDecode(t);
        return Space.Replace(t, " ").Trim();
    }
    static void Str(StringBuilder sb, string s) {
        sb.Append('"');
        foreach (char c in s) {
            switch (c) {
                case '"': sb.Append("\\\""); break;
                case '\\': sb.Append("\\\\"); break;
                default: if (c < 32 || c == '\u2028' || c == '\u2029') sb.Append("\\u").Append(((int)c).ToString("x4")); else sb.Append(c); break;
            }
        }
        sb.Append('"');
    }
    // {"format":"pocket-reader-search","v":1,"pages":{"path":"text",...}}
    public static byte[] Json(List<string> names, List<string> texts) {
        StringBuilder sb = new StringBuilder(1 << 20);
        sb.Append("{\"format\":\"pocket-reader-search\",\"v\":1,\"pages\":{");
        for (int i = 0; i < names.Count; i++) { if (i > 0) sb.Append(','); Str(sb, names[i]); sb.Append(':'); Str(sb, texts[i]); }
        sb.Append("}}");
        return new UTF8Encoding(false).GetBytes(sb.ToString());
    }
}
'@
}
# 2.0: does a picture use transparency? (Pictures that don't can be stored as much smaller JPEGs.)
if (-not ('PrImg' -as [type])) {
  Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
public static class PrImg {
    public static bool HasAlpha(Bitmap b) {
        Rectangle r = new Rectangle(0, 0, b.Width, b.Height);
        BitmapData d = b.LockBits(r, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try {
            int n = Math.Abs(d.Stride) * b.Height; byte[] a = new byte[n];
            System.Runtime.InteropServices.Marshal.Copy(d.Scan0, a, 0, n);
            for (int i = 3; i < n; i += 4) if (a[i] != 255) return true;
            return false;
        } finally { b.UnlockBits(d); }
    }
}
'@
}
[System.Windows.Forms.Application]::EnableVisualStyles()
# The window has no console, so show any start-up problem in a message box.
trap {
  if ($script:Headless) { try { Add-Content -LiteralPath $script:AutoLog -Value ("{0}  Problem: {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm'), $_.Exception.Message) } catch { }; break }
  [void][Windows.Forms.MessageBox]::Show("Pocket Bible Reader Builder ran into a problem:`n`n$($_.Exception.Message)`n`n(line $($_.InvocationInfo.ScriptLineNumber))", 'Pocket Bible Reader Builder')
  break
}

# =====================================================================================
#  Choices offered (the keys are what Pocket Bible Reader understands)
# =====================================================================================
$FontKeys   = @('literata', 'lora', 'merriweather', 'source', 'opensans', 'atkinson', 'original')
$FontNames  = @('Literata (book)', 'Lora', 'Merriweather', 'Source Sans (clean)', 'Open Sans', 'Atkinson Hyperlegible (very clear)', "Word's own fonts (Calibri etc.)")
$LhKeys     = @('1.15', '1.3', '1.5');              $LhNames    = @('Compact', 'Normal', 'Roomy')
$ThemeKeys  = @('paper', 'auto', 'sepia', 'night'); $ThemeNames = @('White', 'Follow the device (light or dark)', 'Sepia', 'Night')
$WidthKeys  = @('full', '32em', '40em', '60em');    $WidthNames = @('Full (fills the window)', 'Narrow', 'Medium', 'Wide')

$Latin1   = [Text.Encoding]::GetEncoding(28591)
$PageExt  = '^\.(htm|html)$'
$ImageExt = '^\.(png|jpe?g|gif|bmp|webp|svg)$'
$AttrRx   = [regex]'(?i)(?<pre>\b(?:href|src)\s*=\s*)(?:"(?<v>[^"]*)"|''(?<v>[^'']*)''|(?<v>[^\s>"'']+))'

# =====================================================================================
#  Book list storage
# =====================================================================================
$AppDir   = Join-Path $env:APPDATA 'Pocket Reader Builder'   # (folder name kept so your existing book list is found)
$ListFile = Join-Path $AppDir 'books.json'

function New-Defaults {
  [pscustomobject]@{
    outFolder = [Environment]::GetFolderPath('MyDocuments'); copyTo = ''; depth = 5; subDirOnly = $false
    images = $true; shrink = $true; maxImage = 655; jpegQuality = 85; picPct = 100; toJpeg = $true
    font = 'literata'; fontSize = 19; lineHeight = '1.3'; theme = 'paper'; width = 'full'
  }
}
function Complete-Object($o, $template) {
  foreach ($p in $template.PSObject.Properties) {
    if (-not ($o.PSObject.Properties.Name -contains $p.Name)) { $o | Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value }
  }
  $o
}
function New-Book([string]$name, [string]$start) {
  $d = $script:Data.defaults
  [pscustomobject]@{
    name = $name; start = $start; outFolder = $d.outFolder; copyTo = [string]$d.copyTo; outName = ''
    depth = $d.depth; subDirOnly = $d.subDirOnly; images = $d.images; shrink = $d.shrink
    maxImage = $d.maxImage; jpegQuality = $d.jpegQuality; picPct = $(if ($d.picPct) { [int]$d.picPct } else { 100 }); toJpeg = $(if ($null -ne $d.toJpeg) { [bool]$d.toJpeg } else { $true })
    font = $d.font; fontSize = $d.fontSize; lineHeight = $d.lineHeight; theme = $d.theme; width = $d.width
    lastBuilt = ''; lastResult = ''; lastFile = ''; lastReport = ''; lastSignature = ''; lastState = ''
  }
}
function Load-List {
  $script:Data = [pscustomobject]@{ defaults = (New-Defaults); openFolder = $true; bottomHeight = 270; webLinks = @(); keepPrevious = $true; notify = $true; watch = $false; watchDelay = 3; readerFolder = ''; autoRefs = $true; meetings = $true; githubToken = ''; openReader = $false; books = New-Object System.Collections.ArrayList }
  if (Test-Path -LiteralPath $ListFile) {
    try {
      $j = [IO.File]::ReadAllText($ListFile) | ConvertFrom-Json
      if ($j.defaults) { $script:Data.defaults = Complete-Object $j.defaults (New-Defaults) }
      if ($null -ne $j.openFolder) { $script:Data.openFolder = [bool]$j.openFolder }
      if ($j.bottomHeight) { $script:Data.bottomHeight = [int]$j.bottomHeight }
      foreach ($k in @('keepPrevious', 'notify', 'watch', 'autoRefs', 'meetings', 'openReader')) { if ($null -ne $j.$k) { $script:Data.$k = [bool]$j.$k } }
      if ($j.watchDelay) { $script:Data.watchDelay = [Math]::Max(1, [int]$j.watchDelay) }
      if ($j.readerFolder) { $script:Data.readerFolder = [string]$j.readerFolder }
      if ($j.githubToken) { $script:Data.githubToken = [string]$j.githubToken }
      if ($j.webLinks) { $script:Data.webLinks = @($j.webLinks | Where-Object { $_.text -and $_.url } | ForEach-Object { [pscustomobject]@{ text = [string]$_.text; url = [string]$_.url } }) }
      $template = New-Book 'x' ''
      foreach ($b in @($j.books)) { if ($b) { [void]$script:Data.books.Add((Complete-Object $b $template)) } }
      # line spacing values from the first version
      $oldLh = @{ '1.35' = '1.15'; '1.6' = '1.3'; '1.9' = '1.5' }
      foreach ($o in @($script:Data.defaults) + @($script:Data.books)) { if ($oldLh.ContainsKey([string]$o.lineHeight)) { $o.lineHeight = $oldLh[[string]$o.lineHeight] } }
    } catch {
      [void][Windows.Forms.MessageBox]::Show("Your book list could not be read, so a new one was started.`n`n$($_.Exception.Message)", 'Pocket Bible Reader Builder')
    }
  }
}
function Save-List {
  try {
    if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }
    $o = [pscustomobject]@{ defaults = $script:Data.defaults; openFolder = $script:Data.openFolder; bottomHeight = $script:Data.bottomHeight; webLinks = @($script:Data.webLinks); keepPrevious = $script:Data.keepPrevious; notify = $script:Data.notify; watch = $script:Data.watch; watchDelay = $script:Data.watchDelay; readerFolder = $script:Data.readerFolder; autoRefs = $script:Data.autoRefs; meetings = $script:Data.meetings; githubToken = $script:Data.githubToken; openReader = $script:Data.openReader; books = @($script:Data.books) }
    [IO.File]::WriteAllText($ListFile, ($o | ConvertTo-Json -Depth 6), [Text.Encoding]::UTF8)
  } catch { }
}

function Import-Ixl([string]$path) {
  [xml]$x = [IO.File]::ReadAllText($path)
  $added = @()
  foreach ($doc in @($x.iSiloXDocumentList.iSiloXDocument)) {
    $start = [string]@($doc.Source.Sources.Path)[0]
    $name  = if ($doc.Destination.Title) { [string]$doc.Destination.Title } else { [IO.Path]::GetFileNameWithoutExtension($start) }
    $b = New-Book $name $start
    $dest = [string]@($doc.Destination.Files.Path)[0]
    if ($dest) { $b.outFolder = $dest.TrimEnd('\') }
    if ($doc.LinkOptions.MaximumDepth.value) { $b.depth = [int]$doc.LinkOptions.MaximumDepth.value }
    if ($doc.LinkOptions.SubDirOnly.value)   { $b.subDirOnly = ($doc.LinkOptions.SubDirOnly.value -eq 'yes') }
    if ($doc.ImageOptions.Images.value)      { $b.images = ($doc.ImageOptions.Images.value -eq 'include') }
    if ($doc.ImageOptions.ResizeLargeImages.value) { $b.shrink = ($doc.ImageOptions.ResizeLargeImages.value -eq 'yes') }
    if ($doc.ImageOptions.MaximumWidth.value) { $b.maxImage = [int]$doc.ImageOptions.MaximumWidth.value }
    $added += $b
  }
  $added
}

# =====================================================================================
#  The build engine
# =====================================================================================
function Read-Page([string]$path) {
  $b = [IO.File]::ReadAllBytes($path)
  $bom = 0; $enc = $Latin1; $cs = $null
  if     ($b.Length -ge 2 -and $b[0] -eq 0xFF -and $b[1] -eq 0xFE) { $bom = 2; $enc = [Text.Encoding]::Unicode }
  elseif ($b.Length -ge 2 -and $b[0] -eq 0xFE -and $b[1] -eq 0xFF) { $bom = 2; $enc = [Text.Encoding]::BigEndianUnicode }
  $text = $enc.GetString($b, $bom, $b.Length - $bom)
  if ($bom -eq 0) {
    # Pages are read byte-for-byte so nothing is ever damaged; $cs (the page's own character set)
    # is used only to understand file names with accents in links.
    $m = [regex]::Match($text.Substring(0, [Math]::Min(4096, $text.Length)), '(?i)charset\s*=\s*["'']?([\w:-]+)')
    if ($m.Success) { try { $cs = [Text.Encoding]::GetEncoding($m.Groups[1].Value) } catch { $cs = $null } }
    if (-not $cs) { try { $cs = [Text.Encoding]::GetEncoding(1252) } catch { $cs = $Latin1 } }
  }
  $bomBytes = if ($bom) { [byte[]]@($b[0], $b[1]) } else { [byte[]]@() }
  [pscustomobject]@{ Text = $text; Enc = $enc; Cs = $cs; BomBytes = $bomBytes }
}
function Fix-Chars($r, [string]$s) { if ($r.Cs) { $r.Cs.GetString($Latin1.GetBytes($s)) } else { $s } }
function Get-Title($r) {
  $m = [regex]::Match($r.Text, '(?is)<title>(.*?)</title>')
  if (-not $m.Success) { return '' }
  ([Net.WebUtility]::HtmlDecode((Fix-Chars $r $m.Groups[1].Value)) -replace '\s+', ' ').Trim()
}
function Resolve-Link($r, [string]$fromFile, [string]$raw) {
  $h = [Net.WebUtility]::HtmlDecode((Fix-Chars $r $raw)).Trim()
  if (-not $h -or $h.StartsWith('#') -or $h -match '^(?i)(https?|mailto|tel|javascript|data|ftp):') { return $null }
  $frag = ''
  $i = $h.IndexOf('#'); if ($i -ge 0) { $frag = $h.Substring($i); $h = $h.Substring(0, $i) }
  $q = $h.IndexOf('?'); if ($q -ge 0) { $h = $h.Substring(0, $q) }
  if (-not $h) { return $null }
  $h = [Uri]::UnescapeDataString($h) -replace '/', '\'
  if ($h -match '^(?i)file:\\*(.*)$') {
    $p = $Matches[1]
    if ($p -notmatch '^[A-Za-z]:') { $p = '\\' + $p }
  } elseif ($h -match '^[A-Za-z]:\\' -or $h.StartsWith('\\')) {
    $p = $h
  } else {
    $p = Join-Path (Split-Path -Parent $fromFile) $h
  }
  try { $p = [IO.Path]::GetFullPath($p) } catch { return $null }
  # Word sometimes encodes an address twice (a link typed with %20 in it is saved as %2520), so after
  # decoding once the path still has %20 in it. If that file doesn't exist, decode again (up to twice more).
  for ($n = 0; $n -lt 2 -and $p -match '%[0-9A-Fa-f]{2}' -and -not [IO.File]::Exists($p); $n++) {
    try { $p2 = [IO.Path]::GetFullPath([Uri]::UnescapeDataString($p)) } catch { break }
    if ($p2 -eq $p) { break }
    $p = $p2
  }
  # the bookmark part can be doubly encoded in the same way
  if ($frag -match '%[0-9A-Fa-f]{2}') { try { $frag = '#' + [Uri]::UnescapeDataString($frag.Substring(1)) } catch { } }
  [pscustomobject]@{ Path = $p; Frag = $frag }
}
# Makes a picture smaller for the book: scaled to fit $max pixels (0 = no limit), then to $pct % of that, and -
# with $toJpeg - saved as a JPEG when it has no transparency and the JPEG is clearly smaller (photos, screenshots).
# The original is kept whenever it is already the smallest.
function Shrink-Image([string]$path, [int]$max, [int]$quality, [int]$pct = 100, [bool]$toJpeg = $false) {
  $bytes = [IO.File]::ReadAllBytes($path)
  if ($max -le 0 -and $pct -ge 100 -and -not $toJpeg) { return ,$bytes }
  $img = $null; $bmp = $null
  try {
    $img = [Drawing.Image]::FromStream((New-Object IO.MemoryStream(,$bytes)))
    if ($img.RawFormat.Guid -eq [Drawing.Imaging.ImageFormat]::Gif.Guid) { return ,$bytes }
    $w = $img.Width; $h = $img.Height
    $s = 1.0
    if ($max -gt 0) { $s = [Math]::Min(1.0, [Math]::Min($max / $w, $max / $h)) }
    if ($pct -gt 0 -and $pct -lt 100) { $s = $s * $pct / 100 }
    $isJpeg = $img.RawFormat.Guid -eq [Drawing.Imaging.ImageFormat]::Jpeg.Guid
    if ($s -ge 0.999 -and ($isJpeg -or -not $toJpeg)) { return ,$bytes }
    $nw = [Math]::Max(1, [int][Math]::Round($w * $s)); $nh = [Math]::Max(1, [int][Math]::Round($h * $s))
    $bmp = New-Object Drawing.Bitmap($nw, $nh, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.DrawImage($img, 0, 0, $nw, $nh); $g.Dispose()
    $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $ep = New-Object Drawing.Imaging.EncoderParameters(1)
    $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]$quality)
    $best = $bytes
    if ($isJpeg) {
      $out = New-Object IO.MemoryStream; $bmp.Save($out, $codec, $ep)
      if ($out.Length -gt 0 -and $out.Length -lt $best.Length) { $best = $out.ToArray() }
    } else {
      if ($s -lt 0.999) { $out = New-Object IO.MemoryStream; $bmp.Save($out, $img.RawFormat); if ($out.Length -gt 0 -and $out.Length -lt $best.Length) { $best = $out.ToArray() } }
      if ($toJpeg -and -not [PrImg]::HasAlpha($bmp)) {
        $flat = New-Object Drawing.Bitmap($nw, $nh, [Drawing.Imaging.PixelFormat]::Format24bppRgb)
        $g2 = [Drawing.Graphics]::FromImage($flat); $g2.Clear([Drawing.Color]::White); $g2.DrawImage($bmp, 0, 0, $nw, $nh); $g2.Dispose()
        $jo = New-Object IO.MemoryStream; $flat.Save($jo, $codec, $ep); $flat.Dispose()
        # only when clearly smaller - simple diagrams and text stay crisp PNGs
        if ($jo.Length -gt 0 -and $jo.Length -lt 0.7 * $best.Length) { $best = $jo.ToArray() }
      }
    }
    return ,$best
  } catch {
    return ,$bytes
  } finally {
    if ($bmp) { $bmp.Dispose() }
    if ($img) { $img.Dispose() }
  }
}
function Rel-Url([string]$fromEntry, [string]$toEntry) {
  $a = @($fromEntry.Split('/')); $a = if ($a.Count -gt 1) { @($a[0..($a.Count - 2)]) } else { @() }
  $b = @($toEntry.Split('/'))
  $i = 0
  while ($i -lt $a.Count -and $i -lt ($b.Count - 1) -and $a[$i] -ieq $b[$i]) { $i++ }
  $segs = New-Object 'System.Collections.Generic.List[string]'
  for ($j = $i; $j -lt $a.Count; $j++) { $segs.Add('..') }
  for ($j = $i; $j -lt $b.Count; $j++) { $segs.Add([Uri]::EscapeDataString($b[$j])) }
  $segs -join '/'
}

function Get-Hash([string]$text) {
  $sha = [Security.Cryptography.SHA1]::Create()
  try { ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)) | ForEach-Object { $_.ToString('x2') }) -join '' } finally { $sha.Dispose() }
}

# ---- 2.4: Bible references written in your notes (e.g. "Eph 2:8, 9; 3:4"), checked against the verses in your own Bible pages
$BibleBooks = @('GENESIS|Genesis|Ge|Gen', 'EXODUS|Exodus|Ex|Exod', 'LEVITICUS|Leviticus|Le|Lev', 'NUMBERS|Numbers|Nu|Num', 'DEUTERONOMY|Deuteronomy|De|Deut',
  'JOSHUA|Joshua|Jos|Josh', 'JUDGES|Judges|Jg|Judg', 'RUTH|Ruth|Ru', '1SAMUEL|1 Samuel|1Sa|1Sam', '2SAMUEL|2 Samuel|2Sa|2Sam', '1KINGS|1 Kings|1Ki|1Kgs',
  '2KINGS|2 Kings|2Ki|2Kgs', '1CHRONICLES|1 Chronicles|1Ch|1Chr|1Chron', '2CHRONICLES|2 Chronicles|2Ch|2Chr|2Chron', 'EZRA|Ezra|Ezr', 'NEHEMIAH|Nehemiah|Ne|Neh',
  'ESTHER|Esther|Es|Esth', 'JOB|Job', 'PSALMS|Psalms|Ps|Psa|Psalm', 'PROVERBS|Proverbs|Pr|Prov', 'ECCLESIASTES|Ecclesiastes|Ec|Eccl|Eccles',
  'SONGOFSOLOMON|Song of Solomon|Ca|Song|Song of Songs', 'ISAIAH|Isaiah|Isa', 'JEREMIAH|Jeremiah|Jer', 'LAMENTATIONS|Lamentations|La|Lam', 'EZEKIEL|Ezekiel|Eze|Ezek',
  'DANIEL|Daniel|Da|Dan', 'HOSEA|Hosea|Ho|Hos', 'JOEL|Joel|Joe', 'AMOS|Amos|Am', 'OBADIAH|Obadiah|Ob|Obad', 'JONAH|Jonah|Jon', 'MICAH|Micah|Mic', 'NAHUM|Nahum|Na|Nah',
  'HABAKKUK|Habakkuk|Hab', 'ZEPHANIAH|Zephaniah|Zep|Zeph', 'HAGGAI|Haggai|Hag', 'ZECHARIAH|Zechariah|Zec|Zech', 'MALACHI|Malachi|Mal', 'MATTHEW|Matthew|Mt|Matt',
  'MARK|Mark|Mr|Mk', 'LUKE|Luke|Lu|Lk', 'JOHN|John|Joh|Jn', 'ACTS|Acts|Ac', 'ROMANS|Romans|Ro|Rom', '1CORINTHIANS|1 Corinthians|1Co|1Cor', '2CORINTHIANS|2 Corinthians|2Co|2Cor',
  'GALATIANS|Galatians|Ga|Gal', 'EPHESIANS|Ephesians|Eph', 'PHILIPPIANS|Philippians|Php|Phil', 'COLOSSIANS|Colossians|Col', '1THESSALONIANS|1 Thessalonians|1Th|1Thess',
  '2THESSALONIANS|2 Thessalonians|2Th|2Thess', '1TIMOTHY|1 Timothy|1Ti|1Tim', '2TIMOTHY|2 Timothy|2Ti|2Tim', 'TITUS|Titus|Tit', 'PHILEMON|Philemon|Phm|Philem',
  'HEBREWS|Hebrews|Heb', 'JAMES|James|Jas', '1PETER|1 Peter|1Pe|1Pet', '2PETER|2 Peter|2Pe|2Pet', '1JOHN|1 John|1Jo|1Jn', '2JOHN|2 John|2Jo|2Jn', '3JOHN|3 John|3Jo|3Jn',
  'JUDE|Jude', 'REVELATION|Revelation|Re|Rev')
$BookAlias = @{}; $BibleKeys = New-Object 'System.Collections.Generic.HashSet[string]'
$bibleForms = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($line in $BibleBooks) {
  $q = $line.Split('|'); [void]$BibleKeys.Add($q[0])
  $BookAlias[$q[0].ToLowerInvariant()] = $q[0]
  [void]$bibleForms.Add($q[1].ToUpperInvariant())
  for ($i = 1; $i -lt $q.Count; $i++) { [void]$bibleForms.Add($q[$i]); $BookAlias[($q[$i] -replace '[\s.]', '').ToLowerInvariant()] = $q[0] }
}
$BookAlias['canticles'] = 'SONGOFSOLOMON'
$bibleAlt = (@($bibleForms) | Sort-Object { $_.Length } -Descending | ForEach-Object { ([regex]::Escape($_) -replace '^([123])(\\ )?', '$1 ?') -replace '\\ ', ' ' }) -join '|'
$BibleRx = [regex]('(?<![\w])(' + $bibleAlt + ')\.?\s?(\d{1,3}):(\d{1,3})(?:\s?[-\u2013]\s?(\d{1,3}))?')
$ContRx  = [regex]'\G([;,]\s?)(?:(\d{1,3}):)?(\d{1,3})(?:\s?[-\u2013]\s?(\d{1,3}))?(?![\d:])'
# "KEY<tab>chapter<tab>first verse<tab>last verse<tab>as written" for each Bible reference in a page
function Get-VerseRefs([string]$html) {
  $t = [regex]::Replace($html, '(?is)<(script|style)\b.*?</\1>', ' ')
  $t = [regex]::Replace($t, '(?i)</(p|div|li|td|th|tr|h\d)>|<br\b[^>]*>', ' ')
  $t = [Net.WebUtility]::HtmlDecode([regex]::Replace($t, '<[^>]+>', ''))
  $out = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach ($m in $BibleRx.Matches($t)) {
    $key = $BookAlias[($m.Groups[1].Value -replace '[\s.]', '').ToLowerInvariant()]
    if (-not $key) { continue }
    $c = [int]$m.Groups[2].Value; $a = [int]$m.Groups[3].Value; $b = $a
    if ($m.Groups[4].Success) { $b = [int]$m.Groups[4].Value }
    [void]$out.Add(("{0}`t{1}`t{2}`t{3}`t{4}" -f $key, $c, $a, $b, ($m.Value -replace '\s+', ' ')))
    $pos = $m.Index + $m.Length; $guard = 0
    while ($guard -lt 40) {
      $guard++
      $cm = $ContRx.Match($t, $pos); if (-not $cm.Success) { break }
      if ($cm.Groups[2].Success) { $c = [int]$cm.Groups[2].Value }
      $a = [int]$cm.Groups[3].Value; $b = $a
      if ($cm.Groups[4].Success) { $b = [int]$cm.Groups[4].Value }
      $shown = $m.Groups[1].Value + ' ' + $c + ':' + $a; if ($b -ne $a) { $shown += '-' + $b }
      [void]$out.Add(("{0}`t{1}`t{2}`t{3}`t{4}" -f $key, $c, $a, $b, $shown))
      $pos = $cm.Index + $cm.Length
    }
  }
  ,@($out)
}
# Bible references to a verse that isn't in your Bible pages (each Bible book page is found by its file name, e.g.
# EPHESIANS.htm, and its verses by their bookmarks chpt_<chapter>_<verse>). Books with no such page aren't checked.
function Find-BadVerses($vrefsOf, $anchorsOf, $pages) {
  $bookPage = @{}
  foreach ($pg in $pages.Values) {
    $nm = ([IO.Path]::GetFileNameWithoutExtension($pg.Path)).ToUpperInvariant() -replace '[^A-Z0-9]', ''
    if ($nm -eq 'PSALM') { $nm = 'PSALMS' }
    if ($BibleKeys.Contains($nm) -and -not $bookPage.ContainsKey($nm)) { $bookPage[$nm] = $pg.Path.ToLowerInvariant() }
  }
  $verses = @{}
  foreach ($k in @($bookPage.Keys)) {
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    $an = $anchorsOf[$bookPage[$k]]
    if ($an) { foreach ($x in $an) { $mm = [regex]::Match([string]$x, '^(?i)chpt_(\d+)_(\d+)$'); if ($mm.Success) { [void]$set.Add(('{0}:{1}' -f [int]$mm.Groups[1].Value, [int]$mm.Groups[2].Value)) } } }
    if ($set.Count) { $verses[$k] = $set }
  }
  $bad = New-Object System.Collections.ArrayList; $seen = @{}
  if (-not $verses.Count) { return ,$bad }
  foreach ($pg in $pages.Values) {
    $pk = $pg.Path.ToLowerInvariant(); $list = $vrefsOf[$pk]
    if (-not $list) { continue }
    foreach ($line in $list) {
      $q = ([string]$line).Split("`t"); if ($q.Count -lt 5) { continue }
      $set = $verses[$q[0]]; if (-not $set) { continue }
      $first = ('{0}:{1}' -f [int]$q[1], [int]$q[2]); $last = ('{0}:{1}' -f [int]$q[1], [int]$q[3])
      $miss = ''
      if (-not $set.Contains($first)) { $miss = $first } elseif ([int]$q[3] -gt [int]$q[2] -and -not $set.Contains($last)) { $miss = $last }
      if (-not $miss) { continue }
      $id = $q[4] + '|' + $pk
      if ($seen.ContainsKey($id)) { continue }
      $seen[$id] = 1
      [void]$bad.Add([pscustomobject]@{ Ref = $q[4]; Missing = $miss; Book = $q[0]; Page = $pg.Path })
    }
  }
  ,$bad
}
# Ready-made book entries (see Invoke-BookBuild) and remembered page links
$EntryDir = Join-Path $AppDir 'entry cache'
$LinkDir  = Join-Path $AppDir 'link cache'
function Get-Stamp([string]$path) { $fi = New-Object IO.FileInfo($path); if ($fi.Exists) { '{0}|{1}' -f $fi.LastWriteTimeUtc.Ticks, $fi.Length } else { '' } }
# A page's title and links, read from the page only when it is new or its date/size changed
function Get-PageLinks([string]$path) {
  $st = Get-Stamp $path
  if (-not $st) { return $null }
  $cf = Join-Path $LinkDir ((Get-Hash $path.ToLowerInvariant()) + '.txt')
  try {
    if (Test-Path -LiteralPath $cf) {
      $lines = [IO.File]::ReadAllLines($cf, [Text.Encoding]::UTF8)
      if ($lines.Count -ge 2 -and $lines[0] -eq "V6|$st") {
        $links = New-Object 'System.Collections.Generic.List[object]'; $refs = New-Object 'System.Collections.Generic.List[string]'; $webs = New-Object 'System.Collections.Generic.List[string]'
        $anchors = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase); $frags = New-Object 'System.Collections.Generic.List[object]'
        $vrefs = New-Object 'System.Collections.Generic.List[string]'
        for ($i = 2; $i -lt $lines.Count; $i++) { $ln = $lines[$i]; if ($ln.Length -gt 2) {
          switch ($ln[0]) {
            'R' { $refs.Add($ln.Substring(2)) } 'W' { $webs.Add($ln.Substring(2)) } 'X' { $vrefs.Add($ln.Substring(2)) }
            'A' { foreach ($x in $ln.Substring(2).Split("`t")) { if ($x) { [void]$anchors.Add($x) } } }
            'F' { $q = $ln.Substring(2).Split("`t"); if ($q.Count -ge 2) { $frags.Add([pscustomobject]@{ Target = $q[0]; Frag = $q[1] }) } }
            default { $links.Add([pscustomobject]@{ Src = ($ln[0] -eq 'S'); Path = $ln.Substring(2) }) }
          } } }
        return [pscustomobject]@{ Title = $lines[1]; Links = $links; Refs = $refs; Webs = $webs; Anchors = $anchors; Frags = $frags; VRefs = $vrefs; Stamp = $st; Read = $false }
      }
    }
  } catch { }
  try { $r = Read-Page $path } catch { return $null }
  $title = Get-Title $r
  $scan = [regex]::Replace($r.Text, '<!--[\s\S]*?-->', '')
  $links = New-Object 'System.Collections.Generic.List[object]'
  $out = New-Object 'System.Collections.Generic.List[string]'
  $out.Add("V6|$st"); $out.Add(($title -replace '[\r\n]+', ' '))
  $frags = New-Object 'System.Collections.Generic.List[object]'
  $anchors = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
  foreach ($m in [regex]::Matches($scan, '(?i)<a\b[^>]*?\bname\s*=\s*["'']?([^"''\s>]+)|\bid\s*=\s*["'']?([^"''\s>]+)')) { $v = if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value }; [void]$anchors.Add([Net.WebUtility]::HtmlDecode($v)) }
  if ($anchors.Count) { $out.Add('A|' + (@($anchors) -join "`t")) }
  foreach ($m in $AttrRx.Matches($scan)) {
    $isSrc = $m.Groups['pre'].Value -match '^(?i)src'
    $raw = [Net.WebUtility]::HtmlDecode($m.Groups['v'].Value)
    # links to a place in a page (#name): remembered so the report can say when that place doesn't exist
    if (-not $isSrc -and $raw.Contains('#') -and $raw -notmatch '^(?i)(https?|mailto|tel|javascript):') {
      $frag = $raw.Substring($raw.IndexOf('#') + 1); try { $frag = [Uri]::UnescapeDataString($frag) } catch { }
      $tp = $null
      if ($raw.StartsWith('#')) { $tp = $path } else { $tt = Resolve-Link $r $path $raw; if ($tt) { $tp = $tt.Path } }
      if ($tp -and $frag -and $frag -notmatch '^(?i)top$') { $frags.Add([pscustomobject]@{ Target = $tp; Frag = $frag }); $out.Add('F|' + $tp + "`t" + $frag) }
    }
    $t = Resolve-Link $r $path $m.Groups['v'].Value
    if (-not $t) { continue }
    $ext = [IO.Path]::GetExtension($t.Path).ToLowerInvariant()
    if (-not (($ext -match $PageExt) -or ($ext -match $ImageExt))) { continue }
    $links.Add([pscustomobject]@{ Src = $isSrc; Path = $t.Path })
    $out.Add($(if ($isSrc) { 'S' } else { 'H' }) + '|' + $t.Path)
  }
  $refs = @(); try { $refs = @(Get-PageRefs $r) } catch { }
  foreach ($x in $refs) { $out.Add('R|' + $x) }
  $webs = @([regex]::Matches($scan, '(?i)href\s*=\s*["'']?(https?://[^"''\s>]+)') | ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) } | Select-Object -Unique)
  foreach ($x in $webs) { $out.Add('W|' + $x) }
  $vrefs = @(); try { $vrefs = @(Get-VerseRefs $scan) } catch { }
  foreach ($x in $vrefs) { $out.Add('X|' + $x) }
  try {
    if (-not (Test-Path -LiteralPath $LinkDir)) { [void](New-Item -ItemType Directory -Path $LinkDir) }
    [IO.File]::WriteAllLines($cf, $out, [Text.Encoding]::UTF8)
  } catch { }
  [pscustomobject]@{ Title = $title; Links = $links; Refs = $refs; Webs = $webs; Anchors = $anchors; Frags = $frags; VRefs = $vrefs; Stamp = $st; Read = $true }
}
# (Older versions kept shrunk pictures in a separate 'picture cache'; the entry cache replaces it.)
try { $old = Join-Path $AppDir 'picture cache'; if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
# Shrunk pictures are kept in a cache, so a picture that hasn't changed is never shrunk twice
$CacheDir = Join-Path $AppDir 'picture cache'
function Get-Picture([string]$path, [int]$max, [int]$quality) {
  if ($max -le 0) { return ,[IO.File]::ReadAllBytes($path) }
  try {
    $fi = Get-Item -LiteralPath $path
    $key = Get-Hash ('{0}|{1}|{2}|{3}|{4}' -f $path.ToLowerInvariant(), $fi.LastWriteTimeUtc.Ticks, $fi.Length, $max, $quality)
    $cf = Join-Path $CacheDir ($key + '.bin')
    if (Test-Path -LiteralPath $cf) { return ,[IO.File]::ReadAllBytes($cf) }
    $bytes = Shrink-Image $path $max $quality
    if (-not (Test-Path -LiteralPath $CacheDir)) { [void](New-Item -ItemType Directory -Path $CacheDir) }
    [IO.File]::WriteAllBytes($cf, $bytes)
    return ,$bytes
  } catch {
    return ,(Shrink-Image $path $max $quality)
  }
}
# ---- 1.8: per-book build state (for "pages changed" and for watching), previous books, locking, notices, reader folder
$StateDir = Join-Path $AppDir 'build state'
$PrevDir  = Join-Path $AppDir 'previous books'
$SiteUrl  = 'https://hullsquashboy.github.io/pocket-reader/'
$ReaderFiles = @('index.html', 'sw.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png')
function Get-PrevFile([string]$OutFile) { Join-Path $PrevDir ((Get-Hash $OutFile.ToLowerInvariant()).Substring(0, 10) + ' - ' + [IO.Path]::GetFileName($OutFile)) }
function Read-State([string]$path) {
  $m = @{}
  if ($path -and (Test-Path -LiteralPath $path)) { foreach ($line in [IO.File]::ReadAllLines($path)) { $i = $line.IndexOf('|'); if ($i -gt 0) { $m[$line.Substring(0, $i)] = $line.Substring($i + 1) } } }
  $m
}
# Only one build at a time - the window, the nightly build and the watcher take turns.
function Enter-BuildLock([int]$waitMs) {
  $m = New-Object Threading.Mutex($false, 'Local\PocketBibleReaderBuilder-Build')
  try { if ($m.WaitOne($waitMs)) { return $m } }
  catch { $x = $_.Exception; while ($x) { if ($x -is [Threading.AbandonedMutexException]) { return $m }; $x = $x.InnerException } }
  $m.Dispose(); return $null
}
function Exit-BuildLock($m) { if ($m) { try { $m.ReleaseMutex() } catch { }; $m.Dispose() } }
# A Windows notification (falls back to a pop-up balloon by the clock on older systems).
function Show-Notice([string]$title, [string]$text) {
  try {
    [void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
    [void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
    $x = New-Object Windows.Data.Xml.Dom.XmlDocument
    $x.LoadXml('<toast><visual><binding template="ToastGeneric"><text>' + [Security.SecurityElement]::Escape($title) + '</text><text>' + [Security.SecurityElement]::Escape($text) + '</text></binding></visual></toast>')
    $t = New-Object Windows.UI.Notifications.ToastNotification $x
    [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe').Show($t)
  } catch {
    try {
      $ni = New-Object Windows.Forms.NotifyIcon
      $ico = Join-Path $PSScriptRoot 'Pocket Bible Reader Builder.ico'
      $ni.Icon = if (Test-Path -LiteralPath $ico) { New-Object Drawing.Icon($ico) } else { [Drawing.SystemIcons]::Information }
      $ni.Visible = $true; $ni.ShowBalloonTip(10000, $title, $text, 'Info'); Start-Sleep -Seconds 8; $ni.Dispose()
    } catch { }
  }
}
# The reader app and a list of books (books.json) in one folder - e.g. on the NAS - so the reader can be
# opened from there (through Tailscale) and offer every book in the folder, with one-tap updates.
function Update-ReaderFolder([switch]$Force) {
  $dir = ([string]$script:Data.readerFolder).Trim().Trim('"').TrimEnd('\')
  if (-not $dir) { return }
  if (-not (Test-Path -LiteralPath $dir -PathType Container)) { Write-Log "  Reader app folder not found (is that drive connected?): $dir" 'DarkOrange'; return }
  $stampFile = Join-Path $AppDir 'reader app fetched.txt'
  $due = $Force -or -not (Test-Path -LiteralPath (Join-Path $dir 'index.html'))
  if (-not $due) { try { $due = ((Get-Date) - (Get-Item -LiteralPath $stampFile).LastWriteTime).TotalHours -ge 6 } catch { $due = $true } }
  if ($due) {
    try {
      [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
      $wc = New-Object Net.WebClient; $changed = 0
      foreach ($f in $ReaderFiles) {
        $bytes = $wc.DownloadData($SiteUrl + $f + '?t=' + [DateTime]::UtcNow.Ticks)
        $dest = Join-Path $dir $f
        $same = $false
        if (Test-Path -LiteralPath $dest) { $old = [IO.File]::ReadAllBytes($dest); $same = ($old.Length -eq $bytes.Length) -and ([Convert]::ToBase64String($old) -eq [Convert]::ToBase64String($bytes)) }
        if (-not $same) { [IO.File]::WriteAllBytes($dest + '.copying', $bytes); Move-Item -LiteralPath ($dest + '.copying') -Destination $dest -Force; $changed++ }
      }
      if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }
      Set-Content -LiteralPath $stampFile -Value (Get-Date -Format s)
      if ($changed) { Write-Log "  Reader app in $dir brought up to date ($changed file(s))." 'DarkGreen' }
    } catch { Write-Log ("  Couldn't fetch the reader app from the website (no internet?): " + $_.Exception.Message) 'DarkOrange' }
  }
  $list = New-Object System.Collections.ArrayList
  foreach ($z in @(Get-ChildItem -LiteralPath $dir -Filter '*.zip' -File | Where-Object { $_.Extension -eq '.zip' } | Sort-Object Name)) {
    $t = [IO.Path]::GetFileNameWithoutExtension($z.Name); $built = ''
    try {
      $za = [IO.Compression.ZipFile]::OpenRead($z.FullName)
      try {
        $en = $za.GetEntry('book.json')
        if ($en) { $sr = New-Object IO.StreamReader($en.Open(), [Text.Encoding]::UTF8); try { $j = $sr.ReadToEnd() | ConvertFrom-Json } finally { $sr.Dispose() }; if ($j.title) { $t = [string]$j.title }; $built = [string]$j.built }
      } finally { $za.Dispose() }
    } catch { }
    [void]$list.Add([ordered]@{ file = [Uri]::EscapeDataString($z.Name); title = $t; built = $built; size = $z.Length })
  }
  $json = [ordered]@{ format = 'pocket-reader-library'; made = (Get-Date).ToString('yyyy-MM-dd HH:mm'); books = @($list) } | ConvertTo-Json -Depth 4
  $dest = Join-Path $dir 'books.json'
  try { [IO.File]::WriteAllText($dest + '.copying', $json, (New-Object Text.UTF8Encoding($false))); Move-Item -LiteralPath ($dest + '.copying') -Destination $dest -Force }
  catch { Write-Log ("  Couldn't write the book list in the reader app folder: " + $_.Exception.Message) 'DarkOrange' }
}
function Format-Size([double]$bytes) { if ($bytes -ge 1MB) { '{0:N1} MB' -f ($bytes / 1MB) } else { '{0:N0} KB' -f [Math]::Max(1, $bytes / 1KB) } }
function Get-FileUrl([string]$path) { try { ([Uri]$path).AbsoluteUri } catch { 'file:///' + $path.Replace('\', '/') } }
# The build report, as a web page: missing links grouped by the Word page they are in (with a link to edit that
# page in Word), what made the book big, and which pages changed.
function Write-HtmlReport($r) {
  $H = { param($s) [Net.WebUtility]::HtmlEncode([string]$s) }
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>' + (& $H $r.Title) + ' - build report</title><style>')
  [void]$sb.Append('body{font:15px/1.45 "Segoe UI",system-ui,sans-serif;margin:24px auto;max-width:1000px;padding:0 20px;color:#1d1b18}h1{font-size:26px;margin:0 0 4px}h2{font-size:18px;margin:28px 0 8px;border-bottom:1px solid #ddd;padding-bottom:4px}.dim{color:#666}.ok{color:#2f5d50;font-weight:600}.bad{color:#b3261e;font-weight:600}table{border-collapse:collapse;width:100%}td,th{border-bottom:1px solid #eee;padding:4px 8px;text-align:left;vertical-align:top}th{color:#666;font-weight:600}td.n{text-align:right;white-space:nowrap}a{color:#1a4fb5}.bar{background:#e8e2d4;height:10px;border-radius:5px;overflow:hidden;min-width:120px}.bar i{display:block;height:100%;background:#2f5d50}.pg{margin:12px 0 2px;font-weight:600}.pg a{font-weight:400;margin-left:8px;font-size:13px}ul{margin:2px 0 8px;padding-left:22px}code{font:13px Consolas,monospace;overflow-wrap:anywhere}details summary{cursor:pointer;color:#1a4fb5}li.bp{margin:0 0 10px}.ctx{display:inline-block;margin-top:2px;padding:2px 6px;background:#f5f2ea;border-radius:4px;font-size:14px}.ctx mark{background:#ffe27a}.find{background:#fff3b0;padding:0 4px}</style></head><body>')
  [void]$sb.Append('<h1>' + (& $H $r.Title) + '</h1><p class="dim">Built ' + (& $H $r.Built) + ' by Pocket Bible Reader Builder ' + $AppVersion + ' &middot; start page <code>' + (& $H $r.Start) + '</code> &middot; link depth ' + $r.Depth + '</p>')
  [void]$sb.Append('<p><b>' + $r.Pages + '</b> pages, <b>' + $r.Pictures + '</b> pictures, <b>' + (Format-Size $r.Bytes) + '</b> &middot; ' + $(if ($r.Problems.Count) { '<span class="bad">' + $r.Problems.Count + ' missing link(s)</span>' } else { '<span class="ok">no missing links</span>' }) + $(if ($r.Beyond.Count) { ' &middot; ' + $r.Beyond.Count + ' page(s) left out' } else { '' }) + '</p>')
  # changed pages
  [void]$sb.Append('<h2>Changed since the last build (' + $r.Changed.Count + ')</h2>')
  if ($r.FirstBuild) { [void]$sb.Append('<p class="dim">This is the first build recorded, so every page is new.</p>') }
  elseif (-not $r.Changed.Count) { [void]$sb.Append('<p class="dim">No pages changed (pictures or options may have).</p>') }
  else { [void]$sb.Append('<ul>'); foreach ($c in $r.Changed) { [void]$sb.Append('<li>' + (& $H $c.Title) + ' <a href="' + (& $H (Get-FileUrl $c.Path)) + '">view</a> &middot; <a href="ms-word:ofe|u|' + (& $H (Get-FileUrl $c.Path)) + '">edit in Word</a>' + $(if ($c.New) { ' <span class="dim">(new)</span>' } else { '' }) + '</li>') }; [void]$sb.Append('</ul>') }
  # problems, grouped by the page that has the link
  [void]$sb.Append('<h2>Missing links (' + $r.Problems.Count + ')</h2>')
  if (-not $r.Problems.Count) { [void]$sb.Append('<p class="ok">Every link points to a file that exists.</p>') }
  else {
    [void]$sb.Append('<p class="dim">Each heading is the Word page that has the link; "edit in Word" opens it so you can fix the link.</p>')
    foreach ($g in @($r.Problems | Group-Object From)) {
      $from = [string]$g.Name
      if ($from) { [void]$sb.Append('<p class="pg">' + (& $H ([IO.Path]::GetFileName($from))) + '<a href="' + (& $H (Get-FileUrl $from)) + '">view</a><a href="ms-word:ofe|u|' + (& $H (Get-FileUrl $from)) + '">edit in Word</a></p>') }
      [void]$sb.Append('<ul>'); foreach ($p in $g.Group) { [void]$sb.Append('<li><code>' + (& $H $p.Target) + '</code>' + $(if ($p.Note) { ' <span class="dim">' + (& $H $p.Note) + '</span>' } else { '' }) + '</li>') }; [void]$sb.Append('</ul>')
    }
  }
  # links to a place that isn't there
  [void]$sb.Append('<h2>Links to a place that isn''t in the page (' + $r.BadPlaces.Count + ')</h2>')
  if (-not $r.BadPlaces.Count) { [void]$sb.Append('<p class="ok">Every link to a place in a page (a verse, a note, a bookmark) finds it.</p>') }
  else {
    [void]$sb.Append('<p class="dim">These links open the right page but not at the right place, because the bookmark name after # isn''t in that page (often a typing slip, or a heading that was renamed). The heading is the page that has the link.</p><p class="ok">Quicker: click <b>Fix links...</b> in the builder. It opens each one in Word with the link selected, and can change it to the right bookmark for you.</p>')
    foreach ($g in @($r.BadPlaces | Group-Object From)) {
      [void]$sb.Append('<p class="pg">' + (& $H ([IO.Path]::GetFileName([string]$g.Name))) + '<a href="' + (& $H (Get-FileUrl ([string]$g.Name))) + '">view</a><a href="ms-word:ofe|u|' + (& $H (Get-FileUrl ([string]$g.Name))) + '">edit in Word</a></p><ul>')
      foreach ($x in $g.Group) {
        [void]$sb.Append('<li class="bp"><code>' + (& $H ([IO.Path]::GetFileName([string]$x.Target))) + '#' + (& $H $x.Frag) + '</code>' + $(if ($x.Hits -gt 1) { ' <span class="dim">(' + $x.Hits + ' links)</span>' } else { '' }))
        if ($x.Text) { [void]$sb.Append('<br><span class="dim">In Word, find (Ctrl+F):</span> <b class="find">' + (& $H $x.Text) + '</b>') }
        if ($x.Before -or $x.After) { [void]$sb.Append('<br><span class="ctx">&hellip;' + (& $H $x.Before) + '<mark>' + (& $H $x.Text) + '</mark>' + (& $H $x.After) + '&hellip;</span>') }
        if ($x.Near) { [void]$sb.Append('<br><span class="dim">Just after the bookmark</span> <code>' + (& $H $x.Near) + '</code> &middot; <a href="' + (& $H ((Get-FileUrl ([string]$g.Name)) + '#' + [Uri]::EscapeDataString([string]$x.Near))) + '">view it there</a>') }
        if (@($x.Similar).Count) { [void]$sb.Append('<br><span class="dim">Places with a similar name in ' + (& $H ([IO.Path]::GetFileName([string]$x.Target))) + ':</span> ' + ((@($x.Similar) | ForEach-Object { '<code>' + (& $H $_) + '</code>' }) -join ', ')) }
        [void]$sb.Append('</li>')
      }
      [void]$sb.Append('</ul>')
    }
  }
  # Bible references to a verse that isn't there
  $bv = @($r.BadVerses)
  [void]$sb.Append('<h2>Bible references to a verse that isn''t there (' + $bv.Count + ')</h2>')
  if (-not $bv.Count) { [void]$sb.Append('<p class="ok">Every Bible reference written in your notes (like Eph 2:8) points to a verse in your Bible pages.</p>') }
  else {
    [void]$sb.Append('<p class="dim">These references are written in your notes, but that chapter or verse isn''t in your Bible page for the book (checked against its verse bookmarks, chpt_<i>chapter</i>_<i>verse</i>). Usually a typing slip, like "Eph 7:2" for "Eph 2:7". Copy the reference, open the page in Word and find it with Ctrl+F.</p>')
    foreach ($g in @($bv | Group-Object Page)) {
      [void]$sb.Append('<p class="pg">' + (& $H ([IO.Path]::GetFileName([string]$g.Name))) + '<a href="' + (& $H (Get-FileUrl ([string]$g.Name))) + '">view</a><a href="ms-word:ofe|u|' + (& $H (Get-FileUrl ([string]$g.Name))) + '">edit in Word</a></p><ul>')
      foreach ($x in $g.Group) { [void]$sb.Append('<li><b class="find">' + (& $H $x.Ref) + '</b> <span class="dim">&middot; no verse ' + (& $H $x.Missing) + ' in your ' + (& $H $x.Book) + ' page</span></li>') }
      [void]$sb.Append('</ul>')
    }
  }
  # size
  [void]$sb.Append('<h2>What makes the book this size</h2>')
  if ($r.Sizes.Count) {
    $tot = [Math]::Max(1, ($r.Sizes | Measure-Object Bytes -Sum).Sum)
    [void]$sb.Append('<table><tr><th>Kind</th><th class="n">Files</th><th class="n">Size</th><th>Share</th></tr>')
    foreach ($g in @($r.Sizes | Group-Object Kind | Sort-Object { ($_.Group | Measure-Object Bytes -Sum).Sum } -Descending)) {
      $s = ($g.Group | Measure-Object Bytes -Sum).Sum; $pc = [Math]::Round(100 * $s / $tot)
      [void]$sb.Append('<tr><td>' + (& $H $g.Name) + '</td><td class="n">' + $g.Count + '</td><td class="n">' + (Format-Size $s) + '</td><td><div class="bar"><i style="width:' + $pc + '%"></i></div> ' + $pc + '%</td></tr>')
    }
    [void]$sb.Append('</table><p class="pg">The 30 biggest files</p><table><tr><th>File</th><th class="n">Size in the book</th></tr>')
    foreach ($s in @($r.Sizes | Sort-Object Bytes -Descending | Select-Object -First 30)) { [void]$sb.Append('<tr><td><a href="' + (& $H (Get-FileUrl $s.Path)) + '">' + (& $H ([IO.Path]::GetFileName($s.Path))) + '</a> <span class="dim">' + (& $H (Split-Path -Parent $s.Path)) + '</span></td><td class="n">' + (Format-Size $s.Bytes) + '</td></tr>') }
    [void]$sb.Append('</table>')
    if ($r.PicBytes -gt 0.5 * $tot -and -not $r.Shrink) { [void]$sb.Append('<p class="bad">Pictures are most of the book and are kept full size: turn on "Shrink large pictures" on the Pictures tab to make it much smaller.</p>') }
  }
  # pages that nothing links to
  [void]$sb.Append('<h2>Word pages not in the book (' + $r.Orphans.Count + ')</h2>')
  if ($r.Orphans.Count) {
    [void]$sb.Append('<p class="dim">Web pages in the same folders as the book''s pages that no page in the book links to (so they can''t be reached from Contents). Link to them, or ignore any you don''t need.</p><details><summary>Show them</summary><ul>')
    foreach ($o in $r.Orphans) { [void]$sb.Append('<li>' + (& $H ([IO.Path]::GetFileName($o))) + ' <a href="' + (& $H (Get-FileUrl $o)) + '">view</a> &middot; <a href="ms-word:ofe|u|' + (& $H (Get-FileUrl $o)) + '">edit in Word</a> <span class="dim">' + (& $H (Split-Path -Parent $o)) + '</span></li>') }
    [void]$sb.Append('</ul></details>')
  } else { [void]$sb.Append('<p class="ok">Every Word page in your notes folders is in the book.</p>') }
  # jw.org references
  if ($r.AutoOn) {
    [void]$sb.Append('<h2>jw.org references (' + $r.AutoLinks.Count + ' linked, ' + $r.AutoMissing.Count + ' not found)</h2>')
    if ($r.AutoMissing.Count) {
      [void]$sb.Append('<p class="dim">These Watchtower / Awake! references could not be matched to an article on wol.jw.org (the page may be outside any article, or the reference may be mistyped). To link one, add it on the Web links tab.</p><ul>')
      foreach ($x in $r.AutoMissing) { [void]$sb.Append('<li><code>' + (& $H $x.Text) + '</code> <span class="dim">in</span> <a href="ms-word:ofe|u|' + (& $H (Get-FileUrl $x.Page)) + '">' + (& $H ([IO.Path]::GetFileName($x.Page))) + '</a></li>') }
      [void]$sb.Append('</ul>')
    }
    if ($r.AutoLinks.Count) { [void]$sb.Append('<details><summary>Show the linked references</summary><ul>'); foreach ($x in $r.AutoLinks) { [void]$sb.Append('<li><a href="' + (& $H $x.url) + '">' + (& $H $x.text) + '</a></li>') }; [void]$sb.Append('</ul></details>') }
  }
  # left out + pages
  [void]$sb.Append('<h2>Pages left out (' + $r.Beyond.Count + ')</h2>')
  if ($r.Beyond.Count) { [void]$sb.Append('<p class="dim">Linked pages deeper than ' + $r.Depth + ' levels' + $(if ($r.SubOnly) { ', or outside the start folder' } else { '' }) + '. Raise the link depth on the Links tab to include them.</p><ul>'); foreach ($v in $r.Beyond) { [void]$sb.Append('<li><a href="' + (& $H (Get-FileUrl $v)) + '">' + (& $H $v) + '</a></li>') }; [void]$sb.Append('</ul>') } else { [void]$sb.Append('<p class="dim">None.</p>') }
  [void]$sb.Append('<h2>Pages in the book (' + $r.Pages + ')</h2><details><summary>Show all pages</summary><table><tr><th>Level</th><th>Page</th></tr>')
  foreach ($pg in $r.PageList) { [void]$sb.Append('<tr><td>' + $pg.Level + '</td><td><a href="' + (& $H (Get-FileUrl $pg.Path)) + '">' + (& $H $pg.Path) + '</a></td></tr>') }
  [void]$sb.Append('</table></details></body></html>')
  [IO.File]::WriteAllText($r.ReportPath, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
}

# ---- 1.9: Watchtower and Awake! references (e.g. "w18.05 19 \u00b68-9", "w94 8/1 13", "g 1/12 5") found in your notes are
#      looked up once on wol.jw.org (the Watchtower Online Library) and become links to the article (and paragraph).
#      Answers are remembered in "jw.org references.txt", so later builds need no internet for them.
$RefRx = [regex]('(?<![\w.])(?:(?<pub>ws|wp|w|g)(?<yy>\d{2})(?:\.(?<mm>\d{1,2})|\s(?<m>\d{1,2})/(?<d>\d{1,2}))|(?<pub>g)\s(?<m>\d{1,2})/(?<gy>\d{2}))\s(?<pg>\d{1,3})(?:\s?[-\u2013]\s?\d{1,3})?(?:\s?\u00b6\s?(?<par>\d{1,3})(?:\s?[-\u2013,]\s?\d{1,3})*)?')
$MonthNames = @('', 'january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december')
$WolCacheFile = Join-Path $AppDir 'jw.org references.txt'
function Get-PageRefs($r) {
  $t = [regex]::Replace($r.Text, '(?is)<!--.*?-->|<style\b.*?</style>|<script\b.*?</script>|<head\b.*?</head>', ' ')
  $t = [regex]::Replace($t, '(?i)<br\b[^>]*>|</(p|div|td|th|li|h\d|tr|table)\s*>', ' ')
  $t = [regex]::Replace($t, '<[^>]*>', '')
  $t = Fix-Chars $r $t
  $t = [Net.WebUtility]::HtmlDecode($t)
  $t = [regex]::Replace($t, '[\s\u00a0]+', ' ')
  $seen = @{}
  foreach ($m in $RefRx.Matches($t)) { $v = $m.Value.Trim(); if (-not $seen.ContainsKey($v)) { $seen[$v] = 1 } }
  @($seen.Keys)
}
function Load-WolCache {
  $script:Wol = @{ R = @{}; I = @{}; P = @{}; L = @{}; W = @{} }; $script:WolDirty = $false; $script:WolOffline = $false; $script:WolFetches = 0
  if (Test-Path -LiteralPath $WolCacheFile) {
    $lines = [IO.File]::ReadAllLines($WolCacheFile, [Text.Encoding]::UTF8)
    # answers saved before 2.0.1 missed Awake! issues of 2006-2015 ("g 11/12"): look those up again
    $old = -not ($lines.Count -and $lines[0] -eq 'V|2')
    foreach ($line in $lines) {
      $p = $line.Split("`t"); if ($p.Count -lt 3 -or -not $script:Wol.ContainsKey($p[0])) { continue }
      if ($old -and (($p[0] -eq 'I' -and -not $p[2]) -or ($p[0] -eq 'R' -and $p[2].StartsWith('- ')))) { $script:WolDirty = $true; continue }
      $script:Wol[$p[0]][$p[1]] = $p[2]
    }
  }
}
function Save-WolCache {
  if (-not $script:WolDirty) { return }
  $out = New-Object 'System.Collections.Generic.List[string]'
  $out.Add('V|2')
  foreach ($k in @('L', 'I', 'P', 'R', 'W')) { foreach ($e in $script:Wol[$k].GetEnumerator()) { $out.Add("$k`t$($e.Key)`t$($e.Value)") } }
  try { [IO.File]::WriteAllLines($WolCacheFile, $out, [Text.Encoding]::UTF8) } catch { }
}
function Get-Wol([string]$path) {
  if ($script:WolOffline) { throw 'offline' }
  $wc = New-Object Net.WebClient; $wc.Encoding = [Text.Encoding]::UTF8
  $wc.Headers['User-Agent'] = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) PocketBibleReaderBuilder'
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
  $script:WolFetches++
  try { return $wc.DownloadString('https://wol.jw.org' + $path) }
  catch {
    $resp = $_.Exception.InnerException.Response; if (-not $resp) { $resp = $_.Exception.Response }
    if ($resp -and [int]$resp.StatusCode -eq 404) { return '' }
    $script:WolOffline = $true; throw
  } finally { $wc.Dispose() }
}
# the library links on a Online Library page that lie under $under
function Get-WolLinks([string]$page, [string]$under) {
  if ($script:Wol.L.ContainsKey($page)) { return @($script:Wol.L[$page].Split(' ') | Where-Object { $_ }) }
  $html = Get-Wol $page
  $set = [ordered]@{}
  foreach ($m in [regex]::Matches($html, 'href="(' + [regex]::Escape($under) + '/[^"#?]+)"')) { $set[$m.Groups[1].Value] = 1 }
  $yr = [regex]::Match($page, '-(\d{4})(/|$)')
  if (-not $yr.Success -or [int]$yr.Groups[1].Value -lt (Get-Date).Year - 1) { $script:Wol.L[$page] = (@($set.Keys) -join ' '); $script:WolDirty = $true }
  @($set.Keys)
}
# the page listing one issue's articles, e.g. .../the-watchtower-1994/august-1 or .../the-watchtower-2018/study-edition/may
function Find-WolIssue([string]$kind, [int]$year, [string]$slug, [string]$edition) {
  $yp = "/en/wol/library/r1/lp-e/all-publications/$kind/" + $(if ($kind -eq 'awake') { 'awake-' } else { 'the-watchtower-' }) + $year
  $links = Get-WolLinks $yp $yp
  $hit = @($links | Where-Object { $_ -match ('/' + [regex]::Escape($slug) + '$') })
  if ($hit.Count) { $pref = @($hit | Where-Object { $edition -and $_ -match "/$edition/" }); return $(if ($pref.Count) { $pref[0] } else { $hit[0] }) }
  # years split into editions (public / study / simplified): look inside them, the expected one first
  $eds = @($links | Where-Object { $_ -match '/[^/]*edition$' } | Sort-Object { if ($edition -and $_ -match "/$edition$") { 0 } else { 1 } })
  foreach ($e in $eds) {
    $hit = @(Get-WolLinks $e $e | Where-Object { $_ -match ('/' + [regex]::Escape($slug) + '$') })
    if ($hit.Count) { return $hit[0] }
  }
  return $null
}
# an issue's articles with the pages each covers: "docid:from-to docid:from-to ..."
function Get-WolArticles([string]$issue) {
  if ($script:Wol.I.ContainsKey($issue)) { return [string]$script:Wol.I[$issue] }
  $html = Get-Wol $issue
  $ids = [ordered]@{}; foreach ($m in [regex]::Matches($html, 'href="/en/wol/d/r1/lp-e/(\d+)"')) { $ids[$m.Groups[1].Value] = 1 }
  $parts = New-Object 'System.Collections.Generic.List[string]'
  foreach ($id in $ids.Keys) {
    $a = Get-Wol "/en/wol/d/r1/lp-e/$id"
    if (-not $a) { continue }
    $t = ([Net.WebUtility]::HtmlDecode($a) -replace '[\u00a0\u2009\u202f]', ' ') -replace '[\u2013\u2014]', '-'
    # the reference line, e.g. "w18 May pp. 17-21", "w94 8/1 pp. 9-14" or (Awake! 2006-2015) "g 11/12 pp. 3-9"
    $m = [regex]::Match($t, '\b(?:w|ws|wp|g)(?:\d{2}|\s\d{1,2}/\d{2})\b[^<\r\n]{0,30}?\bpp?\.\s*(\d+)(?:\s*-\s*(?:pp?\.\s*)?(\d+))?')
    if (-not $m.Success) { continue }
    $from = [int]$m.Groups[1].Value; $to = if ($m.Groups[2].Success) { [int]$m.Groups[2].Value } else { $from }
    $parts.Add("${id}:$from-$to")
    # paragraph numbers -> the place on the page (so a link can open at paragraph 8)
    $pids = [regex]::Matches($a, '\bid="(p\d+)"'); $map = New-Object 'System.Collections.Generic.List[string]'; $have = @{}
    foreach ($pn in [regex]::Matches($a, 'data-pnum="(\d+)"')) {
      $best = $null; foreach ($q in $pids) { if ($q.Index -lt $pn.Index) { $best = $q.Groups[1].Value } else { break } }
      $num = $pn.Groups[1].Value
      if ($best -and -not $have.ContainsKey($num)) { $have[$num] = 1; $map.Add("$num=$best") }
    }
    if ($map.Count) { $script:Wol.P[$id] = ($map -join ' ') }
  }
  $script:Wol.I[$issue] = ($parts -join ' '); $script:WolDirty = $true
  [string]$script:Wol.I[$issue]
}
# a reference as written -> its web address on wol.jw.org ('' when it can't be found)
function Resolve-WolRef([string]$text) {
  $m = $RefRx.Match($text); if (-not $m.Success) { return '' }
  $pub = $m.Groups['pub'].Value
  $yy = if ($m.Groups['yy'].Success) { [int]$m.Groups['yy'].Value } else { [int]$m.Groups['gy'].Value }
  $year = if ($yy -ge 50) { 1900 + $yy } else { 2000 + $yy }
  $page = [int]$m.Groups['pg'].Value
  if ($m.Groups['mm'].Success) {
    $n = [int]$m.Groups['mm'].Value
    $slug = if ($pub -eq 'w' -or $pub -eq 'ws') { if ($n -ge 1 -and $n -le 12) { $MonthNames[$n] } else { '' } } else { "no-$n" }
  } else {
    $mo = [int]$m.Groups['m'].Value; if ($mo -lt 1 -or $mo -gt 12) { return '' }
    $slug = if ($m.Groups['d'].Success) { $MonthNames[$mo] + '-' + [int]$m.Groups['d'].Value } else { $MonthNames[$mo] }
  }
  if (-not $slug) { return '' }
  $kind = if ($pub -eq 'g') { 'awake' } else { 'watchtower' }
  $edition = switch ($pub) { 'w' { 'study-edition' } 'ws' { 'simplified-edition' } 'wp' { 'public-edition' } default { '' } }
  $key = "$pub|$year|$slug|$page"
  $base = $null
  if ($script:Wol.R.ContainsKey($key)) {
    $v = [string]$script:Wol.R[$key]
    if ($v -match '^https') { $base = $v }
    else { try { if (((Get-Date) - [DateTime]::Parse($v.Substring(2))).TotalDays -lt 14) { return '' } } catch { return '' } }   # not found recently: try again in a fortnight
  }
  if (-not $base) {
    if ($script:WolOffline) { return '' }
    try {
      $issue = Find-WolIssue $kind $year $slug $edition
      $docid = $null
      if ($issue) {
        $best = $null
        foreach ($a in ((Get-WolArticles $issue).Split(' ') | Where-Object { $_ })) {
          $q = [regex]::Match($a, '^(\d+):(\d+)-(\d+)$'); if (-not $q.Success) { continue }
          $f = [int]$q.Groups[2].Value; $t = [int]$q.Groups[3].Value
          if ($page -ge $f -and $page -le $t) { $docid = $q.Groups[1].Value; break }
        }
      }
      if ($docid) { $base = "https://wol.jw.org/en/wol/d/r1/lp-e/$docid"; $script:Wol.R[$key] = $base }
      else { $script:Wol.R[$key] = '- ' + (Get-Date -Format 'yyyy-MM-dd') }
      $script:WolDirty = $true
    } catch { return '' }
  }
  if (-not $base) { return '' }
  # open at the paragraph, when the reference gives one and the library page has paragraph numbers
  if ($m.Groups['par'].Success) {
    $id = $base.Substring($base.LastIndexOf('/') + 1)
    if ($script:Wol.P.ContainsKey($id)) {
      foreach ($pair in ([string]$script:Wol.P[$id]).Split(' ')) { $kv = $pair.Split('='); if ($kv.Count -eq 2 -and $kv[0] -eq $m.Groups['par'].Value) { return $base + '#' + $kv[1] } }
    }
  }
  $base
}

# ---- 1.10: the weekly Bible reading for each meeting week (from the Online Library's Meetings page), so the
#      reader's "This week" can open this week's chapters in your own notes. Remembered in the same file.
$BibleBooks = @('GENESIS','EXODUS','LEVITICUS','NUMBERS','DEUTERONOMY','JOSHUA','JUDGES','RUTH','1 SAMUEL','2 SAMUEL','1 KINGS','2 KINGS','1 CHRONICLES','2 CHRONICLES','EZRA','NEHEMIAH','ESTHER','JOB','PSALMS','PSALM','PROVERBS','ECCLESIASTES','SONG OF SOLOMON','ISAIAH','JEREMIAH','LAMENTATIONS','EZEKIEL','DANIEL','HOSEA','JOEL','AMOS','OBADIAH','JONAH','MICAH','NAHUM','HABAKKUK','ZEPHANIAH','HAGGAI','ZECHARIAH','MALACHI','MATTHEW','MARK','LUKE','JOHN','ACTS','ROMANS','1 CORINTHIANS','2 CORINTHIANS','GALATIANS','EPHESIANS','PHILIPPIANS','COLOSSIANS','1 THESSALONIANS','2 THESSALONIANS','1 TIMOTHY','2 TIMOTHY','TITUS','PHILEMON','HEBREWS','JAMES','1 PETER','2 PETER','1 JOHN','2 JOHN','3 JOHN','JUDE','REVELATION')
$ReadingRx = [regex]('>\s*(?<b>' + (($BibleBooks | Sort-Object Length -Descending | ForEach-Object { [regex]::Escape($_).Replace('\ ', '\s+') }) -join '|') + ')\s+(?<c1>\d{1,3})(?:\s*[-\u2013]\s*(?<c2>\d{1,3}))?\s*<')
function Get-IsoWeek([DateTime]$d) {
  $day = [int]$d.DayOfWeek; if ($day -eq 0) { $day = 7 }
  $thu = $d.Date.AddDays(4 - $day)
  [pscustomobject]@{ Year = $thu.Year; Week = [int][Math]::Floor(($thu.DayOfYear - 1) / 7) + 1; Monday = $d.Date.AddDays(1 - $day) }
}
# a list of { y, w, from, reading } for a few weeks back and the weeks ahead that are published
function Get-MeetingWeeks {
  $out = New-Object System.Collections.ArrayList
  if (-not $script:Wol) { Load-WolCache }
  for ($i = -2; $i -le 10; $i++) {
    $iw = Get-IsoWeek ((Get-Date).AddDays(7 * $i))
    $key = "$($iw.Year)/$($iw.Week)"
    $v = $null
    if ($script:Wol.W.ContainsKey($key)) {
      $v = [string]$script:Wol.W[$key]
      if ($v.StartsWith('- ')) { try { if (((Get-Date) - [DateTime]::Parse($v.Substring(2))).TotalDays -lt 3) { continue } } catch { continue }; $v = $null }
    }
    if (-not $v) {
      if ($script:WolOffline) { continue }
      try {
        $html = Get-Wol "/en/wol/meetings/r1/lp-e/$($iw.Year)/$($iw.Week)"
        $m = [regex]::Match($html, 'href="/en/wol/d/r1/lp-e/(\d+)"')
        $reading = ''
        if ($m.Success) {
          $doc = [Net.WebUtility]::HtmlDecode((Get-Wol "/en/wol/d/r1/lp-e/$($m.Groups[1].Value)")) -replace '[\u00a0\u2009\u202f]', ' '
          $r = $ReadingRx.Match($doc)
          if ($r.Success) { $reading = ($r.Groups['b'].Value -replace '\s+', ' ') + ' ' + $r.Groups['c1'].Value + $(if ($r.Groups['c2'].Success) { '-' + $r.Groups['c2'].Value } else { '' }) }
        }
        $script:Wol.W[$key] = $(if ($reading) { $reading } else { '- ' + (Get-Date -Format 'yyyy-MM-dd') }); $script:WolDirty = $true
        if (-not $reading) { continue }
        $v = $reading
      } catch { continue }
    }
    [void]$out.Add([ordered]@{ y = $iw.Year; w = $iw.Week; from = $iw.Monday.ToString('yyyy-MM-dd'); reading = $v })
  }
  @($out)
}

# ---- 1.11: tell your devices about a new build. After a build the builder updates latest.json on your
#      Pocket Bible Reader website (GitHub) - just the book title, when it was made and where to find it - so the
#      reader's library can say "a newer book is ready". Needs a GitHub token (Save tab); stored encrypted for this
#      Windows account only.
$GitHubRepo = 'hullsquashboy/pocket-reader'
function Get-ZipBookInfo([string]$zip) {
  try {
    $za = [IO.Compression.ZipFile]::OpenRead($zip)
    try {
      $en = $za.GetEntry('book.json'); if (-not $en) { return $null }
      $sr = New-Object IO.StreamReader($en.Open(), [Text.Encoding]::UTF8); try { $j = $sr.ReadToEnd() | ConvertFrom-Json } finally { $sr.Dispose() }
      return [pscustomobject]@{ Title = [string]$j.title; Built = [string]$j.built }
    } finally { $za.Dispose() }
  } catch { return $null }
}
function Get-GitHubToken {
  $t = [string]$script:Data.githubToken; if (-not $t) { return '' }
  try { $ss = ConvertTo-SecureString $t; return [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)) } catch { return '' }
}
function Set-GitHubToken([string]$plain) {
  if (-not $plain.Trim()) { $script:Data.githubToken = ''; return }
  $script:Data.githubToken = ConvertTo-SecureString $plain.Trim() -AsPlainText -Force | ConvertFrom-SecureString
}
# where your devices can find the book: the Google Drive or NAS folders it is copied to
function Get-WhereText($book) {
  $out = @()
  foreach ($line in ([string]$book.copyTo -split "`r?`n")) {
    $d = $line.Trim().Trim('"').TrimEnd('\'); if (-not $d) { continue }
    $m = [regex]::Match($d, '(?i)\\My Drive(\\.*)?$')
    if ($m.Success) { $out += ('Google Drive' + $(if ($m.Groups[1].Value) { ' > ' + ($m.Groups[1].Value.Trim('\') -replace '\\', ' > ') } else { '' })) }
    else { $p = $d.Split('\') | Where-Object { $_ }; $out += (($p | Select-Object -Last 2) -join ' > ') }
  }
  $out -join ' or '
}
function Invoke-GitHub([string]$method, [string]$path, $body) {
  $tok = Get-GitHubToken; if (-not $tok) { throw 'No GitHub token' }
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
  $h = @{ Authorization = "Bearer $tok"; Accept = 'application/vnd.github+json'; 'User-Agent' = 'PocketBibleReaderBuilder'; 'X-GitHub-Api-Version' = '2022-11-28' }
  $uri = "https://api.github.com/repos/$GitHubRepo" + $(if ($path) { '/' + $path } else { '' })
  if ($null -ne $body) { Invoke-RestMethod -Method $method -Uri $uri -Headers $h -Body ([Text.Encoding]::UTF8.GetBytes(($body | ConvertTo-Json -Depth 6))) -ContentType 'application/json; charset=utf-8' }
  else { Invoke-RestMethod -Method $method -Uri $uri -Headers $h }
}
function Publish-Latest($book, [string]$OutFile, [switch]$Force) {
  if (-not (Get-GitHubToken)) { return }
  $info = Get-ZipBookInfo $OutFile; if (-not $info -or -not $info.Title) { return }
  $where = Get-WhereText $book
  $mark = "$($info.Title)|$($info.Built)|$where"
  $rec = Join-Path $AppDir 'published.txt'
  $done = @(); if (Test-Path -LiteralPath $rec) { $done = @([IO.File]::ReadAllLines($rec, [Text.Encoding]::UTF8)) }
  if (-not $Force -and $done -contains $mark) { return }
  try {
    $sha = $null; $books = @()
    try {
      $cur = Invoke-GitHub 'GET' 'contents/latest.json' $null
      $sha = $cur.sha
      $old = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(($cur.content -replace '\s', ''))) | ConvertFrom-Json
      $books = @($old.books | Where-Object { $_ -and $_.title -ne $info.Title })
    } catch {
      $resp = $_.Exception.Response
      if (-not ($resp -and [int]$resp.StatusCode -eq 404)) { throw }
    }
    $books += [ordered]@{ title = $info.Title; built = $info.Built; where = $where; local = (Split-Path -Parent $OutFile); size = (Get-Item -LiteralPath $OutFile).Length }
    $json = [ordered]@{ format = 'pocket-reader-latest'; updated = (Get-Date).ToString('yyyy-MM-dd HH:mm'); books = @($books) } | ConvertTo-Json -Depth 4
    $body = [ordered]@{ message = "New build of $($info.Title) ($($info.Built))"; content = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)) }
    if ($sha) { $body.sha = $sha }
    [void](Invoke-GitHub 'PUT' 'contents/latest.json' $body)
    $keep = @($done | Where-Object { -not $_.StartsWith($info.Title + '|') }) + $mark
    [IO.File]::WriteAllLines($rec, [string[]]$keep, [Text.Encoding]::UTF8)
    Write-Log "  Your devices were told about this build (they'll show it within a few minutes)." 'DarkGreen'
  } catch {
    $msg = $_.Exception.Message
    if ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 401) { $msg = 'the GitHub token was refused - make a new one (Save tab)' }
    Write-Log "  Couldn't tell your devices about this build: $msg" 'DarkOrange'
  }
}

# ---- 2.2: links to a place (#name) that isn't in the page they point to
function Find-BadPlaces($fragsOf, $anchorsOf, $pages) {
  $bad = New-Object System.Collections.ArrayList
  foreach ($fromKey in @($fragsOf.Keys)) {
    $list = $fragsOf[$fromKey]
    if ($null -eq $list) { continue }
    $fromPath = [string]$fromKey
    if ($pages.Contains($fromKey)) { $fromPath = [string]($pages[[object]$fromKey].Path) }
    foreach ($item in $list) {
      $targetKey = ([string]$item.Target).ToLowerInvariant()
      if (-not $anchorsOf.ContainsKey($targetKey)) { continue }
      $set = $anchorsOf[$targetKey]
      if ($null -eq $set) { continue }
      $name = [string]$item.Frag
      if ($set.Contains($name)) { continue }
      # Word sometimes writes a long link one letter shorter than the bookmark: the reader finds those, so they're fine
      if ($name.Length -ge 24) {
        $count = 0
        foreach ($other in $set) {
          $o = [string]$other
          if ($o.Length -gt $name.Length) { if ($o.Length -le ($name.Length + 3)) { if ($o.StartsWith($name, [StringComparison]::OrdinalIgnoreCase)) { $count++ } } }
        }
        if ($count -eq 1) { continue }
      }
      [void]$bad.Add([pscustomobject]@{ From = $fromPath; Target = [string]$item.Target; Frag = $name })
    }
  }
  return ,$bad
}
# ---- 2.3: where each link to a missing place is in its page, so it is easy to find in Word:
#      the link's own words, the words around it, the nearest bookmark before it, and similar names that do exist.
function Add-PlaceContext($bad, $anchorsOf) {
  $plain = { param($r, $h) ((([Net.WebUtility]::HtmlDecode((Fix-Chars $r ([regex]::Replace([regex]::Replace($h, '(?is)<(script|style)\b.*?</\1>', ' '), '<[^>]*>', ''))))) -replace '[\s\u00a0]+', ' ')) }
  foreach ($g in @($bad | Group-Object From)) {
    $r = $null; try { $r = Read-Page ([string]$g.Name) } catch { continue }
    $html = [regex]::Replace($r.Text, '<!--[\s\S]*?-->', { param($m) ' ' * $m.Length })
    $hrefs = [regex]::Matches($html, '(?is)<a\b[^>]*?\bhref\s*=\s*(?:"([^"]*)"|''([^'']*)''|([^\s>]+))[^>]*>(.*?)</a>')
    $marks = [regex]::Matches($html, '(?i)\b(?:name|id)\s*=\s*["'']?([^"''\s>]+)')
    foreach ($x in $g.Group) {
      $x | Add-Member -NotePropertyName Text -NotePropertyValue '' -Force
      $x | Add-Member -NotePropertyName Before -NotePropertyValue '' -Force
      $x | Add-Member -NotePropertyName After -NotePropertyValue '' -Force
      $x | Add-Member -NotePropertyName Near -NotePropertyValue '' -Force
      $x | Add-Member -NotePropertyName Similar -NotePropertyValue @() -Force
      $x | Add-Member -NotePropertyName Hits -NotePropertyValue 0 -Force
      foreach ($m in $hrefs) {
        $v = if ($m.Groups[1].Success) { $m.Groups[1].Value } elseif ($m.Groups[2].Success) { $m.Groups[2].Value } else { $m.Groups[3].Value }
        $v = [Net.WebUtility]::HtmlDecode($v); $i = $v.IndexOf('#'); if ($i -lt 0) { continue }
        $fr = $v.Substring($i + 1); try { $fr = [Uri]::UnescapeDataString($fr) } catch { }
        if ($fr -ne [string]$x.Frag) { continue }
        $x.Hits++
        if ($x.Hits -gt 1) { continue }
        $x.Text = (& $plain $r $m.Groups[4].Value).Trim()
        $b0 = [Math]::Max(0, $m.Index - 1500); $x.Before = (& $plain $r $html.Substring($b0, $m.Index - $b0)); if ($x.Before.Length -gt 70) { $x.Before = $x.Before.Substring($x.Before.Length - 70) }
        $e0 = $m.Index + $m.Length; $x.After = (& $plain $r $html.Substring($e0, [Math]::Min(1500, $html.Length - $e0))); if ($x.After.Length -gt 60) { $x.After = $x.After.Substring(0, 60) }
        # (Word's hidden bookmarks such as _Hlt123 or _Toc456 are skipped - they mean nothing to you)
        foreach ($k in $marks) { if ($k.Index -lt $m.Index) { if (-not $k.Groups[1].Value.StartsWith('_')) { $x.Near = $k.Groups[1].Value } } else { break } }
      }
      # names in the target page that look like what was meant
      $set = $anchorsOf[([string]$x.Target).ToLowerInvariant()]
      if ($set) {
        $stem = ([string]$x.Frag).TrimEnd('_')
        while ($stem.Length -gt 3) {
          $hits = @($set | Where-Object { $_.StartsWith($stem, [StringComparison]::OrdinalIgnoreCase) } | Sort-Object Length | Select-Object -First 6)
          if ($hits.Count) { $x.Similar = $hits; break }
          $cut = $stem.LastIndexOf('_'); if ($cut -lt 4) { break }; $stem = $stem.Substring(0, $cut)
        }
      }
    }
  }
}

# ---- 2.0: Word pages in the same folders as the book's pages that nothing links to
function Find-Orphans($pages, $beyond) {
  # only the folders that hold pages of the book (not the folders above or beside them)
  $dirs = @($pages.Values | ForEach-Object { Split-Path -Parent $_.Path } | Sort-Object -Unique)
  $out = New-Object System.Collections.ArrayList
  foreach ($sd in $dirs) {
    try {
      foreach ($f in [IO.Directory]::EnumerateFiles($sd, '*.htm*', [IO.SearchOption]::TopDirectoryOnly)) {
        if ($f -notmatch '(?i)\.html?$' -or [IO.Path]::GetFileName($f).StartsWith('~$')) { continue }
        $k = $f.ToLowerInvariant()
        if ($pages.Contains($k) -or $beyond.Contains($k)) { continue }
        [void]$out.Add($f); if ($out.Count -ge 3000) { break }
      }
    } catch { }
  }
  @($out | Sort-Object)
}
# ---- 2.0: check the web links in your notes (and on the Web links tab) still open
function Test-WebLink([string]$url) {
  foreach ($m in @('HEAD', 'GET')) {
    try {
      $rq = [Net.HttpWebRequest]::Create($url); $rq.Method = $m; $rq.Timeout = 15000; $rq.AllowAutoRedirect = $true
      $rq.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) PocketBibleReaderBuilder'
      if ($m -eq 'GET') { $rq.AddRange(0, 2047) }
      $rs = $rq.GetResponse(); $code = [int]$rs.StatusCode; $rs.Close(); return $code
    } catch [Net.WebException] {
      $rs = $_.Exception.Response
      if ($rs) { $code = [int]$rs.StatusCode; $rs.Close(); if ($code -eq 405 -or $code -eq 403 -and $m -eq 'HEAD') { continue }; return $code }
      if ($m -eq 'GET') { return -1 }
    } catch { if ($m -eq 'GET') { return -1 } }
  }
  return -1
}
function Invoke-LinkCheck($b) {
  if (-not $b.lastState) { Write-Log 'Build the book first, so the builder knows which web links it has.' 'DarkOrange'; return }
  $wf = $b.lastState -replace '\.txt$', ' web.txt'
  if (-not (Test-Path -LiteralPath $wf)) { Write-Log 'Build the book once with builder 2.0 first (it notes the web links in your pages).' 'DarkOrange'; return }
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
  $items = [ordered]@{}
  foreach ($line in [IO.File]::ReadAllLines($wf, [Text.Encoding]::UTF8)) { $p = $line.Split("`t"); if ($p[0] -and -not $items.Contains($p[0])) { $items[$p[0]] = $(if ($p.Count -gt 1) { $p[1] } else { '' }) } }
  Write-Log "Checking $($items.Count) web link(s)..." 'Navy'
  $bad = New-Object System.Collections.ArrayList; $unsure = New-Object System.Collections.ArrayList; $i = 0
  foreach ($e in $items.GetEnumerator()) {
    $i++; Set-Progress "Checking web links: $i of $($items.Count)" ([int](100 * $i / [Math]::Max(1, $items.Count)))
    $code = Test-WebLink $e.Key
    if ($code -eq 404 -or $code -eq 410) { [void]$bad.Add([pscustomobject]@{ Url = $e.Key; Page = $e.Value; Code = $code }) }
    elseif ($code -lt 200 -or $code -ge 400) { [void]$unsure.Add([pscustomobject]@{ Url = $e.Key; Page = $e.Value; Code = $code }) }
  }
  $H = { param($x) [Net.WebUtility]::HtmlEncode([string]$x) }
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Web link check - ' + (& $H $b.name) + '</title><style>body{font:15px/1.45 "Segoe UI",system-ui,sans-serif;margin:24px auto;max-width:1000px;padding:0 20px}h2{font-size:18px;border-bottom:1px solid #ddd}.dim{color:#666}code{overflow-wrap:anywhere}</style></head><body>')
  [void]$sb.Append('<h1>Web link check</h1><p class="dim">' + (& $H $b.name) + ' &middot; ' + (Get-Date -Format 'yyyy-MM-dd HH:mm') + ' &middot; ' + $items.Count + ' links checked</p>')
  foreach ($grp in @(@('Links that no longer open (' + $bad.Count + ')', $bad, 'The site says the page is gone (404). Find the new address and update the link in Word.'), @('Links that could not be checked (' + $unsure.Count + ')', $unsure, 'No answer, or the site refused the check - these may still work in a browser.'))) {
    [void]$sb.Append('<h2>' + (& $H $grp[0]) + '</h2><p class="dim">' + (& $H $grp[2]) + '</p><ul>')
    foreach ($x in $grp[1]) { [void]$sb.Append('<li><a href="' + (& $H $x.Url) + '"><code>' + (& $H $x.Url) + '</code></a> <span class="dim">(' + $x.Code + ')</span><br><span class="dim">in</span> ' + $(if ($x.Page -match '^[A-Za-z]:\\') { '<a href="ms-word:ofe|u|' + (& $H (Get-FileUrl $x.Page)) + '">' + (& $H ([IO.Path]::GetFileName($x.Page))) + '</a>' } else { (& $H $x.Page) }) + '</li>') }
    [void]$sb.Append('</ul>')
  }
  [void]$sb.Append('</body></html>')
  $rp = Join-Path (Split-Path -Parent $b.lastReport) ($b.name + ' - web link check.html')
  try { [IO.File]::WriteAllText($rp, $sb.ToString(), (New-Object Text.UTF8Encoding($true))) } catch { $rp = Join-Path $AppDir 'web link check.html'; [IO.File]::WriteAllText($rp, $sb.ToString(), (New-Object Text.UTF8Encoding($true))) }
  Write-Log ("  {0} link(s) no longer open, {1} couldn't be checked. The list: {2}" -f $bad.Count, $unsure.Count, $rp) $(if ($bad.Count) { 'DarkOrange' } else { 'DarkGreen' })
  Open-InBrowser $rp
}
# Copies the finished book to each "Also copy to" folder (Google Drive, the NAS, a USB stick ...).
# A copy is only made when the file there is missing or different, and goes in under a temporary name
# first so a syncing program never picks up a half-copied book. A folder that can't be reached is
# skipped with a warning - it never stops the build.
# 2.4: a picture ready for the book (kept in the entry cache, so it is only shrunk once)
function Get-PicEntry([string]$p, [string]$st, [int]$max, [int]$q, [int]$pct, [bool]$jpeg) {
  $key = Get-Hash ("I2|$($p.ToLowerInvariant())|$st|$max|$q|$pct|$jpeg")
  $cf = Join-Path $EntryDir ($key + '.prz')
  $e = [PrZip]::Load($cf); $made = $false
  if (-not $e) {
    $ext = [IO.Path]::GetExtension($p).ToLowerInvariant()
    $e = [PrZip]::Make((Shrink-Image $p $max $q $pct $jpeg), ($ext -match '^\.(bmp|svg)$'))
    [PrZip]::Save($cf, $e); $made = $true
  }
  [pscustomobject]@{ Entry = $e; Key = $key; Made = $made }
}
# 2.4: the pages in one folder (and its sub-folders), with the pictures they show, for "Build one part"
function Get-PartSet($pages, $assets, $linksOf, [string]$dir) {
  $set = New-Object 'System.Collections.Generic.HashSet[string]'
  $pl = $dir.ToLowerInvariant()
  foreach ($pg in $pages.Values) {
    $k = $pg.Path.ToLowerInvariant()
    if (-not $k.StartsWith($pl)) { continue }
    [void]$set.Add($k)
    $ls = $linksOf[$k]
    if (-not $ls) { continue }
    foreach ($l in $ls) { $t = ([string]$l.Path).ToLowerInvariant(); if ($assets.Contains($t)) { [void]$set.Add($t) } }
  }
  foreach ($k in @($assets.Keys)) { if (([string]$k).StartsWith($pl)) { [void]$set.Add([string]$k) } }
  ,$set
}
# after a whole-book build an older "- part.zip" is already in the book: remove it (and its copies) so it isn't added by mistake
function Remove-PartFiles($book, [string]$partFile) {
  $name = Split-Path -Leaf $partFile
  $dirs = New-Object System.Collections.ArrayList
  [void]$dirs.Add((Split-Path -Parent $partFile))
  foreach ($line in ([string]$book.copyTo -split "`r?`n")) { $d = $line.Trim().Trim('"').TrimEnd('\'); if ($d) { [void]$dirs.Add($d) } }
  foreach ($d in $dirs) {
    $f = Join-Path $d $name
    try { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force; Write-Log "  Removed the older part file (it is in the whole book now): $f" } } catch { }
  }
}
function Copy-BookToFolders($book, [string]$OutFile) {
  $mainDir = Split-Path -Parent $OutFile
  $name = Split-Path -Leaf $OutFile
  $src = Get-Item -LiteralPath $OutFile
  foreach ($line in ([string]$book.copyTo -split "`r?`n")) {
    $dir = $line.Trim().Trim('"').TrimEnd('\')
    if (-not $dir) { continue }
    if ($dir -eq $mainDir.TrimEnd('\')) { continue }
    try {
      if (-not (Test-Path -LiteralPath $dir -PathType Container)) { Write-Log "  Copy skipped - folder not found (is that drive connected?): $dir" 'DarkOrange'; continue }
      $dest = Join-Path $dir $name
      if (Test-Path -LiteralPath $dest) {
        $d = Get-Item -LiteralPath $dest
        if ($d.Length -eq $src.Length -and $d.LastWriteTimeUtc -ge $src.LastWriteTimeUtc) { Write-Log "  Copy already up to date: $dest" 'DarkGreen'; continue }
      }
      Set-Progress "Copying to $dir" -1
      $tmp = $dest + '.copying'
      Copy-Item -LiteralPath $OutFile -Destination $tmp -Force
      (Get-Item -LiteralPath $tmp).LastWriteTimeUtc = $src.LastWriteTimeUtc
      Move-Item -LiteralPath $tmp -Destination $dest -Force
      Write-Log "  Copied to: $dest" 'DarkGreen'
    } catch {
      Remove-Item -LiteralPath ($dest + '.copying') -Force -ErrorAction SilentlyContinue
      Write-Log ("  Copy to $dir failed: " + $_.Exception.Message) 'Firebrick'
    }
  }
}

function Invoke-BookBuild($book, [string]$PartDir = '') {
  $start = [string]$book.start
  if (-not $start -or -not (Test-Path -LiteralPath $start -PathType Leaf)) { throw "The start page was not found: $start" }
  $start    = [IO.Path]::GetFullPath($start)
  $startDir = (Split-Path -Parent $start).TrimEnd('\') + '\'
  $Depth    = [Math]::Max(1, [int]$book.depth)
  $ImagesOn = [bool]$book.images
  $MaxImage = if ($ImagesOn -and $book.shrink) { [int]$book.maxImage } else { 0 }
  $PicPct = if ($ImagesOn -and $book.picPct) { [Math]::Max(10, [Math]::Min(100, [int]$book.picPct)) } else { 100 }
  $ToJpeg = [bool]($ImagesOn -and ($null -eq $book.toJpeg -or $book.toJpeg))
  $Quality  = [Math]::Min(100, [Math]::Max(30, [int]$book.jpegQuality))
  $SubOnly  = [bool]$book.subDirOnly
  $title    = if ([string]$book.name -and $book.name.Trim()) { $book.name.Trim() } else { [IO.Path]::GetFileNameWithoutExtension($start) }
  $outDir   = if ([string]$book.outFolder -and $book.outFolder.Trim()) { $book.outFolder.Trim() } else { Split-Path -Parent $start }
  if (-not (Test-Path -LiteralPath $outDir -PathType Container)) { throw "The save folder does not exist: $outDir" }
  $fileName = if ([string]$book.outName -and $book.outName.Trim()) { $book.outName.Trim() } else { $title }
  foreach ($c in [IO.Path]::GetInvalidFileNameChars()) { $fileName = $fileName.Replace([string]$c, '-') }
  if ($fileName -notmatch '\.zip$') { $fileName += '.zip' }
  $OutFile = Join-Path $outDir $fileName
  $baseName = [IO.Path]::GetFileNameWithoutExtension($fileName)
  # 2.4: a smaller copy for phones (pictures smaller still, all saved as JPEG where possible)
  $PhoneOn  = [bool]($book.phoneCopy -and $ImagesOn)
  $PhonePct = if ($book.phonePct) { [Math]::Max(10, [Math]::Min(100, [int]$book.phonePct)) } else { 50 }
  $PhonePicPct = [Math]::Max(5, [int][Math]::Round($PicPct * $PhonePct / 100))
  $PhoneQ   = [Math]::Min($Quality, 75)
  $PhoneFile = Join-Path $outDir ($baseName + ' - phone.zip')
  # 2.4: build one part - only the pages in one folder, as a small file the reader adds to the book it already has
  $PartOn = [bool]$PartDir
  $PartFile = Join-Path $outDir ($baseName + ' - part.zip')
  $baseInfo = $null
  if ($PartOn) {
    $PartDir = [IO.Path]::GetFullPath($PartDir).TrimEnd('\') + '\'
    $baseInfo = Get-ZipBookInfo $OutFile
    if (-not $baseInfo -or -not $baseInfo.Built) { throw "Build the whole book first - a part is added to that book file ($OutFile)." }
  }

  Write-Log $(if ($PartOn) { "Building one part of '$title': $PartDir  (builder $AppVersion)" } else { "Building '$title'  (builder $AppVersion)" }) 'Navy'
  Write-Log "  Start page: $start"
  Write-Log ("  Link depth: $Depth" + $(if ($SubOnly) { ' (only into the start folder)' } else { '' }) + ";  pictures: " + $(if (-not $ImagesOn) { 'left out' } elseif ($MaxImage) { "shrunk to fit $MaxImage px" } else { 'full size' }) + $(if ($ImagesOn -and $PicPct -lt 100) { ", then to $PicPct%" } else { '' }) + $(if ($ToJpeg) { '; photos saved as JPEG' } else { '' }) + $(if ($PhoneOn) { "; phone-size copy with pictures at $PhonePct%" } else { '' }))

  # ---- follow the links (a page whose date and size haven't changed isn't read again: its links are remembered)
  $pages    = [ordered]@{}
  $assets   = [ordered]@{}
  $problems = [ordered]@{}
  $beyond   = [ordered]@{}
  $stamp    = @{}      # lower-case path -> "ticks|size"
  $linksOf  = @{}      # lower-case page path -> its links
  $exists   = @{}
  $reread   = 0
  $refsFound = [ordered]@{}   # jw.org reference as written -> first page it is in
  $websFound = [ordered]@{}   # web address in a page -> first page it is in
  $anchorsOf = @{}; $fragsOf = @{}   # places (#names) in each page, and each page's links to a place
  $vrefsOf = @{}                     # Bible references written in each page
  $queue    = New-Object 'System.Collections.Generic.Queue[object]'
  $first = [pscustomobject]@{ Path = $start; Level = 1; Title = ''; Parent = '' }
  $pages[$start.ToLowerInvariant()] = $first; $queue.Enqueue($first)
  # 2.0: other start pages gathered into the same book (e.g. Bible Books and References)
  $extraStarts = New-Object System.Collections.ArrayList
  foreach ($line in ([string]$book.extraStarts -split "`r?`n")) {
    $x = $line.Trim().Trim('"'); if (-not $x) { continue }
    if (-not [IO.File]::Exists($x)) { Write-Log "  Other start page not found: $x" 'DarkOrange'; continue }
    $xk = $x.ToLowerInvariant(); [void]$extraStarts.Add($x)
    if (-not $pages.Contains($xk)) { $o = [pscustomobject]@{ Path = $x; Level = 1; Title = ''; Parent = '' }; $pages[$xk] = $o; $queue.Enqueue($o) }
  }
  if ($extraStarts.Count) { Write-Log "  Other start pages: $($extraStarts.Count)" }
  $n = 0
  while ($queue.Count -gt 0) {
    $pg = $queue.Dequeue(); $n++
    Set-Progress "Following links: page $n of $($pages.Count) found - $([IO.Path]::GetFileName($pg.Path))" ([int](40 * $n / [Math]::Max(1, $pages.Count)))
    $pk = $pg.Path.ToLowerInvariant()
    $info = Get-PageLinks $pg.Path
    if (-not $info) { $problems[$pg.Path] = [pscustomobject]@{ Target = $pg.Path; From = ''; Note = '(could not be read)' }; continue }
    if ($info.Read) { $reread++ }
    $stamp[$pk] = $info.Stamp; $linksOf[$pk] = $info.Links; $pg.Title = $info.Title
    foreach ($x in @($info.Refs)) { if ($x -and -not $refsFound.Contains($x)) { $refsFound[$x] = $pg.Path } }
    foreach ($x in @($info.Webs)) { if ($x -and -not $websFound.Contains($x)) { $websFound[$x] = $pg.Path } }
    $anchorsOf[$pk] = $info.Anchors; $fragsOf[$pk] = $info.Frags; $vrefsOf[$pk] = $info.VRefs
    foreach ($l in $info.Links) {
      $ext = [IO.Path]::GetExtension($l.Path).ToLowerInvariant()
      $isPage = (-not $l.Src) -and ($ext -match $PageExt)
      $isImg  = $ext -match $ImageExt
      if (-not ($isPage -or ($isImg -and $ImagesOn))) { continue }
      $k = $l.Path.ToLowerInvariant()
      if ($isPage -and $pages.Contains($k)) { continue }
      if ($isImg -and $assets.Contains($k)) { continue }
      if (-not $exists.ContainsKey($k)) { $exists[$k] = [IO.File]::Exists($l.Path) }
      if (-not $exists[$k]) {
        $problems[$k + '|' + $pg.Path] = [pscustomobject]@{ Target = $l.Path; From = $pg.Path; Note = '' }
        continue
      }
      if ($isPage) {
        if ($SubOnly -and -not $k.StartsWith($startDir.ToLowerInvariant())) { $beyond[$k] = $l.Path }
        elseif ($pg.Level -lt $Depth) {
          $nx = [pscustomobject]@{ Path = $l.Path; Level = $pg.Level + 1; Title = ''; Parent = $pg.Path }
          $pages[$k] = $nx; $queue.Enqueue($nx)
        } else { $beyond[$k] = $l.Path }
      } else {
        $assets[$k] = $l.Path
      }
    }
  }
  foreach ($k in @($beyond.Keys)) { if ($pages.Contains($k)) { $beyond.Remove($k) } }
  Write-Log "  Found $($pages.Count) pages and $($assets.Count) pictures ($reread page(s) read again because they are new or changed)."
  # ---- links to a place in a page (#name) that isn't in that page
  $badPlaces = Find-BadPlaces $fragsOf $anchorsOf $pages
  if ($badPlaces.Count) { try { Add-PlaceContext $badPlaces $anchorsOf } catch { } }
  if ($badPlaces.Count) { Write-Log ("  Links to a place that isn't in the page: {0} (see the report)" -f $badPlaces.Count) 'DarkOrange' }
  # ---- Bible references to a verse that doesn't exist (e.g. a slip like "Eph 7:2")
  $badVerses = @()
  if (-not $PartOn) {
    try { $badVerses = @(Find-BadVerses $vrefsOf $anchorsOf $pages) } catch { Write-Log ("  Couldn't check the Bible references: " + $_.Exception.Message) 'DarkOrange' }
    if ($badVerses.Count) { Write-Log ("  Bible references to a verse that isn't there: {0} (see the report)" -f $badVerses.Count) 'DarkOrange' }
  }

  # ---- Watchtower / Awake! references -> wol.jw.org (your own Web links come first and win)
  $manualTexts = @{}; foreach ($l in @($script:Data.webLinks)) { $manualTexts[([string]$l.text -replace '\s+', ' ').Trim()] = 1 }
  $autoLinks = New-Object System.Collections.ArrayList; $autoMissing = New-Object System.Collections.ArrayList
  $script:Wol = $null
  if ($script:Data.autoRefs -and $refsFound.Count) {
    Load-WolCache
    $i = 0
    foreach ($x in @($refsFound.Keys)) {
      $i++
      if ($manualTexts.ContainsKey($x)) { continue }
      if ($i % 10 -eq 0) { Set-Progress "Looking up jw.org references: $i of $($refsFound.Count)" 40 }
      $u = Resolve-WolRef $x
      if ($u) { [void]$autoLinks.Add([ordered]@{ text = $x; url = $u }) } else { [void]$autoMissing.Add([pscustomobject]@{ Text = $x; Page = $refsFound[$x] }) }
    }
    Save-WolCache
    Write-Log ("  jw.org references: {0} linked, {1} not found{2}." -f $autoLinks.Count, $autoMissing.Count, $(if ($script:WolOffline) { ' (no internet - the rest will be looked up next time)' } elseif ($script:WolFetches) { " ($($script:WolFetches) page(s) read from wol.jw.org)" } else { '' })) $(if ($autoMissing.Count) { 'DarkOrange' } else { 'Black' })
  }

  # ---- has anything changed since the last build? (every file's date and size, plus the book's options)
  $sigLines = New-Object 'System.Collections.Generic.List[string]'
  foreach ($p in @($assets.Values)) { $k = $p.ToLowerInvariant(); if (-not $stamp.ContainsKey($k)) { $stamp[$k] = Get-Stamp $p } }
  foreach ($k in ($stamp.Keys | Sort-Object)) { if ($pages.Contains($k) -or $assets.Contains($k)) { $sigLines.Add("$k|$($stamp[$k])") } }
  $sigLines.Add([string]$book.extraStarts)
  $sigLines.Add(($book | Select-Object depth, subDirOnly, images, shrink, maxImage, jpegQuality, picPct, toJpeg, font, fontSize, lineHeight, theme, width, name, phoneCopy, phonePct | ConvertTo-Json -Compress))
  $sigLines.Add((@($script:Data.webLinks) | ConvertTo-Json -Compress))
  $sigLines.Add((@($autoLinks | ForEach-Object { $_.text + '=' + $_.url }) -join '|'))
  $weeks = @()
  if ($script:Data.meetings) {
    Set-Progress 'Checking this week''s meeting on wol.jw.org' 40
    if (-not $script:Wol) { Load-WolCache }
    $weeks = @(Get-MeetingWeeks); Save-WolCache
    $cur = @($weeks | Where-Object { $_.from -le (Get-Date).ToString('yyyy-MM-dd') } | Select-Object -Last 1)
    if ($cur.Count) { Write-Log ("  This week's Bible reading: " + $cur[0].reading + " (" + $weeks.Count + " weeks known)") } elseif ($script:WolOffline) { Write-Log '  This week''s meeting: no internet - it will be checked next time.' 'DarkOrange' }
  }
  $sigLines.Add((@($weeks | ForEach-Object { "$($_.y)/$($_.w)=$($_.reading)" }) -join '|'))
  $signature = Get-Hash ($sigLines -join "`n")
  # which pages are new or changed since the last build (and the list of files to watch)
  $stateFile = Join-Path $StateDir ((Get-Hash $OutFile.ToLowerInvariant()) + '.txt')
  $prevState = Read-State $stateFile
  $firstBuild = $prevState.Count -eq 0
  $changed = @(foreach ($pg in $pages.Values) { $k = $pg.Path.ToLowerInvariant(); if (-not $prevState.ContainsKey($pg.Path) -or $prevState[$pg.Path] -ne $stamp[$k]) { [pscustomobject]@{ Path = $pg.Path; Title = $(if ($pg.Title) { $pg.Title } else { [IO.Path]::GetFileNameWithoutExtension($pg.Path) }); New = -not $prevState.ContainsKey($pg.Path) } } })
  $saveState = {
    if (-not (Test-Path -LiteralPath $StateDir)) { [void](New-Item -ItemType Directory -Path $StateDir) }
    $lines = New-Object 'System.Collections.Generic.List[string]'
    foreach ($pg in $pages.Values) { $k = $pg.Path.ToLowerInvariant(); if ($stamp[$k]) { $lines.Add($pg.Path + '|' + $stamp[$k]) } }
    foreach ($p in $assets.Values) { $k = $p.ToLowerInvariant(); if ($stamp[$k]) { $lines.Add($p + '|' + $stamp[$k]) } }
    [IO.File]::WriteAllLines($stateFile, $lines)
  }
  $reportPath = Join-Path $outDir ([IO.Path]::GetFileNameWithoutExtension($fileName) + ' - build report.html')
  try {
    if (-not (Test-Path -LiteralPath $StateDir)) { [void](New-Item -ItemType Directory -Path $StateDir) }
    $wl = New-Object 'System.Collections.Generic.List[string]'
    foreach ($e in $websFound.GetEnumerator()) { $wl.Add($e.Key + "`t" + $e.Value) }
    foreach ($l in @($script:Data.webLinks)) { if ($l.url) { $wl.Add([string]$l.url + "`t(Web links tab: " + [string]$l.text + ')') } }
    [IO.File]::WriteAllLines(($stateFile -replace '\.txt$', ' web.txt'), $wl, [Text.Encoding]::UTF8)
  } catch { }
  if (-not $PartOn -and $book.lastSignature -and $book.lastSignature -eq $signature -and (Test-Path -LiteralPath $OutFile) -and (-not $PhoneOn -or (Test-Path -LiteralPath $PhoneFile))) {
    Write-Log '  Nothing has changed since the last build, so the book file was left as it is.' 'DarkGreen'
    try { Save-LinkTree $book $reportPath $pages $linksOf $exists } catch { }
    try { [void](Save-FixList $book $reportPath $badPlaces $badVerses) } catch { }
    & $saveState
    Copy-BookToFolders $book $OutFile
    if ($PhoneOn) { Copy-BookToFolders $book $PhoneFile }
    Update-ReaderFolder
    Publish-Latest $book $OutFile
    $size = (Get-Item -LiteralPath $OutFile).Length / 1MB
    $rp = if (Test-Path -LiteralPath $reportPath) { $reportPath } else { [string]$book.lastReport }
    return [pscustomobject]@{ OutFile = $OutFile; Report = $rp; Pages = $pages.Count; Pictures = $assets.Count; SizeMB = $size; Problems = $problems.Count; Beyond = $beyond.Count; Unchanged = $true; Signature = $signature; State = $stateFile; Changed = 0; SizeLine = '' }
  }

  # ---- names inside the book
  $allPaths = @(@($pages.Values | ForEach-Object { $_.Path }) + @($assets.Values))
  $rootParts = $null
  foreach ($p in $allPaths) {
    $parts = @((Split-Path -Parent $p).Split('\'))
    if ($null -eq $rootParts) { $rootParts = $parts; continue }
    $i = 0
    while ($i -lt $rootParts.Count -and $i -lt $parts.Count -and $rootParts[$i] -ieq $parts[$i]) { $i++ }
    if ($i -eq 0) { $rootParts = @() } else { $rootParts = @($rootParts[0..($i - 1)]) }
  }
  $root = if ($rootParts.Count) { ($rootParts -join '\') + '\' } else { '' }
  $entry = @{}
  foreach ($p in $allPaths) {
    $rel = if ($root) { $p.Substring($root.Length) } else { $p -replace ':', '' }
    $entry[$p.ToLowerInvariant()] = ($rel.TrimStart('\') -replace '\\', '/')
  }

  # ---- write the book (to a temporary name first, so a syncing program never picks up a half-made file).
  #      Every page and picture is kept ready-made in the entry cache; one whose file, links and options
  #      haven't changed is copied straight in, so only new or changed files take any work.
  if (-not (Test-Path -LiteralPath $EntryDir)) { [void](New-Item -ItemType Directory -Path $EntryDir) }
  $inPart = $null; $partPages = 0; $partPics = 0
  if ($PartOn) {
    $inPart = Get-PartSet $pages $assets $linksOf $PartDir
    foreach ($k in @($pages.Keys)) { if ($inPart.Contains([string]$k)) { $partPages++ } }
    $partPics = $inPart.Count - $partPages
    if (-not $partPages) { throw "None of this book's pages are in $PartDir" }
    Write-Log "  This part: $partPages page(s) and $partPics picture(s)."
  }
  $tmp = $(if ($PartOn) { $PartFile } else { $OutFile }) + '.building'
  if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
  $ptmp = $PhoneFile + '.building'
  if (Test-Path -LiteralPath $ptmp) { Remove-Item -LiteralPath $ptmp -Force }
  $builtNow = (Get-Date).ToString('yyyy-MM-dd HH:mm')
  $usedKeys = New-Object 'System.Collections.Generic.List[string]'
  $reused = 0; $made = 0
  $sizes = New-Object System.Collections.ArrayList
  $total = [Math]::Max(1, $pages.Count + $assets.Count)
  $zw = New-Object PrZipWriter($tmp)
  $zp = $null; if ($PhoneOn -and -not $PartOn) { $zp = New-Object PrZipWriter($ptmp) }
  # 2.7: the search text of every page goes into the book (search.json), so the reader can search at once
  $sNames = New-Object 'System.Collections.Generic.List[string]'; $sTexts = New-Object 'System.Collections.Generic.List[string]'
  # 2.7: "- update.zip" - only the pages and pictures that changed since the "base" build, for a quick update
  #      in the reader. The base moves on (and the update file starts again) when the changes get large.
  $UpdFile = Join-Path $outDir ($baseName + ' - update.zip')
  $baseFile = $stateFile -replace '\.txt$', ' base.txt'
  $zu = $null; $utmp = $UpdFile + '.building'; $baseBuilt = ''; $baseKeys = @{}
  $curKeys = New-Object 'System.Collections.Generic.List[string]'
  $uNames = New-Object 'System.Collections.Generic.List[string]'; $uTexts = New-Object 'System.Collections.Generic.List[string]'
  $uPics = 0
  if (-not $PartOn) {
    try {
      if (Test-Path -LiteralPath $baseFile) {
        $bl = [IO.File]::ReadAllLines($baseFile)
        if ($bl.Count -and $bl[0].StartsWith('built|')) { $baseBuilt = $bl[0].Substring(6); for ($i = 1; $i -lt $bl.Count; $i++) { $j = $bl[$i].IndexOf("`t"); if ($j -gt 0) { $baseKeys[$bl[$i].Substring(0, $j)] = $bl[$i].Substring($j + 1) } } }
      }
    } catch { $baseBuilt = ''; $baseKeys = @{} }
    if (Test-Path -LiteralPath $utmp) { Remove-Item -LiteralPath $utmp -Force }
    $zu = New-Object PrZipWriter($utmp)
  }
  $ok = $false
  try {
    $n = 0
    foreach ($pg in $pages.Values) {
      $n++
      $pk = $pg.Path.ToLowerInvariant(); $me = $entry[$pk]
      if (-not $linksOf.ContainsKey($pk)) { continue }
      if ($PartOn -and -not $inPart.Contains($pk)) { continue }
      # the key covers the page itself, where it sits in the book, and where each of its links now points
      $sb = New-Object Text.StringBuilder
      foreach ($l in $linksOf[$pk]) { $t = $l.Path.ToLowerInvariant(); [void]$sb.Append($(if ($entry.ContainsKey($t)) { $entry[$t] } else { '-' })).Append('|') }
      $map = $sb.ToString()
      $key = Get-Hash ("P|$pk|$($stamp[$pk])|$ImagesOn|$me|$map")
      $cf = Join-Path $EntryDir ($key + '.prz')
      $e = [PrZip]::Load($cf); $r = $null
      if ($e) { $reused++ }
      else {
        Set-Progress "Packing changed page: $([IO.Path]::GetFileName($pg.Path))" ([int](40 + 60 * $n / $total))
        try { $r = Read-Page $pg.Path; $r | Add-Member -NotePropertyName Path -NotePropertyValue $pg.Path -Force } catch { continue }
        $text = $AttrRx.Replace($r.Text, [Text.RegularExpressions.MatchEvaluator] {
          param($m)
          $t = Resolve-Link $r $pg.Path $m.Groups['v'].Value
          if ($t) {
            $k = $t.Path.ToLowerInvariant()
            if ($entry.ContainsKey($k)) { return $m.Groups['pre'].Value + '"' + (Rel-Url $me $entry[$k]) + $t.Frag.Replace('"', '%22') + '"' }
          }
          return $m.Value
        })
        if (-not $ImagesOn) { $text = [regex]::Replace($text, '(?i)<img\b[^>]*>', '') }
        $ms = New-Object IO.MemoryStream
        if ($r.BomBytes.Length) { $ms.Write($r.BomBytes, 0, $r.BomBytes.Length) }
        $eb = $r.Enc.GetBytes($text); $ms.Write($eb, 0, $eb.Length)
        $e = [PrZip]::Make($ms.ToArray(), $true)
        [PrZip]::Save($cf, $e); $made++
      }
      if ($n % 25 -eq 0) { Set-Progress "Packing pages: $n of $($pages.Count)" ([int](40 + 60 * $n / $total)) }
      $zw.Add($me, $e); $usedKeys.Add($key)
      if ($zp) { $zp.Add($me, $e) }
      # the page's search text, kept beside its ready-made entry so it is only worked out once
      $txt = $null; $tf = Join-Path $EntryDir ($key + '.txt')
      try {
        if (Test-Path -LiteralPath $tf) { $txt = [IO.File]::ReadAllText($tf, [Text.Encoding]::UTF8) }
        else {
          if (-not $r -or $r.Path -ne $pg.Path) { $r = Read-Page $pg.Path; $r | Add-Member -NotePropertyName Path -NotePropertyValue $pg.Path -Force }
          $txt = [PrText]::Of((Fix-Chars $r $r.Text))
          [IO.File]::WriteAllText($tf, $txt, (New-Object Text.UTF8Encoding($false)))
        }
      } catch { $txt = $null }
      $r = $null
      if ($null -ne $txt) { $sNames.Add($me); $sTexts.Add($txt) }
      if ($zu) {
        $curKeys.Add($me + "`t" + $key)
        if (-not $baseKeys.ContainsKey($me) -or $baseKeys[$me] -ne $key) { $zu.Add($me, $e); if ($null -ne $txt) { $uNames.Add($me); $uTexts.Add($txt) } }
      }
      [void]$sizes.Add([pscustomobject]@{ Path = $pg.Path; Kind = 'Pages'; Bytes = $e.Data.Length })
    }
    foreach ($p in $assets.Values) {
      $n++
      $k = $p.ToLowerInvariant()
      if ($PartOn -and -not $inPart.Contains($k)) { continue }
      if ($n % 25 -eq 0) { Set-Progress "Packing pictures: $n of $total files" ([int](40 + 60 * $n / $total)) }
      $pe = $null; $e = $null; $ir = $null
      if ($PhoneOn) {
        $pr = Get-PicEntry $p ([string]$stamp[$k]) $MaxImage $PhoneQ $PhonePicPct $true
        $pe = $pr.Entry; $usedKeys.Add($pr.Key); if ($pr.Made) { $made++ } else { $reused++ }
      }
      if ($PartOn -and $pe) { $e = $pe }      # a part is mostly for phones: it takes the phone-size pictures
      else {
        $ir = Get-PicEntry $p ([string]$stamp[$k]) $MaxImage $Quality $PicPct $ToJpeg
        $e = $ir.Entry; $usedKeys.Add($ir.Key)
        if ($ir.Made) { $made++; Set-Progress "Packing changed picture: $([IO.Path]::GetFileName($p))" ([int](40 + 60 * $n / $total)) } else { $reused++ }
      }
      $zw.Add($entry[$k], $e)
      if ($zp) { $zp.Add($entry[$k], $pe) }
      if ($zu -and $ir) {
        $curKeys.Add($entry[$k] + "`t" + $ir.Key)
        if (-not $baseKeys.ContainsKey($entry[$k]) -or $baseKeys[$entry[$k]] -ne $ir.Key) { $zu.Add($entry[$k], $e); $uPics++ }
      }
      [void]$sizes.Add([pscustomobject]@{ Path = $p; Kind = 'Pictures'; Bytes = $e.Data.Length })
    }
    $manifest = [ordered]@{
      format  = 'pocket-reader-book'
      version = 1
      title   = $title
      start   = $entry[$start.ToLowerInvariant()]
      built   = $builtNow
      depth   = $Depth
      builderVersion = $AppVersion
      weeks   = @($weeks)
      changed = @($(if ($PartOn) { @($pages.Values | ForEach-Object { $_.Path.ToLowerInvariant() } | Where-Object { $inPart.Contains($_) } | ForEach-Object { $entry[$_] }) } elseif ($firstBuild) { @() } else { @($changed | ForEach-Object { $entry[$_.Path.ToLowerInvariant()] } | Where-Object { $_ }) }))
      starts  = @($extraStarts | ForEach-Object { $entry[$_.ToLowerInvariant()] } | Where-Object { $_ })
      webLinks = @(@(@($script:Data.webLinks) | ForEach-Object { [ordered]@{ text = $_.text; url = $_.url } }) + @($autoLinks))
      display = [ordered]@{ font = [string]$book.font; size = [int]$book.fontSize; lineHeight = [string]$book.lineHeight; theme = [string]$book.theme; width = [string]$book.width }
      pages   = @($pages.Values | ForEach-Object { [ordered]@{ path = $entry[$_.Path.ToLowerInvariant()]; title = $_.Title } })
    }
    if ($PartOn) {
      $manifest['patchOf'] = $baseInfo.Built
      $rel = $entry[@($pages.Keys | Where-Object { $inPart.Contains([string]$_) })[0]]
      $manifest['part'] = $(if ($rel -and $rel.Contains('/')) { $rel.Substring(0, $rel.LastIndexOf('/')) } else { [IO.Path]::GetFileName($PartDir.TrimEnd('\')) })
    }
    $sj = [PrZip]::Make([PrText]::Json($sNames, $sTexts), $true)
    $zw.Add('search.json', $sj)
    if ($zp) { $zp.Add('search.json', $sj) }
    $mj = [PrZip]::Make([Text.Encoding]::UTF8.GetBytes(($manifest | ConvertTo-Json -Depth 5)), $true)
    $zw.Add('book.json', $mj)
    $zw.Finish()
    if ($zp) { $zp.Add('book.json', $mj); $zp.Finish() }
    if ($zu) {
      # start a new base when there isn't one yet, or the changes have grown past a fifth of the book
      $script:UpdReset = (-not $baseBuilt) -or ($uNames.Count -gt [Math]::Max(300, [int]($pages.Count / 5)))
      if ($script:UpdReset) {
        $zu.Dispose(); Remove-Item -LiteralPath $utmp -Force -ErrorAction SilentlyContinue
        $zu = New-Object PrZipWriter($utmp); $baseBuilt = $builtNow; $uNames.Clear(); $uTexts.Clear(); $uPics = 0
      }
      $um = [ordered]@{}; foreach ($kv in $manifest.GetEnumerator()) { $um[$kv.Key] = $kv.Value }
      $um['patchOf'] = $baseBuilt; $um['part'] = 'update'; $um['changed'] = @($uNames)
      $zu.Add('search.json', [PrZip]::Make([PrText]::Json($uNames, $uTexts), $true))
      $zu.Add('book.json', [PrZip]::Make([Text.Encoding]::UTF8.GetBytes(($um | ConvertTo-Json -Depth 5)), $true))
      $zu.Finish()
    }
    $ok = $true
  } finally {
    $zw.Dispose()
    if ($zp) { $zp.Dispose() }
    if ($zu) { $zu.Dispose() }
    if (-not $ok) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue; Remove-Item -LiteralPath $ptmp -Force -ErrorAction SilentlyContinue; Remove-Item -LiteralPath $utmp -Force -ErrorAction SilentlyContinue }
  }
  if ($PartOn) {
    Move-Item -LiteralPath $tmp -Destination $PartFile -Force
    Copy-BookToFolders $book $PartFile
    $psz = (Get-Item -LiteralPath $PartFile).Length
    Write-Log ("  Part file: {0} ({1}) - add it in the reader on top of the book built {2}." -f $PartFile, (Format-Size $psz), $baseInfo.Built) 'DarkGreen'
    return [pscustomobject]@{ OutFile = $PartFile; Report = [string]$book.lastReport; Pages = $partPages; Pictures = $partPics; SizeMB = $psz / 1MB; Problems = 0; Beyond = 0; Unchanged = $false; Signature = [string]$book.lastSignature; State = [string]$book.lastState; Changed = $partPages; SizeLine = ''; Part = $true }
  }
  Write-Log ("  Reused {0} unchanged file(s); prepared {1} new or changed file(s)." -f $reused, $made) 'DarkGreen'
  # remember which ready-made files this book uses, and clear out ones no book uses any more
  try {
    [IO.File]::WriteAllLines((Join-Path $EntryDir ((Get-Hash $title.ToLowerInvariant()) + '.keys')), $usedKeys)
    $keep = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($kf in [IO.Directory]::GetFiles($EntryDir, '*.keys')) { foreach ($line in [IO.File]::ReadAllLines($kf)) { [void]$keep.Add($line) } }
    foreach ($f in @([IO.Directory]::GetFiles($EntryDir, '*.prz')) + @([IO.Directory]::GetFiles($EntryDir, '*.txt'))) { if (-not $keep.Contains([IO.Path]::GetFileNameWithoutExtension($f))) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
  } catch { }
  if ($script:Data.keepPrevious -and (Test-Path -LiteralPath $OutFile)) {
    try {
      if (-not (Test-Path -LiteralPath $PrevDir)) { [void](New-Item -ItemType Directory -Path $PrevDir) }
      Move-Item -LiteralPath $OutFile -Destination (Get-PrevFile $OutFile) -Force
    } catch { Write-Log ("  Couldn't keep the previous book file: " + $_.Exception.Message) 'DarkOrange' }
  }
  Move-Item -LiteralPath $tmp -Destination $OutFile -Force
  # 2.7.2: the new book is in place now - finish the last steps (update file, copies) even if Stop is clicked
  $script:StopBuild = $false; try { $btnStop.Enabled = $false } catch { }
  if ($zp) {
    Move-Item -LiteralPath $ptmp -Destination $PhoneFile -Force
    Write-Log ("  Phone-size copy: {0} ({1})" -f $PhoneFile, (Format-Size (Get-Item -LiteralPath $PhoneFile).Length)) 'DarkGreen'
  }
  & $saveState
  if ($zu) {
    try {
      Move-Item -LiteralPath $utmp -Destination $UpdFile -Force
      if ($script:UpdReset) {
        $bw = New-Object 'System.Collections.Generic.List[string]'; $bw.Add('built|' + $baseBuilt); $bw.AddRange($curKeys)
        [IO.File]::WriteAllLines($baseFile, $bw, (New-Object Text.UTF8Encoding($false)))
        Write-Log ("  Update file started afresh: {0} - on each device add the whole book once more; after that Update can use the update file." -f (Split-Path -Leaf $UpdFile)) 'DarkGreen'
      } else {
        Write-Log ("  Update file: {0} ({1}) - {2} page(s) and {3} picture(s) changed since the book built {4}." -f $UpdFile, (Format-Size (Get-Item -LiteralPath $UpdFile).Length), $uNames.Count, $uPics, $baseBuilt) 'DarkGreen'
      }
    } catch { Write-Log ("  Couldn't make the update file: " + $_.Exception.Message) 'DarkOrange' }
  }
  Copy-BookToFolders $book $OutFile
  if ($zp) { Copy-BookToFolders $book $PhoneFile }
  if ($zu -and (Test-Path -LiteralPath $UpdFile)) { Copy-BookToFolders $book $UpdFile }
  Remove-PartFiles $book $PartFile
  Update-ReaderFolder
  Publish-Latest $book $OutFile

  # ---- report
  $size = (Get-Item -LiteralPath $OutFile).Length / 1MB
  $picBytes = ($sizes | Where-Object { $_.Kind -eq 'Pictures' } | Measure-Object Bytes -Sum).Sum; if (-not $picBytes) { $picBytes = 0 }
  $allBytes = [Math]::Max(1, ($sizes | Measure-Object Bytes -Sum).Sum)
  $big = @($sizes | Sort-Object Bytes -Descending | Select-Object -First 1)
  $sizeLine = ("pictures {0} ({1}%), pages {2}" -f (Format-Size $picBytes), [Math]::Round(100 * $picBytes / $allBytes), (Format-Size ($allBytes - $picBytes))) + $(if ($big.Count) { "; biggest file " + [IO.Path]::GetFileName($big[0].Path) + " (" + (Format-Size $big[0].Bytes) + ")" } else { '' })
  Write-Log "  Size: $sizeLine"
  Write-Log $(if ($firstBuild) { '  First recorded build - every page is new.' } else { "  $($changed.Count) page(s) new or changed since the last build." })
  try {
    Write-HtmlReport ([pscustomobject]@{ ReportPath = $reportPath; Title = $title; Built = (Get-Date -Format 'yyyy-MM-dd HH:mm'); Start = $start; Depth = $Depth; SubOnly = $SubOnly
      Pages = $pages.Count; Pictures = $assets.Count; Bytes = (Get-Item -LiteralPath $OutFile).Length; Problems = @($problems.Values); Beyond = @($beyond.Values)
      BadPlaces = @($badPlaces); BadVerses = @($badVerses); AutoLinks = @($autoLinks); AutoMissing = @($autoMissing); AutoOn = [bool]$script:Data.autoRefs; Orphans = @(Find-Orphans $pages $beyond)
      Changed = @($changed); FirstBuild = $firstBuild; Sizes = @($sizes); PicBytes = $picBytes; Shrink = [bool]$MaxImage; PageList = @($pages.Values) })
  } catch { Write-Log ("  Couldn't write the report: " + $_.Exception.Message) 'DarkOrange' }
  try { Save-LinkTree $book $reportPath $pages $linksOf $exists } catch { Write-Log ("  Couldn't save the link tree: " + $_.Exception.Message) 'DarkOrange' }
  try { [void](Save-FixList $book $reportPath $badPlaces $badVerses) } catch { Write-Log ("  Couldn't save the list of links to fix: " + $_.Exception.Message) 'DarkOrange' }

  [pscustomobject]@{ OutFile = $OutFile; Report = $reportPath; Pages = $pages.Count; Pictures = $assets.Count; SizeMB = $size; Problems = $problems.Count; Beyond = $beyond.Count; Unchanged = $false; Signature = $signature; State = $stateFile; Changed = $(if ($firstBuild) { $pages.Count } else { $changed.Count }); SizeLine = $sizeLine }
}

# =====================================================================================
#  Nightly automatic build (no window): "Pocket Bible Reader Builder.ps1" -BuildAll
# =====================================================================================
$TaskName = 'Pocket Bible Reader Builder - nightly build'
$script:AutoLog = Join-Path $AppDir 'automatic builds.log'
# One automatic build of a book (nightly or when its files change); returns a line for the notification.
function Invoke-AutoBuild($b, [string]$how) {
  try {
    $res = Invoke-BookBuild $b
    $b.lastSignature = $res.Signature; $b.lastFile = $res.OutFile; $b.lastReport = $res.Report; $b.lastState = $res.State
    $b.lastBuilt = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    $b.lastResult = $(if ($res.Unchanged) { "No changes ($how)" } else { ("{0} pages, {1} pictures, {2:N1} MB ({3})" -f $res.Pages, $res.Pictures, $res.SizeMB, $how) })
    if ($res.Unchanged) { return $null }
    return ("{0} built - {1} page(s) changed" -f $b.name, $res.Changed) + $(if ($res.Problems) { ", $($res.Problems) missing link(s)" } else { '' })
  } catch {
    Write-Log ("  Failed: " + $_.Exception.Message)
    $b.lastBuilt = (Get-Date).ToString('yyyy-MM-dd HH:mm'); $b.lastResult = "Automatic build failed: " + $_.Exception.Message
    return "$($b.name) - the build failed: $($_.Exception.Message)"
  }
}
if ($BuildAll -or $Watch) {
  $script:Headless = $true
  if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }
  function Write-Log([string]$text, [string]$color = '') { Add-Content -LiteralPath $script:AutoLog -Value ("{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm'), $text) }
  function Set-Progress([string]$text, [int]$pct) { }
}
if ($BuildAll) {
  Load-List
  $lock = Enter-BuildLock 1800000
  Write-Log "---- Automatic build started (builder $AppVersion)"
  $notes = New-Object System.Collections.Generic.List[string]
  try { foreach ($b in $script:Data.books) { $line = Invoke-AutoBuild $b 'automatic'; if ($line) { $notes.Add($line) } } }
  finally { Exit-BuildLock $lock }
  Save-List
  Write-Log '---- Automatic build finished'
  if ($script:Data.notify -and $notes.Count) { Show-Notice 'Pocket Bible Reader Builder' ($notes -join "`n") }
  exit 0
}
# Watching (started at log-on from the Startup folder, no window): a book is rebuilt a few minutes after its
# Word files or pictures change - once they have been left alone for that long, so it doesn't build mid-edit.
if ($Watch) {
  $one = New-Object Threading.Mutex($false, 'Local\PocketBibleReaderBuilder-Watch')
  $mine = $false
  try { $mine = $one.WaitOne(0) } catch { $mine = $true }
  if (-not $mine) { exit 0 }
  Write-Log "---- Watching for changes (builder $AppVersion)"
  while ($true) {
    Start-Sleep -Seconds 60
    Load-List
    if (-not $script:Data.watch) { Write-Log '---- Stopped watching (switched off)'; break }
    $delay = [Math]::Max(1, [int]$script:Data.watchDelay)
    foreach ($b in @($script:Data.books)) {
      if (-not $b.lastState -or -not (Test-Path -LiteralPath $b.lastState)) { continue }
      $st = Read-State $b.lastState
      $changedNow = $false; $latest = [DateTime]::MinValue
      foreach ($path in $st.Keys) {
        $fi = New-Object IO.FileInfo($path)
        $now = if ($fi.Exists) { '{0}|{1}' -f $fi.LastWriteTimeUtc.Ticks, $fi.Length } else { '' }
        if ($now -ne $st[$path]) { $changedNow = $true; if ($fi.Exists -and $fi.LastWriteTimeUtc -gt $latest) { $latest = $fi.LastWriteTimeUtc } }
      }
      if (-not $changedNow -or ([DateTime]::UtcNow - $latest).TotalMinutes -lt $delay) { continue }
      $lock = Enter-BuildLock 0
      if (-not $lock) { continue }
      try {
        Write-Log "---- Files changed: rebuilding '$($b.name)'"
        $line = Invoke-AutoBuild $b 'after changes'
        Save-List
        if ($script:Data.notify -and $line) { Show-Notice 'Pocket Bible Reader Builder' $line }
      } finally { Exit-BuildLock $lock }
    }
  }
  exit 0
}

# =====================================================================================
#  The window
# =====================================================================================
Load-List

$UiFont = New-Object Drawing.Font('Segoe UI', 10)
$form = New-Object Windows.Forms.Form
$form.Text = "Pocket Bible Reader Builder $AppVersion"
$icoFile = Join-Path $PSScriptRoot 'Pocket Bible Reader Builder.ico'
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
function New-Combo([string[]]$items) {
  $c = New-Object Windows.Forms.ComboBox
  $c.DropDownStyle = 'DropDownList'
  [void]$c.Items.AddRange($items)
  $c
}
function New-Num([int]$min, [int]$max, [int]$step = 1) {
  $n = New-Object Windows.Forms.NumericUpDown
  $n.Minimum = $min; $n.Maximum = $max; $n.Increment = $step; $n.Width = 90
  $n
}
function New-Check([string]$text) { $c = New-Object Windows.Forms.CheckBox; $c.Text = $text; $c.AutoSize = $true; $c }
function New-Text { $t = New-Object Windows.Forms.TextBox; $t.MinimumSize = New-Object Drawing.Size(300, 0); $t }

# ---------------- left: the book list
$split = New-Object Windows.Forms.SplitContainer
$split.Dock = 'Fill'; $split.FixedPanel = 'Panel1'

$lblBooks = New-Object Windows.Forms.Label
$lblBooks.Text = 'Books'; $lblBooks.Dock = 'Top'; $lblBooks.Height = 28
$lblBooks.Font = New-Object Drawing.Font('Segoe UI Semibold', 11)
$lblBooks.Padding = New-Object Windows.Forms.Padding(4, 4, 0, 0)
$lst = New-Object Windows.Forms.ListBox
$lst.Dock = 'Fill'; $lst.IntegralHeight = $false
$leftBtns = New-Object Windows.Forms.FlowLayoutPanel
$leftBtns.Dock = 'Bottom'; $leftBtns.AutoSize = $true; $leftBtns.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$btnNew  = New-Button 'New'
$btnCopy = New-Button 'Copy'
$btnDel  = New-Button 'Remove'
$btnIxl  = New-Button 'Import iSiloX list...'
$leftBtns.Controls.AddRange(@($btnNew, $btnCopy, $btnDel, $btnIxl))
$split.Panel1.Padding = New-Object Windows.Forms.Padding(8)
$split.Panel1.Controls.Add($lst); $split.Panel1.Controls.Add($leftBtns); $split.Panel1.Controls.Add($lblBooks)

# ---------------- right: options in tabs
$tabs = New-Object Windows.Forms.TabControl
$tabs.Dock = 'Fill'; $tabs.Padding = New-Object Drawing.Point(14, 6)
function New-Tab([string]$name) { $p = New-Object Windows.Forms.TabPage; $p.Text = $name; $p.UseVisualStyleBackColor = $true; $g = New-Grid; $p.Controls.Add($g); [void]$tabs.TabPages.Add($p); $g }

$gSrc = New-Tab 'Source'
$txtName  = New-Text
$txtStart = New-Text
$btnStart = New-Button 'Browse...'
Add-Row $gSrc 'Book title' $txtName $null
Add-Note $gSrc 'The name shown in Pocket Bible Reader''s library. Rebuilding a book with the same title updates it on your devices and keeps your reading place.' | Out-Null
Add-Row $gSrc 'Start page' $txtStart $btnStart
Add-Note $gSrc 'The page the book opens at (your Contents page). Every page and picture it links to is gathered from wherever it is on your disk.' | Out-Null
$txtExtra = New-Text; $txtExtra.Multiline = $true; $txtExtra.ScrollBars = 'Vertical'; $txtExtra.WordWrap = $false; $txtExtra.AcceptsReturn = $true; $txtExtra.Height = 70
$btnExtra = New-Button 'Add page...'
Add-Row $gSrc 'Other start pages' $txtExtra $btnExtra
Add-Note $gSrc 'Optional, one per line: more pages to gather into this book with everything they link to (e.g. a second Contents page). They are listed at the top of Contents in the reader.' | Out-Null

$gLinks = New-Tab 'Links'
$numDepth = New-Num 1 20
$chkSub   = New-Check 'Only follow links into the start page''s folder and the folders inside it'
Add-Row $gLinks 'Link depth' $numDepth $null
Add-Note $gLinks '1 = only the start page.  2 = the start page and the pages it links to.  3 = those pages'' links too, and so on. (iSiloX calls this "Maximum depth".)' | Out-Null
Add-Row $gLinks '' $chkSub $null
Add-Note $gLinks 'Leave this unticked if your links go up and across into other folders, as your Contents page does. Links to websites are never followed; they open in the browser when tapped.' | Out-Null

$gPics = New-Tab 'Pictures'
$chkImages = New-Check 'Include pictures'
$chkShrink = New-Check 'Shrink large pictures (makes the book much smaller)'
$numMax    = New-Num 100 4000 50
$numQ      = New-Num 30 100 5
Add-Row $gPics '' $chkImages $null
Add-Row $gPics '' $chkShrink $null
Add-Row $gPics 'Largest size (pixels)' $numMax $null
Add-Note $gPics 'Pictures wider or taller than this are scaled down to fit. 655 matches your iSiloX setting; 1200 looks sharper on tablets but makes a bigger file.' | Out-Null
$numPct = New-Num 10 100 5
Add-Row $gPics 'Picture size (%)' $numPct $null
Add-Note $gPics '100 = as above. Lower makes every picture smaller still (e.g. 75 = three-quarters the width and height, about half the file size). Works with or without "Shrink large pictures".' | Out-Null
$chkJpeg = New-Check 'Save photos and screenshots as JPEG (much smaller; pictures with see-through parts, and simple diagrams, stay as they are)'
Add-Row $gPics '' $chkJpeg $null
Add-Row $gPics 'Photo quality (%)' $numQ $null
Add-Note $gPics 'Used when a picture is saved as JPEG. 85 is a good balance; 75 is smaller and still looks fine on a phone.' | Out-Null
Add-Heading $gPics 'Phone-size copy'
$chkPhone = New-Check 'Also make a smaller copy of the book for phones'
$numPhone = New-Num 10 100 5
Add-Row $gPics '' $chkPhone $null
Add-Row $gPics 'Pictures in the copy (%)' $numPhone $null
Add-Note $gPics 'Saved next to the book as "<file name> - phone.zip" (and copied to the same folders). Its pictures are this much of the size above, saved as JPEG at up to 75% quality; the pages are the same. 50 makes pictures half the width and height - about a quarter of the size. Add the phone copy on the iPhone instead of the full book: it has the same title, so it updates the same book, bookmarks and highlights.' | Out-Null

$gRead = New-Tab 'Reading'
$cboFont  = New-Combo $FontNames
$numSize  = New-Num 12 36
$cboLh    = New-Combo $LhNames
$cboTheme = New-Combo $ThemeNames
$cboWidth = New-Combo $WidthNames
Add-Row $gRead 'Font' $cboFont $null
Add-Row $gRead 'Text size' $numSize $null
Add-Row $gRead 'Line spacing' $cboLh $null
Add-Row $gRead 'Colours' $cboTheme $null
Add-Row $gRead 'Page width' $cboWidth $null
Add-Note $gRead 'These are how the book first looks on every device. You can still change them while reading, and each device remembers your changes.' | Out-Null

# ---- Web links (for all books): references in your notes that should open a web page
$tabWeb = New-Object Windows.Forms.TabPage; $tabWeb.Text = 'Web links'; $tabWeb.UseVisualStyleBackColor = $true
$tabWeb.Padding = New-Object Windows.Forms.Padding(12)
$webNote = New-Object Windows.Forms.Label
$webNote.Dock = 'Top'; $webNote.Height = 64; $webNote.ForeColor = [Drawing.Color]::DimGray
$webNote.Text = 'For all books. Type a reference exactly as it is written in your notes (e.g. rr 37-38 ' + [char]0x00B6 + '18-19) and paste its web address. Everywhere it appears and is not already linked to one of your documents, Pocket Bible Reader makes it a link. Rebuild the book to include changes.'
$gridWeb = New-Object Windows.Forms.DataGridView
$gridWeb.Dock = 'Fill'; $gridWeb.AllowUserToAddRows = $true; $gridWeb.AllowUserToDeleteRows = $true
$gridWeb.AutoSizeColumnsMode = 'Fill'; $gridWeb.RowHeadersWidth = 28; $gridWeb.BackgroundColor = [Drawing.Color]::White
[void]$gridWeb.Columns.Add('text', 'Reference as written in your notes')
[void]$gridWeb.Columns.Add('url', 'Web address (https://...)')
$gridWeb.Columns[0].FillWeight = 35; $gridWeb.Columns[1].FillWeight = 65
$chkAuto = New-Object Windows.Forms.CheckBox; $chkAuto.Dock = 'Top'; $chkAuto.Height = 30
$chkAuto.Text = 'Also link Watchtower and Awake! references (like w18.05 19 ' + [char]0x00B6 + '8-9 or w94 8/1 13) to the article on wol.jw.org automatically'
$chkAuto.Checked = [bool]$script:Data.autoRefs
$chkAuto.Add_CheckedChanged({ $script:Data.autoRefs = $chkAuto.Checked; Save-List })
$chkMeet = New-Object Windows.Forms.CheckBox; $chkMeet.Dock = 'Top'; $chkMeet.Height = 30
$chkMeet.Text = 'Include each week''s Bible reading from wol.jw.org, so "This week" in the reader opens those chapters in your notes'
$chkMeet.Checked = [bool]$script:Data.meetings
$chkMeet.Add_CheckedChanged({ $script:Data.meetings = $chkMeet.Checked; Save-List })
$btnCheck = New-Object Windows.Forms.Button; $btnCheck.Dock = 'Top'; $btnCheck.Height = 34; $btnCheck.Text = 'Check that the web links in this book still open...'
$btnCheck.Add_Click({ $b = Current; if (-not $b) { return } ; if ($script:busy) { return }
  $script:busy = $true; $script:StopBuild = $false; $btnStop.Enabled = $true
  try { Invoke-LinkCheck $b } catch { Write-Log ("Link check stopped" + $(if ($_.Exception.Message -eq 'PRSTOP') { '.' } else { ': ' + $_.Exception.Message })) 'DarkOrange' } finally { $script:busy = $false; $script:StopBuild = $false; $btnStop.Enabled = $false; $status.Text = '' } })
$tabWeb.Controls.Add($gridWeb); $tabWeb.Controls.Add($btnCheck); $tabWeb.Controls.Add($chkMeet); $tabWeb.Controls.Add($chkAuto); $tabWeb.Controls.Add($webNote)
[void]$tabs.TabPages.Add($tabWeb)
$script:loadingWeb = $false
function Show-WebLinks {
  $script:loadingWeb = $true
  $gridWeb.Rows.Clear()
  foreach ($l in @($script:Data.webLinks)) { [void]$gridWeb.Rows.Add($l.text, $l.url) }
  $script:loadingWeb = $false
}
function Store-WebLinks {
  if ($script:loadingWeb) { return }
  $list = @()
  foreach ($r in $gridWeb.Rows) {
    if ($r.IsNewRow) { continue }
    $t = [string]$r.Cells[0].Value; $u = [string]$r.Cells[1].Value
    if ($t.Trim() -and $u.Trim()) { $list += [pscustomobject]@{ text = $t.Trim(); url = $u.Trim() } }
  }
  $script:Data.webLinks = $list
  Save-List
}
$gridWeb.Add_CellEndEdit({ Store-WebLinks })
$gridWeb.Add_UserDeletedRow({ Store-WebLinks })
$gridWeb.Add_CellValidating({
  param($sender, $e)
  if ($e.ColumnIndex -eq 1 -and [string]$e.FormattedValue -and -not ([string]$e.FormattedValue -match '^\s*https?://')) {
    [void][Windows.Forms.MessageBox]::Show($form, 'Web addresses start with https://', 'Web links'); $e.Cancel = $true
  }
})

$gSave = New-Tab 'Save'
$txtFolder = New-Text
$btnFolder = New-Button 'Browse...'
$txtFile   = New-Text
$txtCopy   = New-Text; $txtCopy.Multiline = $true; $txtCopy.ScrollBars = 'Vertical'; $txtCopy.WordWrap = $false; $txtCopy.AcceptsReturn = $true; $txtCopy.Height = 78
$btnCopyAdd = New-Button 'Add folder...'
$lblLast   = New-Object Windows.Forms.Label; $lblLast.AutoSize = $true; $lblLast.MaximumSize = New-Object Drawing.Size(560, 0)
$chkOpen   = New-Check 'Open the folder when a build finishes'
$txtDefFolder = New-Text
$btnDefFolder = New-Button 'Browse...'
$btnMakeDef   = New-Button 'Use this book''s options as the defaults for new books'
Add-Row $gSave 'Save in folder' $txtFolder $btnFolder
Add-Row $gSave 'File name' $txtFile $null
Add-Note $gSave 'Leave the file name empty to use the book title.' | Out-Null
Add-Row $gSave 'Also copy to' $txtCopy $btnCopyAdd
Add-Note $gSave 'One folder per line - for example your Google Drive folder (G:\My Drive\...) or a folder on the NAS. After each build the book is copied there too (only when it has changed). A folder that can''t be reached is skipped with a warning.' | Out-Null
Add-Row $gSave 'Last build' $lblLast $null
$btnRestore = New-Button 'Restore the previous book file...'
Add-Row $gSave '' $btnRestore $null
Add-Heading $gSave 'For all books'
Add-Row $gSave '' $chkOpen $null
$chkOpenReader = New-Check 'Open Pocket Bible Reader when a build finishes (so you can tap Update straight away)'
Add-Row $gSave '' $chkOpenReader $null
$chkKeepPrev = New-Check 'Keep the previous book file when a book is rebuilt, so a bad build can be undone'
Add-Row $gSave '' $chkKeepPrev $null
Add-Row $gSave 'Default folder' $txtDefFolder $btnDefFolder
Add-Note $gSave 'New books are saved here unless you choose another folder for them.' | Out-Null
Add-Row $gSave '' $btnMakeDef $null
Add-Heading $gSave 'Automatic builds'
$chkNightly = New-Check 'Rebuild all books automatically every night at'
$timeNightly = New-Object Windows.Forms.DateTimePicker
$timeNightly.Format = 'Custom'; $timeNightly.CustomFormat = 'HH:mm'; $timeNightly.ShowUpDown = $true; $timeNightly.Width = 90
$timeNightly.Value = [DateTime]::Today.AddHours(2)
$btnNightly = New-Button 'Apply'
$flowN = New-Object Windows.Forms.FlowLayoutPanel; $flowN.AutoSize = $true; $flowN.WrapContents = $false
$flowN.Controls.AddRange(@($chkNightly, $timeNightly, $btnNightly))
Add-Row $gSave '' $flowN $null
$lblNightly = Add-Note $gSave 'Books whose Word files haven''t changed are skipped, so this is quick. The computer needs to be on (it catches up when you next log on if it was off). A log is kept in "automatic builds.log" in the builder''s settings folder.'
$chkWatch = New-Check 'Rebuild a book when its Word files change, once they have been left alone for'
$numDelay = New-Num 1 60; $numDelay.Width = 55
$lblMin = New-Object Windows.Forms.Label; $lblMin.Text = 'minutes'; $lblMin.AutoSize = $true; $lblMin.Padding = New-Object Windows.Forms.Padding(0, 6, 6, 0)
$btnWatch = New-Button 'Apply'
$flowW = New-Object Windows.Forms.FlowLayoutPanel; $flowW.AutoSize = $true; $flowW.WrapContents = $false
$flowW.Controls.AddRange(@($chkWatch, $numDelay, $lblMin, $btnWatch))
Add-Row $gSave '' $flowW $null
Add-Note $gSave 'Works in the background from when you log on, even with this window closed. Only books built at least once are watched; the copies on Google Drive and the NAS are updated too.' | Out-Null
$chkNotify = New-Check 'Show a Windows notification when an automatic build finishes'
Add-Row $gSave '' $chkNotify $null
$btnExport = New-Button 'Export settings...'
$btnImport = New-Button 'Import settings...'
$flowX = New-Object Windows.Forms.FlowLayoutPanel; $flowX.AutoSize = $true; $flowX.WrapContents = $false
$flowX.Controls.AddRange(@($btnExport, $btnImport))
Add-Row $gSave 'Settings file' $flowX $null
Add-Note $gSave 'Saves all your books, folders, Web links and options to one file - to keep as a backup or to move to another PC. (The GitHub token is not included: enter it again on the new PC.)' | Out-Null
Add-Heading $gSave 'Tell your devices about new builds'
$txtToken = New-Text; $txtToken.UseSystemPasswordChar = $true
$btnToken = New-Button 'Save and test'
Add-Row $gSave 'GitHub token' $txtToken $btnToken
$lblToken = Add-Note $gSave 'With a token here, each build puts a small note (book title, when it was made, and the Google Drive folder) on your Pocket Bible Reader website, and the library on your phone and tablet shows "A newer book is ready" under Add a ZIP. See Help for how to make the token.'
Add-Heading $gSave 'Reader app on your NAS'
$txtReader = New-Text
$btnReader = New-Button 'Browse...'
$btnReaderNow = New-Button 'Put the reader app and book list there now'
Add-Row $gSave 'Reader app folder' $txtReader $btnReader
Add-Row $gSave '' $btnReaderNow $null
Add-Note $gSave 'Choose the NAS folder your books are copied to (one of the "Also copy to" folders). After each build the builder keeps Pocket Bible Reader and a list of the books in it there. Serve that folder with Tailscale and open its https address on your phone and tablet: the reader shows the books, with one-tap updates (see Help).' | Out-Null


# ---- About and Help (always available, even with no book selected)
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
function Get-FolderSize([string]$dir) {
  if (-not (Test-Path -LiteralPath $dir)) { return 0 }
  try { ([IO.Directory]::GetFiles($dir) | ForEach-Object { (New-Object IO.FileInfo($_)).Length } | Measure-Object -Sum).Sum } catch { 0 }
}

$about = New-InfoTab 'About'
$aboutBtns = New-Object Windows.Forms.FlowLayoutPanel
$aboutBtns.Dock = 'Bottom'; $aboutBtns.AutoSize = $true; $aboutBtns.Padding = New-Object Windows.Forms.Padding(0, 6, 0, 0)
$btnAbFolder = New-Button 'Open settings folder'
$btnAbLog    = New-Button 'Open automatic-build log'
$btnAbClear  = New-Button 'Clear saved build files'
$btnAbSite   = New-Button 'Open the Pocket Bible Reader website'
$aboutBtns.Controls.AddRange(@($btnAbFolder, $btnAbLog, $btnAbClear, $btnAbSite))
$about.Page.Controls.Add($aboutBtns)

function Show-About {
  $box = $about.Box; $box.Clear()
  Add-Text $box "Pocket Bible Reader Builder $AppVersion" 'title'
  Add-Text $box "Released $AppDate. Makes book files for Pocket Bible Reader from your Word web pages, like iSiloX." 'dim'
  Add-Text $box ''
  Add-Text $box 'This computer' 'head'
  Add-Text $box ("Program:            " + $PSCommandPath) 'mono'
  Add-Text $box ("Settings folder:    " + $AppDir) 'mono'
  Add-Text $box ("Book list:          " + $ListFile) 'mono'
  Add-Text $box ("Windows PowerShell: " + $PSVersionTable.PSVersion.ToString() + "   Windows: " + [Environment]::OSVersion.Version.ToString()) 'mono'
  $es = Get-FolderSize $EntryDir; $ls = Get-FolderSize $LinkDir
  Add-Text $box ("Saved build files:  {0:N0} MB ready-made pages and pictures, {1:N1} MB remembered links" -f ($es / 1MB), ($ls / 1MB)) 'mono'
  $t = $null; try { $t = Get-ScheduledTask -TaskName $TaskName -ErrorAction Stop } catch { }
  $nightly = if ($t) { try { 'on, every night at ' + ([DateTime]$t.Triggers[0].StartBoundary).ToString('HH:mm') } catch { 'on' } } else { 'off' }
  Add-Text $box ("Nightly build:      " + $nightly) 'mono'
  Add-Text $box ("Watching changes:   " + $(if ($script:Data.watch) { "on, $($script:Data.watchDelay) minute(s) after files stop changing" + $(if (Test-Path -LiteralPath $WatchLink) { '' } else { ' (not set to start at log-on - click Apply on the Save tab)' }) } else { 'off' })) 'mono'
  Add-Text $box ("Notifications:      " + $(if ($script:Data.notify) { 'on' } else { 'off' }) + "     Keep previous book: " + $(if ($script:Data.keepPrevious) { 'yes' } else { 'no' })) 'mono'
  Add-Text $box ("Reader app folder:  " + $(if ($script:Data.readerFolder) { $script:Data.readerFolder } else { '(none)' })) 'mono'
  Add-Text $box ("Reader website:     " + $SiteUrl) 'mono'
  Add-Text $box ''
  Add-Text $box 'Your books' 'head'
  if (-not $script:Data.books.Count) { Add-Text $box 'No books yet.' 'dim' }
  foreach ($b in $script:Data.books) {
    Add-Text $box $b.name 'body'
    Add-Text $box ("   Start page: " + $b.start) 'dim'
    Add-Text $box ("   Book file:  " + $(if ($b.lastFile) { $b.lastFile } else { '(not built yet)' })) 'dim'
    foreach ($c in @(([string]$b.copyTo -split "`r?`n") | Where-Object { $_.Trim() })) { Add-Text $box ("   Copied to:  " + $c.Trim()) 'dim' }
    Add-Text $box ("   Last build: " + $(if ($b.lastBuilt) { "$($b.lastBuilt) - $($b.lastResult)" } else { 'never' })) 'dim'
    Add-Text $box ("   Options:    link depth {0}, pictures {1}, {2} words in Web links" -f $b.depth, $(if (-not $b.images) { 'left out' } elseif ($b.shrink) { "shrunk to $($b.maxImage) px" } else { 'full size' }), @($script:Data.webLinks).Count) 'dim'
  }
  Add-Text $box ''
  Add-Text $box 'Version history' 'head'
  foreach ($v in @(
    '2.7.2  A Stop button stops a build (or link check) that is running; the book from the last finished build stays as it was.',
    '2.7.1  Fix links: Word is given time when it is busy instead of failing, its messages no longer block opening the next document, the last document opened is closed again if you did not change it, and links are found much faster in big documents.',
    '2.7  The book carries the text of every page (search.json), so the reader (3.5+) can search the moment the book is added. Each build also makes "- update.zip" with only the pages and pictures changed since the base build - choose it once in the reader and Update adds just those. The base starts again when the changes grow past a fifth of the book.',
    '2.6.2  Fix links: the number of broken links to fix is shown at the top (links to a missing place, Bible references to a missing verse, and how many you''ve fixed).',
    '2.6.1  Fix links: documents Word opens in Protected View now open for editing; the list of places shows their names.',
    '2.6  Link tree: how the pages link together from the start page down, with pages left out and missing files; find a page, see what links to it, open it in Word.',
    '2.5  Fix links: a window listing the links to a missing place and the Bible references to a verse that isn''t there; click one and Word opens at it, pick the right bookmark and the link is changed.',
    '2.4  Phone-size copy of the book; Bible references to a verse that isn''t there are listed in the report; Build one part (a small part file the reader adds to the book it has).',
    '2.3  Missing-place links in the report show the link''s words, the text around it, the bookmark before it and similar names.',
    '2.2  Report lists links to a place (#name) that isn''t in the page; option to open the reader when a build finishes; export / import settings.',
    '2.1  "Open Pocket Bible Reader" button: the reader opens and says the new book is ready in the save folder on this PC (and in Google Drive on your phone and tablet).',
    '2.0  Pictures: size in %, photos saved as JPEG; other start pages; pages changed listed in the book (for the reader''s "What''s new"); Word pages nothing links to (report); check web links (Web links tab).',
    '1.11 Tells your devices about new builds (a note on your website), so the library shows "A newer book is ready".',
    '1.10 Each week''s Bible reading is put in the book, for the reader''s "This week" button.',
    '1.9  Watchtower and Awake! references (w18.05 19, w94 8/1 13, g 1/12 5 ...) are linked to the article on wol.jw.org automatically.',
    '1.8  Rebuild when Word files change; notifications; web-page report (missing links by page, with "edit in Word"; what makes the book big; pages changed); keep and restore the previous book; reader app and book list for the NAS.',
    '1.7  "Also copy to": the finished book is copied to extra folders (Google Drive, NAS ...).',
    '1.6  About and Help tabs.',
    '1.5  Links that Word saved doubly encoded (%2520) are found.',
    '1.4  Only new or changed files are processed; a much faster book writer.',
    '1.3  Full-width pages and White colours are the defaults; the reader is renamed Pocket Bible Reader.',
    '1.2  Its own icon (a book with a gear).',
    '1.1  Web links tab: references that open jw.org.',
    '1.0  Version numbers; nightly automatic build; skipping unchanged books; picture cache.'
  )) { Add-Text $box $v 'body' }
  $box.SelectionStart = 0; $box.ScrollToCaret()
}
$btnAbFolder.Add_Click({ if (-not (Test-Path -LiteralPath $AppDir)) { [void](New-Item -ItemType Directory -Path $AppDir) }; Start-Process explorer.exe "`"$AppDir`"" })
$btnAbLog.Add_Click({ if (Test-Path -LiteralPath $script:AutoLog) { Start-Process notepad.exe "`"$($script:AutoLog)`"" } else { [void][Windows.Forms.MessageBox]::Show($form, 'There is no automatic-build log yet. It appears after the first nightly build.', 'About') } })
$btnAbSite.Add_Click({ Start-Process $SiteUrl })
$btnAbClear.Add_Click({
  $ans = [Windows.Forms.MessageBox]::Show($form, "Clear the saved build files?`n`nYour Word files, books and settings are not touched. The next build of each book takes the full time again while it re-makes them.", 'Clear saved build files', 'YesNo', 'Question')
  if ($ans -ne 'Yes') { return }
  foreach ($d in @($EntryDir, $LinkDir)) { if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue } }
  foreach ($b in $script:Data.books) { $b.lastSignature = '' }
  Save-List; Write-Log 'Saved build files cleared; the next build re-makes everything.' 'DarkGreen'; Show-About
})

$help = New-InfoTab 'Help'
function Show-Help {
  $h = $help.Box; $h.Clear()
  Add-Text $h 'Help' 'title'
  Add-Text $h 'Pocket Bible Reader Builder turns the Word web pages (.htm) you link together into one book file (.zip) for Pocket Bible Reader on your iPhone, iPad, Android tablet and PC.' 'body'
  Add-Text $h ''
  Add-Text $h 'Getting started' 'head'
  Add-Text $h '1. Click "Import iSiloX list..." and choose your .ixl file - your books arrive with their iSiloX settings. Or click "New" and choose a Contents page on the Source tab.' 'body'
  Add-Text $h '2. Check the options on the tabs (see below), then click "Build this book".' 'body'
  Add-Text $h '3. The book file is saved to the folder on the Save tab, and copied to any "Also copy to" folders (such as Google Drive or the NAS). On each device, open Pocket Bible Reader and tap "Add a ZIP" to add or update it - your reading place, bookmarks and highlights are kept.' 'body'
  Add-Text $h ''
  Add-Text $h 'The tabs' 'head'
  Add-Text $h 'Source - the book title and the start page (your Contents page). Every page and picture it links to is gathered from wherever it is on your disk.' 'body'
  Add-Text $h 'Links - how many levels of links to follow (1 = the start page only), and whether to stay inside the start page''s folder.' 'body'
  Add-Text $h 'Pictures - include pictures, and shrink large ones. Shrinking (655 matches iSiloX; about 1000 is sharper on a tablet) makes the book far smaller and quicker to add on a phone.' 'body'
  Add-Text $h 'Reading - how the book first looks on every device (font, size, spacing, colours, page width). Each device can still change these in the reader''s Aa menu.' 'body'
  Add-Text $h ('Web links - references in your notes (e.g. rr 37-38 ' + [char]0x00B6 + '18-19) and the web address each should open. Used for all books.') 'body'
  Add-Text $h 'This week: each build also notes the weekly Bible reading for the weeks around today (from the Meetings page on wol.jw.org), so the reader''s "This week" button can open those chapters in your notes. Turn it off on the Web links tab.' 'body'
  Add-Text $h ('Watchtower and Awake! references (w18.05 19 ' + [char]0x00B6 + '8-9, w94 8/1 13 ' + [char]0x00B6 + '14-15, ws, wp, g94 8/8 5, g 1/12 5) are linked to the article on wol.jw.org automatically, opening at the paragraph where one is given. Each is looked up once (the PC needs internet the first time) and remembered. Turn this off on the Web links tab. Any that can''t be matched are listed in the report; a reference you add on the Web links tab always wins.') 'body'
  Add-Text $h 'Save - where the book file goes, extra folders to copy it to ("Also copy to", one per line), the default folder for new books, and the nightly automatic build.' 'body'
  Add-Text $h 'About - versions, where things are kept, your books'' last builds, and the version history.' 'body'
  Add-Text $h ''
  Add-Text $h 'Building' 'head'
  Add-Text $h '"Build this book" builds the selected book; "Build all" builds every book. The bar shows % done, the time taken and the time left.' 'body'
  Add-Text $h 'Only new or changed Word files are processed - everything else is reused from the saved build files - so after the first build, rebuilding is quick. If nothing changed, the book file is left as it is.' 'body'
  Add-Text $h 'Each build writes a report next to the book file ("Open report" - it opens in your web browser): the pages changed since the last build; links to files that don''t exist, grouped by the Word page they are in, with "edit in Word" to open that page; what makes the book big (pictures and pages, and the 30 biggest files); and pages left out because they are deeper than the link depth.' 'body'
  Add-Text $h 'The previous book file is kept (in the builder''s settings folder). If a build comes out wrong, Save tab > "Restore the previous book file..." puts it back everywhere.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.6' 'head'
  Add-Text $h 'Link tree... (next to Fix links): your book as a tree, from the start page down - Contents > Genesis, Exodus... > the pages each links to. Each page sits under the page the build first reached it from; tick "Show every link" to see all of a page''s links (blue = also linked from elsewhere). Grey pages are linked but left out (beyond the link depth); red ones are missing files. Click a page to see how it is reached and every page that links to it; find a page by name; open it in Word, in the browser or in its folder.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.5' 'head'
  Add-Text $h 'Fix links... (next to Open report): lists every link to a place that isn''t in its page, and every Bible reference to a verse that isn''t there, from the last build. Click one and its Word document opens with that link selected. On the right are the places (bookmarks) the page it points to really has - similar names first; pick one and click "Change the link to this place". Then "Save it and its web page" saves the .docx and the .htm (Web Page, Filtered), and the next build picks it up. Word must be installed.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.4' 'head'
  Add-Text $h 'Phone-size copy (Pictures tab): each build can also save "<file name> - phone.zip", with smaller pictures, for the iPhone. It has the same title, so adding it updates the same book, bookmarks and highlights.' 'body'
  Add-Text $h 'Bible references: the report lists references written in your notes (like "Eph 7:2") that point to a chapter or verse that isn''t in your Bible page for that book, so a typing slip is easy to find with Ctrl+F in Word. The first build after updating reads every page once more to find them.' 'body'
  Add-Text $h 'Build one part...: choose a folder (e.g. this month''s meeting pages) and only its pages and their pictures are built, in seconds, into "<file name> - part.zip". In Pocket Bible Reader 3.0 or later, "Add a ZIP" with the part file adds those pages to the book you already have - much quicker to download on a phone than the whole book. The part fits the whole book built last; the next whole-book build includes those pages and removes the part file.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.3' 'head'
  Add-Text $h 'For each link to a missing place, the report now shows the words of the link (to search for with Ctrl+F in Word), the words around it, the bookmark just before it (with "view it there"), and names in the target page that look like what was meant.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.2' 'head'
  Add-Text $h 'The report has a section "Links to a place that isn''t in the page": links that open the right page but not at the right verse or note, because the name after # isn''t there. Fix them with "edit in Word".' 'body'
  Add-Text $h 'Save tab: "Open Pocket Bible Reader when a build finishes", and "Export settings..." / "Import settings..." to back up your setup or move it to another PC.' 'body'
  Add-Text $h ''
  Add-Text $h 'New in 2.0' 'head'
  Add-Text $h 'Pictures tab: "Picture size (%)" makes every picture smaller still (75 = three-quarters the size), and "Save photos and screenshots as JPEG" stores pictures without see-through parts as JPEG when that is much smaller. Your Word files are not changed.' 'body'
  Add-Text $h 'Source tab: "Other start pages" gathers more pages (and all they link to) into the same book; the reader lists them at the top of Contents.' 'body'
  Add-Text $h 'Web links tab: "Check that the web links in this book still open" tests every web address in your pages (and on the Web links tab) and opens a list of any that no longer work, with "edit in Word" for the page.' 'body'
  Add-Text $h 'The report also lists Word pages in your notes folders that no page in the book links to. The pages changed in each build are put in the book, so the reader can show them under Contents.' 'body'
  Add-Text $h 'The first build with 2.0 reads every page again once (to note its web links), so it takes longer than usual.' 'body'
  Add-Text $h ''
  Add-Text $h 'Automatic builds' 'head'
  Add-Text $h 'Nightly: on the Save tab, tick "Rebuild all books automatically every night at", choose a time and click Apply. The PC needs to be on (it catches up at your next log-on).' 'body'
  Add-Text $h 'When files change: tick "Rebuild a book when its Word files change", choose the minutes and click Apply. A book is rebuilt once its files have been left alone that long (so not while you are still editing), and copied to your other folders. It runs in the background from log-on, even with this window closed. A book must have been built once before it is watched.' 'body'
  Add-Text $h 'With "Show a Windows notification" ticked, you are told when an automatic build finishes (e.g. "NWT-2026-Notes built - 12 page(s) changed, 2 missing links"). Results are also in the automatic-build log (About tab).' 'body'
  Add-Text $h ''
  Add-Text $h 'Telling your devices about new builds' 'head'
  Add-Text $h ('1. Sign in at github.com, open Settings > Developer settings > Personal access tokens > Fine-grained tokens, and click "Generate new token".') 'body'
  Add-Text $h ('2. Name it "Pocket Bible Reader Builder", choose an expiry (e.g. 1 year), under Repository access choose "Only select repositories" > ' + $GitHubRepo + ', and under Permissions > Repository permissions set Contents to "Read and write". Click Generate token and copy it.') 'body'
  Add-Text $h '3. Paste it into GitHub token on the Save tab and click "Save and test". From then on every build (including nightly and automatic ones) updates the note, and Pocket Bible Reader shows "A newer book is ready" until you add it. The token is stored encrypted, for your Windows account only.' 'body'
  Add-Text $h ''
  Add-Text $h 'Reader app on your NAS' 'head'
  Add-Text $h '1. Add your NAS folder to "Also copy to" (on the Save tab), and choose the same folder as the "Reader app folder". Click "Put the reader app and book list there now".' 'body'
  Add-Text $h '2. On the NAS, give Tailscale access to that shared folder (Control Panel > Shared Folder > Edit > Permissions), turn on HTTPS certificates in the Tailscale admin console (DNS page), and serve the folder: sudo tailscale serve --bg <path of the folder>. Tailscale shows the https address.' 'body'
  Add-Text $h '3. On each device (with Tailscale on), open that https address and install it as an app. The library shows "Books on this server", each with "Add" or "Get the new version".' 'body'
  Add-Text $h ''
  Add-Text $h 'Troubleshooting' 'head'
  Add-Text $h 'A link is listed as missing - check the file exists at that path. Links that Word saved oddly (with %2520) are handled automatically.' 'body'
  Add-Text $h 'A linked page isn''t in the book - it is deeper than the link depth; raise it on the Links tab (the report lists these pages).' 'body'
  Add-Text $h 'A copy was skipped - the "Also copy to" folder couldn''t be reached (a NAS or USB drive not connected, or Google Drive not running). The next build copies it again.' 'body'
  Add-Text $h 'The book is very large - turn on "Shrink large pictures" on the Pictures tab.' 'body'
  Add-Text $h 'Something looks wrong after an update - About tab > "Clear saved build files", then build again.' 'body'
  Add-Text $h 'The reader on a device shows an old version - close it fully and open it again while online. The version is shown on its library screen and in its Aa menu.' 'body'
  Add-Text $h ''
  Add-Text $h 'In Pocket Bible Reader' 'head'
  Add-Text $h 'Home, Back and Forward are in the top and bottom bars (Backspace and Alt+Left/Right on a keyboard; swipe on a phone). Search: magnifier or Ctrl+F, then F3 / Shift+F3 for next/previous. Hover over (or tap) a verse, footnote or note link to see it in a box. Bookmarks, highlights and pinned pages are under the ribbon button.' 'body'
  $h.SelectionStart = 0; $h.ScrollToCaret()
}
$tabs.Add_SelectedIndexChanged({ if ($tabs.SelectedTab -eq $about.Page) { Show-About } elseif ($tabs.SelectedTab -eq $help.Page) { Show-Help } })

$split.Panel2.Padding = New-Object Windows.Forms.Padding(0, 8, 8, 0)
$split.Panel2.Controls.Add($tabs)

# ---------------- bottom: build buttons and log
$bottom = New-Object Windows.Forms.Panel
$bottom.Dock = 'Fill'
$bottom.Padding = New-Object Windows.Forms.Padding(8)
$bar = New-Object Windows.Forms.FlowLayoutPanel
$bar.Dock = 'Top'; $bar.AutoSize = $true; $bar.WrapContents = $false
$btnBuild    = New-Button 'Build this book'
$btnBuildAll = New-Button 'Build all'
$btnOpenDir  = New-Button 'Show book file'
$btnReport   = New-Button 'Open report'
$btnReader   = New-Button 'Open Pocket Bible Reader'
$btnPart     = New-Button 'Build one part...'
$btnFixL     = New-Button 'Fix links...'
$btnTree     = New-Button 'Link tree...'
# 2.7.2: stop a build that is running
$btnStop     = New-Button 'Stop'
$btnStop.Enabled = $false; $btnStop.ForeColor = [Drawing.Color]::Firebrick
$btnBuild.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
$bar.Controls.AddRange(@($btnBuild, $btnStop, $btnPart, $btnBuildAll, $btnOpenDir, $btnReport, $btnFixL, $btnTree, $btnReader))
$script:StopBuild = $false
$btnStop.Add_Click({ if ($script:busy) { $script:StopBuild = $true; $btnStop.Enabled = $false; $status.Text = 'Stopping...' } })
$btnTree.Add_Click({ $b = Current; if ($b) { try { Show-LinkTree $b } catch { $form.Cursor = 'Default'; Write-Log ("Link tree: " + $_.Exception.Message) 'Firebrick' } } })
$btnFixL.Add_Click({ $b = Current; if ($b) { try { Show-FixLinks $b } catch { Write-Log ("Fix links: " + $_.Exception.Message) 'Firebrick' } } })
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

# The book options (top) and the build log (bottom) share the window; drag the bar between them to resize.
$vsplit = New-Object Windows.Forms.SplitContainer
$vsplit.Dock = 'Fill'; $vsplit.Orientation = 'Horizontal'; $vsplit.FixedPanel = 'Panel2'
$vsplit.SplitterWidth = 8; $vsplit.BackColor = [Drawing.Color]::Gainsboro
$vsplit.Panel1.BackColor = [Drawing.SystemColors]::Control; $vsplit.Panel2.BackColor = [Drawing.SystemColors]::Control
$vsplit.Panel1.Controls.Add($split)
$vsplit.Panel2.Controls.Add($bottom)
$form.Controls.Add($vsplit)
$script:sizing = $true
$form.Add_Shown({
  $split.SplitterDistance = 270
  try {
    $vsplit.Panel1MinSize = 220; $vsplit.Panel2MinSize = 150
    $h = [Math]::Min([Math]::Max(150, [int]$script:Data.bottomHeight), $vsplit.Height - 220 - $vsplit.SplitterWidth)
    $vsplit.SplitterDistance = $vsplit.Height - $vsplit.SplitterWidth - $h
  } catch { }
  $script:sizing = $false
})
$vsplit.Add_SplitterMoved({ if (-not $script:sizing) { $script:Data.bottomHeight = $vsplit.Panel2.Height; Save-List } })

# ---------------- log and progress (used by the build engine)
function Write-Log([string]$text, [string]$color = 'Black') {
  $log.SelectionStart = $log.TextLength; $log.SelectionLength = 0
  $log.SelectionColor = [Drawing.Color]::FromName($color)
  $log.AppendText($text + "`r`n")
  $log.ScrollToCaret()
  [Windows.Forms.Application]::DoEvents()
}
$script:buildTimer = $null; $script:pctMax = 0; $script:bookIndex = 0; $script:bookCount = 0
function Format-Span($ts) {
  if ($ts.TotalHours -ge 1) { '{0}:{1:00}:{2:00}' -f [int][Math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds }
  else { '{0:00}:{1:00}' -f $ts.Minutes, $ts.Seconds }
}
function Update-Clock {
  if (-not $script:buildTimer) { return }
  $el = $script:buildTimer.Elapsed
  $t = "{0}% done" -f $script:pctMax
  if ($script:bookCount -gt 1) { $t = "Book $($script:bookIndex) of $($script:bookCount):  " + $t }
  $t += "      Time: " + (Format-Span $el)
  if ($script:pctMax -ge 5 -and $script:pctMax -lt 100) {
    $left = [TimeSpan]::FromSeconds($el.TotalSeconds * (100 - $script:pctMax) / $script:pctMax)
    $t += "      About " + (Format-Span $left) + " left"
  }
  $lblPct.Text = $t
}
function Set-Progress([string]$text, [int]$pct) {
  $pct = [Math]::Min(100, [Math]::Max(0, $pct))
  if ($pct -gt $script:pctMax) { $script:pctMax = $pct; $prog.Value = $pct }
  if (-not $script:StopBuild) { $status.Text = $text }
  Update-Clock
  [Windows.Forms.Application]::DoEvents()
  # Stop was clicked: end the build here (it tidies up after itself and leaves the last book as it was)
  if ($script:StopBuild) { throw 'PRSTOP' }
}
# keeps the clock ticking even while one big file is being read
$clock = New-Object Windows.Forms.Timer
$clock.Interval = 1000
$clock.Add_Tick({ Update-Clock })

# ---------------- showing and storing a book's options
$script:loading = $false
$script:shown   = -1
$script:busy    = $false
function Current { if ($lst.SelectedIndex -ge 0 -and $lst.SelectedIndex -lt $script:Data.books.Count) { $script:Data.books[$lst.SelectedIndex] } else { $null } }
function Key-Index([string[]]$keys, $value) { $i = [Array]::IndexOf($keys, [string]$value); if ($i -lt 0) { 0 } else { $i } }
function Clamp($n, $v) { [decimal][Math]::Min([double]$n.Maximum, [Math]::Max([double]$n.Minimum, [double]$v)) }

function Refresh-List([int]$select = -1) {
  $script:loading = $true
  $lst.BeginUpdate(); $lst.Items.Clear()
  foreach ($b in $script:Data.books) { [void]$lst.Items.Add($(if ($b.name) { $b.name } else { '(untitled)' })) }
  $lst.EndUpdate()
  $script:loading = $false
  if ($select -ge $lst.Items.Count) { $select = $lst.Items.Count - 1 }
  if ($select -lt 0 -and $lst.Items.Count) { $select = 0 }
  $script:shown = -2
  $lst.SelectedIndex = $select
  if ($select -lt 0) { Show-Book }
}
function Show-Book {
  $b = Current
  $script:loading = $true
  $has = $null -ne $b
  foreach ($c in @($gSrc.Parent, $gLinks.Parent, $gPics.Parent, $gRead.Parent, $gSave.Parent, $btnBuild, $btnCopy, $btnDel, $btnPart)) { $c.Enabled = $has }
  $btnBuildAll.Enabled = $script:Data.books.Count -gt 0
  if ($has) {
    $txtName.Text = $b.name; $txtStart.Text = $b.start; $txtExtra.Text = [string]$b.extraStarts
    $numDepth.Value = Clamp $numDepth $b.depth; $chkSub.Checked = [bool]$b.subDirOnly
    $chkImages.Checked = [bool]$b.images; $chkShrink.Checked = [bool]$b.shrink
    $numMax.Value = Clamp $numMax $b.maxImage; $numQ.Value = Clamp $numQ $b.jpegQuality
    $numPct.Value = Clamp $numPct $(if ($b.picPct) { $b.picPct } else { 100 }); $chkJpeg.Checked = ($null -eq $b.toJpeg -or [bool]$b.toJpeg)
    $chkPhone.Checked = [bool]$b.phoneCopy; $numPhone.Value = Clamp $numPhone $(if ($b.phonePct) { $b.phonePct } else { 50 })
    $cboFont.SelectedIndex = Key-Index $FontKeys $b.font; $numSize.Value = Clamp $numSize $b.fontSize
    $cboLh.SelectedIndex = Key-Index $LhKeys $b.lineHeight; $cboTheme.SelectedIndex = Key-Index $ThemeKeys $b.theme
    $cboWidth.SelectedIndex = Key-Index $WidthKeys $b.width
    $txtFolder.Text = $b.outFolder; $txtFile.Text = $b.outName; $txtCopy.Text = [string]$b.copyTo
    $lblLast.Text = if ($b.lastBuilt) { "$($b.lastBuilt) - $($b.lastResult)" } else { 'Not built yet' }
    $btnOpenDir.Enabled = [bool]($b.lastFile -and (Test-Path -LiteralPath $b.lastFile))
    $btnReport.Enabled  = [bool]($b.lastReport -and (Test-Path -LiteralPath $b.lastReport))
    $btnFixL.Enabled    = $btnReport.Enabled
    $btnTree.Enabled    = $btnReport.Enabled
  } else {
    $btnOpenDir.Enabled = $false; $btnReport.Enabled = $false; $btnFixL.Enabled = $false; $btnTree.Enabled = $false
  }
  $chkOpen.Checked = [bool]$script:Data.openFolder
  $chkOpenReader.Checked = [bool]$script:Data.openReader
  $chkKeepPrev.Checked = [bool]$script:Data.keepPrevious; $chkNotify.Checked = [bool]$script:Data.notify
  $chkWatch.Checked = [bool]$script:Data.watch; $numDelay.Value = Clamp $numDelay $script:Data.watchDelay
  $txtReader.Text = [string]$script:Data.readerFolder
  $txtToken.Text = $(if ($script:Data.githubToken) { '(saved)' } else { '' })
  $btnRestore.Enabled = [bool]($has -and $b.lastFile -and (Test-Path -LiteralPath (Get-PrevFile $b.lastFile)))
  $txtDefFolder.Text = $script:Data.defaults.outFolder
  $numMax.Enabled = $chkImages.Checked -and $chkShrink.Checked; $chkShrink.Enabled = $chkImages.Checked
  $numPct.Enabled = $chkImages.Checked; $chkJpeg.Enabled = $chkImages.Checked; $numQ.Enabled = $chkImages.Checked
  $chkPhone.Enabled = $chkImages.Checked; $numPhone.Enabled = $chkImages.Checked -and $chkPhone.Checked
  $script:loading = $false
}
function Store-Book {
  if ($script:loading) { return }
  $script:Data.openFolder = $chkOpen.Checked
  $script:Data.openReader = $chkOpenReader.Checked
  $script:Data.keepPrevious = $chkKeepPrev.Checked; $script:Data.notify = $chkNotify.Checked
  $script:Data.readerFolder = $txtReader.Text.Trim()
  $script:Data.defaults.outFolder = $txtDefFolder.Text.Trim()
  $b = Current
  if ($b) {
    $b.start = $txtStart.Text.Trim(); $b.depth = [int]$numDepth.Value; $b.subDirOnly = $chkSub.Checked
    $b | Add-Member -NotePropertyName extraStarts -NotePropertyValue $txtExtra.Text.Trim() -Force
    $b.images = $chkImages.Checked; $b.shrink = $chkShrink.Checked; $b.maxImage = [int]$numMax.Value; $b.jpegQuality = [int]$numQ.Value
    $b | Add-Member -NotePropertyName picPct -NotePropertyValue ([int]$numPct.Value) -Force; $b | Add-Member -NotePropertyName toJpeg -NotePropertyValue $chkJpeg.Checked -Force
    $b | Add-Member -NotePropertyName phoneCopy -NotePropertyValue $chkPhone.Checked -Force; $b | Add-Member -NotePropertyName phonePct -NotePropertyValue ([int]$numPhone.Value) -Force
    $numPhone.Enabled = $chkImages.Checked -and $chkPhone.Checked
    $b.font = $FontKeys[[Math]::Max(0, $cboFont.SelectedIndex)]; $b.fontSize = [int]$numSize.Value
    $b.lineHeight = $LhKeys[[Math]::Max(0, $cboLh.SelectedIndex)]; $b.theme = $ThemeKeys[[Math]::Max(0, $cboTheme.SelectedIndex)]
    $b.width = $WidthKeys[[Math]::Max(0, $cboWidth.SelectedIndex)]
    $b.outFolder = $txtFolder.Text.Trim(); $b.outName = $txtFile.Text.Trim(); $b.copyTo = $txtCopy.Text.Trim()
    if ($b.name -ne $txtName.Text) {
      $b.name = $txtName.Text
      $script:loading = $true
      $i = $lst.SelectedIndex
      $lst.Items[$i] = $(if ($b.name) { $b.name } else { '(untitled)' })
      if ($lst.SelectedIndex -ne $i) { $lst.SelectedIndex = $i }
      $script:loading = $false
    }
  }
  $numMax.Enabled = $chkImages.Checked -and $chkShrink.Checked; $chkShrink.Enabled = $chkImages.Checked
  $numPct.Enabled = $chkImages.Checked; $chkJpeg.Enabled = $chkImages.Checked; $numQ.Enabled = $chkImages.Checked
  $chkPhone.Enabled = $chkImages.Checked; $numPhone.Enabled = $chkImages.Checked -and $chkPhone.Checked
  Save-List
}

$lst.Add_SelectedIndexChanged({ if (-not $script:loading -and $lst.SelectedIndex -ne $script:shown) { $script:shown = $lst.SelectedIndex; Show-Book } })
foreach ($c in @($txtName, $txtStart, $txtExtra, $txtFolder, $txtFile, $txtCopy, $txtDefFolder, $txtReader)) { $c.Add_TextChanged({ Store-Book }) }
$btnExtra.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Web pages (*.htm;*.html)|*.htm;*.html'; $d.Multiselect = $true
  if ($txtStart.Text -and (Test-Path -LiteralPath (Split-Path -Parent $txtStart.Text) -ErrorAction SilentlyContinue)) { $d.InitialDirectory = Split-Path -Parent $txtStart.Text }
  if ($d.ShowDialog($form) -eq 'OK') { $t = $txtExtra.Text.TrimEnd(); foreach ($f in $d.FileNames) { $t = $(if ($t) { $t + "`r`n" + $f } else { $f }) }; $txtExtra.Text = $t }
})
foreach ($c in @($numDepth, $numMax, $numQ, $numPct, $numSize, $numPhone)) { $c.Add_ValueChanged({ Store-Book }) }
foreach ($c in @($chkSub, $chkImages, $chkShrink, $chkJpeg, $chkPhone, $chkOpen, $chkOpenReader, $chkKeepPrev, $chkNotify)) { $c.Add_CheckedChanged({ Store-Book }) }
foreach ($c in @($cboFont, $cboLh, $cboTheme, $cboWidth)) { $c.Add_SelectedIndexChanged({ Store-Book }) }

function Pick-Folder([string]$current) {
  $d = New-Object Windows.Forms.FolderBrowserDialog
  $d.Description = 'Choose the folder to save books in'
  if ($current -and (Test-Path -LiteralPath $current)) { $d.SelectedPath = $current }
  if ($d.ShowDialog($form) -eq 'OK') { $d.SelectedPath } else { $null }
}
$btnStart.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog
  $d.Title = 'Choose the start page'; $d.Filter = 'Web pages (*.htm;*.html)|*.htm;*.html|All files|*.*'
  if ($txtStart.Text -and (Test-Path -LiteralPath (Split-Path -Parent $txtStart.Text) -ErrorAction SilentlyContinue)) { $d.InitialDirectory = Split-Path -Parent $txtStart.Text }
  if ($d.ShowDialog($form) -eq 'OK') {
    $txtStart.Text = $d.FileName
    $b = Current
    if ($b -and ($b.name -eq 'New book' -or -not $b.name)) { $txtName.Text = [IO.Path]::GetFileNameWithoutExtension($d.FileName) }
  }
})
$btnFolder.Add_Click({ $f = Pick-Folder $txtFolder.Text; if ($f) { $txtFolder.Text = $f } })
$btnCopyAdd.Add_Click({
  $f = Pick-Folder ''
  if ($f) { $t = $txtCopy.Text.TrimEnd(); $txtCopy.Text = $(if ($t) { $t + "`r`n" + $f } else { $f }) }
})
$btnDefFolder.Add_Click({ $f = Pick-Folder $txtDefFolder.Text; if ($f) { $txtDefFolder.Text = $f } })
function Show-Nightly {
  $t = $null; try { $t = Get-ScheduledTask -TaskName $TaskName -ErrorAction Stop } catch { }
  $chkNightly.Checked = [bool]$t
  if ($t -and $t.Triggers -and $t.Triggers[0].StartBoundary) { try { $timeNightly.Value = [DateTime]::Today.Add(([DateTime]$t.Triggers[0].StartBoundary).TimeOfDay) } catch { } }
}
$btnNightly.Add_Click({
  try {
    if ($chkNightly.Checked) {
      $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $PSCommandPath + '" -BuildAll'
      $action   = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -Argument $arg
      $trigger  = New-ScheduledTaskTrigger -Daily -At $timeNightly.Value
      $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 3)
      Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Description 'Rebuilds your Pocket Bible Reader books from your Word web pages.' -Force | Out-Null
      Write-Log ("Nightly build switched on for {0} each night." -f $timeNightly.Value.ToString('HH:mm')) 'DarkGreen'
    } else {
      Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
      Write-Log 'Nightly build switched off.' 'DarkGreen'
    }
  } catch {
    Write-Log ("Could not change the nightly build: " + $_.Exception.Message) 'Firebrick'
  }
  Show-Nightly
})
$WatchLink = Join-Path ([Environment]::GetFolderPath('Startup')) 'Pocket Bible Reader Builder - watch for changes.lnk'
$btnWatch.Add_Click({
  $script:Data.watch = $chkWatch.Checked; $script:Data.watchDelay = [int]$numDelay.Value; Save-List
  try {
    if ($chkWatch.Checked) {
      $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
      $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $PSCommandPath + '" -Watch'
      $sh = New-Object -ComObject WScript.Shell
      $lnk = $sh.CreateShortcut($WatchLink); $lnk.TargetPath = $ps; $lnk.Arguments = $arg; $lnk.WindowStyle = 7
      $lnk.Description = 'Rebuilds Pocket Bible Reader books when their Word files change'
      $ico = Join-Path $PSScriptRoot 'Pocket Bible Reader Builder.ico'; if (Test-Path -LiteralPath $ico) { $lnk.IconLocation = $ico }
      $lnk.Save()
      Start-Process -FilePath $ps -ArgumentList $arg -WindowStyle Hidden
      Write-Log ("Watching switched on: a book is rebuilt {0} minute(s) after its files stop changing. It starts by itself when you log on." -f [int]$numDelay.Value) 'DarkGreen'
    } else {
      if (Test-Path -LiteralPath $WatchLink) { Remove-Item -LiteralPath $WatchLink -Force }
      Write-Log 'Watching switched off (the background watcher stops within a minute).' 'DarkGreen'
    }
  } catch { Write-Log ("Could not change watching: " + $_.Exception.Message) 'Firebrick' }
})
$btnExport.Add_Click({
  Store-Book; Save-List
  $d = New-Object Windows.Forms.SaveFileDialog; $d.Filter = 'Builder settings (*.json)|*.json'; $d.FileName = 'Pocket Bible Reader Builder settings ' + (Get-Date -Format 'yyyy-MM-dd') + '.json'
  if ($d.ShowDialog($form) -ne 'OK') { return }
  try {
    $j = Get-Content -LiteralPath $ListFile -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($j.PSObject.Properties['githubToken']) { $j.githubToken = '' }
    foreach ($b in @($j.books)) { foreach ($k in @('lastSignature', 'lastState')) { if ($b.PSObject.Properties[$k]) { $b.$k = '' } } }
    [IO.File]::WriteAllText($d.FileName, ($j | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding($false)))
    Write-Log "Settings exported to $($d.FileName)" 'DarkGreen'
  } catch { Write-Log ("Couldn't export the settings: " + $_.Exception.Message) 'Firebrick' }
})
$btnImport.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'Builder settings (*.json)|*.json'
  if ($d.ShowDialog($form) -ne 'OK') { return }
  try { $j = Get-Content -LiteralPath $d.FileName -Raw -Encoding UTF8 | ConvertFrom-Json } catch { [void][Windows.Forms.MessageBox]::Show($form, "That file couldn't be read as builder settings.", 'Import settings'); return }
  if (-not $j.books) { [void][Windows.Forms.MessageBox]::Show($form, "That file doesn't look like Pocket Bible Reader Builder settings.", 'Import settings'); return }
  $ans = [Windows.Forms.MessageBox]::Show($form, ("Replace your current settings with the " + @($j.books).Count + " book(s) and options in this file?`n`nYour current settings are saved first as a backup in the builder's settings folder."), 'Import settings', 'YesNo', 'Question')
  if ($ans -ne 'Yes') { return }
  try {
    Copy-Item -LiteralPath $ListFile -Destination (Join-Path $AppDir ('books before import ' + (Get-Date -Format 'yyyy-MM-dd HHmm') + '.json')) -Force -ErrorAction SilentlyContinue
    $tok = $script:Data.githubToken
    Copy-Item -LiteralPath $d.FileName -Destination $ListFile -Force
    Load-List
    if ($tok -and -not $script:Data.githubToken) { $script:Data.githubToken = $tok }
    Save-List; Refresh-List 0
    Write-Log ("Settings imported: " + $script:Data.books.Count + " book(s).") 'DarkGreen'
  } catch { Write-Log ("Couldn't import the settings: " + $_.Exception.Message) 'Firebrick' }
})
$btnToken.Add_Click({
  $t = $txtToken.Text.Trim()
  if ($t -and $t -ne '(saved)') { Set-GitHubToken $t }
  elseif (-not $t) { Set-GitHubToken '' }
  Save-List
  if (-not (Get-GitHubToken)) { $txtToken.Text = ''; Write-Log 'GitHub token removed - your devices won''t be told about new builds.' 'DarkGreen'; return }
  $txtToken.Text = '(saved)'
  try { $r = Invoke-GitHub 'GET' '' $null; Write-Log ("GitHub token works for " + $r.full_name + ".") 'DarkGreen'
        $b = Current; if ($b -and $b.lastFile -and (Test-Path -LiteralPath $b.lastFile)) { Publish-Latest $b $b.lastFile -Force } }
  catch { Write-Log ("The GitHub token didn't work: " + $_.Exception.Message + " - check it can write Contents of $GitHubRepo.") 'Firebrick' }
})
$btnReader.Add_Click({ $f = Pick-Folder $txtReader.Text; if ($f) { $txtReader.Text = $f } })
$btnReaderNow.Add_Click({
  if (-not $txtReader.Text.Trim()) { [void][Windows.Forms.MessageBox]::Show($form, 'Choose the reader app folder first.', 'Reader app'); return }
  Store-Book
  Write-Log "Putting the reader app and book list in $($script:Data.readerFolder)..." 'Navy'
  Update-ReaderFolder -Force
  $bj = Join-Path $script:Data.readerFolder.Trim().TrimEnd('\') 'books.json'
  if (Test-Path -LiteralPath $bj) { Write-Log '  Done. The folder now has the reader (index.html ...) and books.json.' 'DarkGreen' }
})
$btnRestore.Add_Click({
  $b = Current; if (-not $b -or -not $b.lastFile) { return }
  $prev = Get-PrevFile $b.lastFile
  if (-not (Test-Path -LiteralPath $prev)) { [void][Windows.Forms.MessageBox]::Show($form, 'There is no previous book file for this book yet.', 'Restore'); return }
  $when = (Get-Item -LiteralPath $prev).LastWriteTime.ToString('ddd d MMM yyyy HH:mm')
  $ans = [Windows.Forms.MessageBox]::Show($form, "Put back the book file made $when?`n`nThe current one is kept in its place, so you can swap back the same way. The restored book is copied to your other folders too.", 'Restore the previous book', 'YesNo', 'Question')
  if ($ans -ne 'Yes') { return }
  $lock = Enter-BuildLock 0
  if (-not $lock) { [void][Windows.Forms.MessageBox]::Show($form, 'A build is running at the moment - try again when it has finished.', 'Restore'); return }
  try {
    $tmp = $b.lastFile + '.restoring'
    Copy-Item -LiteralPath $prev -Destination $tmp -Force
    if (Test-Path -LiteralPath $b.lastFile) { Move-Item -LiteralPath $b.lastFile -Destination $prev -Force }
    Move-Item -LiteralPath $tmp -Destination $b.lastFile -Force
    (Get-Item -LiteralPath $b.lastFile).LastWriteTime = Get-Date
    $b.lastSignature = ''; $b.lastResult = 'Previous book restored'; $b.lastBuilt = (Get-Date).ToString('yyyy-MM-dd HH:mm'); Save-List
    Write-Log "Restored the previous book file for '$($b.name)' (made $when)." 'DarkGreen'
    Copy-BookToFolders $b $b.lastFile
    Update-ReaderFolder
    Publish-Latest $b $b.lastFile -Force
  } catch { Write-Log ("Could not restore: " + $_.Exception.Message) 'Firebrick' }
  finally { Exit-BuildLock $lock; Show-Book }
})
$btnMakeDef.Add_Click({
  $b = Current; if (-not $b) { return }
  foreach ($k in @('copyTo', 'depth', 'subDirOnly', 'images', 'shrink', 'maxImage', 'jpegQuality', 'picPct', 'toJpeg', 'font', 'fontSize', 'lineHeight', 'theme', 'width')) { $script:Data.defaults.$k = $b.$k }
  Save-List
  Write-Log "New books will now start with the options of '$($b.name)'." 'DarkGreen'
})

$btnNew.Add_Click({
  [void]$script:Data.books.Add((New-Book 'New book' ''))
  Save-List; Refresh-List ($script:Data.books.Count - 1)
  $tabs.SelectedIndex = 0; $txtName.Focus(); $txtName.SelectAll()
})
$btnCopy.Add_Click({
  $b = Current; if (-not $b) { return }
  $c = ($b | ConvertTo-Json -Depth 4 | ConvertFrom-Json)
  $c.name = "$($b.name) (copy)"; $c.lastBuilt = ''; $c.lastResult = ''; $c.lastFile = ''; $c.lastReport = ''; $c.lastSignature = ''; $c.lastState = ''
  [void]$script:Data.books.Add($c); Save-List; Refresh-List ($script:Data.books.Count - 1)
})
$btnDel.Add_Click({
  $b = Current; if (-not $b) { return }
  $ans = [Windows.Forms.MessageBox]::Show($form, "Remove '$($b.name)' from this list?`n`nNo files are deleted - only the entry in this list.", 'Remove book', 'YesNo', 'Question')
  if ($ans -ne 'Yes') { return }
  $i = $lst.SelectedIndex
  $script:Data.books.RemoveAt($i); Save-List; Refresh-List $i
})
function Import-Files([string[]]$files) {
  $last = -1
  foreach ($f in $files) {
    if (-not $f -or -not (Test-Path -LiteralPath $f -PathType Leaf)) { continue }
    try {
      if ($f -match '\.ixl$') {
        foreach ($b in (Import-Ixl $f)) { [void]$script:Data.books.Add($b); $last = $script:Data.books.Count - 1; Write-Log "Imported '$($b.name)' from $([IO.Path]::GetFileName($f))." 'DarkGreen' }
      } elseif ($f -match '\.html?$') {
        $b = New-Book ([IO.Path]::GetFileNameWithoutExtension($f)) $f
        [void]$script:Data.books.Add($b); $last = $script:Data.books.Count - 1; Write-Log "Added '$($b.name)'." 'DarkGreen'
      }
    } catch { Write-Log "Could not import $f : $($_.Exception.Message)" 'Firebrick' }
  }
  if ($last -ge 0) { Save-List; Refresh-List $last }
}
$btnIxl.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog
  $d.Title = 'Choose an iSiloX list'; $d.Filter = 'iSiloX lists (*.ixl)|*.ixl|All files|*.*'; $d.Multiselect = $true
  if ($d.ShowDialog($form) -eq 'OK') { Import-Files $d.FileNames }
})
$form.AllowDrop = $true
$form.Add_DragEnter({ if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = 'Copy' } })
$form.Add_DragDrop({ Import-Files ([string[]]$_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) })

function Build-One($b) {
  $lock = Enter-BuildLock 0
  if (-not $lock) { Write-Log "An automatic build is running at the moment - '$($b.name)' wasn't built. Try again in a minute." 'DarkOrange'; return $null }
  try { Build-OneLocked $b } finally { Exit-BuildLock $lock }
}
function Build-OneLocked($b) {
  $script:pctMax = 0; $prog.Value = 0
  $script:buildTimer = [Diagnostics.Stopwatch]::StartNew()
  try {
    $res = Invoke-BookBuild $b
    $script:pctMax = 100; $prog.Value = 100; Update-Clock
    Write-Log ("  Time taken: " + (Format-Span $script:buildTimer.Elapsed)) 'DarkGreen'
    $b.lastBuilt  = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    $b.lastResult = ("{0} pages, {1} pictures, {2:N1} MB" -f $res.Pages, $res.Pictures, $res.SizeMB) + $(if ($res.Problems) { ", $($res.Problems) missing link(s)" } else { '' }) + $(if ($res.Unchanged) { ' (no changes)' } else { '' })
    $b.lastFile = $res.OutFile; $b.lastReport = $res.Report; $b.lastSignature = $res.Signature; $b.lastState = $res.State
    Write-Log ("  Done: " + $b.lastResult) 'DarkGreen'
    Write-Log "  Book file: $($res.OutFile)" 'DarkGreen'
    if ($res.Problems) { Write-Log "  $($res.Problems) link(s) point to files that don't exist - see the report." 'DarkOrange' }
    if ($res.Beyond)   { Write-Log "  $($res.Beyond) linked page(s) were left out (beyond the link depth) - see the report." 'DarkOrange' }
    return $res
  } catch {
    if ($_.Exception.Message -eq 'PRSTOP') {
      Write-Log "  Stopped. The book from the last finished build is still the one you have." 'DarkOrange'
      return $null
    }
    $b.lastBuilt = (Get-Date).ToString('yyyy-MM-dd HH:mm'); $b.lastResult = 'Failed: ' + $_.Exception.Message
    Write-Log ("  Failed: " + $_.Exception.Message) 'Firebrick'
    return $null
  } finally {
    Save-List
  }
}
function Run-Builds($list) {
  $script:busy = $true; $script:StopBuild = $false; $btnStop.Enabled = $true
  foreach ($c in @($split, $btnBuild, $btnBuildAll, $btnOpenDir, $btnReport, $btnPart)) { $c.Enabled = $false }
  $last = $null
  $total = [Diagnostics.Stopwatch]::StartNew()
  $script:bookCount = @($list).Count; $script:bookIndex = 0
  $clock.Start()
  try {
    foreach ($b in $list) { if ($script:StopBuild) { Write-Log 'Stopped - the other books were not built.' 'DarkOrange'; break }; $script:bookIndex++; $r = Build-One $b; if ($r) { $last = $r }; Write-Log '' }
  } finally {
    $btnStop.Enabled = $false
    if ($script:StopBuild) { $last = $null }
    $script:StopBuild = $false
    $clock.Stop()
    if ($script:bookCount -gt 1) { Write-Log ("All books finished in " + (Format-Span $total.Elapsed)) 'Navy' }
    $lblPct.Text = "Finished in " + (Format-Span $total.Elapsed)
    $script:buildTimer = $null
    $script:busy = $false
    $status.Text = ''
    foreach ($c in @($split, $btnBuildAll)) { $c.Enabled = $true }
    Show-Book
  }
  if ($last -and $script:Data.openFolder) { Start-Process explorer.exe "/select,`"$($last.OutFile)`"" }
  if ($last -and $script:Data.openReader) { $btnReader.PerformClick() }
}
$btnBuild.Add_Click({ $b = Current; if ($b) { Run-Builds @($b) } })
# 2.4: Build one part - just the pages in one folder (e.g. this month's meeting pages), as a small "- part.zip"
#      that the reader adds to the book it already has. The whole book is still built as usual (e.g. nightly).
$btnPart.Add_Click({
  $b = Current; if (-not $b -or $script:busy) { return }
  $dlg = New-Object Windows.Forms.FolderBrowserDialog
  $dlg.Description = 'Choose the folder of pages to build (only pages of this book in it, and in its sub-folders, are included)'
  $start = [string]$b.lastPartDir
  if (-not $start -or -not (Test-Path -LiteralPath $start)) { try { $start = Split-Path -Parent ([string]$b.start) } catch { $start = '' } }
  if ($start) { $dlg.SelectedPath = $start }
  if ($dlg.ShowDialog($form) -ne 'OK') { return }
  $dir = $dlg.SelectedPath
  $b | Add-Member -NotePropertyName lastPartDir -NotePropertyValue $dir -Force; Save-List
  $script:busy = $true; $script:StopBuild = $false; $btnStop.Enabled = $true
  foreach ($c in @($split, $btnBuild, $btnBuildAll, $btnPart)) { $c.Enabled = $false }
  $lock = Enter-BuildLock 0
  try {
    if (-not $lock) { Write-Log 'An automatic build is running at the moment - try again in a minute.' 'DarkOrange'; return }
    $script:pctMax = 0; $prog.Value = 0; $script:buildTimer = [Diagnostics.Stopwatch]::StartNew(); $clock.Start()
    $res = Invoke-BookBuild $b $dir
    $script:pctMax = 100; $prog.Value = 100
    Write-Log ("  Done in " + (Format-Span $script:buildTimer.Elapsed) + ". In the reader: Add a ZIP and choose the part file - it is added to the book you already have.") 'DarkGreen'
    if ($script:Data.openFolder) { Start-Process explorer.exe "/select,`"$($res.OutFile)`"" }
  } catch {
    if ($_.Exception.Message -eq 'PRSTOP') { Write-Log "  Stopped - the part file wasn't made." 'DarkOrange' }
    else { Write-Log ("  Failed: " + $_.Exception.Message) 'Firebrick' }
  } finally {
    Exit-BuildLock $lock
    $btnStop.Enabled = $false; $script:StopBuild = $false
    $clock.Stop(); $script:buildTimer = $null; $script:busy = $false; $status.Text = ''
    foreach ($c in @($split, $btnBuildAll)) { $c.Enabled = $true }
    Show-Book
  }
})
$btnBuildAll.Add_Click({ if ($script:Data.books.Count) { Run-Builds @($script:Data.books) } })
$btnOpenDir.Add_Click({ $b = Current; if ($b -and $b.lastFile -and (Test-Path -LiteralPath $b.lastFile)) { Start-Process explorer.exe "/select,`"$($b.lastFile)`"" } })
# The report is a web page: open it in the web browser you use for web links, even if .html files are set to open in an editor.
function Open-InBrowser([string]$path) {
  $url = Get-FileUrl $path
  try {
    $prog = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice' -ErrorAction Stop).ProgId
    $cmd = (Get-ItemProperty -LiteralPath "Registry::HKEY_CLASSES_ROOT\$prog\shell\open\command" -ErrorAction Stop).'(default)'
    $m = [regex]::Match($cmd, '^\s*"([^"]+)"|^\s*(\S+\.exe)')
    $exe = if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value }
    if ($exe -and (Test-Path -LiteralPath $exe)) { Start-Process -FilePath $exe -ArgumentList ('"' + $url + '"'); return }
  } catch { }
  try { Start-Process ('microsoft-edge:' + $url); return } catch { }
  Start-Process -FilePath $path
}
# Opens Pocket Bible Reader, telling it about the book just built and where it was saved on this PC,
# so its library says "a newer book is ready - add it from W:\Skydrive".
$btnReader.Add_Click({
  $url = $SiteUrl
  $b = Current
  if ($b -and $b.lastFile -and (Test-Path -LiteralPath $b.lastFile)) {
    $info = Get-ZipBookInfo $b.lastFile
    if ($info -and $info.Title) { $url += '?nb=' + [Uri]::EscapeDataString($info.Title) + '&nbt=' + [Uri]::EscapeDataString($info.Built) + '&nbf=' + [Uri]::EscapeDataString((Split-Path -Parent $b.lastFile)) + '&nbs=' + (Get-Item -LiteralPath $b.lastFile).Length }
  }
  Open-InBrowser $url
})
# =====================================================================================
#  2.5: Fix links - a window listing every link to a missing place (and every Bible reference to a verse that
#  isn't there) from the last build. Click one and the Word document opens at that link, selected; pick the right
#  bookmark and the link is changed for you. Save the document (and its web page) when you're done.
# =====================================================================================
# 2.7.1: Word refuses requests while it is busy (opening a big document, saving, repaginating) - "Call was rejected
# by callee". This filter makes Windows wait and try again for up to a minute instead of failing straight away.
if (-not ('PrOleFilter' -as [type])) {
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPrOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
    [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
    [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class PrOleFilter : IPrOleMessageFilter {
    [DllImport("Ole32.dll")] static extern int CoRegisterMessageFilter(IPrOleMessageFilter newFilter, out IPrOleMessageFilter oldFilter);
    static bool on;
    public static void Register() { if (on) return; IPrOleMessageFilter old; if (CoRegisterMessageFilter(new PrOleFilter(), out old) == 0) on = true; }
    public static void Revoke() { if (!on) return; IPrOleMessageFilter old; CoRegisterMessageFilter(null, out old); on = false; }
    int IPrOleMessageFilter.HandleInComingCall(int t, IntPtr h, int tick, IntPtr i) { return 0; }
    // busy: try again after 250 ms, for up to 60 seconds
    int IPrOleMessageFilter.RetryRejectedCall(IntPtr h, int tick, int type) { return (type == 2 && tick < 60000) ? 250 : -1; }
    int IPrOleMessageFilter.MessagePending(IntPtr h, int tick, int type) { return 2; }
}
'@
}
function Get-Word {
  try { [PrOleFilter]::Register() } catch { }
  if ($script:word) { try { [void]$script:word.Visible; return $script:word } catch { $script:word = $null } }
  try { $script:word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $script:word = $null }
  if (-not $script:word) { $script:word = New-Object -ComObject Word.Application }
  $script:word.Visible = $true
  $script:word
}
# the Word document a web page was saved from (same name, next to it); the web page itself if there isn't one
function Get-SourceDoc([string]$htm) {
  $base = Join-Path ([IO.Path]::GetDirectoryName($htm)) ([IO.Path]::GetFileNameWithoutExtension($htm))
  foreach ($e in @('.docx', '.docm', '.doc')) { if (Test-Path -LiteralPath ($base + $e)) { return $base + $e } }
  $htm
}
function Find-OpenDoc($w, [string]$path) {
  foreach ($d in $w.Documents) { if ([string]$d.FullName -ieq $path) { return $d } }
  $null
}
function Open-WordDoc([string]$path) {
  $w = Get-Word
  $d = Find-OpenDoc $w $path
  if ($d) { $d.Activate(); return $d }
  # 2.7.1: close the document Fix links opened last time if nothing in it was changed, so Word isn't left
  # holding several very large documents (which is when it started refusing to open more)
  if ($script:FixOpened) {
    try { if ([string]$script:FixOpened.FullName -ine $path -and $script:FixOpened.Saved) { $script:FixOpened.Close(0) } } catch { }
    $script:FixOpened = $null
  }
  $d = $null
  # a Word message (e.g. "this file is in use") waits for a click and blocks everything else - don't show them
  $alerts = $null; try { $alerts = $w.DisplayAlerts; $w.DisplayAlerts = 0 } catch { }
  $err = $null
  try { $d = $w.Documents.Open($path, $false, $false, $false) } catch { $err = $_.Exception.Message }
  try { if ($null -ne $alerts) { $w.DisplayAlerts = $alerts } } catch { }
  if ($d) { $script:FixOpened = $d }
  if (-not $d) { $d = Find-OpenDoc $w $path }
  # Word opens files from a synced or downloaded folder in Protected View, and then gives no document back:
  # turn editing on for that window (as clicking "Enable Editing" does)
  if (-not $d) {
    try {
      foreach ($pv in $w.ProtectedViewWindows) {
        $name = ''; try { $name = [string]$pv.Document.FullName } catch { }
        if (-not $name -or $name -ieq $path -or [IO.Path]::GetFileName($name) -ieq [IO.Path]::GetFileName($path)) { $d = $pv.Edit(); if ($d) { break } }
      }
    } catch { }
  }
  if (-not $d) { Start-Sleep -Milliseconds 800; $d = Find-OpenDoc $w $path }
  if (-not $d -and $err) { throw "Word didn't open $([IO.Path]::GetFileName($path)): $err" }
  if (-not $d) { throw "Word didn't open $([IO.Path]::GetFileName($path)). If Word shows it in Protected View, click Enable Editing, then click 'Show in Word again'. (To stop this: Word > File > Options > Trust Center > Trust Center Settings > Trusted Locations > add the W:\SkyDrive\Docs folder, with its subfolders.)" }
  $d.Activate()
  $d
}
# 2.7.1: quick way - let Word find the link words, then check which of them are links to that place.
# (Going through every link one by one takes minutes in a Bible book with thousands of them.)
function Find-WordLinkByText($doc, [string]$text, [string]$frag, [int]$nth) {
  if (-not $text -or $text.Length -gt 250) { return $null }
  $rng = $doc.Content; $f = $rng.Find
  $f.ClearFormatting(); $f.Text = $text; $f.Forward = $true; $f.Wrap = 0; $f.MatchCase = $false
  $f.MatchWholeWord = ($text -match '^\w+$')
  $hits = 0; $tries = 0
  while ($f.Execute()) {
    if (++$tries -gt 20000) { break }
    $hl = $null; try { if ($rng.Hyperlinks.Count -gt 0) { $hl = $rng.Hyperlinks.Item(1) } } catch { }
    if ($hl -and ([string]$hl.SubAddress) -ieq $frag) { if ($hits -eq $nth) { return $hl }; $hits++ }
    $rng.Collapse(0)
  }
  $null
}
# the nth link in the document to that bookmark (and, where the link names a file, to that file)
function Find-WordLink($doc, [string]$frag, [string]$target, [int]$nth, [bool]$checkFile) {
  $tname = [IO.Path]::GetFileName($target)
  $hits = 0
  foreach ($h in $doc.Hyperlinks) {
    $sub = [string]$h.SubAddress
    if ($sub -ine $frag) { continue }
    if ($checkFile) {
      $addr = [string]$h.Address
      if ($addr) {
        $a = $addr
        try { $a = [Uri]::UnescapeDataString($addr) } catch { }
        $a = $a -replace '/', '\'
        if (-not $a.EndsWith($tname, [StringComparison]::OrdinalIgnoreCase)) { continue }
      }
    }
    if ($hits -eq $nth) { return $h }
    $hits++
  }
  $null
}
function Find-WordText($doc, [string]$text, [int]$nth) {
  if (-not $text -or -not $doc) { return $null }
  if ($text.Length -gt 250) { $text = $text.Substring(0, 250) }
  $rng = $doc.Content
  $f = $rng.Find
  $f.ClearFormatting(); $f.Text = $text; $f.Forward = $true; $f.Wrap = 0; $f.MatchCase = $false
  for ($i = 0; $i -le $nth; $i++) { if (-not $f.Execute()) { return $null } }
  $rng
}
function Show-InWord($doc, $range) {
  $w = Get-Word
  $doc.Activate()
  $range.Select()
  try { $w.ActiveWindow.ScrollIntoView($range, $true) } catch { }
  try { if ($w.WindowState -eq 2) { $w.WindowState = 0 } } catch { }
  try { $w.Activate() } catch { }
}
# the places (bookmarks) a page has, from its web page
function Get-PlaceNames([string]$htm) {
  $set = New-Object 'System.Collections.Generic.SortedSet[string]' ([StringComparer]::OrdinalIgnoreCase)
  try {
    $r = Read-Page $htm
    foreach ($m in [regex]::Matches($r.Text, '(?i)<a\b[^>]*?\bname\s*=\s*["'']?([^"''\s>]+)')) { [void]$set.Add([Net.WebUtility]::HtmlDecode($m.Groups[1].Value)) }
    foreach ($m in [regex]::Matches($r.Text, '(?i)\bid\s*=\s*["'']?([^"''\s>]+)')) { [void]$set.Add([Net.WebUtility]::HtmlDecode($m.Groups[1].Value)) }
  } catch { }
  @($set)
}
function Save-FixList($book, [string]$reportPath, $badPlaces, $badVerses) {
  $file = Join-Path (Split-Path -Parent $reportPath) ($book.name + ' - links to fix.json')
  $places = @(foreach ($x in @($badPlaces)) { [pscustomobject]@{ From = [string]$x.From; Target = [string]$x.Target; Frag = [string]$x.Frag; Text = [string]$x.Text; Before = [string]$x.Before; After = [string]$x.After; Near = [string]$x.Near; Similar = @($x.Similar | ForEach-Object { [string]$_ }) } })
  $verses = @(foreach ($x in @($badVerses)) { [pscustomobject]@{ Page = [string]$x.Page; Ref = [string]$x.Ref; Missing = [string]$x.Missing; Book = [string]$x.Book } })
  $o = [pscustomobject]@{ built = (Get-Date -Format 'yyyy-MM-dd HH:mm'); places = $places; verses = $verses }
  [IO.File]::WriteAllText($file, ($o | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($false)))
  $file
}

function Show-FixLinks($b) {
  $file = Join-Path (Split-Path -Parent ([string]$b.lastReport)) ($b.name + ' - links to fix.json')
  if (-not $b.lastReport -or -not (Test-Path -LiteralPath $file)) {
    [void][Windows.Forms.MessageBox]::Show($form, "Build the book once with builder $AppVersion first - the build makes the list of links to fix.", 'Fix links', 'OK', 'Information'); return
  }
  $data = Get-Content -LiteralPath $file -Raw -Encoding UTF8 | ConvertFrom-Json
  $items = New-Object System.Collections.ArrayList
  $seen = @{}
  foreach ($x in @($data.places)) {
    if (-not $x) { continue }
    $k = 'P|' + $x.From + '|' + $x.Target + '|' + $x.Frag
    $n = 0; if ($seen.ContainsKey($k)) { $n = $seen[$k] }; $seen[$k] = $n + 1
    [void]$items.Add([pscustomobject]@{ Kind = 'place'; Page = [string]$x.From; Target = [string]$x.Target; Frag = [string]$x.Frag; Text = [string]$x.Text; Before = [string]$x.Before; After = [string]$x.After; Near = [string]$x.Near; Similar = @($x.Similar); Nth = $n; Done = $false })
  }
  foreach ($x in @($data.verses)) {
    if (-not $x) { continue }
    $k = 'V|' + $x.Page + '|' + $x.Ref
    $n = 0; if ($seen.ContainsKey($k)) { $n = $seen[$k] }; $seen[$k] = $n + 1
    [void]$items.Add([pscustomobject]@{ Kind = 'verse'; Page = [string]$x.Page; Target = ''; Frag = [string]$x.Missing; Text = [string]$x.Ref; Before = ''; After = ''; Near = ''; Similar = @(); Nth = $n; Done = $false })
  }

  $f = New-Object Windows.Forms.Form
  $f.Text = "Fix links - $($b.name)  (from the build on $($data.built))"
  $f.Size = New-Object Drawing.Size(1180, 760); $f.StartPosition = 'CenterParent'; $f.Font = $form.Font
  try { $f.Icon = $form.Icon } catch { }

  $top = New-Object Windows.Forms.FlowLayoutPanel; $top.Dock = 'Top'; $top.Height = 40; $top.Padding = New-Object Windows.Forms.Padding(6, 6, 6, 0)
  $lblF = New-Object Windows.Forms.Label; $lblF.Text = 'Show'; $lblF.AutoSize = $true; $lblF.Margin = New-Object Windows.Forms.Padding(0, 7, 4, 0)
  $cboKind = New-Object Windows.Forms.ComboBox; $cboKind.DropDownStyle = 'DropDownList'; $cboKind.Width = 260
  [void]$cboKind.Items.AddRange(@('Links to a place that isn''t there', 'Bible references to a verse that isn''t there', 'Both'))
  $cboKind.SelectedIndex = 0
  $lblS = New-Object Windows.Forms.Label; $lblS.Text = '   Find'; $lblS.AutoSize = $true; $lblS.Margin = New-Object Windows.Forms.Padding(8, 7, 4, 0)
  $txtFind = New-Object Windows.Forms.TextBox; $txtFind.Width = 260
  $chkHide = New-Object Windows.Forms.CheckBox; $chkHide.Text = 'Hide the ones I''ve fixed'; $chkHide.AutoSize = $true; $chkHide.Checked = $true; $chkHide.Margin = New-Object Windows.Forms.Padding(14, 6, 0, 0)
  $top.Controls.AddRange(@($lblF, $cboKind, $lblS, $txtFind, $chkHide))

  $split = New-Object Windows.Forms.SplitContainer; $split.Dock = 'Fill'; $split.Orientation = 'Horizontal'; $split.SplitterDistance = 420

  $lv = New-Object Windows.Forms.ListView; $lv.Dock = 'Fill'; $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HideSelection = $false; $lv.MultiSelect = $false
  [void]$lv.Columns.Add('Page', 260); [void]$lv.Columns.Add('Link words', 330); [void]$lv.Columns.Add('Missing place', 250); [void]$lv.Columns.Add('Points to', 260)
  $split.Panel1.Controls.Add($lv)

  $bottom = New-Object Windows.Forms.TableLayoutPanel; $bottom.Dock = 'Fill'; $bottom.ColumnCount = 2; $bottom.RowCount = 1
  [void]$bottom.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent', 55)))
  [void]$bottom.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent', 45)))
  $info = New-Object Windows.Forms.RichTextBox; $info.Dock = 'Fill'; $info.ReadOnly = $true; $info.BorderStyle = 'None'; $info.BackColor = [Drawing.SystemColors]::Window
  $right = New-Object Windows.Forms.Panel; $right.Dock = 'Fill'
  $lblB = New-Object Windows.Forms.Label; $lblB.Text = 'Places (bookmarks) in the page it points to:'; $lblB.Dock = 'Top'; $lblB.Height = 20
  $txtB = New-Object Windows.Forms.TextBox; $txtB.Dock = 'Top'
  $lstB = New-Object Windows.Forms.ListBox; $lstB.Dock = 'Fill'; $lstB.IntegralHeight = $false
  $btnRow = New-Object Windows.Forms.FlowLayoutPanel; $btnRow.Dock = 'Bottom'; $btnRow.Height = 76
  $btnFix  = New-Button 'Change the link to this place'
  $btnSave = New-Button 'Save the Word document'
  $btnWeb  = New-Button 'Save it and its web page'
  $btnOpen = New-Button 'Show in Word again'
  $btnRow.Controls.AddRange(@($btnOpen, $btnFix, $btnSave, $btnWeb))
  $right.Controls.Add($lstB); $right.Controls.Add($txtB); $right.Controls.Add($lblB); $right.Controls.Add($btnRow)
  $bottom.Controls.Add($info, 0, 0); $bottom.Controls.Add($right, 1, 0)
  $split.Panel2.Controls.Add($bottom)

  $status = New-Object Windows.Forms.StatusStrip; $stat = New-Object Windows.Forms.ToolStripStatusLabel; [void]$status.Items.Add($stat)
  # 2.6.2: how many links are broken, at the top
  $sum = New-Object Windows.Forms.Label; $sum.Dock = 'Top'; $sum.Height = 34; $sum.Padding = New-Object Windows.Forms.Padding(8, 8, 8, 0)
  $sum.Font = New-Object Drawing.Font($form.Font.FontFamily, ($form.Font.Size + 2), [Drawing.FontStyle]::Bold)
  $f.Controls.Add($split); $f.Controls.Add($top); $f.Controls.Add($sum); $f.Controls.Add($status)

  $state = @{ Cur = $null; Doc = $null; Link = $null; Places = @() }
  $fill = {
    $lv.BeginUpdate(); $lv.Items.Clear()
    $q = $txtFind.Text.Trim()
    $kind = $cboKind.SelectedIndex
    $shown = 0
    foreach ($it in $items) {
      if ($kind -eq 0 -and $it.Kind -ne 'place') { continue }
      if ($kind -eq 1 -and $it.Kind -ne 'verse') { continue }
      if ($chkHide.Checked -and $it.Done) { continue }
      if ($q -and -not (($it.Page + ' ' + $it.Text + ' ' + $it.Frag + ' ' + $it.Target).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0)) { continue }
      $li = New-Object Windows.Forms.ListViewItem([IO.Path]::GetFileNameWithoutExtension($it.Page))
      [void]$li.SubItems.Add($(if ($it.Text) { $it.Text } else { '(no words)' }))
      [void]$li.SubItems.Add($(if ($it.Kind -eq 'verse') { 'verse ' + $it.Frag } else { $it.Frag }))
      [void]$li.SubItems.Add($(if ($it.Kind -eq 'verse') { 'your ' + $it.Frag + ' isn''t in that Bible book' } else { [IO.Path]::GetFileName($it.Target) }))
      if ($it.Done) { $li.ForeColor = [Drawing.Color]::SeaGreen }
      $li.Tag = $it
      [void]$lv.Items.Add($li); $shown++
      if ($shown -ge 3000) { break }
    }
    $lv.EndUpdate()
    $left = @($items | Where-Object { -not $_.Done }).Count
    $stat.Text = "$shown shown  -  $left still to fix of $($items.Count). Click one to open it in Word."
    $lp = @($items | Where-Object { $_.Kind -eq 'place' -and -not $_.Done }).Count
    $lvv = @($items | Where-Object { $_.Kind -eq 'verse' -and -not $_.Done }).Count
    $fixed = $items.Count - $left
    $sum.ForeColor = $(if ($left) { [Drawing.Color]::Firebrick } else { [Drawing.Color]::SeaGreen })
    $sum.Text = $(if ($left) { "$left broken link$(if ($left -ne 1) { 's' }) to fix:  $lp to a place that isn't there,  $lvv Bible reference$(if ($lvv -ne 1) { 's' }) to a verse that isn't there$(if ($fixed) { "   ($fixed fixed)" })" } else { "No broken links left to fix$(if ($fixed) { " - you've fixed all $fixed" })." })
  }
  $showPlaces = {
    $lstB.BeginUpdate(); $lstB.Items.Clear()
    $q = $txtB.Text.Trim()
    $it = $state.Cur
    if ($it -and $it.Kind -eq 'place') {
      $sim = @($it.Similar | Where-Object { $_ })
      foreach ($s in $sim) { if (-not $q -or $s.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { [void]$lstB.Items.Add($s) } }
      if ($sim.Count) { [void]$lstB.Items.Add('----------') }
      $n = 0
      foreach ($p in $state.Places) { if (-not $q -or $p.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { if ($sim -notcontains $p) { [void]$lstB.Items.Add($p); $n++; if ($n -ge 3000) { break } } } }
    }
    $lstB.EndUpdate()
  }
  $goTo = {
    $it = $state.Cur; if (-not $it) { return }
    $f.Cursor = 'WaitCursor'
    try {
      $src = Get-SourceDoc $it.Page
      $stat.Text = 'Opening ' + [IO.Path]::GetFileName($src) + ' in Word...'
      $state.Doc = $null; $state.Link = $null
      $doc = Open-WordDoc $src
      $state.Doc = $doc
      $rng = $null
      if ($it.Kind -eq 'place') {
        $stat.Text = 'Looking for the link in ' + [IO.Path]::GetFileName($src) + '...'; [Windows.Forms.Application]::DoEvents()
        $h = Find-WordLinkByText $doc $it.Text $it.Frag $it.Nth
        if (-not $h) { $h = Find-WordLinkByText $doc $it.Text $it.Frag 0 }
        if (-not $h) { $h = Find-WordLink $doc $it.Frag $it.Target $it.Nth $true }
        if (-not $h) { $h = Find-WordLink $doc $it.Frag $it.Target 0 $false }
        if ($h) { $state.Link = $h; $rng = $h.Range }
        elseif ($it.Text) { $rng = Find-WordText $doc $it.Text $it.Nth }
      } else {
        $rng = Find-WordText $doc $it.Text $it.Nth
        if (-not $rng -and $it.Text -match '^(.+?)\s(\d+:\d+)') { $rng = Find-WordText $doc $Matches[2] 0 }
      }
      if ($rng) {
        Show-InWord $doc $rng
        $stat.Text = $(if ($state.Link) { 'The link is selected in Word. Pick the right place on the right and click "Change the link to this place" - or fix it in Word yourself.' } else { 'Found in Word and selected.' })
      } else {
        try { (Get-Word).Activate() } catch { }
        $stat.Text = 'The document is open, but that link wasn''t found in it - it may have been fixed already, or the web page is older than the Word document. Use Ctrl+F in Word to look for: ' + $(if ($it.Text) { $it.Text } else { $it.Frag })
      }
      $btnFix.Enabled = [bool]$state.Link
    } catch {
      $m = $_.Exception.Message
      # Word was closed, or has stopped answering: start again with a fresh connection next time
      if ($m -match 'RPC|0x800706BA|0x80010001|disconnected|not available') { $script:word = $null; $script:FixOpened = $null; $m += '  -  Word wasn''t answering. If a Word message is waiting for you, answer it; then click "Show in Word again".' }
      $stat.Text = 'Couldn''t open it in Word: ' + $m
    } finally { $f.Cursor = 'Default' }
  }
  $lv.Add_SelectedIndexChanged({
    if ($lv.SelectedItems.Count -ne 1) { return }
    $it = $lv.SelectedItems[0].Tag; $state.Cur = $it
    $info.Clear()
    $info.SelectionFont = New-Object Drawing.Font($info.Font, [Drawing.FontStyle]::Bold); $info.AppendText([IO.Path]::GetFileName($it.Page) + "`n")
    $info.SelectionFont = $info.Font
    $info.AppendText('Word document: ' + (Get-SourceDoc $it.Page) + "`n`n")
    if ($it.Kind -eq 'place') {
      $info.AppendText('The link "' + $it.Text + '" goes to the place "' + $it.Frag + '" in ' + [IO.Path]::GetFileName($it.Target) + ", but that page has no place (bookmark) with that name.`n`n")
      if ($it.Before -or $it.After) { $info.AppendText('In the page: ...' + $it.Before + ' [' + $it.Text + '] ' + $it.After + "...`n`n") }
      if ($it.Near) { $info.AppendText('Just after the bookmark: ' + $it.Near + "`n`n") }
      if (@($it.Similar).Count) { $info.AppendText('Places with a similar name: ' + (@($it.Similar) -join ', ') + "`n") }
      $state.Places = @(Get-PlaceNames $it.Target | ForEach-Object { [string]$_ })
    } else {
      $info.AppendText('The Bible reference "' + $it.Text + '" points to ' + $it.Frag + ", which isn't in your Bible page for that book. It's usually a typing slip - correct it in Word.`n")
      $state.Places = @()
    }
    $txtB.Text = ''
    & $showPlaces
    $btnFix.Enabled = $false
    & $goTo
  })
  $txtFind.Add_TextChanged({ & $fill })
  $cboKind.Add_SelectedIndexChanged({ & $fill })
  $chkHide.Add_CheckedChanged({ & $fill })
  $txtB.Add_TextChanged({ & $showPlaces })
  $btnOpen.Add_Click({ & $goTo })
  $btnFix.Add_Click({
    $it = $state.Cur; $h = $state.Link; $new = [string]$lstB.SelectedItem
    if (-not $it -or -not $h) { return }
    if (-not $new -or $new -like '---*') { $stat.Text = 'First pick the right place in the list on the right.'; return }
    try {
      $h.SubAddress = $new
      $it.Done = $true; $it.Frag = $new
      $stat.Text = "Changed. The link now goes to '$new'. Click 'Save it and its web page' when you've finished with this document."
      $sel = $lv.SelectedIndices; $i = if ($sel.Count) { $sel[0] } else { 0 }
      & $fill
      if ($lv.Items.Count) { $j = [Math]::Min($i, $lv.Items.Count - 1); $lv.Items[$j].Selected = $true; $lv.Items[$j].EnsureVisible() }
    } catch { $stat.Text = 'Couldn''t change the link: ' + $_.Exception.Message }
  })
  $btnSave.Add_Click({
    if (-not $state.Doc) { return }
    try { $state.Doc.Save(); $stat.Text = 'Saved ' + $state.Doc.Name + '.' } catch { $stat.Text = 'Couldn''t save: ' + $_.Exception.Message }
  })
  $btnWeb.Add_Click({
    $d = $state.Doc; $it = $state.Cur; if (-not $d -or -not $it) { return }
    $w = Get-Word
    try {
      $full = [string]$d.FullName
      if ($full -match '\.html?$') { $d.Save(); $stat.Text = 'Saved the web page ' + $d.Name + '.'; return }
      $d.Save()
      $old = $w.DisplayAlerts; $w.DisplayAlerts = 0
      try { $d.SaveAs2([string]$it.Page, 10) } finally { $w.DisplayAlerts = $old }   # 10 = Web Page, Filtered
      $d.Close(0)
      $state.Doc = Open-WordDoc $full
      $state.Link = $null; $btnFix.Enabled = $false
      $stat.Text = 'Saved ' + [IO.Path]::GetFileName($full) + ' and its web page ' + [IO.Path]::GetFileName($it.Page) + '. The next build picks the change up.'
    } catch { $stat.Text = 'Couldn''t save: ' + $_.Exception.Message }
  })
  $lv.Add_ColumnClick({ param($s, $e)
    $col = $e.Column
    $sorted = @($items | Sort-Object { if ($col -eq 0) { $_.Page } elseif ($col -eq 1) { $_.Text } elseif ($col -eq 2) { $_.Frag } else { $_.Target } })
    $items.Clear(); foreach ($x in $sorted) { [void]$items.Add($x) }
    & $fill
  })
  & $fill
  [void]$f.ShowDialog($form)
}

# =====================================================================================
#  2.6: Link tree - how the book's pages hang together, from the start page down: each page sits under the page
#  that first links to it (as the build finds them), with pages left out (beyond the link depth) and missing files.
# =====================================================================================
function Save-LinkTree($book, [string]$reportPath, $pages, $linksOf, $exists) {
  $idx = @{}
  $list = New-Object System.Collections.ArrayList
  foreach ($pg in $pages.Values) {
    $idx[([string]$pg.Path).ToLowerInvariant()] = $list.Count
    [void]$list.Add([ordered]@{ p = [string]$pg.Path; t = [string]$pg.Title; l = [int]$pg.Level; u = -1; s = 0; k = @() })
  }
  foreach ($pg in @($pages.Values)) {
    $own = ([string]$pg.Path).ToLowerInvariant()
    $me = $list[[int]$idx[$own]]
    $par = [string]$pg.Parent
    if ($par) { $pk2 = $par.ToLowerInvariant(); if ($idx.ContainsKey($pk2)) { $me['u'] = [int]$idx[$pk2] } }
    $kids = New-Object System.Collections.ArrayList
    $seen = @{}
    $ls = $linksOf[$own]
    if ($ls) {
      foreach ($l in $ls) {
        if ($l.Src) { continue }
        $lp = [string]$l.Path
        $ext = [IO.Path]::GetExtension($lp).ToLowerInvariant()
        if ($ext -notmatch $PageExt) { continue }
        $k = $lp.ToLowerInvariant()
        if ($k -eq $own -or $seen.ContainsKey($k)) { continue }
        $seen[$k] = 1
        if (-not $idx.ContainsKey($k)) {
          $st = 1
          if ($exists.ContainsKey($k) -and -not $exists[$k]) { $st = 2 }
          $idx[$k] = $list.Count
          [void]$list.Add([ordered]@{ p = $lp; t = ''; l = 0; u = -1; s = $st; k = @() })
        }
        [void]$kids.Add([int]$idx[$k])
      }
    }
    $me['k'] = @($kids)
  }
  $file = Join-Path (Split-Path -Parent $reportPath) ($book.name + ' - link tree.json')
  $o = [ordered]@{ built = (Get-Date -Format 'yyyy-MM-dd HH:mm'); pages = @($list) }
  [IO.File]::WriteAllText($file, (ConvertTo-Json $o -Depth 4 -Compress), (New-Object Text.UTF8Encoding($false)))
}

function Show-LinkTree($b) {
  $file = Join-Path (Split-Path -Parent ([string]$b.lastReport)) ($b.name + ' - link tree.json')
  if (-not $b.lastReport -or -not (Test-Path -LiteralPath $file)) {
    [void][Windows.Forms.MessageBox]::Show($form, "Build the book once with builder $AppVersion first - the build makes the link tree.", 'Link tree', 'OK', 'Information'); return
  }
  $form.Cursor = 'WaitCursor'
  $data = Get-Content -LiteralPath $file -Raw -Encoding UTF8 | ConvertFrom-Json
  $P = @($data.pages)
  $from = @{}
  for ($i = 0; $i -lt $P.Count; $i++) {
    foreach ($c in @($P[$i].k)) {
      if ($null -eq $c) { continue }
      $ci = [int]$c
      if (-not $from.ContainsKey($ci)) { $from[$ci] = New-Object System.Collections.Generic.List[int] }
      $from[$ci].Add($i)
    }
  }
  $inBook = @($P | Where-Object { $_.s -eq 0 }).Count
  $leftOut = @($P | Where-Object { $_.s -eq 1 }).Count
  $missing = @($P | Where-Object { $_.s -eq 2 }).Count
  $form.Cursor = 'Default'

  $f = New-Object Windows.Forms.Form
  $f.Text = "Link tree - $($b.name)  (from the build on $($data.built))"
  $f.Size = New-Object Drawing.Size(1100, 760); $f.StartPosition = 'CenterParent'; $f.Font = $form.Font
  try { $f.Icon = $form.Icon } catch { }

  $top = New-Object Windows.Forms.FlowLayoutPanel; $top.Dock = 'Top'; $top.Height = 40; $top.Padding = New-Object Windows.Forms.Padding(6, 6, 6, 0)
  $lblS = New-Object Windows.Forms.Label; $lblS.Text = 'Find a page'; $lblS.AutoSize = $true; $lblS.Margin = New-Object Windows.Forms.Padding(0, 7, 4, 0)
  $txtFind = New-Object Windows.Forms.TextBox; $txtFind.Width = 280
  $btnNext = New-Button 'Find next'
  $chkAll = New-Object Windows.Forms.CheckBox; $chkAll.Text = 'Show every link (a page can then appear more than once)'; $chkAll.AutoSize = $true; $chkAll.Margin = New-Object Windows.Forms.Padding(16, 6, 0, 0)
  $top.Controls.AddRange(@($lblS, $txtFind, $btnNext, $chkAll))

  $split = New-Object Windows.Forms.SplitContainer; $split.Dock = 'Fill'; $split.SplitterDistance = 680
  $tv = New-Object Windows.Forms.TreeView; $tv.Dock = 'Fill'; $tv.HideSelection = $false; $tv.ShowNodeToolTips = $true
  $split.Panel1.Controls.Add($tv)
  $info = New-Object Windows.Forms.TextBox; $info.Dock = 'Fill'; $info.Multiline = $true; $info.ReadOnly = $true; $info.ScrollBars = 'Vertical'; $info.BackColor = [Drawing.SystemColors]::Window
  $btnRow = New-Object Windows.Forms.FlowLayoutPanel; $btnRow.Dock = 'Bottom'; $btnRow.Height = 76
  $btnWord = New-Button 'Open in Word'
  $btnWeb  = New-Button 'Open the web page'
  $btnDir  = New-Button 'Show in its folder'
  $btnRow.Controls.AddRange(@($btnWord, $btnWeb, $btnDir))
  $split.Panel2.Controls.Add($info); $split.Panel2.Controls.Add($btnRow)
  $status = New-Object Windows.Forms.StatusStrip; $stat = New-Object Windows.Forms.ToolStripStatusLabel; [void]$status.Items.Add($stat)
  $f.Controls.Add($split); $f.Controls.Add($top); $f.Controls.Add($status)
  $baseText = "$inBook pages in the book" + $(if ($leftOut) { ", $leftOut linked but left out (beyond the link depth)" } else { '' }) + $(if ($missing) { ", $missing missing" } else { '' }) + '.  Click + to open a page''s links.'
  $stat.Text = $baseText

  $label = {
    param([int]$i)
    $x = $P[$i]
    $name = [IO.Path]::GetFileNameWithoutExtension([string]$x.p)
    $t = ([string]$x.t).Trim()
    if ($t.Length -gt 70) { $t = $t.Substring(0, 68) + '...' }
    $s = if ($t -and $t -ine $name) { "$t   [$name]" } else { $name }
    if ($x.s -eq 1) { $s += '   - left out (beyond the link depth)' } elseif ($x.s -eq 2) { $s += '   - missing file' }
    $s
  }
  $mk = {
    param([int]$i, [bool]$dup)
    $x = $P[$i]
    $nd = New-Object Windows.Forms.TreeNode((& $label $i))
    $nd.Tag = $i
    $nd.ToolTipText = [string]$x.p
    if ($x.s -eq 1) { $nd.ForeColor = [Drawing.Color]::Gray }
    elseif ($x.s -eq 2) { $nd.ForeColor = [Drawing.Color]::Firebrick }
    elseif ($dup) { $nd.ForeColor = [Drawing.Color]::SteelBlue; $nd.Text = $nd.Text + '   (also linked here)' }
    if ($x.s -eq 0 -and @($x.k).Count) { [void]$nd.Nodes.Add((New-Object Windows.Forms.TreeNode('...'))) }
    $nd
  }
  $fillNode = {
    param($nd)
    $nd.Nodes.Clear()
    $i = [int]$nd.Tag
    foreach ($c in @($P[$i].k)) {
      if ($null -eq $c) { continue }
      $ci = [int]$c; $x = $P[$ci]
      if ($x.s -ne 0) { [void]$nd.Nodes.Add((& $mk $ci $false)); continue }
      if ([int]$x.u -eq $i) { [void]$nd.Nodes.Add((& $mk $ci $false)); continue }
      if ($chkAll.Checked) { [void]$nd.Nodes.Add((& $mk $ci $true)) }
    }
  }
  $fillRoots = {
    $tv.BeginUpdate(); $tv.Nodes.Clear()
    for ($i = 0; $i -lt $P.Count; $i++) {
      if ($P[$i].s -eq 0 -and [int]$P[$i].u -lt 0) { $nd = & $mk $i $false; [void]$tv.Nodes.Add($nd) }
    }
    if ($tv.Nodes.Count -eq 1) { & $fillNode $tv.Nodes[0]; $tv.Nodes[0].Expand() }
    $tv.EndUpdate()
  }
  $tv.Add_BeforeExpand({ param($s, $e)
    $nd = $e.Node
    if ($nd.Nodes.Count -eq 1 -and $null -eq $nd.Nodes[0].Tag) { $tv.BeginUpdate(); & $fillNode $nd; $tv.EndUpdate() }
  })
  $tv.Add_AfterSelect({ param($s, $e)
    $i = [int]$e.Node.Tag; $x = $P[$i]
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add([string]$x.p)
    if ($x.t) { [void]$lines.Add('Title: ' + $x.t) }
    [void]$lines.Add('')
    if ($x.s -eq 1) { [void]$lines.Add('Not in the book: it is more links away from the start page than the link depth allows (Links tab). Raise the depth to include it.') }
    elseif ($x.s -eq 2) { [void]$lines.Add('This file doesn''t exist - the links to it are broken (see the report).') }
    else {
      [void]$lines.Add($(if ([int]$x.l -le 1) { 'A start page.' } else { "$([int]$x.l - 1) link(s) from the start page." }))
      $chain = New-Object System.Collections.ArrayList; $j = [int]$x.u; $guard = 0
      while ($j -ge 0 -and $guard -lt 50) { [void]$chain.Insert(0, (& $label $j)); $j = [int]$P[$j].u; $guard++ }
      if ($chain.Count) { [void]$lines.Add('Reached by: ' + ($chain -join '  >  ')) }
      [void]$lines.Add("Links to $(@($x.k).Count) page(s).")
    }
    $fl = $from[$i]
    if ($fl) {
      [void]$lines.Add('')
      [void]$lines.Add("Linked from $($fl.Count) page(s):")
      $c = 0
      foreach ($j in $fl) { [void]$lines.Add('   ' + (& $label $j)); $c++; if ($c -ge 40) { [void]$lines.Add("   ... and $($fl.Count - 40) more"); break } }
    }
    $info.Lines = [string[]]$lines
    $btnWord.Enabled = ($x.s -ne 2); $btnWeb.Enabled = ($x.s -ne 2); $btnDir.Enabled = ($x.s -ne 2)
  })
  # find: show the page in the tree, opening the pages above it
  $hits = @{ list = @(); at = -1; q = '' }
  $reveal = {
    param([int]$i)
    $chain = New-Object System.Collections.ArrayList; $j = $i; $guard = 0
    while ($j -ge 0 -and $guard -lt 60) { [void]$chain.Insert(0, $j); $j = [int]$P[$j].u; $guard++ }
    $nodes = $tv.Nodes; $nd = $null
    foreach ($c in $chain) {
      $found = $null
      foreach ($n2 in $nodes) { if ($null -ne $n2.Tag -and [int]$n2.Tag -eq $c -and -not $n2.Text.EndsWith('(also linked here)')) { $found = $n2; break } }
      if (-not $found) { break }
      $nd = $found
      if ($c -ne $i) { $nd.Expand(); $nodes = $nd.Nodes }
    }
    if ($nd) { $tv.SelectedNode = $nd; $nd.EnsureVisible(); $tv.Focus() | Out-Null }
  }
  $findNext = {
    $q = $txtFind.Text.Trim(); if (-not $q) { return }
    if ($q -ne $hits.q) {
      $l = New-Object System.Collections.Generic.List[int]
      for ($i = 0; $i -lt $P.Count; $i++) {
        $x = $P[$i]
        if (([string]$x.t).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0 -or [IO.Path]::GetFileName([string]$x.p).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $l.Add($i) }
      }
      $hits.list = @($l); $hits.at = -1; $hits.q = $q
    }
    if (-not $hits.list.Count) { $stat.Text = "No page has '$q' in its name or title."; return }
    $hits.at = ($hits.at + 1) % $hits.list.Count
    $i = [int]$hits.list[$hits.at]
    $tv.BeginUpdate(); & $reveal $i; $tv.EndUpdate()
    $stat.Text = "Match $($hits.at + 1) of $($hits.list.Count): " + [IO.Path]::GetFileName([string]$P[$i].p) + $(if ($P[$i].s -eq 1) { ' (left out of the book)' } elseif ($P[$i].s -eq 2) { ' (missing)' } else { '' })
  }
  $btnNext.Add_Click({ & $findNext })
  $txtFind.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; & $findNext } })
  $chkAll.Add_CheckedChanged({ & $fillRoots })
  $btnWord.Add_Click({ $nd = $tv.SelectedNode; if (-not $nd) { return }; $p = [string]$P[[int]$nd.Tag].p; $d = Get-SourceDoc $p; try { Start-Process -FilePath $d } catch { $stat.Text = 'Couldn''t open: ' + $_.Exception.Message } })
  $btnWeb.Add_Click({ $nd = $tv.SelectedNode; if (-not $nd) { return }; Open-InBrowser ([string]$P[[int]$nd.Tag].p) })
  $btnDir.Add_Click({ $nd = $tv.SelectedNode; if (-not $nd) { return }; Start-Process explorer.exe ('/select,"' + [string]$P[[int]$nd.Tag].p + '"') })
  & $fillRoots
  [void]$f.ShowDialog($form)
}

$btnReport.Add_Click({ $b = Current; if ($b -and $b.lastReport -and (Test-Path -LiteralPath $b.lastReport)) { if ($b.lastReport -match '\.html?$') { Open-InBrowser $b.lastReport } else { Start-Process notepad.exe "`"$($b.lastReport)`"" } } })
$form.Add_FormClosing({
  if ($script:busy) {
    $ans = [Windows.Forms.MessageBox]::Show($form, "A build is still running (or was stopped by an error).`n`nClose the builder anyway? An unfinished book file is simply left out - your last good book is kept.", 'Pocket Bible Reader Builder', 'YesNo', 'Question')
    if ($ans -ne 'Yes') { $_.Cancel = $true }
  }
})

# ---------------- start
Refresh-List 0
Show-WebLinks
try { Show-Nightly } catch { }
if ($Open) { $form.Add_Shown({ Import-Files $Open }) }
Write-Log "Pocket Bible Reader Builder version $AppVersion ($AppDate)" 'DimGray'
if (-not $script:Data.books.Count) {
  Write-Log 'Welcome. Click "Import iSiloX list..." to bring in your iSiloX books with their settings,' 'Navy'
  Write-Log 'or "New" to start a book from a Contents page. You can also drag .ixl or .htm files onto this window.' 'Navy'
}
[void]$form.ShowDialog()

# What real Word writes for headers and footers (NOTES "Editing headers and footers"): each case is made by Word itself, saved, and its
# section properties, settings flag, header / footer parts, relationships and the Header / Footer styles are printed. Asserts nothing about them; fails when a case could not be made.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-headers-probe.ps1.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Without-Ids([string]$xml) { [regex]::Replace($xml, ' (w:rsid\w*|w14:paraId|w14:textId)="[0-9A-Fa-f]+"', '') }
function Dump([string]$file) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try {
    foreach ($entry in $zip.Entries | Sort-Object FullName) {
      if ($entry.FullName -notmatch '^word/(document|settings|styles|header\d*|footer\d*)\.xml$|^word/_rels/(document|header\d*|footer\d*)\.xml\.rels$|Content_Types') { continue }
      $reader = [IO.StreamReader]::new($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose()
      $shown = if ($entry.FullName -match 'rels$|Content_Types') { ([regex]::Matches($xml, '<(Relationship|Override)\b[^>]*(header|footer)[^>]*/>') | ForEach-Object { $_.Value }) -join "`n" }
        elseif ($entry.FullName -match 'document') { ([regex]::Matches($xml, '<w:sectPr\b.*?</w:sectPr>', 'Singleline') | ForEach-Object { Without-Ids $_.Value }) -join "`n" }
        elseif ($entry.FullName -match 'settings') {
          $flag = [regex]::Match($xml, '<w:evenAndOddHeaders[^>]*>')
          if ($flag.Success) { 'around the flag: ' + $xml.Substring([Math]::Max(0, $flag.Index - 200), 400) } else { 'no evenAndOddHeaders' } }
        elseif ($entry.FullName -match 'styles') { ([regex]::Matches($xml, '<w:style [^>]*w:styleId="(Header|Footer|HeaderChar|FooterChar|PageNumber)".*?</w:style>', 'Singleline') | ForEach-Object { $_.Value }) -join "`n" }
        else { (Without-Ids $xml.Substring($xml.IndexOf('<w:', 60))) -replace ' xmlns:\w+="[^"]*"', '' }
      "---- $($entry.FullName)"; $shown
    }
  } finally { $zip.Dispose() }
}
function At($doc, [int]$i) { $doc.Range($doc.Paragraphs.Item($i).Range.Start, $doc.Paragraphs.Item($i).Range.Start) }

# A busy Word rejects calls: they are tried again for 15 seconds (IOleMessageFilter). Word stays hidden: a visible one stopped answering
# seconds after its start (runs 51444875786, 51444285892, 51420725298). One Word for the cases, a new one after a failed try; two tries a case; three cases not made
# one after another, or 8 minutes, end the probe, so that what was made is in the log.
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr callee, int ticks, int rejectType);
  [PreserveSig] int MessagePending(IntPtr callee, int ticks, int pendingType);
}
public class WaitForWord : IOleMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter old);
  public static int Register() { IOleMessageFilter old; return CoRegisterMessageFilter(new WaitForWord(), out old); }
  public int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info) { return 0; }
  public int RetryRejectedCall(IntPtr callee, int ticks, int rejectType) { return ticks < 15000 ? 250 : -1; }
  public int MessagePending(IntPtr callee, int ticks, int pendingType) { return 2; }
}
'@
"message filter: $([WaitForWord]::Register()), apartment $([Threading.Thread]::CurrentThread.GetApartmentState())"
$script:failed = @()
$script:sel = $null; $script:word = $null; $script:wordId = 0
function StartWord {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $false; $script:word.DisplayAlerts = 0; Start-Sleep 2
  $script:wordId = Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1 -ExpandProperty Id
}
function StopWord {
  try { $script:word.Quit(0) } catch { }
  Start-Sleep 2
  if ($script:wordId) { Stop-Process -Id $script:wordId -Force -ErrorAction SilentlyContinue }   # only the one this script started
  $script:word = $null; $script:wordId = 0
}
$script:made = 0; $script:asked = 0; $script:inARow = 0; $clock = [Diagnostics.Stopwatch]::StartNew()
try {
  function Case([string]$name, [scriptblock]$make, [scriptblock]$after) {
    if ($Only -and $name -notlike $Only) { return }
    "================ CASE $name"
    $script:asked++; $path = Join-Path $folder "$name.docx"; $done = $false
    if ($script:inARow -ge 3 -or $clock.Elapsed.TotalMinutes -gt 8) { "CASE $name FAILED: not tried"; $script:failed += $name; return }
    foreach ($try in 1, 2) {
      try {
        if (-not $script:word) { StartWord; "Word $($word.Version) build $($word.Build)" }
        $doc = $word.Documents.Add(); if (-not $doc) { throw 'Word gave no document' }
        $doc.Content.Text = "one`rtwo`rthree`rfour"; & $make $doc
        $doc.SaveAs2($path, 16); $doc.Close(0)
        if ($after) { & $after $path }
        $done = $true; break
      } catch { "CASE $name try $try FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"; StopWord }
    }
    if ($done) { $script:made++; $script:inARow = 0; Dump $path; "CASE $name made" } else { $script:failed += $name; $script:inARow++ }
  }
  # Headers / Footers: 1 primary, 2 first page, 3 even pages. SeekView: 9 the page's header, 10 its footer, 0 the text.
  Case 'first-on' { param($d) $s = $d.Sections.Item(1); $s.Headers.Item(1).Range.Text = 'main'; $s.PageSetup.DifferentFirstPageHeaderFooter = -1 }
  Case 'first-on-off' { param($d) $s = $d.Sections.Item(1); $s.Headers.Item(1).Range.Text = 'main'; $s.PageSetup.DifferentFirstPageHeaderFooter = -1; $s.Headers.Item(2).Range.Text = 'first'
    $s.PageSetup.DifferentFirstPageHeaderFooter = 0 }
  Case 'even-on' { param($d) $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'; $d.PageSetup.OddAndEvenPagesHeaderFooter = -1 }
  Case 'even-on-off' { param($d) $s = $d.Sections.Item(1); $s.Headers.Item(1).Range.Text = 'main'; $d.PageSetup.OddAndEvenPagesHeaderFooter = -1; $s.Headers.Item(3).Range.Text = 'even'
    $d.PageSetup.OddAndEvenPagesHeaderFooter = 0 }
  Case 'all-types' { param($d) $s = $d.Sections.Item(1); $d.PageSetup.OddAndEvenPagesHeaderFooter = -1; $s.PageSetup.DifferentFirstPageHeaderFooter = -1
    foreach ($i in 1, 2, 3) { $s.Headers.Item($i).Range.Text = "header $i"; $s.Footers.Item($i).Range.Text = "footer $i" } }
  Case 'linked-second-edited' { param($d) (At $d 3).InsertBreak(2); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'; $d.Sections.Item(2).Headers.Item(1).Range.InsertAfter(' more') }
  Case 'unlinked' { param($d) (At $d 3).InsertBreak(2); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'; $d.Sections.Item(2).Headers.Item(1).LinkToPrevious = $false }
  Case 'unlinked-and-linked' { param($d) (At $d 3).InsertBreak(2); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'; $h = $d.Sections.Item(2).Headers.Item(1); $h.LinkToPrevious = $false; $h.Range.Text = 'own'
    $h.LinkToPrevious = $true }
  Case 'second-linked-third-kept' { param($d) (At $d 4).InsertBreak(2); (At $d 2).InsertBreak(2); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'
    $h = $d.Sections.Item(2).Headers.Item(1); $h.LinkToPrevious = $false; $h.Range.Text = 'own'; $h.LinkToPrevious = $true }
  Case 'first-on-second' { param($d) (At $d 3).InsertBreak(2); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'; $d.Sections.Item(2).PageSetup.DifferentFirstPageHeaderFooter = -1 }
  Case 'text-deleted' { param($d) $h = $d.Sections.Item(1).Headers.Item(1); $h.Range.Text = 'main'; $h.Range.Delete() | Out-Null }
  Case 'comment-in-header' { param($d) $h = $d.Sections.Item(1).Headers.Item(1).Range; $h.Text = 'main'; $d.Comments.Add($h, 'a note') | Out-Null; "comments: $($d.Comments.Count)" }
  Case 'bookmark-in-copied-header' { param($d) $s = $d.Sections.Item(1); $h = $s.Headers.Item(1).Range; $h.Text = 'main'; $h.Bookmarks.Add('_Ref12345678', $h) | Out-Null
    $s.PageSetup.DifferentFirstPageHeaderFooter = -1; $s.Headers.Item(2).Range.FormattedText = $s.Headers.Item(1).Range.FormattedText }
  # section 2 without a header, after each kind of break (2 next page, 3 continuous, 4 even page, 5 odd page): what the file holds, and read again
  foreach ($kind in 2, 3, 4, 5) {
    Case "second-without-header-$kind" { param($d) (At $d 3).InsertBreak($kind); $d.Sections.Item(1).Headers.Item(1).Range.Text = 'main'
      $h = $d.Sections.Item(2).Headers.Item(1); $h.LinkToPrevious = $false; $h.Range.Text = '' } {
      param($path) $again = $word.Documents.Open($path, $false, $true); $h = $again.Sections.Item(2).Headers.Item(1); "read again: linked $($h.LinkToPrevious), text '$($h.Range.Text)'"; $again.Close(0) }
  }
  Case 'page-break-in-header' { param($d) $h = $d.Sections.Item(1).Headers.Item(1).Range; $h.Text = "main`rmore"; $r = $h.Paragraphs.Item(2).Range; $r.Collapse(1)
    try { $r.InsertBreak(7); 'InsertBreak: done' } catch { "InsertBreak: $($_.Exception.Message)" }
    try { $h.Paragraphs.Item(2).PageBreakBefore = -1; 'PageBreakBefore: done' } catch { "PageBreakBefore: $($_.Exception.Message)" }
    "pages: $($d.ComputeStatistics(2))" }
  Case 'page-break-character-in-header' { param($d) $h = $d.Sections.Item(1).Headers.Item(1).Range; $h.Text = 'main'
    $h.InsertXML('<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>')
    "pages: $($d.ComputeStatistics(2))" }
  Case 'bookmark-names' { param($d) foreach ($name in ('a' * 40), ('a' * 41), 'X Copy 1', 'X_Copy_1') { try { $d.Bookmarks.Add($name, $d.Paragraphs.Item(1).Range) | Out-Null; "$($name.Length) ${name}: taken" } catch { "$($name.Length) ${name}: $($_.Exception.Message)" } } }
  # wdFieldPage 33, wdFieldNumPages 26, wdFieldDate 31, wdFieldTime 32
  Case 'fields' { param($d) foreach ($type in 33, 26, 31, 32) { $r = $d.Sections.Item(1).Footers.Item(1).Range; $r.InsertAfter(' '); $r.Collapse(0); $d.Fields.Add($r, $type) | Out-Null } }
  Case 'date-dialog' { param($d) $r = $d.Sections.Item(1).Footers.Item(1).Range; $r.InsertDateTime('dddd, d MMMM yyyy', $true)
    $r = $d.Sections.Item(1).Headers.Item(1).Range; $r.InsertDateTime('HH:mm', $false) }
  Case 'page-number-gallery' { param($d) $word.Templates.LoadBuildingBlocks()
    foreach ($t in $word.Templates) { if ($t.Name -like 'Built-In*') { $t.BuildingBlockEntries.Item('Plain Number 2').Insert($d.Sections.Item(1).Footers.Item(1).Range, $true) | Out-Null; 'put in'; break } } }
  Case 'typed-in-the-view' { param($d) $view = $word.ActiveWindow.View; $view.Type = 3; $view.SeekView = 9; $word.Selection.TypeText('typed'); $view.SeekView = 0 }
} finally { StopWord }
"CASES made $($script:made) of $($script:asked)"
if ($script:failed.Count -or $script:made -eq 0) { "FAILED: $($script:failed -join ', ')"; exit 1 }

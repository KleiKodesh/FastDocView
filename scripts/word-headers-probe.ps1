# What real Word writes for headers and footers (NOTES "Editing headers and footers"): each case is made by Word itself, saved, and its
# section properties, settings flag, header / footer parts, relationships and the Header / Footer styles are printed. Asserts nothing.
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

$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  "Word $($word.Version) build $($word.Build)"
  function Case([string]$name, [scriptblock]$make) {
    if ($Only -and $name -notlike $Only) { return }
    "================ CASE $name"
    $path = Join-Path $folder "$name.docx"
    # Word busy with something of its own refuses a call (RPC_E_CALL_REJECTED, seen in run 51417810381): the case is made again
    foreach ($try in 1..5) {
      $doc = $null
      try {
        $doc = $word.Documents.Add(); $doc.Content.Text = "one`rtwo`rthree`rfour"; $said = & $make $doc | Out-String
        $doc.SaveAs2($path, 16); if ($said) { $said }; break
      } catch { "CASE $name try $try FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"; Start-Sleep -Seconds 5 }
      finally { if ($doc) { foreach ($close in 1..10) { try { $doc.Close(0); break } catch { Start-Sleep -Seconds 2 } } } }
    }
    if (Test-Path $path) { Dump $path }
  }
  # Headers / Footers: 1 primary, 2 first page, 3 even pages. SeekView: 9 the page's header, 10 its footer, 0 the text.
  Case 'typed-in-the-view' { param($d) $view = $word.ActiveWindow.View; $view.Type = 3; $view.SeekView = 9; $word.Selection.TypeText('typed'); $view.SeekView = 0 }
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
      $h = $d.Sections.Item(2).Headers.Item(1); $h.LinkToPrevious = $false; $h.Range.Text = '' }
    $path = Join-Path $folder "second-without-header-$kind.docx"
    if (Test-Path $path) { $again = $word.Documents.Open($path, $false, $true); $h = $again.Sections.Item(2).Headers.Item(1); "read again: linked $($h.LinkToPrevious), text '$($h.Range.Text)'"; $again.Close(0) }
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
  Case 'date-dialog' { param($d) $view = $word.ActiveWindow.View; $view.Type = 3; $view.SeekView = 10; $word.Selection.InsertDateTime('dddd, d MMMM yyyy', $true); $word.Selection.TypeParagraph()
    $word.Selection.InsertDateTime('HH:mm', $false); $view.SeekView = 0 }
  Case 'page-number-gallery' { param($d) $word.Templates.LoadBuildingBlocks()
    foreach ($t in $word.Templates) { if ($t.Name -like 'Built-In*') { $t.BuildingBlockEntries.Item('Plain Number 2').Insert($d.Sections.Item(1).Footers.Item(1).Range, $true) | Out-Null; 'put in'; break } } }
} finally { $word.Quit(0) }

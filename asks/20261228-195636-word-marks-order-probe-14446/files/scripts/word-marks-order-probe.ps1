# A pair of marks whose end would come before its start: does Word open such a file, what does it save; and what it writes itself when a range goes that holds the start in a table's cell
# and stops right before (or after) the end in the paragraph behind the table. Bookmark, tracked move, tracked custom XML, permission. (Range.Delete, Selection.TypeText: the API, not real key presses.)
#   scripts/ask-word.sh scripts/word-marks-order-probe.ps1 --limit 10
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$dir = Join-Path (Get-Location) 'marks'; [void](New-Item -ItemType Directory -Force $dir); $script:n = 0
function New-File([string]$body) {
  $script:n++; $path = Join-Path $dir "f$($script:n).docx"
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  $parts = [ordered]@{
    '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'
    '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    'word/_rels/document.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'
    'word/comments.xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + $(if ($body -match 'commentReference') { '<w:comment w:id="3" w:author="a" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>said</w:t></w:r></w:p></w:comment>' }) + '</w:comments>'
    'word/document.xml' = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>$body<w:sectPr/></w:body></w:document>" }
  foreach ($k in $parts.Keys) { $w = New-Object IO.StreamWriter ($zip.CreateEntry($k).Open()); $w.Write($parts[$k]); $w.Close() }
  $zip.Dispose(); $path
}
function Saved($d) {
  $script:n++; $out = Join-Path $dir "s$($script:n).docx"; $d.SaveAs2($out, 16); $d.Close(0)
  $zip = [IO.Compression.ZipFile]::OpenRead($out); $r = New-Object IO.StreamReader ($zip.GetEntry('word/document.xml').Open()); $xml = $r.ReadToEnd(); $r.Close(); $zip.Dispose()
  $x = $xml -replace '(?s)^.*<w:body>', '' -replace '(?s)<w:sectPr.*$', ''
  # the marks, the cells and the text alone
  (([regex]::Matches($x, '<w:(tc|p|sdt|sdtContent|ins|del|moveFrom|moveTo)(?=[ >])[^>]*>|</w:(tc|sdt|sdtContent|ins|del|moveFrom|moveTo)>|<w:(moveFromRange|moveToRange|customXml\w*Range|bookmark|commentRange|commentReference|perm)\w*[^>]*>|<w:(t|delText)[ >][^<]*') | ForEach-Object { $_.Value -replace ' w:(rsid\w*|date|author|space|colFirst|colLast|displacedByCustomXml)="[^"]*"', '' -replace ' (w14|xml):\w+="[^"]*"', '' -replace 'w:', '' }) -join ' ')
}
function Cells([string[]]$cells) { '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' + ('<w:gridCol w:w="2000"/>' * $cells.Count) + '</w:tblGrid><w:tr>' + (-join ($cells | ForEach-Object { "<w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr><w:p>$_</w:p></w:tc>" })) + '</w:tr></w:tbl>' }
function Run([string]$t) { "<w:r><w:t>$t</w:t></w:r>" }
try {
  "Word $($word.Version) $($word.Build)"
  $by = 'w:author="a" w:date="2026-01-01T00:00:00Z"'
  $gone = "<w:moveFrom w:id=`"12`" $by>$(Run 'moved')</w:moveFrom>"
  $moveTo = "<w:p><w:moveToRangeStart w:id=`"21`" $by w:name=`"move1`"/><w:moveTo w:id=`"22`" $by>$(Run 'moved')</w:moveTo><w:moveToRangeEnd w:id=`"21`"/></w:p>"
  $pairs = [ordered]@{
    'bookmark' = @('<w:bookmarkStart w:id="1" w:name="mark"/>', '<w:bookmarkEnd w:id="1"/>', (Run 'held'), '')
    'permission' = @('<w:permStart w:id="2" w:edGrp="everyone"/>', '<w:permEnd w:id="2"/>', (Run 'held'), '')
    'comment' = @('<w:commentRangeStart w:id="3"/>', '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>', (Run 'held'), '')
    'moveFrom' = @("<w:moveFromRangeStart w:id=`"11`" $by w:name=`"move1`"/>", '<w:moveFromRangeEnd w:id="11"/>', $gone, $moveTo)
    'customXmlIns' = @("<w:customXmlInsRangeStart w:id=`"31`" $by/>", '<w:customXmlInsRangeEnd w:id="31"/>', (Run 'held'), '') }
  function Tell($d) { "comments $($d.Comments.Count), revisions $($d.Revisions.Count), bookmarks $(@($d.Bookmarks | ForEach-Object { "$($_.Name) $($_.Start)-$($_.End)" }) -join ',') :: $(Saved $d)" }
  '== the end before the start, opened and saved'
  foreach ($k in $pairs.Keys) { $s, $e, $held, $more = $pairs[$k]
    $files = [ordered]@{
      'side by side in one paragraph' = "<w:p>$(Run 'xx')$e$s$held$(Run 'yy')</w:p>$more<w:p/>"
      'text between them' = "<w:p>$(Run 'xx')$e$held$s$(Run 'yy')</w:p>$more<w:p/>"
      'the end in the paragraph before' = "<w:p>$(Run 'xx')$e</w:p><w:p>$s$held$(Run 'yy')</w:p>$more<w:p/>" }
    foreach ($f in $files.Keys) { try { $d = $word.Documents.Open((New-File $files[$f]), $false, $false, $false); "$k, $f :: $(Tell $d)" } catch { "$k, $f :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } } }
  '== what Word leaves itself: x[x, the table with the start, ]yy with the end at its start or after its first letter; and the other way round'
  foreach ($k in $pairs.Keys) { $s, $e, $held, $more = $pairs[$k]
    $files = [ordered]@{
      'start in the cell, end at yy' = @(("<w:p>$(Run 'xx')</w:p>" + (Cells @("$s$held", (Run 'b'))) + "<w:p>$e$(Run 'yy')</w:p>$more<w:p/>"), 'yy', 0)
      'start in the cell, end after y, up to yy' = @(("<w:p>$(Run 'xx')</w:p>" + (Cells @("$s$held", (Run 'b'))) + "<w:p>$(Run 'y')$e$(Run 'y')</w:p>$more<w:p/>"), 'yy', 0)
      'start in the cell, end after y, up to it' = @(("<w:p>$(Run 'xx')</w:p>" + (Cells @("$s$held", (Run 'b'))) + "<w:p>$(Run 'y')$e$(Run 'y')</w:p>$more<w:p/>"), 'yy', 1)
      'start in a paragraph, end at yy' = @("<w:p>$(Run 'xx')</w:p><w:p>$s$held</w:p><w:p>$e$(Run 'yy')</w:p>$more<w:p/>", 'yy', 0)
'nothing goes' = @("<w:p>$(Run 'xx')</w:p><w:p>$s$held$e$(Run 'yy')</w:p>$more<w:p/>", $null, 0)
      'from the table''s start: start in the cell, end after y' = @(((Cells @("$s$held", (Run 'b'))) + "<w:p>$(Run 'y')$e$(Run 'y')</w:p>$more<w:p/>"), 'yy', 0)
      'whole in the cell' = @(("<w:p>$(Run 'xx')</w:p>" + (Cells @("$s$held$e", (Run 'b'))) + "<w:p>$(Run 'yy')</w:p>$more<w:p/>"), 'yy', 0)
      'end between two paragraphs, joined' = @("<w:p>$s$(Run 'xx')</w:p>$(if ($k -eq 'comment') { '<w:commentRangeEnd w:id="3"/>' } else { $e })<w:p>$(if ($k -eq 'comment') { '<w:r><w:commentReference w:id="3"/></w:r>' })$(Run 'yy')</w:p>$more<w:p/>", 'yy', 0)
      'end before a table that goes' = @("<w:p>$s$(Run 'xx')</w:p>$(if ($k -eq 'comment') { '<w:commentRangeEnd w:id="3"/>' } else { $e })$(Cells @((Run 'a'), (Run 'b')))<w:p>$(if ($k -eq 'comment') { '<w:r><w:commentReference w:id="3"/></w:r>' })$(Run 'yy')</w:p>$more<w:p/>", 'yy', 1)
      'end before a control that goes' = @("<w:p>$s$(Run 'xx')</w:p>$(if ($k -eq 'comment') { '<w:commentRangeEnd w:id="3"/>' } else { $e })<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p>$(Run 'control')</w:p></w:sdtContent></w:sdt><w:p>$(if ($k -eq 'comment') { '<w:r><w:commentReference w:id="3"/></w:r>' })$(Run 'yy')</w:p>$more<w:p/>", 'yy', 1)
      'start at x, end in the cell' = @(("<w:p>$(Run 'x')$s$(Run 'x')</w:p>" + (Cells @("$held$e", (Run 'b'))) + "<w:p>$(Run 'yy')</w:p>$more<w:p/>"), 'yy', 0) }
    foreach ($f in $files.Keys) { foreach ($how in 'Delete', 'TypeText') { try {
      $d = $word.Documents.Open((New-File $files[$f][0]), $false, $false, $false); $d.TrackRevisions = $false; $d.Activate()
      if ($null -eq $files[$f][1]) { if ($how -eq 'Delete') { "$k, $f :: $(Tell $d)" } else { $d.Close(0) }; continue }
      $find = $d.Content; $a = if ($find.Find.Execute('xx')) { $find.Start + 1 } else { 0 }; $find = $d.Content; [void]$find.Find.Execute($files[$f][1]); $z = $find.Start + $files[$f][2]
      $r = $d.Range($a, $z); if ($how -eq 'Delete') { [void]$r.Delete() } else { $r.Select(); $word.Selection.TypeText('Q') }
      "$k, $f, $how :: $(Tell $d)" } catch { "$k, $f, $how :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } } } }
} finally { $word.Quit(0) }

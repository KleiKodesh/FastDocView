# 1. A header row with a cell merged down into the body: the HTML Word copies of it, and what Word makes of HTML whose thead holds a rowspan past its end.
# 2. Half a range mark (moveFromRangeStart, moveToRangeStart, customXmlInsRangeStart without its end, and the other way round): does Word open such a file, what does it save; and
#    what it leaves itself when the cell with one half is emptied or typed over (Selection.Delete, TypeText: the API, not real key presses).
#   scripts/ask-word.sh scripts/word-cells-marks-probe.ps1 --limit 15
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$dir = Join-Path (Get-Location) 'marks'; [void](New-Item -ItemType Directory -Force $dir); $script:n = 0
function New-File([string]$body) {
  $script:n++; $path = Join-Path $dir "f$($script:n).docx"
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  $parts = [ordered]@{
    '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    'word/document.xml' = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>$body<w:sectPr/></w:body></w:document>" }
  foreach ($k in $parts.Keys) { $w = New-Object IO.StreamWriter ($zip.CreateEntry($k).Open()); $w.Write($parts[$k]); $w.Close() }
  $zip.Dispose(); $path
}
function Saved($d) {
  $script:n++; $out = Join-Path $dir "s$($script:n).docx"; $d.SaveAs2($out, 16); $d.Close(0)
  $zip = [IO.Compression.ZipFile]::OpenRead($out); $r = New-Object IO.StreamReader ($zip.GetEntry('word/document.xml').Open()); $xml = $r.ReadToEnd(); $r.Close(); $zip.Dispose()
  $x = $xml -replace '(?s)^.*<w:body>', '' -replace '(?s)<w:sectPr.*$', ''
  # the marks, the cells and the text alone
  (([regex]::Matches($x, '<w:(tc|p|sdt|sdtContent|ins|del|moveFrom|moveTo)(?=[ >])[^>]*>|</w:(tc|sdt|sdtContent|ins|del|moveFrom|moveTo)>|<w:(moveFromRange|moveToRange|customXml\w*Range|bookmark|commentRange|perm)\w*[^>]*>|<w:(t|delText)[ >][^<]*') | ForEach-Object { $_.Value -replace ' w:(rsid\w*|date|author|space|colFirst|colLast|displacedByCustomXml)="[^"]*"', '' -replace ' (w14|xml):\w+="[^"]*"', '' -replace 'w:', '' }) -join ' ')
}
function Cells([string[]]$cells) { '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' + ('<w:gridCol w:w="2000"/>' * $cells.Count) + '</w:tblGrid><w:tr>' + (-join ($cells | ForEach-Object { "<w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr><w:p>$_</w:p></w:tc>" })) + '</w:tr></w:tbl>' }
function Run([string]$t) { "<w:r><w:t>$t</w:t></w:r>" }
try {
  "Word $($word.Version) $($word.Build)"
  '== 1. the HTML Word copies'
  function Merged([int]$headers, [int]$from, [int]$down) {
    $rows = foreach ($r in 1..3) { '<w:tr>' + $(if ($r -le $headers) { '<w:trPr><w:tblHeader/></w:trPr>' }) + (-join (1..3 | ForEach-Object {
      $merge = if ($_ -eq 1 -and $r -eq $from) { '<w:vMerge w:val="restart"/>' } elseif ($_ -eq 1 -and $r -gt $from -and $r -lt $from + $down) { '<w:vMerge/>' } else { '' }
      "<w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/>$merge</w:tcPr><w:p>$(Run "r$r$_")</w:p></w:tc>" })) + '</w:tr>' }
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' + (-join $rows) + '</w:tbl><w:p/>' }
  foreach ($c in @(1, 1, 2), @(1, 1, 3), @(2, 1, 2), @(2, 2, 2), @(1, 2, 2), @(0, 1, 2)) {
    $d = $word.Documents.Open((New-File (Merged $c[0] $c[1] $c[2]))); $d.Tables(1).Range.Copy()
    $html = [Windows.Forms.Clipboard]::GetText([Windows.Forms.TextDataFormat]::Html); $d.Close(0)
    $t = [regex]::Match($html, '(?s)<table.*</table>').Value
    "header rows $($c[0]), merged from row $($c[1]) over $($c[2]) :: " + (([regex]::Matches($t, '(?s)</?(thead|tbody|tr|td|th)(?=[ >\r\n])[^>]*>|r\d\d') | ForEach-Object { $_.Value -replace '\s+', ' ' -replace " style='[^']*'", '' -replace ' (width|valign|class)=\S+?(?=[ >])', '' }) -join '')
  }
  '== HTML with a thead whose cell goes on into the body, pasted'
  function Html([string]$fragment) {
    $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:0000000137`r`nEndFragment:{1:D10}`r`n"; $before = '<html><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
    $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length)
    $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true) }
  foreach ($one in '<thead><tr><td rowspan=2>H1</td><td>H2</td><td>H3</td></tr></thead><tr><td>b2</td><td>b3</td></tr><tr><td>c1</td><td>c2</td><td>c3</td></tr>',
      '<tr><td rowspan=2>H1</td><td>H2</td><td>H3</td></tr><tr><td>b2</td><td>b3</td></tr><tr><td>c1</td><td>c2</td><td>c3</td></tr>',
      '<thead><tr style="mso-yfti-irow:0"><td rowspan=2>H1</td><td>H2</td><td>H3</td></tr></thead><tr><td>b2</td><td>b3</td></tr><tr><td>c1</td><td>c2</td><td>c3</td></tr>') {
    $d = $word.Documents.Add(); Html "<table>$one</table>"; $word.Selection.Paste()
    $x = New-Object Xml.XmlDocument; $x.LoadXml($d.Content.WordOpenXML); $d.Close(0)
    "$one :: " + (@($x.SelectNodes("//*[local-name()='tr']") | ForEach-Object { $(if ($_.SelectSingleNode("*/*[local-name()='tblHeader']")) { '[header]' }) + (@($_.SelectNodes("*[local-name()='tc']") | ForEach-Object { $m = $_.SelectSingleNode("*/*[local-name()='vMerge']"); $(if ($m) { "<$($m.GetAttribute('val', $m.NamespaceURI))>" }) + $_.InnerText }) -join '|') }) -join ' / ')
  }
  '== 2. half marks: opened and saved'
  $by = 'w:author="a" w:date="2026-01-01T00:00:00Z"'
  $moveTo = "<w:p><w:moveToRangeStart w:id=`"21`" $by w:name=`"move1`"/><w:moveTo w:id=`"22`" $by>$(Run 'moved')</w:moveTo><w:moveToRangeEnd w:id=`"21`"/></w:p>"
  $gone = "<w:moveFrom w:id=`"12`" $by>$(Run 'moved')</w:moveFrom>"
  $from = "<w:moveFromRangeStart w:id=`"11`" $by w:name=`"move1`"/>"; $fromEnd = '<w:moveFromRangeEnd w:id="11"/>'
  $ins = "<w:customXmlInsRangeStart w:id=`"31`" $by/>"; $insEnd = '<w:customXmlInsRangeEnd w:id="31"/>'
  $sdt = "<w:sdt><w:sdtPr><w:id w:val=`"77`"/></w:sdtPr><w:sdtContent>$(Run 'held')</w:sdtContent></w:sdt>"
  $files = [ordered]@{
    'move, both halves, in two cells' = (Cells @("$from$gone", "$(Run 'b')$fromEnd", (Run 'c'))) + $moveTo
    'move, start alone' = (Cells @("$from$gone", (Run 'b'), (Run 'c'))) + $moveTo
    'move, end alone' = (Cells @((Run 'a'), "$(Run 'b')$fromEnd", (Run 'c'))) + $moveTo
    'move, end alone, nothing moved to' = (Cells @((Run 'a'), "$(Run 'b')$fromEnd", (Run 'c'))) + "<w:p>$(Run 'z')</w:p>"
    'moveTo, both halves, in two cells' = "<w:p>$from$gone$fromEnd</w:p>" + (Cells @("<w:moveToRangeStart w:id=`"21`" $by w:name=`"move1`"/><w:moveTo w:id=`"22`" $by>$(Run 'moved')</w:moveTo>", "$(Run 'b')<w:moveToRangeEnd w:id=`"21`"/>", (Run 'c'))) + '<w:p/>'
    'moveTo, end alone' = "<w:p>$from$gone$fromEnd</w:p>" + (Cells @((Run 'a'), "$(Run 'b')<w:moveToRangeEnd w:id=`"21`"/>", (Run 'c'))) + '<w:p/>'
    'customXmlIns around a control, one cell' = (Cells @("$(Run 'a')$ins$sdt$insEnd", (Run 'b'), (Run 'c'))) + '<w:p/>'
    'customXmlIns, both halves, in two cells' = (Cells @("$(Run 'a')$ins$sdt", "$(Run 'b')$insEnd", (Run 'c'))) + '<w:p/>'
    'customXmlIns, start alone' = (Cells @("$(Run 'a')$ins", (Run 'b'), (Run 'c'))) + '<w:p/>'
    'customXmlIns, end alone' = (Cells @((Run 'a'), "$(Run 'b')$insEnd", (Run 'c'))) + '<w:p/>' }
  foreach ($k in $files.Keys) { try { $d = $word.Documents.Open((New-File $files[$k]), $false, $false, $false); "$k :: revisions $($d.Revisions.Count) :: $(Saved $d)" } catch { "$k :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } }
  '== what Word leaves itself'
  foreach ($k in 'move, both halves, in two cells', 'moveTo, both halves, in two cells', 'customXmlIns around a control, one cell', 'customXmlIns, both halves, in two cells') {
    foreach ($cells in @(1, 1), @(2, 2), @(1, 2), @(2, 3)) { foreach ($how in 'Delete', 'TypeText') { try {
      $d = $word.Documents.Open((New-File $files[$k]), $false, $false, $false); $d.TrackRevisions = $false; $d.Activate(); $t = $d.Tables(1)
      $d.Range($t.Cell(1, $cells[0]).Range.Start, $t.Cell(1, $cells[1]).Range.End).Select()
      if ($how -eq 'Delete') { [void]$word.Selection.Delete() } else { $word.Selection.TypeText('Q') }
      "$k, cells $($cells -join '-'), $how :: $(Saved $d)" } catch { "$k, cells $($cells -join '-'), $how :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } } } }
  '== both halves in what goes'
  $moved = [ordered]@{
    'move in one cell' = (Cells @("$from$gone$fromEnd", (Run 'b'), (Run 'c'))) + $moveTo
    'moved to one cell' = "<w:p>$from$gone$fromEnd</w:p>" + (Cells @("<w:moveToRangeStart w:id=`"21`" $by w:name=`"move1`"/><w:moveTo w:id=`"22`" $by>$(Run 'moved')</w:moveTo><w:moveToRangeEnd w:id=`"21`"/>", (Run 'b'), (Run 'c'))) + '<w:p/>' }
  foreach ($k in $moved.Keys) { foreach ($cells in @(1, 1), @(1, 2)) { foreach ($how in 'Delete', 'TypeText') { try {
    $d = $word.Documents.Open((New-File $moved[$k]), $false, $false, $false); $d.TrackRevisions = $false; $d.Activate(); $t = $d.Tables(1)
    $d.Range($t.Cell(1, $cells[0]).Range.Start, $t.Cell(1, $cells[1]).Range.End).Select()
    if ($how -eq 'Delete') { [void]$word.Selection.Delete() } else { $word.Selection.TypeText('Q') }
    "$k, cells $($cells -join '-'), $how :: $(Saved $d)" } catch { "$k :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } } } }
  # paragraphs of the text: x | the half in it | y; those from x's middle to y's middle go
  $half = [ordered]@{
    'the start and the text go, the end stays' = "<w:p>$(Run 'xx')</w:p><w:p>$from$gone</w:p><w:p>$(Run 'yy')</w:p><w:p>$(Run 'zz')$fromEnd</w:p>$moveTo"
    'both go' = "<w:p>$(Run 'xx')</w:p><w:p>$from$gone$fromEnd</w:p><w:p>$(Run 'yy')</w:p><w:p>$(Run 'zz')</w:p>$moveTo"
    'the end goes' = "<w:p>$from$gone</w:p><w:p>$(Run 'xx')</w:p><w:p>$(Run 'q')$fromEnd</w:p><w:p>$(Run 'yy')</w:p>$moveTo" }
  foreach ($k in $half.Keys) { try { $d = $word.Documents.Open((New-File $half[$k]), $false, $false, $false); $d.TrackRevisions = $false; $d.Activate()
    $f = $d.Content.Text; $a = $f.IndexOf('xx') + 1; $z = $f.IndexOf('yy') + 1; $r = $d.Range($a, $z); [void]$r.Delete(); "text, $k :: $(Saved $d)" } catch { "text, $k :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } }
} finally { $word.Quit(0) }

# A whole table pasted into the body in Word: where it goes (a paragraph's start, middle, end, an empty one, over text, beside another table), where the caret stands,
# what of its look is kept, and the HTML Word puts on the clipboard for a table with widths, borders, shading, heights and margins of its own.
#   scripts/ask-word.sh scripts/word-paste-table-probe.ps1 --limit 15
# Through the API (Selection.Copy, Selection.Paste): not real key presses.
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function BodyOf($doc) {
  $xml = New-Object Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($doc.Content.WordOpenXML)
  $names = New-Object Xml.XmlNamespaceManager $xml.NameTable; $names.AddNamespace('w', $w)
  , @($xml.SelectSingleNode('//w:body', $names), $names)
}
function Order($doc) {
  $body, $names = BodyOf $doc
  $parts = foreach ($one in $body.ChildNodes) {
    if ($one.LocalName -eq 'p') { "P($($one.InnerText))$(if ($one.SelectSingleNode('w:pPr/w:jc', $names)) { '[jc]' })$(if ($one.SelectSingleNode('w:pPr/w:pageBreakBefore', $names)) { '[pb]' })" }
    elseif ($one.LocalName -eq 'tbl') { 'T(' + (($one.SelectNodes('w:tr', $names) | ForEach-Object { ($_.SelectNodes('w:tc', $names) | ForEach-Object { $_.InnerText }) -join '|' }) -join '/') + ')' }
  }
  $parts -join ' '
}
function TableXml($doc, $n) { $body, $names = BodyOf $doc; $one = $body.SelectNodes('w:tbl', $names)[$n]; if ($one) { ($one.OuterXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w:rsid\w*="[^"]*"', '' -replace ' w14:\w+="[^"]*"', '') } else { 'none' } }
$t2 = { param($doc, $range) $t = $doc.Tables.Add($range, 2, 2); $t.Cell(1, 1).Range.Text = 'a'; $t.Cell(1, 2).Range.Text = 'b'; $t.Cell(2, 1).Range.Text = 'c'; $t.Cell(2, 2).Range.Text = 'd'; $t }
$source = $word.Documents.Add(); $source.Content.Text = "s`r`re"
$table = & $t2 $source $source.Paragraphs(2).Range
function Target([string]$text) { $script:d = $word.Documents.Add(); $script:d.Content.Text = $text; $script:d.Paragraphs(2).Alignment = 1 }
function Caret { $s = $word.Selection; "caret $($s.Start)-$($s.End) inTable=$($s.Information(12)) para='$($s.Paragraphs(1).Range.Text -replace '[\r\a]','')' at $($s.Start - $s.Paragraphs(1).Range.Start)" }
function Paste-At([string]$name, [int]$from, [int]$to) {
  try {
    $script:d.Activate(); $word.Selection.SetRange($from, $to); $before = Order $script:d
    $word.Selection.Paste()
    "$name :: $(Order $script:d) :: $(Caret)"
    [void]$script:d.Undo(1); $after = Order $script:d
    "    undone $(if ($after -eq $before) { 'to the same' } else { "to $after" }) :: $(Caret)"
  } catch { "$name :: ERROR $($_.Exception.Message)" }
}
try {
  "Word $($word.Version) $($word.Build)"
  "== places (paragraphs x, abcd (centred), yyyyyyyy, zz)"
  foreach ($c in @('start', 2, 2), @('middle', 4, 4), @('end', 6, 6), @('over bc', 3, 5), @('over all of it', 2, 6), @('over it with its mark', 2, 7), @('over bcd and yyyy', 3, 11)) {
    Target "x`rabcd`ryyyyyyyy`rzz"; $source.Activate(); $table.Range.Copy(); Paste-At $c[0] $c[1] $c[2]; $script:d.Close(0)
  }
  Target "x`r`ry"; $source.Activate(); $table.Range.Copy(); Paste-At 'empty' 2 2; $script:d.Close(0)
  Target "x`rabcd"; $table.Range.Copy(); Paste-At 'end of the last paragraph' 6 6; $script:d.Close(0)
  $script:d = $word.Documents.Add(); $table.Range.Copy(); Paste-At 'empty document' 0 0; $script:d.Close(0)
  "== beside a table"
  function Beside([scriptblock]$at, [string]$name, [string]$text, [int]$tableAt) {
    Target $text; [void](& $t2 $script:d $script:d.Paragraphs($tableAt).Range); $script:d.Tables(1).Cell(1, 1).Range.Text = '1'
    $place = & $at; $table.Range.Copy(); Paste-At $name $place $place
    $script:d.Activate(); $word.Selection.SetRange($place, $place); $word.Selection.Paste(); "    tables: $($script:d.Tables.Count)"; $script:d.Close(0)
  }
  Beside { $script:d.Tables(1).Range.End } 'start of the paragraph after a table' "x`r`rabcd`ry" 2
  Beside { $script:d.Tables(1).Range.End } 'the empty paragraph after a table' "x`r`r`ry" 2
  Beside { $script:d.Tables(1).Range.Start - 1 } 'end of the paragraph before a table' "x`rabcd`r`ry" 3
  "== twice in an empty paragraph"
  Target "x`r`ry"; $table.Range.Copy(); $script:d.Activate(); $word.Selection.SetRange(2, 2); $word.Selection.Paste(); $word.Selection.Paste(); "$(Order $script:d) :: tables $($script:d.Tables.Count) :: $(Caret)"; $script:d.Close(0)
  "== a paragraph with a page break before, at its start"
  Target "x`rabcd`ry"; $script:d.Paragraphs(2).PageBreakBefore = -1; $table.Range.Copy(); Paste-At 'page break before' 2 2; $script:d.Close(0)
  "== table and text"
  $source.Activate(); $source.Range(0, $source.Content.End - 1).Copy(); Target "x`rabcd`ry"; Paste-At 's T e in the middle' 4 4; $script:d.Close(0)
  $source.Activate(); $source.Range($table.Range.Start, $source.Content.End - 1).Copy(); Target "x`rabcd`ry"; Paste-At 'T e in the middle' 4 4; $script:d.Close(0)
  "== cut and pasted back"
  Target "x`r`ry"; [void](& $t2 $script:d $script:d.Paragraphs(2).Range); $script:d.Tables(1).Range.Select(); $word.Selection.Cut(); "cut: $(Order $script:d) :: $(Caret)"; $word.Selection.Paste(); "back: $(Order $script:d) :: $(Caret)"; $script:d.Close(0)
  "== its look"
  $rich = $word.Documents.Add(); $rich.Content.Text = "s`r`re"
  $r = $rich.Tables.Add($rich.Paragraphs(2).Range, 3, 3, 1, 0); $r.Style = 'Grid Table 4 - Accent 1'
  $r.Rows.Alignment = 1; $r.Columns(1).Width = 60; $r.Columns(2).Width = 100; $r.Columns(3).Width = 140
  foreach ($i in 1..3) { foreach ($j in 1..3) { $r.Cell($i, $j).Range.Text = "$i$j" } }
  $r.Rows(1).HeadingFormat = -1; $r.Rows(2).HeightRule = 2; $r.Rows(2).Height = 40; $r.Rows(3).HeightRule = 1; $r.Rows(3).Height = 30; $r.Rows(3).AllowBreakAcrossPages = 0
  $c = $r.Cell(2, 2); $c.Shading.BackgroundPatternColor = 0x00FF00; $c.VerticalAlignment = 1; $c.Borders(-1).LineStyle = 7; $c.Borders(-1).LineWidth = 12; $c.Borders(-1).Color = 255; $c.LeftPadding = 12; $c.TopPadding = 6
  $r.Cell(2, 3).Range.Orientation = 2; $r.Cell(3, 1).Merge($r.Cell(3, 2))
  "source: $(TableXml $rich 0)"
  $r.Range.Copy()
  $html = [Windows.Forms.Clipboard]::GetData('HTML Format'); if ($html -is [IO.Stream]) { $html = (New-Object IO.StreamReader $html).ReadToEnd() }
  "html: $(($html.Substring($html.IndexOf('<!--StartFragment-->'))) -replace '\s+', ' ')"
  "html styles: $(([regex]::Matches($html, 'table\.[^{]*\{[^}]*\}') | ForEach-Object { $_.Value -replace '\s+', ' ' }) -join ' ')"
  Target "x`r`ry"; $word.Selection.SetRange(2, 2); $word.Selection.Paste(); "pasted: $(TableXml $script:d 0)"; $script:d.Close(0)
  # the same from its HTML alone
  $data = New-Object Windows.Forms.DataObject; $bytes = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); if ($bytes -is [string]) { $bytes = New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($bytes)) }
  $data.SetData('HTML Format', $bytes); [Windows.Forms.Clipboard]::SetDataObject($data, $true, 10, 200)
  Target "x`r`ry"; $script:d.Activate(); $word.Selection.SetRange(2, 2); $word.Selection.PasteAndFormat(16); "from html: $(Order $script:d) :: $(TableXml $script:d 0)"; $script:d.Close(0)
  # right to left, an indent
  $r.TableDirection = 0; $r.Rows.Alignment = 0; $r.Rows.LeftIndent = 30; $r.Range.Copy()
  $html = [Windows.Forms.Clipboard]::GetData('HTML Format'); if ($html -is [IO.Stream]) { $html = (New-Object IO.StreamReader $html).ReadToEnd() }
  "right to left source: $((TableXml $rich 0).Substring(0, 700))"
  $at = $html.IndexOf('<table', $html.IndexOf('<!--StartFragment-->')); "right to left html: $(($html.Substring($at, 900)) -replace '\s+', ' ')"
} catch { "STOPPED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $failed = $true
} finally { try { foreach ($one in @($word.Documents)) { $one.Close(0) } } catch { }; try { $word.Quit(0) } catch { } }
if ($failed) { exit 1 }

$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0
$script:n = 0
function Body($doc) {
  $script:n++; $f = Join-Path $out "p$($script:n).docx"
  $doc.SaveAs2($f, 16); $doc.Close(0)
  $z = [IO.Compression.ZipFile]::OpenRead($f)
  try { $r = New-Object IO.StreamReader($z.GetEntry('word/document.xml').Open()); $x = $r.ReadToEnd() } finally { $z.Dispose() }
  $x = $x -replace '^.*?<w:body>', '' -replace '</w:body>.*$', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  "    $x"
}
function NewDoc { $d = $word.Documents.Add(); $d.Content.Text = "first one`rsecond two`rthird three"; $d }
function Case($name, [scriptblock]$body) { "=== $name"; try { & $body } catch { "FAIL $($_.Exception.Message)" } }
$types = @{ 7 = 'page'; 8 = 'column'; 2 = 'nextPage'; 3 = 'continuous'; 4 = 'even'; 5 = 'odd' }
foreach ($t in 7, 8, 2, 3, 4, 5) { Case "break $($types[$t]) mid paragraph 2" { $d = NewDoc; $s = $d.Paragraphs(2).Range.Start + 6; $d.Range($s, $s).Select(); $word.Selection.InsertBreak($t); Body $d } }
foreach ($t in 7, 8, 2) { Case "break $($types[$t]) start of paragraph 2" { $d = NewDoc; $s = $d.Paragraphs(2).Range.Start; $d.Range($s, $s).Select(); $word.Selection.InsertBreak($t); Body $d } }
foreach ($t in 7, 2) { Case "break $($types[$t]) end of paragraph 2" { $d = NewDoc; $s = $d.Paragraphs(2).Range.End - 1; $d.Range($s, $s).Select(); $word.Selection.InsertBreak($t); Body $d } }
Case 'nextPage over a selection (second)' { $d = NewDoc; $s = $d.Paragraphs(2).Range.Start; $d.Range($s, $s + 6).Select(); $word.Selection.InsertBreak(2); Body $d }
Case 'nextPage in a document with header, first page, start 3, footnote, rtl, vAlign, even type' {
  $d = NewDoc; $sec = $d.Sections(1)
  $sec.Headers(1).Range.Text = 'header text'; $sec.PageSetup.DifferentFirstPageHeaderFooter = -1; $sec.Headers(2).Range.Text = 'first header'
  $sec.Footers(1).PageNumbers.RestartNumberingAtSection = $true; $sec.Footers(1).PageNumbers.StartingNumber = 3
  $sec.PageSetup.VerticalAlignment = 1; $sec.PageSetup.SectionStart = 3; $sec.PageSetup.SectionDirection = 0
  $d.Footnotes.NumberStyle = 1; $d.Footnotes.NumberingRule = 1
  $s = $d.Paragraphs(2).Range.Start + 6; $d.Range($s, $s).Select(); $word.Selection.InsertBreak(2); Body $d }
Case 'nextPage then continuous in section 1 again' { $d = NewDoc; $s = $d.Paragraphs(3).Range.Start + 6; $d.Range($s, $s).Select(); $word.Selection.InsertBreak(4); $s = $d.Paragraphs(1).Range.Start + 6; $d.Range($s, $s).Select(); $word.Selection.InsertBreak(3); Body $d }
function Sect($d) { $x = (Body $d); [regex]::Matches($x, '<w:sectPr.*?</w:sectPr>') | ForEach-Object { "    $($_.Value)" } }
Case 'orientation: margins T .8 B .6 L 1 R 1.25 gutter .3 header .4 footer .5 -> landscape' { $d = NewDoc; $p = $d.PageSetup; $p.TopMargin = 57.6; $p.BottomMargin = 43.2; $p.LeftMargin = 72; $p.RightMargin = 90; $p.Gutter = 21.6; $p.HeaderDistance = 28.8; $p.FooterDistance = 36; $p.Orientation = 1; Sect $d }
Case 'orientation: the same, landscape and back' { $d = NewDoc; $p = $d.PageSetup; $p.TopMargin = 57.6; $p.BottomMargin = 43.2; $p.LeftMargin = 72; $p.RightMargin = 90; $p.Gutter = 21.6; $p.Orientation = 1; $p.Orientation = 0; Sect $d }
Case 'orientation: rtl section -> landscape' { $d = NewDoc; $p = $d.PageSetup; $p.SectionDirection = 0; $p.TopMargin = 57.6; $p.BottomMargin = 43.2; $p.LeftMargin = 72; $p.RightMargin = 90; $p.Orientation = 1; Sect $d }
foreach ($k in 2, 4, 5, 3, 6, 7, 8, 9, 10, 11, 12, 23, 20, 25, 26) { Case "paper size enum $k" { $d = NewDoc; $d.PageSetup.PaperSize = $k; Sect $d } }
Case 'paper size A5 on a landscape page' { $d = NewDoc; $d.PageSetup.Orientation = 1; $d.PageSetup.PaperSize = 9; Sect $d }
foreach ($c in 2, 3) { Case "columns $c" { $d = NewDoc; $d.PageSetup.TextColumns.SetCount($c); Sect $d } }
Case 'columns 2 with a line, then 1' { $d = NewDoc; $d.PageSetup.TextColumns.SetCount(2); $d.PageSetup.TextColumns.LineBetween = -1; $d.PageSetup.TextColumns.SetCount(1); Sect $d }
Case 'columns 2 with line; unequal 1.83 / 4.17' { $d = NewDoc; $c = $d.PageSetup.TextColumns; $c.SetCount(2); $c.LineBetween = -1; $c.EvenlySpaced = 0; $c.Item(1).Width = 132; $c.Item(1).SpaceAfter = 36; Sect $d }
Case 'margins changed under unequal columns' { $d = NewDoc; $c = $d.PageSetup.TextColumns; $c.SetCount(2); $c.EvenlySpaced = 0; $c.Item(1).Width = 132; $c.Item(1).SpaceAfter = 36; $d.PageSetup.LeftMargin = 36; $d.PageSetup.RightMargin = 36; Sect $d }
foreach ($dir in 1, 0) { Case "unequal columns (first 132 pt) drawn in direction $dir (1 ltr, 0 rtl): x of the first and second column" {
  $d = NewDoc; $d.PageSetup.SectionDirection = $dir; $c = $d.PageSetup.TextColumns; $c.SetCount(2); $c.EvenlySpaced = 0; $c.Item(1).Width = 132; $c.Item(1).SpaceAfter = 36
  if ($dir -eq 0) { $d.Content.ParagraphFormat.ReadingOrder = 0 }
  $s = $d.Paragraphs(2).Range.Start; $d.Range($s, $s).InsertBreak(8)
  "    para 1 x $($d.Paragraphs(1).Range.Characters(1).Information(5)), after the column break x $($d.Paragraphs($d.Paragraphs.Count).Range.Characters(1).Information(5))"; Sect $d } }
Case 'section start / vertical alignment / mirror' { $d = NewDoc; $p = $d.PageSetup; $p.SectionStart = 0; $p.VerticalAlignment = 3; $p.MirrorMargins = -1; Sect $d }
Case 'section start new page written' { $d = NewDoc; $d.PageSetup.SectionStart = 2; Sect $d }
Case 'delete of the section break: the sectPr left' { $d = NewDoc; $s = $d.Paragraphs(2).Range.Start + 6; $d.Range($s, $s).Select(); $word.Selection.InsertBreak(3); $d.Sections(1).PageSetup.Orientation = 1; $e = $d.Sections(1).Range.End; [void]$d.Range($e - 1, $e).Delete(); Body $d }
$word.Quit(0)

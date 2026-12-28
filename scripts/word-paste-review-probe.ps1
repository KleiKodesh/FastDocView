# Tables and cells pasted in Word where something is in the way: more than 63 columns, a heading, a list, a page break or a second paragraph where the caret is, tracked text and
# locked content controls in the cells; and Delete and typing over the same cells.
#   scripts/ask-word.sh scripts/word-paste-review-probe.ps1 --limit 15
# Through the API (Selection.Copy, Paste, Delete, TypeText): not real key presses.
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$script:d = $null
function New-Doc([string]$text) { if ($script:d) { $script:d.Close(0) }; $script:d = $word.Documents.Add(); $script:d.Content.Text = $text; $script:d.Activate() }
function One($node, [string]$path) { $node.SelectSingleNode($path) }
# a paragraph: its style, list, page break, alignment, tracked parts and text
function Para($p) {
  $marks = foreach ($m in @('pStyle', 'numPr', 'pageBreakBefore', 'jc', 'keepNext', 'ind', 'spacing')) { $x = One $p "*[local-name()='pPr']/*[local-name()='$m']"; if ($x) { if ($m -in 'pStyle', 'jc') { $x.GetAttribute('val', $x.NamespaceURI) } else { $m } } }
  $text = foreach ($t in $p.SelectNodes(".//*[local-name()='t' or local-name()='delText']")) {
    $in = $t.SelectSingleNode("ancestor::*[local-name()='ins' or local-name()='del'][1]"); $c = $t.SelectSingleNode("ancestor::*[local-name()='sdt'][1]")
    "$(if ($c) { 'sdt:' })$(if ($in) { "<$($in.LocalName)>" })$($t.InnerText)" }
  "$(if ($marks) { "[$($marks -join ',')]" })$($text -join '+')"
}
function Cell($tc) { (@($tc.SelectNodes("*[local-name()='p' or local-name()='tbl' or local-name()='sdt']") | ForEach-Object { if ($_.LocalName -eq 'p') { Para $_ } elseif ($_.LocalName -eq 'sdt') { 'SDT(' + (($_.SelectNodes(".//*[local-name()='p']") | ForEach-Object { Para $_ }) -join ',') + ')' } else { Table $_ } }) -join ',') }
function Table($t) { '{' + (@($t.SelectNodes("*[local-name()='tr']") | ForEach-Object { (@($_.SelectNodes("*[local-name()='tc' or local-name()='sdt']") | ForEach-Object { Cell $_ }) -join '|') }) -join '/') + '}' }
function Body { $xml = New-Object Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($script:d.Content.WordOpenXML); $script:body = $xml.SelectSingleNode("//*[local-name()='body']")
  (@($script:body.ChildNodes | ForEach-Object { if ($_.LocalName -eq 'p') { Para $_ } elseif ($_.LocalName -eq 'tbl') { Table $_ } elseif ($_.LocalName -eq 'sdt') { 'SDT' } }) -join ' ') }
function Short([string]$text) { if ($text.Length -gt 700) { $text.Substring(0, 700) + "... ($($text.Length))" } else { $text } }
function Try-It([string]$name, [scriptblock]$what) { try { & $what; "$name :: $(Short (Body)) :: revisions $($script:d.Revisions.Count) controls $($script:d.ContentControls.Count)" } catch { "$name :: ERROR $($_.Exception.Message) :: $(Short (Body))" } }
function Html([string]$fragment) {
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:0000000137`r`nEndFragment:{1:D10}`r`n"
  $before = '<html><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true, 10, 200)
}
function Grid([int]$columns, [int]$rows = 2) { '<table>' + (-join (1..$rows | ForEach-Object { $r = $_; '<tr>' + (-join (1..$columns | ForEach-Object { "<td>$r.$_</td>" })) + '</tr>' })) + '</table>' }
function In-Table([scriptblock]$more) { New-Doc "before`r`rafter"; $script:t = $script:d.Tables.Add($script:d.Paragraphs(2).Range, 3, 3); foreach ($r in 1..3) { foreach ($c in 1..3) { $script:t.Cell($r, $c).Range.Text = "$([char](64 + $c))$r" } }; if ($more) { & $more $script:t } }
# a table of 2 x 2 copied from another document, the first cell a heading, the second centred
$source = $word.Documents.Add(); $s = $source.Tables.Add($source.Content, 2, 2); foreach ($r in 1..2) { foreach ($c in 1..2) { $s.Cell($r, $c).Range.Text = "n$r$c" } }; $s.Cell(1, 2).Range.ParagraphFormat.Alignment = 1
function Copy-Source { $s.Range.Copy() }
# the first `down` x `right` cells selected
function Take($r1, $c1, $down, $right) { $script:d.Activate(); $script:t.Cell($r1, $c1).Select(); if ($right -gt 1) { [void]$word.Selection.MoveRight(1, $right - 1, 1) }; if ($down -gt 1) { [void]$word.Selection.MoveDown(5, $down - 1, 1) } }
try {
  "Word $($word.Version) $($word.Build)"
  '== more than 63 columns'
  foreach ($n in 63, 64, 70, 130) {
    New-Doc "x`r`ry"; Html (Grid $n); $script:d.Activate(); $word.Selection.SetRange(2, 2)
    try { $word.Selection.Paste(); $k = $script:d.Tables.Count; "$n columns in the text: tables $k $(if ($k) { "of $(($script:d.Tables | ForEach-Object { "$($_.Rows.Count)x$($_.Columns.Count)" }) -join ' ')" }) :: $(Short (Body))" } catch { "$n columns in the text: ERROR $($_.Exception.Message) :: $(Short (Body))" }
  }
  In-Table; Html (Grid 70); $script:t.Cell(1, 1).Select(); $word.Selection.Collapse(1); Try-It '70 columns, caret in a cell' { $word.Selection.Paste() }
  In-Table; Html (Grid 70); Take 1 1 2 2; Try-It '70 columns over 2 x 2 cells' { $word.Selection.Paste() }
  '== a table pasted where the paragraph has properties'
  $kinds = [ordered]@{
    heading = { param($p) $p.Style = 'Heading 1' }; list = { param($p) $p.Range.ListFormat.ApplyNumberDefault() }; 'page break' = { param($p) $p.PageBreakBefore = -1 }
    centred = { param($p) $p.Alignment = 1; $p.KeepWithNext = -1; $p.LeftIndent = 20; $p.SpaceBefore = 9 } }
  foreach ($copied in 'word', 'html') { foreach ($k in $kinds.Keys) {
    if ($copied -eq 'word') { Copy-Source } else { Html (Grid 2) }
    New-Doc "x`rabcd`ry"; & $kinds[$k] $script:d.Paragraphs(2); $word.Selection.SetRange(4, 4); Try-It "$copied, $k, middle of a paragraph" { $word.Selection.Paste() }
    if ($copied -eq 'word') { Copy-Source } else { Html (Grid 2) }
    In-Table { param($n) $n.Cell(1, 1).Range.InsertAfter("`rabcd"); & $kinds[$k] $n.Cell(1, 1).Range.Paragraphs(2) }
    $at = $script:t.Cell(1, 1).Range.Paragraphs(2).Range.Start; $word.Selection.SetRange($at, $at); Try-It "$copied, $k, a cell's second paragraph, start" { $word.Selection.Paste() }
    if ($copied -eq 'word') { Copy-Source } else { Html (Grid 2) }
    In-Table { param($n) $n.Cell(1, 1).Range.InsertAfter("`rabcd"); & $kinds[$k] $n.Cell(1, 1).Range.Paragraphs(2) }
    $at += 2; $word.Selection.SetRange($at, $at); Try-It "$copied, $k, a cell's second paragraph, middle" { $word.Selection.Paste() }
    if ($copied -eq 'word') { Copy-Source } else { Html (Grid 2) }
    In-Table { param($n) & $kinds[$k] $n.Cell(1, 1).Range.Paragraphs(1) }; Take 1 1 2 2; Try-It "$copied, $k, over 2 x 2 cells" { $word.Selection.Paste() }
  } }
  '== a new table put in a cell whose paragraph has a page break before'
  In-Table { param($n) $n.Cell(2, 2).Range.Paragraphs(1).PageBreakBefore = -1 }; $r = $script:t.Cell(2, 2).Range; $r.Collapse(1); Try-It 'new table' { [void]$script:d.Tables.Add($r, 1, 2) }
  '== tracked text in the cells, tracking off'
  $tracked = { param($n) $script:d.TrackRevisions = $true; $n.Cell(1, 1).Range.InsertBefore('new'); $x = $n.Cell(1, 2).Range; $x.MoveEnd(1, -1) | Out-Null; $x.Delete() | Out-Null; $script:d.TrackRevisions = $false }
  In-Table $tracked; "as it is :: $(Body)"
  Copy-Source; In-Table $tracked; Take 1 1 2 2; Try-It 'cells over 2 x 2' { $word.Selection.Paste() }
  Copy-Source; In-Table $tracked; $script:t.Cell(1, 1).Select(); $word.Selection.Collapse(1); Try-It 'cells, caret in the first' { $word.Selection.Paste() }
  In-Table $tracked; Take 1 1 2 2; Try-It 'Delete' { [void]$word.Selection.Delete() }
  In-Table $tracked; Take 1 1 2 2; Try-It 'typing' { $word.Selection.TypeText('Q') }
  $source.Activate(); $source.Range(0, 0).Select(); [Windows.Forms.Clipboard]::SetText('hey'); In-Table $tracked; Take 1 1 2 2; Try-It 'plain text over' { $word.Selection.Paste() }
  '== locked content controls in the cells'
  foreach ($where in 'part of the text', 'the whole cell text') { foreach ($lock in 'none', 'sdtLocked', 'contentLocked', 'sdtContentLocked') {
    $locked = { param($n) $x = $n.Cell(1, 1).Range; if ($where -eq 'part of the text') { $x.SetRange($x.Start, $x.Start + 1) } else { [void]$x.MoveEnd(1, -1) }; $c = $script:d.ContentControls.Add(0, $x); $c.LockContentControl = $lock -in 'sdtLocked', 'sdtContentLocked'; $c.LockContents = $lock -in 'contentLocked', 'sdtContentLocked' }
    Copy-Source; In-Table $locked; Take 1 1 2 2; Try-It "$where, $lock, cells over 2 x 2" { $word.Selection.Paste() }
    In-Table $locked; Take 1 1 2 2; Try-It "$where, $lock, Delete" { [void]$word.Selection.Delete() }
    In-Table $locked; Take 1 1 2 2; Try-It "$where, $lock, typing" { $word.Selection.TypeText('Q') }
    [Windows.Forms.Clipboard]::SetText('hey'); In-Table $locked; Take 1 1 2 2; Try-It "$where, $lock, plain text over" { $word.Selection.Paste() }
  } }
  '== rowspan 0'
  New-Doc "x`r`ry"; Html '<table><tr><td rowspan=0>a</td><td>b</td></tr><tr><td>c</td></tr><tr><td>d</td></tr></table>'; $word.Selection.SetRange(2, 2); Try-It 'rowspan 0' { $word.Selection.Paste() }
  '== 40 tables in one another'
  New-Doc "x`r`ry"; Html ((-join (1..40 | ForEach-Object { "<table><tr><td>t$_" })) + (-join (1..40 | ForEach-Object { '</td></tr></table>' }))); $word.Selection.SetRange(2, 2); Try-It 'nested 40 deep' { $word.Selection.Paste() }
} catch { "STOPPED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $failed = $true } finally { $word.Quit(0) }
if ($failed) { exit 1 }

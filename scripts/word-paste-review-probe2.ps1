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
function Row([string[]]$cells) { '<tr>' + (-join $cells) + '</tr>' }
function Tail([string]$table) { $t = [regex]::Match($table, '\{.*\}').Value.Trim('{', '}'); (($t -split '/') | ForEach-Object { ($_ -split '\|')[-3..-1] -join '|' }) -join ' / ' }
try {
  "Word $($word.Version) $($word.Build)"
  '== how the columns past 63 are joined (the last three cells of each row)'
  $many = 1..61 | ForEach-Object { '<td>.</td>' }
  $two = '<td><p>c1</p><p>c2</p></td>'
  $cases = [ordered]@{
      'two paragraphs in each' = Row ($many + $two + '<td><p>d1</p><p>d2</p></td>' + '<td><p>e1</p><p>e2</p></td>' + '<td>f</td>')
      'centred, heading' = Row ($many + '<td>c</td><td align=center>d</td><td><h1>e</h1></td><td align=right>f</td>')
      'an empty one among them' = Row ($many + '<td>c</td><td>d</td><td></td><td>f</td><td></td>')
      'one over the edge' = Row ($many + '<td>c</td><td colspan=3>d</td><td>f</td>')
      'a table in one of them' = Row ($many + '<td>c</td><td>d</td><td>e<table><tr><td>in</td></tr></table>g</td><td>f</td>')
      'a short row after' = (Row ($many + '<td>c</td><td>d</td><td>e</td>')) + (Row @('<td>1</td>', '<td>2</td>', '<td>3</td>')) }
  foreach ($case in $cases.GetEnumerator()) {
    New-Doc "x`r`ry"; Html "<table>$($case.Value)</table>"; $word.Selection.SetRange(2, 2)
    try { $word.Selection.Paste(); $b = Body; "$($case.Key) :: $(Tail $b) :: end $($b.Substring([Math]::Max(0, $b.Length - 60)))" } catch { "$($case.Key) :: ERROR $($_.Exception.Message)" }
  }
  '== merge formatting (20) and keep source (16): a table put where the paragraph has properties'
  foreach ($how in 16, 20) { foreach ($k in 'Heading 1', 'centred red bold') {
    $dress = { param($p) if ($k -eq 'Heading 1') { $p.Style = $k } else { $p.Alignment = 1; $p.SpaceBefore = 9; $p.Range.Font.Color = 255; $p.Range.Font.Bold = 1 } }
    foreach ($copied in 'word', 'html') {
      if ($copied -eq 'word') { Copy-Source } else { Html (Grid 2) }
      New-Doc "x`rabcd`ry"; & $dress $script:d.Paragraphs(2); $word.Selection.SetRange(4, 4)
      Try-It "$how, $copied, $k, the body" { $word.Selection.PasteAndFormat($how); $c = $script:d.Tables(1).Cell(1, 1).Range; "   cell: colour $($c.Font.Color) bold $($c.Font.Bold) size $($c.Font.Size) style $($c.Style.NameLocal) alignment $($c.ParagraphFormat.Alignment)" }
    } } }
} catch { "STOPPED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $failed = $true } finally { $word.Quit(0) }
if ($failed) { exit 1 }

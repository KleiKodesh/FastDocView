# Copied cells (2 x 2) pasted at a caret in a cell and over cells: does Word go cell by cell or put a table into the cell? By where they were copied from.
#   scripts/ask-word.sh scripts/word-paste-cells-from-probe.ps1
# What Word (through its API) makes of copied cells pasted in a table of 3 x 3 (a b c / d e f / g h i): at a caret in a cell and over selected cells.
#   scripts/ask-word.sh scripts/word-paste-cells-probe.ps1
$ErrorActionPreference='Stop'
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
function Show($t) { (@(for ($r=1;$r -le $t.Rows.Count;$r++){ (@($t.Range.Cells | Where-Object { $_.RowIndex -eq $r -and $_.NestingLevel -eq 1 } | ForEach-Object { ($_.Range.Text -replace "`r`a","" -replace "`r",",") + $(if($_.Tables.Count){"{nested $($_.Tables.Count)}"}) }) -join '|') }) -join '/') }
function New-Doc { $d=$word.Documents.Add(); $t=$d.Tables.Add($d.Range(0,0),3,3); $n=0; foreach($c in $t.Range.Cells){ $c.Range.Text=[string][char](97+$n); $n++ }; $d }
function Cells($t,$a,$b) { $t.Cell($a[0],$a[1]).Select(); if($a[0] -ne $b[0]){ $null=$word.Selection.MoveDown(5,$b[0]-$a[0],1) }; if($a[1] -ne $b[1]){ $null=$word.Selection.MoveRight(1,$b[1]-$a[1],1) } }
$cases = @(@('2x2 at a caret in b2', 'caret', @(2,2), @(2,2)), @('2x2 over 2x2', 'cells', @(2,2), @(3,3)), @('2x2 over 1x2', 'cells', @(3,1), @(3,2)))
# where the copied cells are from: the same document (its other table or this one), another one still open, another one closed since
try { foreach ($from in 'same table', 'another table of the document', 'another document, open', 'another document, closed') { foreach ($c in $cases) {
  $d = New-Doc; $t = $d.Tables.Item(1); $other = $null; $source = $t
  if ($from -like 'another table*') { $d.Content.InsertParagraphAfter(); $source = $d.Tables.Add($d.Paragraphs.Last.Range, 3, 3); $n = 0; foreach ($x in $source.Range.Cells) { $x.Range.Text = [string][char](65 + $n); $n++ } }
  if ($from -like 'another document*') { $other = New-Doc; $source = $other.Tables.Item(1); $n = 0; foreach ($x in $source.Range.Cells) { $x.Range.Text = [string][char](65 + $n); $n++ }; $other.Activate() }
  try { Cells $source @(1,1) @(2,2); $taken = $word.Selection.Cells.Count; $word.Selection.Copy()
    if ($from -like '*closed') { $other.Close(0); $other = $null }
    $d.Activate()
    if ($c[1] -eq 'caret') { $x = $t.Cell($c[2][0], $c[2][1]).Range; $d.Range($x.Start, $x.Start).Select() } else { Cells $t $c[2] $c[3] }
    $word.Selection.Paste(); "$from; $($c[0]) [$taken copied]: $(($t.Range.Text -replace "`r`a",'|' -replace "`r",',')) nested $($t.Tables.Count) rows $($t.Rows.Count)" } catch { "$from; $($c[0]): $($_.Exception.Message)" }
  if ($other) { $other.Close(0) }; $d.Close(0) } } } finally { $word.Quit(0) }

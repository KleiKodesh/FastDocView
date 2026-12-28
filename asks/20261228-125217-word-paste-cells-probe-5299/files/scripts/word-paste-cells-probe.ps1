# What Word (through its API) makes of copied cells pasted in a table of 3 x 3 (a b c / d e f / g h i): at a caret in a cell and over selected cells.
#   scripts/ask-word.sh scripts/word-paste-cells-probe.ps1
$ErrorActionPreference='Stop'
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
function Show($t) { (@(for ($r=1;$r -le $t.Rows.Count;$r++){ (@($t.Range.Cells | Where-Object { $_.RowIndex -eq $r -and $_.NestingLevel -eq 1 } | ForEach-Object { ($_.Range.Text -replace "`r`a","" -replace "`r",",") + $(if($_.Tables.Count){"{nested $($_.Tables.Count)}"}) }) -join '|') }) -join '/') }
function New-Doc { $d=$word.Documents.Add(); $t=$d.Tables.Add($d.Range(0,0),3,3); $n=0; foreach($c in $t.Range.Cells){ $c.Range.Text=[string][char](97+$n); $n++ }; $d }
function Cells($t,$a,$b) { $t.Cell($a[0],$a[1]).Select(); if($a[0] -ne $b[0]){ $null=$word.Selection.MoveDown(5,$b[0]-$a[0],1) }; if($a[1] -ne $b[1]){ $null=$word.Selection.MoveRight(1,$b[1]-$a[1],1) } }
$cases = @(
 @('2x2 at a caret in b2', @(1,1),@(2,2), 'caret',@(2,2),@(2,2)),
 @('2x2 over 2x2', @(1,1),@(2,2), 'cells',@(2,2),@(3,3)),
 @('row over row', @(1,1),@(1,3), 'cells',@(2,1),@(2,3)),
 @('row at a caret in its first cell', @(1,1),@(1,3), 'caret',@(2,1),@(2,1)),
 @('1x2 over 1x2', @(1,1),@(1,2), 'cells',@(2,1),@(2,2)),
 @('column over column', @(1,1),@(3,1), 'cells',@(1,3),@(3,3)),
 @('column at a caret in its first cell', @(1,1),@(3,1), 'caret',@(1,3),@(1,3)),
 @('one cell over one', @(1,1),@(1,1), 'cells',@(2,2),@(2,2)),
 @('one cell over 2x2', @(1,1),@(1,1), 'cells',@(2,2),@(3,3)),
 @('2x2 over 1x2', @(1,1),@(2,2), 'cells',@(3,1),@(3,2)),
 @('A1:A2 over C1:C2', @(1,1),@(2,1), 'cells',@(1,3),@(2,3)),
 @('A1:A2 at a caret in C1', @(1,1),@(2,1), 'caret',@(1,3),@(1,3)),
 @('A1:A2 at a caret in C3', @(1,1),@(2,1), 'caret',@(3,3),@(3,3)),
 @('2x2 at a caret in C3', @(1,1),@(2,2), 'caret',@(3,3),@(3,3)),
 @('2x2 over 3x3', @(1,1),@(2,2), 'cells',@(1,1),@(3,3)),
 @('1x2 over 3x3', @(1,1),@(1,2), 'cells',@(1,1),@(3,3)))
try { foreach ($c in $cases) { $d=New-Doc; $t=$d.Tables.Item(1)
  try { Cells $t $c[1] $c[2]; $taken="$($word.Selection.Type) $($word.Selection.Cells.Count)"; $word.Selection.Copy()
    if ($c[3] -eq 'caret') { $x=$t.Cell($c[4][0],$c[4][1]).Range; $d.Range($x.Start,$x.Start).Select() } else { Cells $t $c[4] $c[5] }
    $into="$($word.Selection.Type) $($word.Selection.Cells.Count)"; $word.Selection.Paste(); "$($c[0]) [copied $taken, into $into]: $(Show $t)  tables $($d.Tables.Count)" } catch { "$($c[0]): $($_.Exception.Message)" }
  $d.Close(0) } } finally { $word.Quit(0) }

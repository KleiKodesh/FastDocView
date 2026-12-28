# Table cells pasted in Word: at a caret and over selected cells, larger and smaller than what was copied, past the table's edge, merged, and text over cells.
#   scripts/ask-word.sh scripts/word-paste-cells-probe.ps1 --limit 15
# Through the API (Selection.Copy, Selection.Paste): not real key presses.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$lab = $null
function Clean([string]$text) { $text -replace "`r`a", '|' -replace "`a", '|' -replace "`r", '/' -replace "`v", '~' }
function New-Lab([scriptblock]$more = $null) {
  if ($script:lab) { $script:lab.Close(0) }
  $script:lab = $word.Documents.Add()
  $script:lab.Content.Text = "before`rX`rafter"
  $at = $script:lab.Paragraphs(2).Range
  $at.MoveEnd(1, -1) | Out-Null; $at.Text = ''
  $table = $script:lab.Tables.Add($at, 3, 3)
  foreach ($r in 1..3) { foreach ($c in 1..3) { $table.Cell($r, $c).Range.Text = "$([char](64 + $c))$r" } }
  if ($more) { & $more $table }
  $table
}
function Pick($table, $r1, $c1, $r2, $c2) {
  $table.Cell($r1, $c1).Select(); $word.Selection.Collapse(1)
  $word.Selection.SetRange($table.Cell($r1, $c1).Range.Start, $table.Cell($r2, $c2).Range.End)
}
function Column($table, $r1, $c1, $down, $right) {
  $table.Cell($r1, $c1).Select()      # the whole cell first: a caret moved on takes one column only
  if ($right) { [void]$word.Selection.MoveRight(1, $right, 1) }
  if ($down) { [void]$word.Selection.MoveDown(5, $down, 1) }
}
function State([string]$name) {
  $s = $word.Selection
  $cells = try { ($s.Cells | ForEach-Object { "$($_.RowIndex),$($_.ColumnIndex)" }) -join ' ' } catch { 'none' }
  "$name :: doc=$(Clean $script:lab.Content.Text) :: type=$($s.Type) at=$($s.Start)-$($s.End) cells=[$cells]"
}
function Try-It([string]$name, [scriptblock]$what) { try { & $what; State $name } catch { "$name :: ERROR $($_.Exception.Message)" } }
try {
  "Word $($word.Version) $($word.Build)"
  function Two { $x = New-Lab; Column $x 1 1 1 1; $script:copied = ($word.Selection.Cells | ForEach-Object { "$($_.RowIndex),$($_.ColumnIndex)" }) -join ' '; $word.Selection.Copy(); $x = New-Lab { param($n) foreach ($c in $n.Range.Cells) { $v = $c.Range.Text; $c.Range.Text = $v.Substring(0, 2).ToLower() } }; $x }
  $t = Two; State "the table pasted into; copied from another: $script:copied"
  foreach ($at in @(1, 1), @(3, 3), @(3, 2)) { $t = Two; $t.Cell($at[0], $at[1]).Select(); $word.Selection.Collapse(1); Try-It "caret in row $($at[0]) column $($at[1])" { $word.Selection.Paste() }; Try-It '  undone' { [void]$script:lab.Undo(1) } }
  $t = Two; $t.Cell(1, 1).Range.InsertAfter("`rsecond"); $t.Cell(1, 1).Range.Paragraphs(2).Range.Select(); $word.Selection.Collapse(1); Try-It 'caret in a second paragraph' { $word.Selection.Paste() }; "  tables in the table: $($script:lab.Tables(1).Tables.Count)"
  $t = Two; $t.Cell(1, 1).Select(); $word.Selection.Collapse(1); [void]$word.Selection.MoveRight(1, 1); Try-It 'caret inside the text of A1' { $word.Selection.Paste() }
  foreach ($over in @(2, 2, 1, 1), @(1, 1, 2, 2), @(1, 1, 0, 2), @(1, 1, 2, 0), @(1, 1, 0, 1)) { $t = Two; Column $t $over[0] $over[1] $over[2] $over[3]; $n = $word.Selection.Cells.Count; Try-It "over from row $($over[0]) column $($over[1]), $($over[2]) down $($over[3]) right, $n cells" { $word.Selection.Paste() }; "  rows $($script:lab.Tables(1).Rows.Count)" }
  $t = Two; Column $t 2 1 1 1; Try-It 'over the same size, one row down' { $word.Selection.Paste() }
  # one cell copied
  $t = New-Lab; $t.Cell(1, 1).Select(); $word.Selection.Copy(); Column $t 1 2 1 1; Try-It 'one cell over B1:C2' { $word.Selection.Paste() }
  $t = New-Lab; $t.Cell(1, 1).Select(); $word.Selection.Copy(); $t.Cell(2, 2).Select(); $word.Selection.Collapse(1); Try-It 'one cell, caret in B2' { $word.Selection.Paste() }
  # look, width and shading of a cell
  $t = New-Lab { param($n) $n.Cell(1, 1).Shading.BackgroundPatternColor = 255; $n.Cell(1, 1).Range.Font.Bold = 1; $n.Cell(1, 1).Range.ParagraphFormat.Alignment = 1 }; $t.Cell(1, 1).Select(); $word.Selection.Copy(); $t.Cell(2, 2).Select(); $word.Selection.Collapse(1); $word.Selection.Paste()
  $c = $t.Cell(2, 2); "pasted cell: colour $($c.Shading.BackgroundPatternColor) bold $($c.Range.Font.Bold) alignment $($c.Range.ParagraphFormat.Alignment)"
  # merged cells: in what is copied, and where it goes
  $t = New-Lab { param($n) $n.Cell(1, 1).Merge($n.Cell(2, 1)) }; Column $t 1 1 1 1; State 'copied: A1:A2 merged, B'; $word.Selection.Copy(); $t = New-Lab; $t.Cell(1, 2).Select(); $word.Selection.Collapse(1); Try-It 'merged cells, caret in B1' { $word.Selection.Paste() }
  $t = New-Lab; Column $t 1 1 1 1; $word.Selection.Copy(); $t = New-Lab { param($n) $n.Cell(1, 1).Merge($n.Cell(2, 1)) }; $t.Cell(1, 1).Select(); $word.Selection.Collapse(1); Try-It 'into a merged cell' { $word.Selection.Paste() }
  # a table with text after it, copied from the body
  $t = New-Lab; $r = $script:lab.Range($t.Range.Start, $script:lab.Content.End - 1); $r.Copy(); $t = New-Lab; $t.Cell(1, 1).Select(); $word.Selection.Collapse(1); Try-It 'table and text, caret in A1' { $word.Selection.Paste() }; "  tables in the table: $($script:lab.Tables(1).Tables.Count)"
  # text over cells
  $t = New-Lab; $script:lab.Paragraphs(1).Range.Copy(); Column $t 1 1 1 1; Try-It 'a paragraph over A1:B2' { $word.Selection.Paste() }
  Add-Type -AssemblyName System.Windows.Forms
  $t = New-Lab; [Windows.Forms.Clipboard]::SetText('hey'); Column $t 1 1 1 1; Try-It 'plain text over A1:B2' { $word.Selection.Paste() }
  $t = New-Lab; [Windows.Forms.Clipboard]::SetText("1`t2`r`n3`t4"); Column $t 1 1 1 1; Try-It 'plain text with tabs over A1:B2' { $word.Selection.Paste() }
  $t = New-Lab; [Windows.Forms.Clipboard]::SetText("1`t2`r`n3`t4"); $t.Cell(1, 1).Select(); $word.Selection.Collapse(1); Try-It 'plain text with tabs, caret in A1' { $word.Selection.Paste() }
} catch { "STOPPED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $failed = $true
} finally { try { if ($script:lab) { $script:lab.Close(0) } } catch { }; try { $word.Quit(0) } catch { } }
if ($failed) { exit 1 }

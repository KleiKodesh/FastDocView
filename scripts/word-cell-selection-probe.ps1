# A selection over several table cells in Word: what it is with merged and nested cells, and what Delete, Enter, a paste, a copy and Select All do with it.
#   scripts/ask-word.sh scripts/word-cell-selection-probe.ps1 --limit 15
# Through the API (Selection.TypeText, TypeParagraph, Delete, Paste): not real key presses. TypeBackspace over cells is left out: it never came back (run 52205771908).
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
  $table.Cell($r1, $c1).Select(); $word.Selection.Collapse(1)
  if ($right) { [void]$word.Selection.MoveRight(12, $right, 1) }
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
  $t = New-Lab; Column $t 1 1 2 0; State 'column A selected'
  foreach ($one in 'Delete', 'TypeParagraph') { $t = New-Lab; Column $t 1 2 1 0; State "B1:B2 before $one"; Try-It $one { [void]$word.Selection.$one() }; Try-It "$one undone" { [void]$script:lab.Undo(1) } }
  $t = New-Lab; Column $t 1 2 1 0; Try-It 'TypeText over B1:B2' { $word.Selection.TypeText('new') }
  # paste over cells
  $t = New-Lab; $script:lab.Paragraphs(1).Range.Words(1).Copy(); Column $t 1 2 1 0; Try-It 'paste a word over B1:B2' { $word.Selection.Paste() }
  $t = New-Lab { param($t) $t.Cell(3, 3).Range.Text = "one`rtwo" }; $r = $t.Cell(3, 3).Range; [void]$r.MoveEnd(1, -1); $r.Copy(); Column $t 1 2 1 0; Try-It 'paste two paragraphs over B1:B2' { $word.Selection.Paste() }
  $t = New-Lab; Column $t 1 1 1 0; $word.Selection.Copy(); Column $t 1 3 1 0; Try-It 'paste A1:A2 over C1:C2' { $word.Selection.Paste() }
  $t = New-Lab; Column $t 1 1 1 0; $word.Selection.Copy(); $t.Cell(1, 3).Select(); $word.Selection.Collapse(1); Try-It 'paste A1:A2 with the caret in C1' { $word.Selection.Paste() }
  # copy: what lies on the clipboard
  $t = New-Lab; Column $t 1 2 2 0; $word.Selection.Copy()
  Add-Type -AssemblyName System.Windows.Forms
  "clipboard text of column B: $(([Windows.Forms.Clipboard]::GetText()) -replace "`r", '<CR>' -replace "`n", '<LF>' -replace "`t", '<TAB>')"
  $html = [Windows.Forms.Clipboard]::GetText([Windows.Forms.TextDataFormat]::Html); "clipboard html: tables $(([regex]::Matches($html, '<table')).Count) rows $(([regex]::Matches($html, '<tr')).Count) cells $(([regex]::Matches($html, '<td')).Count)"
  $t = New-Lab; Column $t 1 1 1 1; $word.Selection.Copy()
  "clipboard text of A1:B2: $(([Windows.Forms.Clipboard]::GetText()) -replace "`r", '<CR>' -replace "`n", '<LF>' -replace "`t", '<TAB>')"
  # merged cells in the way
  $t = New-Lab { param($t) $t.Cell(1, 1).Merge($t.Cell(1, 2)) }; $t.Cell(2, 1).Select(); $word.Selection.Collapse(1); [void]$word.Selection.MoveUp(5, 1, 1); State 'A2 up into the merged A1:B1'
  Try-It 'Delete there' { [void]$word.Selection.Delete() }
  $t = New-Lab { param($t) $t.Cell(1, 2).Merge($t.Cell(2, 2)) }; $t.Cell(2, 1).Select(); $word.Selection.Collapse(1); [void]$word.Selection.MoveRight(12, 1, 1); State 'A2 right to the cell merged over B1:B2'
  Try-It 'Delete there' { [void]$word.Selection.Delete() }
  # a nested table inside a selected cell
  $t = New-Lab { param($t) $inner = $script:lab.Tables.Add($t.Cell(2, 2).Range, 1, 2); $inner.Cell(1, 1).Range.Text = 'in1'; $inner.Cell(1, 2).Range.Text = 'in2' }
  Column $t 1 2 1 0; State 'B1:B2, B2 holds a table'; Try-It 'Delete there' { [void]$word.Selection.Delete() }; "nested tables left: $($script:lab.Tables(1).Tables.Count)"
  # Select All from a cell, and an end outside the table
  $t = New-Lab; $t.Cell(2, 2).Select(); $word.Selection.Collapse(1); $word.Selection.WholeStory(); State 'WholeStory from B2'
  $t = New-Lab; $word.Selection.SetRange(2, $t.Cell(2, 2).Range.Start + 1); State 'from the text before into B2'; Try-It 'TypeText there' { $word.Selection.TypeText('new') }
  $t = New-Lab; $word.Selection.SetRange(2, $t.Cell(2, 2).Range.Start + 1); Try-It 'Delete there' { [void]$word.Selection.Delete() }
} catch { "STOPPED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $failed = $true
} finally { try { if ($script:lab) { $script:lab.Close(0) } } catch { }; try { $word.Quit(0) } catch { } }
if ($failed) { exit 1 }

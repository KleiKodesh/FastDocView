# 1. What Word does with the edits our editor refuses (parent repo, docs/handoff/2026-12-28/refused-edits.md): a delete and a letter over the end of a section, Backspace right after a
#    field that begins in a paragraph before.
# 2. Which bordered paragraphs beside each other Word draws in one box: items of a list whose indent is the list's own, of two levels, beside a paragraph with the same indent of its own.
#    Told by the .pdf (probe-out): one box or two.
# Run: scripts/ask-word.sh scripts/word-refused-edits-probe.ps1. TypeText and TypeBackspace are not real key presses.
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
. "$PSScriptRoot/word-probe-cases.ps1"
function Show($doc, [string]$when) {
  $texts = foreach ($p in $doc.Paragraphs) { -join ($p.Range.Text.ToCharArray() | ForEach-Object { if ([int]$_ -lt 32) { "<$([int]$_)>" } else { $_ } }) }
  $widths = foreach ($s in $doc.Sections) { [int]$s.PageSetup.PageWidth }
  $after = foreach ($p in $doc.Paragraphs) { [int]$p.SpaceAfter }
  "  $when | widths $($widths -join ',') | fields $($doc.Fields.Count) | after $($after -join ',') | $($texts -join ' | ') | caret $($script:word.Selection.Start)-$($script:word.Selection.End)"
}
# "one", "two", section end, "three", "four"; the first section 400 pt wide; 'alone': the break in a paragraph of its own
function Sections($doc, [bool]$alone) {
  $doc.Content.Text = "one`rtwo`rthree`rfour"
  for ($i = 1; $i -le 4; $i++) { $doc.Paragraphs($i).SpaceAfter = $i }
  $at = if ($alone) { $doc.Paragraphs(3).Range.Start } else { $doc.Paragraphs(2).Range.End - 1 }
  $doc.Range($at, $at).InsertBreak(2)
  $doc.Sections(1).PageSetup.PageWidth = 400
}
foreach ($alone in $false, $true) {
  foreach ($act in 'delete', 'type', 'backspace', 'delete-key') {
    Invoke-WordCase "section-end alone=$alone $act" {
      param($doc)
      Sections $doc $alone; Show $doc 'before'
      $text = $doc.Content.Text; $w = $text.IndexOf('wo'); $h = $text.IndexOf('hree')
      if ($act -eq 'backspace') { $script:word.Selection.SetRange($h - 1, $h - 1); $script:word.Selection.TypeBackspace() }
      elseif ($act -eq 'delete-key') { $script:word.Selection.SetRange($w + 2, $w + 2); [void]$script:word.Selection.Delete() }
      else { $script:word.Selection.SetRange($w, $h); if ($act -eq 'delete') { [void]$script:word.Selection.Delete() } else { $script:word.Selection.TypeText('X') } }
      Show $doc 'after'
      [void]$doc.Undo(1); Show $doc 'undone'
    }
  }
}
foreach ($kind in 'one paragraph', 'two paragraphs') {
  foreach ($times in 1, 2) {
    Invoke-WordCase "backspace after a field of $kind, $times" {
      param($doc)
      $doc.Content.Text = "before `rlast"
      $end = $doc.Paragraphs(1).Range.End - 1
      $field = $doc.Fields.Add($doc.Range($end, $end), -1, 'QUOTE "ab"', $false)
      if ($kind -eq 'two paragraphs') { $field.Result.Text = "ab`rcd" }
      $after = $field.Result.End + 1
      $doc.Range($after, $after).InsertAfter('z')
      Show $doc 'before'
      $script:word.Selection.SetRange($after, $after)
      for ($i = 1; $i -le $times; $i++) { $script:word.Selection.TypeBackspace(); Show $doc "after $i" }
    }
  }
}
$script:boxes = [ordered]@{
  'plain-same' = 'p36', 'p36'; 'plain-other-indent' = 'p36', 'p72'; 'items-same' = 'l1', 'l1'; 'items-two-levels' = 'l1', 'l2'; 'item-then-plain-same-indent' = 'l1', 'p36'
  'item-then-plain-no-indent' = 'l1', 'p0'; 'items-own-indent-same' = 'l1i50', 'l1i50'; 'items-two-levels-own-indent-same' = 'l1i50', 'l2i50'
}
foreach ($name in $script:boxes.Keys) {
  $script:pdf = Join-Path $folder "box-$name.pdf"; $script:kinds = $script:boxes[$name]
  Invoke-WordCase "box $name" {
    param($doc)
    $doc.Content.Text = "first`rsecond"
    $list = $doc.ListTemplates.Add($true)
    foreach ($level in 1, 2) { $l = $list.ListLevels($level); $l.NumberFormat = "%$level."; $l.NumberStyle = 0; $l.NumberPosition = 36 * $level - 18; $l.TextPosition = 36 * $level; $l.TabPosition = 36 * $level }
    for ($i = 1; $i -le 2; $i++) {
      $p = $doc.Paragraphs($i); $kind = $script:kinds[$i - 1]
      if ($kind -match '^l(\d)') { $p.Range.ListFormat.ApplyListTemplate($list, ($i -eq 2), 0); $p.Range.ListFormat.ListLevelNumber = [int]$Matches[1] }
      if ($kind -match '^p(\d+)') { $p.LeftIndent = [int]$Matches[1] }
      if ($kind -match 'i(\d+)$') { $p.LeftIndent = [int]$Matches[1]; $p.FirstLineIndent = -18 }
    }
    for ($i = 1; $i -le 2; $i++) { foreach ($side in -1, -2, -3, -4) { $doc.Paragraphs($i).Borders($side).LineStyle = 1 } }
    for ($i = 1; $i -le 2; $i++) { $p = $doc.Paragraphs($i); "  $($p.Range.Text.Trim()) label '$($p.Range.ListFormat.ListString)' left $($p.LeftIndent) first $($p.FirstLineIndent)" }
    $doc.SaveAs2(($script:pdf -replace 'pdf$', 'docx'), 16)
    $doc.ExportAsFixedFormat($script:pdf, 17)
  }
}
Complete-WordCases

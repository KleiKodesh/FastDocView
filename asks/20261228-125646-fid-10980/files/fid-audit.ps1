# Real Word's half of the edit fidelity audit (docs/EDIT-FIDELITY.md; docx-package-save.yml, job edit-fidelity).
#   -Step sources : test-data/word-edit-fidelity/<name>-v1.docx opened and saved by Word as <name>-v1-word.docx (what Word writes)
#   -Step edits   : each case of cases.json made by Word on its source (<out>\case*\<case>.word.docx), and the service's file of the
#                   same case opened and saved by Word (<case>.ours-word.docx). DisplayAlerts 0: a file Word would repair makes Open throw.
#   On Word's variant of a source both go on, back and forth: Word edits the service's file again (<case>.trip1.docx), and on its own file
#   makes the service's next edits too (<case>.trip.word.docx).
#   -Step trips   : the service's next edits (<case>.trip2.docx, --edit-fidelity-trip) opened and saved by Word (<case>.trip.ours-word.docx)
param([Parameter(Mandatory)][ValidateSet('sources', 'edits', 'trips')][string]$Step, [Parameter(Mandatory)][string]$Folder, [string]$Out, [string]$Only = '')
$ErrorActionPreference = 'Stop'
$Folder = (Resolve-Path $Folder).Path
$failed = 0

# Word hangs now and then (run 51536840135: closing a file it had saved, 26 minutes): a second process stops the Word of a case that takes more
# than a minute (a case takes one or two seconds), and the case is made once more in a new Word
$beat = Join-Path ([IO.Path]::GetFullPath($(if ($Out) { $Out } else { $Folder }))) '.beat'
# the watching job may have it open to read at that moment: again, up to a second (the last try's error ends the run as before)
function Set-Beat {
  $line = "$($script:wordId) $([DateTime]::UtcNow.Ticks)"
  for ($try = 1; $try -lt 40; $try++) { try { Set-Content $beat $line -ErrorAction Stop; return } catch [IO.IOException] { Start-Sleep -Milliseconds 25 } }
  Set-Content $beat $line
}
function Start-Watch {
  Start-Job -ArgumentList $beat {
    param($beat)
    while ($true) {
      Start-Sleep 5
      try { $id, $at = (Get-Content $beat -ErrorAction Stop) -split ' ' } catch { continue }
      if ([int]$id -and ([DateTime]::UtcNow.Ticks - [long]$at) / 1e7 -gt 60) { Stop-Process -Id ([int]$id) -Force -ErrorAction SilentlyContinue }
    }
  }
}

function New-Word {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $word = New-Object -ComObject Word.Application
  $script:wordId = [int](Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1).Id
  $word.Visible = $false; $word.DisplayAlerts = 0; $word.ScreenUpdating = $false
  $o = $word.Options
  $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.SmartParaSelection = $false
  $o.CheckSpellingAsYouType = $false; $o.CheckGrammarAsYouType = $false; $o.TabIndentKey = $false
  foreach ($name in 'AutoFormatAsYouTypeApplyBulletedLists', 'AutoFormatAsYouTypeApplyNumberedLists', 'AutoFormatAsYouTypeApplyHeadings', 'AutoFormatAsYouTypeApplyBorders', 'AutoFormatAsYouTypeReplaceQuotes',
    'AutoFormatAsYouTypeReplaceHyperlinks', 'AutoFormatAsYouTypeReplaceOrdinals', 'AutoFormatAsYouTypeReplaceFractions', 'AutoFormatAsYouTypeReplaceSymbols', 'AutoFormatAsYouTypeDefineStyles', 'AutoFormatAsYouTypeFormatListItemBeginning') {
    try { $o.$name = $false } catch { "option ${name}: $($_.Exception.Message)" | Out-Host }
  }
  $c = $word.AutoCorrect
  $c.CorrectSentenceCaps = $false; $c.CorrectInitialCaps = $false; $c.CorrectDays = $false; $c.ReplaceText = $false; $c.CorrectKeyboardSetting = $false; $c.CorrectTableCells = $false
  $word
}

# the place of a marker "te|xt" (unique in the document), or the start of the paragraph `down` paragraphs further
function Get-Place($doc, [string]$marker, [int]$down) {
  $bar = $marker.IndexOf('|'); $text = $marker.Remove($bar, 1)
  $range = $doc.Content
  $find = $range.Find; $find.ClearFormatting(); $find.MatchWildcards = $false; $find.MatchCase = $true; $find.Forward = $true; $find.Wrap = 0
  if (-not $find.Execute($text)) { throw "'$text' is not found by Word" }
  if ($down -eq 0) {
    if ($bar -eq 0) { return $range.Start }
    if ($bar -eq $text.Length) { return $range.End }
    return $range.Characters.Item($bar).End
  }
  $range.Paragraphs.Item(1).Next($down).Range.Start
}

function Color([string]$hex) { [Convert]::ToInt32($hex.Substring(4, 2) + $hex.Substring(2, 2) + $hex.Substring(0, 2), 16) }   # wdColor: BGR
$highlights = @{ yellow = 7 }

# Word's second turn: in the paragraph the case's edit was in, and at the document's end
function Invoke-Again($word, $doc, [int]$number) {
  $p = $doc.Paragraphs.Item([Math]::Min($number, $doc.Paragraphs.Count)).Range
  $doc.Range($p.Start, $p.Start).Select(); $word.Selection.TypeText('Wseen ')
  $null = $word.Selection.EndKey(6); $word.Selection.TypeText(' read again'); $word.Selection.TypeParagraph(); $word.Selection.TypeText('added by Word')
  $f = $doc.Paragraphs.Last.Range.Font; $f.Bold = 1; $f.BoldBi = 1
}

function Invoke-Op($word, $doc, $op) {
  $s = $word.Selection
  # the keyboard a Hebrew writer types with; without it Word takes typed Hebrew in a Latin paragraph for Latin text (no w:rtl)
  if ($op.keyboard -eq 'rtl') { $word.KeyboardBidi() }
  if ($op.at -and -not $op.live) {      # live: typing goes on where the edit before left the caret
    $from = Get-Place $doc $op.at ([int]$op.down)
    $to = if ($op.to) { Get-Place $doc $op.to ([int]$op.toDown) } else { $from }
    $doc.Range($from, $to).Select(); $s = $word.Selection
  }
  if ($op.all) { $s.WholeStory() }                          # Ctrl+A
  if ($op.toEnd) { $null = $s.EndKey(6, 1) }                # Ctrl+Shift+End
  if ($op.op -in 'type', 'enter' -and $null -ne $op.format.bold) { $s.Font.Bold = [int]$op.format.bold; $s.Font.BoldBi = [int]$op.format.bold }
  switch ($op.op) {
    'type'   { $s.TypeText($op.text) }      # with a look: pressed at the caret first
    # typed over, then the letter taken: Word's delete over COM (Selection.Delete, TypeBackspace) leaves two paragraphs apart when the range
    # starts inside the first, its typing and pasting over the same range join them
    'delete' { $s.TypeText('x'); $word.Selection.TypeBackspace() }
    'deleteCells' { $null = $s.Delete() }      # (cells selected: their text goes, as with the Delete key)
    'copyTo' {
      if ($op.cut) { $s.Cut() } else { $s.Copy() }
      $from = Get-Place $doc $op.into 0; $to = if ($op.intoEnd) { Get-Place $doc $op.intoEnd 0 } else { $from }
      $doc.Range($from, $to).Select(); $word.Selection.Paste()
    }
    'enter'  { $s.TypeParagraph() }
    'join'   { $p = $s.Paragraphs.Item(1).Range; $doc.Range($p.End - 1, $p.End - 1).Select(); $null = $word.Selection.Delete(1, 1) }
    # wdPasteText. Of a text of one line end alone Word says "Command failed", to Paste too (runs 51739203831, 51743615676): it puts nothing in, and its file is
    # the document as it was
    'paste'  {
      Set-Clipboard -Value ($op.lines -join "`r`n")
      try { $s.PasteSpecial($false, $false, 0, $false, 2) } catch { if (($op.lines -join '') -ne '' -or $op.lines.Count -ne 2 -or $_.Exception.Message -notmatch 'Command failed') { throw }; "     Word pastes nothing of one line end: $($_.Exception.Message)" }
    }
    'format' {
      $f = $op.format; $font = $s.Font
      if ($f.clear) { $font.Reset() }
      if ($null -ne $f.bold) { $font.Bold = [int]$f.bold; $font.BoldBi = [int]$f.bold }
      if ($null -ne $f.italic) { $font.Italic = [int]$f.italic; $font.ItalicBi = [int]$f.italic }
      if ($null -ne $f.underline) { $font.Underline = [int]$f.underline }
      if ($null -ne $f.strike) { $font.StrikeThrough = [int]$f.strike }
      if ($f.color) { $font.Color = Color $f.color }
      if ($f.highlight) { $s.Range.HighlightColorIndex = $highlights[$f.highlight] }
      if ($f.size) { $font.Size = $f.size / 2; $font.SizeBi = $f.size / 2 }
      if ($f.font) { $font.Name = $f.font; $font.NameAscii = $f.font; $font.NameOther = $f.font; $font.NameBi = $f.font
        try { $font.NameFarEast = $f.font } catch { } }        # refused where Word has no East Asian support
      if ($f.vert -eq 'superscript') { $font.Superscript = 1 }
      if ($f.vert -eq 'baseline') { $font.Superscript = 0; $font.Subscript = 0 }
      if ($f.case -eq 'upper') { $s.Range.Case = 1 }
      if ($f.grow -gt 0) { for ($i = 0; $i -lt $f.grow; $i++) { $font.Grow() } }
    }
    'clearAll' { $s.ClearFormatting() }
    'paragraph' {
      $f = $op.paragraph; $format = $s.ParagraphFormat
      if ($null -ne $f.rtl) { $format.ReadingOrder = if ($f.rtl) { 0 } else { 1 } }
      if ($f.align) { $format.Alignment = @{ left = 0; center = 1; right = 2; both = 3 }[$f.align] }
      if ($null -ne $f.start) { $format.LeftIndent = $f.start / 20 }
      if ($null -ne $f.end) { $format.RightIndent = $f.end / 20 }
      if ($null -ne $f.first) { $format.FirstLineIndent = $f.first / 20 }
      if ($null -ne $f.before) { $format.SpaceBefore = $f.before / 20 }
      if ($null -ne $f.after) { $format.SpaceAfter = $f.after / 20 }
      if ($null -ne $f.line) {
        if ($f.rule -eq 'exact') { $format.LineSpacingRule = 4; $format.LineSpacing = $f.line / 20 }
        else { $format.LineSpacingRule = 5; $format.LineSpacing = $f.line / 20 }      # wdLineSpaceMultiple: points of 12 to a line
      }
      if ($f.shading) { $format.Shading.BackgroundPatternColor = Color $f.shading }
      if ($f.borders) { foreach ($side in -1, -3, -2, -4) { $b = $format.Borders.Item($side); $b.LineStyle = 1; $b.LineWidth = 4; $b.Color = -16777216 }; $all = $format.Borders; $all.DistanceFromTop = 1; $all.DistanceFromLeft = 1; $all.DistanceFromBottom = 1; $all.DistanceFromRight = 1 }
      if ($f.steps) { for ($i = 0; $i -lt $f.steps; $i++) { $s.Range.ListFormat.ListIndent() } }
      if ($f.list -eq 'none') { $s.Range.ListFormat.RemoveNumbers() }
      elseif ($f.list -like 'number*') { $s.Range.ListFormat.ApplyNumberDefault() }
      elseif ($f.list -like 'bullet*') { $s.Range.ListFormat.ApplyBulletDefault() }
    }
    'style' { $s.Style = $op.style }
    'createStyle' { $new = $doc.Styles.Add($op.style, 5); $new.QuickStyle = $true; $s.Style = $op.style }      # wdStyleTypeParagraphOnly, with the selection's look, in the gallery as the button puts it
    'replaceAll' {
      $find = $doc.Content.Find; $find.ClearFormatting(); $find.Replacement.ClearFormatting()
      $null = $find.Execute($op.find, $true, $false, $false, $false, $false, $true, 0, $false, $op.text, 2)
    }
    'replaceOne' {      # the first match after the place, as the Replace button does
      $find = $s.Find; $find.ClearFormatting(); $find.Replacement.ClearFormatting()
      if (-not $find.Execute($op.find, $true, $false, $false, $false, $false, $true, 0, $false, $op.text, 1)) { throw "'$($op.find)' is not found by Word" }
    }
    'renameStyle' { $doc.Styles.Item($op.style).NameLocal = $op.text }
    'deleteStyle' { $doc.Styles.Item($op.style).Delete() }
    'noteType' {      # typed in the first note, before the words `before` (none: at its end), `over` letters replaced
      $n = $doc.Footnotes.Item(1).Range
      if ($op.before) { if (-not $n.Find.Execute($op.before)) { throw "'$($op.before)' is not in the note" }; $n.SetRange($n.Start, $n.Start + [int]$op.over) } else { $n.SetRange($n.End, $n.End) }
      $n.Select(); if ($op.lines) { for ($i = 0; $i -lt $op.lines.Count; $i++) { if ($i) { $word.Selection.TypeParagraph() }; if ($op.lines[$i]) { $word.Selection.TypeText($op.lines[$i]) } } }
    }
    'note' {
      if ($op.keyboard) {      # typed, not given: the keyboard's direction counts
        $note = if ($op.kind -eq 'endnote') { $doc.Endnotes.Add($s.Range) } else { $doc.Footnotes.Add($s.Range) }
        $n = $note.Range; $n.SetRange($n.End, $n.End); $n.Select(); $word.Selection.TypeText($op.text)
      }
      elseif ($op.kind -eq 'endnote') { $null = $doc.Endnotes.Add($s.Range, [Type]::Missing, $op.text) } else { $null = $doc.Footnotes.Add($s.Range, [Type]::Missing, $op.text) }
    }
    'noteFormat' {      # the first note, from the words `first` (none: after its mark) to the words `last`
      $first = $doc.Footnotes.Item(1).Range; $last = $doc.Footnotes.Item(1).Range
      if (-not $op.first) { $first = $first.Paragraphs.Item(1).Range; $first.SetRange($first.Start + 1, $first.Start + 1) }
      foreach ($pair in @($first, $op.first), @($last, $op.last)) { if ($pair[1] -and -not $pair[0].Find.Execute($pair[1])) { throw "'$($pair[1])' is not in the note" } }
      $first.SetRange($first.Start, $last.End); $first.Select(); $s = $word.Selection
      if ($op.clearAll) { $s.ClearFormatting() }
      if ($op.bold) { $s.Font.Bold = 1; $s.Font.BoldBi = 1 }
      if ($op.align) { $s.ParagraphFormat.Alignment = @{ left = 0; center = 1; right = 2 }[$op.align] }
    }
    'deleteNote' { $doc.Range($from, $from + 1).Delete() | Out-Null }
    'sort' { $s.Sort($false, 1, 0, 0) }
    'table' { $null = $doc.Tables.Add($s.Range, $op.rows, $op.columns, 1, 0) }                   # wdWord9TableBehavior, wdAutoFitFixed
    'splitCell' { $s.Cells.Split($op.rows, $op.columns, $false) }
    'tableEdit' {
      switch ($op.command) {
        'InsertRowsBelow' { $s.InsertRowsBelow() } 'InsertRowsAbove' { $s.InsertRowsAbove() }
        'InsertColumnsAfter' { $s.InsertColumnsRight() } 'InsertColumnsBefore' { $s.InsertColumns() }
        'DeleteRows' { $s.Rows.Delete() } 'DeleteColumns' { $s.Columns.Delete() } 'DeleteTable' { $s.Tables.Item(1).Delete() }
        'MergeCells' { $s.Cells.Merge() }
        default { throw "Unknown command $($op.command)" }
      }
    }
    default { throw "Unknown op $($op.op)" }
  }
  if ($op.keyboard -eq 'rtl') { $word.KeyboardLatin() }
}

$word = New-Word
$watch = Start-Watch
try {
  if ($Step -eq 'sources') {
    foreach ($file in Get-ChildItem $Folder -Filter '*-v1.docx') {
      Set-Beat
      $doc = $word.Documents.Open($file.FullName, $false, $true, $false)
      try { $doc.SaveAs2(($file.FullName -replace '-v1\.docx$', '-v1-word.docx'), 12); "Word saved $($file.BaseName): $($doc.Paragraphs.Count) paragraphs, $($doc.ComputeStatistics(2)) pages" } finally { $doc.Close(0) }
    }
    return
  }
  $Out = (Resolve-Path $Out).Path
  $cases = Get-Content (Join-Path $Folder 'cases.json') -Raw -Encoding utf8 | ConvertFrom-Json
  $next = Get-Content (Join-Path $Folder 'trip.json') -Raw -Encoding utf8 | ConvertFrom-Json
  if ($Step -eq 'trips') {
    foreach ($file in Get-ChildItem (Join-Path $Out 'case-word') -Filter '*.trip2.docx') {
      if ($file.Name.StartsWith('~$') -or ($Only -and $file.Name -notmatch $Only)) { continue }
      foreach ($time in 1, 2) {
        Set-Beat
        $message = ''
        try {
          $doc = $word.Documents.Open($file.FullName, $false, $true, $false)
          try { $doc.SaveAs2(($file.FullName -replace '\.trip2\.docx$', '.trip.ours-word.docx'), 12); $message = "ok   $($file.Name): opened without repair" } finally { $doc.Close(0) }
        } catch { $message = "FAIL $($file.Name): Word opening the service's second edit: $($_.Exception.Message)" }
        if (Get-Process -Id $wordId -ErrorAction SilentlyContinue) { if ($message.StartsWith('FAIL')) { $failed++ }; $message; break }
        "over $($file.Name): Word stopped after a minute (time $time)"
        if ($time -eq 2) { $failed++; Set-Content ($file.FullName -replace '\.trip2\.docx$', '.over.txt') 'time over' }
        $word = New-Word
      }
    }
  }
  foreach ($variant in $(if ($Step -eq 'edits') { '', '-word' } else { @() })) {
    foreach ($case in $cases) {
      if ($Only -and $case.name -notmatch $Only) { continue }
      $source = Join-Path $Folder "$($case.source)-v1$variant.docx"
      $base = Join-Path $Out "case$variant\$($case.name)"
      foreach ($time in 1, 2) {
        Set-Beat
        $pages = @(); $messages = @()
        try {
          $doc = $word.Documents.Open($source, $false, $true, $false)
          try {
            $first = @($case.ops)[0]; $number = 1      # the paragraph the case's edit is in
            if ($first.at) { $number = $doc.Range(0, (Get-Place $doc $first.at ([int]$first.down)) + 1).Paragraphs.Count }
            if (-not $case.undo) { foreach ($op in $case.ops) { Invoke-Op $word $doc $op } }
            $doc.Repaginate(); $pages += $doc.ComputeStatistics(2)
            $doc.SaveAs2("$base.word.docx", 12)
            # opened anew, as ours is: else the look the last command left pressed is typed on with (link-bold-head, run 51739203831)
            if ($variant) { $doc.Close(0); $doc = $word.Documents.Open("$base.word.docx", $false, $true, $false); Invoke-Again $word $doc $number; foreach ($op in $next) { Invoke-Op $word $doc $op }; $doc.SaveAs2("$base.trip.word.docx", 12) }
          } finally { $doc.Close(0) }
        } catch { $messages += "FAIL $($case.name)${variant}: Word's own edit: $($_.Exception.Message) $($_.InvocationInfo.ScriptLineNumber)" }
        try {
          $doc = $word.Documents.Open("$base.ours.docx", $false, $true, $false)
          try { $doc.Repaginate(); $pages += $doc.ComputeStatistics(2); $doc.SaveAs2("$base.ours-word.docx", 12)
            if ($variant) { Invoke-Again $word $doc $number; $doc.SaveAs2("$base.trip1.docx", 12) } } finally { $doc.Close(0) }
        } catch { $messages += "FAIL $($case.name)${variant}: Word opening ours: $($_.Exception.Message)" }
        if (Get-Process -Id $wordId -ErrorAction SilentlyContinue) {
          $failed += $messages.Count; $messages
          Set-Content "$base.pages.txt" ($pages -join ' / ')      # an open case's are held to open-differences.json (--edit-fidelity-compare)
          if ($pages.Count -eq 2 -and $pages[0] -ne $pages[1] -and $case.open) { "open $($case.name)${variant}: $($pages[1]) pages, Word's own edit $($pages[0])" }
          elseif ($pages.Count -eq 2 -and $pages[0] -ne $pages[1]) { $failed++; "FAIL $($case.name)${variant}: $($pages[1]) pages, Word's own edit $($pages[0])" }
          elseif (-not $messages) { "ok   $($case.name)${variant}: opened without repair, pages $($pages -join ' / ')" }
          break
        }
        # Word was stopped: what it had written of the case is not whole
        "over $($case.name)${variant}: Word stopped after a minute (time $time)"
        foreach ($left in 'word', 'trip.word', 'ours-word', 'trip1') { Remove-Item "$base.$left.docx" -ErrorAction SilentlyContinue }
        if ($time -eq 2) { $failed++; Set-Content "$base.over.txt" 'time over' }
        $word = New-Word
      }
    }
  }
} finally { Stop-Job $watch; Remove-Job $watch -Force; Remove-Item $beat -ErrorAction SilentlyContinue; $word.Quit(0) }
if ($failed) { "$failed failures"; exit 1 }

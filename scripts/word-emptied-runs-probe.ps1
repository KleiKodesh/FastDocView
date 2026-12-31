# What Word leaves of a run whose text an edit takes away, and the look of a letter typed there: by Backspace, Delete, a selection, cut, typing or pasting over it, over paragraphs, with a bookmark,
# a comment, a note or a link beside it, with track changes, and after undo and redo. The sizes tell the look: before the word 12 pt, the word 20, after it 14, the mark 11 (or 30).
# Ask: scripts/ask-word.sh scripts/word-emptied-runs-probe.ps1 --file emptied-runs.docx (the document of scripts/make-emptied-runs.py). TypeText is not a real key press.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$file = Get-ChildItem "$PSScriptRoot/.." -Recurse -Filter emptied-runs.docx | Select-Object -First 1 -ExpandProperty FullName
$places = [ordered]@{ 'start' = 1; 'middle' = 3; 'end' = 5; 'alone' = 7; 'alone, mark 30' = 9 }
function Get-Xml($doc, [int]$n) {
  $xml = $doc.Paragraphs($n).Range.WordOpenXML; $xml = $xml.Substring($xml.IndexOf('<w:body>') + 8); $xml = $xml.Substring(0, $xml.IndexOf('</w:p>') + 6)
  $xml = $xml -replace ' w:rsid\w*="[^"]*"', '' -replace '<w:rFonts[^>]*/>|<w:szCs[^>]*/>|<w:spacing[^>]*/>', '' -replace '<w:lang[^>]*/>', ''
  $xml
}
function Get-Word($doc, [int]$n, [string]$word = 'BIG') { $r = $doc.Paragraphs($n).Range; $at = $r.Start + $r.Text.IndexOf($word); $doc.Range($at, $at + $word.Length) }
# one act on a fresh copy of the document at one paragraph, then a letter
function Test-Act([string]$name, [int]$n, [scriptblock]$act, [switch]$NoLetter, [int]$Paragraphs = 1) {
  $doc = $script:word.Documents.Open($file, $false, $false)
  try {
    $sel = $script:word.Selection
    & $act $doc $n $sel | Out-Null
    $size = $sel.Font.Size
    "  ${name}: caret $size  $((0..($Paragraphs - 1) | ForEach-Object { Get-Xml $doc ($n + $_) }) -join " | ")"
    if (-not $NoLetter) { $sel.TypeText('x'); $typed = $doc.Range($sel.Start - 1, $sel.Start); if ($typed.Text -cne 'x') { throw "not the letter: '$($typed.Text)'" }; "      typed: $($typed.Font.Size)  $((0..($Paragraphs - 1) | ForEach-Object { Get-Xml $doc ($n + $_) }) -join " | ")" }
  } finally { $doc.Close(0) }
}
$acts = [ordered]@{
  'selected, Delete' = { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.Delete() }
  'selected, Backspace' = { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.TypeBackspace() }
  'Backspace letter by letter' = { param($doc, $n, $sel) $r = Get-Word $doc $n; $doc.Range($r.End, $r.End).Select(); 1..3 | ForEach-Object { $sel.TypeBackspace() } }
  'Delete letter by letter' = { param($doc, $n, $sel) $r = Get-Word $doc $n; $doc.Range($r.Start, $r.Start).Select(); 1..3 | ForEach-Object { $sel.Delete(1, 1) } }
  'cut' = { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.Cut() }
  'deleted, the caret gone away and back' = { param($doc, $n, $sel) $r = Get-Word $doc $n; $at = $r.Start; $r.Select(); $sel.Delete(); $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select(); $doc.Range($at, $at).Select() }
}
foreach ($act in $acts.GetEnumerator()) { if ($act.Key -match $Only) { Invoke-WordCase $act.Key { foreach ($p in $places.GetEnumerator()) { Test-Act $p.Key $p.Value $act.Value } } } }
if ('typed over the selected word' -match $Only) { Invoke-WordCase 'typed over the selected word' { $script:word.Options.ReplaceSelection = $true; foreach ($p in $places.GetEnumerator()) { Test-Act $p.Key $p.Value { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.TypeText('new') } } } }
if ('plain text pasted over the selected word' -match $Only) { Invoke-WordCase 'plain text pasted over the selected word' { foreach ($p in $places.GetEnumerator()) { Test-Act $p.Key $p.Value { param($doc, $n, $sel) $doc.Range($doc.Content.End - 5, $doc.Content.End - 1).Copy(); (Get-Word $doc $n).Select(); $sel.PasteAndFormat(22) } } } }
if ('over two paragraphs' -match $Only) { Invoke-WordCase 'over two paragraphs' {
  $over = { param($doc, $n, $sel) $a = Get-Word $doc $n; $b = Get-Word $doc ($n + 1) 'TOP'; $doc.Range($a.Start, $b.End).Select(); $sel.Delete() }
  Test-Act 'the end of one and the start of the next' 11 $over -Paragraphs 2
  Test-Act 'the same by Backspace' 11 { param($doc, $n, $sel) $a = Get-Word $doc $n; $b = Get-Word $doc ($n + 1) 'TOP'; $doc.Range($a.Start, $b.End).Select(); $sel.TypeBackspace() } -Paragraphs 2
  Test-Act 'all of both' 14 $over -Paragraphs 2
  Test-Act 'typed over' 11 { param($doc, $n, $sel) $a = Get-Word $doc $n; $b = Get-Word $doc ($n + 1) 'TOP'; $doc.Range($a.Start, $b.End).Select(); $sel.TypeText('new') }
} }
if ('replaced with nothing' -match $Only) { Invoke-WordCase 'replaced with nothing' {
  foreach ($p in $places.GetEnumerator()) { Test-Act $p.Key $p.Value { param($doc, $n, $sel) $f = $doc.Paragraphs($n).Range.Find; $f.Text = 'BIG'; $f.Replacement.Text = ''; $f.Execute([ref]'BIG', [ref]$true, [ref]$false, [ref]$false, [ref]$false, [ref]$false, [ref]$true, [ref]0, [ref]$false, [ref]'', [ref]2) } -NoLetter }
} }
if ('beside the text' -match $Only) { Invoke-WordCase 'beside the text' {
  $delete = $acts['selected, Delete']
  Test-Act 'a bookmark around it' 17 $delete
  Test-Act 'a bookmark around it, Backspace letter by letter' 17 $acts['Backspace letter by letter']
  Test-Act 'a comment on it' 3 { param($doc, $n, $sel) $doc.Comments.Add((Get-Word $doc $n), 'note'); (Get-Word $doc $n).Select(); $sel.Delete() }
  Test-Act 'a footnote after it, the word deleted' 3 { param($doc, $n, $sel) $r = Get-Word $doc $n; $doc.Footnotes.Add($doc.Range($r.End, $r.End)); (Get-Word $doc $n).Select(); $sel.Delete() }
  Test-Act 'a footnote after it, both deleted' 3 { param($doc, $n, $sel) $r = Get-Word $doc $n; $doc.Footnotes.Add($doc.Range($r.End, $r.End)); $r = Get-Word $doc $n; $doc.Range($r.Start, $r.End + 1).Select(); $sel.Delete() }
  Test-Act 'a link on it, alone' 7 { param($doc, $n, $sel) $doc.Hyperlinks.Add((Get-Word $doc $n), 'https://example.com/'); (Get-Word $doc $n).Select(); $sel.Delete() }
  Test-Act 'a link on it' 3 { param($doc, $n, $sel) $doc.Hyperlinks.Add((Get-Word $doc $n), 'https://example.com/'); (Get-Word $doc $n).Select(); $sel.Delete() }
} }
if ('lines over the selected word' -match $Only) { Invoke-WordCase 'lines over the selected word' {
  # plain lines from the clipboard's text (PasteAndFormat 22), made beside the document
  $paste = { param($doc, $sel, [string]$text) Set-Clipboard -Value $text; $sel.PasteAndFormat(22) }
  foreach ($text in "n1`r`nn2", "n1`r`nn2`r`nn3", "`r`nn2", "n1`r`n") {
    foreach ($p in $places.GetEnumerator()) { Test-Act "$($text -replace "`r`n", '/') $($p.Key)" $p.Value { param($doc, $n, $sel) (Get-Word $doc $n).Select(); & $paste $doc $sel $text } -Paragraphs ($text.Split("`n").Count) }
  }
  foreach ($p in $places.GetEnumerator()) { Test-Act "Enter over it, $($p.Key)" $p.Value { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.TypeParagraph() } -Paragraphs 2 }
} }
if ('bookmarks' -match $Only) { Invoke-WordCase 'bookmarks' {
  # which bookmarks a deletion takes: the text around the word is 'ab', the word, 'cd'; a place is counted from the paragraph's start
  $kinds = [ordered]@{ 'exactly the word' = 2, 5; 'the word and one letter before' = 1, 5; 'the word and one letter after' = 2, 6; 'inside the word' = 3, 4; 'the last letters of the word' = 3, 5; 'a point in the word' = 3, 3
    'a point at its start' = 2, 2; 'a point at its end' = 5, 5 }
  $ways = [ordered]@{ 'Delete' = $acts['selected, Delete']; 'Backspace letter by letter' = $acts['Backspace letter by letter']; 'Delete letter by letter' = $acts['Delete letter by letter']
    'typed over' = { param($doc, $n, $sel) (Get-Word $doc $n).Select(); $sel.TypeText('new') }; 'cut' = $acts['cut'] }
  foreach ($name in 'mark1', '_Toc123456789', '_Ref123456789') { foreach ($kind in $kinds.GetEnumerator()) { if ($name -ne 'mark1' -and $kind.Key -ne 'exactly the word' -and $kind.Key -ne 'a point in the word') { continue }
    $told = foreach ($way in $ways.GetEnumerator()) {
      $doc = $script:word.Documents.Open($file, $false, $false)
      try {
        $start = $doc.Paragraphs(3).Range.Start; $doc.Bookmarks.ShowHidden = $true
        $doc.Bookmarks.Add($name, $doc.Range($start + $kind.Value[0], $start + $kind.Value[1])) | Out-Null
        & $way.Value $doc 3 $script:word.Selection | Out-Null
        $left = if ($doc.Bookmarks.Exists($name)) { $b = $doc.Bookmarks.Item($name); "$($b.Start - $start)-$($b.End - $start)" } else { 'gone' }
        # (step by step until the word stands again: the adding of the bookmark is a step too)
        for ($step = 0; $step -lt 5 -and $doc.Paragraphs(3).Range.Text.TrimEnd() -cne 'abBIGcd'; $step++) { $doc.Undo(1) | Out-Null }
        "$($way.Key): $left, undone $(if ($doc.Bookmarks.Exists($name)) { 'back' } else { 'not back' })"
      } finally { $doc.Close(0) }
    }
    "  $name, $($kind.Key): $($told -join '; ')"
  } }
} }
if ('comment mark' -match $Only) { Invoke-WordCase 'comment mark' {
  foreach ($size in 0, 9) {
    $doc = $script:word.Documents.Open($file, $false, $false)
    try {
      $sel = $script:word.Selection; $doc.Comments.Add((Get-Word $doc 3), 'note') | Out-Null
      if ($size) { $doc.Styles.Item(-40).Font.Size = $size }      # wdStyleCommentReference
      (Get-Word $doc 3).Select(); $sel.Delete() | Out-Null; $sel.TypeText('x'); $typed = $doc.Range($sel.Start - 1, $sel.Start); if ($typed.Text -cne 'x') { throw "not the letter: '$($typed.Text)'" }
      "  the style Comment Reference of $($doc.Styles.Item(-40).Font.Size) pt: typed $($typed.Font.Size) pt, character style '$($typed.CharacterStyle.NameLocal)'  $(Get-Xml $doc 3)"
    } finally { $doc.Close(0) }
  }
} }
if ('Enter beside the word' -match $Only) { Invoke-WordCase 'Enter beside the word' {
  $enter = { param($doc, $sel, [int]$n, [bool]$isAfter) $r = Get-Word $doc $n; $at = if ($isAfter) { $r.End } else { $r.Start }; $doc.Range($at, $at).Select(); $sel.TypeParagraph() }
  $height = { param($doc, [int]$n) $a = $doc.Paragraphs($n).Range.Start; $b = $doc.Paragraphs($n + 1).Range.Start; $doc.Range($b, $b).Information(6) - $doc.Range($a, $a).Information(6) }
  foreach ($p in $places.GetEnumerator()) { foreach ($isAfter in $false, $true) {
    Test-Act "$(if ($isAfter) { 'after' } else { 'before' }) it, $($p.Key)" $p.Value { param($doc, $n, $sel) & $enter $doc $sel $n $isAfter; Write-Host "    heights $([math]::Round((& $height $doc $n), 2)) and $([math]::Round((& $height $doc ($n + 1)), 2)) pt" } -Paragraphs 2
  } }
} }
if ('typed over paragraphs' -match $Only) { Invoke-WordCase 'typed over paragraphs' {
  $over = { param($doc, $sel, [int]$n, [int]$from, [int]$last, [int]$to, $text) $doc.Range($doc.Paragraphs($n).Range.Start + $from, $doc.Paragraphs($last).Range.Start + $to).Select(); $sel.TypeText($text) }
  Test-Act 'all of the first and a part of the next' 14 { param($doc, $n, $sel) & $over $doc $sel $n 0 ($n + 1) 1 'new' } -Paragraphs 2
  Test-Act 'all of both' 14 { param($doc, $n, $sel) & $over $doc $sel $n 0 ($n + 1) 3 'new' } -Paragraphs 2
  Test-Act 'a part of the first and of the next' 11 { param($doc, $n, $sel) & $over $doc $sel $n 3 ($n + 1) 1 'new' } -Paragraphs 2
  Test-Act 'from the end of the first' 11 { param($doc, $n, $sel) & $over $doc $sel $n 5 ($n + 1) 1 'new' } -Paragraphs 2
  Test-Act 'a word and the text after it' 3 { param($doc, $n, $sel) & $over $doc $sel $n 2 $n 7 'new' }
} }
if ('track changes on' -match $Only) { Invoke-WordCase 'track changes on' {
  foreach ($p in $places.GetEnumerator()) { Test-Act $p.Key $p.Value { param($doc, $n, $sel) $doc.TrackRevisions = $true; (Get-Word $doc $n).Select(); $sel.Delete() } }
} }
if ('undo and redo' -match $Only) { Invoke-WordCase 'undo and redo' {
  foreach ($p in $places.GetEnumerator()) {
    $doc = $script:word.Documents.Open($file, $false, $false)
    try {
      $before = Get-Xml $doc $p.Value; (Get-Word $doc $p.Value).Select(); $script:word.Selection.Delete() | Out-Null; $after = Get-Xml $doc $p.Value
      $doc.Undo(1) | Out-Null; $undone = Get-Xml $doc $p.Value; $doc.Redo(1) | Out-Null; $redone = Get-Xml $doc $p.Value
      "  $($p.Key): undo gives it back $($undone -eq $before), redo takes it $($redone -eq $after)"
    } finally { $doc.Close(0) }
  }
} }
Complete-WordCases

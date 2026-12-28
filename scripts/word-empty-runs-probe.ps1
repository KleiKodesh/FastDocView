# How high is a line with a run of 20 pt that holds no text, between text of 11 pt? And after a word of 20 pt was deleted: is its run still saved, and what size does a letter typed there get?
# Ask: scripts/ask-word.sh scripts/word-empty-runs-probe.ps1 --file empty-runs.docx (the document of scripts/make-empty-runs.py)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$names = 'text of 11 alone', 'text of 20 alone', 'empty run at the start', 'in the middle', 'at the end', 'alone', 'an empty w:t', 'lastRenderedPageBreak', 'a field: its marks and code of 20', 'in a bookmark', 'a blank of 20'
$file = Get-ChildItem "$PSScriptRoot/.." -Recurse -Filter empty-runs.docx | Select-Object -First 1 -ExpandProperty FullName
Invoke-WordCase 'empty runs in the file' {
  $doc = $script:word.Documents.Open($file, $false, $true)
  try {
    $top = { param($n) $at = $doc.Paragraphs($n).Range; $doc.Range($at.Start, $at.Start).Information(6) }
    $eleven = (& $top 2) - (& $top 1)
    "  a line of 11 pt: $eleven"
    for ($i = 0; $i -lt $names.Count; $i++) { "  $($names[$i]): $([math]::Round((& $top (2 * $i + 3)) - (& $top (2 * $i + 2)), 2)) pt" }
  } finally { $doc.Close(0) }
}
Invoke-WordCase 'a big word deleted' {
  $doc = $script:word.Documents.Open($file, $false, $false)
  try {
    $first = 2 * $names.Count + 2
    $places = 'start', 'middle', 'end', 'the whole paragraph'
    $height = { param($n) $a = $doc.Paragraphs($n).Range.Start; $b = $doc.Paragraphs($n + 1).Range.Start; [math]::Round($doc.Range($b, $b).Information(6) - $doc.Range($a, $a).Information(6), 2) }
    for ($i = 0; $i -lt 4; $i++) {
      $n = $first + 2 * $i; $range = $doc.Paragraphs($n).Range; $at = $range.Start + $range.Text.IndexOf('BIG')
      $before = & $height $n
      $doc.Range($at, $at + 3).Select(); $script:word.Selection.Delete() | Out-Null
      "  at the $($places[$i]): $before pt, deleted $(& $height $n) pt; the caret's size $($script:word.Selection.Font.Size)"
      $xml = $doc.Paragraphs($n).Range.WordOpenXML; $body = $xml.Substring($xml.IndexOf('<w:body>')); $body = $body.Substring(0, $body.IndexOf('</w:p>') + 6)
      "    its xml: $body"
      $script:word.Selection.TypeText('x')
      "    a letter typed there: $($doc.Range($at, $at + 1).Font.Size) pt"
    }
  } finally { $doc.Close(0) }
}
Complete-WordCases

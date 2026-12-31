# How high is a line that holds one object alone, and how much of it is seen? test-data/line-height/objects-alone-v1.docx: pairs of a paragraph "before" (11 pt) and one with an object of 100 pt, by the size of the paragraph's mark:
# picture 11, 48; drawn shape 11, 48; text box 11, 48; chart 11, 48; formula a/b 11, 48; picture in a line of exactly 60 pt. The height is the place of the next "before" less this one's, less one line of 11 pt.
# Its PDF as Word prints it comes back (--out): what is drawn of the picture in the exact line is read there.
# Ask: scripts/ask-word.sh scripts/word-objects-alone-probe.ps1 --file test-data/line-height/objects-alone-v1.docx --out <folder>
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$names = 'picture, 11 pt mark', 'picture, 48 pt mark', 'shape, 11 pt mark', 'shape, 48 pt mark', 'text box, 11 pt mark', 'text box, 48 pt mark', 'chart, 11 pt mark', 'chart, 48 pt mark',
  'formula, 11 pt mark', 'formula, 48 pt mark', 'picture in an exact line of 60 pt'
$path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'objects-alone-v1.docx' | Select-Object -First 1 -ExpandProperty FullName
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
Invoke-WordCase 'objects alone in a line' {
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2)), paragraphs $($doc.Paragraphs.Count), pictures and charts $($doc.InlineShapes.Count), formulas $($doc.OMaths.Count)"
    # (a text box's own paragraph is in another story: Paragraphs has the text's alone)
    $places = @(foreach ($n in 1..$doc.Paragraphs.Count) { $at = $doc.Paragraphs($n).Range; $start = $doc.Range($at.Start, $at.Start); , @($start.Information(6), $start.Information(3)) })
    for ($i = 0; $i -lt $names.Count; $i++) {
      $before = $places[2 * $i]; $after = $places[2 * $i + 2]
      "  $($names[$i]): $(if ($before[1] -eq $after[1]) { [math]::Round($after[0] - $before[0] - 12.65, 2) } else { 'over a page' }) pt"
    }
    $doc.ExportAsFixedFormat((Join-Path $out 'objects-alone-v1.pdf'), 17)
  } finally { $doc.Close(0) }
}
Complete-WordCases

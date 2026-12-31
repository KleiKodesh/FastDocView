# How high is a line that holds one object alone, where Word's answer to word-picture-line-probe.ps1 does not say: a picture of 100 pt in a line of exactly 60 pt (and how much of it is seen: the PDF as Word prints it
# comes back, --out), and a formula a/b, by its own size and the size of the paragraph's mark. Each stands between two paragraphs of 11 pt; its height is the place of the one after it less that of the one before it,
# less one line of 11 pt.
# Ask: scripts/ask-word.sh scripts/word-objects-alone-probe.ps1 --out <folder>
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.Drawing
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$picture = Join-Path $PSScriptRoot 'striped.png'
# (stripes of 10 pt, black at the top: what is cut off can be read)
$bitmap = New-Object System.Drawing.Bitmap 100, 100
foreach ($y in 0..99) { $color = if ([math]::Floor($y / 10) % 2) { [System.Drawing.Color]::Red } else { [System.Drawing.Color]::Black }; foreach ($x in 0..99) { $bitmap.SetPixel($x, $y, $color) } }
$bitmap.Save($picture, [System.Drawing.Imaging.ImageFormat]::Png); $bitmap.Dispose()
# name, kind, size of the object's run, size of the mark
$cases = @(@('picture in an exact line of 60 pt', 'exact', 11, 11), @('the same, 48 pt mark', 'exact', 48, 48), @('formula 11 pt, 11 pt mark', 'formula', 11, 11), @('formula 11 pt, 48 pt mark', 'formula', 11, 48), @('formula 48 pt, 48 pt mark', 'formula', 48, 48),
  @('formula 48 pt, 11 pt mark', 'formula', 48, 11))
Invoke-WordCase 'objects alone in a line' {
  $doc = $script:word.Documents.Add()
  try {
    $doc.Content.Text = (($cases | ForEach-Object { "before`r" + $(if ($_[1] -eq 'formula') { 'a/b' }) + "`r" }) -join '') + 'end'
    $doc.Content.Font.Name = 'Arial'; $doc.Content.Font.Size = 11
    $format = $doc.Content.ParagraphFormat; $format.SpaceBefore = 0; $format.SpaceAfter = 0; $format.LineSpacingRule = 0
    for ($i = 0; $i -lt $cases.Count; $i++) {
      $range = $doc.Paragraphs(2 * $i + 2).Range
      if ($cases[$i][1] -eq 'exact') {
        $shape = $doc.InlineShapes.AddPicture($picture, $false, $true, $doc.Range($range.Start, $range.Start)); $shape.LockAspectRatio = 0; $shape.Width = 100; $shape.Height = 100
        $format = $doc.Paragraphs(2 * $i + 2).Format; $format.LineSpacingRule = 4; $format.LineSpacing = 60
      } else {
        $text = $doc.Range($range.Start, $range.End - 1); [void]$doc.OMaths.Add($text); $doc.Paragraphs(2 * $i + 2).Range.OMaths(1).BuildUp()
      }
      $range = $doc.Paragraphs(2 * $i + 2).Range; $doc.Range($range.Start, $range.End - 1).Font.Size = $cases[$i][2]; $doc.Range($range.End - 1, $range.End).Font.Size = $cases[$i][3]
    }
    $path = Join-Path $out 'objects-alone-word.docx'; $doc.SaveAs2($path, 12)
  } finally { $doc.Close(0) }
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2)), pictures $($doc.InlineShapes.Count), formulas $($doc.OMaths.Count)"
    $places = @(foreach ($n in 1..$doc.Paragraphs.Count) { $at = $doc.Paragraphs($n).Range; $start = $doc.Range($at.Start, $at.Start); , @($start.Information(6), $start.Information(3)) })
    for ($i = 0; $i -lt $cases.Count; $i++) {
      $before = $places[2 * $i]; $after = $places[2 * $i + 2]; $range = $doc.Paragraphs(2 * $i + 2).Range
      "  $($cases[$i][0]): $(if ($before[1] -eq $after[1]) { [math]::Round($after[0] - $before[0] - 12.65, 2) } else { 'over a page' }) pt; read back: object $($doc.Range($range.Start, $range.Start + 1).Font.Size), mark $($doc.Range($range.End - 1, $range.End).Font.Size), line rule $($doc.Paragraphs(2 * $i + 2).LineSpacingRule)"
    }
    $doc.ExportAsFixedFormat((Join-Path $out 'objects-alone-word.pdf'), 17)
  } finally { $doc.Close(0) }
}
Complete-WordCases

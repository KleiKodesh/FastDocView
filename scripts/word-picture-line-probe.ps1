# How high is a line that holds only a picture, when the paragraph's mark has a font of its own size: the picture's height (LibreOffice porlay.cxx SwLineLayout::CalcLine: the mark is no part of the line),
# or that and what the mark's font has below the line? Each case stands between two paragraphs of 11 pt; its height is the place of the one after it less that of the one before it, less one line of 11 pt.
# Then FDO78292.docx: its pages, and where its first paragraphs begin (its first holds only a picture of 93.7 pt, its mark is 24 pt).
# Ask: scripts/ask-word.sh scripts/word-picture-line-probe.ps1 --file test-data/libreoffice/sw/qa/extras/ooxmlexport/data/FDO78292.docx
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.Drawing
$picture = Join-Path $PSScriptRoot 'square.png'
$bitmap = New-Object System.Drawing.Bitmap 96, 96; $bitmap.Save($picture, [System.Drawing.Imaging.ImageFormat]::Png); $bitmap.Dispose()
# name, text beside the picture, size of that text, size of the mark, font
$cases = @(@('picture alone, 11 pt mark', '', 11, 11, 'Arial'), @('picture alone, 24 pt mark', '', 24, 24, 'Arial'), @('picture alone, 48 pt mark', '', 48, 48, 'Arial'), @('picture alone, 24 pt mark, Calibri', '', 24, 24, 'Calibri'),
  @('picture and 24 pt text, 11 pt mark', 'abg', 24, 11, 'Arial'), @('picture and 11 pt text, 24 pt mark', 'abg', 11, 24, 'Arial'), @('no picture, 24 pt text and mark', 'abg', 24, 24, 'Arial'))
foreach ($mode in 15, 14) {
  Invoke-WordCase "a picture of 100 pt in its line, compatibility mode $mode" {
    $doc = $script:word.Documents.Add()
    try {
      $doc.SetCompatibilityMode($mode)
      $doc.Content.Text = (($cases | ForEach-Object { "before`r" + $_[1] + "`r" }) -join '') + 'end'
      $doc.Content.Font.Name = 'Arial'; $doc.Content.Font.Size = 11
      $format = $doc.Content.ParagraphFormat; $format.SpaceBefore = 0; $format.SpaceAfter = 0; $format.LineSpacingRule = 0
      for ($i = 0; $i -lt $cases.Count; $i++) {
        $range = $doc.Paragraphs(2 * $i + 2).Range
        $range.Font.Name = $cases[$i][4]; $range.Font.Size = $cases[$i][2]
        if ($cases[$i][0] -notlike 'no picture*') {
          $shape = $doc.InlineShapes.AddPicture($picture, $false, $true, $doc.Range($range.Start, $range.Start)); $shape.LockAspectRatio = 0; $shape.Width = 100; $shape.Height = 100
        }
        $range = $doc.Paragraphs(2 * $i + 2).Range; $doc.Range($range.End - 1, $range.End).Font.Size = $cases[$i][3]
      }
      $path = Join-Path $PSScriptRoot "picture-line-$mode.docx"; $doc.SaveAs2($path, 12)
    } finally { $doc.Close(0) }
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
      $top = { param($n) $at = $doc.Paragraphs($n).Range; $doc.Range($at.Start, $at.Start) }
      for ($i = 0; $i -lt $cases.Count; $i++) {
        $range = $doc.Paragraphs(2 * $i + 2).Range; $before = & $top (2 * $i + 1); $after = & $top (2 * $i + 3)
        # (on one page only: a height over a page's end says nothing. Arial's line of 11 pt is 12.65)
        $isOnePage = $before.Information(3) -eq $after.Information(3)
        "  $($cases[$i][0]): $(if ($isOnePage) { [math]::Round($after.Information(6) - $before.Information(6) - 12.65, 2) } else { 'over a page' }) pt; read back: pictures $($range.InlineShapes.Count), mark $($doc.Range($range.End - 1, $range.End).Font.Size)"
      }
    } finally { $doc.Close(0) }
  }
}
Invoke-WordCase 'FDO78292.docx' {
  $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'FDO78292.docx' | Select-Object -First 1 -ExpandProperty FullName
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2)); the picture $([math]::Round($doc.InlineShapes(1).Height, 2)) pt high"
    foreach ($n in 1..4) { $range = $doc.Paragraphs($n).Range; "  paragraph $n begins at $([math]::Round($doc.Range($range.Start, $range.Start).Information(6), 2))" }
    $last = $doc.Paragraphs($doc.Paragraphs.Count).Range; "  the last paragraph is on page $($last.Information(3))"
  } finally { $doc.Close(0) }
}
Complete-WordCases

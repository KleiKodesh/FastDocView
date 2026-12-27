# What size does Word give an object whose size is in percent (wp14:sizeRelH / sizeRelV), when the size saved beside it (wp:extent) is another? Printed for each object of the
# documents handed over: Word's width and height (pt), the percent and what it is of (WidthRelative, RelativeHorizontalSize), its page, and the page setup. Then the same document
# saved by Word as .rtf and .doc: the properties Word writes there, and the sizes when the .rtf's own box is made another (\shpright), so that only the percent can give them.
# Ask: scripts/ask-word.sh scripts/word-relative-size-probe.ps1 --file <a.docx> [--file <b.docx>]
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$files = @(Get-ChildItem -Path (Split-Path $PSScriptRoot), $PSScriptRoot -Recurse -Include *.docx, *.doc, *.rtf -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match 'relsize|78957|tdf115719|123243|rel-size|89165|124754|1338|1329|1336|1233|1330|120547|101826|testRTFVarious|tbrl-textbox' } | Sort-Object FullName -Unique)
"documents: $($files.Count)"
function Show-Sizes($path) {
  $opened = $script:word.Documents.Open($path, $false, $true)
  try {
    $setup = $opened.Sections(1).PageSetup
    "  page $($setup.PageWidth) x $($setup.PageHeight), margins left $($setup.LeftMargin) right $($setup.RightMargin) top $($setup.TopMargin) bottom $($setup.BottomMargin), mirror $($setup.MirrorMargins), pages $($opened.ComputeStatistics(2))"
    foreach ($place in @(@('body', $opened.Shapes), @('header', $opened.Sections(1).Headers(1).Shapes))) {
      foreach ($shape in $place[1]) { "  $($place[0]) $($shape.Name): $($shape.Width) x $($shape.Height); percent $($shape.WidthRelative) of $($shape.RelativeHorizontalSize), $($shape.HeightRelative) of $($shape.RelativeVerticalSize); page $($shape.Anchor.Information(3))" }
    }
  } finally { $opened.Close(0) }
}
$number = 0
foreach ($file in $files) {
  $number++
  Invoke-WordCase "case $number, $($file.Name)" {
    Show-Sizes $file.FullName
    if ($file.Extension -eq '.docx') {
      $rtf = Join-Path $PSScriptRoot "case$number.rtf"; $doc = Join-Path $PSScriptRoot "case$number.doc"
      $opened = $script:word.Documents.Open($file.FullName, $false, $true)
      try { $opened.SaveAs2($rtf, 6); $opened.SaveAs2($doc, 0) } finally { $opened.Close(0) }
      $text = [IO.File]::ReadAllText($rtf, [Text.Encoding]::GetEncoding(28591))
      "  rtf: " + (([regex]::Matches($text, '\\shpleft-?\d+\\shptop-?\d+\\shpright-?\d+\\shpbottom-?\d+|\{\\sn (?:pctHoriz|pctVert|sizerelh|sizerelv|fFitShapeToText)\}\s*\{\\sv [^}]*\}') | ForEach-Object { $_.Value -replace '[{}\r\n]|\\sn |\\sv ', ' ' }) -join ' ')
      # another box, and no "what it is of" in the second: only the percent gives the size
      $other = [regex]::Replace($text, '\\shpright(-?\d+)\\shpbottom(-?\d+)', { param($m) "\shpright$([int]$m.Groups[1].Value + 1000)\shpbottom$([int]$m.Groups[2].Value + 700)" })
      [IO.File]::WriteAllText($rtf, $other, [Text.Encoding]::GetEncoding(28591)); "  rtf, box 50 x 35 pt larger:"; Show-Sizes $rtf
      [IO.File]::WriteAllText($rtf, [regex]::Replace($other, '\{\\sp\s*\{\\sn sizerel[hv]\}\s*\{\\sv [^}]*\}\s*\}', ''), [Text.Encoding]::GetEncoding(28591)); "  rtf, and no sizerelh / sizerelv:"; Show-Sizes $rtf
      # the .doc: the FSPA's box is not touched here, the sizes only read back
      "  doc:"; Show-Sizes $doc
    }
  }
}
Complete-WordCases

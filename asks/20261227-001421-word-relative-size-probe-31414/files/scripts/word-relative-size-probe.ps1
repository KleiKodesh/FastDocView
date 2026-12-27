# What size does Word give an object whose size is in percent (wp14:sizeRelH / sizeRelV), when the size saved beside it (wp:extent) is another? Printed for each object of the
# documents handed over: Word's width and height (pt), the percent and what it is of (WidthRelative, RelativeHorizontalSize), and the page.
# Ask: scripts/ask-word.sh scripts/word-relative-size-probe.ps1 --file <a.docx> [--file <b.docx>]
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$files = @(Get-ChildItem -Path (Split-Path $PSScriptRoot), $PSScriptRoot -Recurse -Include *.docx -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match 'relsize|78957|tdf115719|123243|rel-size|89165|124754' } | Sort-Object FullName -Unique)
"documents: $($files.Count)"
foreach ($file in $files) {
  Invoke-WordCase $file.Name {
    $opened = $script:word.Documents.Open($file.FullName, $false, $true)
    try {
      $setup = $opened.Sections(1).PageSetup
      "  page $($setup.PageWidth) x $($setup.PageHeight), margins left $($setup.LeftMargin) right $($setup.RightMargin) top $($setup.TopMargin) bottom $($setup.BottomMargin), pages $($opened.ComputeStatistics(2))"
      foreach ($shape in $opened.Shapes) { "  $($shape.Name): $($shape.Width) x $($shape.Height); percent $($shape.WidthRelative) of $($shape.RelativeHorizontalSize), $($shape.HeightRelative) of $($shape.RelativeVerticalSize)" }
    } finally { $opened.Close(0) }
  }
}
Complete-WordCases

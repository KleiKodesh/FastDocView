# Where Word begins each line of an indented paragraph beside an object at its left (NOTES.md, "Text beside an object goes over paragraphs", difference B).
#   LINES <case> <mode>: <how many words of 6 pt each line holds>: the room it has, so where it begins. (Information(5), the place across, leaves the paragraph's own indent out.)
# Run: scripts/ask-word.sh scripts/word-indent-beside-object-probe.ps1
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$cases = [ordered]@{ plain = @(0, 0); indent = @(36, 0); hang = @(36, -18); first = @(0, 18); list = @(36, -18); wide = @(200, -18) }
foreach ($mode in 14, 15) { foreach ($name in $cases.Keys) {
  $script:mode = $mode; $script:name = $name; $script:indents = $cases[$name]
  Invoke-WordCase "$name $mode" {
    param($unused)
    $doc = $script:word.Documents.Add()
    $doc.SetCompatibilityMode($script:mode)
    $doc.Content.Text = "lead`r" + ((1..520 | ForEach-Object { 'i' }) -join ' ')
    $doc.Content.Font.Name = 'Arial'; $doc.Content.Font.Size = 12
    $doc.Content.ParagraphFormat.SpaceAfter = 0; $doc.Content.ParagraphFormat.LineSpacingRule = 0
    $text = $doc.Paragraphs(2)
    if ($script:name -eq 'list') { $text.Range.ListFormat.ApplyNumberDefault() }
    $text.LeftIndent = $script:indents[0]; $text.FirstLineIndent = $script:indents[1]
    $shape = $doc.Shapes.AddShape(1, 0, 0, 150, 60, $doc.Paragraphs(1).Range)
    $shape.WrapFormat.Type = 0; $shape.WrapFormat.Side = 0
    $shape.WrapFormat.DistanceLeft = 0; $shape.WrapFormat.DistanceRight = 9
    $shape.RelativeHorizontalPosition = 2; $shape.RelativeVerticalPosition = 2; $shape.Left = 0; $shape.Top = 0
    $doc.Repaginate()
    $lines = @(); $last = -1
    for ($i = $text.Range.Start; $i -lt $text.Range.End - 1; $i += 2) {
      $top = $doc.Range($i, $i).Information(6)
      if ($top -ne $last) { $last = $top; $lines += 0 }
      $lines[-1]++
    }
    "LINES $($script:name) $($script:mode): $($lines -join ' ')"
    if ($script:name -eq 'list') { "NUMBER '$($text.Range.ListFormat.ListString)'" }
    $doc.Close(0)
  } -Seconds 200
} }
Complete-WordCases

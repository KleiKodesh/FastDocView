# Probe: may an entry of a contents list be typed in, in Word, and is what was typed lost when the list is updated? Typed as a user types
# (Selection.TypeText) at the first, a middle and the last entry, then only the page numbers updated, then the whole list. Told, nothing asserted but the opening.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $doc = $word.Documents.Add()
  $selection = $word.Selection
  foreach ($title in 'Alpha', 'Beta', 'Gamma') { $selection.Style = $doc.Styles.Item(-2); $selection.TypeText($title); $selection.TypeParagraph() }
  $selection.HomeKey(6) | Out-Null
  $selection.TypeParagraph(); $selection.HomeKey(6) | Out-Null
  $toc = $doc.TablesOfContents.Add($selection.Range, $true, 1, 3)
  function Show($what) { "Word: ${what}: " + ($doc.TablesOfContents.Item(1).Range.Text -replace "`r", ' | ' -replace "`t", ' -> ') + "  (fields: $($doc.Fields.Count), protection: $($doc.ProtectionType))" }
  Show 'made'
  foreach ($entry in 1..3) {
    $range = $doc.TablesOfContents.Item(1).Range.Paragraphs.Item($entry).Range
    $selection.SetRange($range.Start, $range.Start); $selection.MoveRight(1, 2) | Out-Null
    try { $selection.TypeText('X'); Show "typed X in entry $entry" } catch { "Word: typing in entry $entry refused: $($_.Exception.Message)" }
  }
  $path = Join-Path (Get-Location) 'contents-typed.docx'
  $doc.SaveAs2($path, 16); $doc.Close(0)
  $doc = $word.Documents.Open($path, $false, $false, $false)
  Show 'saved and opened again'
  $doc.TablesOfContents.Item(1).UpdatePageNumbers(); Show 'page numbers updated'
  $doc.TablesOfContents.Item(1).Update(); Show 'whole list updated'
  $doc.Close(0)
} finally { $word.Quit(0) }

# OUR copy of a table, and of paragraphs, pasted in Word: the clipboard HTML --cell-selection wrote (as Chromium puts it on the Windows clipboard), against the same as Word reads it in the file.
#   scripts/ask-word.sh scripts/word-paste-ours-check.ps1 --file TestOutput/package-save/cell-selection-copied.docx --file TestOutput/package-save/cell-selection-copied-left.html --file TestOutput/package-save/cell-selection-copied-hebrew.html --file TestOutput/package-save/cell-selection-copied-lines-left.docx --file TestOutput/package-save/cell-selection-copied-lines-left.html --file TestOutput/package-save/cell-selection-copied-lines-hebrew.docx --file TestOutput/package-save/cell-selection-copied-lines-hebrew.html
# Through the API (Selection.Paste): not a real key press. Exit 1: something of the table is other than in the file, beyond what $known names.
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
function Find([string]$name) { (Get-ChildItem -Recurse -Filter $name | Select-Object -First 1).FullName }
function Set-Html([string]$html) {      # CF_HTML, its offsets in bytes of UTF-8
  $utf8 = New-Object Text.UTF8Encoding $false
  $before = "<html>`r`n<body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body>`r`n</html>"
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
  $start = ($head -f 0, 0, 0, 0).Length; $from = $start + $before.Length; $to = $from + $utf8.GetByteCount($html)
  $bytes = $utf8.GetBytes(($head -f $start, ($to + $after.Length), $from, $to) + $before + $html + $after)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, $bytes)))
  [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
function Facts($table) {
  $facts = [ordered]@{}
  $xml = $table.Range.WordOpenXML
  $facts['table style'] = $table.Style.NameLocal
  # (the direction from the XML: TableDirection says left to right of a right-to-left table just opened)
  $facts['table'] = "right to left $($xml -match '<w:bidiVisual/>'), alignment $($table.Rows.Alignment)"
  foreach ($cell in $table.Range.Cells) {
    $at = "$($cell.RowIndex),$($cell.ColumnIndex)"
    $facts["$at text"] = ($cell.Range.Text -replace "`r`a$", '') -replace "`r", '/'
    $facts["$at width"] = [string][math]::Round($cell.Width); $facts["$at colour"] = [string]$cell.Shading.BackgroundPatternColor; $facts["$at vertical"] = [string]$cell.VerticalAlignment
    $facts["$at margins"] = ($cell.TopPadding, $cell.RightPadding, $cell.BottomPadding, $cell.LeftPadding | ForEach-Object { [math]::Round($_, 1) }) -join ' '
    $facts["$at height"] = "$($cell.HeightRule) $([math]::Round($cell.Height))"
    $facts["$at borders"] = (-1, -2, -3, -4 | ForEach-Object { $b = $cell.Borders.Item($_); "$($b.LineStyle)/$($b.LineWidth)/$($b.Color)" }) -join ' '
    $n = 0; foreach ($p in $cell.Range.Paragraphs) { $n++; $f = $p.Range.Font
      $facts["$at paragraph $n"] = "alignment $($p.Alignment) order $($p.ReadingOrder) before $($p.SpaceBefore) after $($p.SpaceAfter) line $($p.LineSpacingRule) $($p.LineSpacing)"
      if ($p.Range.Text.Trim("`r", "`a")) { $facts["$at letters $n"] = "$($f.Name) $($f.Size) bold $($f.Bold) italic $($f.Italic) colour $($f.Color)" } }
  }
  $facts['header row'] = [string]($xml -match '<w:tblHeader/>'); $facts['merged down'] = [string]([regex]::Matches($xml, '<w:vMerge').Count)
  $facts
}
function Lines($range) {
  $n = 0
  foreach ($p in $range.Paragraphs) { $n++; $f = $p.Format; $letters = $p.Range; [void]$letters.MoveEnd(1, -1); $l = $letters.Font      # (without its mark, which a copy does not have)
    $style = $p.Style.NameLocal
    [pscustomobject]@{ Style = $style; Placing = "order $($f.ReadingOrder) alignment $($f.Alignment) left $([math]::Round($f.LeftIndent)) right $([math]::Round($f.RightIndent, 1)) first $([math]::Round($f.FirstLineIndent)) line $($f.LineSpacingRule) $([math]::Round($f.LineSpacing, 1)) before $($f.SpaceBefore) after $($f.SpaceAfter) label '$($p.Range.ListFormat.ListString)'"
      Letters = "$($l.NameAscii) / $($l.NameBi), shown $($l.Name), $($l.Size) / $($l.SizeBi) bold $($l.Bold) / $($l.BoldBi) italic $($l.Italic) / $($l.ItalicBi) colour $($l.Color)" } }
}
$known = @('^table style$')      # the style's look comes with the cells (NOTES.md: what its name would take)
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0; $wrong = 0
try {
  $file = $word.Documents.Open((Find 'cell-selection-copied.docx'), $false, $true)
  $number = 0
  foreach ($name in 'left', 'hebrew') {
    $number++; $wanted = Facts $file.Tables($number)
    $new = $word.Documents.Add(); $new.Content.Text = "x`rabcd`ry"; $new.Activate(); $word.Selection.SetRange(4, 4)
    Set-Html ([IO.File]::ReadAllText((Find "cell-selection-copied-$name.html"))); $word.Selection.Paste()
    "${name}: tables $($new.Tables.Count), text $($new.Content.Text -replace "`r`a", '|' -replace "`r", '/')"
    if ($new.Tables.Count -ne 1) { $wrong++; $new.Close(0); continue }
    $got = Facts $new.Tables(1)
    foreach ($key in $wanted.Keys) { if ("$($got[$key])" -ne $wanted[$key]) { $isKnown = @($known | Where-Object { $key -match $_ }).Count; if (-not $isKnown) { $wrong++ }; "  $(if ($isKnown) { 'known' } else { 'OTHER' }) $key : in the file $($wanted[$key]); pasted $($got[$key])" } }
    foreach ($key in $got.Keys) { if (-not $wanted.Contains($key)) { $wrong++; "  OTHER $key : not in the file; pasted $($got[$key])" } }
    "  $($wanted.Count) facts"
    $new.Close(0)
  }
  $file.Close(0)
  foreach ($way in 'Ctrl+V', 'Keep Source Formatting') { foreach ($name in 'lines-left', 'lines-hebrew', 'letters') {
    $file = $word.Documents.Open((Find "cell-selection-copied-$name.docx"), $false, $true); $wanted = @(Lines $file.Content)
    $new = $word.Documents.Add(); $new.Activate()
    # with Ctrl+V a style the document has is that document's, as with Word's own copy (scripts/word-copied-headings-probe.ps1): made as the file's
    if ($way -eq 'Ctrl+V') { foreach ($id in -1, -2) { $new.Styles.Item($id).ParagraphFormat = $file.Styles.Item($id).ParagraphFormat; $new.Styles.Item($id).Font = $file.Styles.Item($id).Font } }
    Set-Html ([IO.File]::ReadAllText((Find "cell-selection-copied-$name.html"))); if ($way -eq 'Ctrl+V') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
    $got = @(Lines $new.Content); "${name}, ${way}: $($wanted.Count) paragraphs in the file, $($got.Count) pasted"
    for ($i = 0; $i -lt $wanted.Count; $i++) {
      if ($way -eq 'Ctrl+V' -and $got[$i].Style -ne $wanted[$i].Style) { $wrong++; "  OTHER style $($i + 1) : in the file $($wanted[$i].Style); pasted $($got[$i].Style)" }
      # (Word reads a list item's space after with Ctrl+V alone: NOTES.md)
      $label = [regex]" after \S+ (?=label '.+')"
      if ($way -ne 'Ctrl+V' -and $got[$i].Placing -ne $wanted[$i].Placing -and $label.Replace($got[$i].Placing, ' ') -eq $label.Replace($wanted[$i].Placing, ' ')) { "  known, the space after a list item: $($i + 1)"; $got[$i].Placing = $wanted[$i].Placing }
      if ($got[$i].Placing -ne $wanted[$i].Placing) { $wrong++; "  OTHER paragraph $($i + 1) : in the file $($wanted[$i].Placing); pasted $($got[$i].Placing)" }
      if ($got[$i].Letters -ne $wanted[$i].Letters) { $wrong++; "  OTHER letters $($i + 1) : in the file $($wanted[$i].Letters); pasted $($got[$i].Letters)" } }
    $new.Close(0); $file.Close(0)
  } }
} finally { $word.Quit(0) }
"$wrong other than in the file"
exit [int]($wrong -gt 0)

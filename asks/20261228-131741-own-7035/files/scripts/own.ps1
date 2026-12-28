# OUR copy of a table pasted in Word: the clipboard HTML --cell-selection wrote (as Chromium puts it on the Windows clipboard), against the same table as Word reads it in the file.
#   scripts/ask-word.sh scripts/word-paste-ours-check.ps1 --file TestOutput/package-save/cell-selection-copied.docx --file TestOutput/package-save/cell-selection-copied-left.html --file TestOutput/package-save/cell-selection-copied-hebrew.html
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
  $xml = $table.Range.WordOpenXML      # (asked first: before it Word tells a table just opened to run left to right)
  $facts['table'] = "style $($table.Style.NameLocal), right to left $($table.TableDirection -eq 0), alignment $($table.Rows.Alignment)"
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
$known = @()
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
    $x = $new.Tables(1).Range.WordOpenXML; "     PASTED tcMar $(([regex]::Matches($x, '<w:tcMar>.*?</w:tcMar>') | ForEach-Object Value) -join ' | ')"
    $new.Close(0)
    $x = $file.Tables($number).Range.WordOpenXML; "     FILE tcMar $(([regex]::Matches($x, '<w:tcMar>.*?</w:tcMar>') | ForEach-Object Value) -join ' | ')"
    $file.Tables($number).Range.Copy()
    $h = [Windows.Forms.Clipboard]::GetData('HTML Format'); if ($h -is [IO.Stream]) { $h = (New-Object IO.StreamReader $h).ReadToEnd() }
    $h = $h.Substring($h.IndexOf('<!--StartFragment-->')) -replace '\s+', ' '
    foreach ($m in [regex]::Matches($h, '<td.*?</td>')) { "     WORD $($m.Value)" }
  }
  $file.Close(0)
} finally { $word.Quit(0) }
"$wrong other than in the file"
exit [int]($wrong -gt 0)

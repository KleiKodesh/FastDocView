# What Word makes of the Pages view's own copy (the app's fastDocViewSelectedDrawing.ts copiedHtml): each file of test-data/copied-html (written by the app's
# e2e-hosted/page-edge/edge.mjs, SAVE_COPIES) is put on the clipboard as Chromium puts it (CF_HTML, the whole string between the fragment marks) and
# pasted between "BEFORE" and "AFTER" of one line. A part of one paragraph must stay in that line; a table must be a table.
#   word-automation-probe.yml, script: scripts/word-copied-html-probe.ps1
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
function ConvertTo-CfHtml([string]$html) {
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
  $before = "<html><body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body></html>"
  $size = { param($text) [Text.Encoding]::UTF8.GetByteCount($text) }
  $start = & $size ($head -f 0, 0, 0, 0); $from = $start + (& $size $before); $to = $from + (& $size $html)
  return ($head -f $start, ($to + (& $size $after)), $from, $to) + $before + $html + $after
}
$failed = 0; $made = 0
$files = @(Get-ChildItem (Join-Path $PSScriptRoot '../test-data/copied-html') -Filter *.html)
function Check([string]$name, [bool]$isRight, $was) { if (-not $isRight) { $script:failed++ }; "{0} {1}: {2}" -f $(if ($isRight) { 'ok  ' } else { 'FAIL' }), $name, $was }
$word = New-Object -ComObject Word.Application
$word.DisplayAlerts = 0
try {
  foreach ($file in $files) {
    $document = $word.Documents.Add()
    $document.Range().Text = 'BEFOREAFTER'
    $data = New-Object Windows.Forms.DataObject
    $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes((ConvertTo-CfHtml ([IO.File]::ReadAllText($file.FullName)))))))
    [Windows.Forms.Clipboard]::SetDataObject($data, $true, 10, 200)
    $document.Range(6, 6).PasteAndFormat(16)      # wdFormatOriginalFormatting
    $text = $document.Range().Text -replace "`r", '|' -replace "`a", '#'
    "== $($file.BaseName): $($document.Paragraphs.Count) paragraphs, $($document.Tables.Count) tables: $text"
    switch ($file.BaseName) {
      'one-run' {
        Check 'stays in its line' ($document.Paragraphs.Count -eq 1) $document.Paragraphs.Count
        $run = $document.Range(8, 9)
        Check 'bold and red' ($run.Bold -ne 0 -and $run.Font.Color -eq 255) "$($run.Bold) $($run.Font.Color)"
      }
      'two-paragraphs' {
        $first = $document.Range(8, 9)
        Check 'bold, red, centred' ($first.Bold -ne 0 -and $first.Font.Color -eq 255) "$($first.Bold) $($first.Font.Color) $($first.ParagraphFormat.Alignment)"
        Check 'paragraphs' ($text -match 'w59\|next') $text
      }
      'table' { Check 'one table of 7 rows' ($document.Tables.Count -eq 1 -and $document.Tables.Item(1).Rows.Count -eq 7) $document.Tables.Count }
      'blanks' {
        Check 'stays in its line' ($document.Paragraphs.Count -eq 1) $document.Paragraphs.Count
        Check 'double blanks and the tab' ($text -match "BEFORE  two`tthree  AFTER") ($text -replace "`t", '<tab>')
        $run = $document.Range(9, 10)
        Check 'underlined, shaded' ($run.Underline -eq 1) "underline $($run.Underline), shading $($run.Shading.BackgroundPatternColor), highlight $($run.HighlightColorIndex)"
      }
      'two-blanks' { Check 'double blanks and the tab' ($text -match "one  two\|three  four`tfive") ($text -replace "`t", '<tab>') }
      # (a no-break space is not a blank: a match has real ones)
      'edge-blanks' { Check 'one blank at each end, two tabs' ($text -match "BEFORE two`t`tthree AFTER") ($text -replace "`t", '<tab>') }
      'line-blanks' { Check "one blank at the lines' ends" ($text -match " one \| two `t three \|?") ($text -replace "`t", '<tab>') }
      'cell' { Check 'letters in the line, no table' ($document.Tables.Count -eq 0 -and $text -match 'BEFOREowAFTER') "$($document.Tables.Count) $text" }
      'list-item' { Check 'one line end after the item' ($text -match 'item one\|after  it') $text }
      'one-page' { Check 'nothing but the text' ($text -match 'BEFOREab\|cd') $text }
      default { Check 'has a check here' $false $file.Name }
    }
    $document.Close(0)
    $made++
  }
} finally { $word.Quit(0) }
"CASES made $made of $($files.Count)"      # (word-probe-made.ps1)
if ($failed) { "$failed FAILED"; exit 1 }
'ALL PASSED'

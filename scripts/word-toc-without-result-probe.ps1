# What Word shows on opening for a contents list saved without a result (test-data/toc-without-result): between BEFORE and AFTER, with two headings after.
#   plain: the field alone; update: settings.xml w:updateFields; dirty: w:dirty on the field.
# LibreOffice shows one empty line for all three (24.2, to text). Word would ask about w:updateFields; hidden with its messages off (Start-ProbeWord) it
# asks nothing, so "update" tells what it does by itself then, not what a user who answers Yes sees.
#   word-automation-probe.yml, script: scripts/word-toc-without-result-probe.ps1
. "$PSScriptRoot/word-probe-cases.ps1"
$files = @(Get-ChildItem (Join-Path $PSScriptRoot '../test-data/toc-without-result') -Filter *.docx)
if ($files.Count -ne 3) { throw "3 files expected, found $($files.Count)" }
foreach ($file in $files) {
  Invoke-WordCase $file.BaseName {
    param($doc)
    $opened = $script:word.Documents.Open($file.FullName, $false, $true)
    if ($null -eq $opened) { throw 'Word did not open it' }
    "pages: $($opened.ComputeStatistics(2)), paragraphs: $($opened.Paragraphs.Count), fields: $($opened.Fields.Count), DisplayAlerts: $($script:word.DisplayAlerts)"
    foreach ($paragraph in $opened.Paragraphs) { "  page $($paragraph.Range.Information(3)), $($paragraph.Style.NameLocal): [$($paragraph.Range.Text -replace '[\x00-\x1f]', '|')]" }
    foreach ($field in $opened.Fields) { "  field [$($field.Code.Text)] result [$($field.Result.Text)]" }
  }
}
Complete-WordCases

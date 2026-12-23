# Real Word on the harness's list-*.docx (DocxListNumberingTest): the number Word shows for each paragraph outside a table, against
# TestOutput\package-save\list-numbers-expected.txt (file|number|number...; "-": no number); each opens without repair.
# Run in GitHub Actions: word-automation-probe.yml, input harness = --paragraph-format, input script = scripts/word-list-check.ps1.
param([string]$Folder = 'TestOutput\package-save')
$ErrorActionPreference = 'Stop'
$lines = @(Get-Content (Join-Path $Folder 'list-numbers-expected.txt') -Encoding UTF8 | Where-Object { $_ })
if ($lines.Count -lt 20) { throw "only $($lines.Count) files to check" }
$word = New-Object -ComObject Word.Application
$failed = 0
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  foreach ($line in $lines) {
    $file, $wanted = $line -split '\|'
    $doc = $word.Documents.Open((Resolve-Path (Join-Path $Folder $file)).Path, $false, $true, $false)
    try {
      $got = @(foreach ($p in $doc.Paragraphs) { if (!$p.Range.Information(12)) { if ($p.Range.ListFormat.ListType -eq 0) { '-' } else { $p.Range.ListFormat.ListString } } })
      # the file's own empty last paragraph is not named
      $got = @($got | Select-Object -First @($wanted).Count)
      $same = ($got -join '|') -eq (@($wanted) -join '|')
      if (!$same) { $failed++ }
      "$(if ($same) { 'PASS' } else { 'FAIL' })  $file  Word: $($got -join ' ')$(if (!$same) { "  ours: $(@($wanted) -join ' ')" })"
    } finally { $doc.Close(0) }
  }
} finally { $word.Quit(0) }
if ($failed) { throw "Word: $failed of $($lines.Count) files have other numbers than ours" }
"Word: PASS ($($lines.Count) files' numbers as ours, opened without repair)"

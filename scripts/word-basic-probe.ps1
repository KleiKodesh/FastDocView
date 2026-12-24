# Does Word work by COM on this machine (word-automation-probe.yml without an input script): a new document and an existing one, saved and exported.
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$sample = (Resolve-Path "$PSScriptRoot/../test-data/apache-poi/52288.docx").Path
function Step([string]$name, [scriptblock]$body) { $time = [Diagnostics.Stopwatch]::StartNew(); & $body; "  $name ($([int]$time.Elapsed.TotalMilliseconds) ms)" }

Invoke-WordCase 'new document' { param($doc)
  Step 'type text' { $doc.Content.Text = 'probe text' }
  Step 'SaveAs2 .docx' { $doc.SaveAs2((Join-Path $out 'new.docx'), 16) }
  Step 'ExportAsFixedFormat PDF' { $doc.ExportAsFixedFormat((Join-Path $out 'new.pdf'), 17) }
}
Invoke-WordCase 'existing document' {
  Step 'open read-only' { $script:existing = $script:word.Documents.Open($sample, $false, $true) }
  Step 'SaveAs2 PDF' { $script:existing.SaveAs2((Join-Path $out 'sample-saveas.pdf'), 17) }
  Step 'ExportAsFixedFormat PDF' { $script:existing.ExportAsFixedFormat((Join-Path $out 'sample-export.pdf'), 17) }
  Step 'SaveAs2 .doc' { $script:existing.SaveAs2((Join-Path $out 'sample.doc'), 0) }
  Step 'close' { $script:existing.Close(0) }
}
'--- output files:'
Get-ChildItem $out | ForEach-Object { '{0,10}  {1}' -f $_.Length, $_.Name }
Complete-WordCases

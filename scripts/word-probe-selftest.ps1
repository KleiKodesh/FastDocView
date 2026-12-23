# Proves that word-automation-probe.yml is red or green as it must be; input script = scripts/word-probe-selftest.ps1 -Mode <mode>.
#   retry: a case that fails once, one whose Word is closed by the time limit, and one after Word was open for a minute: all made (green)
#   fails: a case that never can be made (red)                         missing: a probe that stops before its last line (red)
#   exit : a probe that ends with exit 1 after all its cases (red)     throw  : one that stops by an error (red)
param([Parameter(Mandatory)][ValidateSet('retry', 'fails', 'missing', 'exit', 'throw')][string]$Mode)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$script:tries = 0
Invoke-WordCase 'plain' { param($doc) $doc.Content.Text = 'plain'; "text $($doc.Content.Text.Trim())" }
if ($Mode -eq 'throw') { throw 'stopped on purpose' }
if ($Mode -eq 'missing') { Stop-ProbeWord; return }
Invoke-WordCase 'second' { param($doc)
  $script:tries++
  if ($Mode -eq 'fails' -or ($Mode -eq 'retry' -and $script:tries -eq 1)) { throw "on purpose, try $script:tries" }
  $doc.Content.Text = 'second'; "text $($doc.Content.Text.Trim())" }
if ($Mode -eq 'retry') {
  $script:tries = 0
  Invoke-WordCase 'time-limit' -Seconds 10 { param($doc) $script:tries++; if ($script:tries -eq 1) { Start-Sleep 15 }; $doc.Content.Text = 'limit'; "text $($doc.Content.Text.Trim())" }
  $opened = $script:wordId
  Start-Sleep 60
  Invoke-WordCase 'after-a-minute' { param($doc) $doc.Content.Text = 'later'; "text $($doc.Content.Text.Trim()), the same Word: $($script:wordId -eq $opened)" }
}
Complete-WordCases
if ($Mode -eq 'exit') { exit 1 }

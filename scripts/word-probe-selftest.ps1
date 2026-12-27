# Proves that an ask (scripts/word-open.ps1) is red or green as it must be: scripts/ask-word.sh scripts/word-probe-selftest.ps1 -Mode <mode>.
#   retry: a case that fails once, two whose Word is closed by the time limit (one only reads, which gives no
#          error), and one after Word was open for a minute: all made (green)
#   fails: a case that never can be made (red)                         missing: a probe that stops before its last line (red)
#   exit : a probe that ends with exit 1 after all its cases (red)     throw  : one that stops by an error (red)
#   silent: a probe that prints nothing (red)                         exit0  : one that ends with exit 0 before its first case (red)
#   continue: a case with an error PowerShell goes on after, in a probe that does not ask it to stop (red)
param([Parameter(Mandatory)][ValidateSet('retry', 'fails', 'missing', 'exit', 'throw', 'silent', 'exit0', 'continue')][string]$Mode)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
if ($Mode -eq 'silent') { return }
if ($Mode -eq 'exit0') { 'before the first case'; exit 0 }
if ($Mode -eq 'continue') { $ErrorActionPreference = 'Continue' }
$script:tries = 0
Invoke-WordCase 'plain' { param($doc) $doc.Content.Text = 'plain'; "text $($doc.Content.Text.Trim())" }
if ($Mode -eq 'throw') { throw 'stopped on purpose' }
if ($Mode -eq 'missing') { return }
Invoke-WordCase 'second' { param($doc)
  $script:tries++
  if ($Mode -eq 'fails' -or ($Mode -eq 'retry' -and $script:tries -eq 1)) { throw "on purpose, try $script:tries" }
  if ($Mode -eq 'continue') { Write-Error "on purpose, try $script:tries" }
  $doc.Content.Text = 'second'; "text $($doc.Content.Text.Trim())" }
if ($Mode -eq 'retry') {
  $script:tries = 0
  Invoke-WordCase 'time-limit' -Seconds 10 { param($doc) $script:tries++; if ($script:tries -eq 1) { Start-Sleep 15 }; $doc.Content.Text = 'limit'; "text $($doc.Content.Text.Trim())" }
  $script:tries = 0
  Invoke-WordCase 'only-reads' -Seconds 10 { param($doc) $script:tries++; if ($script:tries -eq 1) { Start-Sleep 15 }; "text [$($doc.Content.Text)] try $script:tries" }
  if ($script:tries -lt 2) { throw 'A Word that was closed gave a made case.' }
  $opened = $script:wordId
  Start-Sleep 60
  Invoke-WordCase 'after-a-minute' { param($doc) $doc.Content.Text = 'later'; "text $($doc.Content.Text.Trim()), the same Word: $($script:wordId -eq $opened)" }
}
Complete-WordCases
if ($Mode -eq 'exit') { exit 1 }

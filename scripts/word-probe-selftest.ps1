# Proves that word-automation-probe.yml is red or green as it must be; input script = scripts/word-probe-selftest.ps1 -Mode <mode>.
#   retry: a case that fails once and is made by a new Word (green)    fails: one that never can be (red)
#   exit : a probe that ends with exit 1 after all its cases (red)     throw: one that stops by an error (red)
param([Parameter(Mandatory)][ValidateSet('retry', 'fails', 'exit', 'throw')][string]$Mode)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$script:tries = 0
Invoke-WordCase 'plain' { param($doc) $doc.Content.Text = 'plain'; "text $($doc.Content.Text.Trim())" }
if ($Mode -eq 'throw') { throw 'stopped on purpose' }
Invoke-WordCase 'second' { param($doc)
  $script:tries++
  if ($Mode -eq 'fails' -or ($Mode -eq 'retry' -and $script:tries -eq 1)) { throw "on purpose, try $script:tries" }
  $doc.Content.Text = 'second'; "text $($doc.Content.Text.Trim())" }
Complete-WordCases
if ($Mode -eq 'exit') { exit 1 }

# Fails when a Word probe's output (word-automation-probe.yml) shows a case that was not made: a green run then says that every case
# the probe came to was made (one of the older probes named here: only that it did not stop by an error).
#   "CASE <name> FAILED" or "CASE <name> try <k> FAILED" fails, unless a line "CASE <name> made" (a later try) comes after it;
#   a line that starts with "FAILED" or "FAIL" fails too (probes with headings of their own): an answer Word is meant to refuse prints another word;
#   the output must hold "CASES made <n> of <m>", n = m and m above 0. Only the older probes named here may do without, with a warning.
param([Parameter(Mandatory)][string]$Log, [string]$Probe = '')
$ErrorActionPreference = 'Stop'
$older = @{
  'word-home-probe.ps1'   = 'it prints what Word answers or refuses, without cases, and stops at an error of its own'
  'word-indent-probe.ps1' = 'it prints what Word answers, an error as "refused" too, without cases, and stops when Word gives no document'
  'word-indent-check.ps1' = 'it counts its paragraphs itself and stops with an error when one is wrong or missing'
  'openxml-validate.ps1'  = 'it uses no Word, and stops with an error when a file is wrong or none is there'
  'indent-speed-compare.ps1' = 'it uses no Word, it measures; a command that fails stops it'
}
$reason = if ($Probe) { $older[(Split-Path $Probe -Leaf)] }
$failed = [ordered]@{}; $empty = $true; $made = $null; $other = @()
$lines = if (Test-Path -LiteralPath $Log) { Get-Content -LiteralPath $Log }      # no file: the probe printed nothing
foreach ($line in $lines) {
  if ($line.Trim()) { $empty = $false }
  if ($line -match '^\s*CASE (.+?)( try \d+)? FAILED\b') { $failed[$Matches[1]] = $line.Trim() }
  elseif ($line -match '^\s*CASE (.+?) made\s*$') { $failed.Remove($Matches[1]) }
  elseif ($line -match '^\s*FAIL(ED)?\b') { $other += $line.Trim() }
  elseif ($line -match '^\s*CASES made (\d+) of (\d+)\s*$') { $made = [int]$Matches[1], [int]$Matches[2] }
}
$problems = @($failed.Values) + $other
if ($made) { if ($made[0] -ne $made[1] -or $made[1] -eq 0) { $problems += "only $($made[0]) of $($made[1]) cases were made" } }
elseif ($empty -or -not $reason) { $problems += 'the line "CASES made n of m" is missing' }
else { "::warning::No line `"CASES made n of m`", so not checked here whether every case was made: $reason." }
if ($problems) { throw "The probe did not make all its cases:`n$($problems -join "`n")" }

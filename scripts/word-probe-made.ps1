# Fails when a Word probe's output (word-automation-probe.yml) shows a case that was not made: a green run is then a proof that all were.
#   "CASE <name> FAILED" or "CASE <name> try <k> FAILED" fails, unless a line "CASE <name> made" (a later try) comes after it;
#   a line that starts with "FAILED" or "FAIL" fails too (probes with headings of their own): an answer Word is meant to refuse prints another word;
#   a probe with cases ("CASE <name>" lines) must end with "CASES made <n> of <m>", n = m and m above 0. One without says so in a warning.
param([Parameter(Mandatory)][string]$Log)
$ErrorActionPreference = 'Stop'
$failed = [ordered]@{}; $holdsCases = $false; $made = $null; $other = @()
foreach ($line in Get-Content -LiteralPath $Log) {
  if ($line -match '^[=\s]*CASE \S') { $holdsCases = $true }
  if ($line -match '^\s*CASE (.+?)( try \d+)? FAILED\b') { $failed[$Matches[1]] = $line.Trim() }
  elseif ($line -match '^\s*CASE (.+?) made\s*$') { $failed.Remove($Matches[1]) }
  elseif ($line -match '^\s*FAIL(ED)?\b') { $other += $line.Trim() }
  elseif ($line -match '^\s*CASES made (\d+) of (\d+)\s*$') { $made = [int]$Matches[1], [int]$Matches[2] }
}
$problems = @($failed.Values) + $other
if ($made) { if ($made[0] -ne $made[1] -or $made[1] -eq 0) { $problems += "only $($made[0]) of $($made[1]) cases were made" } }
elseif ($holdsCases) { $problems += 'the line "CASES made n of m" is missing' }
else { '::warning::This probe prints no "CASE" lines: whether every case was made is not checked here.' }
if ($problems) { throw "The probe did not make all its cases:`n$($problems -join "`n")" }

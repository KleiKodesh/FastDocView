# A slow installation beside a job's next steps, in place of before them:
#   ./scripts/beside.ps1 -Begin scripts/install-word.ps1, scripts/install-libreoffice.ps1      starts them, one after the other, in a process of its own, and returns
#   ./scripts/beside.ps1 -Wait scripts/install-word.ps1          waits for that one, prints what it said and how long it took; red when it was
# One script after the other, never two at once: Windows installs one thing at a time.
param([string[]]$Begin, [string]$Wait, [int]$Minutes = 40, [string]$Run)
$ErrorActionPreference = 'Stop'
$folder = Join-Path $env:RUNNER_TEMP 'beside'
function FileOf([string]$script, [string]$kind) { Join-Path $folder "$([IO.Path]::GetFileNameWithoutExtension($script)).$kind" }

if ($Begin) {
  New-Item -ItemType Directory -Force $folder | Out-Null
  foreach ($one in $Begin) { if (-not (Test-Path $one)) { throw "no script $one" }; '' > (FileOf $one 'begun') }
  # a window of its own, hidden: it holds none of this step's streams, which the runner would wait for
  Start-Process pwsh -WindowStyle Hidden -WorkingDirectory (Get-Location).Path -ArgumentList '-NoProfile', '-File', "`"$PSCommandPath`"", '-Run', "`"$($Begin -join '|')`""
  "begun: $($Begin -join ', ')"
  exit 0
}

if ($Run) {
  foreach ($one in $Run -split '\|') {
    $clock = [Diagnostics.Stopwatch]::StartNew(); $code = 1
    try { & pwsh -NoProfile -File $one *> (FileOf $one 'said'); $code = $LASTEXITCODE } catch { "$_" >> (FileOf $one 'said') }
    # written whole under another name first: the one who waits never reads half of it
    "$code $([int]$clock.Elapsed.TotalSeconds)" > (FileOf $one 'ending'); Move-Item (FileOf $one 'ending') (FileOf $one 'ended')
  }
  exit 0
}

if (-not (Test-Path (FileOf $Wait 'begun'))) { throw "$Wait was not begun" }
$clock = [Diagnostics.Stopwatch]::StartNew(); $ended = FileOf $Wait 'ended'
while (-not (Test-Path $ended) -and $clock.Elapsed.TotalMinutes -lt $Minutes) { Start-Sleep -Milliseconds 500 }
if (Test-Path (FileOf $Wait 'said')) { Get-Content (FileOf $Wait 'said') }
if (-not (Test-Path $ended)) { Write-Output "::error::$Wait is not done after $Minutes minutes"; exit 1 }
$code, $seconds = (Get-Content $ended) -split ' '
"$Wait took $seconds s, waited for here $([int]$clock.Elapsed.TotalSeconds) s, exit code $code"
exit [int]$code

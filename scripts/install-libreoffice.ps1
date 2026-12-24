# LibreOffice on the runner: up to three tries, 30 s apart (its download fails now and then). A failed try prints what Chocolatey said. Red when all fail,
# or when soffice.exe is not there. A step's own timeout-minutes is the limit of all tries together.
$exe = 'C:\Program Files\LibreOffice\program\soffice.exe'
$ErrorActionPreference = 'Continue'
foreach ($try in 1..3) {
  $clock = [Diagnostics.Stopwatch]::StartNew()
  $said = choco install libreoffice-fresh -y --no-progress 2>&1 | Out-String
  $code = $LASTEXITCODE
  # 3010 and 1641: installed, a restart is asked for
  if ($code -in 0, 3010, 1641 -and (Test-Path $exe)) {
    "LibreOffice $((Get-Item $exe).VersionInfo.ProductVersion), try $try, $([int]$clock.Elapsed.TotalSeconds) s"
    exit 0
  }
  "--- try ${try}: choco exit $code after $([int]$clock.Elapsed.TotalSeconds) s, soffice.exe there: $(Test-Path $exe)"
  $said
  if ($try -lt 3) { Start-Sleep -Seconds 30 }
}
Write-Output '::error::LibreOffice could not be installed in three tries (the output of each is above)'
exit 1

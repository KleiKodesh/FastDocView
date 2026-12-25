# Word that may hang, for a script with many steps: dot-sourced by it. The steps are made in a process of their own, watched from outside: a call into a Word that
# hangs does not come back, and closing that Word did not always free the script that waited (run 51543554663: one hour in one call).
#   Invoke-Watched -Names $names -Folder $folder [-Seconds 60]    in the script as it was started: runs the script again with -From <number> -Folder <folder>, up to its last
#                       step; one that stopped it is made once more, then left out, and the next goes on. Prints "CASES made n of m" (word-probe-made.ps1).
#   Start-Steps -From $From -Folder $folder; while (($number = Next-Step) -lt $names.Count) { "CASE ..."; ...; "CASE ... made" }; Stop-Steps      in the process of the steps
#   Set-Beat 'what'     before each call into Word: printed, so the log says where it hung, and the time starts again. A Word is stopped after -Seconds without one,
#                       the steps' process half as long after that
#   Leave-Out           this step cannot be made: not made again. An error ends the process (exit 1): made once more in a new Word.
#   Get-LeftOut         the numbers of the steps that were not made
# $script:word is the Word in use, hidden and without messages; the script's two parameters: param([int]$From = -1, [string]$Folder)

function Get-LeftOut { @(if (Test-Path (Join-Path $script:watchFolder 'left-out.txt')) { Get-Content (Join-Path $script:watchFolder 'left-out.txt') | ForEach-Object { [int]$_ } }) }

function Invoke-Watched([Parameter(Mandatory)][string[]]$Names, [Parameter(Mandatory)][string]$Folder, [int]$Seconds = 60) {
  $script:watchFolder = $Folder
  $script = (Get-PSCallStack)[1].ScriptName
  $null = New-Item -ItemType Directory -Force $Folder
  foreach ($file in 'beat.txt', 'next.txt', 'left-out.txt') { Remove-Item (Join-Path $Folder $file) -ErrorAction SilentlyContinue }
  $beat = Join-Path $Folder 'beat.txt'; $done = Join-Path $Folder 'next.txt'
  $watch = Start-Job -ArgumentList $beat, $Seconds {
    param($beat, $limit)
    while ($true) {
      Start-Sleep 1
      try { $process, $word, $at = (Get-Content $beat -ErrorAction Stop) -split ' ' } catch { continue }
      if (-not $at) { continue }
      $seconds = ([DateTime]::UtcNow.Ticks - [long]$at) / 1e7
      if ($seconds -gt $limit -and [int]$word) { Stop-Process -Id ([int]$word) -Force -ErrorAction SilentlyContinue }
      if ($seconds -gt 1.5 * $limit) { Stop-Process -Id ([int]$process) -Force -ErrorAction SilentlyContinue }
    }
  }
  $shell = @('pwsh.exe', 'pwsh', 'powershell.exe' | ForEach-Object { Join-Path $PSHOME $_ } | Where-Object { Test-Path $_ })[0]
  $again = -1; $next = 0; $lost = -9; $row = 0
  try {
    while ($next -lt $Names.Count) {
      & $shell -NoProfile -ExecutionPolicy Bypass -File $script -From $next -Folder $Folder
      $at = if (Test-Path $done) { [int](Get-Content $done) } else { 0 }
      if ($at -ge $Names.Count) { break }
      if ($again -eq $at) {
        "not made, twice: $($Names[$at])"; Add-Content (Join-Path $Folder 'left-out.txt') $at
        $row = if ($at -eq $lost + 1) { $row + 1 } else { 1 }; $lost = $at
        if ($row -eq 5) { throw 'Five steps in a row were not made.' }
        $next = $at + 1; Set-Content $done $next
      }
      else { "stopped in: $($Names[$at]); once more"; $again = $at; $next = $at }
      if (Test-Path $beat) {      # a Word that is left
        $left = [int]((Get-Content $beat) -split ' ')[1]
        if ($left) { Stop-Process -Id $left -Force -ErrorAction SilentlyContinue }
        Remove-Item $beat
      }
    }
  } finally { Stop-Job $watch; Remove-Job $watch -Force; $global:LASTEXITCODE = 0 }
  "CASES made $($Names.Count - (Get-LeftOut).Count) of $($Names.Count)"
}

function Set-Beat([string]$what) { "    . $what"; Set-Content (Join-Path $script:watchFolder 'beat.txt') "$PID $script:wordId $([DateTime]::UtcNow.Ticks)" }

function Start-Steps([int]$From, [string]$Folder) {
  $script:watchFolder = $Folder; $script:wordId = 0; $script:stepNumber = $From - 1
  Set-Beat 'Word started'
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application
  foreach ($look in 1..20) {
    $process = Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object Id -notin $before | Select-Object -First 1
    if ($process) { $script:wordId = $process.Id; break }
    Start-Sleep -Milliseconds 250
  }
  if (-not $script:wordId) { throw 'no new Word process was found' }
  $script:word.Visible = $false; $script:word.DisplayAlerts = 0
  if ($From -eq 0) { "Word $($script:word.Version) build $($script:word.Build)" }
}
function Next-Step { $script:stepNumber++; Set-Content (Join-Path $script:watchFolder 'next.txt') $script:stepNumber; $script:stepNumber }
function Leave-Out { Add-Content (Join-Path $script:watchFolder 'left-out.txt') $script:stepNumber }
function Stop-Steps { Set-Beat 'Word closed'; $script:word.Quit(0) }

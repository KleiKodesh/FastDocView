# A Word that stays open for our questions (word-open.yml, on a Windows runner; asked with scripts/ask-word.sh).
# The questions and answers are folders of the branch wip/word-queue, which holds nothing else:
#   asks/<id>/ask.json       script, args, limit (minutes), and when asked for: branch + commit (the work folder is that tree), harness (a mode run before the script)
#   asks/<id>/files/...      the script, the ones it dot-sources and the documents it reads, laid over the work folder
#   answers/<id>/answer.json exit, seconds, problem, files; log.txt; files/... what the script wrote, up to the limits below
#   state.json               opening, open or closed, since when, until when at most, and which run
# <id> starts with its time: the oldest is taken first. Both sides push to the branch: a refused push is made again on what is there now, never forced.
#   word-open.ps1 -Opening | -Serve | -Close       the workflow's steps; the token for the push in WORD_QUEUE_TOKEN
# Each ask has a work folder of its own, as if the repository was just checked out there (links to its folders, scripts/ a copy), a Word of its own and Word's
# settings as installed. Asks are run only from this branch of this repository; no process of theirs gets the token.
param([switch]$Opening, [switch]$Serve, [switch]$Close, [double]$IdleMinutes = 40, [double]$MostMinutes = 330, [double]$Every = 5,
  [string]$Remote = "https://github.com/$env:GITHUB_REPOSITORY", [string]$RunAsk)
$ErrorActionPreference = 'Stop'

if ($RunAsk) {      # the ask's own process: the script with its parameters, all it prints in the log at once
  $ask = Get-Content -Raw $RunAsk | ConvertFrom-Json
  $log = [IO.StreamWriter]::new([IO.File]::Open($ask.log, 'Append', 'Write', 'ReadWrite')); $log.AutoFlush = $true
  $PSStyle.OutputRendering = 'PlainText'
  $code = 0
  try {
    $known = (Get-Command $ask.path).Parameters; $named = @{}; $words = @($ask.args)
    for ($i = 0; $i -lt $words.Count; $i++) {
      $name = "$($words[$i])" -replace '^-', ''
      if ("$($words[$i])" -notmatch '^-[A-Za-z_]' -or -not $known -or -not $known.ContainsKey($name) -or $named.ContainsKey($name)) { throw "Not a parameter of $($ask.script), or given twice: $($words[$i])" }
      if ($known[$name].SwitchParameter) { $named[$name] = $true; continue }
      if (++$i -ge $words.Count) { throw "The parameter -$name needs a value" }
      $named[$name] = $words[$i]
    }
    $global:LASTEXITCODE = 0
    & $ask.path @named *>&1 | Out-String -Stream -Width 4000 | ForEach-Object { $log.WriteLine($_) }
    $code = $LASTEXITCODE
  } catch { $log.WriteLine(($_ | Out-String).Trim()); $code = 1 }
  $log.Dispose()
  exit $code
}

$token = $env:WORD_QUEUE_TOKEN; $env:WORD_QUEUE_TOKEN = $null      # no process started from here on inherits it
$branch = 'wip/word-queue'
$fileLimit = 2MB; $allLimit = 8MB; $logLimit = 2MB
$repository = (Resolve-Path "$PSScriptRoot/..").Path
$root = Join-Path ($env:RUNNER_TEMP ?? [IO.Path]::GetTempPath()) 'word-open'
$queue = Join-Path $root 'queue'
$run = "$env:GITHUB_SERVER_URL/$env:GITHUB_REPOSITORY/actions/runs/$env:GITHUB_RUN_ID"
function Say([string]$what) { Write-Host "$([DateTime]::UtcNow.ToString('HH:mm:ss')) $($what -replace '^::', ': :')" }
function Now { [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ') }

# ---- the branch ----
function Invoke-Queue { & git -C $queue @args 2>&1 | ForEach-Object { "$_" } }
function Open-Queue {
  if (Test-Path (Join-Path $queue '.git')) { return }
  $null = New-Item -ItemType Directory -Force $queue
  $null = Invoke-Queue init -q
  foreach ($set in @('core.autocrlf', 'false'), @('core.longpaths', 'true'), @('commit.gpgsign', 'false'), @('user.name', 'Word queue'), @('user.email', 'word-queue@users.noreply.github.com')) { $null = Invoke-Queue config @set }
}
# the branch as it is now, in the folder; $false when there is none yet
function Read-Queue {
  foreach ($try in 1..5) {
    $said = Invoke-Queue fetch -q --no-tags --depth 1 $Remote "refs/heads/$branch"
    if ($LASTEXITCODE -eq 0) {
      $null = Invoke-Queue checkout -q -f --detach FETCH_HEAD; if ($LASTEXITCODE) { throw 'git checkout of the queue failed' }
      $null = Invoke-Queue clean -fdxq
      return $true
    }
    if ("$said" -match "couldn't find remote ref") { return $false }
    Start-Sleep (2 * $try)
  }
  throw "The queue is not read: $said"
}
# $change writes in the folder, on the branch as it is now, and is made again when another push came before ours; it gives $false to leave it
function Publish([string]$message, [scriptblock]$change) {
  foreach ($try in 1..30) {
    if (-not (Read-Queue)) {
      $null = Invoke-Queue checkout -q --orphan new; $null = Invoke-Queue rm -rfq --ignore-unmatch .
    }
    if ((& $change) -contains $false) { return $false }
    $null = Invoke-Queue add -A
    $null = Invoke-Queue diff --cached --quiet
    if ($LASTEXITCODE -eq 0) { return $true }
    $said = Invoke-Queue commit -q -m $message; if ($LASTEXITCODE) { throw "git commit: $said" }
    try {
      if ($token) {      # for this one process, and not in its command line
        $env:GIT_CONFIG_COUNT = 1; $env:GIT_CONFIG_KEY_0 = 'http.https://github.com/.extraheader'
        $env:GIT_CONFIG_VALUE_0 = 'AUTHORIZATION: basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("x-access-token:$token"))
      }
      $said = Invoke-Queue push -q $Remote "HEAD:refs/heads/$branch"; $pushed = $LASTEXITCODE -eq 0
    } finally { $env:GIT_CONFIG_COUNT = $env:GIT_CONFIG_KEY_0 = $env:GIT_CONFIG_VALUE_0 = $null }
    $null = Invoke-Queue checkout -q --detach; $null = Invoke-Queue branch -D new
    if ($pushed) { return $true }
    Start-Sleep -Milliseconds (Get-Random -Minimum 200 -Maximum (500 * $try))
  }
  throw "Not pushed to $($branch): $said"
}
function Write-State([string]$state, [string]$why = '') {
  [ordered]@{ state = $state; at = Now; until = $script:until; why = $why; run = $run; runId = "$env:GITHUB_RUN_ID"; commit = "$(& git -C $repository rev-parse HEAD)" } |
    ConvertTo-Json | Set-Content (Join-Path $queue 'state.json')
}
function Get-Open {
  $asks = Join-Path $queue 'asks'
  @(if (Test-Path $asks) { Get-ChildItem $asks -Directory | Where-Object { -not (Test-Path (Join-Path $queue "answers/$($_.Name)/answer.json")) } | Sort-Object Name | ForEach-Object Name })
}

# ---- folders ----
$linkKind = if ($IsWindows) { 'Junction' } else { 'SymbolicLink' }
function Test-Link($item) { [bool]($item.Attributes -band [IO.FileAttributes]::ReparsePoint) }
function Copy-Shallow([string]$from, [string]$to, [string[]]$Without = @()) {      # the folder with its files copied and its folders linked
  $null = New-Item -ItemType Directory -Force $to
  foreach ($one in Get-ChildItem -LiteralPath $from -Force) {
    if ($one.Name -in $Without) { continue }
    if ($one -is [IO.DirectoryInfo]) { $null = New-Item -ItemType $linkKind -Path (Join-Path $to $one.Name) -Target $one.FullName }
    else { Copy-Item -LiteralPath $one.FullName $to }
  }
}
function Get-OwnFiles([string]$folder) {      # not through the links
  foreach ($one in Get-ChildItem -LiteralPath $folder -Force) {
    if ($one -isnot [IO.DirectoryInfo]) { $one } elseif (-not (Test-Link $one)) { Get-OwnFiles $one.FullName }
  }
}
function Remove-Own([string]$folder) {      # the links go, never what they lead to
  foreach ($one in Get-ChildItem -LiteralPath $folder -Force) {
    if ($one -isnot [IO.DirectoryInfo]) { [IO.File]::SetAttributes($one.FullName, 'Normal'); [IO.File]::Delete($one.FullName) }
    elseif (Test-Link $one) { [IO.Directory]::Delete($one.FullName) } else { Remove-Own $one.FullName }
  }
  [IO.Directory]::Delete($folder)
}
# the ask's files over the work folder; a linked folder on the way becomes one of its own, so the tree it leads to stays as it is
function Copy-Over([string]$from, [string]$work) {
  foreach ($file in Get-ChildItem -LiteralPath $from -Recurse -File -Force) {
    $path = $work; $parts = [IO.Path]::GetRelativePath($from, $file.FullName) -split '[\\/]'
    foreach ($part in $parts | Select-Object -SkipLast 1) {
      $path = Join-Path $path $part
      $there = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
      if ($there -and (Test-Link $there)) { $target = @($there.Target)[0]; [IO.Directory]::Delete($path); Copy-Shallow $target $path }
      elseif (-not $there) { $null = New-Item -ItemType Directory $path }
    }
    Copy-Item -LiteralPath $file.FullName (Join-Path $path $parts[-1]) -Force
  }
}

# ---- an ask ----
function Get-Words { @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id) }
# runs a program with a time limit; at the limit it ends with all it started, the exit code is $null. Its output goes to $log.
function Invoke-Limited([string[]]$command, [string]$folder, [string]$log, [double]$seconds) {
  $start = [Diagnostics.ProcessStartInfo]::new($command[0]); $start.WorkingDirectory = $folder; $start.UseShellExecute = $false
  $start.RedirectStandardOutput = $start.RedirectStandardError = $true
  foreach ($word in $command | Select-Object -Skip 1) { $start.ArgumentList.Add($word) }
  # the runner's own files and tokens: nothing of an ask's
  foreach ($name in @($start.Environment.Keys)) { if ($name -match '^(ACTIONS_|WORD_QUEUE_|GITHUB_(ENV|PATH|OUTPUT|STATE|STEP_SUMMARY|TOKEN)$|GIT_CONFIG_)') { $null = $start.Environment.Remove($name) } }
  $start.Environment['MSBUILDDISABLENODEREUSE'] = '1'
  $process = [Diagnostics.Process]::Start($start)
  $file = [IO.File]::Open($log, 'Append', 'Write', 'ReadWrite'); $more = [IO.File]::Open("$log.error", 'Append', 'Write', 'ReadWrite')
  $copies = $process.StandardOutput.BaseStream.CopyToAsync($file), $process.StandardError.BaseStream.CopyToAsync($more)
  $ended = $process.WaitForExit([int]($seconds * 1000))
  if (-not $ended) { try { $process.Kill($true) } catch { }; $null = $process.WaitForExit(10000) }
  # (a program it left behind may hold the streams: not waited for)
  try { $null = [Threading.Tasks.Task]::WaitAll($copies, 3000) } catch { }
  $file.Dispose(); $more.Dispose()
  if ((Get-Item "$log.error").Length) { Add-Content $log (Get-Content -Raw "$log.error") }
  Remove-Item "$log.error" -ErrorAction SilentlyContinue
  if ($ended) { $process.ExitCode }
}
function Restore-WordSettings {      # as Word was installed: what an ask set, its Normal template, and what a Word that was ended left to ask about
  if (-not $IsWindows) { return }
  $saved = Join-Path $root 'office.reg'
  if (-not (Test-Path $saved)) {
    $null = & reg add HKCU\Software\Microsoft\Office /f; $null = & reg export HKCU\Software\Microsoft\Office $saved /y; return
  }
  $null = & reg delete HKCU\Software\Microsoft\Office /f; $null = & reg import $saved 2>&1
  foreach ($folder in 'Microsoft\Templates', 'Microsoft\Word', 'Microsoft\UProof') { Remove-Item -Recurse -Force -ErrorAction SilentlyContinue (Join-Path $env:APPDATA $folder) }
}
$trees = @{}; $built = @{}
function Get-Tree([string]$named, [string]$commit) {      # the checked out tree of a commit of a branch of this repository
  $own = "$(& git -C $repository rev-parse HEAD)"
  if (-not $commit -or $commit -eq $own) { return $own, $repository }
  if ($named -notmatch '^[\w./-]+$' -or $commit -notmatch '^[0-9a-f]{40}$') { throw "Not a branch and a commit: $named $commit" }
  if (-not $trees[$commit]) {
    $said = & git -C $repository fetch -q --no-tags --depth 200 origin "refs/heads/$named" 2>&1; if ($LASTEXITCODE) { throw "No branch $named in this repository: $said" }
    $null = & git -C $repository merge-base --is-ancestor $commit FETCH_HEAD 2>&1
    if ($LASTEXITCODE) { throw "$commit is not among the last 200 commits of the branch $named" }
    $folder = Join-Path $root "trees/$($commit.Substring(0, 12))"
    $said = & git -C $repository -c core.longpaths=true worktree add -q --force --detach $folder $commit 2>&1; if ($LASTEXITCODE) { throw "git worktree: $said" }
    $trees[$commit] = $folder
  }
  $commit, $trees[$commit]
}
# the harness built once for a commit, and the files of a mode kept for the run: their folder, its exit code
function Get-HarnessFiles([string]$commit, [string]$tree, [string]$mode, [string]$log, [double]$seconds) {
  if (-not $built[$commit]) {
    $said = & git -C $tree submodule update --init --recursive --depth 1 2>&1; if ($LASTEXITCODE) { throw "submodules: $said" }
    $code = Invoke-Limited @('dotnet', 'build', 'FastDocView.Tests', '-c', 'Release', '-nologo', '-v', 'q', '-clp:ErrorsOnly') $tree $log 900
    if ($code -ne 0) { throw "The harness of $commit is not built: $($null -eq $code ? 'not within 15 minutes' : "exit code $code")" }
    $built[$commit] = @{}
  }
  if (-not $built[$commit][$mode]) {
    $output = Join-Path $tree 'TestOutput'; if (Test-Path $output) { Remove-Item -Recurse -Force $output }
    $code = Invoke-Limited (@('dotnet', 'run', '-c', 'Release', '--no-build', '--project', 'FastDocView.Tests', '--') + @($mode -split '\s+' | Where-Object { $_ })) $tree $log $seconds
    if ($null -eq $code) { throw "The harness mode $mode did not end within $([int]$seconds) s" }
    $kept = Join-Path $root "kept/$([guid]::NewGuid().ToString('N'))"; $null = New-Item -ItemType Directory -Force $kept
    if (Test-Path $output) { Move-Item $output (Join-Path $kept 'TestOutput') }
    $built[$commit][$mode] = @{ folder = $kept; exit = $code }
  } else { Add-Content $log "(the files of $mode, made before in this run)" }
  $built[$commit][$mode]
}
# runs the ask and writes its answer in $answer; whatever goes wrong is in the answer
function Invoke-Ask([string]$id, [string]$from, [string]$answer) {
  $clock = [Diagnostics.Stopwatch]::StartNew(); $told = [ordered]@{ id = $id; script = ''; exit = 1; problem = ''; seconds = 0; run = $run; at = Now }
  $work = Join-Path $root "work/$id"; $log = Join-Path $answer 'log.txt'; $scriptLog = Join-Path $root "$id.log"
  $null = New-Item -ItemType Directory -Force $answer; '' | Set-Content -NoNewline $log; '' | Set-Content -NoNewline $scriptLog
  $before = Get-Words; $tree = $null; $was = @{}; $written = @()
  try {
    $ask = Get-Content -Raw (Join-Path $from 'ask.json') | ConvertFrom-Json
    $told.script = "$($ask.script)"; $told.args = @($ask.args)
    $limit = if ($ask.limit) { [double]$ask.limit } else { 5 }
    if ($limit -le 0 -or $limit -gt 60) { throw "The time limit is up to 60 minutes, not $limit" }
    $told.commit, $tree = Get-Tree "$($ask.branch)" "$($ask.commit)"
    Copy-Shallow $tree $work -Without '.git', 'TestOutput', 'probe-out', 'odt', 'scripts'
    Copy-Item -Recurse (Join-Path $tree 'scripts') (Join-Path $work 'scripts')
    $harnessExit = 0
    if ($ask.harness) {
      $part = [Diagnostics.Stopwatch]::StartNew()
      $made = Get-HarnessFiles $told.commit $tree "$($ask.harness)".Trim() $log ($limit * 60); $harnessExit = $made.exit
      # the harness's program too, for a script that runs it itself
      if (-not (Test-Path (Join-Path $work 'FastDocView.Tests'))) { throw 'no FastDocView.Tests in that commit' }
      if (Test-Path (Join-Path $made.folder 'TestOutput')) { Copy-Item -Recurse (Join-Path $made.folder 'TestOutput') (Join-Path $work 'TestOutput') }
      $told.harnessSeconds = [math]::Round($part.Elapsed.TotalSeconds, 1); $told.harnessExit = $harnessExit
      Add-Content $log "---- the harness ended with exit code $harnessExit after $($told.harnessSeconds) s; the script:"
    }
    if (Test-Path (Join-Path $from 'files')) { Copy-Over (Join-Path $from 'files') $work }
    $path = [IO.Path]::GetFullPath((Join-Path $work $told.script))
    if (-not $path.StartsWith($work + [IO.Path]::DirectorySeparatorChar) -or $path -notlike '*.ps1' -or -not (Test-Path -LiteralPath $path)) { throw "No such script: $($told.script)" }
    Restore-WordSettings
    foreach ($file in Get-OwnFiles $work) { $was[$file.FullName] = "$($file.Length) $($file.LastWriteTimeUtc.Ticks)" }
    $asked = Join-Path $root "$id.json"
    @{ script = $told.script; path = $path; args = @($ask.args); log = $scriptLog } | ConvertTo-Json | Set-Content $asked
    $part = [Diagnostics.Stopwatch]::StartNew()
    $shell = (Get-Process -Id $PID).Path; if ((Split-Path -LeafBase $shell) -ne 'pwsh') { $shell = 'pwsh' }
    $code = Invoke-Limited @($shell, '-NoProfile', '-File', $PSCommandPath, '-RunAsk', $asked) $work $scriptLog ($limit * 60)
    $told.scriptSeconds = [math]::Round($part.Elapsed.TotalSeconds, 1)
    if ($null -eq $code) { $told.exit = 124; $told.problem = "stopped at its time limit of $limit min" }
    else {
      $told.exit = $code
      # a probe that makes cases: every one of them made
      if ($code -eq 0 -and (Get-Content -Raw -LiteralPath $path) -match 'word-probe-cases\.ps1|word-watch\.ps1') {
        try { & "$PSScriptRoot/word-probe-made.ps1" $scriptLog -Probe $path *>&1 | ForEach-Object { Add-Content $scriptLog "$_" } } catch { $told.exit = 1; $told.problem = "$_" }
      }
      if ($told.exit -eq 0 -and $harnessExit) { $told.exit = $harnessExit; $told.problem = "the harness ended with exit code $harnessExit" }
      elseif ($told.exit -and -not $told.problem) { $told.problem = "the script ended with exit code $($told.exit)" }
    }
  } catch { $told.exit = 125; $told.problem = "not run: $_" }
  $left = @(Get-Words | Where-Object { $_ -notin $before })
  foreach ($word in $left) { Stop-Process -Id $word -Force -ErrorAction SilentlyContinue }
  if ($left) { $told.wordsEnded = $left.Count; foreach ($look in 1..40) { if (-not (Get-Words | Where-Object { $_ -in $left })) { break }; Start-Sleep -Milliseconds 250 } }
  $told.files = @(); $told.leftOut = @()
  try {
    # what the script wrote: every file new or changed in its folder, but what is too large to keep in a branch
    if (Test-Path $work) { $written = @(Get-OwnFiles $work | Where-Object { $was[$_.FullName] -ne "$($_.Length) $($_.LastWriteTimeUtc.Ticks)" }) }
    if ($told.exit -eq 125) { $written = @() }
    $sum = 0
    foreach ($file in $written | Sort-Object Length) {
      $name = [IO.Path]::GetRelativePath($work, $file.FullName) -replace '\\', '/'
      if ($file.Length -gt $fileLimit -or $sum + $file.Length -gt $allLimit) { $told.leftOut += "$name ($($file.Length) bytes)"; continue }
      $to = Join-Path $answer "files/$name"; $null = New-Item -ItemType Directory -Force (Split-Path $to)
      try { Copy-Item -LiteralPath $file.FullName $to; $sum += $file.Length; $told.files += $name } catch { $told.leftOut += "$name (not read: $($_.Exception.Message))" }
    }
    if ($told.leftOut) { $told.leftOutWhy = "over $($fileLimit / 1MB) MB, or $($allLimit / 1MB) MB together" }
    Add-Content $log (Get-Content -Raw $scriptLog) -NoNewline
    if ((Get-Item $log).Length -gt $logLimit) {      # its start and its end
      $bytes = [IO.File]::ReadAllBytes($log); $half = [int]($logLimit / 2); $utf8 = [Text.Encoding]::UTF8
      Set-Content $log ($utf8.GetString($bytes, 0, $half) + "`n---- $($bytes.Length - 2 * $half) bytes of the log left out here ----`n" + $utf8.GetString($bytes, $bytes.Length - $half, $half))
    }
  } catch { $told.problem += " (its files: $_)" }
  # the trees as checked out, for the next one
  foreach ($one in @($repository) + @($trees.Values)) { $null = & git -C $one checkout -q -- . 2>&1; $null = & git -C $one clean -fdq -e odt 2>&1 }
  Remove-Item $scriptLog, (Join-Path $root "$id.json") -ErrorAction SilentlyContinue
  if (Test-Path $work) { try { Remove-Own $work } catch { Say "$work is left: $_" } }
  $told.seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1)
  $told | ConvertTo-Json | Set-Content (Join-Path $answer 'answer.json')
  $told
}

# ---- the steps ----
$null = New-Item -ItemType Directory -Force $root
Open-Queue
$begun = Join-Path $root 'begun'
if (-not (Test-Path $begun)) { [DateTime]::UtcNow.Ticks | Set-Content $begun }
$end = [DateTime]::new([long](Get-Content $begun), 'Utc').AddMinutes($MostMinutes); $script:until = $end.ToString('yyyy-MM-ddTHH:mm:ssZ')

if ($Opening) {      # from now on asks are taken in, and answered when Word is there
  $null = Publish 'opening' {
    $old = [DateTime]::UtcNow.AddDays(-2).ToString('yyyyMMdd')
    foreach ($kind in 'asks', 'answers') { Get-ChildItem (Join-Path $queue $kind) -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -lt $old } | Remove-Item -Recurse -Force }
    Write-State 'opening'
  }
  Say "opening, until $script:until at most"
}
if ($Serve) {
  Restore-WordSettings      # keeps the settings as installed
  $null = Publish 'open' { Write-State 'open' }
  Say "open: looks for asks every $Every s, closes after $IdleMinutes min without one"
  $last = [DateTime]::UtcNow; $failures = 0
  while ($true) {
    try {
      $null = Read-Queue; $next = @(Get-Open); $failures = 0
    } catch { Say "$_"; if (++$failures -ge 10) { throw }; Start-Sleep 15; continue }
    if ([DateTime]::UtcNow -ge $end) { $null = Publish 'closed' { Write-State 'closed' 'its time was over' }; Say 'closed: its time was over'; break }
    if (-not $next) {
      if (([DateTime]::UtcNow - $last).TotalMinutes -ge $IdleMinutes) {
        # an ask that came just now is seen here: then it stays open
        if (Publish 'closed' { if (Get-Open) { $false } else { Write-State 'closed' "no ask for $IdleMinutes minutes" } }) { Say 'closed: no ask came'; break }
      }
      Start-Sleep -Milliseconds ($Every * 1000); continue
    }
    $id = $next[0]; $from = Join-Path $root "asked/$id"; $answer = Join-Path $root "answered/$id"
    $null = New-Item -ItemType Directory -Force (Split-Path $from); Copy-Item -Recurse (Join-Path $queue "asks/$id") $from
    try {
      $told = Invoke-Ask $id $from $answer
      Say "$id $($told.script): exit $($told.exit) in $($told.seconds) s $($told.problem)"
    } catch {      # our own error, not the ask's: told to the one who asks, and the next goes on
      Say "$($id): $_ $($_.ScriptStackTrace)"
      $null = New-Item -ItemType Directory -Force $answer; if (-not (Test-Path "$answer/log.txt")) { '' | Set-Content "$answer/log.txt" }
      [ordered]@{ id = $id; exit = 125; problem = "word-open.ps1 failed: $_"; seconds = 0 } | ConvertTo-Json | Set-Content "$answer/answer.json"
    }
    $null = Publish "answer $id" { $to = Join-Path $queue "answers/$id"; $null = New-Item -ItemType Directory -Force $to; Copy-Item -Recurse -Force (Join-Path $answer '*') $to }
    Remove-Item -Recurse -Force (Split-Path $from), (Split-Path $answer) -ErrorAction SilentlyContinue
    $last = [DateTime]::UtcNow
  }
}
if ($Close) {      # the run ended in another way (cancelled, Word not installed)
  $null = Publish 'closed' {
    $file = Join-Path $queue 'state.json'
    $state = if (Test-Path $file) { Get-Content -Raw $file | ConvertFrom-Json }
    if ($state.state -eq 'closed' -or $state.runId -ne "$env:GITHUB_RUN_ID") { $false } else { Write-State 'closed' 'the run was ended' }
  }
}
exit 0

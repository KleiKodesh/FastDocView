# What Word's border and spacing toggles do over paragraphs that differ: borders by the ribbon's own commands, the space before by OpenOrCloseUp.
# Ask: scripts/ask-word.sh scripts/word-mixed-toggles-probe.ps1
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$sides = [ordered]@{ T = -1; L = -2; B = -3; R = -4; H = -5 }
function Get-Look($doc, [int]$n) { $p = $doc.Paragraphs($n); $on = foreach ($s in $sides.GetEnumerator()) { try { if ($p.Borders.Item($s.Value).LineStyle -ne 0) { $s.Key } } catch { } }; "[$(-join $on) $($p.SpaceBefore)/$($p.SpaceAfter)]" }
# have: for each paragraph the sides it holds before; the press is over all of them (with -Whole false: from inside the first into the last)
function Test-Press([string]$name, [string[]]$have, [scriptblock]$press, [scriptblock]$set) {
  $doc = $script:word.Documents.Add()
  try {
    $doc.Content.Text = (1..($have.Count + 1) | ForEach-Object { "text $_" }) -join "`r"
    $doc.Content.ParagraphFormat.SpaceBefore = 0; $doc.Content.ParagraphFormat.SpaceAfter = 0
    for ($i = 0; $i -lt $have.Count; $i++) { & $set $doc.Paragraphs($i + 1) $have[$i] }
    $n = $have.Count; $doc.Range($doc.Paragraphs(1).Range.Start, $doc.Paragraphs($n).Range.End - 1).Select()
    $before = (1..$n | ForEach-Object { Get-Look $doc $_ }) -join ' '
    $said = ''; try { & $press | Out-Null; [System.Windows.Forms.Application]::DoEvents() } catch { $said = " REFUSED: $($_.Exception.Message)" }
    Start-Sleep -Milliseconds 300
    "  ${name}: $before -> $((1..$n | ForEach-Object { Get-Look $doc $_ }) -join ' ')$said"
  } finally { $doc.Close(0) }
}
Add-Type -AssemblyName System.Windows.Forms
$setSides = { param($p, $have) foreach ($c in $have.ToCharArray()) { if ($sides.Contains([string]$c)) { $p.Borders.Item($sides[[string]$c]).LineStyle = 1 } } }
$setBefore = { param($p, $have) $p.SpaceBefore = [double]$have }
$mso = { param($id) { $script:word.CommandBars.ExecuteMso($id) }.GetNewClosure() }
foreach ($case in @(@('BordersBottomWord', 'BorderBottom', 'B'), @('BordersTopWord', 'BorderTop', 'T'), @('BordersOutsideWord', 'BorderOutside', 'TLBR'))) {
  Invoke-WordCase $case[2] {
    foreach ($id in $case[0], $case[1]) {
      $s = $case[2]
      foreach ($have in @(, @('-')), @(, @($s)), @($s, '-'), @('-', $s), @($s, $s), @($s, '-', $s), @('-', $s, $s)) {
        $list = @($have | ForEach-Object { $_ }); Test-Press "$id" $list { $script:word.CommandBars.ExecuteMso($id) } $setSides
      }
    }
  }
}
Invoke-WordCase 'space before' { foreach ($have in @(, @('0')), @(, @('12')), @('12', '0'), @('0', '12'), @('6', '12'), @('0', '6')) { Test-Press 'OpenOrCloseUp' @($have | ForEach-Object { $_ }) { $script:word.Selection.ParagraphFormat.OpenOrCloseUp() } $setBefore } }

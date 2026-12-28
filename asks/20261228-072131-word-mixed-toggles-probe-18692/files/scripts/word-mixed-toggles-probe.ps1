# What Word's border and spacing toggles do over paragraphs that differ: borders by the ribbon's own commands, the space before by OpenOrCloseUp.
# Ask: scripts/ask-word.sh scripts/word-mixed-toggles-probe.ps1
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$sides = [ordered]@{ T = -1; L = -2; B = -3; R = -4; H = -5 }
function Get-Look($doc, [int]$n) { $p = $doc.Paragraphs($n); $on = foreach ($s in $sides.GetEnumerator()) { try { if ($p.Borders.Item($s.Value).LineStyle -ne 0) { $s.Key } } catch { } }; "[$(-join $on) $($p.SpaceBefore)/$($p.SpaceAfter)]" }
# have: for each paragraph the sides it holds before; the press is over all of them (with the last one's mark)
function Test-Press([string]$name, [string[]]$have, [scriptblock]$press, [scriptblock]$set) {
  $doc = $script:word.Documents.Add()
  try {
    $doc.Content.Text = (1..($have.Count + 1) | ForEach-Object { "text $_" }) -join "`r"
    $doc.Content.ParagraphFormat.SpaceBefore = 0; $doc.Content.ParagraphFormat.SpaceAfter = 0
    for ($i = 0; $i -lt $have.Count; $i++) { & $set $doc.Paragraphs($i + 1) $have[$i] }
    $n = $have.Count; $doc.Range($doc.Paragraphs(1).Range.Start, $doc.Paragraphs($n).Range.End).Select()
    $before = (1..$n | ForEach-Object { Get-Look $doc $_ }) -join ' '
    $said = ''; try { & $press | Out-Null; [System.Windows.Forms.Application]::DoEvents() } catch { $said = " REFUSED: $($_.Exception.Message)" }
    Start-Sleep -Milliseconds 300
    "  ${name}: $before -> $((1..$n | ForEach-Object { Get-Look $doc $_ }) -join ' ')$said"
  } finally { $doc.Close(0) }
}
Add-Type -AssemblyName System.Windows.Forms
$setSides = { param($p, $have) foreach ($c in $have.ToCharArray()) { if ($sides.Contains([string]$c)) { $p.Borders.Item($sides[[string]$c]).LineStyle = 1 } } }
$setBefore = { param($p, $have) $p.SpaceBefore = [double]$have }
$one = @(, @('-')), @(, @('S')), @('S', '-'), @('-', 'S'), @('S', 'S'), @('S', '-', 'S'), @('-', 'S', 'S')
foreach ($case in @(@('BorderBottomWord', 'B'), @('BorderBottomNoToggle', 'B'), @('BorderTopWord', 'T'), @('BorderTopNoToggle', 'T'), @('BorderLeftWord', 'L'), @('BorderOutside', 'TLBR'), @('BorderInside', 'H'))) {
  $id = $case[0]; $s = $case[1]
  Invoke-WordCase $id { foreach ($have in $one) { Test-Press $id @($have | ForEach-Object { if ($_ -eq 'S') { $s } else { $_ } }) { $script:word.CommandBars.ExecuteMso($id) } $setSides } }
}
$spaces = @(, @('0')), @(, @('12')), @('12', '0'), @('0', '12'), @('6', '12'), @('0', '6')
Invoke-WordCase 'space before, by the paragraphs' { foreach ($have in $spaces) { Test-Press 'OpenOrCloseUp' @($have | ForEach-Object { $_ }) { $all = $script:word.Selection.Paragraphs; [void][System.__ComObject].InvokeMember('OpenOrCloseUp', 'InvokeMethod', $null, $all, $null) } $setBefore } }
Invoke-WordCase 'space before, the key command' { foreach ($have in $spaces) { Test-Press 'OpenOrCloseUpPara' @($have | ForEach-Object { $_ }) { $script:word.Run('OpenOrCloseUpPara') } $setBefore } }
Complete-WordCases

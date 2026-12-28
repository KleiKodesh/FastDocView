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
    $doc.Content.Text = (1..($have.Count + 1) | ForEach-Object { if ($_ -le $have.Count -and $have[$_ - 1] -like "e*") { "" } else { "text $_" } }) -join "`r"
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
# e, E: the same without a text (E: with the border)
$one += @('S', 'e'), @('e', 'S'), @('S', 'E')
foreach ($case in @(@('BorderBottomWord', 'B'), @('BorderTopWord', 'T'), @('BorderLeftWord', 'L'), @('BorderOutside', 'TLBR'))) {
  $id = $case[0]; $s = $case[1]
  Invoke-WordCase $id { foreach ($have in $one) { Test-Press $id @($have | ForEach-Object { if ($_ -ceq 'S') { $s } elseif ($_ -ceq 'E') { "e$s" } else { $_ } }) { $script:word.CommandBars.ExecuteMso($id) } $setSides } }
}
# the line between paragraphs: pressed again and again over the first $over of four, after a press over the first $made
Invoke-WordCase 'BorderInside' { foreach ($case in @(0, 2), @(0, 3), @(2, 3), @(0, 4)) {
  $made = $case[0]; $over = $case[1]; $doc = $script:word.Documents.Add(); $doc.Content.Text = "a`rb`rc`rd"
  $look = { $x = $doc.Content.WordOpenXML; $x = $x.Substring($x.IndexOf('<w:body>')); -join ([regex]::Matches($x, '(?s)<w:p[ >].*?</w:p>') | ForEach-Object { if ($_.Value -match '<w:between [^>]*w:val="(\w+)"') { if ($Matches[1] -in 'nil', 'none') { '0' } else { 'H' } } else { '-' } }) }
  $press = { param($n) $doc.Range($doc.Paragraphs(1).Range.Start, $doc.Paragraphs($n).Range.End).Select(); $script:word.CommandBars.ExecuteMso('BorderInside'); Start-Sleep -Milliseconds 300; & $look }
  $said = @(& $look); if ($made) { $said += "over ${made}: $(& $press $made)" }; 1..3 | ForEach-Object { $said += "over ${over}: $(& $press $over)" }
  "  BorderInside: $($said -join ' -> ')"; $doc.Close(0) } }
# paragraphs of a table's cell, chosen without the cell's end
Invoke-WordCase 'in a cell' { foreach ($have in @('S', '-'), @('-', 'S'), @('S', 'S')) {
  $doc = $script:word.Documents.Add(); $t = $doc.Tables.Add($doc.Range(0, 0), 1, 1); $t.Cell(1, 1).Range.Text = "a`rb`rc"; $c = $t.Cell(1, 1).Range
  for ($i = 0; $i -lt 2; $i++) { if ($have[$i] -eq 'S') { $c.Paragraphs($i + 1).Borders.Item(-3).LineStyle = 1 } }
  $doc.Range($c.Paragraphs(1).Range.Start, $c.Paragraphs(2).Range.End).Select(); $look = { (1..2 | ForEach-Object { $c.Paragraphs($_).Borders.Item(-3).LineStyle }) -join ' ' }; $before = & $look
  $script:word.CommandBars.ExecuteMso('BorderBottomWord'); Start-Sleep -Milliseconds 300; "  bottom: $before -> $(& $look)"; $doc.Close(0) } }
$spaces = @(, @('0')), @(, @('12')), @('12', '0'), @('0', '12'), @('6', '12'), @('0', '6')
Invoke-WordCase 'space before, by the paragraphs' { foreach ($have in $spaces) { Test-Press 'OpenOrCloseUp' @($have | ForEach-Object { $_ }) { $all = $script:word.Selection.Paragraphs; [void][System.__ComObject].InvokeMember('OpenOrCloseUp', 'InvokeMethod', $null, $all, $null) } $setBefore } }
Complete-WordCases

# Real Word on the harness's breaks files (--paragraph-format, DocxParagraphBreaksTest). breaks-v1.docx: each paragraph's text names the
# switches it has and its outline level (0 to 8, 9 = body text); Word must open the file without repair and give the same. A paragraph's
# contextualSpacing has no property in Word's object model, so that one is left out there and MEASURED in breaks-spacing-v1.docx: the
# second paragraph of a "wide" pair must stand 20 pt further down than the second of a "narrow" one.
param([string]$Folder = 'TestOutput\package-save', [int]$Count = 12, [int]$Pairs = 6, [int]$Lines = 10)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $wrong = 0; $checked = 0
  $doc = $word.Documents.Open((Resolve-Path (Join-Path $Folder 'breaks-v1.docx')).Path, $false, $true, $false)
  foreach ($p in $doc.Paragraphs) {
    if ($p.Range.Text -notmatch 'has \[(.*?)\] level (\d)') { continue }
    $level = [int]$Matches[2]; $wanted = @($Matches[1] -split ' ' | Where-Object { $_ -and $_ -ne 'contextualSpacing' }) -join ' '; $f = $p.Format
    $has = @(
      if ($f.KeepWithNext) { 'keepNext' }
      if ($f.KeepTogether) { 'keepLines' }
      if ($f.PageBreakBefore) { 'pageBreakBefore' }
      if ($f.WidowControl) { 'widowControl' }
      if ($f.NoLineNumber) { 'suppressLineNumbers' }
      if (-not $f.Hyphenation) { 'suppressAutoHyphens' }
    ) -join ' '
    $same = $has -eq $wanted -and ($f.OutlineLevel - 1) -eq $level
    $checked++; if (-not $same) { $wrong++ }
    "$(if ($same) { 'PASS' } else { 'FAIL' })  wanted [$wanted] $level; Word gives [$has] $($f.OutlineLevel - 1)"
  }
  $doc.Close(0)
  $doc = $word.Documents.Open((Resolve-Path (Join-Path $Folder 'breaks-spacing-v1.docx')).Path, $false, $true, $false)
  $doc.Repaginate()
  function Top($p) { $r = $p.Range; $r.Collapse(1); $r.Information(6) }      # wdVerticalPositionRelativeToPage
  $gaps = @(for ($i = 1; $i -lt $doc.Paragraphs.Count; $i++) {
    if ($doc.Paragraphs.Item($i).Range.Text -match 'gap (wide|narrow|first alone|second alone) below') { [pscustomobject]@{ Wanted = $Matches[1]; Points = (Top $doc.Paragraphs.Item($i + 1)) - (Top $doc.Paragraphs.Item($i)) } }
  })
  $doc.Close(0)
  $line = ($gaps | Measure-Object Points -Minimum).Minimum
  foreach ($gap in $gaps) {
    $extra = $gap.Points - $line
    if ($gap.Wanted -like '* alone') { "MEASURED  contextualSpacing on the $($gap.Wanted): $extra pt over the closest pair"; continue }
    $same = [math]::Abs($extra - $(if ($gap.Wanted -eq 'wide') { 20 } else { 0 })) -lt 1      # places come in steps of 0.75 pt
    if (-not $same) { $wrong++ }
    "$(if ($same) { 'PASS' } else { 'FAIL' })  a $($gap.Wanted) pair: the second stands $($gap.Points) pt below the first ($extra pt over the closest pair)"
  }
  # breaks-tabs-v1.docx: "lines [...]" names the tab stops (position:alignment:leader) and the sides with a line (side:style:size:space:colour)
  $doc = $word.Documents.Open((Resolve-Path (Join-Path $Folder 'breaks-tabs-v1.docx')).Path, $false, $true, $false)
  $alignments = 'left', 'center', 'right', 'decimal', 'bar'; $leaders = 'none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'
  $styles = @{ 1 = 'single'; 2 = 'dotted'; 7 = 'double' }; $lined = 0
  foreach ($p in $doc.Paragraphs) {
    if ($p.Range.Text -notmatch 'lines \[(.*?)\]') { continue }
    $wanted = $Matches[1]
    $has = @(foreach ($tab in $p.TabStops | Where-Object CustomTab) { "$([math]::Round($tab.Position * 20)):$($alignments[$tab.Alignment]):$($leaders[$tab.Leader])" })
    $b = $p.Borders
    $has += @(foreach ($side in @(@('top', -1, $b.DistanceFromTop), @('bottom', -3, $b.DistanceFromBottom), @('left', -2, $b.DistanceFromLeft), @('right', -4, $b.DistanceFromRight))) {
      $line = $b.Item($side[1])
      if ($line.LineStyle -ne 0) {
        $c = $line.Color
        $color = if ($c -eq -16777216) { 'auto' } else { '{0:X2}{1:X2}{2:X2}' -f ($c -band 255), (($c -shr 8) -band 255), (($c -shr 16) -band 255) }
        "$($side[0]):$($styles[[int]$line.LineStyle]):$($line.LineWidth):$($side[2]):$color"
      }
    })
    $has = $has -join ' '; $same = $has -eq $wanted
    $lined++; if (-not $same) { $wrong++ }
    "$(if ($same) { 'PASS' } else { 'FAIL' })  wanted [$wanted]; Word gives [$has]"
  }
  $doc.Close(0)
  if ($lined -ne $Lines) { throw "Word: $lined paragraphs with tabs or borders of $Lines" }
  if ($wrong -or $checked -ne $Count -or $gaps.Count -ne $Pairs) { throw "Word: $wrong wrong; $checked paragraphs of $Count, $($gaps.Count) pairs of $Pairs" }
  "Word: PASS ($checked paragraphs, $($gaps.Count) pairs, opened without repair)"
} finally { $word.Quit(0) }

# Real Word on the harness's breaks files (--paragraph-format, DocxParagraphBreaksTest). breaks-v1.docx: each paragraph's text names the
# switches it has and its outline level (0 to 8, 9 = body text); Word must open the file without repair and give the same. A paragraph's
# contextualSpacing has no property in Word's object model, so that one is left out there and MEASURED in breaks-spacing-v1.docx: the
# second paragraph of a "wide" pair must stand 20 pt further down than the second of a "narrow" one.
param([string]$Folder = 'TestOutput\package-save', [int]$Count = 12, [int]$Pairs = 4)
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
    if ($doc.Paragraphs.Item($i).Range.Text -match 'gap (wide|narrow) below') { [pscustomobject]@{ Wanted = $Matches[1]; Points = (Top $doc.Paragraphs.Item($i + 1)) - (Top $doc.Paragraphs.Item($i)) } }
  })
  $doc.Close(0)
  $line = ($gaps | Measure-Object Points -Minimum).Minimum
  foreach ($gap in $gaps) {
    $extra = $gap.Points - $line; $same = [math]::Abs($extra - $(if ($gap.Wanted -eq 'wide') { 20 } else { 0 })) -lt 0.6
    if (-not $same) { $wrong++ }
    "$(if ($same) { 'PASS' } else { 'FAIL' })  a $($gap.Wanted) pair: the second stands $($gap.Points) pt below the first ($extra pt over the closest pair)"
  }
  if ($wrong -or $checked -ne $Count -or $gaps.Count -ne $Pairs) { throw "Word: $wrong wrong; $checked paragraphs of $Count, $($gaps.Count) pairs of $Pairs" }
  "Word: PASS ($checked paragraphs, $($gaps.Count) pairs, opened without repair)"
} finally { $word.Quit(0) }

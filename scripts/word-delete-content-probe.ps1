# What a deletion takes with the text it runs over: pictures in the line and anchored, symbols, content controls, a formula, marks inside, across
# and beside the range. Every case on test-data/word-edit-fidelity/objects-v1.docx, twice: Delete, and typed over (Word's Delete over COM leaves
# two paragraphs apart, its typing joins them). Printed: the paragraphs of document.xml that changed, and which objects and marks are gone.
#   word-automation-probe.yml, script: scripts/word-delete-content-probe.ps1
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA' -or $PSVersionTable.PSVersion.Major -ne 5) { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.IO.Compression.FileSystem
. "$PSScriptRoot/word-probe-cases.ps1"
$source = (Resolve-Path "$PSScriptRoot/../test-data/word-edit-fidelity/objects-v1.docx").Path
$folder = Join-Path (Get-Location).Path 'probe-out'
$null = New-Item -ItemType Directory -Force $folder

# the paragraphs of a saved document.xml, short: a drawing by its id, no session ids
function Get-Lines([string]$path) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $reader = New-Object IO.StreamReader $zip.GetEntry('word/document.xml').Open(); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $xml = $xml -replace '(?s)^.*?<w:body>', '' -replace '(?s)<mc:AlternateContent>.*?<wp:docPr id="(\d+)".*?</mc:AlternateContent>', '[SHAPE $1]' -replace '(?s)<w:drawing>.*?<wp:docPr id="(\d+)".*?</w:drawing>', '[PICTURE $1]'
  $xml = $xml -replace ' (w:rsid\w*|w14:paraId|w14:textId|xml:space)="[^"]*"', '' -replace '<w:proofErr[^>]*>', '' -replace '<w:rPr>.*?</w:rPr>', '' -replace '<w:lang [^>]*>', ''
  $xml = $xml -replace '(<w:p[ >]|<w:p/>|</?w:sdtContent>|<w:sectPr)', "`n`$1"
  @($xml -split "`n" | Where-Object { $_ })
}
function Get-Place($doc, [string]$marker) {      # "te|xt"
  $bar = $marker.IndexOf('|'); $text = $marker.Remove($bar, 1)
  $range = $doc.Content; $range.Find.MatchCase = $true
  if (-not $range.Find.Execute($text)) { throw "'$text' is not found by Word" }
  $range.Start + $bar
}

$whole = @()
Invoke-WordCase 'the source as Word saves it' { param($empty)
  $doc = $script:word.Documents.Open($source, $false, $true, $false)
  $path = Join-Path $folder 'source.docx'; $doc.SaveAs2($path, 12)
  $script:whole = Get-Lines $path; $script:whole
  "text: $($doc.Content.Text -replace "`r", '|' -replace '[\x00-\x1f]', '^')"
  foreach ($shape in $doc.Shapes) { "shape $($shape.Name) anchor $($shape.Anchor.Start)..$($shape.Anchor.End)" }
  foreach ($control in $doc.ContentControls) { "control $($control.ID) $($control.Range.Start)..$($control.Range.End)" }
  foreach ($mark in $doc.Bookmarks) { "bookmark $($mark.Name) $($mark.Start)..$($mark.End)" }
}

# name, from, to: "te|xt", or a block that selects
$cases = @(
  @('picture inside', 'pica o|ne', 'pica t|wo'), @('picture, from the text before it to it', 'pica o|ne', 'pica one|'), @('picture at the start of the range', 'pica one|', 'pica t|wo'),
  @('picture at the end of the range', 'pica o|ne', '| pica two'),
  @('anchored inside', 'flob o|ne', 'flob t|wo'), @('anchored at the end of the range', 'flob o|ne', 'flob one|'), @('anchored at the start of the range', 'flob one|', 'flob t|wo'),
  @('anchored at a paragraph start, a part', '|lead one', 'lead o|ne'), @('anchored at a paragraph start, all its text', '|lead one', 'lead two|'),
  @('anchored at a paragraph start, from the paragraph before', 'fence02 h|ere', 'lead o|ne'), @('anchored at a paragraph start, into the paragraph after', '|lead one', 'fence03 h|ere'),
  @('anchored at a paragraph start, from its middle', 'lead o|ne', 'fence03 h|ere'),
  @('anchored at a paragraph end, a part', 'trail t|wo', 'trail two|'), @('anchored at a paragraph end, from the paragraph before to its end', 'fence03 h|ere', 'trail two|'),
  @('anchored at a paragraph end, from the paragraph before', 'fence03 h|ere', 'trail o|ne'), @('anchored at a paragraph end, into the paragraph after', 'trail t|wo', 'fence04 h|ere'),
  @('paragraph of a picture alone, between', 'fence04 h|ere', 'fence05 h|ere'), @('paragraph of an anchored picture alone, between', 'fence05 h|ere', 'fence06 h|ere'),
  @('symbols inside', 'symb o|ne', 'symb f|ive'), @('symbols, paragraph between', 'fence06 h|ere', 'fence07 h|ere'),
  @('control inside', 'ctla o|ne', 'ctla t|wo'), @('control, paragraph between', 'fence07 h|ere', 'fence08 h|ere'), @('control, its first half', 'ctla o|ne', 'ctla h|eld'), @('control, its second half', 'ctla h|eld', 'ctla t|wo'),
  @('control, its text alone', '|ctla held', 'ctla held|'), @('control, its first half, from the paragraph before', 'fence07 h|ere', 'ctla h|eld'), @('control, its second half, into the paragraph after', 'ctla h|eld', 'fence08 h|ere'),
  @('locked control inside', 'ctlb o|ne', 'ctlb t|wo'), @('locked control, paragraph between', 'fence08 h|ere', 'fence09 h|ere'), @('control locked with its content inside', 'ctlc o|ne', 'ctlc t|wo'), @('control locked with its content, paragraph between', 'fence09 h|ere', 'fence10 h|ere'),
  @('bookmark inside', 'mrka o|ne', 'mrka t|wo'), @('bookmark exactly', '|mrka held', 'mrka held|'), @('bookmark but its last letter', '|mrka held', 'mrka hel|d'), @('bookmark but its first letter', 'm|rka held', 'mrka held|'),
  @('bookmark, its first half', 'mrka o|ne', 'mrka h|eld'), @('bookmark, its second half', 'mrka h|eld', 'mrka t|wo'), @('bookmark, paragraph between', 'fence10 h|ere', 'fence11 h|ere'),
  @('point inside', '|mrkb one', 'mrkb t|wo'), @('point at the start of the range', 'mrkb o|ne', 'mrkb t|wo'), @('point at the end of the range', '|mrkb one', 'mrkb o|ne'), @('point, paragraph between', 'fence11 h|ere', 'fence12 h|ere'),
  @('_Ref inside', 'mrkc o|ne', 'mrkc t|wo'), @('_Ref exactly', '|mrkc held', 'mrkc held|'), @('_Ref, paragraph between', 'fence12 h|ere', 'fence13 h|ere'),
  @('_Toc, all the text', '|mrkd one', 'mrkd two|'), @('_Toc, a part from the start', '|mrkd one', 'mrkd t|wo'), @('_Toc, paragraph between', 'fence13 h|ere', 'fence14 h|ere'),
  @('across: its first half', 'span o|ne', 'span h|eld'), @('across: first paragraph to its start', 'fence14 h|ere', 'span h|eld'), @('across: its start and its end', 'span o|ne', 'spam t|wo'), @('across: from its middle', 'span h|eld', 'spam t|wo'),
  @('across: inside it', 'span h|eld', 'spam h|eld'), @('across: all of it, exactly', '|span held', 'spam held|'), @('across: paragraphs between', 'fence14 h|ere', 'fence16 h|ere'),
  @('formula inside', 'math o|ne', 'math t|wo'), @('formula, paragraph between', 'fence16 h|ere', 'fence17 h|ere'), @('smart tag inside', 'smart o|ne', 'smart t|wo'), @('smart tag, paragraph between', 'fence17 h|ere', 'fence18 h|ere'),
  @('direction inside', 'bidi o|ne', 'bidi t|wo'), @('direction, paragraph between', 'fence18 h|ere', 'fence19 h|ere'), @('permission inside', 'perm o|ne', 'perm t|wo'), @('permission, paragraph between', 'fence19 h|ere', 'fence20 h|ere'),
  @('permission, its first half', 'perm o|ne', 'perm h|eld'), @('text box, paragraph between', 'fence20 h|ere', 'fence21 h|ere'),
  @('control of paragraphs, between', 'fence21 h|ere', 'fence99 h|ere'), @('control of paragraphs, its first', 'fence21 h|ere', 'blka t|wo'), @('control of paragraphs, its last', 'blka o|ne', 'fence99 h|ere'), @('control of paragraphs, inside it', 'blka o|ne', 'blka t|wo'),
  @('many paragraphs', 'pica o|ne', 'boxa t|wo'),
  @('all', { param($doc) $script:word.Selection.WholeStory() }),
  @('the picture selected', { param($doc) $doc.InlineShapes.Item(1).Select() }),
  @('the anchored picture selected', { param($doc) $doc.Shapes.Item('Picture 12').Select() }),
  @('the control selected with its ends', { param($doc) $range = $doc.ContentControls.Item(1).Range; $doc.Range($range.Start - 1, $range.End + 1).Select() })
)
foreach ($case in $cases) {
  foreach ($way in 'delete', 'typed over') {
    if ($way -eq 'typed over' -and $case[0] -like 'the *selected*') { continue }
    Invoke-WordCase "$($case[0]), $way" { param($empty)
      $doc = $script:word.Documents.Open($source, $false, $true, $false)
      $script:word.Options.ReplaceSelection = $true; $script:word.Options.SmartCutPaste = $false; $script:word.Options.AutoWordSelection = $false; $script:word.Options.SmartParaSelection = $false
      if ($case[1] -is [scriptblock]) { & $case[1] $doc } else { $doc.Range((Get-Place $doc $case[1]), (Get-Place $doc $case[2])).Select() }
      $s = $script:word.Selection; "selected $($s.Start)..$($s.End) type $($s.Type): $($s.Text -replace "`r", '|' -replace '[\x00-\x1f]', '^')"
      try { if ($way -eq 'delete') { $null = $s.Delete() } else { $s.TypeText('Q') } } catch { "Word refuses: $($_.Exception.Message)" }
      $path = Join-Path $folder 'case.docx'
      if (Test-Path $path) { Remove-Item $path }
      $doc.SaveAs2($path, 12)
      $copy = "$path.copy"; Copy-Item $path $copy -Force
      $now = Get-Lines $copy
      Compare-Object $script:whole $now -SyncWindow 200 | ForEach-Object { if ($_.SideIndicator -eq '=>') { "  now  $($_.InputObject)" } elseif ($case[0] -notin 'all', 'many paragraphs') { "  was  $($_.InputObject)" } }
    } -Seconds 60
  }
}
Complete-WordCases

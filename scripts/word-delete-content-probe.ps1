# What a deletion takes with the text it runs over: pictures in the line and anchored, symbols, content controls, a formula, marks inside, across
# and beside the range. The paragraphs are those of test-data/word-edit-fidelity/objects-v1.docx, each case on a file of the ones it needs, twice: Delete,
# and typed over (Word's Delete over COM leaves two paragraphs apart, its typing joins them). Printed: the paragraphs of document.xml that changed.
#   word-automation-probe.yml, script: scripts/word-delete-content-probe.ps1
# Each paragraph is opened alone first, and one Word does not open is left out of the rest; a Word that hangs is stopped from outside (word-watch.ps1).
param([int]$From = -1, [string]$Folder)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-watch.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$source = (Resolve-Path "$PSScriptRoot/../test-data/word-edit-fidelity/objects-v1.docx").Path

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
  @('all', { param($doc) $script:word.Selection.WholeStory() }, 0, 99),
  @('the picture selected', { param($doc) $doc.InlineShapes.Item(1).Select() }, 0, 0),
  @('the anchored picture selected', { param($doc) $doc.Shapes.Item('Picture 12').Select() }, 1, 1),
  @('the control selected with its ends', { param($doc) $range = $doc.ContentControls.Item(1).Range; $doc.Range($range.Start - 1, $range.End + 1).Select() }, 7, 7)
)

# the source's paragraphs in groups: a fence and what follows it. 14 and 15 hold one bookmark's two ends and are one group's file
function Read-Part([string]$path) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $reader = New-Object IO.StreamReader $zip.GetEntry('word/document.xml').Open(); $xml = $reader.ReadToEnd(); $reader.Dispose(); $xml } finally { $zip.Dispose() }
}
$sourceXml = Read-Part $source
$bodyAt = $sourceXml.IndexOf('<w:body>') + 8; $bodyEnd = $sourceXml.LastIndexOf('<w:sectPr')
$groups = @($sourceXml.Substring($bodyAt, $bodyEnd - $bodyAt) -split '(?=<w:p(?: [^>]*)?>(?:(?!</w:p>).)*fence\d\d here)' | Where-Object { $_ })
$last = $groups.Count - 1
function Get-Group([string]$marker) {
  $text = $marker.Replace('|', '')
  for ($i = 0; $i -le $last; $i++) { if ((($groups[$i] -replace '</w:p>', "`n") -replace '<[^>]*>', '').Contains($text)) { return $i } }
  throw "'$text' is in no paragraph"
}
function New-Part([string]$path, [int[]]$which, $closed) {      # of a closed group its fence alone; returns the text
  $body = ($which | ForEach-Object { if ($_ -in $closed) { $groups[$_].Substring(0, $groups[$_].IndexOf('</w:p>') + 6) } else { $groups[$_] } }) -join ''
  Copy-Item $source $path -Force
  $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
  try {
    $zip.GetEntry('word/document.xml').Delete()
    $writer = New-Object IO.StreamWriter($zip.CreateEntry('word/document.xml').Open(), (New-Object Text.UTF8Encoding $false))
    $writer.Write($sourceXml.Substring(0, $bodyAt) + $body + $sourceXml.Substring($bodyEnd)); $writer.Dispose()
  } finally { $zip.Dispose() }
  ($body -replace '</w:p>', "`n") -replace '<[^>]*>', ''
}

# every step there is, in order: each group opened alone, then each case in both ways
$steps = @(foreach ($i in 0..$last) { if ($i -ne 15) { @{ Name = "opened: $([regex]::Match($groups[$i], 'fence\d\d').Value)"; Groups = @(if ($i -eq 14) { 14, 15 } else { $i }) } } })
foreach ($case in $cases) {
  if ($case[1] -is [scriptblock]) { $first = $case[2]; $until = [Math]::Min($case[3], $last) }
  else { $first = Get-Group $case[1]; $until = Get-Group $case[2]; if ($until -lt $first) { throw "$($case[0]): its end is before its start" } }
  $until = [Math]::Min($until + 1, $last); if ($until -eq 14) { $until = 15 }; if ($first -eq 15) { $first = 14 }
  foreach ($way in 'delete', 'typed over') {
    if ($way -eq 'typed over' -and $case[0] -like 'the *selected*') { continue }
    $steps += @{ Name = "$($case[0]), $way"; Groups = @($first..$until); Case = $case; Way = $way }
  }
}

if ($From -lt 0) { Invoke-Watched -Names ($steps | ForEach-Object { $_.Name }) -Folder (Join-Path (Get-Location).Path 'probe-out'); return }

# the paragraphs of a saved document.xml, short: a drawing by its id, a bookmark by its name (Word numbers them anew), no session ids
function Get-Lines([string]$path) {
  $xml = (Read-Part $path) -replace '(?s)^.*?<w:body>', '' -replace '(?s)<mc:AlternateContent>.*?<wp:docPr id="(\d+)".*?</mc:AlternateContent>', '[SHAPE $1]' -replace '(?s)<w:drawing>.*?<wp:docPr id="(\d+)".*?</w:drawing>', '[PICTURE $1]'
  $xml = $xml -replace ' (w:rsid\w*|w14:paraId|w14:textId|xml:space)="[^"]*"', '' -replace '<w:proofErr[^>]*>', '' -replace '<w:rPr>.*?</w:rPr>', '' -replace '<w:lang [^>]*>', ''
  foreach ($mark in [regex]::Matches($xml, '<w:bookmarkStart w:id="(\d+)" w:name="([^"]*)"[^>]*>')) { $xml = $xml.Replace($mark.Value, "[START $($mark.Groups[2].Value)]").Replace("<w:bookmarkEnd w:id=`"$($mark.Groups[1].Value)`"/>", "[END $($mark.Groups[2].Value)]") }
  $xml = $xml -replace '(<w:p[ >]|<w:p/>|</?w:sdtContent>|<w:sectPr)', "`n`$1"
  @($xml -split "`n" | Where-Object { $_ })
}
function Get-Place($doc, [string]$marker) {      # "te|xt"
  $bar = $marker.IndexOf('|'); $text = $marker.Remove($bar, 1)
  $range = $doc.Content; $range.Find.MatchCase = $true
  if (-not $range.Find.Execute($text)) { throw "'$text' is not found by Word" }
  $range.Start + $bar
}
function Shown([string]$text) { $text -replace "`r", '|' -replace '[\x00-\x1f]', '^' }

$asIs = Join-Path $Folder 'as-is.txt'      # the paragraphs as Word saves them, untouched
if ($From -eq 0) { Remove-Item $asIs -ErrorAction SilentlyContinue }
Start-Steps -From $From -Folder $Folder
$o = $script:word.Options; $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.SmartParaSelection = $false
$c = $script:word.AutoCorrect; $c.CorrectSentenceCaps = $false; $c.ReplaceText = $false
while (($number = Next-Step) -lt $steps.Count) {
  $step = $steps[$number]; $case = $step.Case
  "================ CASE $($step.Name)"
  $closed = @(Get-LeftOut | Where-Object { -not $steps[$_].Case } | ForEach-Object { $steps[$_].Groups })
  if ($case) { $without = @($step.Groups | Where-Object { $_ -in $closed }); if ($without) { "  without what Word does not open, after fence $($without -join ', ')" } }
  $file = Join-Path $Folder 'part.docx'; $saved = Join-Path $Folder "saved-$number.docx"
  $text = New-Part $file $step.Groups $(if ($case) { $closed })
  if ($case -and $case[1] -isnot [scriptblock] -and -not ($text.Contains($case[1].Replace('|', '')) -and $text.Contains($case[2].Replace('|', '')))) { '  not made: its place is in what Word does not open'; Leave-Out; continue }
  $doc = $null
  try {
    Set-Beat 'open'; $doc = $script:word.Documents.Open($file, $false, $true, $false)
    if ($null -eq $doc) { throw 'Word gave no document' }
    if (-not $case) {
      Set-Beat 'read'; "  text: $(Shown $doc.Content.Text)"
      foreach ($shape in $doc.Shapes) { "  shape $($shape.Name) anchor $($shape.Anchor.Start)..$($shape.Anchor.End)" }
      foreach ($control in $doc.ContentControls) { "  control $($control.ID) $($control.Range.Start)..$($control.Range.End)" }
      $doc.Bookmarks.ShowHidden = $true
      foreach ($mark in $doc.Bookmarks) { "  bookmark $($mark.Name) $($mark.Start)..$($mark.End)" }
    } else {
      Set-Beat 'select'; if ($case[1] -is [scriptblock]) { & $case[1] $doc } else { $doc.Range((Get-Place $doc $case[1]), (Get-Place $doc $case[2])).Select() }
      $s = $script:word.Selection; "  selected $($s.Start)..$($s.End) type $($s.Type): $(Shown $s.Text)"
      Set-Beat $step.Way; try { if ($step.Way -eq 'delete') { $null = $s.Delete() } else { $s.TypeText('Q') } } catch { "  Word refuses: $($_.Exception.Message)" }
    }
    Set-Beat 'save'; $doc.SaveAs2($saved, 12)
    Set-Beat 'close'; $doc.Close(0); $doc = $null
    $lines = Get-Lines $saved
    if (-not $case) { $lines | Where-Object { $_ -notlike '<w:sectPr*' } | ForEach-Object { "  $_" }; Add-Content $asIs $lines -Encoding utf8 }
    else {
      $was = @(Get-Content $asIs -Encoding utf8)
      $lines | Where-Object { $_ -notin $was } | ForEach-Object { "  now  $_" }
      "  left $($lines.Count - 1) paragraphs of: $(Shown (($lines -replace '</w:p>', '|' -replace '<[^>]*>', '') -join ''))"
    }
    "CASE $($step.Name) made"
  } catch {
    "  Word fails: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"
    exit 1      # the watch goes on with a new process and a new Word
  }
  Remove-Item $saved -ErrorAction SilentlyContinue
}
Stop-Steps

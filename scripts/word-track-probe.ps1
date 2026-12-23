# What real Word writes with Track Changes on (CI: word-automation-probe.yml, input script = "scripts/word-track-probe.ps1 -Part edits").
# Each case: a small document made here, one edit by Word as "Reviewer B" (marks already in it are by "Reviewer A" or by B), saved by
# Word, and the paragraphs that changed printed. The documents stay in probe-out as fixtures.
#   -Part edits : typing, deleting, Enter, joins, formatting, paste, replace, tables on a document without marks
#   -Part marks : the same edits on or beside marks of another author and of one's own
#   -Part stories : accept / reject all over notes, headers and text boxes, the change commands' order, a deletion over a comment, the dates in another time zone
#   -Part commands : accept over a selection that cuts a change, the stories of two sections, neighbouring changes, a move's halves, when a join records nothing
param([ValidateSet('edits', 'marks', 'stories', 'commands')][string]$Part = 'edits', [string]$Only = '')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$out = Join-Path $PWD "probe-out\track-$Part"; New-Item -ItemType Directory -Force $out | Out-Null

$ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$ByA = 'w:author="Reviewer A" w:date="2026-01-02T03:04:00Z"'
$ByB = 'w:author="Reviewer B" w:date="2026-01-02T03:04:00Z"'
$script:id = 100
function Run($text, $rPr = '') { "<w:r>$(if ($rPr) { "<w:rPr>$rPr</w:rPr>" })<w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function Para($content, $pPr = '') { "<w:p>$(if ($pPr) { "<w:pPr>$pPr</w:pPr>" })$content</w:p>" }
function Mark($kind, $who, $content = '') { $script:id++; if ($content) { "<w:$kind w:id=`"$($script:id)`" $who>$content</w:$kind>" } else { "<w:$kind w:id=`"$($script:id)`" $who/>" } }
function Add-Ins($who, $text) { Mark 'ins' $who (Run $text) }
function Add-Del($who, $text) { Mark 'del' $who ((Run $text) -replace 'w:t\b', 'w:delText') }
function Cell($content) { "<w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr>$content</w:tc>" }
function Row($cells, $trPr = '') { "<w:tr>$(if ($trPr) { "<w:trPr>$trPr</w:trPr>" })$cells</w:tr>" }
function Table($rows) { "<w:tbl><w:tblPr><w:tblW w:w=`"0`" w:type=`"auto`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2000`"/><w:gridCol w:w=`"2000`"/></w:tblGrid>$rows</w:tbl>" }
function Of($text) { Cell (Para (Run $text)) }

$plain = (Para (Run 'one two three')) + (Para ((Run 'four ') + (Run 'five' '<w:b/>') + (Run ' six'))) + (Para (Run 'seven eight') '<w:jc w:val="center"/>') + (Para (Run 'nine ten')) `
  + (Table ((Row ((Of 'c11') + (Of 'c12'))) + (Row ((Of 'c21') + (Of 'c22'))))) + (Para (Run 'last words')) `
  + (Para ((Run 'link ') + '<w:hyperlink r:id="rId3">' + (Run 'target') + '</w:hyperlink>' + (Run ' field ') + '<w:fldSimple w:instr=" AUTHOR ">' + (Run 'simple') + '</w:fldSimple>' + (Run ' code ') `
    + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Run 'result') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + (Run ' tail'))) `
  + (Para ((Run 'held ') + '<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>' + (Run 'control') + '</w:sdtContent></w:sdt>' + '<w:bookmarkStart w:id="1" w:name="here"/>' + (Run ' booked') + '<w:bookmarkEnd w:id="1"/>' + (Run ' done')))
$marks = (Para ((Run 'aa ') + (Add-Ins $ByA 'bbbb') + (Run ' cc'))) + (Para ((Run 'dd ') + (Add-Del $ByA 'eeee') + (Run ' ff'))) + (Para ((Run 'gg ') + (Add-Ins $ByB 'hhhh') + (Run ' ii'))) + (Para ((Run 'jj ') + (Add-Del $ByB 'kkkk') + (Run ' ll'))) `
  + (Para (Run 'mark ins A') "<w:rPr>$(Mark 'ins' $ByA)</w:rPr>") + (Para (Run 'mark del A') "<w:rPr>$(Mark 'del' $ByA)</w:rPr>") + (Para (Run 'mark ins B') "<w:rPr>$(Mark 'ins' $ByB)</w:rPr>") + (Para (Run 'mark del B') "<w:rPr>$(Mark 'del' $ByB)</w:rPr>") `
  + (Para ((Run 'look ') + (Run 'boldA' "<w:b/>$(Mark 'rPrChange' $ByA '<w:rPr/>')") + (Run ' end'))) + (Para ((Run 'mine ') + (Run 'boldB' "<w:b/>$(Mark 'rPrChange' $ByB '<w:rPr/>')") + (Run ' end'))) `
  + (Para (Run 'centred A') "<w:jc w:val=`"center`"/>$(Mark 'pPrChange' $ByA '<w:pPr/>')") + (Para (Run 'centred B') "<w:jc w:val=`"center`"/>$(Mark 'pPrChange' $ByB '<w:pPr/>')") `
  + (Table ((Row ((Of 'r11') + (Of 'r12'))) + (Row ((Cell (Para (Add-Ins $ByA 'rowinsA'))) + (Of 'r22')) (Mark 'ins' $ByA)) + (Row ((Of 'rowdelA') + (Of 'r32')) (Mark 'del' $ByA)) + (Row ((Cell (Para (Run 'cellmarkA') "<w:rPr>$(Mark 'ins' $ByA)</w:rPr>")) + (Of 'r42'))))) + (Para (Run 'finish here'))
# neighbours: one author twice an hour apart, two authors, an insertion beside a deletion, one insertion over a paragraph's end
$ByBLater = $ByB -replace 'T03', 'T04'
$near = (Para ((Run 'aa ') + (Add-Ins $ByB 'old') + (Add-Ins $ByBLater 'later') + (Run ' bb'))) + (Para ((Run 'cc ') + (Add-Ins $ByA 'fromA') + (Add-Ins $ByB 'fromB') + (Run ' dd'))) `
  + (Para ((Run 'ee ') + (Add-Del $ByB 'gone') + (Add-Ins $ByB 'new') + (Run ' ff'))) + (Para ((Run 'gg ') + (Add-Ins $ByB 'over')) "<w:rPr>$(Mark 'ins' $ByB)</w:rPr>") + (Para ((Add-Ins $ByB 'end') + (Run ' hh'))) `
  + (Para ((Run 'ii ') + (Mark 'ins' $ByB ((Run 'two') + (Run 'looks' '<w:b/>'))) + (Run ' jj')))
$flat = (Para (Run 'first line')) + (Para (Run 'second line')) + (Para (Run 'third line')) + (Para (Run 'fourth line')) + (Para ((Run 'fifth ') + (Add-Ins $ByA 'fromA') + (Run ' line'))) + (Para (Run 'sixth line'))
$sources = @{ plain = $plain; marks = $marks }
if ($Part -eq 'commands') { $sources.near = $near; $sources.flat = $flat }

function Write-Source($name, $body) {
  $path = Join-Path $out "$name.docx"
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  function Add-Part($entry, $xml) { $s = New-Object IO.StreamWriter($zip.CreateEntry($entry).Open(), (New-Object Text.UTF8Encoding $false)); $s.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $xml); $s.Dispose() }
  Add-Part '[Content_Types].xml' '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'
  Add-Part '_rels/.rels' '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  Add-Part 'word/_rels/document.xml.rels' '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>'
  Add-Part 'word/styles.xml' "<w:styles $ns><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=`"24`"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/><w:qFormat/></w:style><w:style w:type=`"paragraph`" w:styleId=`"Heading1`"><w:name w:val=`"heading 1`"/><w:basedOn w:val=`"Normal`"/><w:next w:val=`"Normal`"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val=`"0`"/></w:pPr><w:rPr><w:b/><w:sz w:val=`"32`"/></w:rPr></w:style></w:styles>"
  Add-Part 'word/settings.xml' "<w:settings $ns><w:trackRevisions/><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
  Add-Part 'word/document.xml' "<w:document $ns><w:body>$body<w:sectPr><w:pgSz w:w=`"11906`" w:h=`"16838`"/><w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"708`" w:footer=`"708`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"
  $zip.Dispose()
  $path
}

function Read-Part($path, $entry) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $e = $zip.GetEntry($entry); if (-not $e) { return $null }; $r = New-Object IO.StreamReader($e.Open()); try { $r.ReadToEnd() } finally { $r.Dispose() } } finally { $zip.Dispose() }
}
# the body, one paragraph / row to a line, without session ids; dates cut to old (the source's) and new
function Get-Lines($path) {
  $xml = Read-Part $path 'word/document.xml'
  $xml = $xml -replace '^[\s\S]*?<w:body>', '' -replace '</w:body>[\s\S]*$', ''
  $xml = $xml -replace ' (w:rsid\w*|w14:paraId|w14:textId|w16du:dateUtc)="[^"]*"', '' -replace ' w:date="2026-01-02T03:04:00Z"', ' old' -replace ' w:date="[^"]*"', ' new' -replace ' w:id="\d+"', '' -replace 'w:author="Reviewer (\w)"', '$1'
  $xml = $xml -replace '<w:proofErr[^>]*>', '' -replace '(</w:p>|</w:tr>|<w:tbl>|</w:tbl>|</w:tblGrid>)', "`$1`n"
  ($xml -split "`n") | Where-Object { $_.Trim() }
}

function New-Word {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false; $word.DisplayAlerts = 0
  $word.UserName = 'Reviewer B'; $word.UserInitials = 'RB'
  $o = $word.Options
  try { $o.UseLocalUserInfo = $true } catch { "UseLocalUserInfo: $($_.Exception.Message)" | Out-Host }
  $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.SmartParaSelection = $false
  $o.CheckSpellingAsYouType = $false; $o.CheckGrammarAsYouType = $false; $o.TabIndentKey = $false
  $c = $word.AutoCorrect
  $c.CorrectSentenceCaps = $false; $c.CorrectInitialCaps = $false; $c.CorrectDays = $false; $c.ReplaceText = $false; $c.CorrectTableCells = $false
  $word
}

# the place `offset` characters (deleted ones counted, as Word's ranges do) into paragraph `p` (1-based)
function At($p, $offset, $length = 0) { $start = $doc.Paragraphs.Item($p).Range.Start + $offset; $doc.Range($start, $start + $length).Select() }
function Span($p, $offset, $p2, $offset2) { $doc.Range($doc.Paragraphs.Item($p).Range.Start + $offset, $doc.Paragraphs.Item($p2).Range.Start + $offset2).Select() }
function Type-Text($text) { $word.Selection.TypeText($text) }
function Back($n = 1) { for ($i = 0; $i -lt $n; $i++) { $word.Selection.TypeBackspace() } }
function Fwd($n = 1) { for ($i = 0; $i -lt $n; $i++) { $null = $word.Selection.Delete(1, 1) } }
function Enter { $word.Selection.TypeParagraph() }
function Replace-All($find, $with) { $f = $doc.Content.Find; $null = $f.Execute($find, $true, $false, $false, $false, $false, $true, 0, $false, $with, 2) }
function Paste-Lines($lines) { Set-Clipboard -Value ($lines -join "`r`n"); $word.Selection.PasteSpecial($false, $false, 0, $false, 2) }
function Select-FirstRow { $t = $doc.Tables.Item(1); $doc.Range($t.Cell(1, 1).Range.Start, $t.Cell(1, 2).Range.End).Select() }

$baseline = @{}
$script:casesAsked = 0; $script:casesNotMade = @()
# made again in a new Word when it fails, up to three times; the lines are those word-probe-made.ps1 counts
function Case($name, $source, [scriptblock]$edit) {
  if ($Only -and $name -notmatch $Only) { return }
  "=== $name"
  $script:casesAsked++
  foreach ($try in 1, 2, 3) {
    $script:doc = $null
    try {
      $script:doc = $word.Documents.Open($files[$source], $false, $true, $false)
      if ($null -eq $doc) { throw 'Word gave no document' }
      & $edit | ForEach-Object { "    $_" }
      $path = Join-Path $out "$name.docx"
      $doc.SaveAs2($path, 12)
      $doc.Close(0); $script:doc = $null
      $now = @(Get-Lines $path); $before = $baseline[$source]
      $first = 0; while ($first -lt $now.Count -and $first -lt $before.Count -and $now[$first] -ceq $before[$first]) { $first++ }
      $last = 0; while ($last -lt $now.Count - $first -and $last -lt $before.Count - $first -and $now[$now.Count - 1 - $last] -ceq $before[$before.Count - 1 - $last]) { $last++ }
      if ($first -ge $now.Count - $last) { if ($now.Count -eq $before.Count) { '  (nothing changed)' } else { "  ($($before.Count - $now.Count) lines gone from line $($first + 1))" } }
      else { for ($i = $first; $i -lt $now.Count - $last; $i++) { "  $($now[$i])" } }
      "CASE $name made"
      return
    } catch {
      "CASE $name try $try FAILED: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))"
      try { $word.Quit(0) } catch { }
      $script:word = New-Word
    }
  }
  $script:casesNotMade += $name
}

$files = @{}
foreach ($name in $sources.Keys) { $files[$name] = Write-Source "source-$name" $sources[$name] }
if ($Part -eq 'stories') { tzutil /s 'Israel Standard Time'; [TimeZoneInfo]::ClearCachedData() }
$word = New-Word
try {
  "Word $($word.Version) build $($word.Build), user '$($word.UserName)'"
  foreach ($name in $sources.Keys) {
    $d = $word.Documents.Open($files[$name], $false, $true, $false)
    "source ${name}: tracking $($d.TrackRevisions), $($d.Revisions.Count) revisions, $($d.Paragraphs.Count) paragraphs"
    $path = Join-Path $out "source-$name-word.docx"; $d.SaveAs2($path, 12); $d.Close(0)
    $baseline[$name] = @(Get-Lines $path)
    "--- $name as Word saves it"; $baseline[$name] | ForEach-Object { "  $_" }
  }

  if ($Part -eq 'edits') {
    Case 'type-middle' plain { At 1 5; Type-Text 'X' }
    Case 'type-three-keys' plain { At 1 5; Type-Text 'X'; Type-Text 'Y'; Type-Text 'Z' }
    Case 'type-start' plain { At 1 0; Type-Text 'X' }
    Case 'type-end' plain { At 1 13; Type-Text 'X' }
    Case 'type-after-bold' plain { At 2 9; Type-Text 'X' }
    Case 'type-tab-and-break' plain { At 1 5; Type-Text "a`tb"; $word.Selection.InsertBreak(6) }
    Case 'page-break' plain { At 1 5; $word.Selection.InsertBreak(7) }
    Case 'type-then-backspace-past' plain { At 1 5; Type-Text 'XY'; Back 4 }
    Case 'backspace-three' plain { At 1 5; Back 3 }
    Case 'backspace-three-then-type' plain { At 1 5; Back 3; Type-Text 'X' }
    Case 'delete-three-then-type' plain { At 1 5; Fwd 3; Type-Text 'X' }
    Case 'delete-selection' plain { At 1 4 3; Fwd }
    Case 'delete-over-bold' plain { At 2 3 8; Fwd }
    Case 'type-over-selection' plain { At 1 4 3; Type-Text 'X' }
    Case 'enter-middle' plain { At 1 5; Enter }
    Case 'enter-start' plain { At 1 0; Enter }
    Case 'enter-end' plain { At 1 13; Enter }
    Case 'enter-end-centred-type' plain { At 3 11; Enter; Type-Text 'X' }
    Case 'enter-over-selection' plain { At 1 4 3; Enter }
    Case 'enter-twice-then-type' plain { At 1 5; Enter; Enter; Type-Text 'X' }
    Case 'enter-then-backspace' plain { At 1 5; Enter; Back }
    Case 'join-backspace-centred' plain { At 3 0; Back }
    Case 'join-backspace' plain { At 2 0; Back }
    Case 'join-delete' plain { At 1 13; Fwd }
    Case 'join-then-type' plain { At 2 0; Back; Type-Text 'X' }
    Case 'delete-across' plain { Span 1 4 2 5; Fwd }
    Case 'delete-across-three' plain { Span 1 4 3 5; Fwd }
    Case 'type-across' plain { Span 1 4 2 5; Type-Text 'X' }
    Case 'delete-paragraph' plain { Span 2 0 3 0; Fwd }
    Case 'delete-over-table' plain { $doc.Range($doc.Paragraphs.Item(4).Range.Start + 5, $doc.Tables.Item(1).Range.End).Select(); Fwd }
    Case 'delete-all' plain { $word.Selection.WholeStory(); Fwd }
    Case 'bold' plain { At 1 4 3; $word.Selection.Font.Bold = 1 }
    Case 'bold-then-off' plain { At 1 4 3; $word.Selection.Font.Bold = 1; $word.Selection.Font.Bold = 0 }
    Case 'bold-then-italic' plain { At 1 4 3; $word.Selection.Font.Bold = 1; $word.Selection.Font.Italic = 1 }
    Case 'unbold' plain { At 2 5 4; $word.Selection.Font.Bold = 0 }
    Case 'bold-typed' plain { At 1 5; Type-Text 'XYZ'; At 1 5 3; $word.Selection.Font.Bold = 1 }
    Case 'bold-whole-paragraph' plain { Span 1 0 2 0; $word.Selection.Font.Bold = 1 }
    Case 'upper-case' plain { At 1 4 3; $word.Selection.Range.Case = 1 }
    Case 'align' plain { At 1 4; $word.Selection.ParagraphFormat.Alignment = 1 }
    Case 'align-back' plain { At 1 4; $word.Selection.ParagraphFormat.Alignment = 1; $word.Selection.ParagraphFormat.Alignment = 0 }
    Case 'align-changed' plain { At 3 4; $word.Selection.ParagraphFormat.Alignment = 2 }
    Case 'style' plain { At 1 4; $word.Selection.Style = 'Heading 1' }
    Case 'style-centred' plain { At 3 4; $word.Selection.Style = 'Heading 1' }
    Case 'list-on' plain { At 1 4; $word.Selection.Range.ListFormat.ApplyBulletDefault() }
    Case 'replace-all' plain { Replace-All 'e' 'X' }
    Case 'replace-all-longer' plain { Replace-All 'two' 'twenty' }
    Case 'replace-all-nothing' plain { Replace-All 'two ' '' }
    Case 'paste-text' plain { At 1 5; Paste-Lines 'pasted' }
    Case 'paste-lines' plain { At 1 5; Paste-Lines 'p1', 'p2', 'p3' }
    Case 'paste-over' plain { At 1 4 3; Paste-Lines 'pasted' }
    Case 'move-words' plain { At 1 4 4; $word.Selection.Cut(); At 4 5; $word.Selection.Paste() }
    Case 'move-paragraph' plain { Span 1 0 2 0; $word.Selection.Cut(); At 4 0; $word.Selection.Paste() }
    Case 'move-paragraph-up' plain { Span 2 0 3 0; $word.Selection.Range.Relocate(0) }
    Case 'cell-type' plain { At 5 1; Type-Text 'X' }
    Case 'cell-enter' plain { At 5 2; Enter }
    Case 'table-new' plain { At 4 0; $null = $doc.Tables.Add($word.Selection.Range, 2, 2, 1, 0) }
    Case 'table-row-below' plain { At 5 1; $word.Selection.InsertRowsBelow() }
    Case 'table-row-below-type' plain { At 5 1; $word.Selection.InsertRowsBelow(); $word.Selection.Collapse(1); Type-Text 'X' }
    Case 'table-row-delete' plain { At 5 1; $word.Selection.Rows.Delete() }
    Case 'table-row-new-then-delete' plain { At 5 1; $word.Selection.InsertRowsBelow(); $word.Selection.Rows.Delete() }
    Case 'table-column-right' plain { At 5 1; $word.Selection.InsertColumnsRight() }
    Case 'table-column-delete' plain { At 5 1; $word.Selection.Columns.Delete() }
    Case 'table-delete' plain { At 5 1; $word.Selection.Tables.Item(1).Delete() }
    Case 'table-merge' plain { Select-FirstRow; $word.Selection.Cells.Merge() }
    Case 'table-split' plain { At 5 1; $word.Selection.Cells.Split(1, 2, $false) }
    Case 'table-cells-text-delete' plain { Select-FirstRow; Fwd }
    Case 'table-shading' plain { At 5 1; $word.Selection.Cells.Item(1).Shading.BackgroundPatternColor = 65535 }
    Case 'footnote-new' plain { At 1 5; $null = $doc.Footnotes.Add($word.Selection.Range, [Type]::Missing, 'note text') }
    $last = { param($back) $doc.Paragraphs.Item($doc.Paragraphs.Count - $back).Range }
    Case 'delete-link-and-fields' plain { (& $last 1).Select(); Fwd }
    Case 'delete-control-and-bookmark' plain { $r = & $last 0; $doc.Range($r.Start, $r.End - 1).Select(); Fwd }
    Case 'delete-link-text' plain { (& $last 1).Hyperlinks.Item(1).Range.Select(); Fwd }
    Case 'type-in-link' plain { $r = (& $last 1).Hyperlinks.Item(1).Range; $r.Collapse(0); $r.Move(1, -2) | Out-Null; $r.Select(); Type-Text 'X' }
    Case 'bold-link-and-fields' plain { (& $last 1).Select(); $word.Selection.Font.Bold = 1 }
    Case 'field-new' plain { At 1 5; $null = $doc.Fields.Add($word.Selection.Range, -1, 'PAGE', $false) }
    Case 'margins' plain { $doc.Sections.Item(1).PageSetup.LeftMargin = 90 }
    Case 'tracking-off' plain { $doc.TrackRevisions = $false; At 1 5; Type-Text 'X' }
    if (-not $Only) {
      '--- parts of type-middle'
      "  raw: $([regex]::Match((Read-Part (Join-Path $out 'type-middle.docx') 'word/document.xml'), '<w:p [\s\S]*?</w:p>').Value)"
      "  settings: $(Read-Part (Join-Path $out 'type-middle.docx') 'word/settings.xml')"
      "  people: $(Read-Part (Join-Path $out 'type-middle.docx') 'word/people.xml')"
      "  settings, tracking off: '$([regex]::Match((Read-Part (Join-Path $out 'tracking-off.docx') 'word/settings.xml'), '<w:trackRevisions[^>]*>').Value)'"
      "  footnote: $([regex]::Match((Read-Part (Join-Path $out 'footnote-new.docx') 'word/footnotes.xml'), '<w:footnote w:id="1">[\s\S]*').Value)"
    }
  }

  if ($Part -eq 'marks') {
    # 1 'aa [bbbb]A cc'  2 'dd {eeee}A ff'  3 'gg [hhhh]B ii'  4 'jj {kkkk}B ll'  5 mark ins A  6 mark del A  7 mark ins B  8 mark del B
    # 9 'look boldA end'  10 'mine boldB end'  11 centred A  12 centred B  table  then 'finish here'
    Case 'insA-type-inside' marks { At 1 5; Type-Text 'X' }
    Case 'insA-type-after' marks { At 1 7; Type-Text 'X' }
    Case 'insA-delete-part' marks { At 1 4 2; Fwd }
    Case 'insA-delete-over' marks { At 1 1 8; Fwd }
    Case 'insA-type-over' marks { At 1 4 2; Type-Text 'X' }
    Case 'insA-enter' marks { At 1 5; Enter }
    Case 'insA-bold' marks { At 1 3 4; $word.Selection.Font.Bold = 1 }
    Case 'insB-type-inside' marks { At 3 5; Type-Text 'X' }
    Case 'insB-type-after' marks { At 3 7; Type-Text 'X' }
    Case 'insB-delete-part' marks { At 3 4 2; Fwd }
    Case 'insB-delete-over' marks { At 3 1 8; Fwd }
    Case 'insB-enter' marks { At 3 5; Enter }
    Case 'insB-bold' marks { At 3 3 4; $word.Selection.Font.Bold = 1 }
    Case 'delA-type-inside' marks { At 2 5; Type-Text 'X' }
    Case 'delA-delete-over' marks { At 2 1 8; Fwd }
    Case 'delA-type-over' marks { At 2 1 8; Type-Text 'X' }
    Case 'delA-enter-inside' marks { At 2 5; Enter }
    Case 'delA-bold-over' marks { At 2 1 8; $word.Selection.Font.Bold = 1 }
    Case 'delB-type-inside' marks { At 4 5; Type-Text 'X' }
    Case 'delB-delete-over' marks { At 4 1 8; Fwd }
    Case 'markinsA-enter-middle' marks { At 5 4; Enter }
    Case 'markinsA-join' marks { At 5 10; Fwd }
    Case 'markdelA-enter-middle' marks { At 6 4; Enter }
    Case 'markdelA-join' marks { At 6 10; Fwd }
    Case 'markinsB-enter-middle' marks { At 7 4; Enter }
    Case 'markinsB-join' marks { At 7 10; Fwd }
    Case 'marks-delete-across' marks { Span 5 5 9 2; Fwd }
    Case 'lookA-unbold' marks { At 9 5 5; $word.Selection.Font.Bold = 0 }
    Case 'lookA-italic' marks { At 9 5 5; $word.Selection.Font.Italic = 1 }
    Case 'lookA-type-inside' marks { At 9 7; Type-Text 'X' }
    Case 'lookA-delete-part' marks { At 9 6 2; Fwd }
    Case 'lookB-unbold' marks { At 10 5 5; $word.Selection.Font.Bold = 0 }
    Case 'lookB-italic' marks { At 10 5 5; $word.Selection.Font.Italic = 1 }
    Case 'centredA-back' marks { At 11 2; $word.Selection.ParagraphFormat.Alignment = 0 }
    Case 'centredA-right' marks { At 11 2; $word.Selection.ParagraphFormat.Alignment = 2 }
    Case 'centredB-back' marks { At 12 2; $word.Selection.ParagraphFormat.Alignment = 0 }
    Case 'centredB-right' marks { At 12 2; $word.Selection.ParagraphFormat.Alignment = 2 }
    Case 'centredA-enter' marks { At 11 3; Enter }
    Case 'rowinsA-delete' marks { $doc.Tables.Item(1).Rows.Item(2).Delete() }
    Case 'rowdelA-delete' marks { $doc.Tables.Item(1).Rows.Item(3).Delete() }
    Case 'marks-delete-all' marks { $word.Selection.WholeStory(); Fwd }
    Case 'marks-bold-all' marks { $word.Selection.WholeStory(); $word.Selection.Font.Bold = 1 }
    Case 'marks-replace-all' marks { Replace-All 'e' 'X' }
    Case 'marks-replace-over-edge' marks { Replace-All 'aa bb' 'X' }
    # tracking switched off: the marks already there
    Case 'off-insA-type-inside' marks { $doc.TrackRevisions = $false; At 1 5; Type-Text 'X' }
    Case 'off-insA-type-after' marks { $doc.TrackRevisions = $false; At 1 7; Type-Text 'X' }
    Case 'off-insA-delete-part' marks { $doc.TrackRevisions = $false; At 1 4 2; Fwd }
    Case 'off-insA-enter' marks { $doc.TrackRevisions = $false; At 1 5; Enter }
    Case 'off-delA-type-inside' marks { $doc.TrackRevisions = $false; At 2 5; Type-Text 'X' }
    Case 'off-delA-delete-over' marks { $doc.TrackRevisions = $false; At 2 1 8; Fwd }
    Case 'off-markdelA-join' marks { $doc.TrackRevisions = $false; At 6 10; Fwd }
    Case 'off-markinsA-enter-middle' marks { $doc.TrackRevisions = $false; At 5 4; Enter }
    Case 'off-markinsA-join' marks { $doc.TrackRevisions = $false; At 5 10; Fwd }
    Case 'off-markdelA-type-over-join' marks { $doc.TrackRevisions = $false; Span 6 5 7 4; Type-Text 'X' }
    Case 'off-lead-join-markins' marks { $doc.TrackRevisions = $false; At 4 11; Fwd }
    Case 'off-delete-into-centredA' marks { $doc.TrackRevisions = $false; Span 10 3 11 3; Type-Text 'X' }
    Case 'off-row-below-cellmarkA' marks { $doc.TrackRevisions = $false; $doc.Tables.Item(1).Cell(4, 1).Select(); $word.Selection.InsertRowsBelow() }
    Case 'off-column-right-cellmarkA' marks { $doc.TrackRevisions = $false; $doc.Tables.Item(1).Cell(4, 1).Select(); $word.Selection.InsertColumnsRight() }
    Case 'off-row-below-rowinsA' marks { $doc.TrackRevisions = $false; $doc.Tables.Item(1).Cell(2, 1).Select(); $word.Selection.InsertRowsBelow() }
    Case 'row-below-cellmarkA' marks { $doc.Tables.Item(1).Cell(4, 1).Select(); $word.Selection.InsertRowsBelow() }
    Case 'off-lookA-unbold' marks { $doc.TrackRevisions = $false; At 9 5 5; $word.Selection.Font.Bold = 0 }
    Case 'off-lookA-italic' marks { $doc.TrackRevisions = $false; At 9 5 5; $word.Selection.Font.Italic = 1 }
    Case 'off-centredA-right' marks { $doc.TrackRevisions = $false; At 11 2; $word.Selection.ParagraphFormat.Alignment = 2 }
  }

  if ($Part -eq 'stories') {
    # the marks left in every part of a saved case
    function Show-Parts($name) {
      $path = Join-Path $out "$name.docx"
      if (-not (Test-Path $path)) { return "  $name was not saved" }
      $zip = [IO.Compression.ZipFile]::OpenRead($path); $parts = @($zip.Entries | ForEach-Object { $_.FullName } | Where-Object { $_ -match '^word/(document|footnotes|endnotes|comments|header\d|footer\d)\.xml$' }); $zip.Dispose()
      foreach ($part in $parts | Sort-Object) {
        $xml = Read-Part $path $part
        $found = [regex]::Matches($xml, '<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange) ') | Group-Object Value | ForEach-Object { "$($_.Name.Trim('<', ' '))=$($_.Count)" }
        $words = ([regex]::Matches($xml, '<w:(t|delText)( [^>]*)?>([^<]*)<') | ForEach-Object { $_.Groups[3].Value }) -join '|'
        "  ${part}: $(if ($found) { $found -join ' ' } else { 'no marks' }) :: $words"
      }
    }
    # one insertion and one deletion in the body, a footnote, an endnote, a header, a text box and a comment
    function Fill-Stories {
      $doc.TrackRevisions = $false
      $note = $doc.Footnotes.Add($doc.Paragraphs.Item(1).Range.Words.Item(1), [Type]::Missing, 'foot old words'); $end = $doc.Endnotes.Add($doc.Paragraphs.Item(2).Range.Words.Item(1), [Type]::Missing, 'end old words')
      $head = $doc.Sections.Item(1).Headers.Item(1).Range; $head.Text = 'head old words'
      $box = $doc.Shapes.AddTextbox(1, 200, 200, 150, 60, $doc.Paragraphs.Item(4).Range); $box.TextFrame.TextRange.Text = 'box old words'
      $comment = $doc.Comments.Add($doc.Paragraphs.Item(4).Range.Words.Item(1), 'comment old words')
      $doc.TrackRevisions = $true
      foreach ($range in @($doc.Paragraphs.Item(4).Range, $note.Range, $end.Range, $doc.Sections.Item(1).Headers.Item(1).Range, $box.TextFrame.TextRange, $comment.Range)) {
        $w = $range.Duplicate; $f = $w.Find; if ($range.Text -match 'old') { if ($f.Execute('old')) { $w.Delete() | Out-Null } } else { $w.Words.Item(1).Delete() | Out-Null }
        $range.InsertBefore('NEW ')
      }
      "Document.Revisions $($doc.Revisions.Count)"
      foreach ($story in $doc.StoryRanges) { "story $($story.StoryType): $($story.Revisions.Count) revisions" }
    }
    # the changes `step` comes to from the body's start, or from the footnote: which stories, and whether it wraps
    function Walk($step, $fromNote) {
      Fill-Stories
      if ($fromNote) { $doc.Footnotes.Item(1).Range.Select(); $word.Selection.Collapse(1) } else { $null = $word.Selection.HomeKey(6) }
      for ($i = 0; $i -lt 14; $i++) {
        $r = if ($step -eq 'next') { $word.Selection.NextRevision($true) } else { $word.Selection.PreviousRevision($true) }
        if (-not $r) { "$i nothing"; break }
        "$i story $($r.Range.StoryType) type $($r.Type) '$($r.Range.Text)'"
      }
    }
    $short = { $_ -match '^===|^    |^CASE ' }
    foreach ($do in 'none', 'accept', 'reject', 'accept-shown') {
      Case "stories-$do" plain { Fill-Stories; switch ($do) { 'accept' { $doc.AcceptAllRevisions() } 'reject' { $doc.RejectAllRevisions() } 'accept-shown' { $doc.AcceptAllRevisionsShown() } } } | Where-Object $short
      Show-Parts "stories-$do"
    }
    Case 'stories-next' plain { Walk 'next' $false } | Where-Object $short
    Case 'stories-previous' plain { Walk 'previous' $false } | Where-Object $short
    Case 'stories-next-from-note' plain { Walk 'next' $true } | Where-Object $short
    Case 'stories-previous-from-note' plain { Walk 'previous' $true } | Where-Object $short
    # a tracked deletion of commented text: whole, more, its start, its end; then accepted, rejected
    $commented = { $doc.TrackRevisions = $false; $null = $doc.Comments.Add($doc.Range($doc.Paragraphs.Item(1).Range.Start + 4, $doc.Paragraphs.Item(1).Range.Start + 7), 'said'); $doc.TrackRevisions = $true }
    Case 'comment-none' plain { & $commented }
    Case 'comment-delete-exact' plain { & $commented; At 1 4 3; Fwd; "comments $($doc.Comments.Count)" }
    Case 'comment-delete-over' plain { & $commented; At 1 2 8; Fwd; "comments $($doc.Comments.Count)" }
    Case 'comment-delete-start' plain { & $commented; At 1 2 4; Fwd; "comments $($doc.Comments.Count)" }
    Case 'comment-delete-end' plain { & $commented; At 1 6 4; Fwd; "comments $($doc.Comments.Count)" }
    Case 'comment-delete-accept' plain { & $commented; At 1 2 8; Fwd; $doc.AcceptAllRevisions(); "comments $($doc.Comments.Count)" }
    Case 'comment-delete-reject' plain { & $commented; At 1 2 8; Fwd; $doc.RejectAllRevisions(); "comments $($doc.Comments.Count)" }
    # a selection with a changed paragraph format, a deletion in it and one its end cuts, accepted once
    $mixed = { At 1 4; $word.Selection.ParagraphFormat.Alignment = 1; At 1 4 3; Fwd; At 2 0 4; Fwd }
    Case 'selection-none' plain { & $mixed }
    Case 'selection-accept' plain { & $mixed; Span 1 0 2 2; $word.Selection.Range.Revisions.AcceptAll(); "left $($doc.Revisions.Count)" }
    Case 'selection-reject' plain { & $mixed; Span 1 0 2 2; $word.Selection.Range.Revisions.RejectAll(); "left $($doc.Revisions.Count)" }
    # a section break with tracking on, for the sections' work
    Case 'section-break-new' plain { At 1 5; $word.Selection.InsertBreak(2) }
    Case 'date' plain { At 1 5; Type-Text 'X' }
    if (-not $Only) {
      "--- date: clock UTC $((Get-Date).ToUniversalTime().ToString('o')), local $((Get-Date).ToString('o'))"
      "  $([regex]::Match((Read-Part (Join-Path $out 'date.docx') 'word/document.xml'), '<w:ins [^>]*>').Value)"
    }
  }

  if ($Part -eq 'commands') {
    $left = { "left $($doc.Revisions.Count)" }
    $commented = { $doc.TrackRevisions = $false; $null = $doc.Comments.Add($doc.Range($doc.Paragraphs.Item(1).Range.Start + 4, $doc.Paragraphs.Item(1).Range.Start + 7), 'said'); $doc.TrackRevisions = $true }
    # a change cut by the selection's start, by its end, by both; a paragraph's change with part of its text selected
    foreach ($do in 'accept', 'reject') {
      $selected = { if ($do -eq 'accept') { $word.Selection.Range.Revisions.AcceptAll() } else { $word.Selection.Range.Revisions.RejectAll() }; & $left }
      $whole = { if ($do -eq 'accept') { $doc.AcceptAllRevisions() } else { $doc.RejectAllRevisions() } }
      Case "$do-del-cut-start" plain { At 1 4 7; Fwd; Span 1 7 1 13; & $selected }
      Case "$do-del-cut-end" plain { At 1 4 7; Fwd; Span 1 0 1 7; & $selected }
      Case "$do-del-inside" plain { At 1 4 7; Fwd; At 1 6 2; & $selected }
      Case "$do-ins-cut-start" plain { At 1 4; Type-Text 'NEWTEXT'; Span 1 7 1 15; & $selected }
      Case "$do-ins-inside" plain { At 1 4; Type-Text 'NEWTEXT'; At 1 6 2; & $selected }
      Case "$do-look-cut-start" plain { At 1 4 7; $word.Selection.Font.Bold = 1; Span 1 7 1 13; & $selected }
      Case "$do-align-part-selected" plain { At 1 4; $word.Selection.ParagraphFormat.Alignment = 1; At 1 4 3; & $selected }
      Case "$do-align-caret" plain { At 1 4; $word.Selection.ParagraphFormat.Alignment = 1; At 1 5; & $selected }
      Case "$do-comment-exact" plain { & $commented; At 1 4 3; Fwd; & $whole; "comments $($doc.Comments.Count)" }
      Case "$do-comment-start" plain { & $commented; At 1 2 4; Fwd; & $whole; "comments $($doc.Comments.Count)" }
      # one half of a move: what becomes of the other
      Case "$do-move-one-half" plain { Span 1 0 2 0; $word.Selection.Cut(); At 4 0; $word.Selection.Paste()
        foreach ($x in $doc.Revisions) { "revision type $($x.Type) '$($x.Range.Text)'" }
        $one = $doc.Revisions.Item(1); if ($do -eq 'accept') { $one.Accept() } else { $one.Reject() }; & $left }
      Case "$do-section-break" plain { At 1 5; $word.Selection.InsertBreak(2); & $whole; "sections $($doc.Sections.Count)" }
    }
    function Walk-From($step, $count) {
      for ($i = 0; $i -lt $count; $i++) {
        $x = if ($step -eq 'next') { $word.Selection.NextRevision($true) } else { $word.Selection.PreviousRevision($true) }
        if (-not $x) { "$i nothing"; break }
        "$i story $($x.Range.StoryType) type $($x.Type) revision '$($x.Range.Text)' selected '$($word.Selection.Text)'"
      }
    }
    Case 'near-next' near { "revisions $($doc.Revisions.Count)"; $null = $word.Selection.HomeKey(6); Walk-From 'next' 16 }
    Case 'near-previous' near { $null = $word.Selection.EndKey(6); Walk-From 'previous' 16 }
    Case 'near-accept-first' near { $null = $word.Selection.HomeKey(6); $null = $word.Selection.NextRevision($true); "selected '$($word.Selection.Text)'"; $word.Selection.Range.Revisions.AcceptAll(); & $left }
    # two sections, each with its own headers and footers for the first, the even and the other pages
    function Fill-Sections {
      $doc.TrackRevisions = $false
      $doc.Range($doc.Paragraphs.Item(4).Range.Start, $doc.Paragraphs.Item(4).Range.Start).InsertBreak(2)
      foreach ($n in 1, 2) {
        $section = $doc.Sections.Item($n); $section.PageSetup.DifferentFirstPageHeaderFooter = -1; $section.PageSetup.OddAndEvenPagesHeaderFooter = -1
        foreach ($kind in 1, 2, 3) { foreach ($h in $section.Headers.Item($kind), $section.Footers.Item($kind)) { if ($n -eq 2) { $h.LinkToPrevious = $false }; $h.Range.Text = 'words' } }
      }
      $doc.TrackRevisions = $true
      foreach ($n in 1, 2) {
        $section = $doc.Sections.Item($n)
        foreach ($kind in 1, 2, 3) { $section.Headers.Item($kind).Range.InsertBefore("S$n-head$kind "); $section.Footers.Item($kind).Range.InsertBefore("S$n-foot$kind ") }
        $section.Range.InsertBefore("S$n-body ")
      }
    }
    Case 'sections-next' plain { Fill-Sections; $null = $word.Selection.HomeKey(6); Walk-From 'next' 18 }
    Case 'sections-previous' plain { Fill-Sections; $null = $word.Selection.HomeKey(6); Walk-From 'previous' 18 }
    # when a deletion over paragraphs writes an empty w:pPrChange on the last one
    Case 'across-flat-1-2' flat { Span 1 3 2 3; Fwd }
    Case 'across-flat-1-3' flat { Span 1 3 3 3; Fwd }
    Case 'across-flat-1-4' flat { Span 1 3 4 3; Fwd }
    Case 'across-flat-start' flat { Span 1 0 3 3; Fwd }
    Case 'across-flat-to-insA' flat { Span 3 3 5 3; Fwd }
    Case 'across-flat-over-insA' flat { Span 4 3 6 3; Fwd }
    foreach ($pair in '5-6', '5-7', '6-7', '6-8', '7-8', '7-9', '8-9', '9-10', '10-11', '11-12') { $from, $to = [int[]]($pair -split '-'); Case "across-marks-$pair" marks { Span $from 3 $to 2; Fwd } }
    # a match that is partly in a deletion, and one with a deletion inside it
    Case 'replace-partly-deleted' marks { Replace-All 'dd ee' 'X' }
    Case 'replace-around-deleted' marks { Replace-All 'dd  ff' 'X' }
  }
  "CASES made $($script:casesAsked - $script:casesNotMade.Count) of $($script:casesAsked)"
} finally { $word.Quit(0) }

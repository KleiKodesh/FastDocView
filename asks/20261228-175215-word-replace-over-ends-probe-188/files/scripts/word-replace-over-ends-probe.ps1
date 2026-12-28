# What Word's Replace All over paragraphs' ends does at the ends of a table's cells, and with what stands at or over a paragraph's end: notes, bookmarks,
# comments, fields, links, tracked paragraph marks, list numbers, content controls, markup between two paragraphs.
#   scripts/ask-word.sh scripts/word-replace-over-ends-probe.ps1
# Each case on a new copy of a document made here. Printed: what Execute answered, the text (\r a paragraph's end, \a a cell's or a row's), whether one undo brings
# the text back, and for the documents without a table the paragraphs Word saves.
param([switch]$BodiesOnly,      # without the tables' cases
      [switch]$ControlsOnly,    # only what stands beside a content control of whole paragraphs, and a blank paragraph before a table
      [switch]$BreaksOnly,      # only line, page and column breaks
      [switch]$PropertiesOnly)  # only whose properties are left: from the first one's start or later, to the last one's start, inside it, or its end
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
. "$PSScriptRoot/word-probe-paragraphs.ps1"

function T([string]$text, [string]$look = '') { "<w:r>$(if ($look) { "<w:rPr>$look</w:rPr>" })<w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function P([string]$content, [string]$properties = '') { "<w:p>$(if ($properties) { "<w:pPr>$properties</w:pPr>" })$content</w:p>" }
function Mark([string]$kind) { "<w:r><w:fldChar w:fldCharType=`"$kind`"/></w:r>" }
function Code([string]$code) { (Mark 'begin') + "<w:r><w:instrText xml:space=`"preserve`"> $code </w:instrText></w:r>" + (Mark 'separate') }
function Cell([string]$content, [string]$more = '', [int]$width = 4000) { "<w:tc><w:tcPr><w:tcW w:w=`"$width`" w:type=`"dxa`"/>$more</w:tcPr>$content</w:tc>" }
function Row([string]$cells) { "<w:tr>$cells</w:tr>" }
function Table([string]$rows, [int]$width = 4000) { "<w:tbl><w:tblPr><w:tblW w:w=`"$(2 * $width)`" w:type=`"dxa`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"$width`"/><w:gridCol w:w=`"$width`"/></w:tblGrid>$rows</w:tbl>" }
$by = 'w:author="A" w:date="2026-01-01T00:00:00Z"'
$note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
$commentEnd = '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
function BookmarkStart([string]$name, [int]$id = 9) { "<w:bookmarkStart w:id=`"$id`" w:name=`"$name`"/>" }
function BookmarkEnd([int]$id = 9) { "<w:bookmarkEnd w:id=`"$id`"/>" }
function Control([string]$content) { "<w:sdt><w:sdtPr><w:id w:val=`"77`"/></w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>" }

$first = Row ((Cell ((P (T 'one')) + (P (T 'two')))) + (Cell (P (T 'three'))))
$tables = [ordered]@{
  'plain'  = Table ($first + (Row ((Cell (P '')) + (Cell (P (T 'four'))))))
  'nested' = Table ($first + (Row ((Cell (P '')) + (Cell ((Table (Row ((Cell (P (T 'in1')) '' 1500) + (Cell (P (T 'in2')) '' 1500))) 1500) + (P (T 'four')))))))
  'merged' = Table ($first + (Row (Cell (P (T 'four')) '<w:gridSpan w:val="2"/>' 8000)))
}
# find, new text, wildcards
$usual = @(@('^p', ' ', $false), @('^p', 'x^p', $false), @('^p', '^p^p', $false), @('^p', '', $false))
$more = @(@('^p^p', '^p', $false), @('^13', ' ', $true), @('^13{1,}', '^p', $true), @('three^p', 'X', $false), @('four^p', 'X', $false), @('two^p', 'X', $false),
  @('one^p', 'X', $false), @('before^p', 'X', $false), @('^pafter', 'X', $false))
$three = P (T 'three')
# each: three paragraphs, "one" "two" "three", with something at or over the first one's end
$bodies = [ordered]@{
  'nothing'                                = (P (T 'one' '<w:b/>') '<w:ind w:left="200"/>') + (P (T 'two' '<w:i/>') '<w:ind w:left="400"/>')
  'note at the first one''s end'           = (P ((T 'one') + $note)) + (P (T 'two'))
  'note at the second one''s start'        = (P (T 'one')) + (P ($note + (T 'two')))
  'bookmark over both'                     = (P ((BookmarkStart 'both') + (T 'one'))) + (P ((T 'two') + (BookmarkEnd)))
  'bookmark from inside to inside'         = (P ((T 'o') + (BookmarkStart 'both') + (T 'ne'))) + (P ((T 't') + (BookmarkEnd) + (T 'wo')))
  'bookmark at the first one''s end'       = (P ((T 'one') + (BookmarkStart 'point') + (BookmarkEnd))) + (P (T 'two'))
  'bookmark''s end between the paragraphs' = (P ((BookmarkStart 'first') + (T 'one'))) + (BookmarkEnd) + (P (T 'two'))
  'comment over both'                      = (P ('<w:commentRangeStart w:id="0"/>' + (T 'one'))) + (P ((T 'two') + $commentEnd))
  'comment''s end between the paragraphs'  = (P ('<w:commentRangeStart w:id="0"/>' + (T 'one'))) + '<w:commentRangeEnd w:id="0"/>' + (P ('<w:r><w:commentReference w:id="0"/></w:r>' + (T 'two')))
  'field over both'                        = (P ((Code 'QUOTE "a"') + (T 'one'))) + (P ((T 'two') + (Mark 'end')))
  'link at the first one''s end'           = (P ((T 'o') + '<w:hyperlink w:anchor="nowhere">' + (T 'ne') + '</w:hyperlink>')) + (P (T 'two'))
  'link at the second one''s start'        = (P (T 'one')) + (P ('<w:hyperlink w:anchor="nowhere">' + (T 'tw') + '</w:hyperlink>' + (T 'o')))
  'first mark inserted'                    = (P (T 'one') "<w:rPr><w:ins w:id=`"51`" $by/></w:rPr>") + (P (T 'two'))
  'second mark inserted'                   = (P (T 'one')) + (P (T 'two') "<w:rPr><w:ins w:id=`"51`" $by/></w:rPr>")
  'first mark deleted'                     = (P (T 'one') "<w:rPr><w:del w:id=`"51`" $by/></w:rPr>") + (P (T 'two'))
  'second mark deleted'                    = (P (T 'one')) + (P (T 'two') "<w:rPr><w:del w:id=`"51`" $by/></w:rPr>")
  'first one''s end text inserted'         = (P ((T 'o') + "<w:ins w:id=`"52`" $by>" + (T 'ne') + '</w:ins>')) + (P (T 'two'))
  'second one''s start text deleted'       = (P (T 'one')) + (P ("<w:del w:id=`"53`" $by><w:r><w:delText>gone</w:delText></w:r></w:del>" + (T 'two')))
  'properties changed, first'              = (P (T 'one') "<w:ind w:left=`"200`"/><w:pPrChange w:id=`"54`" $by><w:pPr/></w:pPrChange>") + (P (T 'two') '<w:ind w:left="400"/>')
  'properties changed, second'             = (P (T 'one') '<w:ind w:left="200"/>') + (P (T 'two') "<w:ind w:left=`"400`"/><w:pPrChange w:id=`"54`" $by><w:pPr/></w:pPrChange>")
  'list numbers, first'                    = (P (T 'one') '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + (P (T 'two'))
  'list numbers, second'                   = (P (T 'one')) + (P (T 'two') '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
  'control round the first'                = (Control (P (T 'one'))) + (P (T 'two'))
  'control round the second'               = (P (T 'one')) + (Control (P (T 'two')))
  'control round both'                     = Control ((P (T 'one')) + (P (T 'two')))
  'control in the text at the first''s end' = (P ((T 'o') + (Control (T 'ne')))) + (P (T 'two'))
  'nothing in the first but a bookmark'    = (P ((BookmarkStart 'point') + (BookmarkEnd))) + (P (T 'two'))
  'nothing in the second but a bookmark'   = (P (T 'one')) + (P ((BookmarkStart 'point') + (BookmarkEnd)))
}

function New-Document([string]$path, [string]$body) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $names = 'comments', 'footnotes', 'numbering'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/>" +
      (($names | ForEach-Object { "<Override PartName=`"/word/$_.xml`" ContentType=`"$wordType.$_+xml`"/>" }) -join '') + '</Types>'
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`">" + (($names | ForEach-Object { "<Relationship Id=`"$_`" Type=`"$office/$_`" Target=`"$_.xml`"/>" }) -join '') + '</Relationships>'
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/comments.xml' = "<w:comments $w><w:comment w:id=`"0`" $by w:initials=`"A`">$(P (T 'said'))</w:comment></w:comments>"
    'word/footnotes.xml' = "<w:footnotes $w><w:footnote w:type=`"separator`" w:id=`"-1`"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=`"continuationSeparator`" w:id=`"0`"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id=`"1`"><w:p><w:r><w:footnoteRef/></w:r>$(T ' noted')</w:p></w:footnote></w:footnotes>"
    'word/numbering.xml' = "<w:numbering $w><w:abstractNum w:abstractNumId=`"0`"><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%1.`"/></w:lvl></w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}

function TextOf($document) { $document.Content.Text -replace "`r", '\r' -replace "`a", '\a' -replace "`v", '\v' -replace "`f", '\f' -replace '[\x00-\x1f]', '^' }
$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null

# one case: the document opened, replaced, shown; undone and made again (a table's); saved (another's)
function Show-Case([string]$name, [string]$body, $asked, [bool]$isTable) {
  $path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'
  New-Document $path $body
  Invoke-WordCase "$name | '$($asked[0])' -> '$($asked[1])'$(if ($asked[2]) { ' wildcards' })" {
    $opened = $script:word.Documents.Open($path, $false, $false, $false)
    try {
      $before = TextOf $opened
      $find = $opened.Content.Find
      $find.ClearFormatting(); $find.Replacement.ClearFormatting()
      try { $done = $find.Execute($asked[0], $false, $false, $asked[2], $false, $false, $true, 0, $false, $asked[1], 2) } catch { $done = "refused: $($_.Exception.Message)" }
      $after = TextOf $opened
      "  $done $(if ($after -eq $before) { 'AS IT WAS ' })$after"
      if ($isTable) {
        $counts = foreach ($table in $opened.Tables) { "$($table.Range.Cells.Count) cells, $($table.Range.Paragraphs.Count) paragraphs" }
        "  tables $($opened.Tables.Count): $($counts -join '; '); body paragraphs $($opened.Paragraphs.Count)"
      }
      else {
        Remove-Item $saved -ErrorAction SilentlyContinue
        $opened.SaveAs2($saved, 12)
      }
      if ($after -ne $before) {
        $undone = $opened.Undo(1)
        if ((TextOf $opened) -ne $before) { "  one undo ($undone) leaves $(TextOf $opened)" }
      }
    }
    finally { $opened.Close(0) }
    # read once Word has let go of it: while the document is open Word holds the file
    if (-not $isTable) { foreach ($line in Get-Lines $saved) { "    $line" } }
  }
}

if ($BreaksOnly) {
  $page = '<w:r><w:br w:type="page"/></w:r>'; $column = '<w:r><w:br w:type="column"/></w:r>'; $line = '<w:r><w:br/></w:r>'
  $texts = [ordered]@{
    'a page break alone'  = (P (T 'one')) + (P $page) + (P (T 'two'))
    'breaks in the text'  = (P ((T 'one') + $line + (T 'two') + $page + (T 'three') + $column + (T 'four'))) + (P (T 'five'))
    'a section''s end'    = (P (T 'one')) + (P (T 'two') '<w:sectPr><w:type w:val="nextPage"/></w:sectPr>') + (P (T 'three'))
  }
  foreach ($name in $texts.Keys) {
    foreach ($ask in @(@('^p', '_', $false), @('^l', '_', $false), @('^13', '_', $true), @('^11', '_', $true), @('^m', '_', $false), @('^p^m', '_', $false))) { Show-Case $name $texts[$name] $ask $false }
  }
  Complete-WordCases
  return
}

if ($PropertiesOnly) {
  $body = (P (T 'one') '<w:ind w:left="200"/>') + (P (T 'two') '<w:ind w:left="400"/>') + $three
  foreach ($match in 'one^p', 'one^pt', 'one^ptwo', 'ne^p', 'ne^pt', 'ne^ptwo') { foreach ($new in '', 'X') { Show-Case 'properties' $body @($match, $new, $false) $false } }
  Complete-WordCases
  return
}

if ($ControlsOnly) {
  function Locked([string]$content) { "<w:sdt><w:sdtPr><w:id w:val=`"78`"/><w:lock w:val=`"sdtContentLocked`"/></w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>" }
  function Other([string]$content) { "<w:sdt><w:sdtPr><w:id w:val=`"79`"/></w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>" }
  $one = P (T 'one'); $two = P (T 'two') '<w:ind w:left="400"/>'; $four = P (T 'four') '<w:ind w:left="800"/>'
  $cell = { param($content) Table (Row ((Cell $content) + (Cell (P (T 'x'))))) }
  $asks = [ordered]@{
    'two in a control, joined before'      = @(($one + (Control ($two + $three)) + $four), 'e^p', 'X')
    'two in a control, joined after'       = @(($one + (Control ($two + $four)) + $three), 'r^p', 'X')
    'two in a control, all joined'         = @(($one + (Control ($two + $three)) + $four), '^p', ' ')
    'two in a control, joined inside'      = @(($one + (Control ($two + $four)) + $three), 'o^p', 'X')
    'a control of its own beside another'  = @(($one + (Control $two) + (Other $four) + $three), 'o^p', 'X')
    'a control in a control'               = @(($one + (Control ((Other $two) + $four)) + $three), 'e^p', 'X')
    'a control in a control, both ends'    = @(($one + (Control (Other $two)) + $three), '^p', ' ')
    'a locked control'                     = @(($one + (Locked $two) + $three), '^p', ' ')
    'a control with a table at its start'  = @(($one + (Control ((& $cell (P (T 'in'))) + $two)) + $three), '^p', ' ')
    'a control in a cell'                  = @(((& $cell ($one + (Control $two) + $three)) + $four), '^p', ' ')
    'a control in a cell, in the middle'   = @(((& $cell ($one + (Control ($two + $four)) + $three)) + $four), 'e^p', 'X')
    'a line end put in before a control'   = @(($one + (Control $two) + $three), 'e^p', 'e^px^p')
    'a line end put in after a control'    = @(($one + (Control $two) + $three), 'o^p', 'o^px^p')
    'a blank paragraph before a table'     = @(($one + (P '') + (& $cell $two) + $three), '^p', ' ')
    'the last letters before a control go' = @(($one + (Control $two) + $three), 'one^p', '')
    'all of a control goes with its end'   = @(($one + (Control $two) + $three), 'two^p', '')
    'a blank paragraph in a control'       = @(($one + (Control (P '')) + $three), '^p', ' ')
    'two blank ones, wildcards'            = @(($one + (P '') + (P '') + (& $cell $two) + $three), '^13{1,}', ' ', $true)
  }
  foreach ($name in $asks.Keys) { $ask = $asks[$name]; Show-Case $name $ask[0] @($ask[1], $ask[2], [bool]$ask[3]) $false }
  Remove-Item (Join-Path $folder 'asked.docx'), (Join-Path $folder 'saved.docx') -ErrorAction SilentlyContinue
  Complete-WordCases
  return
}
foreach ($kind in $(if ($BodiesOnly) { @() } else { $tables.Keys })) {
  $body = (P (T 'before')) + $tables[$kind] + (P (T 'after')) + (P (T 'end'))
  foreach ($asked in $(if ($kind -eq 'plain') { $usual + $more } else { $usual })) { Show-Case "$kind table" $body $asked $true }
}
foreach ($kind in $bodies.Keys) {
  Show-Case $kind ($bodies[$kind] + $three) @('one^ptwo', 'X', $false) $false
  Show-Case $kind ($bodies[$kind] + $three) @('^p', ' ', $false) $false
}
Remove-Item (Join-Path $folder 'asked.docx'), (Join-Path $folder 'saved.docx') -ErrorAction SilentlyContinue
Complete-WordCases

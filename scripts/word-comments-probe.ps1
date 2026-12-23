# What real Word writes for comments, and what it does to them under edits (word-automation-probe.yml, script input):
#   -Part source : comments made by Word itself (answers, a resolved one, ranges at a paragraph's edges, over two paragraphs, two on one
#                  range, in a table cell): every part that holds them, whole, and the styles they use
#   -Part edits  : each edit made by Word on that file: the body's marks and the comments left
#   -Part broken : files with marks taken away or moved: does Word open them, which comments does it show, what does it write back
#   -Part answers: answers to answers and answers without their root, as LibreOffice links them: does Word read, keep and delete them so
#   -Part edges  : typing over bold words with and without a comment, what is left of a comment whose text is deleted; then the
#                  harness's own files (--comment-edit, workflow input harness) opened in Word
#   -Part all    : the first three. Files go to probe-out (the run's artifact).
param([ValidateSet('source', 'edits', 'broken', 'answers', 'edges', 'all')][string]$Part = 'all')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
tzutil /s 'Israel Standard Time'      # so a local time and a UTC time differ in the files
$source = Join-Path $out 'comments-source.docx'
$mark = [string][char]5               # a comment's hidden mark in Word's text

$script:asked = 0; $script:notMade = @()
function Read-Part([string]$file, [string]$name) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try {
    $entry = $zip.GetEntry($name); if (-not $entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
    try { $reader.ReadToEnd() } finally { $reader.Dispose() }
  } finally { $zip.Dispose() }
}
function Short-Body([string]$xml) {
  $body = [regex]::Match($xml, '(?s)<w:body>(.*)<w:sectPr').Groups[1].Value
  $body = $body -replace ' (w:rsid\w*|w14:paraId|w14:textId|xml:space)="[^"]*"', '' -replace '(?s)<w:tblPr>.*?</w:tblPr>|<w:tblGrid>.*?</w:tblGrid>|<w:tcPr>.*?</w:tcPr>', ''
  $body = $body -replace '<w:commentRangeStart w:id="(-?\d+)"/>', '[S$1]' -replace '<w:commentRangeEnd w:id="(-?\d+)"/>', '[E$1]' -replace '<w:commentReference w:id="(-?\d+)"/>', '{REF$1}'
  $body -replace '</?w:t>', '' -replace '</w:p>', "</w:p>`n"
}
function Show-Comments($doc) {
  foreach ($c in $doc.Comments) {
    $parent = try { if ($c.Ancestor) { 'answers "' + $c.Ancestor.Range.Text + '"' } } catch { '' }
    '   comment "{0}" on "{1}" done={2} {3}' -f ($c.Range.Text -replace "`r", '|'), ($c.Scope.Text -replace "`r", '|' -replace "`a", '#' -replace $mark, '^'), $c.Done, $parent
  }
}
function New-Word {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false; $word.DisplayAlerts = 0
  $o = $word.Options
  $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.CheckSpellingAsYouType = $false; $o.CheckGrammarAsYouType = $false
  try { $o.SmartParaSelection = $false } catch { }
  $word.AutoCorrect.CorrectSentenceCaps = $false
  try { $o.UseLocalUserInfo = $true } catch { "UseLocalUserInfo: $($_.Exception.Message)" | Out-Host }
  $word.UserName = 'Dana Writer'; $word.UserInitials = 'DW'
  $word
}
function Range-Of($doc, [string]$text) {
  $range = $doc.Content; $range.Find.ClearFormatting()
  if (-not $range.Find.Execute($text, $true)) { throw "'$text' not found" }
  $range
}

if ($Part -in 'source', 'all' -or -not (Test-Path $source)) {
  $word = New-Word
  try {
    $doc = $word.Documents.Add()
    $doc.Content.Text = "alpha bravo charlie delta`recho foxtrot golf`rhotel india juliet`rkilo lima`rmike november`roscar`rpapa quebec`rTABLE`rromeo"
    $table = $doc.Tables.Add((Range-Of $doc 'TABLE'), 2, 2)
    $table.Cell(1, 1).Range.Text = 'sierra'; $table.Cell(1, 2).Range.Text = 'tango'; $table.Cell(2, 1).Range.Text = 'uniform'; $table.Cell(2, 2).Range.Text = 'victor'
    $a = $doc.Comments.Add((Range-Of $doc 'bravo'), 'on bravo')
    $null = $a.Replies.Add($a.Scope, 'an answer')
    $null = $a.Replies.Add($a.Scope, 'a second answer')
    $c = $doc.Comments.Add((Range-Of $doc 'echo'), 'on echo'); $c.Done = $true
    $null = $doc.Comments.Add((Range-Of $doc 'juliet'), "on juliet`rsecond paragraph")
    $null = $doc.Comments.Add($doc.Range((Range-Of $doc 'lima').Start, (Range-Of $doc 'mike').End), 'over two')
    $null = $doc.Comments.Add((Range-Of $doc 'oscar'), 'on oscar')
    $null = $doc.Comments.Add((Range-Of $doc 'quebec'), 'first on quebec')
    $null = $doc.Comments.Add((Range-Of $doc 'quebec'), 'second on quebec')
    $null = $doc.Comments.Add((Range-Of $doc 'sierra'), 'in a cell')
    $doc.SaveAs2($source, 12); $doc.Close(0)
    '===== SOURCE'
    $doc = $word.Documents.Open($source, $false, $true, $false); Show-Comments $doc; $doc.Close(0)
    Short-Body (Read-Part $source 'word/document.xml')
    foreach ($name in 'word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml', 'word/people.xml', 'word/_rels/document.xml.rels', '[Content_Types].xml') { "----- $name"; Read-Part $source $name }
    '----- the paragraph with bravo, whole'; [regex]::Match((Read-Part $source 'word/document.xml'), '(?s)<w:p [^>]*>.*?</w:p>').Value
    '----- styles'; ([regex]::Matches((Read-Part $source 'word/styles.xml'), '(?s)<w:style [^>]*>.*?</w:style>') | ForEach-Object Value | Where-Object { $_ -match 'annotation|Comment|Balloon' }) -join "`n"
  } finally { $word.Quit(0) }
}

if ($Part -in 'edits', 'edges', 'all') {
  # the caret at a text's start, at its end before the hidden marks, or past them
  function Caret($s, $doc, $text, $where) {
    $r = Range-Of $doc $text
    $at = if ($where -eq 'start') { $r.Start } else { $r.End }
    if ($where -eq 'past') { while ($doc.Range($at, $at + 1).Text -eq $mark) { $at++ } }
    $s.SetRange($at, $at)
  }
  function Pick($s, $doc, $from, $to, [switch]$Past) {
    $end = (Range-Of $doc $to).End
    if ($Past) { while ($doc.Range($end, $end + 1).Text -eq $mark) { $end++ } }
    $s.SetRange((Range-Of $doc $from).Start, $end)
  }
  function Line($s, $doc, $text) { $r = (Range-Of $doc $text).Paragraphs.Item(1).Range; $s.SetRange($r.Start, $r.End) }
  $cases = [ordered]@{
    'type at the start of bravo'          = { Caret $s $doc 'bravo' 'start'; $s.TypeText('X') }
    'type at the end of bravo'            = { Caret $s $doc 'bravo' 'end'; $s.TypeText('X') }
    'type past the marks of bravo'        = { Caret $s $doc 'bravo' 'past'; $s.TypeText('X') }
    'type at the paragraph start echo'    = { Caret $s $doc 'echo' 'start'; $s.TypeText('X') }
    'type at the paragraph end juliet'    = { Caret $s $doc 'juliet' 'end'; $s.TypeText('X') }
    'type past the marks juliet'          = { Caret $s $doc 'juliet' 'past'; $s.TypeText('X') }
    'End key then type in juliet'         = { Caret $s $doc 'hotel' 'start'; $null = $s.EndKey(5); $s.TypeText('X') }
    'Right key over juliet then type'     = { Caret $s $doc 'juliet' 'start'; $null = $s.MoveRight(1, 6); $s.TypeText('X') }
    'Right key over bravo then type'      = { Caret $s $doc 'bravo' 'start'; $null = $s.MoveRight(1, 5); $s.TypeText('X') }
    'Left key back to bravo then type'    = { Caret $s $doc 'charlie' 'start'; $null = $s.MoveLeft(1, 1); $s.TypeText('X') }
    'delete bravo'                        = { Pick $s $doc 'bravo' 'bravo'; $null = $s.Delete() }
    'delete bravo and its marks'          = { Pick $s $doc 'bravo' 'bravo' -Past; $null = $s.Delete() }
    'Shift+Right over bravo then delete'  = { Caret $s $doc 'bravo' 'start'; $null = $s.MoveRight(1, 5, 1); $null = $s.Delete() }
    'Shift+Right bravo and a space'       = { Caret $s $doc 'bravo' 'start'; $null = $s.MoveRight(1, 6, 1); $null = $s.Delete() }
    'Ctrl+Delete at bravo'                = { Caret $s $doc 'bravo' 'start'; $null = $s.Delete(2, 1) }
    'five Delete keys at bravo'           = { Caret $s $doc 'bravo' 'start'; 1..5 | ForEach-Object { $null = $s.Delete() } }
    'six Delete keys at bravo'            = { Caret $s $doc 'bravo' 'start'; 1..6 | ForEach-Object { $null = $s.Delete() } }
    'five Backspace keys after bravo'     = { Caret $s $doc 'bravo' 'end'; 1..5 | ForEach-Object { $s.TypeBackspace() } }
    'five Backspace keys past the marks'  = { Caret $s $doc 'bravo' 'past'; 1..5 | ForEach-Object { $s.TypeBackspace() } }
    'one Backspace past the marks'        = { Caret $s $doc 'bravo' 'past'; $s.TypeBackspace() }
    'two Backspace keys after the space'  = { Caret $s $doc 'charlie' 'start'; $s.TypeBackspace(); $s.TypeBackspace() }
    'type over bravo'                     = { Pick $s $doc 'bravo' 'bravo'; $s.TypeText('X') }
    'type over bravo and its marks'       = { Pick $s $doc 'bravo' 'bravo' -Past; $s.TypeText('X') }
    'delete alpha to bra'                 = { Pick $s $doc 'alpha' 'bra'; $null = $s.Delete() }
    'delete vo to char'                   = { Pick $s $doc 'vo' 'char'; $null = $s.Delete() }
    'delete alpha to charlie'             = { Pick $s $doc 'alpha' 'charlie'; $null = $s.Delete() }
    'type over alpha to charlie'          = { Pick $s $doc 'alpha' 'charlie'; $s.TypeText('X') }
    'delete the text of oscar'            = { Pick $s $doc 'oscar' 'oscar'; $null = $s.Delete() }
    'delete the line of oscar'            = { Line $s $doc 'oscar'; $null = $s.Delete() }
    'Home, Shift+End, delete oscar'       = { Caret $s $doc 'oscar' 'start'; $null = $s.EndKey(5, 1); $null = $s.Delete() }
    'Enter at the start of bravo'         = { Caret $s $doc 'bravo' 'start'; $s.TypeParagraph() }
    'Enter in bravo'                      = { Caret $s $doc 'bra' 'end'; $s.TypeParagraph() }
    'Enter at the end of bravo'           = { Caret $s $doc 'bravo' 'end'; $s.TypeParagraph() }
    'Enter at the end of juliet'          = { Caret $s $doc 'juliet' 'end'; $s.TypeParagraph(); $s.TypeText('X') }
    'End key, Enter, type at juliet'      = { Caret $s $doc 'hotel' 'start'; $null = $s.EndKey(5); $s.TypeParagraph(); $s.TypeText('X') }
    'Enter at the start of echo'          = { Caret $s $doc 'echo' 'start'; $s.TypeParagraph() }
    'join lima and mike'                  = { Line $s $doc 'kilo'; $s.SetRange($s.End - 1, $s.End); $null = $s.Delete() }
    'delete the line of kilo'             = { Line $s $doc 'kilo'; $null = $s.Delete() }
    'delete the line of mike'             = { Line $s $doc 'mike'; $null = $s.Delete() }
    'delete golf to nov'                  = { Pick $s $doc 'golf' 'nov'; $null = $s.Delete() }
    'delete quebec'                       = { Pick $s $doc 'quebec' 'quebec'; $null = $s.Delete() }
    'copy bravo, paste after romeo'       = { Pick $s $doc 'bravo' 'bravo'; $s.Copy(); Caret $s $doc 'romeo' 'end'; $s.Paste() }
    'copy bravo and its marks, paste'     = { Pick $s $doc 'bravo' 'bravo' -Past; $s.Copy(); Caret $s $doc 'romeo' 'end'; $s.Paste() }
    'copy the first line, paste'          = { Line $s $doc 'alpha'; $s.Copy(); Caret $s $doc 'romeo' 'start'; $s.Paste() }
    'cut the first line, paste'           = { Line $s $doc 'alpha'; $s.Cut(); Caret $s $doc 'romeo' 'start'; $s.Paste() }
    'replace all bravo'                   = { $null = $doc.Content.Find.Execute('bravo', $true, $false, $false, $false, $false, $true, 0, $false, 'X', 2) }
    'replace all bravo with nothing'      = { $null = $doc.Content.Find.Execute('bravo', $true, $false, $false, $false, $false, $true, 0, $false, '', 2) }
    'bold the first line'                 = { Line $s $doc 'alpha'; $s.Font.Bold = 1 }
    'clear the formatting of line one'    = { Line $s $doc 'alpha'; $s.ClearFormatting() }
    'delete the text of a cell'           = { Pick $s $doc 'sierra' 'sierra'; $null = $s.Delete() }
    'delete a cell''s row'                = { $doc.Tables.Item(1).Rows.Item(1).Delete() }
    'delete a column'                     = { $doc.Tables.Item(1).Columns.Item(1).Delete() }
    'delete the table'                    = { $doc.Tables.Item(1).Delete() }
    'select all, delete'                  = { $s.WholeStory(); $null = $s.Delete() }
    'delete the first comment'            = { $doc.Comments.Item(1).Delete() }
    'delete the first comment, all of it' = { $doc.Comments.Item(1).DeleteRecursively() }
    'delete an answer'                    = { $doc.Comments.Item(2).Delete() }
    'resolve the first comment'           = { $doc.Comments.Item(1).Done = $true }
    'open echo again'                     = { $doc.Comments.Item(4).Done = $false }
    'an answer to a resolved comment'     = { $c = $doc.Comments.Item(4); $null = $c.Replies.Add($c.Scope, 'late answer') }
    'edit a comment''s text'              = { $doc.Comments.Item(1).Range.InsertAfter(' and more') }
    'a comment at a caret in a word'      = { Caret $s $doc 'delt' 'end'; $null = $doc.Comments.Add($s.Range, 'at a caret') }
    'a comment in an empty paragraph'     = { $doc.Content.InsertParagraphAfter(); $r = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1); $null = $doc.Comments.Add($r, 'on nothing') }
    'a comment over part of another'      = { Pick $s $doc 'alpha' 'bra'; $null = $doc.Comments.Add($s.Range, 'overlaps') }
    'a comment on a whole paragraph'      = { $r = (Range-Of $doc 'romeo').Paragraphs.Item(1).Range; $null = $doc.Comments.Add($r, 'with the mark') }
    'a comment over a table'              = { $null = $doc.Comments.Add($doc.Tables.Item(1).Range, 'the table') }
    'a comment over two cells'            = { $t = $doc.Tables.Item(1); $s.SetRange($t.Cell(2, 1).Range.Start, $t.Cell(2, 2).Range.End); $null = $doc.Comments.Add($s.Range, 'two cells') }
    'a comment in a footnote'             = { $n = $doc.Footnotes.Add((Range-Of $doc 'romeo')); $n.Range.Text = 'note words'; $null = $doc.Comments.Add($n.Range, 'in a note') }
  }
  if ($Part -eq 'edges') {
    $all = $cases; $cases = [ordered]@{}
    $cases['type over a bold word, no comment'] = { (Range-Of $doc 'foxtrot').Font.Bold = 1; Pick $s $doc 'foxtrot' 'foxtrot'; $s.TypeText('X') }
    $cases['type over a bold commented word'] = { (Range-Of $doc 'bravo').Font.Bold = 1; Pick $s $doc 'bravo' 'bravo'; $s.TypeText('X') }
    $cases['type over a bold commented word at the paragraph start'] = { (Range-Of $doc 'echo').Font.Bold = 1; Pick $s $doc 'echo' 'echo'; $s.TypeText('X') }
    foreach ($name in 'delete bravo', 'delete alpha to charlie', 'delete the text of oscar', 'delete the line of oscar', 'delete a cell''s row', 'cut the first line, paste') { $cases[$name] = $all[$name] }
  }
  $before = @((Short-Body (Read-Part $source 'word/document.xml')) -split "`n")
  $word = New-Word
  try {
    $n = 0
    foreach ($name in $cases.Keys) {
      $n++
      $file = Join-Path $out ('edit-{0:00}.docx' -f $n)
      Copy-Item $source $file -Force
      "===== EDIT $n $name"; "CASE $name"; $script:asked++; $wrong = $null
      $doc = $word.Documents.Open($file, $false, $false, $false)
      try {
        $s = $word.Selection
        try { . $cases[$name] } catch { $wrong = $_.Exception.Message }
        Show-Comments $doc
        $doc.Save()
      } finally { $doc.Close(0) }
      (((Short-Body (Read-Part $file 'word/document.xml')) -split "`n") | Where-Object { $_ -notin $before }) -join "`n"
      if ($wrong) { "CASE $name FAILED: $wrong"; $script:notMade += $name } else { "CASE $name made" }
      if ($Part -eq 'edges' -or $name -match 'answer|resolve|again|edit a|caret|copy|cut|first comment|footnote') {
        foreach ($p in 'comments', 'commentsExtended', 'commentsIds', 'commentsExtensible') { "  -- $p"; [string](Read-Part $file "word/$p.xml") -replace '(?s)^.*?<(w:comments|w15:commentsEx|w16cid:commentsIds|w16cex:commentsExtensible)( [^>]*)?>', '' }
      }
      if ($name -match 'footnote') { '  -- footnotes'; Read-Part $file 'word/footnotes.xml' }
    }
  } finally { $word.Quit(0) }
}

if ($Part -in 'broken', 'answers', 'all') {
  $then = @{}
  $changes = [ordered]@{
    'no range end'                      = @{ 'word/document.xml' = { $args[0] -replace '<w:commentRangeEnd w:id="0"/>', '' } }
    'no range start'                    = @{ 'word/document.xml' = { $args[0] -replace '<w:commentRangeStart w:id="0"/>', '' } }
    'a reference alone'                 = @{ 'word/document.xml' = { $args[0] -replace '<w:commentRange(Start|End) w:id="0"/>', '' } }
    'a range without its reference'     = @{ 'word/document.xml' = { $args[0] -replace '<w:commentReference w:id="0"/>', '' } }
    'no marks of a comment at all'      = @{ 'word/document.xml' = { $args[0] -replace '<w:comment(RangeStart|RangeEnd|Reference) w:id="0"/>', '' } }
    'marks of a comment that is gone'   = @{ 'word/comments.xml' = { $args[0] -replace '(?s)<w:comment [^>]*w:id="0".*?</w:comment>', '' } }
    'an answer without its marks'       = @{ 'word/document.xml' = { $args[0] -replace '<w:comment(RangeStart|RangeEnd|Reference) w:id="1"/>', '' } }
    'end before start'                  = @{ 'word/document.xml' = { $args[0] -replace '<w:commentRangeStart w:id="0"/>', '<TMP/>' -replace '<w:commentRangeEnd w:id="0"/>', '<w:commentRangeStart w:id="0"/>' -replace '<TMP/>', '<w:commentRangeEnd w:id="0"/>' } }
    'only comments.xml'                 = @{ 'word/_rels/document.xml.rels' = { $args[0] -replace '<Relationship [^>]*(commentsExtended|commentsIds|commentsExtensible|people)\.xml"[^>]*/>', '' }; '[Content_Types].xml' = { $args[0] -replace '<Override [^>]*(commentsExtended|commentsIds|commentsExtensible|people)\.xml"[^>]*/>', '' }; 'word/commentsExtended.xml' = $null; 'word/commentsIds.xml' = $null; 'word/commentsExtensible.xml' = $null; 'word/people.xml' = $null }
    'no commentsIds and Extensible'     = @{ 'word/_rels/document.xml.rels' = { $args[0] -replace '<Relationship [^>]*(commentsIds|commentsExtensible)\.xml"[^>]*/>', '' }; '[Content_Types].xml' = { $args[0] -replace '<Override [^>]*(commentsIds|commentsExtensible)\.xml"[^>]*/>', '' }; 'word/commentsIds.xml' = $null; 'word/commentsExtensible.xml' = $null }
    'extended names a comment gone'     = @{ 'word/comments.xml' = { $args[0] -replace '(?s)<w:comment [^>]*w:id="1".*?</w:comment>', '' }; 'word/document.xml' = { $args[0] -replace '<w:comment(RangeStart|RangeEnd|Reference) w:id="1"/>', '' } }
    'a comment without date, initials'  = @{ 'word/comments.xml' = { $args[0] -replace '(<w:comment [^>]*?) w:date="[^"]*"', '$1' -replace '(<w:comment [^>]*?) w:initials="[^"]*"', '$1' } }
    'comments.xml in reversed order'    = @{ 'word/comments.xml' = { $x = $args[0]; $m = @([regex]::Matches($x, '(?s)<w:comment .*?</w:comment>') | ForEach-Object Value); $first = $x.IndexOf($m[0]); $lastEnd = $x.IndexOf('</w:comments>'); [array]::Reverse($m); $x.Substring(0, $first) + ($m -join '') + $x.Substring($lastEnd) } }
  }
  if ($Part -eq 'answers') {
    # the source's first comment has two answers: the second one made an answer to the first answer
    $toAnswer = @{ 'word/commentsExtended.xml' = { $ids = @([regex]::Matches($args[0], 'w15:commentEx w15:paraId="(\w+)"') | ForEach-Object { $_.Groups[1].Value }); $args[0] -replace "(w15:paraId=`"$($ids[2])`" w15:paraIdParent=`")\w+", ('${1}' + $ids[1]) } }
    $noRoot = @{ 'word/commentsExtended.xml' = { $args[0] -replace ' w15:paraIdParent="\w+"', '' }; 'word/comments.xml' = { $args[0] -replace '(?s)<w:comment [^>]*w:id="0".*?</w:comment>', '' }; 'word/document.xml' = { $args[0] -replace '<w:comment(RangeStart|RangeEnd|Reference) w:id="0"/>', '' } }
    $changes = [ordered]@{}
    $changes['an answer to an answer'] = $toAnswer
    $changes['an answer to an answer, its thread resolved'] = $toAnswer;         $then['an answer to an answer, its thread resolved'] = { $doc.Comments.Item(1).Done = $true }
    $changes['an answer to an answer, one more answer'] = $toAnswer;             $then['an answer to an answer, one more answer'] = { $c = $doc.Comments.Item(3); $null = $c.Replies.Add($c.Scope, 'answer three') }
    $changes['an answer to an answer, the first answer deleted'] = $toAnswer;    $then['an answer to an answer, the first answer deleted'] = { $doc.Comments.Item(2).Delete() }
    $changes['an answer to an answer, the first answer deleted with its answers'] = $toAnswer; $then['an answer to an answer, the first answer deleted with its answers'] = { $doc.Comments.Item(2).DeleteRecursively() }
    $changes['answers whose root is gone, no parent named'] = $noRoot
  }
  $word = New-Word
  try {
    $n = 0
    foreach ($name in $changes.Keys) {
      $n++
      $file = Join-Path $out ('broken-{0:00}.docx' -f $n)
      Copy-Item $source $file -Force
      "===== BROKEN $n $name"
      $zip = [IO.Compression.ZipFile]::Open($file, 'Update')
      try {
        foreach ($partName in $changes[$name].Keys) {
          $entry = $zip.GetEntry($partName); if (-not $entry) { "   (no $partName)"; continue }
          $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8); $text = $reader.ReadToEnd(); $reader.Dispose(); $entry.Delete()
          $change = $changes[$name][$partName]
          if ($null -eq $change) { continue }
          $made = & $change $text
          if ($made -ceq $text) { "   (nothing changed in $partName)" }
          $writer = [IO.StreamWriter]::new($zip.CreateEntry($partName).Open(), [Text.UTF8Encoding]::new($false)); $writer.Write($made); $writer.Dispose()
        }
      } finally { $zip.Dispose() }
      try {
        $doc = $word.Documents.Open($file, $false, $false, $false)
        $again = Join-Path $out ('broken-{0:00}-word.docx' -f $n)
        try { Show-Comments $doc; if ($then[$name]) { '   then:'; try { . $then[$name]; Show-Comments $doc } catch { "   FAILED: $($_.Exception.Message)" } }; $doc.SaveAs2($again, 12) } finally { $doc.Close(0) }
        ((Short-Body (Read-Part $again 'word/document.xml')) -split "`n")[0]
        foreach ($p in 'comments', 'commentsExtended') { "  -- $p"; [string](Read-Part $again "word/$p.xml") -replace '(?s)^.*?<(w:comments|w15:commentsEx)( [^>]*)?>', '' }
      } catch { "   WORD REFUSES IT: $($_.Exception.Message)" }
    }
  } finally { $word.Quit(0) }
}

if ($Part -eq 'edges') {
  $made = @(Get-ChildItem -Path $PWD -Recurse -Filter 'edge-*.docx' | Sort-Object Name)
  "===== OURS: $($made.Count) files of the harness"
  if (-not $made) { throw 'No files of the harness: run with the harness mode --comment-edit' }
  $word = New-Word
  try {
    foreach ($file in $made) {
      "===== $($file.Name)"; "CASE $($file.Name)"; $script:asked++
      ((Short-Body (Read-Part $file.FullName 'word/document.xml')) -split "`n" | Where-Object { $_ -match 'X|one<|two<' }) -join "`n"
      try {
        $doc = $word.Documents.Open($file.FullName, $false, $true, $false)
        try { Show-Comments $doc } finally { $doc.Close(0) }
        "CASE $($file.Name) made"
      } catch { "CASE $($file.Name) FAILED: Word refuses it: $($_.Exception.Message)"; $script:notMade += $file.Name }
    }
  } finally { $word.Quit(0) }
}
if ($script:asked) { "CASES made $($script:asked - $script:notMade.Count) of $($script:asked)" }

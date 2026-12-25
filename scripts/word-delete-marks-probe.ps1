# What a deletion does to whole and half fields, comments, and a bookmark from one cell of a table to the next: what Word leaves in the file.
#   word-automation-probe.yml, script: scripts/word-delete-marks-probe.ps1
# Each case on a new copy of one document made here, twice: Delete, and typed over. Printed: the paragraphs of document.xml that changed, and the comments left.
param([int]$From = -1, [string]$Folder)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-watch.ps1"
. "$PSScriptRoot/word-probe-paragraphs.ps1"

function T([string]$text) { "<w:r><w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function P([string]$content) { "<w:p>$content</w:p>" }
function Mark([string]$kind) { "<w:r><w:fldChar w:fldCharType=`"$kind`"/></w:r>" }
function Code([string]$code) { (Mark 'begin') + "<w:r><w:instrText xml:space=`"preserve`"> $code </w:instrText></w:r>" + (Mark 'separate') }
function Reference([int]$id) { "<w:commentRangeEnd w:id=`"$id`"/><w:r><w:commentReference w:id=`"$id`"/></w:r>" }
$cell = '<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>'
$body = (P (T 'fence01 here')) + (P ((T 'cplx one ') + (Code 'TITLE') + (T 'cplx held') + (Mark 'end') + (T ' cplx two'))) +
  (P (T 'fence02 here')) + (P ((T 'smpl one ') + '<w:fldSimple w:instr=" TITLE ">' + (T 'smpl held') + '</w:fldSimple>' + (T ' smpl two'))) +
  (P (T 'fence03 here')) + (P ((T 'link one ') + '<w:hyperlink w:anchor="nowhere">' + (T 'link held') + '</w:hyperlink>' + (T ' link two'))) +
  (P (T 'fence04 here')) + (P ((T 'cmta one ') + '<w:commentRangeStart w:id="0"/>' + (T 'cmta held') + (Reference 0) + (T ' cmta two'))) +
  (P (T 'fence05 here')) + (P ((T 'cmtb one ') + '<w:commentRangeStart w:id="1"/>' + (T 'cmtb held'))) + (P ((T 'cmtc held') + (Reference 1) + (T ' cmtc two'))) +
  (P (T 'fence06 here')) + (P ((T 'cmtd one ') + '<w:commentRangeStart w:id="2"/>' + (Reference 2) + (T 'cmtd two'))) +
  (P (T 'fence07 here')) + '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  "<w:tc>$cell" + (P ((T 'cela one ') + '<w:bookmarkStart w:id="9" w:name="cells"/>' + (T 'cela held'))) + '</w:tc>' +
  "<w:tc>$cell" + (P ((T 'celb held') + '<w:bookmarkEnd w:id="9"/>' + (T ' celb two'))) + '</w:tc></w:tr></w:tbl>' +
  (P (T 'fence08 here')) + (P (T 'fence99 here'))
$comments = (0..2 | ForEach-Object { "<w:comment w:id=`"$_`" w:author=`"A`" w:date=`"2026-01-01T00:00:00Z`" w:initials=`"A`">" + (P (T "note $_")) + '</w:comment>' }) -join ''

# name, from, to: "te|xt"
$cases = @(
  foreach ($kind in @('field', 'cplx', '01', '02'), @('simple field', 'smpl', '02', '03'), @('link', 'link', '03', '04'), @('comment', 'cmta', '04', '05')) {
    $what, $word4, $before, $after = $kind
    , @("$what inside", "$word4 o|ne", "$word4 t|wo"); , @("$what, its text alone", "|$word4 held", "$word4 held|"); , @("$what, up to the text after it", "|$word4 held", "| $word4 two")
    , @("$what, its first half", "$word4 o|ne", "$word4 h|eld"); , @("$what, its second half", "$word4 h|eld", "$word4 t|wo"); , @("$what, paragraph between", "fence$before h|ere", "fence$after h|ere")
  }
  , @('comment over two paragraphs, inside', 'cmtb o|ne', 'cmtc t|wo'); , @('comment over two paragraphs, its first half', 'cmtb o|ne', 'cmtb h|eld'); , @('comment over two paragraphs, its second half', 'cmtc h|eld', 'cmtc t|wo')
  , @('comment over two paragraphs, from its middle', 'cmtb h|eld', 'cmtc t|wo'); , @('comment over two paragraphs, up to its middle', 'cmtb o|ne', 'cmtc h|eld'); , @('comment over two paragraphs, between', 'fence05 h|ere', 'fence06 h|ere')
  , @('comment at a point inside', 'cmtd o|ne', 'cmtd t|wo'); , @('comment at a point, paragraph between', 'fence06 h|ere', 'fence07 h|ere')
  , @('cells: text over its start', 'cela o|ne', 'cela h|eld'); , @('cells: text over its end', 'celb h|eld', 'celb t|wo'); , @('cells: both cells', 'cela o|ne', 'celb t|wo'); , @('cells: the table between', 'fence07 h|ere', 'fence08 h|ere')
  , @('all', '|fence01 here', 'fence99 here|')
)
$steps = @(@{ Name = 'opened' }) + @(foreach ($case in $cases) { foreach ($way in 'delete', 'typed over') { @{ Name = "$($case[0]), $way"; Case = $case; Way = $way } } })

function New-Document([string]$path) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/><Override PartName=`"/word/comments.xml`" ContentType=`"$wordType.comments+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/comments`" Target=`"comments.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/comments.xml' = "<w:comments $w>$comments</w:comments>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}

if ($From -lt 0) { Invoke-Watched -Names ($steps | ForEach-Object { $_.Name }) -Folder (Join-Path (Get-Location).Path 'probe-out'); return }

$asIs = Join-Path $Folder 'as-is.txt'      # the paragraphs as Word saves them, untouched
if ($From -eq 0) { Remove-Item $asIs -ErrorAction SilentlyContinue }
Start-Steps -From $From -Folder $Folder
$o = $script:word.Options; $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.SmartParaSelection = $false
$c = $script:word.AutoCorrect; $c.CorrectSentenceCaps = $false; $c.ReplaceText = $false
while (($number = Next-Step) -lt $steps.Count) {
  $step = $steps[$number]; $case = $step.Case
  "================ CASE $($step.Name)"
  $file = Join-Path $Folder 'part.docx'; $saved = Join-Path $Folder "saved-$number.docx"
  New-Document $file
  try {
    Set-Beat 'open'; $doc = $script:word.Documents.Open($file, $false, $true, $false)
    if ($null -eq $doc) { throw 'Word gave no document' }
    if ($case) {
      Set-Beat 'select'; $doc.Range((Get-Place $doc $case[1]), (Get-Place $doc $case[2])).Select()
      $s = $script:word.Selection; "  selected $($s.Start)..$($s.End) type $($s.Type): $(Shown $s.Text)"
      Set-Beat $step.Way; try { if ($step.Way -eq 'delete') { $null = $s.Delete() } else { $s.TypeText('Q') } } catch { "  Word refuses: $($_.Exception.Message)" }
    }
    Set-Beat 'save'; $doc.SaveAs2($saved, 12)
    Set-Beat 'close'; $doc.Close(0); $doc = $null
    $lines = Get-Lines $saved
    if ($case) {
      $was = @(Get-Content $asIs -Encoding utf8)
      $lines | Where-Object { $_ -notin $was } | ForEach-Object { "  now  $_" }
      "  left $($lines.Count - 1) paragraphs of: $(Shown (($lines -replace '</w:p>', '|' -replace '<[^>]*>', '') -join ''))"
    }
    else { $lines | ForEach-Object { "  $_" }; Set-Content $asIs $lines -Encoding utf8 }
    $left = try { (Read-Part $saved 'word/comments.xml') -replace '</w:comment>', '; ' -replace '<[^>]*>', '' } catch { 'no part' }
    "  comments: $left"
    "CASE $($step.Name) made"
  } catch {
    "  Word fails: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"
    exit 1      # the watch goes on with a new process and a new Word
  }
  Remove-Item $saved -ErrorAction SilentlyContinue
}
Stop-Steps

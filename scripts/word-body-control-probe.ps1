# What Word does in a content control of whole paragraphs that stands in the body, and at its edges: Enter, Backspace, Delete, typing over an edge, a paste, formats. The control holds "one", "two", "three",
# between the paragraphs "ab" and "cd". Selection and Range (the API, not key presses).
#   scripts/ask-word.sh scripts/word-body-control-probe.ps1 [-Only <pattern of names>] --limit 15
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function T([string]$text) { "<w:r><w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function P([string]$content) { "<w:p>$content</w:p>" }
function Held([string]$lock, [string]$content) {
  $kind = if ($lock -eq 'none') { '' } else { "<w:lock w:val=`"$lock`"/>" }
  "<w:sdt><w:sdtPr><w:id w:val=`"77`"/>$kind</w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>"
}
function New-Document([string]$path, [string]$body) {
  $types = 'http://schemas.openxmlformats.org/package/2006'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/document.xml' = "<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>$body<w:sectPr/></w:body></w:document>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}
function Show-Body([string]$file) {      # a run its text alone, bold as *text*
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $body = [regex]::Match($xml, '(?s)<w:body>(.*?)<w:sectPr').Groups[1].Value
  $body = $body -replace '<w:jc w:val="center"/></w:pPr>', '</w:pPr><w:r><w:t>(centred)</w:t></w:r>' -replace '(?s)<w:r(?: [^>]*)?><w:rPr>(?:(?!</w:rPr>).)*<w:b/>(?:(?!</w:rPr>).)*</w:rPr><w:t[^>]*>([^<]*)</w:t></w:r>', '*$1*' -replace '(?s)<w:sdtPr>(?:(?!</w:sdtPr>).)*(<w:showingPlcHdr/>)(?:(?!</w:sdtPr>).)*</w:sdtPr>', '(prompt)'
  $body = $body -replace '(?s)<w:(rPr|pPr|sdtPr|tblPr|tblGrid|trPr|tcPr|sdtEndPr)>.*?</w:\1>', '' -replace '</?w:(r|t|sdtContent)( [^>]*)?>', '' -replace '<(/?)w:(\w+)[^>]*?(/?)>', '<$1$2$3>'
  $body.Trim()
}

function Centred([string]$content) { "<w:p><w:pPr><w:jc w:val=`"center`"/></w:pPr>$content</w:p>" }
$three = (P (T 'one')) + (Centred (T 'two')) + (P (T 'three'))
$table = "<w:tbl><w:tblPr><w:tblW w:w=`"0`" w:type=`"auto`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2000`"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr>$(P (T 'cell'))</w:tc></w:tr></w:tbl>"
$bodies = [ordered]@{
  'three paragraphs' = (P (T 'ab')) + (Held 'none' $three) + (Centred (T 'cd'))
  'plain text control' = (P (T 'ab')) + ((Held 'none' (P (T 'one'))) -replace '</w:sdtPr>', '<w:text w:multiLine="1"/></w:sdtPr>') + (P (T 'cd'))
  'an empty paragraph alone' = (P (T 'ab')) + (Held 'none' (P '')) + (P (T 'cd'))
  'a table at both its ends' = (P (T 'ab')) + (Held 'none' ($table + (P (T 'mid')) + $table)) + (P (T 'cd'))
  'two controls beside each other' = (P (T 'ab')) + (Held 'none' (P (T 'one'))) + ((Held 'none' (P (T 'two'))) -replace '77', '78') + (P (T 'cd'))
  'one in another' = (P (T 'ab')) + (Held 'none' ((P (T 'one')) + ((Held 'none' (P (T 'two'))) -replace '77', '78') + (P (T 'three')))) + (P (T 'cd'))
  'the document''s last' = (P (T 'ab')) + (Held 'none' $three)
  'a table before it' = $table + (Held 'none' (P (T 'one'))) + (P (T 'cd'))
  'a table before the one it begins with' = $table + (Held 'none' ($table + (P (T 'one')))) + $table + (P (T 'cd'))
}
function At([string]$text, [int]$offset = 0) {      # the place $offset letters after the start of the first paragraph with that text
  foreach ($paragraph in $doc.Paragraphs) { if ($paragraph.Range.Text.Trim([char]13, [char]7) -eq $text) {
    $at = $paragraph.Range.Start      # a control that opens here has a character for it: the place in it is behind
    foreach ($control in $doc.ContentControls) { if ($control.Range.Start - 1 -eq $at) { $at++ } }
    return $at + $offset
  } }
  throw "no paragraph $text"
}
function Put([int]$at, [int]$to = $at) { $doc.Range($at, $to).Select() }
$steps = [ordered]@{
  'typed at the first''s start' = { Put (At 'one'); $s.TypeText('X') }
  'typed at the last''s end' = { Put (At 'three' 5); $s.TypeText('X') }
  'Enter in the middle one' = { Put (At 'two' 1); $s.TypeParagraph() }
  'Enter at the first''s start' = { Put (At 'one'); $s.TypeParagraph() }
  'typed before the control''s opening' = { Put ($c.Start - 1); $s.TypeText('X') }
  'Enter at the last''s end' = { Put (At 'three' 5); $s.TypeParagraph() }
  'Enter at the last''s end, and X' = { Put (At 'three' 5); $s.TypeParagraph(); $s.TypeText('X') }
  'Enter at the end of the one before' = { Put (At 'ab' 2); $s.TypeParagraph() }
  'Enter at the start of the one after' = { Put (At 'cd'); $s.TypeParagraph() }
  'Backspace at the middle one''s start' = { Put (At 'two'); $s.TypeBackspace() }
  'Backspace at the first''s start' = { Put (At 'one'); $s.TypeBackspace() }
  'Backspace at the first''s start, twice' = { Put (At 'one'); $s.TypeBackspace(); $s.TypeBackspace() }
  'Backspace at the start of the one after' = { Put (At 'cd'); $s.TypeBackspace() }
  'Backspace at the start of the one after, three times' = { Put (At 'cd'); $s.TypeBackspace(); $s.TypeBackspace(); $s.TypeBackspace() }
  'Delete at the end of the one before' = { Put (At 'ab' 2); [void]$s.Delete(1, 1) }
  'Delete at the end of the one before, twice' = { Put (At 'ab' 2); [void]$s.Delete(1, 1); [void]$s.Delete(1, 1) }
  'Delete at the end of the one before, three times' = { Put (At 'ab' 2); 1..3 | ForEach-Object { [void]$s.Delete(1, 1) } }
  'Delete at the last''s end' = { Put (At 'three' 5); [void]$s.Delete(1, 1) }
  'Delete at the last''s end, three times' = { Put (At 'three' 5); 1..3 | ForEach-Object { [void]$s.Delete(1, 1) } }
  'deleted inside, over two' = { Put (At 'one' 1) (At 'two' 1); [void]$s.Delete() }
  'typed over inside, over two' = { Put (At 'one' 1) (At 'two' 1); $s.TypeText('X') }
  'deleted from before into the first' = { Put (At 'ab' 1) (At 'one' 1); [void]$s.Delete() }
  'typed over from before into the first' = { Put (At 'ab' 1) (At 'one' 1); $s.TypeText('X') }
  'deleted from before into the last' = { Put (At 'ab' 1) (At 'three' 1); [void]$s.Delete() }
  'deleted from the last to behind' = { Put (At 'three' 1) (At 'cd' 1); [void]$s.Delete() }
  'typed over from the last to behind' = { Put (At 'three' 1) (At 'cd' 1); $s.TypeText('X') }
  'deleted from the first to behind' = { Put (At 'one' 1) (At 'cd' 1); [void]$s.Delete() }
  'deleted from before to behind' = { Put (At 'ab' 1) (At 'cd' 1); [void]$s.Delete() }
  'typed over from before to behind' = { Put (At 'ab' 1) (At 'cd' 1); $s.TypeText('X') }
  'all its text deleted' = { $c.Select(); [void]$s.Delete() }
  'all its text typed over' = { $c.Select(); $s.TypeText('X') }
  'all its text deleted, and X' = { $c.Select(); [void]$s.Delete(); $s.TypeText('X') }
  'two paragraphs pasted in the middle one' = { $doc.Range((At 'ab'), (At 'ab' 2)).InsertParagraphAfter(); $doc.Range((At 'ab'), (At 'ab' 2) + 1).Copy(); Put (At 'two' 1); $s.Paste() }
  'bold from before into the middle one' = { Put (At 'ab' 1) (At 'two' 1); $s.Font.Bold = 1 }
  'centred from the last to behind' = { Put (At 'three' 1) (At 'cd' 1); $s.ParagraphFormat.Alignment = 1 }
  'a table put in at the first''s start' = { Put (At 'one'); [void]$doc.Tables.Add($s.Range, 1, 1) }
  'a table put in behind the control' = { Put (At 'cd'); [void]$doc.Tables.Add($s.Range, 1, 1) }
  'opened and saved' = { }
  'everything deleted' = { $s.WholeStory(); [void]$s.Delete() }
  'everything deleted, and X' = { $s.WholeStory(); [void]$s.Delete(); $s.TypeText('X') }
  'everything typed over' = { $s.WholeStory(); $s.TypeText('X') }
  'Replace All ^p, u' = { $find = $doc.Content.Find; [void]$find.Execute('^p', $false, $false, $false, $false, $false, $true, 0, $false, 'u', 2) }
}
$asks = @{
  'plain text control' = 'first''s start|opening|before$|after$|deleted from before|all its'
  'an empty paragraph alone' = 'before$|after$|before, twice|three times|to behind$|all its'
  'a table at both its ends' = 'before$|after$|to behind$|before, twice|three times'
  'two controls beside each other' = 'middle|before into the middle|inside|first''s start$|to behind$'
  'one in another' = 'middle|inside|last''s|from before into|to behind$'
  'the document''s last' = 'last''s|all its|from before into|everything'
  'a table before it' = 'put in|everything|first''s start$'
  'a table before the one it begins with' = 'opened|put in'
}

$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'
foreach ($name in $bodies.Keys) {
  if ($Only -and $name -notmatch $Only) { continue }
  Invoke-WordCase $name {
    New-Document $path $bodies[$name]
    foreach ($step in $steps.Keys) {
      if ($asks[$name] -and $step -notmatch $asks[$name]) { continue }
      $doc = $script:word.Documents.Open($path, $false, $false, $false)
      try {
        $doc.TrackRevisions = $false; $script:word.Options.ReplaceSelection = $true; $script:word.Options.SmartCutPaste = $false
        $s = $script:word.Selection; $c = $doc.ContentControls.Item(1).Range; $said = ''
        try { . $steps[$step] } catch { $said = " [Word refuses: $($_.Exception.Message -replace '\s+', ' ')]" }
        $where = "$($s.Start) of $($doc.Content.End)$(if ($doc.Tables.Count) { ", tables $($doc.Tables.Count)" })"
        Remove-Item $saved -ErrorAction SilentlyContinue
        $doc.SaveAs2($saved, 12)
      } finally { $doc.Close(0) }
      "  ${step}: $(Show-Body $saved) (caret $where)$said"
    }
  } -Seconds 300
}
Remove-Item $path, $saved -ErrorAction SilentlyContinue
Complete-WordCases

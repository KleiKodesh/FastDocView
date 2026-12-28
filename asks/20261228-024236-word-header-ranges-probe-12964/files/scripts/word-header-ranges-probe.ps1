# What Word does in a header to a selection over cells, into and out of a table, and over an end of a content control: deleted, typed over, made bold; and which list a list command makes there.
#   scripts/ask-word.sh scripts/word-header-ranges-probe.ps1 --limit 20
# Each case on a new copy of one document made here. Printed: the header Word saves, a line an element, and the lists of numbering.xml.
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
. "$PSScriptRoot/word-probe-paragraphs.ps1"
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null

function P([string]$text) { "<w:p><w:r><w:t xml:space=`"preserve`">$text</w:t></w:r></w:p>" }
function Cell([string]$content) { "<w:tc><w:tcPr><w:tcW w:w=`"4000`" w:type=`"dxa`"/></w:tcPr>$content</w:tc>" }
$header = (P 'first') + '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  (Cell ((P 'a one') + (P 'a two'))) + (Cell (P 'b one')) + '</w:tr><w:tr>' + (Cell (P 'c one')) + (Cell (P 'd one')) + '</w:tr></w:tbl>' + (P 'middle') +
  '<w:sdt><w:sdtPr><w:id w:val="77"/><w:tag w:val="T"/></w:sdtPr><w:sdtContent>' + (P 'k one') + (P 'k two') + (P 'k three') + '</w:sdtContent></w:sdt>' + (P 'last')

function New-Document([string]$path) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/><Override PartName=`"/word/header1.xml`" ContentType=`"$wordType.header+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/header`" Target=`"header1.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$(P 'body')<w:sectPr><w:headerReference w:type=`"default`" r:id=`"rId1`"/></w:sectPr></w:body></w:document>"
    'word/header1.xml' = "<w:hdr $w>$header</w:hdr>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}
function Place($story, [string]$marker) {
  $bar = $marker.IndexOf('|'); $text = $marker.Remove($bar, 1); $range = $story.Duplicate; $range.Find.MatchCase = $true
  if (-not $range.Find.Execute($text)) { throw "'$text' is not found by Word" }
  $range.Start + $bar
}
function Short([string]$xml) {
  # bold: "*MARK*" the paragraph's mark, "*" a run
  $xml = $xml -replace '(?s)<w:rPr>(?=(?:(?!</w:rPr>).)*<w:b/>)(?:(?!</w:rPr>).)*</w:rPr></w:pPr>', '*MARK*</w:pPr>' -replace '(?s)<w:rPr>(?=(?:(?!</w:rPr>).)*<w:b/>)(?:(?!</w:rPr>).)*</w:rPr>', '*'
  $xml = $xml -replace '(?s)^.*?<w:hdr[^>]*>', '' -replace ' (w:rsid\w*|w14:\w*|w15:\w*|xml:space)="[^"]*"', '' -replace '(?s)<w:(tblPr|tblGrid|tcPr|trPr|rPr)>.*?</w:\1>', '' -replace '<w:(proofErr|lang|lastRenderedPageBreak)[^>]*>', ''
  $xml -replace '(<w:p[ >]|<w:p/>|</?w:sdt>|</?w:sdtContent>|<w:tr>|<w:tc>|</w:tbl>)', "`n    `$1"
}

$cases = @(
  , @('over two cells', 'a o|ne', 'b o|ne'); , @('over two rows', 'b o|ne', 'c o|ne'); , @('into the table', 'fi|rst', 'a t|wo'); , @('into the second row', 'fi|rst', 'c o|ne')
  , @('out of the table', 'b o|ne', 'mid|dle'); , @('over the table', 'fi|rst', 'mid|dle'); , @('all but the ends', 'fi|rst', 'la|st')
  , @('into the control', 'mid|dle', 'k o|ne'); , @('into its second paragraph', 'mid|dle', 'k t|wo'); , @('out of the control', 'k t|wo', 'la|st'); , @('out of its last paragraph', 'k th|ree', 'la|st')
  , @('over the control', 'mid|dle', 'la|st'); , @('inside the control', 'k o|ne', 'k th|ree'); , @('from a cell into the control', 'd o|ne', 'k t|wo')
  , @('from the last cell out', 'd o|ne', 'mid|dle'); , @('from the end of the last cell out', 'd one|', 'mid|dle')
)
foreach ($case in $cases) {
  foreach ($way in 'delete', 'typed over', 'numbered', 'bold') {
    Invoke-WordCase "$($case[0]), $way" {
      param($doc)
      $doc.Close(0); $file = Join-Path $folder 'part.docx'; $saved = Join-Path $folder 'saved.docx'; New-Document $file; Remove-Item $saved -ErrorAction SilentlyContinue
      $doc = $script:word.Documents.Open($file, $false, $false, $false)
      $story = $doc.Sections.Item(1).Headers.Item(1).Range
      $range = $story.Duplicate; $range.SetRange((Place $story $case[1]), (Place $story $case[2])); $range.Select()
      $s = $script:word.Selection; "  selected $($s.Start)..$($s.End) type $($s.Type) story $($s.StoryType): $(Shown $s.Text)"
      try { if ($way -eq 'delete') { $null = $s.Delete() } elseif ($way -eq 'typed over') { $s.TypeText('Q') } elseif ($way -eq 'bold') { $s.Font.Bold = 1 } else { $s.Range.ListFormat.ApplyNumberDefault() } } catch { "  Word refuses: $($_.Exception.Message)" }
      $doc.SaveAs2($saved, 12); $doc.Close(0)
      foreach ($entry in 'word/header1.xml', 'word/header2.xml', 'word/header3.xml') { $xml = try { Read-Part $saved $entry } catch { '' }; if ($xml -match '<w:tbl>|fi|la') { "  $entry $(Short $xml)" } }
      if ($way -eq 'numbered') { $n = try { Read-Part $saved 'word/numbering.xml' } catch { '' }; "  lists: $(([regex]::Matches($n, '(?s)<w:num w.*?</w:num>|<w:lvl w:ilvl="0".*?</w:lvl>') | ForEach-Object { $_.Value }) -join "`n    ")" }
      Remove-Item $saved -ErrorAction SilentlyContinue
      $script:word.Documents.Add() | Out-Null
    }
  }
}
Complete-WordCases

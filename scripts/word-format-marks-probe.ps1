# What a look given over a selection reaches of what is no letter (a symbol, a hyphen, a tab to a place ...), alone in its run and in one run with letters: "a", the thing, "b" with the thing
# alone selected (Selection.SetRange) and made bold (Font.Bold, Font.BoldBi); then with "a" alone, and "a" with the thing. And: "abc " with an Enter, Hebrew typed, the two joined again: what
# becomes of the space. Prints what Word saves; nothing is asserted.
#   scripts/ask-word.sh scripts/word-format-marks-probe.ps1 --limit 10
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
. "$PSScriptRoot/word-probe-paragraphs.ps1"
$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'

function New-Document([string]$body) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}
function Show-Body { ([regex]::Match((Read-Part $saved), '(?s)<w:body>(.*?)<w:sectPr').Groups[1].Value -replace ' w:rsid\w*="[^"]*"| w14:\w+="[^"]*"', '' -replace '<w:proofErr[^>]*/>', '').Trim() }

$things = [ordered]@{
  'symbol' = '<w:sym w:font="Symbol" w:char="F061"/>'; 'hyphen' = '<w:noBreakHyphen/>'; 'soft hyphen' = '<w:softHyphen/>'; 'alignment tab' = '<w:ptab w:relativeTo="margin" w:alignment="left" w:leader="none"/>'; 'page number' = '<w:pgNum/>'
}
foreach ($name in $things.Keys) { foreach ($way in 'alone', 'shared') { foreach ($what in 'thing', 'before', 'both') {
  Invoke-WordCase "$name, $way, $what" {
    $thing = $things[$name]
    New-Document $(if ($way -eq 'alone') { "<w:p><w:r><w:t>a</w:t></w:r><w:r>$thing</w:r><w:r><w:t>b</w:t></w:r></w:p>" } else { "<w:p><w:r><w:t>a</w:t>$thing<w:t>b</w:t></w:r></w:p>" })
    $opened = $script:word.Documents.Open($path, $false, $false, $false)
    try {
      $selection = $script:word.Selection
      switch ($what) { 'thing' { $selection.SetRange(1, 2) } 'before' { $selection.SetRange(0, 1) } 'both' { $selection.SetRange(0, 2) } }
      $selection.Font.Bold = 1; $selection.Font.BoldBi = 1
      Remove-Item $saved -ErrorAction SilentlyContinue
      $opened.SaveAs2($saved, 12)
    } finally { $opened.Close(0) }
    "  $(Show-Body)"
  }
} } }

$hebrew = -join [char[]](0x05D0, 0x05D1, 0x05D2)
foreach ($line in 'left to right', 'right to left') { foreach ($way in 'join', 'typed on') {
  Invoke-WordCase "a space at the end, $line, $way" {
    $pPr = if ($line -eq 'right to left') { '<w:pPr><w:bidi/></w:pPr>' } else { '' }
    New-Document "<w:p>$pPr</w:p>"
    $opened = $script:word.Documents.Open($path, $false, $false, $false)
    try {
      $selection = $script:word.Selection; $selection.SetRange(0, 0)
      $script:word.KeyboardLatin(); $selection.TypeText('abc ')
      if ($way -eq 'join') { $selection.TypeParagraph() }
      $script:word.KeyboardBidi(); $selection.TypeText($hebrew)
      if ($way -eq 'join') { $selection.SetRange(5, 5); $selection.TypeBackspace() }
      Remove-Item $saved -ErrorAction SilentlyContinue
      $opened.SaveAs2($saved, 12)
    } finally { $opened.Close(0) }
    "  $(Show-Body)"
  }
} }

Remove-Item $path, $saved -ErrorAction SilentlyContinue
Complete-WordCases

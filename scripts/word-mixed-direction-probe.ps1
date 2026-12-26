# Does Word draw words of the other direction cut into runs (what FastDocView's typing wrote from 7d62f8de until 741363d4, when a word was sent at a time) otherwise than in one run?
# Each pair is two .docx files that differ in their runs only: "whole" is what is written now, "cut" what was. R: a run with w:rtl, L: one without.
#   The smallest pair is latin-in-hebrew:  whole  R:"גופן " L:"abc def"        cut  R:"גופן " L:"abc" R:" " L:"def"
# Printed for each file: the place (points from the page's left edge, Information(5)) of every letter, and the words from left to right; for each pair, whether these are the same.
# A letter's place is where Word puts the caret before it; the files and their PDF (what is drawn) are in the artifact word-probe-output, and decide where the two disagree.
# Run in GitHub Actions: word-automation-probe.yml, script "scripts/word-mixed-direction-probe.ps1" (one pair: "-Only latin-in-hebrew").
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
. "$PSScriptRoot/word-probe-cases.ps1"
$folder = Join-Path (Get-Location) 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$pkg = 'http://schemas.openxmlformats.org/package/2006'
$rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$type = 'application/vnd.openxmlformats-officedocument.wordprocessingml'

function Write-Docx([string]$path, [bool]$isRightToLeft, [string[]]$runs) {
  Remove-Item $path -ErrorAction SilentlyContinue
  $body = -join ($runs | ForEach-Object {
      $look = if ($_.StartsWith('R:')) { '<w:rPr><w:rtl/></w:rPr>' } else { '' }
      "<w:r>$look<w:t xml:space=`"preserve`">$($_.Substring(2))</w:t></w:r>"
    })
  $direction = if ($isRightToLeft) { '<w:pPr><w:bidi/></w:pPr>' } else { '' }
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$type.document.main+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$type.settings+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/settings`" Target=`"settings.xml`"/></Relationships>"
    'word/settings.xml' = "<w:settings $ns><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
    'word/document.xml' = "<w:document $ns><w:body><w:p>$direction$body</w:p><w:sectPr/></w:body></w:document>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try {
    foreach ($name in $parts.Keys) {
      $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
      try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]) } finally { $writer.Dispose() }
    }
  } finally { $zip.Dispose() }
}

$script:seen = @{}
function Show([string]$name, [bool]$isRightToLeft, [string[]]$runs) {
  $script:showName = $name; $script:showPath = Join-Path $folder "$name.docx"
  Write-Docx $script:showPath $isRightToLeft $runs
  Invoke-WordCase $name {
    param($unused)
    $opened = $script:word.Documents.Open($script:showPath, $false, $true)
    if ($null -eq $opened) { throw 'Word did not open the file' }
    $text = $opened.Paragraphs.Item(1).Range.Text.TrimEnd("`r")
    if (-not $text) { throw 'Word gave no text' }
    $places = foreach ($at in 0..($text.Length - 1)) {
      $place = $opened.Range($at, $at).Information(5)
      if ($null -eq $place -or $place -lt 0) { throw "no place for letter $at" }
      [Math]::Round([double]$place, 1)
    }
    # a word is where its middle letter is: at its first one the caret has two places, where the direction turns
    $words = [regex]::Matches($text, '\S+') | ForEach-Object { [pscustomobject]@{ Word = $_.Value; X = $places[$_.Index + [Math]::Floor($_.Length / 2)] } }
    $order = ($words | Sort-Object X | ForEach-Object Word) -join ' | '
    "  text '$text'"
    "  places $($places -join ' ')"
    "  left to right: $order"
    $script:seen[$script:showName] = @{ Order = $order; Places = $places -join ' ' }
    $opened.ExportAsFixedFormat(($script:showPath -replace '\.docx$', '.pdf'), 17)
    $opened.Close(0)
  }
}
function Pair([string]$name, [bool]$isRightToLeft, [string[]]$whole, [string[]]$cut) {
  if ($Only -and $name -notmatch $Only) { return }
  if ((-join ($whole | ForEach-Object { $_.Substring(2) })) -cne (-join ($cut | ForEach-Object { $_.Substring(2) }))) { throw "$name`: the two files differ in their text" }
  Show "$name-whole" $isRightToLeft $whole
  Show "$name-cut" $isRightToLeft $cut
  $a = $script:seen["$name-whole"]; $b = $script:seen["$name-cut"]
  if ($a -and $b) { "PAIR $name`: words $(if ($a.Order -ceq $b.Order) { 'in the same order' } else { "in ANOTHER order: whole [$($a.Order)], cut [$($b.Order)]" }); places $(if ($a.Places -ceq $b.Places) { 'the same' } else { 'different' })" }
}

# the smallest pair, then what else typing wrote then: more words, digits after letters, a stop between them, Hebrew after it, and Hebrew words in a left-to-right paragraph
Pair 'latin-in-hebrew' $true @('R:גופן ', 'L:abc def') @('R:גופן ', 'L:abc', 'R: ', 'L:def')
Pair 'three-words' $true @('R:גופן ', 'L:abc def ghi', 'R: שלום') @('R:גופן ', 'L:abc', 'R: ', 'L:def', 'R: ', 'L:ghi', 'R: שלום')
Pair 'digits-after' $true @('R:גופן ', 'L:part 12') @('R:גופן ', 'L:part', 'R: 12')
Pair 'stop-between' $true @('R:גופן ', 'L:abc, def') @('R:גופן ', 'L:abc', 'R:, ', 'L:def')
Pair 'hebrew-in-latin' $false @('L:one ', 'R:שלום לכל', 'L: two') @('L:one ', 'R:שלום', 'L: ', 'R:לכל', 'L: two')
Complete-WordCases

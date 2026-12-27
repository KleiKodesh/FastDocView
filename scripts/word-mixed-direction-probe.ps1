# Does Word draw words of the other direction cut into runs (what FastDocView's typing wrote from 7d62f8de until DocxTextDirection.Directed, when a word was sent at a time)
# otherwise than in one run? Yes: run 51984210485.
# Each pair is two .docx files that differ in their runs only: "whole" and "cut". What is written now, and what Word itself writes: docs/EDIT-FIDELITY.md, "Letters of the other direction". R: a run with w:rtl, L: one without.
#   The smallest pair is latin-in-hebrew:  whole  R:"גופן " L:"abc def"        cut  R:"גופן " L:"abc" R:" " L:"def"
# Printed for each file: "drawn", the words from left to right as they stand on the paper, read from the PDF Word makes of it (pdf-words-left-to-right.py): this decides, and a pair is judged by it.
# Beside it "carets", the same by where Word puts the caret before each letter (Information(5), points from the page's left edge). It gives some letters places off the text (531.8 in run
# 51984210485), so it decides nothing. The files and their PDF are in the artifact word-probe-output.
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

python -m pip install --quiet pymupdf
if ($LASTEXITCODE) { throw 'PyMuPDF was not installed' }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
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
    $pdf = $script:showPath -replace '\.docx$', '.pdf'
    $opened.ExportAsFixedFormat($pdf, 17)
    $drawn = (python "$PSScriptRoot/pdf-words-left-to-right.py" $pdf) -join ' // '
    $drawn = "$drawn".Normalize('FormD')      # an accent is a letter of its own in the file
    if ($LASTEXITCODE -or -not $drawn) { throw "the PDF was not read: $drawn" }
    # the PDF's letters are the file's: a letter it names otherwise would be judged for another
    $of = { param($string) (($string -replace '[\s|/]', '').ToCharArray() | Sort-Object { [int]$_ }) -join '' }
    if ((& $of $drawn) -cne (& $of $text)) { throw "the PDF's letters are not the file's: $drawn" }
    "  text '$text'"
    "  drawn, left to right:  $drawn"
    "  carets, left to right: $order   ($($places -join ' '))"
    $script:seen[$script:showName] = $drawn
    $opened.Close(0)
  }
}
function Pair([string]$name, [bool]$isRightToLeft, [string[]]$whole, [string[]]$cut) {
  if ($Only -and $name -notmatch $Only) { return }
  if ((-join ($whole | ForEach-Object { $_.Substring(2) })) -cne (-join ($cut | ForEach-Object { $_.Substring(2) }))) { throw "$name`: the two files differ in their text" }
  Show "$name-whole" $isRightToLeft $whole
  Show "$name-cut" $isRightToLeft $cut
  $a = $script:seen["$name-whole"]; $b = $script:seen["$name-cut"]
  if (-not $a -or -not $b) { "PAIR $name`: NOT JUDGED, a file was not drawn" }
  elseif ($a -ceq $b) { "PAIR $name`: drawn the same: $a" }
  else { "PAIR $name`: drawn DIFFERENTLY: whole [$a], cut [$b]" }
}

# the smallest pair, then what else typing wrote then: more words, digits after letters, a stop between them, Hebrew after it, and Hebrew words in a left-to-right paragraph
Pair 'latin-in-hebrew' $true @('R:גופן ', 'L:abc def') @('R:גופן ', 'L:abc', 'R: ', 'L:def')
Pair 'three-words' $true @('R:גופן ', 'L:abc def ghi', 'R: שלום') @('R:גופן ', 'L:abc', 'R: ', 'L:def', 'R: ', 'L:ghi', 'R: שלום')
Pair 'digits-after' $true @('R:גופן ', 'L:part 12') @('R:גופן ', 'L:part', 'R: 12')
Pair 'stop-between' $true @('R:גופן ', 'L:abc, def') @('R:גופן ', 'L:abc', 'R:, ', 'L:def')
Pair 'hebrew-in-latin' $false @('L:one ', 'R:שלום לכל', 'L: two') @('L:one ', 'R:שלום', 'L: ', 'R:לכל', 'L: two')
# digits after Hebrew in a right-to-left paragraph: "whole" is Word's and what is written now, "cut" LibreOffice's (GetPseudoCharRuns gives them a run of the left-to-right): drawn the same
Pair 'digits-in-hebrew' $true @('R:של 12 ועוד') @('R:של ', 'L:12', 'R: ועוד')
Pair 'digits-in-hebrew-two' $true @('R:של 12-34, 5% ועוד') @('R:של ', 'L:12-34', 'R:, ', 'L:5%', 'R: ועוד')
# a number after Hebrew in a left-to-right paragraph: "whole" is Word's and what is written now, "cut" LibreOffice's, by the level's parity alone
Pair 'number-after-hebrew-in-latin' $false @('L:one ', 'R:של 12', 'L: two') @('L:one ', 'R:של ', 'L:12 two')
# the space and the stop between Latin and the Hebrew after it: "whole" is LibreOffice's rule, Word's for a paste, and what is written now; "cut" Word's for Selection.TypeText key by key
Pair 'space-before-hebrew' $true @('L:abc def', 'R: ועוד') @('L:abc def ', 'R:ועוד')
Pair 'stop-before-hebrew' $true @('L:abc def', 'R:. ועוד') @('L:abc def. ', 'R:ועוד')
Pair 'space-at-the-end' $true @('R:גופן ', 'L:abc def', 'R:. ') @('R:גופן ', 'L:abc def. ')
# digits before a Latin letter, brackets and an accent: "whole" as ICU's ubidi_setPara decides (LibreOffice's GetPseudoCharRuns), "cut" as FastDocView wrote at e1926e65. Written now: the digits as "cut" (Word writes them so itself), the brackets and the accent as "whole"
Pair 'digit-before-latin' $true @('R:סרט ', 'L:3D', 'R: ועוד') @('R:סרט 3', 'L:D', 'R: ועוד')
Pair 'digit-before-latin-letters' $true @('R:סרט ', 'L:2nd', 'R: ועוד') @('R:סרט 2', 'L:nd', 'R: ועוד')
Pair 'brackets-in-hebrew' $true @('R:של ', 'L:abc (def)', 'R: ועוד') @('R:של ', 'L:abc (def', 'R:) ועוד')
Pair 'brackets-in-latin' $false @('L:one ', 'R:של (לכל)', 'L: two') @('L:one ', 'R:של (לכל', 'L:) two')
Pair 'accent' $true @("L:cafe$([char]0x301)", 'R: של') @('L:cafe', "R:$([char]0x301) של")
Complete-WordCases

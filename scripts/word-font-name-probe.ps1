# Which font Word draws for a w:rFonts name that is not a short family name (NOTES "Finding a font's file"): full names of more than 31 letters,
# a variable font's names, full names that fit. Run: word-automation-probe.yml, input script = scripts/word-font-name-probe.ps1.
# Printed per name: Font.Name as Word gives it, the distance of two lines (24 pt text), the fonts in the PDF Word makes. The PDF decides: a font of the
# same family has the same line height. 'no-such-font' shows what Word takes when it finds nothing.
# -Japanese yes: the Japanese fonts of Windows installed first (minutes), for Yu Mincho's bold: the family has a Demibold face under a name of its own.
param([string]$Japanese = '')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$latin1 = [Text.Encoding]::GetEncoding(28591)

function New-FontDocx([string]$path, [string]$font, [bool]$bold) {
  if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
  $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  $o = 'http://schemas.openxmlformats.org'; $m = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $fonts = "<w:rPr><w:rFonts w:ascii=`"$font`" w:hAnsi=`"$font`" w:eastAsia=`"$font`" w:cs=`"$font`"/>$(if ($bold) { '<w:b/>' })<w:sz w:val=`"48`"/></w:rPr>"
  $line = "<w:p><w:pPr><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"240`" w:lineRule=`"auto`"/>$fonts</w:pPr><w:r>$fonts<w:t>Hamburg 123</w:t></w:r></w:p>"
  $parts = [ordered]@{
    '[Content_Types].xml' = "$head<Types xmlns=`"$o/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$m.document.main+xml`"/></Types>"
    '_rels/.rels' = "$head<Relationships xmlns=`"$o/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$o/officeDocument/2006/relationships/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/document.xml' = "$head<w:document xmlns:w=`"$o/wordprocessingml/2006/main`"><w:body>$line$line$line</w:body></w:document>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try {
    foreach ($part in $parts.Keys) {
      $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false)))
      $writer.Write($parts[$part]); $writer.Dispose()
    }
  } finally { $zip.Dispose() }
}

# the font names of a PDF, its compressed objects included
function Get-PdfFonts([string]$path) {
  $bytes = [IO.File]::ReadAllBytes($path); $text = $latin1.GetString($bytes); $all = New-Object Text.StringBuilder($text)
  foreach ($found in [regex]::Matches($text, '/ObjStm[^>]*>>\s*stream\r?\n|/ObjStm.*?>>\s*stream\r?\n', 'Singleline')) {
    $at = $found.Index + $found.Length + 2      # past the two bytes before the deflated data
    $inflated = New-Object IO.MemoryStream
    $deflated = New-Object IO.Compression.DeflateStream((New-Object IO.MemoryStream($bytes, $at, ($bytes.Length - $at))), [IO.Compression.CompressionMode]::Decompress)
    $deflated.CopyTo($inflated); $null = $all.Append($latin1.GetString($inflated.ToArray()))
  }
  ([regex]::Matches($all.ToString(), '/BaseFont\s*/([^\s/<>\[\]()]+)') | ForEach-Object { $_.Groups[1].Value -replace '^[A-Z]{6}\+', '' } | Sort-Object -Unique) -join ', '
}

$cases = [ordered]@{
  'no-such-font'            = 'No Such Font Here'
  'family'                  = 'Times New Roman'
  'full-short'              = 'Times New Roman Bold Italic'
  'full-short-arial'        = 'Arial Bold Italic'
  'gdi-family'              = 'Yu Gothic Light'
  'long-italian'            = 'Times New Roman Grassetto Corsivo'
  'long-polish'             = 'Times New Roman Pogrubiona kursywa'
  'long-no-such-font'       = 'No Such Font Here With A Name Over The Limit'
  'long-cut-is-a-family'    = 'Times New Roman                 xyz'
  'variable-family'         = 'Segoe UI Variable'
  'variable-full'           = 'Segoe UI Variable Regular'
  'variable-gdi-family'     = 'Segoe UI Variable Text'
  'variable-long'           = 'Segoe UI Variable Display Semibold'
  'variable-long-semilight' = 'Segoe UI Variable Small Semilight'
  'bahnschrift'             = 'Bahnschrift'
  'bahnschrift-named'       = 'Bahnschrift SemiBold Condensed'
  'bahnschrift-long'        = 'Bahnschrift SemiBold SemiCondensed'
}
if ($Japanese) {
  $null = Add-WindowsCapability -Online -Name 'Language.Fonts.Jpan~~~und-JPAN~0.0.1.0'
  if (-not (Test-Path "$env:windir\Fonts\yumindb.ttf")) { throw 'yumindb.ttf is not installed' }
  $cases = [ordered]@{ 'yu-mincho' = 'Yu Mincho'; 'yu-mincho-bold' = 'Yu Mincho'; 'yu-mincho-demibold' = 'Yu Mincho Demibold'; 'yu-mincho-demibold-bold' = 'Yu Mincho Demibold'; 'yu-gothic-bold' = 'Yu Gothic' }
}
foreach ($case in $cases.Keys) {
  $font = $cases[$case]; $path = Join-Path $folder "font-$case.docx"; $pdf = Join-Path $folder "font-$case.pdf"
  New-FontDocx $path $font ($case -like '*-bold')
  Invoke-WordCase $case { param($doc)
    $opened = $script:word.Documents.Open($path, $false, $true)
    if ($null -eq $opened -or $opened.Paragraphs.Count -lt 3) { throw 'the file did not open' }
    $name = $opened.Paragraphs.Item(1).Range.Font.Name
    $first = [double]$opened.Paragraphs.Item(1).Range.Information(6); $second = [double]$opened.Paragraphs.Item(2).Range.Information(6)      # wdVerticalPositionRelativeToPage
    if ($second -le $first) { throw "no line height read ($first, $second)" }
    $opened.ExportAsFixedFormat($pdf, 17)
    $drawn = Get-PdfFonts $pdf
    if (-not $drawn) { throw 'no font name read from the PDF' }
    "FONT '$font' ($($font.Length) letters): Font.Name '$name', line $([Math]::Round($second - $first, 2)) pt, drawn with $drawn"
  }
}
Complete-WordCases

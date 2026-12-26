# For word-digits-in-hebrew-probe.ps1: a file of given runs, the runs of a saved one, and how Word draws it. Dot-sourced, with $folder set and PyMuPDF installed.
$looks = Join-Path $folder 'looks.py'
@'
import sys, pymupdf
sys.stdout.reconfigure(encoding='utf-8')
parts = []
for block in pymupdf.open(sys.argv[1])[0].get_text('rawdict')['blocks']:
    for line in block.get('lines', []):
        for span in line['spans']:
            for char in span['chars']:
                if not char['c'].isspace(): parts.append((round(char['origin'][1]), char['origin'][0], char['c'], f"{span['font']} {span['size']:.0f}"))
made = []
for _, _, letter, look in sorted(parts):
    if made and made[-1][1] == look: made[-1][0] += letter
    else: made.append([letter, look])
print(' | '.join(f"[{text}] {look}" for text, look in made))
'@ | Set-Content $looks -Encoding utf8

function Show-Runs([string]$path) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open(), [Text.Encoding]::UTF8)
    try { $body = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
  } finally { $zip.Dispose() }
  $names = [Xml.XmlNamespaceManager]::new($body.NameTable)
  $names.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  foreach ($first in $body.SelectNodes('//w:body/w:p', $names)) {
    $mark = $first.SelectSingleNode('w:pPr', $names)
    "  saved, paragraph: $(if ($mark) { $mark.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
    foreach ($run in $first.SelectNodes('.//w:r', $names)) {
      $look = $run.SelectSingleNode('w:rPr', $names)
      $rtl = $run.SelectSingleNode('w:rPr/w:rtl', $names)
      $side = if ($rtl) { 'rtl' } else { 'ltr' }
      "  saved, run: $side [$($run.InnerText)]  $(if ($look) { $look.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
    }
  }
}

# a .docx of one paragraph with these runs (R: with w:rtl, L: without, S: of a character style that has w:rtl, P: without, in a paragraph style that has it, D: without, in a file whose defaults have it), the two looks as its defaults
function Write-Docx([string]$path, [bool]$isRightToLeft, [string[]]$runs) {
  Remove-Item $path -ErrorAction SilentlyContinue
  $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  $pkg = 'http://schemas.openxmlformats.org/package/2006'
  $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $type = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $body = -join ($runs | ForEach-Object {
      $look = if ($_.StartsWith('R:')) { '<w:rPr><w:rtl/></w:rPr>' } elseif ($_.StartsWith('S:')) { '<w:rPr><w:rStyle w:val="RtlRun"/></w:rPr>' } else { '' }
      "<w:r>$look<w:t xml:space=`"preserve`">$($_.Substring(2))</w:t></w:r>"
    })
  $style = if ("$runs" -match '^P:') { '<w:pStyle w:val="RtlParagraph"/>' } else { '' }
  $direction = "<w:pPr>$style$(if ($isRightToLeft) { '<w:bidi/>' })</w:pPr>"
  $default = if ("$runs" -match '^D:') { '<w:rtl/>' } else { '' }
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$type.document.main+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$type.settings+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$type.styles+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
    'word/settings.xml' = "<w:settings $ns><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
    'word/styles.xml' = "<w:styles $ns><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Courier New`" w:hAnsi=`"Courier New`" w:cs=`"Arial`"/><w:bCs/><w:sz w:val=`"20`"/><w:szCs w:val=`"40`"/>$default</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/></w:style><w:style w:type=`"character`" w:customStyle=`"1`" w:styleId=`"RtlRun`"><w:name w:val=`"RtlRun`"/><w:rPr><w:rtl/></w:rPr></w:style><w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"RtlParagraph`"><w:name w:val=`"RtlParagraph`"/><w:basedOn w:val=`"Normal`"/><w:rPr><w:rtl/></w:rPr></w:style></w:styles>"
    'word/document.xml' = "<w:document $ns><w:body><w:p>$direction$body</w:p><w:sectPr/></w:body></w:document>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try {
    foreach ($part in $parts.Keys) {
      $writer = [IO.StreamWriter]::new($zip.CreateEntry($part).Open(), [Text.UTF8Encoding]::new($false))
      try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$part]) } finally { $writer.Dispose() }
    }
  } finally { $zip.Dispose() }
}

function Show-Look($doc, [bool]$isRightToLeft, [string]$expected, [string]$pdf) {
  $held = $doc.Paragraphs.Item(1).Range.Text.TrimEnd("`r")
  "  $(if ($isRightToLeft) { 'right to left' } else { 'left to right' }), text [$held]$(if ($held -cne $expected) { ' OTHER than the text put in' })"
  foreach ($at in 0..($held.Length - 1)) {
    if ($held[$at] -notmatch '[0-9]') { continue }
    $one = $doc.Range($at, $at + 1); $f = $one.Font
    "  COM, [$($one.Text)] at $at`: Name $($f.Name), NameBi $($f.NameBi), Size $($f.Size), SizeBi $($f.SizeBi), Bold $($f.Bold), BoldBi $($f.BoldBi), LanguageID $($one.LanguageID)"
  }
  $doc.ExportAsFixedFormat($pdf, 17)
  $drawn = python $looks $pdf
  if ($LASTEXITCODE -or -not $drawn) { throw "the PDF was not read: $drawn" }
  "  drawn, left to right: $drawn"
}

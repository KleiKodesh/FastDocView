# How Word writes a paragraph's indents and line spacing in its own clipboard HTML, and what it reads of them when that, and HTML as ours, is pasted (Range.Copy, PasteAndFormat: the API).
#   scripts/ask-word.sh scripts/word-copied-indents-probe.ps1 --limit 10
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$path = Join-Path (Get-Location) 'indents.docx'
$zip = [IO.Compression.ZipFile]::Open($path, 'Create')
$ltr = [ordered]@{
  'left 720' = '<w:ind w:left="720"/>'; 'right 720' = '<w:ind w:right="720"/>'; 'first 360' = '<w:ind w:firstLine="360"/>'; 'left 720 hanging 360' = '<w:ind w:left="720" w:hanging="360"/>'
  'left -200' = '<w:ind w:left="-200"/>'; 'chars 2 first 1' = '<w:ind w:leftChars="200" w:left="420" w:firstLineChars="100" w:firstLine="210"/>'
  'line 1.5' = '<w:spacing w:line="360" w:lineRule="auto"/>'; 'line 1.08' = '<w:spacing w:line="259" w:lineRule="auto"/>'; 'line exact 20' = '<w:spacing w:line="400" w:lineRule="exact"/>'; 'line least 20' = '<w:spacing w:line="400" w:lineRule="atLeast"/>'
  'no line, no indent' = ''; 'style S' = '<w:pStyle w:val="S"/>'; 'style S, own left 0' = '<w:pStyle w:val="S"/><w:ind w:left="0"/>'
  'list' = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'; 'list, own left 1440 hanging 500' = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="1440" w:hanging="500"/>'; 'list, own line 1.5' = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:line="360" w:lineRule="auto"/>'
  'list, level 2' = '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>' }
$main = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'; $xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'; $type = 'application/vnd.openxmlformats-officedocument.wordprocessingml'; $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$names = @(); $body = ''
foreach ($way in 'ltr', 'rtl') { foreach ($k in $ltr.Keys) { $names += "$way, $k"
  # (CT_PPr's order: pStyle, numPr, bidi, spacing, ind)
  $p = $ltr[$k]; if ($way -eq 'rtl') { $p = if ($p -match '^((<w:pStyle[^>]*>)?(<w:numPr>.*</w:numPr>)?)(.*)$') { $matches[1] + '<w:bidi/>' + $matches[4] } }
  $body += "<w:p><w:pPr>$p</w:pPr><w:r>$(if ($way -eq 'rtl') { '<w:rPr><w:rtl/></w:rPr>' })<w:t>$(if ($way -eq 'rtl') { [string][char]0x05D0 + [char]0x05D1 } else { 'ab' })</w:t></w:r></w:p>" } }
$level = { param($n, $left) "<w:lvl w:ilvl=`"$n`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%$($n + 1).`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind w:left=`"$left`" w:hanging=`"360`"/></w:pPr></w:lvl>" }
$parts = [ordered]@{
  '[Content_Types].xml' = "$xmlHead<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$type.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$type.styles+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$type.numbering+xml`"/></Types>"
  '_rels/.rels' = "$xmlHead<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
  'word/_rels/document.xml.rels' = "$xmlHead<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/numbering`" Target=`"numbering.xml`"/></Relationships>"
  'word/styles.xml' = "$xmlHead<w:styles $main><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Calibri`" w:hAnsi=`"Calibri`" w:cs=`"Arial`"/><w:sz w:val=`"22`"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/><w:pPr><w:spacing w:after=`"160`" w:line=`"259`" w:lineRule=`"auto`"/></w:pPr></w:style><w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"S`"><w:name w:val=`"S`"/><w:basedOn w:val=`"Normal`"/><w:pPr><w:spacing w:line=`"480`" w:lineRule=`"auto`"/><w:ind w:left=`"1000`" w:firstLine=`"300`"/></w:pPr></w:style></w:styles>"
  'word/numbering.xml' = "$xmlHead<w:numbering $main><w:abstractNum w:abstractNumId=`"0`"><w:multiLevelType w:val=`"hybridMultilevel`"/>$(& $level 0 720)$(& $level 1 1440)</w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  'word/document.xml' = "$xmlHead<w:document $main><w:body>$body<w:p/><w:sectPr/></w:body></w:document>" }
foreach ($k in $parts.Keys) { $w = New-Object IO.StreamWriter ($zip.CreateEntry($k).Open()); $w.Write($parts[$k]); $w.Close() }
$zip.Dispose()
function Facts($p) { $f = $p.Format; "$(if ($f.ReadingOrder -eq 0) { 'rtl' } else { 'ltr' }) left $($f.LeftIndent) right $($f.RightIndent) first $($f.FirstLineIndent) rule $($f.LineSpacingRule) line $($f.LineSpacing) before $($f.SpaceBefore) after $($f.SpaceAfter) list '$($p.Range.ListFormat.ListString)' style $($p.Style.NameLocal)" }
function ConvertTo-CfHtml([string]$html) {
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"; $before = "<html><body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body></html>"
  $size = { param($text) [Text.Encoding]::UTF8.GetByteCount($text) }
  $start = & $size ($head -f 0, 0, 0, 0); $from = $start + (& $size $before); $to = $from + (& $size $html)
  ($head -f $start, ($to + (& $size $after)), $from, $to) + $before + $html + $after
}
function Paste([string]$html) {
  $d = $word.Documents.Add(); $data = New-Object Windows.Forms.DataObject
  $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes((ConvertTo-CfHtml $html))))); [Windows.Forms.Clipboard]::SetDataObject($data, $true, 10, 200)
  $d.Range(0, 0).PasteAndFormat(16); $d
}
try {
  "Word $($word.Version) $($word.Build)"
  $d = $word.Documents.Open($path, $false, $true)
  '== in the file'
  for ($i = 0; $i -lt $names.Count; $i++) { "$($names[$i]) :: $(Facts $d.Paragraphs.Item($i + 1))" }
  '== Word''s own clipboard'
  $d.Range(0, $d.Paragraphs.Item($names.Count).Range.End).Copy()
  $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
  [IO.File]::WriteAllText((Join-Path (Get-Location) 'word-clipboard.html'), $html)
  $fragment = $html.Substring($html.IndexOf('<!--StartFragment-->'))
  $i = 0; foreach ($m in [regex]::Matches($fragment, '(?s)<(p|h\d|li|ol|ul)\b[^>]*>')) { "$($m.Value -replace '\s+', ' ')" }
  '== its rules'
  foreach ($m in [regex]::Matches($html, '(?s)(p\.MsoNormal|p\.S|@list l0:level\d)[^{]*\{[^}]*\}')) { "$($m.Value -replace '\s+', ' ')" }
  $d.Close(0)
  '== what it reads of HTML as ours'
  $cases = @(
    'margin-left:36pt', 'margin-right:36pt', 'text-indent:18pt', 'margin-left:36pt;text-indent:-18pt', 'margin-left:-10pt', 'line-height:150%', 'line-height:108%', 'line-height:1.5', 'line-height:20pt', 'line-height:20pt;mso-line-height-rule:exactly', 'line-height:20pt;mso-line-height-rule:at-least', '')
  foreach ($dir in 'ltr', 'rtl') { foreach ($c in $cases) { $d = Paste "<p class=`"MsoNormal`" dir=`"$dir`" style=`"margin-top:0pt;margin-bottom:8pt;$c`">ab</p>"; "$dir, p $c :: $(Facts $d.Paragraphs.Item(1))"; $d.Close(0) } }
  foreach ($dir in 'ltr', 'rtl') { foreach ($c in '', 'margin-left:72pt', 'margin-right:72pt', 'margin-left:72pt;text-indent:-25pt', 'margin-left:36pt;text-indent:-18pt', 'line-height:150%') {
    foreach ($kind in 'ol', 'ul') { $d = Paste "<$kind><li class=`"MsoNormal`" dir=`"$dir`" style=`"margin-top:0pt;margin-bottom:8pt;$c`">ab</li></$kind>"; "$dir, $kind li $c :: $(Facts $d.Paragraphs.Item(1))"; $d.Close(0) } } }
  foreach ($c in '', 'margin-left:0pt;padding-left:0pt', 'margin-left:72pt') { $d = Paste "<ol style=`"$c`"><li class=`"MsoNormal`">ab</li><ol style=`"$c`"><li class=`"MsoNormal`">cd</li></ol></ol>"; "ol $c :: $(Facts $d.Paragraphs.Item(1)) :: $(Facts $d.Paragraphs.Item(2))"; $d.Close(0) }
  '== more of ours'
  $spacing = 'margin-top:0pt;margin-bottom:8pt;'
  foreach ($c in 'line-height:107.92%', 'line-height:115.42%', 'line-height:85%') { $d = Paste "<p class=`"MsoNormal`" dir=`"ltr`" style=`"$spacing$c`">ab</p>"; "p $c :: $(Facts $d.Paragraphs.Item(1))"; $d.Close(0) }
  foreach ($dir in 'ltr', 'rtl') { $side = if ($dir -eq 'ltr') { 'left' } else { 'right' }
    foreach ($c in "margin-$side`:-18pt", "margin-$side`:-36pt;text-indent:0pt", "margin-$side`:-12pt;mso-text-indent-alt:-25pt", "text-indent:0pt;mso-text-indent-alt:-25pt", "text-indent:0pt", "mso-list-indent:-25pt") {
      $d = Paste "<ol><li class=`"MsoNormal`" dir=`"$dir`" style=`"$spacing$c`">ab</li><ol><li class=`"MsoNormal`" dir=`"$dir`" style=`"$spacing$c`">cd</li></ol></ol>"; "$dir, ol li $c :: $(Facts $d.Paragraphs.Item(1)) :: $(Facts $d.Paragraphs.Item(2))"; $d.Close(0) } }
  '== fonts'
  function Font($p) { $f = $p.Range.Font; "$($f.Name) / $($f.NameBi) $($f.Size) / $($f.SizeBi) bold $($f.Bold) / $($f.BoldBi) italic $($f.Italic) color $($f.Color) underline $($f.Underline) style $($p.Style.NameLocal)" }
  $he = [string][char]0x05D0 + [char]0x05D1
  $fonts = "font-family:'David';font-size:15pt;font-weight:bold;color:#C00000"
  foreach ($case in "<p class=`"MsoNormal`" style=`"$fonts`">ab</p>", "<p class=`"MsoNormal`" style=`"$fonts`"><span style=`"font-size:9pt;font-weight:normal`">ab</span></p>", "<p class=`"MsoNormal`"><span style=`"$fonts`">ab</span></p>", '<h1>ab</h1>', "<h1 style=`"$fonts`">ab</h1>", "<h1><span style=`"$fonts`">ab</span></h1>", "<h1 style=`"font-weight:normal`">ab</h1>", "<h1><span style=`"font-weight:normal`">ab</span></h1>",
    "<ul><li class=`"MsoNormal`" style=`"$fonts`">ab</li></ul>", "<ul><li class=`"MsoNormal`"><span style=`"$fonts`">ab</span></li></ul>", "<p class=`"MsoNormal`" dir=`"rtl`" style=`"$fonts`">$he</p>", "<p class=`"MsoNormal`" dir=`"rtl`"><span style=`"$fonts`">$he</span></p>", "<h2 dir=`"rtl`" style=`"$fonts`">$he</h2>", "<p class=`"MsoTitle`" style=`"$fonts`">ab</p>", '<p class="MsoTitle">ab</p>', "<p class=`"other`" style=`"$fonts`">ab</p>") {
    $d = Paste $case; "$case :: $(Font $d.Paragraphs.Item(1)) :: $(Facts $d.Paragraphs.Item(1))"; $d.Close(0) }
  # what stays when Word's own copy of a heading and a list item of a document with fonts of its own is pasted
  $d = $word.Documents.Add(); $d.Styles.Item(-1).Font.Name = 'David'; $d.Styles.Item(-1).Font.Size = 13; $h = $d.Styles.Item(-2); $h.Font.Name = 'Arial Black'; $h.Font.Size = 21; $h.Font.Color = 255
  $d.Range().Text = "head`rplain`rlast"; $d.Paragraphs.Item(1).Style = $h; $d.Range(0, $d.Paragraphs.Item(2).Range.End).Copy()
  $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
  $html.Substring($html.IndexOf('<!--StartFragment-->')) -replace '\s+', ' '
  $to = $word.Documents.Add(); $to.Range(0, 0).PasteAndFormat(16); "$(Font $to.Paragraphs.Item(1))"; "$(Font $to.Paragraphs.Item(2))"; $to.Close(0); $d.Close(0)
  '== two scripts in one paragraph'
  $rtlSpan = "<span dir=`"rtl`">$he</span>"
  function Both($d) { ($d.Paragraphs.Item(1).Range.Words | Where-Object { $_.Text.Trim() -and $_.Text -ne "`r" } | ForEach-Object { "[$($_.Text.Trim())] $($_.Font.Name) / $($_.Font.NameBi) $($_.Font.Size) / $($_.Font.SizeBi) bold $($_.Font.Bold) / $($_.Font.BoldBi) italic $($_.Font.Italic) / $($_.Font.ItalicBi)" }) -join ' ' }
  foreach ($c in "font-family:'Arial';mso-bidi-font-family:'David';font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal", "font-family:'David';mso-ascii-font-family:'Arial';mso-hansi-font-family:'Arial';mso-bidi-font-family:'David';font-size:17pt;mso-ansi-font-size:14pt;font-style:italic;mso-ansi-font-style:normal;font-weight:bold;mso-ansi-font-weight:normal", "font-family:'David';font-size:17pt") {
    foreach ($tag in 'p class="MsoNormal"', 'h2', 'li class="MsoNormal"') { $end = $tag -replace ' .*'; $in = if ($end -eq 'li') { '<ul>' } else { '' }; $out = $in -replace '<', '</'
      $d = Paste "$in<$tag dir=`"ltr`" style=`"$c`">ab $rtlSpan</$end>$out"; "$tag ltr $c :: $(Both $d)"; $d.Close(0)
      $d = Paste "$in<$tag dir=`"rtl`" style=`"$c`">$he <span dir=`"ltr`">ab</span></$end>$out"; "$tag rtl $c :: $(Both $d)"; $d.Close(0) } }
  '== spacing of list items'
  foreach ($c in 'margin-top:4pt;margin-bottom:8pt', 'mso-margin-top-alt:4pt;mso-margin-bottom-alt:8pt', 'margin-top:4pt;margin-bottom:8pt;mso-add-space:auto', 'margin-top:4pt;margin-bottom:8pt;mso-list:l0 level1 lfo1', 'margin-top:4pt;margin-right:0pt;margin-bottom:8pt;margin-left:0pt', 'margin:4pt 0pt 8pt 0pt') {
    foreach ($list in "", ' style="margin-top:0pt;margin-bottom:0pt"', ' style="margin-top:4pt;margin-bottom:8pt"') {
      $d = Paste "<p class=`"MsoNormal`" style=`"margin-top:0pt;margin-bottom:0pt`">x</p><ul$list><li class=`"MsoNormal`" style=`"$c`">ab</li><li class=`"MsoNormal`" style=`"$c`">cd</li><li class=`"MsoNormal`" style=`"$c`">ef</li></ul><p class=`"MsoNormal`" style=`"margin-top:0pt;margin-bottom:0pt`">y</p>"
      "ul$list li $c :: $((1..5 | ForEach-Object { $f = $d.Paragraphs.Item($_).Format; "$($f.SpaceBefore)+$($f.SpaceAfter)" }) -join ' ')"; $d.Close(0) } }
  # what Word itself writes for items with a spacing
  $d = $word.Documents.Add(); $d.Range().Text = "x`rab`rcd`ref`ry"; $d.Range($d.Paragraphs.Item(2).Range.Start, $d.Paragraphs.Item(4).Range.End).ListFormat.ApplyBulletDefault()
  foreach ($n in 2..4) { $d.Paragraphs.Item($n).Format.SpaceBefore = 4; $d.Paragraphs.Item($n).Format.SpaceAfter = 8 }; $d.Range().Copy()
  $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
  $html.Substring($html.IndexOf('<!--StartFragment-->')) -replace '\s+', ' '
  $d.Close(0)
  '== the first line of list items, letters taken off'
  foreach ($dir in 'ltr', 'rtl') { $side = if ($dir -eq 'ltr') { 'left' } else { 'right' }
    foreach ($c in 'mso-text-indent-alt:0pt', 'mso-text-indent-alt:0in', 'mso-text-indent-alt:10pt', 'mso-text-indent-alt:-36pt', "margin-$side`:-36pt;mso-text-indent-alt:0pt", "margin-$side`:-36pt;mso-text-indent-alt:18pt", "margin-$side`:-46pt") {
      $d = Paste "<ul><li class=`"MsoNormal`" dir=`"$dir`" style=`"$c`">ab</li></ul>"; "$dir, ul li $c :: $(Facts $d.Paragraphs.Item(1))"; $d.Close(0) } }
  foreach ($case in '<p class="MsoNormal" style="font-weight:bold;text-decoration:underline;color:#C00000"><span style="font-weight:normal">ab</span></p>', '<p class="MsoNormal" style="font-weight:bold;text-decoration:underline;color:#C00000"><span style="text-decoration:none">ab</span></p>', '<h1 style="color:windowtext;font-weight:normal;font-style:normal;text-decoration:none">ab</h1>', '<h1 style="font-weight:normal;mso-bidi-font-weight:bold">ab</h1>') {
    $d = Paste $case; "$case :: $(Font $d.Paragraphs.Item(1))"; $d.Close(0) }
} finally { $word.Quit(0) }

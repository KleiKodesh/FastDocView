# What real Word does with paragraph indents, each case in a document of its own (word-home-probe.ps1 has many in one, and Word's
# Increase Indent may look at the paragraphs around). NOTES "Character-unit indents".
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-indent-probe.ps1.
#   layers: units and twips from different layers (a table style, w:pPrDefault, a style, a list level, the paragraph), other font sizes
#   steps : Increase / Decrease Indent, by COM and by the ribbon's own commands, alone, between other paragraphs, with another default tab
#   lists : a bullet / number put on a paragraph with an indent, by COM and by the ribbon's own commands
$ErrorActionPreference = 'Stop'
$ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function New-Docx([string]$name, [string]$styles, [string]$numbering, [string]$settings, [string]$body) {
  $path = Join-Path $folder $name; if (Test-Path $path) { Remove-Item $path }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  $o = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $r = 'http://schemas.openxmlformats.org/package/2006/relationships'; $m = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $types = ('document.main', 'document'), ('styles', 'styles'), ('numbering', 'numbering'), ('settings', 'settings') | ForEach-Object { "<Override PartName=`"/word/$($_[1]).xml`" ContentType=`"$m.$($_[0])+xml`"/>" }
  $links = 'styles', 'numbering', 'settings' | ForEach-Object { "<Relationship Id=`"$_`" Type=`"$o/$_`" Target=`"$_.xml`"/>" }
  $parts = [ordered]@{
    '[Content_Types].xml' = "$head<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/>$types</Types>"
    '_rels/.rels' = "$head<Relationships xmlns=`"$r`"><Relationship Id=`"rId1`" Type=`"$o/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "$head<Relationships xmlns=`"$r`">$links</Relationships>"
    'word/styles.xml' = "$head<w:styles $ns>$styles</w:styles>"
    'word/numbering.xml' = "$head<w:numbering $ns>$numbering</w:numbering>"
    'word/settings.xml' = "$head<w:settings $ns>$settings<w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
    'word/document.xml' = "$head<w:document $ns><w:body>$body<w:sectPr><w:pgSz w:w=`"11906`" w:h=`"16838`"/><w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"708`" w:footer=`"708`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"
  }
  foreach ($part in $parts.Keys) {
    $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false)))
    $writer.Write($parts[$part]); $writer.Dispose()
  }
  $zip.Dispose(); $path
}
function Attributes([string]$text) { ($text -split ' ' | Where-Object { $_ } | ForEach-Object { $n, $v = $_ -split '='; "w:$n=`"$v`"" }) -join ' ' }
function Properties([string]$ind) { if ($ind) { '<w:pPr><w:ind ' + (Attributes $ind) + '/></w:pPr>' } }
function Size([string]$halfPoints) { if ($halfPoints) { '<w:rPr><w:sz w:val="{0}"/><w:szCs w:val="{0}"/></w:rPr>' -f $halfPoints } }
function Written($paragraph) { [regex]::Match([regex]::Match($paragraph.Range.WordOpenXML, '<w:body>.*?</w:body>', 'Singleline').Value, '<w:pPr>.*?</w:pPr>', 'Singleline').Value }
function Indents($paragraph) {
  $f = $paragraph.Format
  "left $([math]::Round($f.LeftIndent * 20)) right $([math]::Round($f.RightIndent * 20)) first $([math]::Round($f.FirstLineIndent * 20)) twips; units $($f.CharacterUnitLeftIndent) / $($f.CharacterUnitRightIndent) / $($f.CharacterUnitFirstLineIndent)"
}
function Defaults([int]$halfPoints, [string]$ind) {
  $run = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="{0}"/><w:szCs w:val="{0}"/>' -f $halfPoints
  $paragraph = if ($ind) { '<w:pPrDefault>' + (Properties $ind) + '</w:pPrDefault>' }
  "<w:docDefaults><w:rPrDefault><w:rPr>$run</w:rPr></w:rPrDefault>$paragraph</w:docDefaults>" + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
}
$named = ''
foreach ($s in @(@('SL', 'leftChars=300 left=720', ''), @('SF', 'firstLineChars=200 firstLine=480', ''), @('SH', 'left=480 hangingChars=200 hanging=480', ''), @('SP', 'left=720 right=720 firstLine=480', ''), @('SU', 'leftChars=300', ''), @('SG', 'leftChars=300 hangingChars=200', ''),
    @('S8', '', '16'), @('S16', '', '32'), @('S16U', 'leftChars=300', '32'))) {
  $named += "<w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"$($s[0])`"><w:name w:val=`"$($s[0])`"/><w:basedOn w:val=`"Normal`"/>" + (Properties $s[1]) + (Size $s[2]) + '</w:style>'
}
foreach ($t in @(@('TL', 'leftChars=300 left=720'), @('TU', 'leftChars=300'), @('TF', 'firstLineChars=200 firstLine=480'))) {
  $named += "<w:style w:type=`"table`" w:customStyle=`"1`" w:styleId=`"$($t[0])`"><w:name w:val=`"$($t[0])`"/><w:pPr><w:ind $(Attributes $t[1])/></w:pPr></w:style>"
}
$numbering = ''
foreach ($a in @(@(1, 'left=720 hanging=360'), @(2, 'leftChars=300 left=1080 hanging=360'), @(3, 'left=1000 hanging=500'))) {
  $numbering += "<w:abstractNum w:abstractNumId=`"$($a[0])`"><w:multiLevelType w:val=`"singleLevel`"/><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%1.`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind $(Attributes $a[1])/></w:pPr></w:lvl></w:abstractNum>"
}
foreach ($n in 1..3) { $numbering += "<w:num w:numId=`"$n`"><w:abstractNumId w:val=`"$n`"/></w:num>" }

# style|own w:ind|options: num=N, rtl, table=style, size=run half-points
function Paragraph([string]$case) {
  $style, $ind, $options = $case -split '\|'
  $o = @{}; foreach ($x in "$options" -split ' ' | Where-Object { $_ }) { $k, $v = $x -split '='; $o[$k] = "$v" }
  $p = ''
  if ($style) { $p += "<w:pStyle w:val=`"$style`"/>" }
  if ($o.num) { $p += "<w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$($o.num)`"/></w:numPr>" }
  if ($o.ContainsKey('rtl')) { $p += '<w:bidi/>' }
  if ($ind) { $p += "<w:ind $(Attributes $ind)/>" }
  $run = Size $o.size
  if ($p) { $p = "<w:pPr>$p</w:pPr>" }
  $xml = "<w:p>$p<w:r>$run<w:t>item</w:t></w:r></w:p>"
  if ($o.table) { $xml = "<w:tbl><w:tblPr><w:tblStyle w:val=`"$($o.table)`"/><w:tblW w:w=`"5000`" w:type=`"dxa`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"5000`"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=`"5000`" w:type=`"dxa`"/></w:tcPr>$xml</w:tc></w:tr></w:tbl><w:p/>" }
  $xml
}
$word = New-Object -ComObject Word.Application
$script:opened = 0
function Open([string]$styles, [string]$settings, [string]$body) {
  # hundreds of files one after another: Word now and then gives no document back
  foreach ($try in 1..5) {
    $path = New-Docx "case-$($script:opened++).docx" $styles $numbering $settings $body
    try { $doc = $word.Documents.Open($path, $false, $false, $false) } catch { $doc = $null }
    if ($doc -and $doc.Paragraphs.Count) { return $doc }
    Start-Sleep -Milliseconds 500
  }
  throw "Word gave no document: $body"
}
try {
  # hidden: shown, an unactivated Word stops at a dialog after some documents. The watchdog ends a Word that hangs all the same.
  $word.Visible = $false; $word.DisplayAlerts = 0
  $null = Start-Job { Start-Sleep 1500; Stop-Process -Name WINWORD -Force }
  "Word $($word.Version) build $($word.Build)"
  "`n=== layers"
  $layers = @(
    'SP|hangingChars=200', 'SP|hangingChars=200 left=2000', 'SP|firstLineChars=300', 'SP|leftChars=500', 'SP|leftChars=500 firstLineChars=0', 'SP|rightChars=500', 'SP|leftChars=500 hangingChars=200', 'SP|leftChars=0', 'SP|firstLineChars=0', 'SP|hangingChars=0',
    'SL|leftChars=0', 'SL|leftChars=0 left=100', 'SF|firstLineChars=0', 'SH|hangingChars=0', 'SU|', 'SU|leftChars=0', 'SG|', 'SG|leftChars=0', 'SG|hangingChars=0', '|leftChars=500|num=1', '|hangingChars=200|num=1', '|firstLineChars=200|num=1', 'SP||num=1', '|leftChars=0|num=2',
    '||table=TL', '|left=2000|table=TL', '|leftChars=0 left=2000|table=TL', '|leftChars=0 left=100|table=TL', '|leftChars=0|table=TL', '||table=TU', '|left=2000|table=TU', '||table=TF', '|firstLine=600|table=TF', 'SP||table=TL', 'SP|left=2000|table=TL', '||num=1 table=TL',
    'S8|leftChars=300', 'S16|leftChars=300', 'S16|hangingChars=200', 'S16U|', '|leftChars=300|size=16', '|leftChars=300|size=32', 'S16|leftChars=300|size=16', 'S16|leftChars=300 left=720')
  foreach ($default in @('24|', '20|', '24|leftChars=300 left=720', '24|left=720', '24|firstLineChars=200 firstLine=480')) {
    $size, $ind = $default -split '\|'
    "-- document default: $size half-points [$ind]"
    $these = $(if ($ind) { '|', '|left=2000', '|leftChars=0 left=2000', '|leftChars=0', '|leftChars=500', '|firstLine=600', '|firstLineChars=0 firstLine=600', 'SP|', 'SP|left=2000', '||num=1' } elseif ($size -eq '20') { '|leftChars=300', 'S16|leftChars=300', '|hangingChars=200' } else { $layers })
    $doc = Open ((Defaults $size $ind) + $named) '' (($these | ForEach-Object { Paragraph $_ }) -join '')
    $at = 0
    foreach ($p in $doc.Paragraphs) { if ($p.Range.Text -like 'item*') { "{0,-48} -> {1}" -f $these[$at++], (Indents $p) } }
    $doc.Close(0)
  }
  $ways = [ordered]@{
    '+' = [ordered]@{ COM = { param($p) $p.Indent() }; IncreaseIndent = { $word.Run('IncreaseIndent') }; Mso = { $word.CommandBars.ExecuteMso('IndentIncreaseWord') } }
    '-' = [ordered]@{ COM = { param($p) $p.Outdent() }; DecreaseIndent = { $word.Run('DecreaseIndent') }; Mso = { $word.CommandBars.ExecuteMso('IndentDecreaseWord') } }
    'N' = [ordered]@{ COM = { param($p) $p.Range.ListFormat.ApplyNumberDefault() }; FormatNumberDefault = { $word.Run('FormatNumberDefault') } }
    'B' = [ordered]@{ COM = { param($p) $p.Range.ListFormat.ApplyBulletDefault() }; FormatBulletDefault = { $word.Run('FormatBulletDefault') } }
  }
  function Try-Ways([string]$act, [string]$settings, [string[]]$cases, [int]$at) {
    foreach ($way in $ways[$act].Keys) {
      $doc = Open ((Defaults 24 '') + $named) $settings (($cases | ForEach-Object { Paragraph $_ }) -join '')
      try {
        $p = $doc.Paragraphs.Item($at); $p.Range.Select(); $word.Selection.Collapse(1)
        $null = & $ways[$act][$way] $p
        if ($way -eq 'Mso') { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 300 }
        "{0} {1,-20} [{2}] {3} -> {4}  {5}" -f $act, $way, ($cases -join ' ; '), $settings, (Indents $p), (Written $p)
      } catch { "{0} {1,-20} [{2}] refused: {3}" -f $act, $way, ($cases -join ' ; '), $_.Exception.Message }
      $doc.Close(0)
    }
  }
  Add-Type -AssemblyName System.Windows.Forms
  "`n=== steps"
  foreach ($c in '|', '|left=100', '|left=360', '|left=720', '|left=1000', '|left=1440', '|leftChars=300 left=720', '|leftChars=300', 'SL|', 'SP|', '|left=1000 hanging=400', '|left=480 hangingChars=200 hanging=480', '|left=1000|rtl', '|left=-300') {
    foreach ($act in '+', '-') { Try-Ways $act '' @($c) 1 }
  }
  $tab = '<w:defaultTabStop w:val="500"/>'
  foreach ($c in '|', '|left=700', '|left=1000') { foreach ($act in '+', '-') { Try-Ways $act $tab @($c) 1 } }
  foreach ($act in '+', '-') {
    Try-Ways $act '' @('|left=1100', '|left=1000') 2; Try-Ways $act '' @('|left=1000', '|left=1100') 1; Try-Ways $act '' @('|left=900', '|left=1000') 2
    Try-Ways $act '' @('|left=1100', '|', '|left=1000') 3; Try-Ways $act '' @('|left=300', '|left=1000') 2; Try-Ways $act '' @('|left=1200 firstLine=100', '|left=1000') 2
  }
  "`n=== lists"
  foreach ($c in '|', '|left=100', '|left=360', '|left=720', '|left=1000', '|left=1440', '|left=1000 firstLine=400', '|left=1000 hanging=400', '|firstLine=400', '|right=1000', '|leftChars=300 left=720', '|left=480 hangingChars=200 hanging=480', '|firstLineChars=200 firstLine=480', 'SL|', 'SF|', 'SP|', 'SP|left=0 firstLine=0', '|left=1000|rtl') {
    foreach ($act in 'N', 'B') { Try-Ways $act '' @($c) 1 }
  }
  foreach ($c in '|', '|left=1000', 'SL|') { Try-Ways 'N' '' @('||num=1', $c) 2; Try-Ways 'N' '' @('||num=3', $c) 2; Try-Ways 'N' '' @('|left=1500|num=1', $c) 2 }
  foreach ($c in '||num=1', '|left=1000|num=1', '|left=1440 hanging=360|num=1', '|left=2000|num=3') { Try-Ways 'B' '' @($c) 1; Try-Ways 'N' '' @($c) 1 }
} finally { $word.Quit(0) }

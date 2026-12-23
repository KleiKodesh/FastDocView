# What real Word does with paragraph indents, each case in a document of its own (word-home-probe.ps1 has many in one, and Word's
# Increase Indent may look at the paragraphs around). NOTES "Character-unit indents".
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-indent-probe.ps1.
#   layers: units and twips from different layers (a table style, w:pPrDefault, a style, a list level, the paragraph), other font sizes
#   steps : Increase / Decrease Indent, by COM and by the ribbon's own commands, alone, between other paragraphs, with another default tab
#   lists : a bullet / number put on a paragraph with an indent, by COM and by the ribbon's own commands
#   more  : several paragraphs selected, the paragraphs around, lists put on and taken off again, Enter and Backspace in an item, List Paragraph
#   parts : a table style's part for the first row, over which a paragraph's own w:leftChars="0" does not win
#   numbers: Restart / Continue Numbering over gaps, sub-levels and other lists; a range that starts with a list item; List Paragraph held by the file
#   cells : a table style's parts for other rows, a nested table, w:cnfStyle left out / after row and cell commands, a style's own list over
#           w:pPrDefault and a table style, lists on and off where the number lands on the level's own place
#   keys  : Tab, really pressed, at the start of a list's first item; Increase / Decrease over
#           several items when one of them cannot move
#   order : where a style's own list stands among the styles it is based on and those based on it, and over a table style in twips
#   merged: a table style's last row under cells merged downwards, and a first row and bands the style has no part for
param([ValidateSet('all', 'more', 'parts', 'numbers', 'cells', 'order', 'merged', 'keys')][string]$Part = 'all')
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
foreach ($t in @(@('TR', 'leftChars=300 left=720'), @('TRF', 'firstLineChars=200 firstLine=480'), @('TRT', 'left=720'))) {
  $named += "<w:style w:type=`"table`" w:customStyle=`"1`" w:styleId=`"$($t[0])`"><w:name w:val=`"$($t[0])`"/><w:tblStylePr w:type=`"firstRow`"><w:pPr><w:ind $(Attributes $t[1])/></w:pPr></w:tblStylePr></w:style>"
}
$numbering = ''
foreach ($a in @(@(1, 'left=720 hanging=360'), @(2, 'leftChars=300 left=1080 hanging=360'), @(3, 'left=1000 hanging=500'))) {
  $numbering += "<w:abstractNum w:abstractNumId=`"$($a[0])`"><w:multiLevelType w:val=`"singleLevel`"/><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%1.`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind $(Attributes $a[1])/></w:pPr></w:lvl></w:abstractNum>"
}
# 4 and 5: nine levels each; num 41 restarts 4
foreach ($a in 4, 5) {
  $levels = foreach ($l in 0..8) { "<w:lvl w:ilvl=`"$l`"><w:start w:val=`"1`"/><w:numFmt w:val=`"$(@('decimal', 'lowerLetter', 'lowerRoman')[$l % 3])`"/><w:lvlText w:val=`"%$($l + 1).`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind w:left=`"$(720 * ($l + 1))`" w:hanging=`"360`"/></w:pPr></w:lvl>" }
  $numbering += "<w:abstractNum w:abstractNumId=`"$a`"><w:nsid w:val=`"1A2B3C0$a`"/><w:multiLevelType w:val=`"hybridMultilevel`"/><w:tmpl w:val=`"5D6E7F0$a`"/>$levels</w:abstractNum>"
}
foreach ($n in 1..5) { $numbering += "<w:num w:numId=`"$n`"><w:abstractNumId w:val=`"$n`"/></w:num>" }
$numbering += '<w:num w:numId="41"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'

# style|own w:ind|options: num=N, rtl, table=style, size=run half-points
# "[", "][", "]": a table opened, its next cell, closed (a cell holds the paragraphs between)
function Paragraph([string]$case) {
  $cell = '<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>'
  switch ($case) {
    '[' { return '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/><w:gridCol w:w="5000"/></w:tblGrid><w:tr>' + $cell }
    '][' { return '</w:tc>' + $cell }
    ']' { return '</w:tc></w:tr></w:tbl>' }
  }
  $style, $ind, $options = $case -split '\|'
  $o = @{}; foreach ($x in "$options" -split ' ' | Where-Object { $_ }) { $k, $v = $x -split '='; $o[$k] = "$v" }
  $p = ''
  if ($style) { $p += "<w:pStyle w:val=`"$style`"/>" }
  if ($o.num) { $p += "<w:numPr><w:ilvl w:val=`"$(if ($o.level) { $o.level } else { 0 })`"/><w:numId w:val=`"$($o.num)`"/></w:numPr>" }
  if ($o.ContainsKey('rtl')) { $p += '<w:bidi/>' }
  if ($ind) { $p += "<w:ind $(Attributes $ind)/>" }
  $run = Size $o.size
  if ($p) { $p = "<w:pPr>$p</w:pPr>" }
  $xml = "<w:p>$p<w:r>$run<w:t>item</w:t></w:r></w:p>"
  if ($o.table) { $xml = "<w:tbl><w:tblPr><w:tblStyle w:val=`"$($o.table)`"/><w:tblW w:w=`"5000`" w:type=`"dxa`"/><w:tblLook w:val=`"0020`" w:firstRow=`"1`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"5000`"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=`"5000`" w:type=`"dxa`"/></w:tcPr>$xml</w:tc></w:tr></w:tbl><w:p/>" }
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
  if ($Part -eq 'parts') {
    "`n=== a table style's first row"
    foreach ($t in 'TR', 'TRF', 'TRT') {
      foreach ($own in '', 'left=2000', 'leftChars=0 left=2000', 'leftChars=0', 'leftChars=500', 'leftChars=1 left=2000', 'leftChars=833', 'startChars=0 start=2000', 'firstLine=600', 'firstLineChars=0 firstLine=600', 'hangingChars=0 firstLine=600', 'firstLineChars=300', 'hanging=600', 'hangingChars=0 hanging=600') {
        foreach ($style in '', 'SP', 'SL') {
          $doc = Open ((Defaults 24 '') + $named) '' (Paragraph "$style|$own|table=$t")
          "{0} {1,-2} {2,-32} -> {3}" -f $t, $style, $own, (Indents $doc.Paragraphs.Item(1)); $doc.Close(0)
        }
      }
      foreach ($act in 'LeftIndent = 100', 'LeftIndent = 0', 'FirstLineIndent = 30', 'FirstLineIndent = -30', 'Indent()') {
        $doc = Open ((Defaults 24 '') + $named) '' (Paragraph "||table=$t")
        $p = $doc.Paragraphs.Item(1)
        switch ($act) { 'LeftIndent = 100' { $p.Format.LeftIndent = 100 } 'LeftIndent = 0' { $p.Format.LeftIndent = 0 } 'FirstLineIndent = 30' { $p.Format.FirstLineIndent = 30 } 'FirstLineIndent = -30' { $p.Format.FirstLineIndent = -30 } 'Indent()' { $p.Indent() } }
        $shown = Indents $p; $file = Join-Path $folder "parts-$($script:opened++).docx"; $doc.SaveAs2($file, 16); $doc.Close(0)
        $doc = $word.Documents.Open($file, $false, $false, $false); $p = $doc.Paragraphs.Item(1)
        "{0} {1,-22} -> {2}  {3}; reopened {4}" -f $t, $act, $shown, (Written $p), (Indents $p); $doc.Close(0)
      }
    }
    return
  }
  if ($Part -eq 'keys') {
    Add-Type -AssemblyName System.Windows.Forms
    $nine = '||num=4'; $sub = '||num=4 level=1'; $deep = '||num=4 level=8'; $r = '||num=41'
    # the levels of the list the paragraph is in, as Word holds them after the key
    function Levels($paragraph) {
      $list = $paragraph.Range.ListFormat.ListTemplate; if (!$list) { return 'no list' }
      (1..[math]::Min(3, $list.ListLevels.Count) | ForEach-Object { $l = $list.ListLevels.Item($_); "$([math]::Round($l.NumberPosition * 20))/$([math]::Round($l.TextPosition * 20))" }) -join ' '
    }
    function Key([string]$key, [string[]]$cases, [int]$from, [int]$to = 0, [int]$at = 0) {
      $doc = $null
      foreach ($try in 1..20) { try { $doc = Open ((Defaults 24 '') + $named) '' (($cases | ForEach-Object { Paragraph $_ }) -join ''); break } catch { Start-Sleep -Milliseconds 500 } }
      "{0}  [{1}] {2}-{3} at {4}" -f $key, ($cases -join ' ; '), $from, $to, $at
      $start = $doc.Paragraphs.Item($from).Range.Start
      if ($to) { $doc.Range($start, $doc.Paragraphs.Item($to).Range.End - 1).Select() } else { $doc.Range($start + $at, $start + $at).Select() }
      switch ($key) {
        'increase' { $word.Run('IncreaseIndent') } 'decrease' { $word.Run('DecreaseIndent') } 'TypeText' { $word.Selection.TypeText("`t") }
        default { $word.Activate(); $doc.ActiveWindow.Activate(); [System.Windows.Forms.SendKeys]::SendWait($key); Start-Sleep -Milliseconds 400 }
      }
      # shown, Word is busy for a moment after a key (or asks something: Esc)
      foreach ($try in 1..40) { try { $null = $doc.Paragraphs.Count; $null = $word.Selection.Start; break } catch { Start-Sleep -Milliseconds 500; if ($try % 8 -eq 0) { [System.Windows.Forms.SendKeys]::SendWait('{ESC}') } } }
      foreach ($p in $doc.Paragraphs) { "      {0,-3} {1}  {2} [{3}] levels {4}" -f $p.Range.ListFormat.ListString, (Indents $p), (Written $p), ($p.Range.Text.Trim([char]13) -replace "`t", '<tab>'), (Levels $p) }
      foreach ($try in 1..40) { try { $doc.Close(0); break } catch { if ($try -eq 1) { "      (close: $($_.Exception.Message))" }; Start-Sleep -Milliseconds 500; if ($try % 8 -eq 0) { [System.Windows.Forms.SendKeys]::SendWait('{ESC}') } } }
    }
    "`n=== several items, one that cannot move"
    foreach ($act in 'increase', 'decrease') {
      Key $act @($nine, $sub, $nine) 1 2; Key $act @($sub, $nine, $sub) 1 3; Key $act @($sub, $deep) 1 2; Key $act @($deep, $sub) 1 2; Key $act @($nine, $deep) 1 2; Key $act @($nine, $nine) 1 2
      Key $act @('|', $sub, $nine) 2 3; Key $act @('||num=1', '||num=1') 1 2
    }
    "`n=== the keys; the option is $($word.Options.TabIndentKey)"
    $word.Visible = $true
    # one case a run: an unactivated Word that is shown takes no more calls after the first key
    Key '{TAB}' @($nine, $nine, $sub) 1
    return
  }
  if ($Part -eq 'merged') {
    $made = (Defaults 24 '')
    foreach ($t in @(@('TB', @('firstRow', 'leftChars=300 left=720'), @('lastRow', 'left=1500')), @('TT', @('firstRow', 'left=720'), @('lastRow', 'left=1500')), @('TL', @('lastRow', 'left=1500')), @('TH', @('band1Horz', 'leftChars=300 left=720')))) {
      $made += "<w:style w:type=`"table`" w:customStyle=`"1`" w:styleId=`"$($t[0])`"><w:name w:val=`"$($t[0])`"/>"
      foreach ($piece in $t[1..($t.Count - 1)]) { $made += "<w:tblStylePr w:type=`"$($piece[0])`"><w:pPr><w:ind $(Attributes $piece[1])/></w:pPr></w:tblStylePr>" }
      $made += '</w:style>'
    }
    # rows: '/' between rows, ' ' between cells; v = starts a merge down, ^ = goes on with it, . = a plain cell; F = the row names the first row's part
    function Merged([string]$style, [string]$look, [string]$rows, [string]$own = '') {
      $x = "<w:tbl><w:tblPr><w:tblStyle w:val=`"$style`"/><w:tblW w:w=`"5000`" w:type=`"dxa`"/><w:tblLook w:val=`"$look`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2500`"/><w:gridCol w:w=`"2500`"/></w:tblGrid>"
      $r = 0
      foreach ($row in $rows -split '/') {
        $r++; $x += '<w:tr>'; if ($row -cmatch 'F') { $x += '<w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>'; $row = $row.Replace('F', '') }
        $k = 0
        foreach ($cell in $row.Trim() -split ' ') {
          $k++; $merge = switch ($cell) { 'v' { '<w:vMerge w:val="restart"/>' } '^' { '<w:vMerge/>' } }
          $ind = if ($own -and $r -eq 1) { "<w:pPr><w:ind $(Attributes $own)/></w:pPr>" }
          $x += "<w:tc><w:tcPr><w:tcW w:w=`"2500`" w:type=`"dxa`"/>$merge</w:tcPr><w:p>$ind" + $(if ($cell -ne '^') { "<w:r><w:t>r$($r)c$k</w:t></w:r>" }) + '</w:p></w:tc>'
        }
        $x += '</w:tr>'
      }
      $x + '</w:tbl><w:p/>'
    }
    function Tell([string]$title, $doc) { "$title -> " + ((@($doc.Paragraphs) | Where-Object { $_.Range.Text -like 'r*' } | ForEach-Object { $_.Range.Text.Trim([char]13, [char]7) + ' ' + [math]::Round($_.Format.LeftIndent * 20) }) -join '; ') }
    $given = 'TestOutput\package-save\indent-chars-rows-v1.docx'
    if (Test-Path $given) {
      # the check's own file (harness = --paragraph-format), whole and with some of its tables: a last row that is the first on its page gives
      # its part's indents only from the second question on, or after Repaginate
      function Without([int[]]$kept) {
        $file = Join-Path $folder "given-$($script:opened++).docx"; Copy-Item $given $file -Force
        $zip = [IO.Compression.ZipFile]::Open($file, 'Update'); $entry = $zip.GetEntry('word/document.xml')
        $reader = New-Object IO.StreamReader($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose()
        $depth = 0; $start = 0; $index = 0; $out = New-Object Text.StringBuilder; $at = 0
        foreach ($tag in [regex]::Matches($xml, '<w:tbl>|</w:tbl>')) {
          if ($tag.Value -eq '<w:tbl>') { if ($depth++ -eq 0) { $start = $tag.Index } }
          elseif (--$depth -eq 0) { if ($kept -notcontains $index++) { $null = $out.Append($xml.Substring($at, $start - $at)); $at = $tag.Index + 8 } }
        }
        $null = $out.Append($xml.Substring($at)); $xml = $out.ToString()
        $entry.Delete(); $stream = $zip.CreateEntry('word/document.xml').Open(); $bytes = [Text.Encoding]::UTF8.GetBytes($xml); $stream.Write($bytes, 0, $bytes.Length); $stream.Dispose(); $zip.Dispose()
        $word.Documents.Open($file, $false, $true, $false)
      }
      function Lefts($doc) { (@($doc.Paragraphs) | ForEach-Object { if ($_.Range.Text -match 'left (-?\d+) ') { $n = [int]$Matches[1]; $g = [math]::Round($_.Format.LeftIndent * 20); if ($n -eq $g) { "$n" } else { "$n(IS $g, page $($_.Range.Information(3)))" } } }) -join ' ' }
      foreach ($kept in (0..7), (1..7), (, 6)) { $doc = Without $kept; "tables $($kept -join ','): $(Lefts $doc)"; "   once more: $(Lefts $doc)"; $doc.Close(0) }
      $doc = Without (0..7); $doc.Repaginate(); "laid out first: $(Lefts $doc)"; $doc.Close(0)
      return
    }
    # the check's own table, and the same with one thing changed at a time
    $m = '<w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>'; $own = '<w:pPr><w:ind w:left="1440" w:leftChars="0"/></w:pPr>'
    function Row([string]$properties, [string[]]$cells) { "<w:tr>$properties" + (($cells | ForEach-Object { $merge, $ind, $text = $_ -split '\|'; "<w:tc><w:tcPr><w:tcW w:w=`"4000`" w:type=`"dxa`"/>$merge</w:tcPr><w:p>$ind" + $(if ($text) { "<w:r><w:t>$text</w:t></w:r>" }) + '</w:p></w:tc>' }) -join '') + '</w:tr>' }
    function Whole([string]$style, [string[]]$rows) { "<w:tbl><w:tblPr><w:tblStyle w:val=`"$style`"/><w:tblW w:w=`"8000`" w:type=`"dxa`"/><w:tblLook w:val=`"0660`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"4000`"/><w:gridCol w:w=`"4000`"/></w:tblGrid>" + ($rows -join '') + '</w:tbl><w:p/>' }
    $v = '<w:vMerge w:val="restart"/>'; $c = '<w:vMerge/>'; $last = Row '' '||r9c1', '||r9c2'
    $tables = [ordered]@{
      'as the check has it'        = (Row $m "|$own|r1c1", '||'), (Row '' "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
      'no mark'                    = (Row '' "|$own|r1c1", '||'), (Row '' "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
      'no units off in row 2'      = (Row $m "|$own|r1c1", '||'), (Row '' "$v||r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
      'no units off in row 1'      = (Row $m '||r1c1', '||'), (Row '' "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
      'nothing merged'             = (Row $m "|$own|r1c1", '||'), (Row '' "|$own|r2c1", '||r2c2'), (Row '' '||', '||r3c2'), $last
      'text in every cell'         = (Row $m "|$own|r1c1", '||r1c2'), (Row '' "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
      'last row marked'            = (Row $m "|$own|r1c1", '||'), (Row '' "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), (Row '<w:trPr><w:cnfStyle w:val="010000000000"/></w:trPr>' '||r9c1', '||r9c2')
      'before the row was put in'  = (Row $m "$v|$own|r2c1", '||r2c2'), (Row '' "$c||", '||r3c2'), $last
    }
    foreach ($name in $tables.Keys) {
      foreach ($around in '', 'before', 'after', 'both') {
        $table = Whole 'TB' $tables[$name]; $other = Whole 'TC' (Row '' '<w:cnfStyle w:val="001000000000"/>||', '||')
        $doc = Open ($made + '<w:style w:type="table" w:customStyle="1" w:styleId="TC"><w:name w:val="TC"/><w:tblStylePr w:type="firstCol"><w:pPr><w:ind w:leftChars="300" w:left="720"/></w:pPr></w:tblStylePr></w:style>') '' ($(if ($around -in 'before', 'both') { $other }) + $table + $(if ($around -in 'after', 'both') { $other }))
        Tell "$name; other tables: $around" $doc; $doc.Close(0)
      }
    }
    # bands and where their size stands: the style, one it is based on, the default table style, the table itself; rows (0400) and columns (0200)
    function BandSize([string]$row, [string]$column) { '<w:tblPr>' + $(if ($row) { "<w:tblStyleRowBandSize w:val=`"$row`"/>" }) + $(if ($column) { "<w:tblStyleColBandSize w:val=`"$column`"/>" }) + '</w:tblPr>' }
    function Banded([string]$normal, [string]$base, [string]$own) {
      $x = '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>' + $normal + '</w:style>'
      $x += '<w:style w:type="table" w:customStyle="1" w:styleId="TX"><w:name w:val="TX"/><w:basedOn w:val="TableNormal"/>' + $base + '</w:style>'
      $x + "<w:style w:type=`"table`" w:customStyle=`"1`" w:styleId=`"TS`"><w:name w:val=`"TS`"/><w:basedOn w:val=`"TX`"/>$own<w:tblStylePr w:type=`"band1Horz`"><w:pPr><w:ind w:left=`"720`"/></w:pPr></w:tblStylePr><w:tblStylePr w:type=`"band1Vert`"><w:pPr><w:ind w:left=`"500`"/></w:pPr></w:tblStylePr></w:style>"
    }
    foreach ($c in @('no size anywhere', '', '', '', ''), @('row in the style', '', '', (BandSize 1 ''), ''), @('column in the style', '', '', (BandSize '' 1), ''), @('both in the style', '', '', (BandSize 1 1), ''), @('both in the base style', '', (BandSize 1 1), '', ''),
                   @('both in Normal Table', (BandSize 1 1), '', '', ''), @('both 0 over the base''s 1', '', (BandSize 1 1), (BandSize 0 0), ''), @('row 2', '', '', (BandSize 2 2), ''), @('on the table', '', '', '', '<w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>')) {
      foreach ($look in '0400', '0200') {
        $table = (Merged 'TS' $look '. . ./. . ./. . .').Replace('<w:tblW ', $c[4] + '<w:tblW ')
        $doc = Open ((Defaults 24 '') + (Banded $c[1] $c[2] $c[3])) '' $table; Tell "bands: $($c[0]), look $look" $doc; $doc.Close(0)
      }
    }
    foreach ($style in 'TB', 'TT', 'TL') {
      foreach ($rows in '. ./. ./. .', '. ./v ./^ ./. .', 'v ./^ ./. .', '. ./. v/. ^/. .', '. ./v v/^ ^/. .', '. ./v ./^ .', '. ./v ./^ ./. ./. .', 'F. ./v ./^ ./. .', '. ./. ./. ./. .') {
        $doc = Open $made '' (Merged $style '0660' $rows); Tell "$style 0660 $rows" $doc
        $file = Join-Path $folder "merged-$($script:opened++).docx"; $doc.SaveAs2($file, 16); $doc.Close(0)
        $doc = $word.Documents.Open($file, $false, $false, $false); Tell '      saved by Word and opened' $doc; $doc.Close(0)
        $zip = [IO.Compression.ZipFile]::OpenRead($file); $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose(); $zip.Dispose()
        '      ' + (([regex]::Matches($xml, '<w:tr[ >]|<w:cnfStyle w:val="\d+"|<w:vMerge[^>]*>') | ForEach-Object { $_.Value }) -join ' ')
      }
    }
    foreach ($look in '0420', '0020', '0400', '0000') {
      foreach ($rows in '. ./. ./. .', 'F. ./. ./. .') { foreach ($own in '', 'leftChars=0 left=1000') { $doc = Open $made '' (Merged 'TH' $look $rows $own); Tell "TH $look [$own] $rows" $doc; $doc.Close(0) } }
    }
    return
  }
  if ($Part -eq 'order') {
    $made = (Defaults 24 '') + '<w:style w:type="table" w:customStyle="1" w:styleId="T3"><w:name w:val="T3"/><w:pPr><w:ind w:left="3000" w:right="300" w:firstLine="600"/></w:pPr></w:style>'
    foreach ($n in @(@('S3', 'Normal', '', 'left=3000 right=300 firstLine=600'), @('L3', 'S3', '1', ''), @('L3I', 'S3', '1', 'left=2500'), @('L3F', 'S3', '1', 'firstLine=100'), @('LN', 'Normal', '1', ''), @('D', 'LN', '', 'left=2500'), @('DF', 'LN', '', 'firstLine=100'), @('D3', 'L3', '', ''), @('D3I', 'L3', '', 'left=2500'),
        @('LI', 'Normal', '1', 'left=2500'), @('L2', 'LI', '3', ''), @('L0', 'L3', '0', ''))) {
      $list = if ($n[2]) { '<w:numPr><w:numId w:val="{0}"/></w:numPr>' -f $n[2] }
      $ind = if ($n[3]) { "<w:ind $(Attributes $n[3])/>" }
      $made += '<w:style w:type="paragraph" w:customStyle="1" w:styleId="{0}"><w:name w:val="{0}"/><w:basedOn w:val="{1}"/><w:pPr>{2}{3}</w:pPr></w:style>' -f $n[0], $n[1], $list, $ind
    }
    foreach ($c in 'S3', 'L3', 'L3I', 'L3F', 'LN', 'D', 'DF', 'D3', 'D3I', 'LI', 'L2', 'L0') {
      foreach ($rest in '|', '||num=3', '||table=T3') { $doc = Open $made '' (Paragraph "$c$rest"); "{0,-4} {1,-10} {2,-3} -> {3}" -f $c, $rest, $doc.Paragraphs.Item(1).Range.ListFormat.ListString, (Indents $doc.Paragraphs.Item(1)); $doc.Close(0) }
    }
    foreach ($c in '||table=T3', '||num=1 table=T3', '||num=3 table=T3') { $doc = Open $made '' (Paragraph $c); "{0} -> {1}" -f $c, (Indents $doc.Paragraphs.Item(1)); $doc.Close(0) }
    return
  }
  if ($Part -in 'more', 'numbers', 'cells') {
    # each press on the paragraphs from-to (of all in the document, 1 = the first): + - increase / decrease, N B the ribbon's buttons, K Backspace, E Enter
    function Press([string]$acts, [string[]]$cases, [int]$from, [int]$to, [string]$settings = '', [string]$styles = '') {
      $doc = Open $(if ($styles) { $styles } else { (Defaults 24 '') + $named }) $settings (($cases | ForEach-Object { Paragraph $_ }) -join '')
      "{0}  [{1}] {2}-{3} {4}" -f $acts, ($cases -join ' ; '), $from, $to, $settings
      try {
        $range = $doc.Range($doc.Paragraphs.Item($from).Range.Start, $doc.Paragraphs.Item($to).Range.End - 1); $range.Select(); if ($from -eq $to) { $word.Selection.Collapse(1) }
        foreach ($act in $acts.ToCharArray()) {
          switch -CaseSensitive ("$act") {
            '+' { $word.Run('IncreaseIndent') } '-' { $word.Run('DecreaseIndent') } 'N' { $word.Run('FormatNumberDefault') } 'B' { $word.Run('FormatBulletDefault') }
            'K' { $word.Selection.TypeBackspace() } 'E' { $word.Selection.EndKey(5) | Out-Null; $word.Selection.TypeParagraph() }
            'R' { $word.Run('RestartNumbering') } 'C' { $word.Run('ContinueNumbering') }
            '1' { $doc.Paragraphs.Item(1).Range.Select(); $word.Selection.Collapse(1) } '3' { $doc.Paragraphs.Item(3).Range.Select(); $word.Selection.Collapse(1) }
          }
        }
        foreach ($p in $doc.Paragraphs) { "      {0,-3} {1}  {2}" -f $p.Range.ListFormat.ListString, (Indents $p), (Written $p) }
      } catch { "      refused: $($_.Exception.Message)" }
      if ($styles) { return $doc }
      $doc.Close(0)
    }
    if ($Part -eq 'cells') {
      $listed = '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>'
      foreach ($n in @(@('LN', 'Normal', '1', ''), @('LNI', 'Normal', '1', 'left=2500'), @('LC', 'Normal', '2', ''), @('LB', 'SP', '1', ''))) {     # a style with a list, its own w:ind, on a style with an indent
        $listed += "<w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"$($n[0])`"><w:name w:val=`"$($n[0])`"/><w:basedOn w:val=`"$($n[1])`"/><w:pPr><w:numPr><w:numId w:val=`"$($n[2])`"/></w:numPr>$(if ($n[3]) { "<w:ind $(Attributes $n[3])/>" })</w:pPr></w:style>"
      }
      $listed += '<w:style w:type="table" w:customStyle="1" w:styleId="TB"><w:name w:val="TB"/><w:tblStylePr w:type="firstRow"><w:pPr><w:ind w:leftChars="300" w:left="720"/></w:pPr></w:tblStylePr><w:tblStylePr w:type="lastRow"><w:pPr><w:ind w:left="1500"/></w:pPr></w:tblStylePr></w:style>'
      $all = (Defaults 24 '') + $named + $listed
      function Show([string]$title, $doc) { $title; foreach ($p in $doc.Paragraphs) { "      {0,-3} {1}  {2}" -f $p.Range.ListFormat.ListString, (Indents $p), (Written $p) } }
      "`n=== lists on and off at the level's own place"
      foreach ($act in 'N', 'B', 'NN', 'BB') {
        foreach ($c in '|left=360', 'ListParagraph|left=0', 'SL|leftChars=0 left=0', 'SP|left=0', 'SP|left=0 firstLine=0', 'ListParagraph|left=360', 'ListParagraph|', 'SP|left=360 firstLine=0', 'SL|leftChars=0 left=360', '|left=0', '|left=1000 hanging=400', '|left=1000 right=500') {
          $doc = @(Press $act @($c, '|') 1 1 '' $all); $doc[0..($doc.Count - 2)]; $doc[-1].Close(0)
        }
      }
      "`n=== a style's own list over the document default and a table style"
      foreach ($default in '', 'left=1000', 'left=1000 firstLine=200', 'leftChars=300 left=720', 'firstLineChars=200 firstLine=480') {
        $styles = (Defaults 24 $default) + $named + $listed
        $these = 'LN|', 'LNI|', 'LC|', 'LB|', '||num=1', 'LN|left=3000', 'LN||table=TL', 'LN||table=TU', 'LN||table=TF', 'LN||table=TRT', 'LNI||table=TL', 'LB||table=TL', '||num=1 table=TL', '||table=TL', '|'
        foreach ($c in $these) { $doc = Open $styles '' (Paragraph $c); "[{0}] {1,-22} {2}  -> {3}" -f $default, $c, $doc.Paragraphs.Item(1).Range.ListFormat.ListString, (Indents $doc.Paragraphs.Item(1)); $doc.Close(0) }
      }
      # rows of cells; {n} in a cell's text: which one; $cnf: which of row, cell, paragraph name the first row's part
      function Rows([string]$style, [int]$count, [string]$own, [string]$cnf, [string]$look = 'w:val="0060" w:firstRow="1" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"', [string]$inside = '') {
        $x = "<w:tbl><w:tblPr><w:tblStyle w:val=`"$style`"/><w:tblW w:w=`"5000`" w:type=`"dxa`"/><w:tblLook $look/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2500`"/><w:gridCol w:w=`"2500`"/></w:tblGrid>"
        foreach ($r in 1..$count) {
          $c = if ($r -eq 1) { '<w:cnfStyle w:val="100000000000" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0" w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>' }
          $x += '<w:tr>' + $(if ($c -and $cnf -match 'r') { "<w:trPr>$c</w:trPr>" })
          foreach ($k in 1, 2) {
            $ind = if ($own) { "<w:ind $(Attributes $own)/>" }
            $x += '<w:tc><w:tcPr>' + $(if ($c -and $cnf -match 'c') { $c }) + '<w:tcW w:w="2500" w:type="dxa"/></w:tcPr>' + $(if ($k -eq 1 -and $r -eq 1) { $inside }) + '<w:p><w:pPr>' + $(if ($c -and $cnf -match 'p') { $c }) + "$ind</w:pPr><w:r><w:t>r$($r)c$k</w:t></w:r></w:p></w:tc>"
          }
          $x += '</w:tr>'
        }
        $x + '</w:tbl><w:p/>'
      }
      "`n=== the parts of a table style by row, a nested table"
      foreach ($t in 'TR', 'TRT', 'TB') {
        foreach ($act in 'as it is', 'Indent()', 'FirstLineIndent = -30') {
          $doc = Open $all '' (Rows $t 3 '' 'rcp'); foreach ($p in @($doc.Paragraphs)) { if ($p.Range.Text -like 'r*') { if ($act -eq 'Indent()') { $p.Indent() } elseif ($act -ne 'as it is') { $p.Format.FirstLineIndent = -30 } } }
          Show "$t $act" $doc; $doc.Close(0)
        }
        $doc = Open $all '' (Rows $t 2 '' 'rcp' -inside ((Rows 'TF' 2 '' 'rcp') -replace '<w:p/>$', '')); Show "$t with a nested TF" $doc; $doc.Close(0)
        $doc = Open $all '' (Rows 'TF' 2 '' 'rcp' -inside ((Rows $t 2 '' 'rcp') -replace '<w:p/>$', '')); Show "TF with a nested $t" $doc; $doc.Close(0)
      }
      "`n=== which w:cnfStyle Word needs to see that w:leftChars=0 turns the first row's units off"
      foreach ($cnf in '', 'r', 'c', 'p', 'rc', 'rp', 'cp', 'rcp') { $doc = Open $all '' (Rows 'TR' 2 'leftChars=0 left=100' $cnf); "[{0,-3}] {1}" -f $cnf, (Indents $doc.Paragraphs.Item(1)); $doc.Close(0) }
      "`n=== w:cnfStyle after Word's own commands"
      $commands = [ordered]@{
        'nothing' = { }; 'row above' = { $doc.Tables.Item(1).Cell(1, 1).Select(); $word.Selection.InsertRowsAbove(1) }; 'row below' = { $doc.Tables.Item(1).Cell(1, 1).Select(); $word.Selection.InsertRowsBelow(1) }
        'column right' = { $doc.Tables.Item(1).Cell(1, 1).Select(); $word.Selection.InsertColumnsRight() }; 'split 2 x 2' = { $doc.Tables.Item(1).Cell(1, 1).Split(2, 2) }
        'merge across' = { $doc.Tables.Item(1).Cell(1, 1).Merge($doc.Tables.Item(1).Cell(1, 2)) }; 'merge down' = { $doc.Tables.Item(1).Cell(1, 1).Merge($doc.Tables.Item(1).Cell(2, 1)) }
        'Enter' = { $doc.Tables.Item(1).Cell(1, 1).Select(); $word.Selection.Collapse(1); $null = $word.Selection.EndKey(5); $word.Selection.TypeParagraph() }; 'delete row 1' = { $doc.Tables.Item(1).Rows.Item(1).Delete() }
      }
      foreach ($name in $commands.Keys) {
        foreach ($cnf in 'rcp', '') {
          $doc = Open $all '' (Rows 'TR' 3 'leftChars=0 left=100' $cnf)
          try { & $commands[$name] | Out-Null } catch { "refused: $($_.Exception.Message)" }
          "$name [$cnf]"
          $file = Join-Path $folder "cells-$($script:opened++).docx"; $doc.SaveAs2($file, 16); $doc.Close(0)
          $zip = [IO.Compression.ZipFile]::OpenRead($file); $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose(); $zip.Dispose()
          "      " + (([regex]::Matches($xml, '<w:(tr|tc|p)[ >]|<w:cnfStyle w:val="\d+"|<w:ind [^>]*>|<w:t>[^<]*') | ForEach-Object { $_.Value -replace '^<w:cnfStyle w:val=', 'cnf ' -replace '^<w:t>', '' -replace '^<w:', '<' }) -join ' ')
          $doc = $word.Documents.Open($file, $false, $false, $false); "      shown: " + ((@($doc.Paragraphs) | ForEach-Object { $_.Range.Text.Trim([char]13, [char]7) + ' ' + [math]::Round($_.Format.LeftIndent * 20) }) -join '; '); $doc.Close(0)
        }
      }
      return
    }
    if ($Part -eq 'numbers') {
      "`n=== restart and continue"
      $i = '||num=4'; $sub = '||num=4 level=1'; $r = '||num=41'
      foreach ($act in 'R', 'C', 'RC', 'RR') {
        Press $act @($i, $i, '|', $i, $i, '|', '|', $i) 2 2; Press $act @($i, $i, '||num=5', $i, $i) 2 2; Press $act @($i, $i, $r, $i, $i) 2 2
        Press $act @($i, $i, $sub, $sub, $i, $sub) 2 2; Press $act @($i, $sub, '|', $sub, $i, $sub) 2 2; Press $act @($i, '[', $i, '][', $i, ']', $i) 1 1
      }
      Press 'C' @($i, '|', '|', $r, '|', $r, $i) 4 4; Press 'C' @($i, '||num=5', $r, $r) 3 3; Press 'C' @($i, $i, '|', '||num=5', '|', '||num=5') 4 4
      Press 'C' @($i, $sub, '|', '||num=5') 4 4; Press 'C' @($sub, '|', '||num=5 level=1') 3 3; Press 'C' @('||num=4 level=2', '||num=5 level=1') 2 2; Press 'C' @('||num=1', '||num=5') 2 2
      Press 'R' @($i, $i, $i, $i) 2 3; Press 'C' @($i, $r, $r, $r) 2 3
      "`n=== a range that starts with a list item"
      foreach ($act in '+', '-') {
        Press $act @($i, '|left=1000') 1 2; Press $act @($i, '|') 1 2; Press $act @('|left=1000', $i) 1 2; Press $act @($sub, '|left=1000', '|left=300') 1 3; Press $act @($i, $i) 1 2; Press $act @('|', $sub, '|left=1000') 1 3
        Press $act @('||num=1', '|left=1000') 1 2; Press $act @('|left=1000|num=4', '|left=1000') 1 2; Press $act @($i) 1 1; Press $act @($i, $i) 2 2; Press $act @('|left=2000|num=4 level=1', '|') 1 1
      }
      "`n=== List Paragraph in the file"
      $held = (Defaults 24 '') + $named + '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>'
      foreach ($act in 'N', 'B', 'NN') {
        foreach ($c in 'ListParagraph|', 'ListParagraph||num=4', 'ListParagraph|left=1440|num=4', 'ListParagraph|left=1000 hanging=300|num=4', 'ListParagraph|left=1000', 'ListParagraph||num=4 level=1', 'Normal|', 'Normal||num=4') { $doc = @(Press $act @($c, '|') 1 1 '' $held); $doc[0..($doc.Count - 2)]; $doc[-1].Close(0) }
      }
      return
    }
    "`n=== several paragraphs"
    foreach ($act in '+', '-') {
      Press $act @('|', '|left=1000') 1 2; Press $act @('|left=1000', '|') 1 2; Press $act @('|left=1000', '|left=1100') 1 2; Press $act @('|left=720', '|left=1440', '|left=2000') 1 3
      Press $act @('|left=1100', '|left=1000', '|left=1000') 2 3; Press $act @('|left=1000', '|left=1000', '|left=1100') 1 2; Press $act @('|left=900', '|left=1000', '|left=1000') 2 3; Press $act @('|left=1000 hanging=400', '|left=300') 1 2
    }
    "`n=== the paragraphs around, default tab 3000"
    $tab = '<w:defaultTabStop w:val="3000"/>'
    Press '+' @('|left=1200 hanging=400', '|left=100') 2 2 $tab; Press '+' @('|left=1200 firstLine=400', '|left=1250') 2 2 $tab; Press '+' @('|left=100', '|left=1200 hanging=400') 1 1 $tab; Press '+' @('|left=100', '|left=1200 firstLine=400') 1 1 $tab
    Press '+' @('||num=1', '|') 2 2 $tab; Press '+' @('SP|', '|') 2 2 $tab; Press '+' @('|left=700', '|left=100', '|left=500') 2 2 $tab; Press '+' @('|left=1200', '|left=1000 hanging=400') 2 2 $tab; Press '+' @('|left=500|rtl', '|') 2 2 $tab
    Press '+' @('[', '|left=500', '][', '|', ']', '|left=700', '|') 3 3 $tab; Press '+' @('[', '|left=500', '][', '|left=600', '|', ']', '|left=700', '|') 3 3 $tab; Press '+' @('[', '|left=500', '][', '|left=600', ']', '|', '|') 5 5 $tab; Press '+' @('|left=700', '[', '|', '][', '|left=600', ']', '|') 2 2 $tab
    Press '-' @('|left=1200 hanging=400', '|left=2000') 2 2 $tab; Press '-' @('|left=1200 firstLine=400', '|left=2000') 2 2 $tab; Press '-' @('|left=2000', '|left=1200') 1 1 $tab; Press '-' @('||num=1', '|left=2000') 2 2 $tab
    "`n=== lists over several paragraphs, on and off"
    foreach ($act in 'N', 'B') {
      Press $act @('|', '|left=1000') 1 2; Press $act @('|left=1000', '|') 1 2; Press $act @('|left=1000', '|left=1000') 1 2; Press $act @('|left=720', '|left=1440') 1 2; Press $act @('SP|', '|') 1 2
      Press "$($act)3$act" @('|', '|', '|left=1000') 1 1; Press "$($act)3$act" @('|left=1000', '|', '|left=1000') 1 1; Press "$($act)3$act" @('|left=1000', '|', '|') 1 1
      foreach ($c in '|', '|left=1000', '|left=1000 hanging=400', '|firstLine=400', 'SL|', 'SP|') { Press "$act$act" @($c) 1 1 }
    }
    foreach ($c in '||num=1', '|left=1000|num=1', 'SP||num=1', 'SL||num=1', '||num=2', '|right=500|num=1') { Press 'N' @($c) 1 1; Press 'K' @($c) 1 1; Press 'EE' @($c) 1 1 }
    Press 'BN' @('|') 1 1; Press 'NB' @('|left=1000') 1 1; Press 'NKK' @('|') 1 1; Press 'NEE' @('|left=1000') 1 1
    "`n=== the character unit when Normal has another size than the document's default"
    $normal = (Defaults 24 '').Replace('<w:name w:val="Normal"/>', '<w:name w:val="Normal"/>').Replace('<w:qFormat/></w:style>', '<w:qFormat/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>') + $named
    foreach ($c in '|leftChars=300', '|hangingChars=200', '|firstLineChars=200', '|hangingChars=200|size=16', 'S8|leftChars=300', 'S8|hangingChars=200') { $doc = @(Press '' @($c) 1 1 '' $normal); $doc[0..($doc.Count - 2)]; $doc[-1].Close(0) }
    "`n=== List Paragraph: made when missing, and one of the document's own"
    $spaced = (Defaults 24 '').Replace('</w:rPrDefault>', '</w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault>')
    $own = '<w:style w:type="paragraph" w:styleId="Own"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="500"/></w:pPr></w:style>'
    foreach ($styles in ($spaced + $named), ($spaced + $named + $own)) {
      foreach ($press in @('N', '|'), @('N', '|left=1000'), @('NN', '|'), @('NN', '|left=1000'), @('N', 'SP|')) {
        $doc = @(Press $press[0] @($press[1], '|') 1 1 '' $styles); $doc[0..($doc.Count - 2)]; $doc = $doc[-1]
        $file = Join-Path $folder 'styles-word.docx'; $doc.SaveAs2($file, 16); $doc.Close(0)
        $zip = [IO.Compression.ZipFile]::OpenRead($file); $reader = New-Object IO.StreamReader($zip.GetEntry('word/styles.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose(); $zip.Dispose()
        "      styles.xml: " + [regex]::Match($xml, '<w:style [^>]*>\s*<w:name w:val="List Paragraph"/>.*?</w:style>', 'Singleline').Value
      }
    }
    return
  }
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

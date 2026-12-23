# What real Word does with Home > Paragraph's stored forms (NOTES "Character-unit indents", "Lists: restart, continue, set value").
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-home-probe.ps1.
#   indents: w:ind with character-unit attributes (leftChars, rightChars, firstLineChars, hangingChars; startChars, endChars), direct and
#            inherited: the indents Word gives, and the w:pPr Word itself writes when the user changes them.
#   lists  : the numbers Word draws after an item that points at another w:num of the same w:abstractNum with a w:startOverride.
#   commands: Word's own Restart / Continue numbering commands on each form, the nums and numbers after them.
param([ValidateSet('all', 'indents', 'lists', 'commands')][string]$Part = 'all')
$ErrorActionPreference = 'Stop'
$ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function New-Docx([string]$name, [string]$styles, [string]$numbering, [string]$body) {
  $path = Join-Path $folder $name; if (Test-Path $path) { Remove-Item $path }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  $o = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $m = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "$head<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$m.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$m.styles+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$m.numbering+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$m.settings+xml`"/></Types>"
    '_rels/.rels' = "$head<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$o/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "$head<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$o/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$o/numbering`" Target=`"numbering.xml`"/><Relationship Id=`"rId3`" Type=`"$o/settings`" Target=`"settings.xml`"/></Relationships>"
    'word/styles.xml' = "$head<w:styles $ns>$styles</w:styles>"
    'word/numbering.xml' = "$head<w:numbering $ns>$numbering</w:numbering>"
    'word/settings.xml' = "$head<w:settings $ns><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
    'word/document.xml' = "$head<w:document $ns><w:body>$body<w:sectPr><w:pgSz w:w=`"11906`" w:h=`"16838`"/><w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"708`" w:footer=`"708`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"
  }
  foreach ($part in $parts.Keys) {
    $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false)))
    $writer.Write($parts[$part]); $writer.Dispose()
  }
  $zip.Dispose(); $path
}
function Attributes([string]$text) { ($text -split ' ' | Where-Object { $_ } | ForEach-Object { $n, $v = $_ -split '='; "w:$n=`"$v`"" }) -join ' ' }
function Written($paragraph) { [regex]::Match([regex]::Match($paragraph.Range.WordOpenXML, '<w:body>.*?</w:body>', 'Singleline').Value, '<w:pPr>.*?</w:pPr>', 'Singleline').Value }
function Indents($paragraph) {
  $f = $paragraph.Format
  "left $($f.LeftIndent) right $($f.RightIndent) first $($f.FirstLineIndent) pt; units left $($f.CharacterUnitLeftIndent) right $($f.CharacterUnitRightIndent) first $($f.CharacterUnitFirstLineIndent)"
}

$normal = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  "Word $($word.Version) build $($word.Build)"
  if ($Part -in 'all', 'indents') {
    $styles = $normal
    foreach ($s in @(@('SL', 'leftChars=300 left=720'), @('SR', 'rightChars=300 right=720'), @('SF', 'firstLineChars=200 firstLine=480'), @('SH', 'left=480 hangingChars=200 hanging=480'), @('SP', 'left=720 right=720 firstLine=480'))) {
      $styles += "<w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"$($s[0])`"><w:name w:val=`"$($s[0])`"/><w:basedOn w:val=`"Normal`"/><w:pPr><w:ind $(Attributes $s[1])/></w:pPr></w:style>"
    }
    $numbering = ''
    foreach ($a in @(@(1, 'left=720 hanging=360'), @(2, 'leftChars=300 left=1080 hanging=360'))) {
      $numbering += "<w:abstractNum w:abstractNumId=`"$($a[0])`"><w:multiLevelType w:val=`"singleLevel`"/><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%1.`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind $(Attributes $a[1])/></w:pPr></w:lvl></w:abstractNum>"
    }
    $numbering += '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>'
    # name, style, numId, w:ind, what Word then does (L / R / F = LeftIndent / RightIndent / FirstLineIndent in points, + / - = Increase / Decrease Indent, N / B = default number / bullet)
    $cases = @(
      @('left', '', 0, 'leftChars=300 left=720', 'L=100'), @('left-ours-before', '', 0, 'leftChars=300 left=2000', ''), @('left-zero', '', 0, 'leftChars=0 left=2000', ''), @('left-gone', '', 0, 'left=2000', ''),
      @('start', '', 0, 'startChars=300 start=720', 'L=100'), @('start-ours-before', '', 0, 'startChars=300 left=2000', ''), @('start-zero-left', '', 0, 'startChars=0 left=2000', ''),
      @('right', '', 0, 'rightChars=300 right=720', 'R=100'), @('right-ours-before', '', 0, 'rightChars=300 right=2000', ''), @('end-ours-before', '', 0, 'endChars=300 right=2000', ''),
      @('first', '', 0, 'firstLineChars=200 firstLine=480', 'F=30'), @('first-ours-before', '', 0, 'firstLineChars=200 firstLine=600', ''), @('first-then-hanging-before', '', 0, 'firstLineChars=200 hanging=600', ''),
      @('hanging', '', 0, 'left=480 hangingChars=200 hanging=480', 'F=-30'), @('hanging-ours-before', '', 0, 'left=480 hangingChars=200 hanging=600', ''), @('hanging-then-first-before', '', 0, 'left=480 hangingChars=200 firstLine=600', ''),
      @('hanging-left-only', '', 0, 'left=480 hangingChars=200 hanging=480', 'L=100'), @('hanging-left-2000', '', 0, 'left=2000 hangingChars=200 hanging=480', ''), @('hanging-left-2000-zero', '', 0, 'leftChars=0 left=2000 hangingChars=200 hanging=480', ''),
      @('hanging-left-2000-twips', '', 0, 'left=2000 hanging=480', ''), @('hanging-and-left', '', 0, 'leftChars=300 left=1200 hangingChars=200 hanging=480', 'L=100'), @('hanging-no-twips', '', 0, 'left=2000 hangingChars=200', ''),
      @('first-left-only', '', 0, 'leftChars=300 left=720 firstLineChars=200 firstLine=480', 'L=100'), @('all-first-only', '', 0, 'leftChars=300 left=720 rightChars=300 right=720 firstLineChars=200 firstLine=480', 'F=0'),
      @('rtl-left', 'rtl', 0, 'leftChars=300 left=720', 'L=100'), @('rtl-left-ours-before', 'rtl', 0, 'leftChars=300 left=2000', ''), @('rtl-right-ours-before', 'rtl', 0, 'rightChars=300 right=2000', ''), @('rtl-hanging-left', 'rtl', 0, 'left=480 hangingChars=200 hanging=480', 'L=100'),
      @('style-left', 'SL', 0, '', 'L=100'), @('style-left-direct', 'SL', 0, 'left=2000', ''), @('style-left-zero', 'SL', 0, 'leftChars=0 left=2000', ''), @('style-left-startzero', 'SL', 0, 'startChars=0 left=2000', ''),
      @('style-right', 'SR', 0, '', 'R=100'), @('style-right-direct', 'SR', 0, 'right=2000', ''), @('style-right-zero', 'SR', 0, 'rightChars=0 right=2000', ''),
      @('style-first', 'SF', 0, '', 'F=30'), @('style-first-direct', 'SF', 0, 'firstLine=600', ''), @('style-first-zero', 'SF', 0, 'firstLineChars=0 firstLine=600', ''), @('style-first-to-hanging', 'SF', 0, 'left=600 hanging=600', 'F=-30'),
      @('style-first-to-hanging-fzero', 'SF', 0, 'left=600 firstLineChars=0 hanging=600', ''), @('style-first-to-hanging-hzero', 'SF', 0, 'left=600 hangingChars=0 hanging=600', ''), @('style-first-none', 'SF', 0, '', 'F=0'), @('style-first-none-zero', 'SF', 0, 'firstLineChars=0 firstLine=0', ''), @('style-first-none-plain', 'SF', 0, 'firstLine=0', ''),
      @('style-hanging', 'SH', 0, '', 'F=-30'), @('style-hanging-left', 'SH', 0, '', 'L=100'), @('style-hanging-left-direct', 'SH', 0, 'left=2000', ''), @('style-hanging-left-zero', 'SH', 0, 'left=2000 hangingChars=0', ''), @('style-hanging-left-zero-twips', 'SH', 0, 'left=2000 hangingChars=0 hanging=480', ''),
      @('style-hanging-to-first', 'SH', 0, 'firstLine=600', 'F=30'), @('style-hanging-to-first-hzero', 'SH', 0, 'hangingChars=0 firstLine=600', ''), @('style-hanging-to-first-fzero', 'SH', 0, 'firstLineChars=0 firstLine=600', ''),
      @('increase', '', 0, 'leftChars=300 left=720', '+'), @('decrease', '', 0, 'leftChars=300 left=720', '-'), @('increase-hanging', '', 0, 'left=480 hangingChars=200 hanging=480', '+'), @('style-increase', 'SL', 0, '', '+'), @('style-decrease', 'SL', 0, '', '-'), @('increase-plain', '', 0, 'left=1000', '+'),
      @('number-put-on', '', 0, 'leftChars=300 left=720 firstLineChars=200 firstLine=480', 'N'), @('bullet-put-on', '', 0, 'leftChars=300 left=720', 'B'), @('style-number-put-on', 'SL', 0, '', 'N'),
      @('list', '', 1, '', ''), @('list-chars-left', '', 1, 'leftChars=300', ''), @('list-style-left', 'SL', 1, '', ''), @('list-style-first', 'SF', 1, '', ''), @('list-style-left-zero', 'SL', 1, 'leftChars=0', ''), @('list-style-first-zero', 'SF', 1, 'hangingChars=0', ''), @('list-level-chars', '', 2, '', 'L=100'), @('list-level-chars-direct', '', 2, 'left=2000', ''), @('list-level-chars-zero', '', 2, 'leftChars=0 left=2000', '')
    )
    $body = ''
    foreach ($c in $cases) {
      $p = ''
      if ($c[1] -and $c[1] -ne 'rtl') { $p += "<w:pStyle w:val=`"$($c[1])`"/>" }
      if ($c[2]) { $p += "<w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$($c[2])`"/></w:numPr>" }
      if ($c[1] -eq 'rtl') { $p += '<w:bidi/>' }
      if ($c[3]) { $p += "<w:ind $(Attributes $c[3])/>" }
      $body += "<w:p>$(if ($p) { "<w:pPr>$p</w:pPr>" })<w:r><w:t>$($c[0])</w:t></w:r></w:p>"
    }
    $doc = $word.Documents.Open((New-Docx 'indents.docx' $styles $numbering $body), $false, $false, $false)
    "`n=== indents (as opened)"
    for ($i = 0; $i -lt $cases.Count; $i++) { "{0,-32} {1,-4} [{2}] -> {3}" -f $cases[$i][0], $cases[$i][1], $cases[$i][3], (Indents $doc.Paragraphs.Item($i + 1)) }
    "`n=== what Word writes when the user changes one"
    for ($i = 0; $i -lt $cases.Count; $i++) {
      $act = $cases[$i][4]; if (-not $act) { continue }
      $p = $doc.Paragraphs.Item($i + 1)
      switch -Regex ($act) {
        '^L=' { $p.Format.LeftIndent = [single]$act.Substring(2) }
        '^R=' { $p.Format.RightIndent = [single]$act.Substring(2) }
        '^F=' { $p.Format.FirstLineIndent = [single]$act.Substring(2) }
        '^\+$' { $p.Indent() }
        '^-$' { $p.Outdent() }
        '^N$' { $p.Range.ListFormat.ApplyNumberDefault() }
        '^B$' { $p.Range.ListFormat.ApplyBulletDefault() }
      }
      "{0,-22} {1,-4} [{2}] {3} -> {4}`n      {5}" -f $cases[$i][0], $cases[$i][1], $cases[$i][3], $act, (Indents $p), (Written $p)
    }
    $doc.Close(0)
  }
  if ($Part -ne 'indents') {
    $levels = ''
    foreach ($l in 0, 1, 2) { $levels += "<w:lvl w:ilvl=`"$l`"><w:start w:val=`"1`"/><w:numFmt w:val=`"$(@('decimal', 'lowerLetter', 'lowerRoman')[$l])`"/><w:lvlText w:val=`"%$($l + 1).`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind w:left=`"$(720 * ($l + 1))`" w:hanging=`"360`"/></w:pPr></w:lvl>" }
    $numbering = ''
    foreach ($a in 1..9) { $numbering += "<w:abstractNum w:abstractNumId=`"$a`"><w:nsid w:val=`"1A2B3C0$a`"/><w:multiLevelType w:val=`"hybridMultilevel`"/><w:tmpl w:val=`"5D6E7F0$a`"/>$levels</w:abstractNum>" }
    foreach ($a in 1..9) { $numbering += "<w:num w:numId=`"$a`"><w:abstractNumId w:val=`"$a`"/></w:num>" }
    # nums that restart: id = 10 * abstract + n
    function Restart([int]$id, [int]$abstract, [string]$starts) { "<w:num w:numId=`"$id`"><w:abstractNumId w:val=`"$abstract`"/>" + (($starts -split ',' | ForEach-Object { $l, $v = $_ -split ':'; "<w:lvlOverride w:ilvl=`"$l`"><w:startOverride w:val=`"$v`"/></w:lvlOverride>" }) -join '') + '</w:num>' }
    $numbering += (Restart 11 1 '0:1') + (Restart 21 2 '0:5') + (Restart 31 3 '0:1') + (Restart 41 4 '0:1,1:1') + (Restart 51 5 '1:1') + (Restart 61 6 '0:1,1:1') + (Restart 71 7 '0:1') + (Restart 72 7 '0:1') + (Restart 81 8 '0:1')
    if ($Part -eq 'commands') {
      # num 1 and 2: two lists; 11 / 12: num 1's list restarted at 1 / 5 at level 0; 13: at level 1
      $word.ListCommands($true)
      $table = $word.ActiveDocument.Content.Text
      "`n=== Word's commands about lists"
      ([regex]::Matches($table, '[A-Za-z]*(?:Number|Restart|Continu|List)[A-Za-z]*') | ForEach-Object Value | Sort-Object -Unique) -join ' '
      $word.ActiveDocument.Close(0)
      $numbering += (Restart 12 1 '0:5') + (Restart 13 1 '0:1,1:1')
      $cases = @(
        @('plain item', 4, '1/0 1/0 1/0 1/0 1/0 1/0'), @('restarted, the rest on the old num', 4, '1/0 1/0 1/0 11/0 1/0 1/0'), @('restarted, the rest on the new num', 4, '1/0 1/0 1/0 11/0 11/0 11/0'),
        @('follower of a restarted item on the new num', 5, '1/0 1/0 1/0 11/0 11/0 11/0'), @('first of another list after text', 4, '1/0 1/0 - 2/0 2/0 2/0'), @('second of another list after text', 5, '1/0 1/0 - 2/0 2/0 2/0'),
        @('first of another list right after', 3, '1/0 1/0 2/0 2/0 2/0'), @('sub-item in the middle', 4, '1/0 1/1 1/1 1/1 1/1 1/0 1/1'), @('restarted sub-item, the rest on the old num', 4, '1/0 1/1 1/1 13/1 1/1 1/0 1/1'),
        @('first sub-item of another list', 5, '1/0 1/1 1/1 - 2/1 2/1 2/0'), @('restarted twice', 5, '1/0 1/0 12/0 1/0 11/0 1/0'), @('nothing above', 2, '- 1/0 1/0 1/0'), @('restart right after a restart', 4, '1/0 1/0 11/0 1/0 1/0')
      )
      foreach ($command in 'before', 'NumberingRestart', 'NumberingContinue', 'RestartNumbering', 'ContinueNumbering', 'FormatNumberingRestart', 'FormatNumberingContinue') {
        "`n=== $command"
        $said = $false
        foreach ($c in $cases) {
          $body = ''
          foreach ($item in $c[2] -split ' ') {
            if ($item -eq '-') { $body += '<w:p><w:r><w:t>plain</w:t></w:r></w:p>'; continue }
            $num, $level = $item -split '/'
            $body += "<w:p><w:pPr><w:numPr><w:ilvl w:val=`"$level`"/><w:numId w:val=`"$num`"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>"
          }
          $doc = $word.Documents.Open((New-Docx 'command.docx' $normal $numbering $body), $false, $false, $false)
          if ($command -ne 'before') {
            $doc.Paragraphs.Item($c[1]).Range.Select(); $word.Selection.Collapse(1)
            $ok = $false
            foreach ($try in { $word.Run($command) }, { $word.CommandBars.ExecuteMso($command) }) { if (-not $ok) { try { $null = & $try; $ok = $true } catch { if (-not $said) { "refused: $($_.Exception.Message)" } } } }
            if (-not $ok) { $said = $true; $doc.Close(0); break }
          }
          $shown = foreach ($p in $doc.Paragraphs) { $w = Written $p; $n = [regex]::Match($w, 'numId w:val="(\d+)"').Groups[1].Value; if ($n) { "$($p.Range.ListFormat.ListString)[$n]" } else { '-' } }
          "{0,-46} item {1}: {2}" -f $c[0], $c[1], ($shown -join '  ')
          $doc.Undo(1) | Out-Null; $doc.Close(0)
        }
      }
      return
    }
    # each: what it asks, then numId/level of every item ('-' = a plain paragraph)
    $lists = @(
      @('restart one item, the rest keep the old num', '1/0 1/0 1/0 11/0 1/0 1/0'), @('set value 5, the rest keep the old num', '2/0 2/0 21/0 2/0 2/0'),
      @('restart, the rest take the new num', '3/0 3/0 31/0 31/0 31/0 3/0'), @('restart above sub-items (overrides 0 and 1)', '4/0 4/1 4/1 41/0 4/1 4/0 4/1'),
      @('restart a sub-item, override of its level alone', '5/0 5/1 5/1 51/1 5/1 5/0 5/1'), @('restart a sub-item, overrides 0 and 1', '6/0 6/1 6/1 61/1 6/1 6/0 6/1'),
      @('two restarts', '7/0 7/0 71/0 7/0 72/0 7/0'), @('plain paragraphs between, then the restarted num again', '8/0 8/0 - 81/0 8/0 - 81/0 8/0'), @('no restart', '9/0 9/0 - 9/0')
    )
    $body = ''
    foreach ($l in $lists) {
      foreach ($item in $l[1] -split ' ') {
        if ($item -eq '-') { $body += '<w:p><w:r><w:t>plain</w:t></w:r></w:p>'; continue }
        $num, $level = $item -split '/'
        $body += "<w:p><w:pPr><w:numPr><w:ilvl w:val=`"$level`"/><w:numId w:val=`"$num`"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>"
      }
    }
    $doc = $word.Documents.Open((New-Docx 'lists.docx' $normal $numbering $body), $false, $false, $false)
    "`n=== lists: numbers Word draws"
    $at = 1
    foreach ($l in $lists) {
      $shown = foreach ($item in $l[1] -split ' ') { "$item=$($doc.Paragraphs.Item($at++).Range.ListFormat.ListString)" }
      "{0,-58} {1}" -f $l[0], ($shown -join '  ')
    }
    $doc.Close(0)
    # Word's own Restart at 1 / Continue numbering / Set Numbering Value (COM: ApplyListTemplate, the list template of the paragraph)
    "`n=== what Word writes for a restart in the middle, and for continuing again"
    $body = (1..6 | ForEach-Object { "<w:p><w:pPr><w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"1`"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>" }) -join ''
    foreach ($applyTo in 1, 2) {      # wdListApplyToThisPointForward, wdListApplyToSelection
      $doc = $word.Documents.Open((New-Docx "restart-$applyTo.docx" $normal $numbering $body), $false, $false, $false)
      foreach ($continue in $false, $true) {
        $range = $doc.Paragraphs.Item(4).Range
        $range.Select()
        $template = $range.ListFormat.ListTemplate
        try { $word.Selection.Range.ListFormat.ApplyListTemplate($template, $continue, $applyTo) } catch { "refused: $($_.Exception.Message)" }
        $shown = foreach ($n in 1..6) { $p = $doc.Paragraphs.Item($n); "$($p.Range.ListFormat.ListString) num $([regex]::Match((Written $p), 'numId w:val="(\d+)"').Groups[1].Value)" }
        "applyTo $applyTo continue ${continue}: $($shown -join ' | ')"
      }
      $saved = Join-Path $folder "restart-$applyTo-word.docx"; $doc.SaveAs2($saved, 16); $doc.Close(0)
      $zip = [IO.Compression.ZipFile]::OpenRead($saved)
      $reader = New-Object IO.StreamReader($zip.GetEntry('word/numbering.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose(); $zip.Dispose()
      ([regex]::Matches($xml, '<w:num w:numId="(\d+)".*?</w:num>', 'Singleline') | Where-Object { $_.Value -match 'lvlOverride' -and [int]$_.Groups[1].Value -notin 11, 21, 31, 41, 51, 61, 71, 72, 81 } | ForEach-Object Value) -join "`n"
    }
  }
} finally { $word.Quit(0) }

# Which of the two sets of letters (Latin, right-to-left) Word takes from pasted HTML: the font, bold, italic, size; both said and different, both the same, one of them alone; from the style sheet and on the run;
# Hebrew, Latin and mixed text in paragraphs of both directions; pasted as Ctrl+V does and with Keep Source Formatting (the API, not a real key press). The fonts both installed, and the right-to-left one not.
#   scripts/ask-word.sh scripts/word-pasted-letters-probe.ps1 --limit 6
# A line: the case, then for each text what Word has for Latin / for right-to-left letters.
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
function Set-Html([string]$html) {      # CF_HTML, its offsets in bytes of UTF-8
  $utf8 = New-Object Text.UTF8Encoding $false
  $before = "<html>`r`n<body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body>`r`n</html>"
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
  $start = ($head -f 0, 0, 0, 0).Length; $from = $start + $before.Length; $to = $from + $utf8.GetByteCount($html)
  $bytes = $utf8.GetBytes(($head -f $start, ($to + $after.Length), $from, $to) + $before + $html + $after)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, $bytes)))
  [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
$installed = (New-Object Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }
"fonts here: $(('Arial', 'Georgia', 'Times New Roman', 'David', 'Miriam', 'Calibri', 'Aptos' | ForEach-Object { "$_ $($installed -contains $_)" }) -join ', ')"
$he = [string][char]0x05D0 + [char]0x05D1
$base = 'p.MsoNormal, li.MsoNormal {margin:0pt;font-family:"Times New Roman";font-size:10pt;font-weight:normal;font-style:normal;}'
$sets = [ordered]@{
  'both, other'         = 'font-family:"Georgia";mso-bidi-font-family:"Arial";font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:normal;mso-bidi-font-style:italic;'
  'both, other, ascii names' = 'font-family:"Arial";mso-ascii-font-family:"Georgia";mso-hansi-font-family:"Georgia";mso-bidi-font-family:"Arial";font-size:17pt;mso-ansi-font-size:14pt;font-weight:normal;mso-ansi-font-weight:bold;font-style:italic;mso-ansi-font-style:normal;'
  'both, the right-to-left font not here' = 'font-family:"Georgia";mso-bidi-font-family:"David";'
  'the Latin font not here' = 'font-family:"No Such Font";mso-bidi-font-family:"Arial";'
  'the same, said once' = 'font-family:"Georgia";font-size:14pt;font-weight:bold;font-style:italic;'
  'the same, said once, not here' = 'font-family:"David";'
  'the same, said twice' = 'font-family:"Georgia";mso-bidi-font-family:"Georgia";font-size:14pt;mso-bidi-font-size:14pt;font-weight:bold;mso-bidi-font-weight:bold;font-style:italic;mso-bidi-font-style:italic;'
  'the same, by all four names' = 'font-family:"Georgia";mso-ascii-font-family:"Georgia";mso-hansi-font-family:"Georgia";mso-bidi-font-family:"Georgia";'
  'the same, by all four names, not here' = 'font-family:"David";mso-ascii-font-family:"David";mso-hansi-font-family:"David";mso-bidi-font-family:"David";'
  'right-to-left alone' = 'mso-bidi-font-family:"Arial";mso-bidi-font-size:17pt;mso-bidi-font-weight:bold;mso-bidi-font-style:italic;'
  'Latin names alone' = 'mso-ascii-font-family:"Georgia";mso-hansi-font-family:"Georgia";mso-ansi-font-size:14pt;mso-ansi-font-weight:bold;mso-ansi-font-style:italic;'
}
$texts = [ordered]@{ 'Latin' = '<p class="{0}" dir="ltr">{1}ab{2}</p>'; 'Hebrew rtl' = '<p class="{0}" dir="rtl">{1}' + $he + '{2}</p>'; 'Hebrew ltr' = '<p class="{0}" dir="ltr">{3}' + $he + '</span></p>'; 'mixed rtl' = '<p class="{0}" dir="rtl">{1}' + $he + ' ab{2}</p>' }
$sheet = $base; $body = ''; $cases = @(); $n = 0
foreach ($where in 'style', 'run') { foreach ($set in $sets.Keys) {
  $n++; $css = $sets[$set]
  if ($where -eq 'style') { $sheet += "`np.S$n, li.S$n {mso-style-name:`"Own $n`";margin:0pt;$css}" }
  $class = if ($where -eq 'style') { "S$n" } else { 'MsoNormal' }; $said = [Net.WebUtility]::HtmlEncode($css)
  $open = if ($where -eq 'style') { '' } else { "<span style=`"$said`">" }; $close = if ($where -eq 'style') { '' } else { '</span>' }
  $turned = if ($where -eq 'style') { '<span dir="rtl">' } else { "<span dir=`"rtl`" style=`"$said`">" }
  foreach ($text in $texts.Keys) { $body += $texts[$text] -f $class, $open, $close, $turned; $cases += [pscustomobject]@{ Where = $where; Set = $set; Text = $text } } } }
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
try {
  "Word $($word.Build)"
  foreach ($id in 1033, 1037) { "language $id enabled for editing: $($word.LanguageSettings.LanguagePreferredForEditing($id))" }
  foreach ($way in 'Ctrl+V', 'Keep Source Formatting') {
    $new = $word.Documents.Add(); $new.Activate(); Set-Html "<html><head><style><!-- $sheet --></style></head><body>$body</body></html>"
    if ($way -eq 'Ctrl+V') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
    "== $way : $($new.Paragraphs.Count) paragraphs of $($cases.Count)"
    $i = 0; $line = ''
    foreach ($p in $new.Paragraphs) { if ($i -ge $cases.Count) { break }
      $case = $cases[$i]; $range = $p.Range; [void]$range.MoveEnd(1, -1); $f = $range.Font
      if ($i % $texts.Count -eq 0) { "$($case.Where), $($case.Set)" }
      "    $($case.Text.PadRight(10)) $($f.NameAscii) / $($f.NameBi) (shown $($f.Name)), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi), italic $($f.Italic) / $($f.ItalicBi)"
      $i++ }
    $new.Close(0)
  }
  # the yardstick: Word's OWN copy of Hebrew and Latin text in a style and with letters of their own, the right-to-left font here and not here; pasted as it is, from its HTML alone, and what that HTML says
  foreach ($bi in 'Times New Roman', 'David') {
    $from = $word.Documents.Add(); $style = $from.Styles.Add('Mine', 1); $style.Font.NameAscii = 'Georgia'; $style.Font.NameOther = 'Georgia'; $style.Font.NameBi = $bi; $style.Font.Size = 14; $style.Font.SizeBi = 17; $style.Font.Bold = 1; $style.Font.BoldBi = 0
    $from.Content.Text = "$he`rab`r$he`rab"
    foreach ($n in 1, 2) { $from.Paragraphs.Item($n).Style = $style }
    foreach ($n in 3, 4) { $f = $from.Paragraphs.Item($n).Range.Font; $f.NameAscii = 'Georgia'; $f.NameOther = 'Georgia'; $f.NameBi = $bi; $f.Size = 14; $f.SizeBi = 17; $f.Bold = 1; $f.BoldBi = 0 }
    foreach ($n in 1, 3) { $from.Paragraphs.Item($n).ReadingOrder = 0; $from.Paragraphs.Item($n).Range.Select(); $word.Selection.RtlRun() }
    function Say($what, $doc) { "  $what"; foreach ($p in $doc.Paragraphs) { $r = $p.Range; [void]$r.MoveEnd(1, -1); if ($r.Text) { $f = $r.Font; "    $(if ($r.Text -eq $he) { 'Hebrew' } else { 'Latin ' }) $($p.Style.NameLocal): $($f.NameAscii) / $($f.NameBi) (shown $($f.Name)), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi)" } } }
    "== Word's own copy, the right-to-left font $bi"; Say 'the document' $from
    $from.Content.Copy()
    $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
    foreach ($how in 'Ctrl+V', 'Keep Source Formatting', 'its HTML alone') {
      $from.Activate(); $from.Content.Copy(); $new = $word.Documents.Add(); $new.Activate()
      if ($how -eq 'Ctrl+V') { $word.Selection.Paste() } elseif ($how -eq 'its HTML alone') { $word.Selection.PasteSpecial([ref]0, [ref]$false, [ref]0, [ref]$false, [ref]10) } else { $word.Selection.PasteAndFormat(16) }
      Say $how $new; $new.Close(0) }
    if ($html -match '(?s)p\.Mine.*?\}') { '  its rule: ' + ($matches[0] -replace '\s+', ' ') }
    '  its text: ' + ($html.Substring($html.IndexOf('<!--StartFragment-->')) -replace '\s+', ' ')
    $from.Close(0)
  }
} finally { $word.Quit(0) }

# Whether Word reads a style sheet that stands INSIDE the fragment, where Chromium puts all of what a page writes: headings, a title, a style of the document's own, a list item, a table style; pasted as Ctrl+V does and with Keep Source Formatting (the API).
#   scripts/ask-word.sh scripts/word-copied-sheet-probe.ps1 --limit 6
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
function Find([string]$name) { (Get-ChildItem -Recurse -Filter $name | Select-Object -First 1).FullName }
function Set-Html([string]$html) {      # CF_HTML, its offsets in bytes of UTF-8
  $utf8 = New-Object Text.UTF8Encoding $false
  $before = "<html>`r`n<body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body>`r`n</html>"
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
  $start = ($head -f 0, 0, 0, 0).Length; $from = $start + $before.Length; $to = $from + $utf8.GetByteCount($html)
  $bytes = $utf8.GetBytes(($head -f $start, ($to + $after.Length), $from, $to) + $before + $html + $after)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, $bytes)))
  [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
function Show($what, $p) { $f = $p.Range.Font; $x = $p.Range.WordOpenXML; $b = $x.IndexOf('<w:body>'); $e = $x.IndexOf('</w:p>', $b)
  "$what :: $($p.Style.NameLocal) $($f.Name) $($f.Size) bold $($f.Bold) / $($f.BoldBi) before $($p.SpaceBefore) after $($p.SpaceAfter) line $($p.LineSpacing) :: $(($x.Substring($b + 8, $e - $b - 8)) -replace ' w:rsid\w*="\w*"| w14:\w+="\w*"')" }
$he = [string][char]0x05D0 + [char]0x05D1; $name = [string][char]0x05E2 + [char]0x05E0 + [char]0x05D9 + ' ' + [char]0x05D1
$css = @"
p.MsoNormal, li.MsoNormal, div.MsoNormal {mso-style-unhide:no;mso-style-qformat:yes;mso-style-parent:"";margin:0pt;margin-bottom:3pt;line-height:110%;font-size:13.0pt;font-family:"Georgia",serif;mso-bidi-font-family:"David"}
h1 {mso-style-priority:9;mso-style-qformat:yes;mso-style-next:Normal;margin-top:30pt;margin-right:0pt;margin-bottom:6pt;margin-left:10pt;line-height:125%;mso-outline-level:1;font-size:21pt;mso-bidi-font-size:25pt;font-family:"Arial Black";mso-bidi-font-family:"David";color:#C00000;font-weight:normal;mso-bidi-font-weight:bold}
p.MsoTitle, li.MsoTitle, div.MsoTitle {mso-style-qformat:yes;margin:0pt;font-size:33pt;font-family:"Arial Black"}
p.Mine, li.Mine, div.Mine {mso-style-name:"My own";mso-style-qformat:yes;margin:0pt;margin-bottom:5pt;text-align:center;font-size:17pt;mso-bidi-font-size:19pt;font-family:"Arial Black";mso-bidi-font-family:"David";color:#0000C0}
p.S2, li.S2, div.S2 {mso-style-name:"$name";margin:0pt;font-size:9pt;font-family:"Arial";font-weight:bold}
table.T1 {mso-style-name:"Table Grid";border:solid windowtext 1.0pt;mso-border-insideh:.5pt solid windowtext;mso-border-insidev:.5pt solid windowtext}
"@
$content = "<h1 dir=`"ltr`">ab</h1><h1 dir=`"ltr`" style=`"margin-left:0pt;line-height:100%`">own none</h1><h1 dir=`"ltr`"><span style=`"font-weight:bold`">bold</span></h1><p class=`"MsoTitle`">title</p><p class=`"Mine`" dir=`"ltr`">mine</p><p class=`"Mine`" dir=`"rtl`">$he</p><p class=`"S2`">hebrew name</p><ul><li class=`"Mine`" style=`"mso-text-indent-alt:-25pt`">item</li></ul><p class=`"MsoNormal`">plain</p><p class=`"MsoNormal`" style=`"margin-bottom:8pt;margin-left:36pt;line-height:150%`">own</p><table class=`"T1`" style=`"border-collapse:collapse`"><tr><td style=`"width:50pt;border:solid windowtext 1pt`"><p class=`"MsoNormal`">cell</p></td></tr></table><p class=`"MsoNormal`">end</p>"
try {
  foreach ($way in 'Paste', 'keep') { foreach ($where in 'whole page inside', 'style first in the fragment') {
      $new = $word.Documents.Add(); $new.Activate()
      Set-Html $(if ($where -eq 'whole page inside') { "<html><head><style><!-- $css --></style></head><body><!--StartFragment-->$content<!--EndFragment--></body></html>" } else { "<style><!-- $css --></style>$content" })
      if ($way -eq 'Paste') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
      "== $way, $where"; foreach ($p in $new.Paragraphs) { $f = $p.Range.Font; "$($p.Range.Text.Trim()) :: $($p.Style.NameLocal) $($f.Name) / $($f.NameBi) $($f.Size) / $($f.SizeBi) bold $($f.Bold) / $($f.BoldBi) colour $($f.Color) align $($p.Alignment) order $($p.ReadingOrder) left $($p.LeftIndent) first $($p.FirstLineIndent) before $($p.SpaceBefore) after $($p.SpaceAfter) line $($p.LineSpacing)" }
      if ($new.Tables.Count) { "table style $($new.Tables.Item(1).Style.NameLocal)" }
      foreach ($n in 'My own', $name) { try { $s = $new.Styles.Item($n); "style $n : $($s.Font.Name) $($s.Font.Size) after $($s.ParagraphFormat.SpaceAfter) align $($s.ParagraphFormat.Alignment)" } catch { "no style $n" } }
      $new.Close(0) } }
  '== a table style: what its rule must say for the letters of the cells'
  $base = 'p.MsoNormal, li.MsoNormal {margin:0pt;margin-bottom:3pt;line-height:110%;font-size:13.0pt;font-family:"Georgia",serif;mso-bidi-font-family:"David"}'
  $rules = [ordered]@{
    'no rule' = ''
    'name alone' = 'table.T1 {mso-style-name:"Table Grid"}'
    'letters, margins' = 'table.T1 {mso-style-name:"Table Grid";mso-para-margin:0pt;mso-para-margin-bottom:3pt;line-height:110%;font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}'
    'own style' = 'table.T1 {mso-style-name:"My grid";border:solid windowtext 1.0pt;mso-border-insideh:.5pt solid windowtext;mso-border-insidev:.5pt solid windowtext;mso-para-margin:0pt;font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}' }
  foreach ($k in $rules.Keys) {
    $new = $word.Documents.Add(); $new.Activate()
    Set-Html "<html><head><style><!-- $base $($rules[$k]) --></style></head><body><table class=`"T1`" style=`"border-collapse:collapse`"><tr><td style=`"width:50pt;border:solid windowtext 1pt`"><p class=`"MsoNormal`" style=`"margin-top:0pt;margin-bottom:0pt;line-height:100%`">cell</p></td><td style=`"width:50pt;border:solid windowtext 1pt`"><p class=`"MsoNormal`">two</p></td></tr></table><p class=`"MsoNormal`">end</p></body></html>"
    $word.Selection.Paste()
    "$k : table style $($new.Tables.Item(1).Style.NameLocal)"; foreach ($n in 1, 2) { $p = $new.Tables.Item(1).Cell(1, $n).Range.Paragraphs.Item(1); $f = $p.Range.Font; "  $($p.Style.NameLocal) $($f.Name) / $($f.NameBi) $($f.Size) / $($f.SizeBi) before $($p.SpaceBefore) after $($p.SpaceAfter) line $($p.LineSpacing)" }
    $new.Close(0) }
  '== a style with a level of its own, a heading of no built-in name: Word writes'
  $d = $word.Documents.Add(); $mine = $d.Styles.Add('Chapter', 1); $mine.ParagraphFormat.OutlineLevel = 1; $mine.Font.Size = 20; $d.Range().Text = "ab`rcd"; $d.Paragraphs.Item(1).Style = $mine; $d.Range().Copy()
  $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
  ($html.Substring($html.IndexOf('<!--StartFragment-->')) -replace '\s+', ' '); if ($html -match '(?s)p\.Chapter.*?\}') { $matches[0] -replace '\s+', ' ' }
  $d.Close(0)
} finally { $word.Quit(0) }

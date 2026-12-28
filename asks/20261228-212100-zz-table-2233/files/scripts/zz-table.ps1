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
$base = 'p.MsoNormal, li.MsoNormal {margin:0pt;margin-bottom:3pt;line-height:110%;font-size:13.0pt;font-family:"Georgia",serif;mso-bidi-font-family:"David"}'
$rules = [ordered]@{
  'no rule' = ''
  'name alone' = 'table.T1 {mso-style-name:"Table Grid"}'
  'letters' = 'table.T1 {mso-style-name:"Table Grid";font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}'
  'letters, margins' = 'table.T1 {mso-style-name:"Table Grid";mso-para-margin:0pt;mso-para-margin-bottom:3pt;line-height:110%;font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}'
  'class MsoTableGrid, no rule' = ''
  'class MsoTableGrid, letters, margins' = 'table.MsoTableGrid {mso-style-name:"Table Grid";mso-para-margin:0pt;mso-para-margin-bottom:3pt;line-height:110%;font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}'
  'own style' = 'table.T1 {mso-style-name:"My grid";border:solid windowtext 1.0pt;mso-border-insideh:.5pt solid windowtext;mso-border-insidev:.5pt solid windowtext;mso-para-margin:0pt;font-size:13pt;font-family:"Georgia";mso-bidi-font-family:"David"}' }
try {
  foreach ($way in 'Paste', 'keep') { foreach ($k in $rules.Keys) { $class = if ($k -match 'MsoTableGrid') { 'MsoTableGrid' } else { 'T1' }
      $new = $word.Documents.Add(); $new.Activate()
      Set-Html "<html><head><style><!-- $base $($rules[$k]) --></style></head><body><table class=`"$class`" style=`"border-collapse:collapse`"><tr><td style=`"width:50pt;border:solid windowtext 1pt`"><p class=`"MsoNormal`" style=`"margin-top:0pt;margin-bottom:0pt;line-height:100%`">cell</p></td><td style=`"width:50pt;border:solid windowtext 1pt`"><p class=`"MsoNormal`">two</p></td></tr></table></body></html>"
      if ($way -eq 'Paste') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
      "== $way, $k : table style $($new.Tables.Item(1).Style.NameLocal)"; foreach ($n in 1, 2) { $p = $new.Tables.Item(1).Cell(1, $n).Range.Paragraphs.Item(1); $f = $p.Range.Font; "$($p.Style.NameLocal) $($f.Name) / $($f.NameBi) $($f.Size) / $($f.SizeBi) before $($p.SpaceBefore) after $($p.SpaceAfter) line $($p.LineSpacing)" }
      $new.Close(0) } }
} finally { $word.Quit(0) }

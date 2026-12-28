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
try {
 foreach ($st in 'margin-top:4pt;margin-bottom:8pt', 'mso-margin-bottom-alt:8pt', 'margin-bottom:8pt;mso-margin-bottom-alt:8pt', 'mso-para-margin-bottom:8pt', 'margin-bottom:8pt;mso-para-margin-bottom:8pt', 'margin:4pt 0pt 8pt 0pt', 'margin-bottom:8pt;mso-list:l0 level1 lfo1', 'margin-bottom:8pt;mso-add-space:auto', 'padding-bottom:8pt') {
  foreach ($way in 'v', 'k') { $new = $word.Documents.Add(); $new.Activate(); Set-Html "<html><head><style><!--`np.MsoNormal, li.MsoNormal {margin:0pt;font-size:12pt}`n--></style></head><body><ol><li class=`"MsoNormal`" style=`"$st`">ab</li><li class=`"MsoNormal`" style=`"$st`">ab</li><li class=`"MsoNormal`">cd</li></ol><p class=`"MsoNormal`">e</p></body></html>"; if ($way -eq 'v') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
  "[$st] $way -> $((1..3 | ForEach-Object { $p = $new.Paragraphs.Item($_); "$($p.SpaceBefore)/$($p.SpaceAfter)" }) -join ' ')"; $new.Close(0) } }
 'Word itself'
 $d = $word.Documents.Add(); $d.Range().Text = "ab`rcd`ref"; $d.Range().ListFormat.ApplyNumberDefault(); $d.Range().ParagraphFormat.SpaceAfter = 0; $d.Paragraphs.Item(1).SpaceAfter = 8; $d.Paragraphs.Item(2).SpaceBefore = 4; $d.Range().ParagraphFormat.Style
 $d.Range().Copy(); $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }; ($html.Substring($html.IndexOf('<!--StartFragment-->')) -replace '\s+', ' ')
} finally { $word.Quit(0) }

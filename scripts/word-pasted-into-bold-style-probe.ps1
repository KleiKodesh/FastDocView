# Letters neither bold nor italic nor underlined, pasted inside a paragraph whose style is all three, with Ctrl+V and with Keep Source Formatting: HTML as our copy writes it, the same with every
# property taken off by name, a web page's, one bold word of three, and Word's own copy; and underlined letters into the style.
#   scripts/ask-word.sh scripts/word-pasted-into-bold-style-probe.ps1 --limit 3
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Html([string]$fragment) {
  $before = '<html xmlns:w="urn:schemas-microsoft-com:office:word"><head><style>p.MsoNormal{margin:0;font-size:12pt}</style></head><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"; $length = [Text.Encoding]::UTF8.GetByteCount($fragment)
  $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
$cases = [ordered]@{
  'a span' = '<span class=MsoNormal style="font-size:12.0pt">two</span>'
  'taken off by name' = '<span style="font-size:12.0pt;font-weight:normal;font-style:normal;text-decoration:none">two</span>'
  'a page' = '<span style="font-weight:400;font-style:normal;text-decoration:none">two</span>'
  'text alone' = 'two'
  'a bold word' = '<span style="font-size:12.0pt">two <b>three</b> four</span>'
  'underlined' = '<span style="font-size:12.0pt"><u>two</u></span>'
  'Hebrew' = '<span lang=HE dir=RTL style="font-size:12.0pt">&#1488;&#1489;&#1490;</span>'
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($name in @($cases.Keys) + 'Word''s own') { foreach ($how in 0, 16) {
    $from = $null
    if ($name -eq 'Word''s own') { $from = $word.Documents.Add(); $from.Range().Text = 'one two three'; $from.Range(4, 7).Copy() } else { Html $cases[$name] }
    $d = $word.Documents.Add(); $s = $d.Styles.Add('All three', 1); $s.Font.Bold = 1; $s.Font.BoldBi = 1; $s.Font.Italic = 1; $s.Font.ItalicBi = 1; $s.Font.Underline = 1
    $d.Range().Text = 'xxyy'; $d.Paragraphs(1).Style = 'All three'; $word.Selection.SetRange(2, 2)
    if ($how) { $word.Selection.PasteAndFormat($how) } else { $word.Selection.Paste() }
    "$name, $(if ($how) { 'Source' } else { 'Ctrl+V' }): $([regex]::Match($d.Content.WordOpenXML, '<w:body>.*?<w:sectPr', 'Singleline').Value -replace ' w:rsid\w*="\w+"| w14:\w+="\w+"', '')"; $d.Close(0); if ($from) { $from.Close(0) }
  } }
} finally { $word.Quit(0) }

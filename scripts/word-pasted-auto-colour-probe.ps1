# HTML paragraphs of a coloured style with `color:windowtext` letters in them, as Word's own copy writes w:color auto over such a style (word-copied-auto-colour-probe.ps1), pasted between paragraphs with Ctrl+V and with Keep
# Source Formatting, into a document that has the style and into one that has not.
#   scripts/ask-word.sh scripts/word-pasted-auto-colour-probe.ps1 --limit 3
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Html([string]$fragment) {
  $before = '<html xmlns:w="urn:schemas-microsoft-com:office:word"><head><style>p.MsoNormal{margin:0;font-size:12pt} p.Redone{mso-style-name:"Red one";margin:0;font-size:12pt;color:red}</style></head><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"; $length = [Text.Encoding]::UTF8.GetByteCount($fragment)
  $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($has in $true, $false) { foreach ($how in 0, 16) {
    $d = $word.Documents.Add(); if ($has) { $s = $d.Styles.Add('Red one', 1); $s.Font.Color = 255 }; $d.Range().Text = "xx`ryy"; $word.Selection.SetRange(3, 3)
    Html '<p class=Redone>one <span style="color:windowtext">two</span></p><p class=MsoNormal>three</p>'
    if ($how) { $word.Selection.PasteAndFormat($how) } else { $word.Selection.Paste() }
    "$(if ($how) { 'Source' } else { 'Ctrl+V' }), the style $(if ($has) { 'there' } else { 'not there' }): $([regex]::Match($d.Content.WordOpenXML, '<w:body>.*?<w:sectPr', 'Singleline').Value -replace ' w:rsid\w*="\w+"| w14:\w+="\w+"', '')"; $d.Close(0)
  } }
} finally { $word.Quit(0) }

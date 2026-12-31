# A run whose colour is automatic over a coloured style (a paragraph's, a character's): what Word's own copy says of its colour, over paragraphs and of a word, and what Word makes of that copy, of `windowtext` and of
# `black` pasted with Keep Source Formatting into a plain and into a coloured paragraph.
#   scripts/ask-word.sh scripts/word-copied-auto-colour-probe.ps1 --limit 3
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Html([string]$fragment) {
  $before = '<html><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"; $length = [Text.Encoding]::UTF8.GetByteCount($fragment)
  $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
function Fragment { $s = [Windows.Forms.Clipboard]::GetText([Windows.Forms.TextDataFormat]::Html); $a = $s.IndexOf('<!--StartFragment-->') + 20; ($s.Substring($a, $s.IndexOf('<!--EndFragment-->') - $a) -replace '\s+', ' ').Trim() }
function Body($d) { [regex]::Match($d.Content.WordOpenXML, '<w:body>.*?<w:sectPr', 'Singleline').Value -replace ' w:rsid\w*="\w+"| w14:\w+="\w+"', '' }
function Coloured($d) { $s = $d.Styles.Add('Red one', 1); $s.Font.Color = 255; $c = $d.Styles.Add('Blue letters', 2); $c.Font.Color = 16711680 }
try {
  "Word $($word.Version) $($word.Build)"
  $d = $word.Documents.Add(); Coloured $d; $d.Range().Text = "one two`rthree four`rfive"
  $d.Paragraphs(1).Style = 'Red one'; $d.Range(4, 7).Font.Color = -16777216
  $d.Range(8, 13).Style = 'Blue letters'; $d.Range(10, 12).Font.Color = -16777216
  "the file: $(Body $d)"
  $copies = @{}
  foreach ($r in @('over two', 0, 19), @('the word of the red style', 4, 7), @('red and automatic', 0, 7), @('blue and automatic', 8, 13)) {
    $d.Range($r[1], $r[2]).Copy(); $copies[$r[0]] = Fragment; "copied, $($r[0]): $($copies[$r[0]])"
  }
  $d.Range(0, 7).Copy()
  foreach ($style in 'Normal', 'Red one') { $t = $word.Documents.Add(); Coloured $t; $t.Range().Text = 'xxyy'; $t.Paragraphs(1).Style = $style; $t.Activate(); $word.Selection.SetRange(2, 2); $d.Range(0, 7).Copy(); $word.Selection.PasteAndFormat(16); "its own copy (its own format) into $style`: $(Body $t)"; $t.Close(0) }
  $d.Close(0)
  foreach ($how in 16, 0) { foreach ($style in 'Normal', 'Red one') { foreach ($colour in 'windowtext', 'black', '#000000', 'none said') {
    $t = $word.Documents.Add(); Coloured $t; $t.Range().Text = 'xxyy'; $t.Paragraphs(1).Style = $style; $word.Selection.SetRange(2, 2)
    Html "<span style=`"color:#FF0000`">a<span style=`"$(if ($colour -ne 'none said') { "color:$colour" })`">b</span></span>"
    if ($how) { $word.Selection.PasteAndFormat($how) } else { $word.Selection.Paste() }
    "$(if ($how) { 'Source' } else { 'Ctrl+V' }) $colour into $style`: $(Body $t)"; $t.Close(0)
  } } }
} finally { $word.Quit(0) }

# What a run inside another (or with a character style's class) takes of Word's two sets of letters from HTML, when the outer one says one set by name and the inner one says it once, or the other way round.
#   scripts/ask-word.sh scripts/word-font-nested-probe.ps1 --limit 5
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$he = [string][char]0x5D0 + [char]0x5D1
function Html([string]$fragment) {
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"; $before = '<html><head><style>span.Two{mso-style-name:Two;font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal}</style></head><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true) }
$cases = [ordered]@{
  'two sets' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal">ab</span>
'@
  'two sets, inside: once' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal"><span style="font-family:Georgia;font-size:20pt;font-weight:bold;font-style:italic">ab</span></span>
'@
  'two sets, inside: bidi alone' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal"><span style="mso-bidi-font-family:Georgia;mso-bidi-font-size:20pt;mso-bidi-font-weight:bold;mso-bidi-font-style:italic">ab</span></span>
'@
  'two sets, inside: latin alone' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal"><span style="mso-ascii-font-family:Georgia;mso-hansi-font-family:Georgia;mso-ansi-font-size:20pt;mso-ansi-font-weight:bold;mso-ansi-font-style:italic">ab</span></span>
'@
  'two sets, inside: <b><i>' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal"><b><i>ab</i></b></span>
'@
  'two sets, inside: normal' = @'
<span style="font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:italic;mso-bidi-font-style:normal"><span style="font-weight:normal;font-style:normal">ab</span></span>
'@
  'once, inside: bidi normal' = @'
<span style="font-family:Georgia;font-size:20pt;font-weight:bold;font-style:italic"><span style="mso-bidi-font-weight:normal;mso-bidi-font-style:normal">ab</span></span>
'@
  'latin alone' = @'
<span style="mso-ascii-font-family:Georgia;mso-hansi-font-family:Georgia;mso-ansi-font-size:20pt;mso-ansi-font-weight:bold;mso-ansi-font-style:italic">ab</span>
'@
  'bidi alone' = @'
<span style="mso-bidi-font-family:Georgia;mso-bidi-font-size:20pt;mso-bidi-font-weight:bold;mso-bidi-font-style:italic">ab</span>
'@
  '<b><i> with bidi normal' = @'
<b style='mso-bidi-font-weight:normal'><i style='mso-bidi-font-style:normal'>ab</i></b>
'@
  'class' = @'
<span class=Two>ab</span>
'@
  'class, own once' = @'
<span class=Two style="font-family:Georgia;font-size:20pt;font-weight:bold;font-style:italic">ab</span>
'@
  'class, own normal' = @'
<span class=Two style="font-weight:normal;font-style:normal">ab</span>
'@
  'class, inside: once' = @'
<span class=Two><span style="font-family:Georgia;font-size:20pt;font-weight:bold;font-style:italic">ab</span></span>
'@
  'font face' = @'
<font face=Georgia size=5>ab</font>
'@
  'font face with bidi' = @'
<font face=Verdana><span style='mso-bidi-font-family:Tahoma'>ab</span></font>
'@
  'long name' = @'
<span style="font-family:'A Font Name That Is Far Too Long For Word To Take'">ab</span>
'@
  'no size or font' = @'
<span>ab</span>
'@
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($how in 16, 20) { foreach ($k in $cases.Keys) {
    $d = $word.Documents.Add(); Html "<p>$($cases[$k])</p>"; $word.Selection.PasteAndFormat($how)
    $f = $d.Range(0, 2).Font; "$(if ($how -eq 16) { 'Source' } else { 'Merge ' }) $k`: $($f.NameAscii) / $($f.NameBi), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi), italic $($f.Italic) / $($f.ItalicBi)"; $d.Close(0) } }
} finally { $word.Quit(0) }

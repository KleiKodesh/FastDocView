# HTML whose run says its font once (font-family alone, as web pages do, and Word itself for right-to-left runs): which of Word's two sets (Latin, right-to-left) gets it, by the text, w: lang and dir. Fonts that are there and have Hebrew letters.
#   scripts/ask-word.sh scripts/word-font-said-once-probe.ps1 --limit 5
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$he = [string][char]0x5D0 + [char]0x5D1
function Html([string]$fragment) {
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:0000000137`r`nEndFragment:{1:D10}`r`n"; $before = '<html><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true) }
$says = [ordered]@{
  'font-family alone' = 'font-family:Tahoma;font-size:14pt;font-weight:bold'
  'two families' = "font-family:'No Such Font',Tahoma,sans-serif"
  'and the Latin one by name' = 'font-family:Tahoma;mso-ascii-font-family:Verdana;mso-hansi-font-family:Verdana;font-size:17pt;mso-ansi-font-size:14pt;font-weight:normal;mso-ansi-font-weight:bold'
  'and the right-to-left one by name' = 'font-family:Verdana;mso-bidi-font-family:Tahoma;font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal' }
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($how in 16, 20) { foreach ($k in $says.Keys) { foreach ($text in 'ab', $he, "ab $he") { foreach ($where in '', ' lang=HE', ' lang=AR-SA', ' lang=EN-US', ' dir=RTL', ' dir=RTL lang=HE') {
    $d = $word.Documents.Add(); Html "<p><span$where style=`"$($says[$k])`">$text</span></p>"; $word.Selection.PasteAndFormat($how)
    $name = if ($text -eq 'ab') { 'Latin ' } elseif ($text -eq $he) { 'Hebrew' } else { 'mixed ' }
    $r = $d.Range(0, $text.Length); $parts = if ($name -eq 'mixed ') { @($d.Range(0, 2), $d.Range(3, 5)) } else { @($r) }
    "$(if ($how -eq 16) { 'Source' } else { 'Merge ' }) $k, $name$where`: " + (@($parts | ForEach-Object { $f = $_.Font; "$($f.NameAscii) / $($f.NameBi), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi)" }) -join '  |  '); $d.Close(0) } } } }
} finally { $word.Quit(0) }

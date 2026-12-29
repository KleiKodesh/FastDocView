# What Word writes in a run for pasted letters whose HTML says a look the place has already: the document's own (Normal's), another one's, a heading's; Keep Source and Merge.
#   scripts/ask-word.sh scripts/word-pasted-same-look-probe.ps1 --limit 3
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Html([string]$fragment) {
  $before = '<html><body><!--StartFragment-->'; $after = '<!--EndFragment--></body></html>'
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"
  $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
$normal = "font-family:'Arial';mso-bidi-font-family:'David';font-size:12pt;mso-bidi-font-size:14pt;font-weight:normal;font-style:normal;text-decoration:none"
$cases = [ordered]@{
  'as Normal' = "<span style=`"$normal`">ab</span>"
  'as Normal, windowtext' = "<span style=`"$normal;color:windowtext`">ab</span>"
  'as Normal, a bold run inside' = "<span style=`"$normal;color:windowtext`">a<span style=`"font-weight:bold`">b</span></span>"
  'larger, bold, red' = "<span style=`"font-family:'Verdana';mso-bidi-font-family:'Tahoma';font-size:20pt;mso-bidi-font-size:22pt;font-weight:bold;mso-bidi-font-weight:bold;color:#FF0000`">ab</span>"
  'a right-to-left run' = "<span style=`"$normal;color:windowtext`"><span dir=`"rtl`" style=`"font-weight:bold`">&#1488;&#1489;</span></span>"
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($style in -1, -2) { foreach ($how in 16, 20) { foreach ($k in $cases.Keys) {
    $d = $word.Documents.Add(); $n = $d.Styles.Item(-1).Font; $n.Name = 'Arial'; $n.NameBi = 'David'; $n.Size = 12; $n.SizeBi = 14
    $d.Range().Text = 'xxyy'; $d.Paragraphs(1).Style = $style; Html $cases[$k]; $word.Selection.SetRange(2, 2); $word.Selection.PasteAndFormat($how)
    $x = $d.Range(0, $d.Range().End).WordOpenXML; $x = $x.Substring($x.IndexOf('<w:body>')); $x = $x.Substring(0, $x.IndexOf('</w:p>'))
    $runs = [regex]::Matches($x, '<w:r[ >].*?</w:r>') | ForEach-Object { ($_.Value -replace '</?w:rPr>|</?w:r>|<w:r [^>]*>|</w:t>', '') -replace '<w:t[^>]*>', ' = ' }
    "$(if ($style -eq -1) { 'Normal ' } else { 'Heading' }) $(if ($how -eq 16) { 'Source' } else { 'Merge ' }) $k`: $($runs -join ' | ')"; $d.Close(0)
  } } }
} finally { $word.Quit(0) }

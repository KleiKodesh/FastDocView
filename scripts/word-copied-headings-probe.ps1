# What a heading, a title and a paragraph of a style become in Word: HTML as ours and Word's own copy, pasted as Ctrl+V does and with Keep Source Formatting (the API).
#   scripts/ask-word.sh scripts/word-copied-headings-probe.ps1 --limit 6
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
  foreach ($way in 'Paste', 'keep') {
    foreach ($h in '<h1>ab</h1>', '<h1 style="margin-top:12pt;margin-bottom:4pt">ab</h1>', '<h1 style="margin-left:10pt;line-height:125%">ab</h1>', '<h1 style="text-align:center">ab</h1>', '<h1><span style="font-weight:bold">ab</span></h1>', '<h1><span style="font-weight:normal">ab</span></h1>', '<h1><span style="font-style:italic;color:#C00000">ab</span></h1>', '<p class="MsoTitle">ab</p>', '<p class="MsoTitle" style="margin-top:0pt;margin-bottom:0pt">ab</p>', '<p class="fdv-style-1" style="margin-top:0pt;margin-bottom:0pt;font-family:Arial;font-size:14pt">ab</p>', '<ul><li style="margin-top:0pt;margin-bottom:0pt;font-family:Arial;font-size:14pt">ab</li></ul>', '<ul><li class="MsoNormal" style="margin-top:0pt;margin-bottom:0pt;font-family:Arial;font-size:14pt">ab</li></ul>') {
      $new = $word.Documents.Add(); $new.Activate(); Set-Html $h; if ($way -eq 'Paste') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
      Show "$way $h" $new.Paragraphs.Item(1); $new.Close(0) }
    # Word's own copy, from a document whose styles look otherwise
    $d = $word.Documents.Add(); foreach ($n in -2, -63) { $h = $d.Styles.Item($n); $h.Font.Name = 'Arial Black'; $h.Font.Size = 21; $h.Font.Bold = 1; $h.ParagraphFormat.SpaceBefore = 30 }
    $mine = $d.Styles.Add('Mine', 1); $mine.Font.Name = 'Arial Black'; $mine.Font.Size = 21
    $d.Range().Text = "head`rtitle`rmine`rlast"; $d.Paragraphs.Item(1).Style = $d.Styles.Item(-2); $d.Paragraphs.Item(2).Style = $d.Styles.Item(-63); $d.Paragraphs.Item(3).Style = $mine
    $d.Range(0, $d.Paragraphs.Item(3).Range.End).Copy(); $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }
    foreach ($only in 'all formats', 'its HTML') {
      if ($only -eq 'its HTML') { $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($html)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true) }
      $new = $word.Documents.Add(); $new.Activate(); if ($way -eq 'Paste') { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat(16) }
      foreach ($n in 1..3) { Show "$way, Word's own, $only" $new.Paragraphs.Item($n) }; $new.Close(0) }
    $d.Close(0)
  }
} finally { $word.Quit(0) }

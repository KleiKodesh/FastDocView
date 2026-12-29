$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
try { "Word $($word.Build)"; $path = (Get-ChildItem -Recurse -Filter pasted-sets.docx | Select-Object -First 1).FullName
  $d = $word.Documents.Open($path, $false, $true, $false, '', '', $false, '', '', 0, 0, $true, $false)   # OpenAndRepair off
  foreach ($p in $d.Paragraphs) { $r = $p.Range; $seen = ''; foreach ($c in $r.Characters) { $f = $c.Font; $now = "$($f.NameAscii) / $($f.NameBi), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi), italic $($f.Italic) / $($f.ItalicBi)"; if ($now -ne $seen) { "  $(('{0:X4}' -f [int]$c.Text[0])): $now"; $seen = $now } }; '--' }
  $d.Close(0) } finally { $word.Quit(0) }

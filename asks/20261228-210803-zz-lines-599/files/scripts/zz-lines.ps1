$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
try { $d = $word.Documents.Open((Get-ChildItem -Recurse -Filter 'cell-selection-copied-lines-left.docx' | Select-Object -First 1).FullName, $false, $true)
"compat $($d.CompatibilityMode)"
foreach ($p in $d.Paragraphs) { $f = $p.Format; $l = $p.Range.Font; "$($p.Style.NameLocal) :: after $($f.SpaceAfter) line $($f.LineSpacingRule) $($f.LineSpacing) :: $($l.Name) $($l.Size)/$($l.SizeBi) bold $($l.Bold)/$($l.BoldBi)" }
foreach ($n in 'Normal','Item','Heading 1') { $s = $d.Styles.Item($n); "$n after $($s.ParagraphFormat.SpaceAfter) line $($s.ParagraphFormat.LineSpacing) bold $($s.Font.Bold)/$($s.Font.BoldBi)" }
$x = $d.Content.WordOpenXML; $i = $x.IndexOf('<w:docDefaults'); $x.Substring($i, 900); $i = $x.IndexOf('<w:style '); $x.Substring($i, 900)
$d.Close(0) } finally { $word.Quit(0) }

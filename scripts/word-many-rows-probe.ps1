# What Word does with a pasted (HTML, as a web page or Excel gives it) or inserted table of more than 32,767 rows, its own limit.
#   scripts/ask-word.sh scripts/word-many-rows-probe.ps1 --limit 30
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Told($d) { "tables $($d.Tables.Count)" + $(for ($i = 1; $i -le [Math]::Min(3, $d.Tables.Count); $i++) { "; $i has $($d.Tables.Item($i).Rows.Count) rows" }) + "; paragraphs $($d.Paragraphs.Count); ends '$($t = $d.Content.Text; $t.Substring([Math]::Max(0, $t.Length - 30)) -replace '[\x00-\x1f]', '~')'" }
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($rows in 32767, 32768, 40000) {
    $body = '<table>' + (-join (1..$rows | ForEach-Object { "<tr><td>a$_</td></tr>" })) + '</table>'
    $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
    $pre = '<html><body><!--StartFragment-->'; $post = '<!--EndFragment--></body></html>'; $at = ($head -f 0, 0, 0, 0).Length
    $html = ($head -f $at, ($at + $pre.Length + $body.Length + $post.Length), ($at + $pre.Length), ($at + $pre.Length + $body.Length)) + $pre + $body + $post
    $d = $word.Documents.Add()
    $watch = [Diagnostics.Stopwatch]::StartNew()
    try {
      $data = New-Object System.Windows.Forms.DataObject; $data.SetData('HTML Format', $html); [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
      $word.Selection.PasteAndFormat(16)
      "pasted $rows rows, $([int]$watch.Elapsed.TotalSeconds) s: $(Told $d)"
    } catch { "pasted $rows rows, $([int]$watch.Elapsed.TotalSeconds) s: ERROR $($_.Exception.Message -replace '\s+', ' '); $(Told $d)" } finally { $d.Close(0) }
  }
} finally { $word.Quit(0) }

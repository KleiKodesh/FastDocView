# Which of a copied run's two sets of letters (Latin, right-to-left; font, size, bold, italic) Word keeps with each way of pasting its OWN copy, into a paragraph whose letters are others.
#   scripts/ask-word.sh scripts/word-merged-letters-probe.ps1 --limit 6
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$he = [string][char]0x5D0 + [char]0x5D1
function Look($f) { "$($f.NameAscii) / $($f.NameBi), $($f.Size) / $($f.SizeBi), bold $($f.Bold) / $($f.BoldBi), italic $($f.Italic) / $($f.ItalicBi), underline $($f.Underline), colour $($f.Color)" }
function Put($f, $look) { foreach ($k in $look.Keys) { $f.$k = $look[$k] } }
$cases = [ordered]@{
  'both sets, other'   = @{ NameAscii = 'Arial'; NameOther = 'Arial'; NameBi = 'Tahoma'; Size = 14; SizeBi = 17; Bold = 1; BoldBi = 0; Italic = 0; ItalicBi = 1 }
  'both sets, the other way' = @{ NameAscii = 'Arial'; NameOther = 'Arial'; NameBi = 'Tahoma'; Size = 14; SizeBi = 17; Bold = 0; BoldBi = 1; Italic = 1; ItalicBi = 0 }
  'Latin bold alone'   = @{ Bold = 1; BoldBi = 0 }
  'right-to-left bold alone' = @{ Bold = 0; BoldBi = 1 }
  'both bold, underlined, red' = @{ Bold = 1; BoldBi = 1; Underline = 1; Color = 255 }
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($name in $cases.Keys) {
    foreach ($text in 'ab', $he) {
      $from = $word.Documents.Add(); $from.Content.Text = "x${text}y"
      if ($text -eq $he) { $from.Content.Select(); $word.Selection.RtlRun() }
      $run = $from.Range(1, 3); Put $run.Font $cases[$name]
      "== $name, $(if ($text -eq $he) { 'Hebrew' } else { 'Latin' }): $(Look $run.Font)"
      foreach ($how in @('Keep Source Formatting', 16), @('Merge Formatting', 20), @('Keep Text Only', 22), @('Ctrl+V', -1)) {
        foreach ($where in 'plain', 'other letters') {
          $to = $word.Documents.Add(); $to.Content.Text = 'pq'
          if ($where -eq 'other letters') { Put $to.Range(0, 2).Font @{ NameAscii = 'Verdana'; NameOther = 'Verdana'; NameBi = 'Courier New'; Size = 20; SizeBi = 22 } }
          $from.Activate(); $from.Range(1, 3).Copy(); $to.Activate(); $to.Range(1, 1).Select()
          if ($how[1] -lt 0) { $word.Selection.Paste() } else { $word.Selection.PasteAndFormat($how[1]) }
          "  $($how[0]), into $where`: $(Look $to.Range(1, 3).Font)"; $to.Close(0)
        } }
      $from.Close(0)
    } }
} finally { $word.Quit(0) }

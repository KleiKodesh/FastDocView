# HTML that is a part of one paragraph, pasted between the letters of a line: a <p> of its own, a <span>, both as a web page puts them on the clipboard (no document around them, or one);
# whether the line is split, what look the letters and the paragraph get. Then what Word itself copies of a part of a paragraph: a word, a heading's, a whole paragraph's text without its mark and with it.
#   scripts/ask-word.sh scripts/word-pasted-line-probe.ps1 --limit 3
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
function Html([string]$before, [string]$fragment, [string]$after) {
  $head = "Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{1:D10}`r`n"; $before += '<!--StartFragment-->'; $after = '<!--EndFragment-->' + $after
  $length = [Text.Encoding]::UTF8.GetByteCount($fragment); $top = [string]::Format($head, 105 + $before.Length + $length + $after.Length, 105 + $before.Length + $length, 105 + $before.Length)
  $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $before + $fragment + $after)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
$run = '<span style="font-weight:bold;font-size:20pt;mso-bidi-font-size:20pt">ab</span>'
$cases = [ordered]@{
  'p' = "<p dir=`"ltr`" style=`"text-align:center;margin-left:36pt`">$run</p>"
  'span' = $run
  'span dir=ltr' = "<span dir=`"ltr`">$run</span>"
  'h1' = "<h1 dir=`"ltr`">$run</h1>"
  'li' = "<ul><li dir=`"ltr`">$run</li></ul>"
  'two p' = "<p dir=`"ltr`" style=`"text-align:center`">$run</p><p dir=`"ltr`" style=`"text-align:center`">cd</p>"
}
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($how in 16, 20) { foreach ($around in 'bare', 'document') { foreach ($k in $cases.Keys) {
    $d = $word.Documents.Add(); $d.Range().Text = 'xxyy'; $word.Selection.SetRange(2, 2)
    if ($around -eq 'bare') { Html '<html><body>' $cases[$k] '</body></html>' } else { Html '<html><head><meta charset="utf-8"><style>p{margin:0}</style></head><body>' $cases[$k] '</body></html>' }
    $word.Selection.PasteAndFormat($how)
    $told = foreach ($p in $d.Paragraphs) { "[$($p.Range.Text.TrimEnd("`r")) align $($p.Alignment) indent $($p.LeftIndent) $($p.Style.NameLocal) list $($p.Range.ListFormat.ListType)]" }
    "$(if ($how -eq 16) { 'Source' } else { 'Merge ' }) $around $k`: $($told -join ' ') caret $($word.Selection.Start)"; $d.Close(0)
  } } }
  $d = $word.Documents.Add(); $d.Range().Text = "one two`rthree four`rfive"; $d.Paragraphs(1).Style = -2; $d.Paragraphs(2).Alignment = 1; $d.Range(12, 13).Bold = 1
  foreach ($r in @('heading, a word', 0, 3), @('a word', 8, 13), @('all but the mark', 8, 18), @('with the mark', 8, 19), @('over two', 4, 13)) {
    $d.Range($r[1], $r[2]).Copy(); $s = [Windows.Forms.Clipboard]::GetText([Windows.Forms.TextDataFormat]::Html)
    $a = $s.IndexOf('<!--StartFragment-->'); $b = $s.IndexOf('<!--EndFragment-->'); "copied, $($r[0]): " + ($s.Substring($a, $b - $a) -replace '\s+', ' ')
  }
} finally { $word.Quit(0) }

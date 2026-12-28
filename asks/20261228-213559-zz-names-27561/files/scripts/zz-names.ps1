# Whether Word reads a style sheet that stands INSIDE the fragment, where Chromium puts all of what a page writes: headings, a title, a style of the document's own, a list item, a table style; pasted as Ctrl+V does and with Keep Source Formatting (the API).
#   scripts/ask-word.sh scripts/word-copied-sheet-probe.ps1 --limit 6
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
 foreach ($n in 'My own', 'a\007B1', 'a\007D', 'a\003Bb', 'a\002Cb', 'a\,b', 'a\003Cb', 'a\003Eb', 'a\0022b', 'a\005Cb', 'a\05D0 b', 'a{1}', 'a;b', 'a\;b', 'a<b', "a'b", 'a.b', 'a(b)') {
  $new = $word.Documents.Add(); $new.Activate(); Set-Html "<html><head><style><!--`np.Mine, li.Mine {mso-style-name:`"$n`";margin:0pt;font-size:17pt}`n--></style></head><body><p class=`"Mine`">ab</p></body></html>"; $word.Selection.Paste()
  "[$n] -> [$($new.Paragraphs.Item(1).Style.NameLocal)] $($new.Paragraphs.Item(1).Range.Font.Size)"; $new.Close(0) }
 foreach ($n in 'a{1}', 'a"b', 'a\b', 'a<b>', 'a.b') { $d = $word.Documents.Add(); try { $m = $d.Styles.Add($n, 1); $d.Range().Text = "ab`rcd"; $d.Paragraphs.Item(1).Style = $m; $d.Range().Copy(); $stream = [Windows.Forms.Clipboard]::GetDataObject().GetData('HTML Format'); $html = if ($stream -is [string]) { $stream } else { [Text.Encoding]::UTF8.GetString($stream.ToArray()) }; if ($html -match 'mso-style-name:"?[^;]*;[^;]*;') { "Word writes [$n] as $($matches[0]) :: $(([regex]::Matches($html, 'mso-style-name:[^\r\n]*') | ForEach-Object { $_.Value }) -join ' ~ ')" } } catch { "[$n] refused" }; $d.Close(0) }
} finally { $word.Quit(0) }

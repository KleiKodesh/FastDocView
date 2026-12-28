# OUR copy of a table, and of paragraphs, pasted in Word: the clipboard HTML --cell-selection wrote (as Chromium puts it on the Windows clipboard), against the same as Word reads it in the file.
#   scripts/ask-word.sh scripts/word-paste-ours-check.ps1 --file TestOutput/package-save/cell-selection-copied.docx --file TestOutput/package-save/cell-selection-copied-left.html --file TestOutput/package-save/cell-selection-copied-hebrew.html --file TestOutput/package-save/cell-selection-copied-lines-left.docx --file TestOutput/package-save/cell-selection-copied-lines-left.html --file TestOutput/package-save/cell-selection-copied-lines-hebrew.docx --file TestOutput/package-save/cell-selection-copied-lines-hebrew.html
# Through the API (Selection.Paste): not a real key press. Exit 1: something of the table is other than in the file, beyond what $known names.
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
$he = [string][char]0x05D0
$word = New-Object -ComObject Word.Application; $word.DisplayAlerts = 0
try {
  foreach ($c in '', 'font-weight:bold', 'font-weight:normal', 'font-weight:bold;mso-bidi-font-weight:bold', 'font-weight:bold;mso-bidi-font-weight:normal', 'font-weight:normal;mso-bidi-font-weight:normal', 'font-weight:normal;mso-bidi-font-weight:bold', 'font-weight:bold;mso-ansi-font-weight:normal', 'font-weight:normal;mso-ansi-font-weight:bold') {
    foreach ($tag in 'h1', 'h2', 'p', 'p class="MsoNormal"', 'p class="MsoTitle"') { $end = $tag -replace ' .*'
      $new = $word.Documents.Add(); $new.Activate(); Set-Html "<$tag style=`"font-family:Arial;font-size:14pt;margin-top:0pt;$c`">ab</$end>"; $word.Selection.Paste()
      $p = $new.Paragraphs.Item(1); $f = $p.Range.Font; $x = $p.Range.WordOpenXML; $b = $x.IndexOf('<w:body>'); $e = $x.IndexOf('</w:p>', $b)
      "$tag $c :: $($p.Style.NameLocal) bold $($f.Bold) / $($f.BoldBi) after $($p.SpaceAfter) line $($p.LineSpacing) :: $(($x.Substring($b + 8, $e - $b - 8)) -replace ' w:rsid\w*="\w*"| w14:\w+="\w*"')"
      $new.Close(0) } }
} finally { $word.Quit(0) }

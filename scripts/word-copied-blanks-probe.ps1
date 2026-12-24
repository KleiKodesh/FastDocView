# Repeated blanks and tabs in clipboard HTML: what Word writes when they are copied from it (and for two paragraphs inside one cell), and which
# form pasted into Word stays real blanks (20) and a real tab (9), not no-break spaces (A0). A comparison: it fails only when a case is not made.
#   word-automation-probe.yml, script: scripts/word-copied-blanks-probe.ps1
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA' -or $PSVersionTable.PSVersion.Major -ne 5) { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
. "$PSScriptRoot/word-probe-cases.ps1"
function Set-ClipboardHtml([string]$html) {
  $head = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
  $before = "<html><body>`r`n<!--StartFragment-->"; $after = "<!--EndFragment-->`r`n</body></html>"
  $size = { param($text) [Text.Encoding]::UTF8.GetByteCount($text) }
  $start = & $size ($head -f 0, 0, 0, 0); $from = $start + (& $size $before); $to = $from + (& $size $html)
  $data = New-Object Windows.Forms.DataObject
  $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes(($head -f $start, ($to + (& $size $after)), $from, $to) + $before + $html + $after))))
  [Windows.Forms.Clipboard]::SetDataObject($data, $true, 10, 200)
}
function Show-ClipboardHtml {
  $html = [string][Windows.Forms.Clipboard]::GetData('HTML Format')
  if ($html -match '(?s)<!--StartFragment-->(.*)<!--EndFragment-->') { "copied HTML: $($Matches[1] -replace "`t", '<TAB>' -replace [string][char]160, '<A0>')" } else { "copied HTML: no fragment, $($html.Length) letters" }
}
function Show-Text($range) { ($range.Text -replace ' ', '_' -replace "`t", '<TAB>' -replace [string][char]160, '<A0>' -replace "`r", '|' -replace "`a", '#') }

Invoke-WordCase 'from Word: a part of one paragraph' { param($doc)
  $doc.Range().Text = "one  two`tthree   four`t`tfive  end"
  $doc.Range(1, 32).Copy(); Show-ClipboardHtml
  $doc.Range(3, 8).Copy(); 'blanks first'; Show-ClipboardHtml
}
Invoke-WordCase 'from Word: two paragraphs' { param($doc)
  $doc.Range().Text = "  one  two`rthree`tfour  `rfive"
  $doc.Range(0, $doc.Range().End - 3).Copy(); Show-ClipboardHtml
}
Invoke-WordCase 'from Word: two paragraphs inside one cell' { param($doc)
  $table = $doc.Tables.Add($doc.Range(), 2, 2)
  $table.Cell(1, 1).Range.Text = "first line`rsecond  line`rthird"
  $table.Cell(1, 2).Range.Text = 'beside'
  $start = $table.Cell(1, 1).Range.Start
  $doc.Range($start + 2, $start + 17).Copy(); 'a part of two of its paragraphs'; Show-ClipboardHtml
  $doc.Range($start, $table.Cell(1, 1).Range.End - 1).Copy(); 'all its text'; Show-ClipboardHtml
  $doc.Range($start + 2, $start + 17).Copy()
  $target = $script:word.Documents.Add(); $target.Range().Text = 'BEFOREAFTER'
  $target.Range(6, 6).PasteAndFormat(16)
  "pasted in Word: $($target.Tables.Count) tables: $(Show-Text $target.Range())"
}

$s = '<span style="mso-spacerun:yes">{0}</span>'; $t = '<span style="mso-tab-count:1">{0}</span>'
$nb = '&nbsp;'
$forms = [ordered]@{
  'pre-wrap alone'                       = @('  ', "`t")
  'spacerun and tab-count, as they are'  = @(($s -f '  '), ($t -f "`t"))
  'spacerun, bare tab'                   = @(($s -f '  '), "`t")
  'spacerun of A0 and blank, tab-count of A0s' = @(($s -f "$nb "), ($t -f "$($nb * 7) "))
  'spacerun of A0s, tab-count of a blank' = @(($s -f "$nb$nb"), ($t -f ' '))
  'spacerun and tab-count of A0'         = @(($s -f "$nb "), ($t -f $nb))
  'A0 and blank, no mark'                = @("$nb ", "$nb$nb$nb$nb")
}
foreach ($name in $forms.Keys) {
  foreach ($wrap in 'white-space: pre-wrap', 'color: black') {
    Invoke-WordCase "into Word: $name ($wrap)" {
      param($doc)
      $blanks, $tab = $forms[$name]
      $body = "${blanks}one${blanks}two${tab}three $($tab)four${blanks}"
      $doc.Range().Text = 'BEFOREAFTER'
      Set-ClipboardHtml "<span style=""$wrap"">$body</span>"
      $doc.Range(6, 6).PasteAndFormat(16)
      "as a run:       $(Show-Text $doc.Range())"
      $doc.Range().Text = 'BEFOREAFTER'
      Set-ClipboardHtml "<div><p style=""$wrap"">$body</p><p style=""$wrap"">next</p></div>"
      $doc.Range(6, 6).PasteAndFormat(16)
      "as paragraphs:  $(Show-Text $doc.Range())"
    }
  }
}
'wanted:         BEFORE__one__two<TAB>three_<TAB>four__AFTER'
Complete-WordCases

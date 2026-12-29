# Our own copy of a part of one paragraph (DocxClipboardHtml.AddLetters), pasted by Word between the letters of a line, Keep Source Formatting: the line stays one, what each run gets there.
# In a left-to-right and a right-to-left paragraph. The files are DocxCellSelectionTest's.
#   scripts/ask-word.sh scripts/word-pasted-own-letters-probe.ps1 --limit 3 --file TestOutput/copied-letters
param([string]$Folder = '')
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { powershell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath -Folder $Folder; exit $LASTEXITCODE }
Add-Type -AssemblyName System.Windows.Forms
$files = Get-ChildItem -Path $(if ($Folder) { $Folder } else { (Get-Location).Path, (Split-Path $PSScriptRoot), $PSScriptRoot }) -Recurse -Filter *.html | Where-Object { $_.DirectoryName -like '*copied-letters' } | Sort-Object FullName -Unique
if (-not $files) { throw 'no copied-letters files' }
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($file in $files) {
    $all = [IO.File]::ReadAllText($file.FullName); $length = [Text.Encoding]::UTF8.GetByteCount($all)
    $a = [Text.Encoding]::UTF8.GetByteCount($all.Substring(0, $all.IndexOf('<!--StartFragment-->') + 20)); $b = [Text.Encoding]::UTF8.GetByteCount($all.Substring(0, $all.IndexOf('<!--EndFragment-->')))
    $top = [string]::Format("Version:0.9`r`nStartHTML:0000000105`r`nEndHTML:{0:D10}`r`nStartFragment:{1:D10}`r`nEndFragment:{2:D10}`r`n", 105 + $length, 105 + $a, 105 + $b)
    foreach ($rtl in $false, $true) {
      $d = $word.Documents.Add(); $d.Range().Text = 'xxyy'; if ($rtl) { $d.Paragraphs(1).Range.ParagraphFormat.ReadingOrder = 0 }
      $data = New-Object Windows.Forms.DataObject; $data.SetData('HTML Format', (New-Object IO.MemoryStream (, [Text.Encoding]::UTF8.GetBytes($top + $all)))); [Windows.Forms.Clipboard]::SetDataObject($data, $true)
      $word.Selection.SetRange(2, 2); $word.Selection.PasteAndFormat(16)
      $xml = [regex]::Match($d.Content.WordOpenXML, '<w:body>.*?<w:sectPr', 'Singleline').Value -replace ' w:rsid\w*="\w+"| w14:\w+="\w+"', ''
      "$($file.BaseName) in $(if ($rtl) { 'rtl' } else { 'ltr' }): $($d.Paragraphs.Count) paragraph(s)`n  $xml"; $d.Close(0)
    }
  }
} finally { $word.Quit(0) }

# Which runs does Word make of text of two directions, first of all of digits beside Hebrew: a right-to-left one (w:rtl: the look of the Hebrew, w:cs, w:szCs, w:bCs) or a left-to-right one of their own?
# Both are drawn in the same order (word-mixed-direction-probe.ps1, digits-in-hebrew), so only what Word saves tells. Each text is put in an empty document, one document a way:
#   typed            Selection.TypeText of all of it, the keyboard left as it is
#   typed-hebrew     the same with the Hebrew keyboard
#   keys-hebrew      a letter at a time, with the Hebrew keyboard
#   keys-switching   a letter at a time, the Latin keyboard for a Latin letter and the Hebrew one for a Hebrew letter: digits, spaces and stops by the keyboard that is on, as a writer does
#   inserted         Range.InsertAfter
#   pasted           plain text from the clipboard (wdPasteText)
# Printed for each: the runs Word saves (text, w:rtl, the fonts, w:cs, w:lang), what COM says of each letter's look, and "drawn": the font and size of each letter in Word's PDF. The Latin look is
# Courier New 10, the Hebrew one Arial 20 bold, so the PDF tells which a digit has. Nothing is asserted.
# TypeText is not a key press: Word may take a keyboard from COM otherwise than from Windows; what it says is on is printed.
# Run in GitHub Actions: word-automation-probe.yml, script "scripts/word-digits-in-hebrew-probe.ps1" (some: "-Only pasted"; "-Only" is a regular expression over <text>-<way>). The files are in the artifact word-probe-output.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# Word knows a Hebrew keyboard only where Windows has one (docx-package-save.yml); before Word starts
powershell -NoProfile -Command "`$list = Get-WinUserLanguageList; `$list.Add('he-IL'); Set-WinUserLanguageList `$list -Force; 'keyboards: ' + ((Get-WinUserLanguageList).LanguageTag -join ' ')"
if ($LASTEXITCODE) { throw 'The Hebrew keyboard was not added' }
python -m pip install --quiet pymupdf
if ($LASTEXITCODE) { throw 'PyMuPDF was not installed' }
. "$PSScriptRoot/word-probe-cases.ps1"
$folder = Join-Path (Get-Location) 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$looks = Join-Path $folder 'looks.py'
@'
import sys, pymupdf
sys.stdout.reconfigure(encoding='utf-8')
parts = []
for block in pymupdf.open(sys.argv[1])[0].get_text('rawdict')['blocks']:
    for line in block.get('lines', []):
        for span in line['spans']:
            for char in span['chars']:
                if not char['c'].isspace(): parts.append((round(char['origin'][1]), char['origin'][0], char['c'], f"{span['font']} {span['size']:.0f}"))
made = []
for _, _, letter, look in sorted(parts):
    if made and made[-1][1] == look: made[-1][0] += letter
    else: made.append([letter, look])
print(' | '.join(f"[{text}] {look}" for text, look in made))
'@ | Set-Content $looks -Encoding utf8

function Show-Runs([string]$path) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open(), [Text.Encoding]::UTF8)
    try { $body = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
  } finally { $zip.Dispose() }
  $names = [Xml.XmlNamespaceManager]::new($body.NameTable)
  $names.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  $first = $body.SelectSingleNode('//w:body/w:p', $names)
  $mark = $first.SelectSingleNode('w:pPr', $names)
  "  saved, paragraph: $(if ($mark) { $mark.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
  foreach ($run in $first.SelectNodes('.//w:r', $names)) {
    $look = $run.SelectSingleNode('w:rPr', $names)
    $rtl = $run.SelectSingleNode('w:rPr/w:rtl', $names)
    $side = if ($rtl) { 'rtl' } else { 'ltr' }
    "  saved, run: $side [$($run.InnerText)]  $(if ($look) { $look.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
  }
}

function Put([string]$way, [string]$text) {      # at the start of the empty document in use
  $selection = $script:word.Selection
  switch ($way) {
    'typed'        { $selection.TypeText($text) }
    'typed-hebrew' { $script:word.KeyboardBidi(); "  keyboard: $($script:word.Keyboard())"; $selection.TypeText($text) }
    'keys-hebrew'  { $script:word.KeyboardBidi(); "  keyboard: $($script:word.Keyboard())"; foreach ($key in $text.ToCharArray()) { $selection.TypeText([string]$key) } }
    'keys-switching' {
      $on = ''; $told = @()
      foreach ($key in $text.ToCharArray()) {
        $wanted = if ($key -match '[\u05D0-\u05EA]') { 'Hebrew' } elseif ($key -match '[a-zA-Z]') { 'Latin' } else { $on }
        if ($wanted -and $wanted -ne $on) {
          if ($wanted -eq 'Hebrew') { $script:word.KeyboardBidi() } else { $script:word.KeyboardLatin() }
          $on = $wanted; $told += "$on $($script:word.Keyboard())"
        }
        $selection.TypeText([string]$key)
      }
      "  keyboards: $($told -join ', ')"
    }
    'inserted'     { $script:word.ActiveDocument.Range(0, 0).InsertAfter($text) }
    'pasted'       { Set-Clipboard -Value $text; $selection.PasteSpecial($false, $false, 0, $false, 2) }
    default        { throw "No way named $way" }
  }
}

$texts = @(
  @('number', $true, 'של 12 ועוד'),
  @('digit-before-latin', $true, 'סרט 3D ועוד'),
  @('numbers-and-stops', $true, "עמ' 5, 7-9 (ועוד 12)"),
  @('in-latin', $false, 'one של 12 two'),
  # letters of both kinds with digits, brackets, stops and an accent
  @('latin-words', $true, 'גופן abc def ועוד'),
  @('digits-after-latin', $true, 'גופן part 12 ועוד'),
  @('letter-digit', $true, 'גופן A4 ועוד'),
  @('digit-dash-letter', $true, 'גופן 3-D ועוד'),
  @('brackets-after-latin', $true, 'של abc (def) ועוד'),
  @('latin-in-brackets', $true, 'של (abc) ועוד'),
  @('stops-after-latin', $true, 'של abc, def. ועוד'),
  @('accent', $true, "cafe$([char]0x301) של"),
  @('hebrew-in-brackets-in-latin', $false, 'one של (לכל) two'),
  @('hebrew-words-in-latin', $false, 'one לכל שלום two'),
  @('numbers-both-sides-in-latin', $false, 'one 12 של 34 two')
)
foreach ($entry in $texts) {
  foreach ($way in 'typed', 'typed-hebrew', 'keys-hebrew', 'keys-switching', 'inserted', 'pasted') {
    $name = "$($entry[0])-$way"
    if ($Only -and $name -notmatch $Only) { continue }
    $script:way = $way; $script:isRightToLeft = $entry[1]; $script:text = $entry[2]
    $script:path = Join-Path $folder "$name.docx"
    Remove-Item $script:path -ErrorAction SilentlyContinue
    Invoke-WordCase $name -SaveAs $script:path {
      param($doc)
      $o = $script:word.Options; $o.AutoFormatAsYouTypeReplaceQuotes = $false; $o.AutoKeyboardSwitching = $false
      $c = $script:word.AutoCorrect; $c.CorrectSentenceCaps = $false; $c.CorrectKeyboardSetting = $false; $c.ReplaceText = $false
      # the look by the style, so what Word puts on a run itself is seen
      $font = $doc.Styles.Item(-1).Font
      $font.Name = 'Courier New'; $font.Size = 10; $font.Bold = 0; $font.NameBi = 'Arial'; $font.SizeBi = 20; $font.BoldBi = 1
      $doc.Paragraphs.Item(1).Format.ReadingOrder = if ($script:isRightToLeft) { 0 } else { 1 }
      $doc.Range(0, 0).Select()
      Put $script:way $script:text
      if ($script:way -notin 'typed', 'inserted', 'pasted') { $script:word.KeyboardLatin() }
      $held = $doc.Paragraphs.Item(1).Range.Text.TrimEnd("`r")
      "  $(if ($script:isRightToLeft) { 'right to left' } else { 'left to right' }), text [$held]$(if ($held -cne $script:text) { ' OTHER than the text put in' })"
      foreach ($at in 0..($held.Length - 1)) {
        if ($held[$at] -notmatch '[0-9]') { continue }
        $one = $doc.Range($at, $at + 1); $f = $one.Font
        "  COM, [$($one.Text)] at $at`: Name $($f.Name), NameBi $($f.NameBi), Size $($f.Size), SizeBi $($f.SizeBi), Bold $($f.Bold), BoldBi $($f.BoldBi), LanguageID $($one.LanguageID)"
      }
      $pdf = $script:path -replace '\.docx$', '.pdf'
      $doc.ExportAsFixedFormat($pdf, 17)
      $drawn = python $looks $pdf
      if ($LASTEXITCODE -or -not $drawn) { throw "the PDF was not read: $drawn" }
      "  drawn, left to right: $drawn"
    }
    if (Test-Path $script:path) { Show-Runs $script:path }
  }
}
Complete-WordCases

# Which runs does Word make of text of two directions, first of all of digits beside Hebrew: a right-to-left one (w:rtl: the look of the Hebrew, w:cs, w:szCs, w:bCs) or a left-to-right one of their own?
# Both are drawn in the same order (word-mixed-direction-probe.ps1, digits-in-hebrew), so only what Word saves tells. Each text is put in an empty document, one document a way:
#   typed            Selection.TypeText of all of it, the keyboard left as it is
#   typed-hebrew     the same with the Hebrew keyboard
#   keys-hebrew      a letter at a time, with the Hebrew keyboard
#   keys-switching   a letter at a time, the Latin keyboard for a Latin letter and the Hebrew one for a Hebrew letter: digits, spaces and stops by the keyboard that is on, as a writer does
#   inserted         Range.InsertAfter
#   pasted           plain text from the clipboard (wdPasteText)
# Second part, "into-...": Word opens a file with the runs named, types at a place in them (typed, typed-hebrew, keys-switching) and saves it: "-Only ^into-".
# Third part, "edit-...": the same after another edit, or beside the edge of a run: "-Only ^(start|edit)-".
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
  foreach ($first in $body.SelectNodes('//w:body/w:p', $names)) {
    $mark = $first.SelectSingleNode('w:pPr', $names)
    "  saved, paragraph: $(if ($mark) { $mark.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
    foreach ($run in $first.SelectNodes('.//w:r', $names)) {
      $look = $run.SelectSingleNode('w:rPr', $names)
      $rtl = $run.SelectSingleNode('w:rPr/w:rtl', $names)
      $side = if ($rtl) { 'rtl' } else { 'ltr' }
      "  saved, run: $side [$($run.InnerText)]  $(if ($look) { $look.InnerXml -replace ' xmlns:\w+="[^"]*"', '' })"
    }
  }
}

# a .docx of one paragraph with these runs (R: with w:rtl, L: without), the two looks as its defaults
function Write-Docx([string]$path, [bool]$isRightToLeft, [string[]]$runs) {
  Remove-Item $path -ErrorAction SilentlyContinue
  $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  $pkg = 'http://schemas.openxmlformats.org/package/2006'
  $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $type = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $body = -join ($runs | ForEach-Object {
      $look = if ($_.StartsWith('R:')) { '<w:rPr><w:rtl/></w:rPr>' } else { '' }
      "<w:r>$look<w:t xml:space=`"preserve`">$($_.Substring(2))</w:t></w:r>"
    })
  $direction = if ($isRightToLeft) { '<w:pPr><w:bidi/></w:pPr>' } else { '' }
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$type.document.main+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$type.settings+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$type.styles+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
    'word/settings.xml' = "<w:settings $ns><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat></w:settings>"
    'word/styles.xml' = "<w:styles $ns><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Courier New`" w:hAnsi=`"Courier New`" w:cs=`"Arial`"/><w:bCs/><w:sz w:val=`"20`"/><w:szCs w:val=`"40`"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/></w:style></w:styles>"
    'word/document.xml' = "<w:document $ns><w:body><w:p>$direction$body</w:p><w:sectPr/></w:body></w:document>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try {
    foreach ($part in $parts.Keys) {
      $writer = [IO.StreamWriter]::new($zip.CreateEntry($part).Open(), [Text.UTF8Encoding]::new($false))
      try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$part]) } finally { $writer.Dispose() }
    }
  } finally { $zip.Dispose() }
}

function Set-Typing {      # Word's own changes to what is typed are off
  $o = $script:word.Options; $o.AutoFormatAsYouTypeReplaceQuotes = $false; $o.AutoKeyboardSwitching = $false
  $o.ReplaceSelection = $true; $o.SmartCutPaste = $false; $o.AutoWordSelection = $false; $o.SmartParaSelection = $false
  $c = $script:word.AutoCorrect; $c.CorrectSentenceCaps = $false; $c.CorrectKeyboardSetting = $false; $c.ReplaceText = $false
}

function Show-Look($doc, [bool]$isRightToLeft, [string]$expected, [string]$pdf) {
  $held = $doc.Paragraphs.Item(1).Range.Text.TrimEnd("`r")
  "  $(if ($isRightToLeft) { 'right to left' } else { 'left to right' }), text [$held]$(if ($held -cne $expected) { ' OTHER than the text put in' })"
  foreach ($at in 0..($held.Length - 1)) {
    if ($held[$at] -notmatch '[0-9]') { continue }
    $one = $doc.Range($at, $at + 1); $f = $one.Font
    "  COM, [$($one.Text)] at $at`: Name $($f.Name), NameBi $($f.NameBi), Size $($f.Size), SizeBi $($f.SizeBi), Bold $($f.Bold), BoldBi $($f.BoldBi), LanguageID $($one.LanguageID)"
  }
  $doc.ExportAsFixedFormat($pdf, 17)
  $drawn = python $looks $pdf
  if ($LASTEXITCODE -or -not $drawn) { throw "the PDF was not read: $drawn" }
  "  drawn, left to right: $drawn"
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
  @('numbers-both-sides-in-latin', $false, 'one 12 של 34 two'),
  # no letter before the first digit, space or bracket; a bracket pair and a number with both letters round them
  @('start-number-latin', $true, '12 abc'),
  @('start-brackets', $true, '(abc) של'),
  @('start-number-hebrew', $true, '12 של'),
  @('start-number-latin-ltr', $false, '12 abc'),
  @('start-brackets-ltr', $false, '(abc) של'),
  @('start-number-hebrew-ltr', $false, '12 של'),
  @('start-digits-alone', $true, '12, 34'),
  @('start-pair-of-both', $true, 'abc (def של) ועוד'),
  @('start-pair-of-both-ltr', $false, 'של (לכל abc) two'),
  @('start-percent-ltr', $false, 'one של 5% two'),
  @('start-range-ltr', $false, 'one של 12-34, 5 two')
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
      Set-Typing
      # the look by the style, so what Word puts on a run itself is seen
      $font = $doc.Styles.Item(-1).Font
      $font.Name = 'Courier New'; $font.Size = 10; $font.Bold = 0; $font.NameBi = 'Arial'; $font.SizeBi = 20; $font.BoldBi = 1
      $doc.Paragraphs.Item(1).Format.ReadingOrder = if ($script:isRightToLeft) { 0 } else { 1 }
      $doc.Range(0, 0).Select()
      Put $script:way $script:text
      if ($script:way -notin 'typed', 'inserted', 'pasted') { $script:word.KeyboardLatin() }
      Show-Look $doc $script:isRightToLeft $script:text ($script:path -replace '\.docx$', '.pdf')
    }
    if (Test-Path $script:path) { Show-Runs $script:path }
  }
}

# typed into a file that has its runs already: the text's runs, the place, what is typed there
$files = @(
  @('digit-in-number', $true, @('R:של 12 ועוד'), 4, '9'),
  @('digit-after-number', $true, @('R:של 12 ועוד'), 5, '3'),
  @('digit-at-the-end', $true, @('R:של 12'), 5, '3'),
  @('latin-after-digit', $true, @('R:של 3 ועוד'), 4, 'D'),
  @('latin-after-latin', $true, @('R:של abc'), 6, ' def'),
  @('latin-in-latin', $true, @('R:של abc ועוד'), 4, 'x'),
  @('unflagged-in-word', $true, @('L:שלום ועוד'), 2, 'א'),
  @('unflagged-after', $true, @('L:שלום ועוד'), 9, ' עוד'),
  @('digits-after-unflagged-in-latin', $false, @('L:של'), 2, '12')
) | ForEach-Object { , (@("into-$($_[0])") + $_[1..4] + @('', 0, @('typed', 'typed-hebrew', 'keys-switching'))) }
# then with what is done first at the place, and to how many letters: delete, select (typed over), enter; or Replace All of a text by the one given
$some = 'typed', 'keys-switching', 'pasted'
$mixed = 'R:של ', 'L:abc', 'R: ועוד'
$files += @(
  @('edit-edge-digit', $true, $mixed, 6, '5', '', 0, $some),
  @('edit-edge-stop', $true, $mixed, 6, ',', '', 0, $some),
  @('edit-edge-digit-before-latin', $true, $mixed, 3, '5', '', 0, $some),
  @('edit-edge-bracket-before-latin', $true, $mixed, 3, '(', '', 0, $some),
  @('edit-edge-words', $true, $mixed, 6, ' def, ', '', 0, $some),
  @('edit-first-digit', $true, @('L:abc', 'R: של'), 0, '5', '', 0, $some),
  @('edit-first-space', $false, @('R:של', 'L: abc'), 0, ' ', '', 0, $some),
  @('edit-deleted-digit', $true, $mixed, 3, '5', 'delete', 3, $some),
  @('edit-deleted-space', $true, $mixed, 3, ' ', 'delete', 3, $some),
  @('edit-deleted-hebrew', $true, $mixed, 3, 'ב', 'delete', 3, $some),
  @('edit-deleted-first-digit', $true, @('L:abc', 'R: של'), 0, '5', 'delete', 3, $some),
  @('edit-deleted-all-digit', $true, @('L:abc'), 0, '5', 'delete', 3, $some),
  @('edit-over-digit', $true, $mixed, 3, '5', 'select', 3, $some),
  @('edit-over-stop', $true, $mixed, 3, '(', 'select', 3, $some),
  @('edit-over-hebrew', $true, $mixed, 3, 'בב 5', 'select', 3, $some),
  @('edit-over-both', $true, $mixed, 2, '5', 'select', 3, $some),
  @('edit-enter-digit', $true, $mixed, 5, '5', 'enter', 0, $some),
  @('edit-enter-edge-digit', $true, $mixed, 6, '5', 'enter', 0, $some),
  @('edit-enter-end-digit', $true, @('R:של ', 'L:abc'), 6, '5', 'enter', 0, $some),
  @('edit-enter-end-space-hebrew', $true, @('R:של ', 'L:abc'), 6, ' ב', 'enter', 0, $some),
  @('edit-replace-all-latin', $true, @('L:abc', 'R: ש ', 'L:def'), 0, 'x', 'replace', 'c ש', @('replaced')),
  @('edit-replace-all-digit', $true, $mixed, 0, '5', 'replace', 'abc', @('replaced')),
  @('edit-replace-all-words', $true, @('R:של בב ועוד'), 0, 'abc, def.', 'replace', 'בב', @('replaced')),
  @('edit-replace-all-number', $true, @('R:של 125 ועוד'), 0, '9', 'replace', '2', @('replaced'))
)
foreach ($entry in $files) {
  foreach ($way in $entry[7]) {
    $name = "$($entry[0])-$way"
    if ($Only -and $name -notmatch $Only) { continue }
    $script:way = $way; $script:isRightToLeft = $entry[1]; $script:at = $entry[3]; $script:typed = $entry[4]
    $before = -join ($entry[2] | ForEach-Object { $_.Substring(2) })
    $script:first = $entry[5]; $script:count = $entry[6]
    $script:text = switch ($entry[5]) {
      'enter'   { $before.Substring(0, $entry[3]) }
      'replace' { $before.Replace($entry[6], $entry[4]) }
      default   { $before.Remove($entry[3], $entry[6]).Insert($entry[3], $entry[4]) }
    }
    $script:source = Join-Path $folder "$name-before.docx"; $script:path = Join-Path $folder "$name.docx"
    Remove-Item $script:path -ErrorAction SilentlyContinue
    Write-Docx $script:source $entry[1] $entry[2]
    Invoke-WordCase $name {
      param($unused)
      Set-Typing
      $opened = $script:word.Documents.Open($script:source, $false, $false, $false)
      if ($null -eq $opened) { throw 'Word did not open the file' }
      if ($script:first -eq 'replace') {
        $find = $opened.Content.Find; $find.ClearFormatting(); $find.Replacement.ClearFormatting()
        $null = $find.Execute($script:count, $true, $false, $false, $false, $false, $true, 0, $false, $script:typed, 2)
      } else {
        $opened.Range($script:at, $script:at + $script:count).Select()
        if ($script:first -eq 'delete') { $null = $script:word.Selection.Delete() }
        if ($script:first -eq 'enter') { $script:word.Selection.TypeParagraph() }
        Put $script:way $script:typed
      }
      if ($script:way -ne 'typed') { $script:word.KeyboardLatin() }
      Show-Look $opened $script:isRightToLeft $script:text ($script:path -replace '\.docx$', '.pdf')
      $opened.SaveAs2($script:path, 16)
      $opened.Close(0)
    }
    "  before: $($entry[2] -join '|'), [$($entry[4])] put in at $($entry[3]) $(if ($entry[5]) { "after $($entry[5]) [$($entry[6])]" })"
    if (Test-Path $script:path) { Show-Runs $script:path }
  }
}
Complete-WordCases

# Where does Word break a line at a hyphen: between two Hebrew words (U+002D, the maqaf U+05BE, U+2010, an en dash), Hebrew beside Latin, and digits?
# Each text stands alone in a right-to-left (and a left-to-right) paragraph whose column is made narrower step by step; printed is each way Word has of cutting it into
# lines, from the wide column to the narrow one ("/" between lines). A break after the sign shows as "word- / word"; without one Word moves or cuts elsewhere.
# Ask: scripts/ask-word.sh scripts/word-hyphen-break-probe.ps1
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$hebrew = [string][char]0x05E1 + [char]0x05E4 + [char]0x05E8 + [char]0x05D9 + [char]0x05DD       # five letters
$other = [string][char]0x05D9 + [char]0x05DC + [char]0x05D3 + [char]0x05D9 + [char]0x05DD
$maqaf = [string][char]0x05BE; $hyphen = [string][char]0x2010; $dash = [string][char]0x2013
$short = [string][char]0x05D1                                                                       # a letter alone before the sign
$texts = [ordered]@{
  'Hebrew - Hebrew' = "$hebrew-$other"; 'Hebrew maqaf Hebrew' = "$hebrew$maqaf$other"; 'Hebrew U+2010 Hebrew' = "$hebrew$hyphen$other"; 'Hebrew en dash Hebrew' = "$hebrew$dash$other"
  'one letter - Hebrew' = "$short-$other"; 'Hebrew - Hebrew - Hebrew' = "$hebrew-$other-$hebrew"; 'Hebrew space - Hebrew' = "$hebrew -$other"
  'Hebrew - Latin' = "$hebrew-books"; 'Latin - Hebrew' = "books-$hebrew"; 'Hebrew maqaf Latin' = "$hebrew${maqaf}books"
  'Hebrew - digits' = "$hebrew-1234"; 'digits - Hebrew' = "1234-$hebrew"; 'Hebrew maqaf digits' = "$hebrew${maqaf}1234"; 'digits - digits' = '1234-5678'; 'Latin - Latin' = 'books-reads'
  'two words, the last joined' = "$other $hebrew-$other"; 'two words, the last joined by a maqaf' = "$other $hebrew$maqaf$other"
}
foreach ($way in 'rtl', 'ltr') { foreach ($name in $texts.Keys) {
  Invoke-WordCase "$name ($way)" {
    param($doc)
    $doc.Content.Text = $texts[$name]
    $paragraph = $doc.Paragraphs(1); $paragraph.ReadingOrder = $(if ($way -eq 'rtl') { 0 } else { 1 })
    $font = $doc.Content.Font; $font.Name = 'Arial'; $font.NameBi = 'Arial'; $font.Size = 20; $font.SizeBi = 20
    $setup = $doc.PageSetup; $width = $setup.PageWidth - $setup.LeftMargin - $setup.RightMargin
    $count = $doc.Characters.Count - 1; $seen = @()
    for ($column = 220; $column -ge 30; $column -= 10) {
      $paragraph.RightIndent = $width - $column
      $lines = ''; $last = $null
      foreach ($i in 0..($count - 1)) {
        $at = $doc.Range($i, $i); $line = "$($at.Information(3)).$($at.Information(10))"
        if ($null -ne $last -and $line -ne $last) { $lines += ' / ' }
        $last = $line; $lines += $doc.Range($i, $i + 1).Text
      }
      if ($seen -notcontains $lines) { $seen += $lines; "  $column pt: $lines" }
    }
    "  RightIndent $($paragraph.RightIndent), compatibility mode $($doc.CompatibilityMode)"
  }
} }
Complete-WordCases

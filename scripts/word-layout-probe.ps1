# Word's own Layout commands, through its object model (not the ribbon's buttons themselves), and text raised by a paragraph's style.
# Run: scripts/ask-word.sh scripts/word-layout-probe.ps1 --file test-data/page-setup/orient-disagrees-v1.docx --file test-data/raised-styles/raised-styles-v1.docx
#   columns: a section with a line between its columns, then TextColumns.SetCount: is the line kept, and what w:cols is written.
#   orient : sections whose w:orient disagrees with the paper's sides: what Word reads, and the w:pgSz it writes after nothing, a margin, a paper size, a turn.
#   raised : the height of the lines and the place of each paragraph where a style raises the text (superscript, subscript, w:position).
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$disagrees = (Resolve-Path "$PSScriptRoot/../test-data/page-setup/orient-disagrees-v1.docx").Path
$raised = (Resolve-Path "$PSScriptRoot/../test-data/raised-styles/raised-styles-v1.docx").Path
Add-Type -AssemblyName System.IO.Compression.FileSystem

# the elements of that name in the saved file's document.xml, in order
function Saved($document, [string]$name, [string]$element) {
  $path = Join-Path $out "$name.docx"
  $document.SaveAs2($path, 16)
  $copy = Join-Path $out "$name-read.docx"; Copy-Item $path $copy -Force
  $zip = [IO.Compression.ZipFile]::OpenRead($copy)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $n = 0
  foreach ($match in [regex]::Matches($xml, "<w:$element\b[^>]*/>|<w:$element\b.*?</w:$element>", 'Singleline')) { $n++; "  saved $element $n $($match.Value)" }
}
function Columns($setup) { $c = $setup.TextColumns; "  read: count $($c.Count) line $($c.LineBetween) even $($c.EvenlySpaced) spacing $($c.Spacing)" }

foreach ($line in -1, 0) { foreach ($count in 1, 2, 3) {
  Invoke-WordCase "columns: two with line $line, then $count" { param($doc)
    $doc.Content.Text = 'probe text'
    $setup = $doc.Sections.Item(1).PageSetup
    $setup.TextColumns.SetCount(2); $setup.TextColumns.LineBetween = $line
    Columns $setup
    $setup.TextColumns.SetCount($count)
    Columns $setup
    Saved $doc "columns-$($line + 1)-$count" 'cols'
  }
} }
Invoke-WordCase 'columns: two of different widths with a line, then two' { param($doc)
  $doc.Content.Text = 'probe text'
  $setup = $doc.Sections.Item(1).PageSetup
  $setup.TextColumns.SetCount(2); $setup.TextColumns.LineBetween = -1; $setup.TextColumns.EvenlySpaced = 0
  $setup.TextColumns.Item(1).Width = 100
  Columns $setup; Saved $doc 'columns-uneven-before' 'cols'
  $setup.TextColumns.SetCount(2)
  Columns $setup; Saved $doc 'columns-uneven-after' 'cols'
}
# one column in between: does the line come back?
Invoke-WordCase 'columns: two with a line, one, two' { param($doc)
  $doc.Content.Text = 'probe text'
  $setup = $doc.Sections.Item(1).PageSetup
  $setup.TextColumns.SetCount(2); $setup.TextColumns.LineBetween = -1; $setup.TextColumns.SetCount(1); Columns $setup; $setup.TextColumns.SetCount(2); Columns $setup
  Saved $doc 'columns-line-one-two' 'cols'
}

function Orient([string]$name, [scriptblock]$change) {
  Invoke-WordCase "orient: $name" {
    $document = $script:word.Documents.Open($disagrees, $false, $false)
    foreach ($n in 1..3) { $s = $document.Sections.Item($n).PageSetup; "  section $n read: orientation $($s.Orientation) paper $($s.PaperSize) $($s.PageWidth) x $($s.PageHeight)" }
    foreach ($n in 1..3) { & $change $document.Sections.Item($n).PageSetup }
    foreach ($n in 1..3) { $s = $document.Sections.Item($n).PageSetup; "  section $n now: orientation $($s.Orientation) paper $($s.PaperSize) $($s.PageWidth) x $($s.PageHeight) margins $($s.TopMargin) $($s.RightMargin) $($s.BottomMargin) $($s.LeftMargin)" }
    Saved $document "orient-$($name -replace '\W+', '-')" 'pgSz'
  }
}
Orient 'opened and saved' { param($s) }
Orient 'left margin' { param($s) $s.LeftMargin = 36 }
Orient 'paper A4' { param($s) $s.PaperSize = 7 }
Orient 'turned to landscape' { param($s) $s.Orientation = 1 }
Orient 'turned to portrait' { param($s) $s.Orientation = 0 }

Invoke-WordCase 'raised: lines by their place on the page' {
  $document = $script:word.Documents.Open($raised, $false, $false)
  $document.Repaginate()
  $n = 0
  foreach ($paragraph in $document.Paragraphs) {
    $n++; $range = $paragraph.Range; $tops = @(); $last = $null
    foreach ($w in $range.Words) { $top = $w.Information(6); if ($top -ne $last) { $tops += $top; $last = $top } }      # wdVerticalPositionRelativeToPage
    "  $n [$($range.Text.Substring(0, [Math]::Min(12, $range.Text.Length)).Trim())] style $($paragraph.Style.NameLocal) size $($range.Font.Size) position $($range.Font.Position) super $($range.Font.Superscript) sub $($range.Font.Subscript) tops $($tops -join ' ')"
  }
  $document.ExportAsFixedFormat((Join-Path $out 'raised-styles.pdf'), 17)
}
Complete-WordCases

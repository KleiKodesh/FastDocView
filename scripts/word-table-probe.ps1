# What the design of tables drawn by rows stands on (docs/paged-view/TABLE-ROWS-DESIGN.md), asked of real Word.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-table-probe.ps1, input harness = --table-edit (builds the harness this probe runs).
#   widths: tables Word itself saved (autofit to contents / to window, fixed, percent, a grid that does not match its rows, nested, right-to-left, one another program wrote):
#           w:tblGrid beside the widths Word gives by COM and those it shows (how far apart two cells' texts start); then a long word typed by us into a cell and saved
#   bands : a table style with row bands of other sizes; a row put in by us with the rows below left as they were in the file (their w:cnfStyle too), beside the row put in by Word
#   edge  : which rows Word keeps with the next when the first cell's paragraph asks, when only the second's does, and when all do; the borders at a page's edge (PDF in the artifact)
#   room  : the room a thick line takes: where the text of the cells beside and under it stands, across and down
# WIDTHS / BANDS / KEEP / ROOM lines are the answers; a difference is an answer, never a failure.
param([ValidateSet('all', 'widths', 'bands', 'edge', 'room')][string]$Part = 'all')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$long = 'Averylongwordthatneedsroom'

function Get-DocumentXml([string]$path) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); try { [xml]$reader.ReadToEnd() } finally { $reader.Dispose() } } finally { $zip.Dispose() }
}
function Open-Read([string]$path) { $script:word.Documents.Open($path, $false, $true, $false) }

# the rows of the table `table` (an w:tbl): each cell's width by the grid, in points
function Get-GridWidths($table, $ns) {
  $grid = @($table.SelectNodes('w:tblGrid/w:gridCol', $ns) | ForEach-Object { [double]$_.GetAttribute('w', $ns.LookupNamespace('w')) / 20 })
  foreach ($row in $table.SelectNodes('w:tr', $ns)) {
    $at = 0; $before = $row.SelectSingleNode('w:trPr/w:gridBefore', $ns); if ($before) { $at = [int]$before.val }
    , @(foreach ($cell in $row.SelectNodes('w:tc', $ns)) {
        $span = 1; $spanned = $cell.SelectSingleNode('w:tcPr/w:gridSpan', $ns); if ($spanned) { $span = [int]$spanned.val }
        $sum = 0; for ($i = $at; $i -lt $at + $span; $i++) { if ($i -lt $grid.Count) { $sum += $grid[$i] } }
        $at += $span; $sum })
  }
}

# prints a table's widths by the file's grid, by COM and as shown; `table` of Word, `xml` of the file
function Show-Widths([string]$name, $table, $xml, $ns) {
  $byGrid = @(Get-GridWidths $xml $ns); $worstCom = 0; $worstShown = 0; $level = $table.NestingLevel
  $rows = [ordered]@{}
  foreach ($cell in $table.Range.Cells) {
    if ($cell.NestingLevel -ne $level) { continue }
    $key = "row $($cell.RowIndex)"; if (-not $rows.Contains($key)) { $rows[$key] = @() }
    $start = $cell.Range.Paragraphs.Last.Range; $start.Collapse(1)      # the last one: a table in the cell stands before it
    $rows[$key] += , @([double]$cell.Width, [double]$start.Information(5))
    if ($rows[$key][-1][1] -lt 0) { throw 'Word does not say where a cell''s text starts' }
  }
  $isRtl = $table.Rows.TableDirection -eq 0      # its first cell is the rightmost: a cell is as wide as from its text to that of the cell before it
  foreach ($key in $rows.Keys) {
    $cells = $rows[$key]; $line = @(); $index = [int]$key.Substring(4)
    for ($i = 0; $i -lt $cells.Count; $i++) {
      $grid = if ($index - 1 -lt $byGrid.Count -and $i -lt $byGrid[$index - 1].Count) { $byGrid[$index - 1][$i] } else { -1 }
      $next = if ($isRtl) { $i - 1 } else { $i + 1 }      # the rightmost cell has none
      $shown = if ($next -ge 0 -and $next -lt $cells.Count) { $cells[$next][1] - $cells[$i][1] }
      $worstCom = [math]::Max($worstCom, [math]::Abs($grid - $cells[$i][0]))
      if ($null -ne $shown) { $worstShown = [math]::Max($worstShown, [math]::Abs($grid - $shown)) }
      $line += '{0:0.0} / {1:0.0} / {2}' -f $grid, $cells[$i][0], $(if ($null -eq $shown) { '-' } else { '{0:0.0}' -f $shown })
    }
    "  ${key}, points by grid / COM / shown: $($line -join ' | ')"
  }
  'WIDTHS {0}: {1}; the grid is off by {2:0.0} pt from COM, {3:0.0} pt from what is shown' -f $name, $(if ($worstShown -le 1 -and $worstCom -le 1) { 'the same' } else { 'OTHER' }), $worstCom, $worstShown
}
function Show-File([string]$name, [string]$path) {
  $xml = Get-DocumentXml $path; $ns = New-Object Xml.XmlNamespaceManager $xml.NameTable; $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  $doc = Open-Read $path
  try {
    $doc.Repaginate()
    $table = $doc.Tables.Item(1); $own = $xml.SelectSingleNode('//w:body/w:tbl', $ns)
    $width = $own.SelectSingleNode('w:tblPr/w:tblW', $ns); $layout = $own.SelectSingleNode('w:tblPr/w:tblLayout', $ns)
    "$name`: w:tblW $(if ($width) { "$($width.w) $($width.type)" }), w:tblLayout $(if ($layout) { $layout.type } else { 'none' })"
    Show-Widths $name $table $own $ns
    $inner = $own.SelectSingleNode('.//w:tc/w:tbl', $ns)
    if ($inner) { Show-Widths "$name (the table in its cell)" $table.Tables.Item(1) $inner $ns }
  } finally { $doc.Close(0) }
}

function Add-Table($doc, [int]$rows, [int]$columns) {
  $table = $doc.Tables.Add($doc.Content, $rows, $columns, 1, 0)
  for ($r = 1; $r -le $rows; $r++) { for ($c = 1; $c -le $columns; $c++) { $table.Cell($r, $c).Range.Text = "cell $r,$c" } }
  $table
}
# a file another program wrote: a grid of equal columns that says nothing of what is in them
function New-ForeignDocx([string]$path) {
  if (Test-Path $path) { Remove-Item $path }
  $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'; $w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  $rows = foreach ($row in @('a', 'some more words in the middle cell', 'c'), @('MARK', 'b', 'another cell with words')) { '<w:tr>' + (-join ($row | ForEach-Object { "<w:tc><w:tcPr/><w:p><w:r><w:t>$_</w:t></w:r></w:p></w:tc>" })) + '</w:tr>' }
  $parts = [ordered]@{
    '[Content_Types].xml' = "$head<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"/></Types>"
    '_rels/.rels' = "$head<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/document.xml' = "$head<w:document xmlns:w=`"$w`"><w:body><w:tbl><w:tblPr><w:tblW w:w=`"0`" w:type=`"auto`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2000`"/><w:gridCol w:w=`"2000`"/><w:gridCol w:w=`"2000`"/></w:tblGrid>$(-join $rows)</w:tbl><w:p/></w:body></w:document>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($part in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false))); $writer.Write($parts[$part]); $writer.Dispose() } } finally { $zip.Dispose() }
}
# our edits: <name>.docx -> <name>-ours.docx (FastDocView.Tests, DocxTableEditTest.WriteProbeEdits)
function Invoke-OurEdits([string]$pattern) {
  dotnet run -c Release --no-build --project FastDocView.Tests -- --table-probe $folder $pattern | Out-Host
  if ($LASTEXITCODE) { throw "the harness's edits: exit code $LASTEXITCODE" }
}

if ($Part -in 'all', 'widths') {
  $shapes = [ordered]@{
    'contents'   = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 2).Range.Text = 'MARK'; $t.Cell(1, 3).Range.Text = 'some more words here'; $t.AutoFitBehavior(1) }
    'contents-long' = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 1).Range.Text = 'MARK'; $t.Cell(1, 2).Range.Text = 'words that go on ' * 12; $t.Cell(3, 3).Range.Text = 'fewer words ' * 5; $t.AutoFitBehavior(1) }
    'window'     = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 2).Range.Text = 'MARK'; $t.Cell(1, 3).Range.Text = 'some more words here'; $t.AutoFitBehavior(2) }
    'fixed'      = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 1).Range.Text = 'MARK'; $t.AutoFitBehavior(0); $t.Columns.Item(1).Width = 60; $t.Columns.Item(2).Width = 120; $t.Columns.Item(3).Width = 200 }
    'percent'    = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 2).Range.Text = 'MARK'; $t.AllowAutoFit = $true; $t.PreferredWidthType = 2; $t.PreferredWidth = 60 }
    'uneven'     = { param($doc) $t = Add-Table $doc 4 3; $t.Cell(2, 2).Range.Text = 'MARK'; $t.AutoFitBehavior(0); $t.Cell(2, 1).Width = 170; $t.Cell(2, 2).Width = 55; $t.Cell(3, 1).Merge($t.Cell(3, 2)); $t.Cell(4, 3).Split(1, 2) }
    'nested'     = { param($doc) $t = Add-Table $doc 2 2; $t.Cell(2, 2).Range.Text = 'MARK'; $at = $t.Cell(1, 1).Range; $at.Collapse(1); $in = $doc.Tables.Add($at, 2, 2, 1, 1); $in.Cell(1, 1).Range.Text = 'in'; $in.Cell(1, 2).Range.Text = 'words in the table in the cell'; $t.AutoFitBehavior(1) }
    'contents-rtl' = { param($doc) $t = Add-Table $doc 3 3; $t.Cell(2, 2).Range.Text = 'MARK'; $t.Cell(1, 3).Range.Text = 'some more words here'; $t.Rows.TableDirection = 0; $t.AutoFitBehavior(1) }
  }
  foreach ($name in $shapes.Keys) { $make = $shapes[$name]; Invoke-WordCase "make $name" { param($doc) & $make $doc | Out-Null; $doc.Repaginate(); "tables $($doc.Tables.Count)" } -SaveAs (Join-Path $folder "grid-$name.docx") }
  $given = Join-Path $folder 'given-foreign.docx'; New-ForeignDocx $given
  Invoke-WordCase 'foreign as it is given' { param($doc) Show-File 'foreign, as given' $given }
  Invoke-WordCase 'foreign saved by Word' { param($doc)
    $opened = $script:word.Documents.Open($given, $false, $false, $false)
    try { $opened.Repaginate(); $opened.Saved = $false; $opened.SaveAs2((Join-Path $folder 'grid-foreign.docx'), 12) } finally { $opened.Close(0) } }
  Invoke-OurEdits 'grid-*.docx'
  foreach ($name in @($shapes.Keys) + 'foreign') {
    Invoke-WordCase "widths $name" { param($doc) Show-File $name (Join-Path $folder "grid-$name.docx") }
    # the grid of our file is the one from before the long word: does Word show it, or work the columns out again when it opens the file
    Invoke-WordCase "typed $name" { param($doc)
      $path = Join-Path $folder "grid-$name-ours.docx"
      $opened = Open-Read $path; try { if ($opened.Content.Text -cnotmatch $long) { throw 'the word typed is not in the file' } } finally { $opened.Close(0) }
      Show-File "$name, a long word typed by us" $path }
  }
}

# of each row: the first cell's look, which only its band, first row or last row gives
function Get-RowLooks($table) {
  for ($r = 1; $r -le $table.Rows.Count; $r++) { $f = $table.Cell($r, 1).Range.Font; "$($f.Size)$(if ($f.Bold) { 'b' })$(if ($f.Italic) { 'i' })$(if ($f.Underline) { 'u' })" }
}
function Get-RowMarks([string]$path) {
  $xml = Get-DocumentXml $path; $ns = New-Object Xml.XmlNamespaceManager $xml.NameTable; $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  foreach ($row in $xml.SelectNodes('//w:body/w:tbl/w:tr', $ns)) { $mark = $row.SelectSingleNode('w:trPr/w:cnfStyle', $ns); if ($mark) { "$($mark.val)" } else { '-' } }
}
if ($Part -in 'all', 'bands') {
  foreach ($size in 1, 2) {
    $name = "bands-$size"
    Invoke-WordCase "make $name" { param($doc)
      $style = $doc.Styles.Add('Bands', 3); $style.Table.RowStripe = $size
      $odd = $style.Table.Condition(2); $odd.Font.Size = 16; $odd.Font.Bold = 1
      $even = $style.Table.Condition(3); $even.Font.Size = 8; $even.Font.Italic = 1
      $first = $style.Table.Condition(0); $first.Font.Size = 20; $first.Font.Underline = 1
      $last = $style.Table.Condition(1); $last.Font.Size = 24; $last.Font.Underline = 1
      $t = Add-Table $doc 9 2; $t.Cell(4, 1).Range.Text = 'MARK'; $t.Style = 'Bands'
      $t.ApplyStyleHeadingRows = $true; $t.ApplyStyleLastRow = $true; $t.ApplyStyleRowBands = $true; $t.ApplyStyleFirstColumn = $false; $t.ApplyStyleLastColumn = $false
      "looks: $((Get-RowLooks $t) -join ' ')" } -SaveAs (Join-Path $folder "$name.docx")
  }
  Invoke-OurEdits 'bands-*.docx'
  foreach ($size in 1, 2) {
    $name = "bands-$size"; $source = Join-Path $folder "$name.docx"; $ours = Join-Path $folder "$name-ours.docx"
    Invoke-WordCase "row in $name" { param($doc)
      "  w:cnfStyle of the rows, the file:  $((Get-RowMarks $source) -join ' ')"
      "  w:cnfStyle of the rows, ours:      $((Get-RowMarks $ours) -join ' ')"
      $opened = $script:word.Documents.Open($ours, $false, $false, $false)
      try {
        $shown = (Get-RowLooks $opened.Tables.Item(1)) -join ' '; "  looks, our row, opened by Word: $shown"
        $again = Join-Path $folder "$name-ours-word.docx"; $opened.Saved = $false; $opened.SaveAs2($again, 12)
      } finally { $opened.Close(0) }
      "  w:cnfStyle of the rows, ours saved by Word: $((Get-RowMarks $again) -join ' ')"
      $opened = $script:word.Documents.Open($source, $false, $false, $false)
      try {
        $opened.Tables.Item(1).Cell(4, 1).Range.Select(); $script:word.Selection.InsertRowsBelow(1)
        $own = (Get-RowLooks $opened.Tables.Item(1)) -join ' '; "  looks, Word's own row:          $own"
      } finally { $opened.Close(0) }
      "BANDS ${name}: $(if ($shown -eq $own) { 'the same' } else { 'OTHER' })" }
  }
}

if ($Part -in 'all', 'edge') {
  function Get-RowPages($doc) { $doc.Repaginate(); foreach ($row in $doc.Tables.Item(1).Rows) { $at = $row.Cells.Item(1).Range; $at.Collapse(1); [int]$at.Information(3) } }
  foreach ($cells in 'none', 'first', 'second', 'all') {
    Invoke-WordCase "keep $cells" -Seconds 240 { param($doc)
      $t = Add-Table $doc 60 2; $pages = @(Get-RowPages $doc); $break = $pages.IndexOf(2)      # rows from 0: the first of page 2
      if ($break -lt 2) { throw "no page break in the table: $($pages -join ' ')" }
      # the row before the break asks to stay with the one after it
      if ($cells -in 'first', 'all') { $t.Cell($break, 1).Range.ParagraphFormat.KeepWithNext = -1 }
      if ($cells -in 'second', 'all') { $t.Cell($break, 2).Range.ParagraphFormat.KeepWithNext = -1 }
      "KEEP ${cells}: page 2 starts at row $($break + 1), then at row $(@(Get-RowPages $doc).IndexOf(2) + 1)" }
  }
  foreach ($header in $false, $true) {
    Invoke-WordCase "border header=$header" -Seconds 240 { param($doc)
      # top line red, between rows blue, bottom green, 3 pt: what stands at the end of page 1 and at the start of page 2 is seen in the PDF
      $t = Add-Table $doc 60 2
      foreach ($side in @(-1, 255), @(-5, 16711680), @(-3, 32768)) { $b = $t.Borders.Item($side[0]); $b.LineStyle = 1; $b.LineWidth = 24; $b.Color = $side[1] }
      $t.Rows.Item(1).HeadingFormat = if ($header) { -1 } else { 0 }
      "pages of the rows: $((Get-RowPages $doc) -join ' ')"
      $doc.ExportAsFixedFormat((Join-Path $folder "border-header-$header.pdf"), 17) }
  }
}
if ($Part -in 'all', 'room') {
  # where each cell's text starts on the page, across / down, in points
  function Get-TextPlaces($table) {
    foreach ($row in $table.Rows) { "  row $($row.Index): " + (($row.Cells | ForEach-Object { $at = $_.Range; $at.Collapse(1); '{0:0.00} / {1:0.00}' -f [double]$at.Information(5), [double]$at.Information(6) }) -join ' | ') }
  }
  function Set-Line($borders, [int]$side, [int]$width, [int]$style = 1, [int]$color = 0) { $b = $borders.Item($side); $b.LineStyle = $style; if ($style -eq 1) { $b.LineWidth = $width }; $b.Color = $color }
  foreach ($case in 'thin', 'thick everywhere', 'thick under one cell', 'thick over one cell', 'thick beside one cell') {
    Invoke-WordCase "room $case" { param($doc)
      $t = Add-Table $doc 5 3
      foreach ($side in -1, -2, -3, -4, -5, -6) { Set-Line $t.Borders $side $(if ($case -eq 'thick everywhere') { 48 } else { 4 }) }
      if ($case -like '*under*') { Set-Line $t.Cell(2, 2).Borders -3 48 }
      if ($case -like '*over*') { Set-Line $t.Cell(3, 2).Borders -1 48 }
      if ($case -like '*beside*') { Set-Line $t.Cell(2, 2).Borders -4 48 }
      $doc.Repaginate(); "ROOM ${case}: (6 pt where thick, else 0.5)"; Get-TextPlaces $t }
  }
}
Complete-WordCases

# A content control put in, or taken off, with tracking on: where Word writes the ends of its marks (customXmlInsRange, customXmlDelRange), in a line, around a cell's paragraphs and around paragraphs; and what it leaves when a cell with
# one of them is emptied, typed over, or text around one end goes.
#   scripts/ask-word.sh scripts/word-tracked-control-probe.ps1 --limit 6
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$dir = Join-Path (Get-Location) 'control'; [void](New-Item -ItemType Directory -Force $dir); $script:n = 0
function Marks($d) {
  $script:n++; $out = Join-Path $dir "s$($script:n).docx"; $d.SaveAs2($out, 16); $d.Close(0)
  $zip = [IO.Compression.ZipFile]::OpenRead($out); $r = New-Object IO.StreamReader ($zip.GetEntry('word/document.xml').Open()); $xml = $r.ReadToEnd(); $r.Close(); $zip.Dispose()
  $x = $xml -replace '(?s)^.*<w:body>', '' -replace '(?s)<w:sectPr.*$', ''
  (([regex]::Matches($x, '<w:(tc|p|sdt|sdtContent|ins|del)(?=[ >])[^>]*>|</w:(tc|p|sdt|sdtContent|ins|del)>|<w:customXml\w*[^>]*>|<w:(t|delText)[ >][^<]*') | ForEach-Object { $_.Value -replace ' w:(rsid\w*|date|author|space)="[^"]*"', '' -replace ' (w14|xml):\w+="[^"]*"', '' -replace '<w:(t|delText)[^>]*>', '' -replace '<(/?)w:', '<$1' }) -join '') }
function New-One {
  $d = $word.Documents.Add(); $d.TrackRevisions = $false; $d.Content.Text = "xx`rtable`ryy`rzz"
  $t = $d.Tables.Add($d.Paragraphs(2).Range, 1, 3); $t.Cell(1, 1).Range.Text = "one`rtwo"; $t.Cell(1, 2).Range.Text = 'mid'; $t.Cell(1, 3).Range.Text = 'last'; $d }
$places = [ordered]@{
  'in the line of a cell'      = { param($d) $r = $d.Tables(1).Cell(1, 1).Range.Paragraphs(1).Range; $d.Range($r.Start + 1, $r.Start + 2) }
  'a paragraph of a cell'      = { param($d) $d.Tables(1).Cell(1, 1).Range.Paragraphs(1).Range }
  'the content of a cell'      = { param($d) $r = $d.Tables(1).Cell(1, 1).Range; $d.Range($r.Start, $r.End - 1) }
  'a cell'                     = { param($d) $d.Tables(1).Cell(1, 1).Range }
  'two cells'                  = { param($d) $d.Range($d.Tables(1).Cell(1, 1).Range.Start, $d.Tables(1).Cell(1, 2).Range.End) }
  'the table'                  = { param($d) $d.Tables(1).Range }
  'the text before and the table' = { param($d) $d.Range(0, $d.Tables(1).Range.End) } }
$whats = [ordered]@{
  'cell 1 emptied'   = { param($d) $d.Tables(1).Cell(1, 1).Range.Select(); [void]$word.Selection.Delete() }
  'cell 1 typed over' = { param($d) $d.Tables(1).Cell(1, 1).Range.Select(); $word.Selection.TypeText('Q') }
  'cell 2 emptied'   = { param($d) $d.Tables(1).Cell(1, 2).Range.Select(); [void]$word.Selection.Delete() }
  'cell 3 emptied'   = { param($d) $d.Tables(1).Cell(1, 3).Range.Select(); [void]$word.Selection.Delete() }
  'two cells emptied' = { param($d) $d.Range($d.Tables(1).Cell(1, 1).Range.Start, $d.Tables(1).Cell(1, 2).Range.End).Select(); [void]$word.Selection.Delete() } }
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($taken in $false, $true) { foreach ($place in $places.Keys) {
    function Made { $d = New-One; $r = & $places[$place] $d
      if ($taken) { $c = $d.ContentControls.Add(0, $r); $d.TrackRevisions = $true; $c.Delete($false) } else { $d.TrackRevisions = $true; [void]$d.ContentControls.Add(0, $r) }
      $d.TrackRevisions = $false; $d }
    $name = "$place, $(if ($taken) { 'taken off' } else { 'put in' })"
    try { $d = Made; "== $name :: revisions $($d.Revisions.Count), controls $($d.ContentControls.Count) :: $(Marks $d)" } catch { "== $name :: ERROR $($_.Exception.Message -replace '\s+', ' ')"; continue }
    foreach ($what in $whats.Keys) { try { $d = Made; $d.Activate(); & $whats[$what] $d; "  $what :: controls $($d.ContentControls.Count) :: $(Marks $d)" } catch { "  $what :: ERROR $($_.Exception.Message -replace '\s+', ' ')" } }
  } }
} finally { $word.Quit(0) }

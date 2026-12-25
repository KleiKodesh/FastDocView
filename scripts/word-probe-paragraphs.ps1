# What the probes of a deletion share (word-delete-content-probe.ps1, word-delete-marks-probe.ps1): a part's text, its paragraphs in short, a place by its text.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Read-Part([string]$path, [string]$part = 'word/document.xml') {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $reader = New-Object IO.StreamReader $zip.GetEntry($part).Open(); $xml = $reader.ReadToEnd(); $reader.Dispose(); $xml } finally { $zip.Dispose() }
}

# the paragraphs of a saved document.xml, short: a drawing by its id, a bookmark by its name (Word numbers them anew), no session ids
function Get-Lines([string]$path) {
  $xml = (Read-Part $path) -replace '(?s)^.*?<w:body>', '' -replace '(?s)<mc:AlternateContent>.*?<wp:docPr id="(\d+)".*?</mc:AlternateContent>', '[SHAPE $1]' -replace '(?s)<w:drawing>.*?<wp:docPr id="(\d+)".*?</w:drawing>', '[PICTURE $1]'
  $xml = $xml -replace ' (w:rsid\w*|w14:paraId|w14:textId|xml:space)="[^"]*"', '' -replace '<w:proofErr[^>]*>', '' -replace '<w:rPr>.*?</w:rPr>', '' -replace '<w:lang [^>]*>', ''
  foreach ($mark in [regex]::Matches($xml, '<w:bookmarkStart w:id="(\d+)" w:name="([^"]*)"[^>]*>')) { $xml = $xml.Replace($mark.Value, "[START $($mark.Groups[2].Value)]").Replace("<w:bookmarkEnd w:id=`"$($mark.Groups[1].Value)`"/>", "[END $($mark.Groups[2].Value)]") }
  $xml = $xml -replace '(<w:p[ >]|<w:p/>|</?w:sdtContent>|<w:sectPr)', "`n`$1"
  @($xml -split "`n" | Where-Object { $_ })
}
function Get-Place($doc, [string]$marker) {      # "te|xt"
  $bar = $marker.IndexOf('|'); $text = $marker.Remove($bar, 1)
  $range = $doc.Content; $range.Find.MatchCase = $true
  if (-not $range.Find.Execute($text)) { throw "'$text' is not found by Word" }
  $range.Start + $bar
}
function Shown([string]$text) { $text -replace "`r", '|' -replace '[\x00-\x1f]', '^' }

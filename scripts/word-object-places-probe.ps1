# Where Word puts an object that does not fit its page or stands beside a paragraph's or a row's second part: prints each document of make-object-cases.py, and tells the object's page and place.
#   python scripts/make-object-cases.py cases; scripts/ask-word.sh scripts/word-object-places-probe.ps1 --file cases --limit 15
# -Saved: Word saves each as .docx, .doc and .rtf first, opens that and prints it (<case>.<format>.pdf), and the anchor it wrote in the .docx is told.
param([switch]$Saved)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
function Show-Places($doc) { foreach ($shape in $doc.Shapes) { "  anchor on page $($shape.Anchor.Information(3)), $($doc.ComputeStatistics(2)) pages; left $($shape.Left) from $($shape.RelativeHorizontalPosition), top $($shape.Top) from $($shape.RelativeVerticalPosition), mode $($doc.CompatibilityMode), layout in cell $($shape.LayoutInCell), wrap $($shape.WrapFormat.Type) (3 in front, 5 behind)" } }
foreach ($file in Get-ChildItem -Path (Join-Path (Split-Path $PSScriptRoot) 'cases') -File | Sort-Object Name) {
  Invoke-WordCase $file.BaseName {
    param($doc)
    $doc.Close(0)
    $formats = if ($Saved) { 'docx', 'doc', 'rtf' } else { '' }
    foreach ($format in $formats) {
      $doc = $script:word.Documents.Open($file.FullName, $false, $true, $false); $name = $file.BaseName
      if ($format) {
        $name = "$name.$format"; $path = Join-Path $out $name
        $doc.SaveAs2($path, @{ docx = 12; doc = 0; rtf = 6 }[$format]); $doc.Close(0); $doc = $script:word.Documents.Open($path, $false, $true, $false); "  saved as ${format}:"
      }
      $doc.ExportAsFixedFormat((Join-Path $out "$name.pdf"), 17); Show-Places $doc; $doc.Close(0)
      if ($format -eq 'docx') {
        $zip = [IO.Compression.ZipFile]::OpenRead($path)
        try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); [regex]::Matches($reader.ReadToEnd(), '<wp:anchor [^>]*>|<wp:position[HV].*?</wp:position[HV]>') | ForEach-Object { "    $($_.Value -replace ' (wp14:\w+|dist\w)="\w*"', '')" }; $reader.Dispose() } finally { $zip.Dispose() }
      }
    }
    $script:word.Documents.Add() | Out-Null
  }
}
Complete-WordCases

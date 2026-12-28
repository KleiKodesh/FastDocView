# The files --header-edit writes (TestOutput/headers-word) opened by real Word and by LibreOffice, without repair, each printed to a PDF: what every page's header
# and footer show must be what headers-expected.txt says ("file|page 1|page 2|..."; "-" none of the words). Asserted for both programs.
# Run: a step of docx-package-save.yml, or scripts/ask-word.sh scripts/word-headers-check.ps1 --at <branch> --harness '--header-edit' --limit 30.
param([string]$Folder = 'TestOutput/headers-word')
$ErrorActionPreference = 'Stop'
$from = (Resolve-Path $Folder).Path
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$toText = @((Get-Command pdftotext -ErrorAction SilentlyContinue).Source, 'C:\Program Files\Git\mingw64\bin\pdftotext.exe') | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if (-not $toText) { choco install xpdf-utils -y --no-progress | Out-Null; $toText = (Get-Command pdftotext).Source }
$office = 'C:\Program Files\LibreOffice\program\soffice.com'
if (-not (Test-Path $office)) { choco install libreoffice-fresh -y --no-progress | Out-Null }
if (-not (Test-Path $office)) { throw 'LibreOffice is not installed.' }

$words = '\b(head[AB]|even[AB]|first[AB]|boxed|foot \d+ of \d+)\b|\b\d+\.(?=\s|$)'      # (and a list item's number)
function PagesOf([string]$pdf) {
  $text = & $toText -enc UTF-8 -layout $pdf - | Out-String
  $pages = $text.TrimEnd() -split "`f"
  @($pages | ForEach-Object { $found = [regex]::Matches(($_ -replace '\s+', ' '), $words) | ForEach-Object { $_.Value }; if ($found) { $found -join ' ' } else { '-' } })
}
$script:made = 0; $script:asked = 0
function Check([string]$program, [string]$file, [string[]]$expected, [scriptblock]$print) {
  $script:asked++; $name = "$program $file"
  try {
    $pdf = Join-Path $out "$program-$([IO.Path]::GetFileNameWithoutExtension($file)).pdf"
    & $print (Join-Path $from $file) $pdf
    $shown = @(PagesOf $pdf)
    # the words of a page are compared without their order: a box may be printed before the text beside it
    $sorted = { param($pages) ($pages | ForEach-Object { ($_ -split ' ' | Sort-Object) -join ' ' }) -join ' | ' }
    "${name}: $($shown -join ' | ')"
    if ((& $sorted $shown) -cne (& $sorted $expected)) { throw "expected $($expected -join ' | ')" }
    $script:made++; "CASE $name made"
  } catch { "CASE $name FAILED: $($_.Exception.Message)" }
}
$cases = @(Get-Content (Join-Path $from 'headers-expected.txt') | Where-Object { $_ })
if (-not $cases) { throw 'headers-expected.txt holds no files.' }
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

$script:asked++
try { & (Join-Path $PSScriptRoot 'openxml-validate.ps1') -Folder $from -Pattern 'headers-*.docx'; $script:made++; 'CASE schema made' } catch { "CASE schema FAILED: $($_.Exception.Message)" }

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0; Start-Sleep 2
$own = Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1 -ExpandProperty Id
"Word $($word.Version) build $($word.Build)"
try {
  foreach ($case in $cases) {
    $file, $expected = $case -split '\|'
    Check 'Word' $file $expected { param($path, $pdf)
      $doc = $word.Documents.Open($path, $false, $false, $false)       # DisplayAlerts 0: a damaged file makes Open throw
      try {
        $doc.ExportAsFixedFormat($pdf, 17)
        if ($path -match 'drawings') {
          # which ids Word itself gives the copies' drawings when it saves (told, not asserted)
          $again = Join-Path $out 'headers-drawings-by-word.docx'; $doc.SaveAs2($again, 16)
        }
      } finally { $doc.Close(0) }
    }
  }
} finally {
  try { $word.Quit(0) } catch { }
  Start-Sleep 2
  if ($own) { Stop-Process -Id $own -Force -ErrorAction SilentlyContinue }   # only the one this script started
}
foreach ($package in (Join-Path $from 'headers-drawings.docx'), (Join-Path $out 'headers-drawings-by-word.docx')) {
  if (-not (Test-Path $package)) { continue }
  $zip = [IO.Compression.ZipFile]::OpenRead($package)
  try {
    foreach ($entry in $zip.Entries | Where-Object FullName -match '^word/header\d+\.xml$' | Sort-Object FullName) {
      $reader = [IO.StreamReader]::new($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose()
      "ids $([IO.Path]::GetFileName($package)) $($entry.FullName): $(([regex]::Matches($xml, 'docPr id="\d+"|<v:shape id="[^"]*"( o:spid="[^"]*")?') | ForEach-Object Value) -join ', ')"
    }
  } finally { $zip.Dispose() }
}

$env:SAL_DISABLE_PRINTERLIST = '1'; $env:SAL_DISABLE_DEFAULTPRINTER = '1'
$loProfile = 'file:///' + ((Join-Path $PWD 'lo-profile-headers') -replace '\\', '/')
foreach ($case in $cases) {
  $file, $expected = $case -split '\|'
  Check 'LibreOffice' $file $expected { param($path, $pdf)
    $folder = Join-Path $out 'lo'; New-Item -ItemType Directory -Force $folder | Out-Null
    & $office "-env:UserInstallation=$loProfile" --headless --invisible --norestore --nologo --convert-to pdf --outdir $folder $path 2>&1 | Out-Null
    $printed = Join-Path $folder ([IO.Path]::GetFileNameWithoutExtension($path) + '.pdf')
    if (-not (Test-Path $printed)) { throw 'no PDF written: the file was not opened' }
    Move-Item $printed $pdf -Force
  }
}
"CASES made $($script:made) of $($script:asked)"
if ($script:made -ne $script:asked) { exit 1 }

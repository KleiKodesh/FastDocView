# The Open XML SDK's validator (Word's own schemas, element order and types) on .docx files we wrote: any error in a file fails.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/openxml-validate.ps1 -Pattern <files>, input harness = the
# mode that writes them.
param([string]$Pattern = 'indent-*.docx', [string]$Folder = 'TestOutput/package-save', [string]$Version = '3.3.0')
$ErrorActionPreference = 'Stop'
$packages = Join-Path ([IO.Path]::GetTempPath()) "openxml-sdk-$Version"
foreach ($name in 'documentformat.openxml.framework', 'documentformat.openxml') {
  $to = Join-Path $packages $name
  if (-not (Test-Path $to)) {
    New-Item -ItemType Directory -Force $to | Out-Null
    Invoke-WebRequest "https://api.nuget.org/v3-flatcontainer/$name/$Version/$name.$Version.nupkg" -OutFile "$to.zip"
    Expand-Archive "$to.zip" $to
  }
  Add-Type -Path (Get-ChildItem (Join-Path $to 'lib/net8.0/*.dll')).FullName
}
$files = @(Get-ChildItem (Join-Path $Folder $Pattern))
if (-not $files) { throw "No file $Folder/$Pattern" }
$wrong = 0
foreach ($file in $files) {
  $document = [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open($file.FullName, $false)
  try {
    $validator = New-Object DocumentFormat.OpenXml.Validation.OpenXmlValidator ([DocumentFormat.OpenXml.FileFormatVersions]::Microsoft365)
    $errors = @($validator.Validate($document))
    foreach ($e in $errors | Select-Object -First 20) { "      $($e.Part.Uri) $($e.Path.XPath): $($e.Description)" }
    "$(if ($errors) { 'FAIL' } else { 'PASS' })  $($file.Name): $($errors.Count) schema errors"
    if ($errors) { $wrong++ }
  } finally { $document.Dispose() }
}
if ($wrong) { throw "$wrong of $($files.Count) files break the schema" }
"Schema: PASS ($($files.Count) files)"

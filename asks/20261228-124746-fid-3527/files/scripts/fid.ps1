param([string]$Step, [string]$Only = '.')
$folder = 'test-data/word-edit-fidelity'
New-Item -ItemType Directory -Force probe-out, TestOutput/edit-fidelity | Out-Null
$rest = @{ Step = $Step; Folder = $folder }
if ($Step -ne 'sources') { $rest.Out = 'TestOutput/edit-fidelity'; $rest.Only = $Only }
. $PSScriptRoot/word-edit-fidelity.ps1 @rest
if ($Step -eq 'sources') { Copy-Item "$folder/*-word.docx" probe-out } else { Copy-Item TestOutput/edit-fidelity/case* probe-out -Recurse }

# Proves scripts/word-watch.ps1 on real Word (word-automation-probe.yml): a call that never returns (a dialog in a hidden Word) and a script that stands still are both
# stopped, made once more, left out, and the steps after them made. Red by design: "CASES made 3 of 5".
param([int]$From = -1, [string]$Folder)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-watch.ps1"
$names = 'plain', 'a dialog nobody sees', 'after the dialog', 'the script stands still', 'after the script'
if ($From -lt 0) { Invoke-Watched -Names $names -Folder (Join-Path (Get-Location).Path 'probe-out') -Seconds 10; return }
Start-Steps -From $From -Folder $Folder
while (($number = Next-Step) -lt $names.Count) {
  "================ CASE $($names[$number])"
  Set-Beat 'new document'; $doc = $script:word.Documents.Add(); $doc.Content.Text = 'words'
  if ($number -eq 1) { Set-Beat 'dialog'; $null = $script:word.Dialogs.Item(174).Show() }      # wdDialogFormatFont
  if ($number -eq 3) { Set-Beat 'stands still'; Start-Sleep 600 }
  Set-Beat 'close'; "  $($doc.Content.Text.Trim())"; $doc.Close(0)
  "CASE $($names[$number]) made"
}
Stop-Steps

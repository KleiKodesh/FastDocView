$ErrorActionPreference = 'Continue'
Get-ChildItem env: | Where-Object Name -match 'HARNESS|TEST' | ForEach-Object { "$($_.Name)=$($_.Value)" }
$dll = Get-ChildItem -Path (Split-Path $PSScriptRoot), $PWD, (Split-Path $PSScriptRoot -Parent | Split-Path) -Recurse -Filter 'FastDocView.Tests.dll' -ErrorAction SilentlyContinue | Where-Object FullName -match 'bin' | Select-Object -First 1
if ($env:HARNESS) { $dll = Get-Item $env:HARNESS }
"dll $($dll.FullName)"
if ($dll) { & dotnet $dll.FullName --smartart 2>&1 | Select-String 'japanese|gothic|PASSED|FAILURE' | ForEach-Object { "OUT $_" } }
Get-ChildItem "$env:LOCALAPPDATA\Microsoft\FontCache\4\CloudFonts" -ErrorAction SilentlyContinue | ForEach-Object { "CLOUD $($_.Name)" }

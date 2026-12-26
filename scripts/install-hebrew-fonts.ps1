# The Windows Hebrew fonts (David, Miriam, FrankRuehl, ...) on the runner: 11 to 19 minutes, so beside other steps (beside.ps1).
$ErrorActionPreference = 'Stop'
$capability = 'Language.Fonts.Hebr~~~und-HEBR~0.0.1.0'
$result = Add-WindowsCapability -Online -Name $capability
"restart needed: $($result.RestartNeeded)"
$state = (Get-WindowsCapability -Online -Name $capability).State
"the Hebrew fonts: $state"
if ($state -ne 'Installed') { Write-Output '::error::The Windows Hebrew fonts could not be installed'; exit 1 }

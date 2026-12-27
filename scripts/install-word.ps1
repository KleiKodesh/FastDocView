# Word on the runner, from the Office Deployment Tool, not activated: about two minutes, so beside other steps (beside.ps1).
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force odt | Out-Null
Invoke-WebRequest https://officecdn.microsoft.com/pr/wsus/setup.exe -OutFile odt\setup.exe
@'
<Configuration>
  <Add OfficeClientEdition="64" Channel="PerpetualVL2024">
    <Product ID="ProPlus2024Volume">
      <Language ID="en-us" />
      <ExcludeApp ID="Access" /><ExcludeApp ID="Excel" /><ExcludeApp ID="Lync" />
      <ExcludeApp ID="OneDrive" /><ExcludeApp ID="OneNote" /><ExcludeApp ID="Outlook" />
      <ExcludeApp ID="PowerPoint" /><ExcludeApp ID="Publisher" />
    </Product>
  </Add>
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="0" />
  <Updates Enabled="FALSE" />
</Configuration>
'@ | Set-Content odt\config.xml
$p = Start-Process odt\setup.exe -ArgumentList '/configure', 'odt\config.xml' -Wait -PassThru
if ($p.ExitCode -ne 0) { throw "Office Deployment Tool: exit code $($p.ExitCode)" }

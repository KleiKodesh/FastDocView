# The Windows Hebrew fonts (David, Miriam, FrankRuehl, ...) on the runner, by .github/actions/windows-hebrew-fonts. For development and tests only.
#   install-hebrew-fonts.ps1                 installs them (11 to 19 minutes, so beside other steps: beside.ps1), and copies what was added to $env:HEBREW_FONTS_KEPT when set
#   install-hebrew-fonts.ps1 -Kept <folder>  puts back what such an installation added: the files, their names in the registry
param([string]$Kept)
$ErrorActionPreference = 'Stop'
$capability = 'Language.Fonts.Hebr~~~und-HEBR~0.0.1.0'
$names = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'
$fonts = Join-Path $env:WINDIR 'Fonts'
function Registered { $all = @{}; (Get-Item $names).Property | ForEach-Object { $all[$_] = (Get-ItemProperty $names).$_ }; $all }

if ($Kept) {
  $added = Get-Content (Join-Path $Kept 'names.json') -Raw | ConvertFrom-Json -AsHashtable
  Add-Type -Namespace Win -Name Fonts -MemberDefinition '[DllImport("gdi32.dll", CharSet = CharSet.Unicode)] public static extern int AddFontResourceW(string file); [DllImport("user32.dll")] public static extern IntPtr SendMessageTimeoutW(IntPtr window, uint message, IntPtr w, IntPtr l, uint flags, uint wait, out IntPtr answer);'
  foreach ($name in $added.Keys) {
    $file = Join-Path $fonts $added[$name]
    Copy-Item (Join-Path $Kept $added[$name]) $file -Force
    New-ItemProperty $names -Name $name -Value $added[$name] -PropertyType String -Force | Out-Null
    if ([Win.Fonts]::AddFontResourceW($file) -eq 0) { throw "$file is no font for Windows" }
  }
  # the service DirectWrite (Chromium, Word) asks: it reads the names again
  Restart-Service FontCache -Force
  $answer = [IntPtr]::Zero
  [Win.Fonts]::SendMessageTimeoutW([IntPtr]0xffff, 0x1D, [IntPtr]::Zero, [IntPtr]::Zero, 2, 1000, [ref]$answer) | Out-Null      # WM_FONTCHANGE
  "the Hebrew fonts: $($added.Count) put back"
} else {
  $before = Registered
  $result = Add-WindowsCapability -Online -Name $capability
  "restart needed: $($result.RestartNeeded)"
  $state = (Get-WindowsCapability -Online -Name $capability).State
  "the Hebrew fonts: $state"
  if ($state -ne 'Installed') { Write-Output '::error::The Windows Hebrew fonts could not be installed'; exit 1 }
  if ($env:HEBREW_FONTS_KEPT) {
    $added = @{}; $now = Registered
    foreach ($name in $now.Keys) { if (-not $before.ContainsKey($name)) { $added[$name] = $now[$name] } }
    New-Item -ItemType Directory -Force $env:HEBREW_FONTS_KEPT | Out-Null
    foreach ($file in $added.Values) { Copy-Item (Join-Path $fonts $file) $env:HEBREW_FONTS_KEPT }
    $added | ConvertTo-Json | Set-Content (Join-Path $env:HEBREW_FONTS_KEPT 'names.json')
    "kept: $($added.Count) names, $([int]((Get-ChildItem $env:HEBREW_FONTS_KEPT | Measure-Object Length -Sum).Sum / 1KB)) KB"
  }
}
# what the pages ask for by name is there
Add-Type -AssemblyName System.Drawing
$there = (New-Object System.Drawing.Text.InstalledFontCollection).Families.Name
$missing = 'David', 'FrankRuehl', 'Miriam', 'Miriam Fixed', 'Narkisim', 'Aharoni', 'Levenim MT', 'Rod' | Where-Object { $_ -notin $there }
if ($missing) { Write-Output "::error::Not among Windows' fonts: $($missing -join ', ')"; exit 1 }
exit 0

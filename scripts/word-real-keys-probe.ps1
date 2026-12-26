# Which run does Word put a stop, a bracket, a space or a digit in when they are typed with real keys? Selection.TypeText (word-digits-in-hebrew-probe.ps1) is no key press; with keys Word may go by the
# keyboard that is on. So Word's own window is brought to the front and gets the keys by SendInput, as virtual keys of the Hebrew (040D) or the US (0409) keyboard, switched as Windows does it
# (WM_INPUTLANGCHANGEREQUEST) and read back (GetKeyboardLayout of Word's thread) before each part.
# Each text once with the switch back to Hebrew made BEFORE the stop, bracket or space after the Latin, once AFTER it (H: Hebrew keyboard, E: English).
# No COM while the keys are sent: a shown, unactivated Word turns COM calls down (word-probe-cases.ps1). Word is started on a file, gets the keys, then Ctrl+S; the file tells what arrived: "text [...]" is read
# from it, with OTHER when it is not the text sent. Then Word, hidden, exports it to PDF: "drawn", as in the other probe. A picture of the screen before each save is in the artifact word-probe-output.
# Run in GitHub Actions: word-automation-probe.yml, script "scripts/word-real-keys-probe.ps1" (some: "-Only bracket").
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, System.Drawing, System.Windows.Forms
[Console]::OutputEncoding = [Text.Encoding]::UTF8
powershell -NoProfile -Command "`$list = Get-WinUserLanguageList; `$list.Add('he-IL'); Set-WinUserLanguageList `$list -Force; 'keyboards: ' + ((Get-WinUserLanguageList).LanguageTag -join ' ')"
if ($LASTEXITCODE) { throw 'The Hebrew keyboard was not added' }
python -m pip install --quiet pymupdf
if ($LASTEXITCODE) { throw 'PyMuPDF was not installed' }
$folder = Join-Path (Get-Location) 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
. "$PSScriptRoot/word-runs-of-a-file.ps1"

Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices; using System.Text;
public static class Keys {
  [StructLayout(LayoutKind.Sequential)] struct KeyInput { public ushort Vk, Scan; public uint Flags, Time; public IntPtr Extra; }
  // INPUT is as long as its longest kind (a mouse's): 40 bytes in 64 bits
  [StructLayout(LayoutKind.Explicit, Size = 40)] struct Input { [FieldOffset(0)] public uint Type; [FieldOffset(8)] public KeyInput Key; }
  [StructLayout(LayoutKind.Sequential)] struct Gui { public int Size, Flags; public IntPtr Active, Focus, Capture, Menu, Move, Caret; public int L, T, R, B; }
  [DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint count, Input[] inputs, int size);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern short VkKeyScanEx(char c, IntPtr layout);
  [DllImport("user32.dll")] static extern uint MapVirtualKeyEx(uint code, uint kind, IntPtr layout);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr LoadKeyboardLayout(string id, uint flags);
  [DllImport("user32.dll")] static extern IntPtr GetKeyboardLayout(uint thread);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, uint message, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
  [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr window, int how);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
  [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread, ref Gui info);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
  static Input One(ushort vk, uint scan, bool up) { return new Input { Type = 1, Key = new KeyInput { Vk = vk, Scan = (ushort)scan, Flags = up ? 2u : 0u } }; }
  static void Send(params Input[] inputs) {
    uint sent = SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(Input)));
    if (sent != inputs.Length) throw new Exception("Windows took " + sent + " of " + inputs.Length + " key events, error " + Marshal.GetLastWin32Error());
  }
  public static void Press(ushort vk, ushort with) {
    if (with != 0) Send(One(with, MapVirtualKeyEx(with, 0, IntPtr.Zero), false));
    Send(One(vk, MapVirtualKeyEx(vk, 0, IntPtr.Zero), false), One(vk, MapVirtualKeyEx(vk, 0, IntPtr.Zero), true));
    if (with != 0) Send(One(with, MapVirtualKeyEx(with, 0, IntPtr.Zero), true));
  }
  // the key of that keyboard that gives the letter
  public static string Type(char c, IntPtr layout) {
    short key = VkKeyScanEx(c, layout);
    if (key == -1 || (key >> 8 & ~1) != 0) throw new Exception("No plain key gives U+" + ((int)c).ToString("X4"));
    Press((ushort)(key & 0xFF), (ushort)((key >> 8 & 1) != 0 ? 0x10 : 0));
    return ((key >> 8 & 1) != 0 ? "shift+" : "") + (key & 0xFF).ToString("X2");
  }
  public static IntPtr Load(string id) { IntPtr layout = LoadKeyboardLayout(id, 0); if (layout == IntPtr.Zero) throw new Exception("No keyboard " + id); return layout; }
  public static uint FrontProcess() { uint process; GetWindowThreadProcessId(GetForegroundWindow(), out process); return process; }
  public static string Front() {
    IntPtr window = GetForegroundWindow(); var title = new StringBuilder(300); var kind = new StringBuilder(100);
    GetWindowText(window, title, 300); GetClassName(window, kind, 100); return kind + " '" + title + "'";
  }
  public static void ToFront(IntPtr window) {
    ShowWindow(window, 3);
    Press(0x12, 0);      // a tap of Alt: Windows lets the process that pressed the last key choose the window in front
    SetForegroundWindow(window);
  }
  static Gui Focus(out uint thread) {
    uint process; thread = GetWindowThreadProcessId(GetForegroundWindow(), out process);
    var info = new Gui(); info.Size = Marshal.SizeOf(typeof(Gui)); GetGUIThreadInfo(thread, ref info); return info;
  }
  public static void Ask(IntPtr layout) { uint thread; Gui info = Focus(out thread); PostMessage(info.Focus != IntPtr.Zero ? info.Focus : GetForegroundWindow(), 0x50, IntPtr.Zero, layout); }
  public static int Language() { uint thread; Focus(out thread); return (int)((long)GetKeyboardLayout(thread) & 0xFFFF); }
}
'@

$keyboards = @{ H = [Keys]::Load('0000040D'); E = [Keys]::Load('00000409') }
$languages = @{ H = 0x40D; E = 0x409 }
# no first-run windows over the document
$office = 'HKCU:\Software\Microsoft\Office\16.0'
foreach ($set in @("$office\Common\General", 'ShownFirstRunOptin'), @("$office\Registration", 'AcceptAllEulas'), @("$office\Common", 'QMEnable'), @("$office\Common\General", 'DisableBootToOfficeStart'), @("$office\Word\Options", 'DisableBootToOfficeStart')) {
  if (-not (Test-Path $set[0])) { New-Item $set[0] -Force | Out-Null }      # (-Force empties a key that is there)
  New-ItemProperty $set[0] $set[1] -Value ([int]($set[1] -ne 'QMEnable')) -PropertyType DWord -Force | Out-Null
}

function Save-Screen([string]$path) {
  try {
    $size = [Windows.Forms.SystemInformation]::VirtualScreen
    $picture = [Drawing.Bitmap]::new($size.Width, $size.Height)
    [Drawing.Graphics]::FromImage($picture).CopyFromScreen($size.Location, [Drawing.Point]::Empty, $size.Size)
    $picture.Save($path, [Drawing.Imaging.ImageFormat]::Png)
  } catch { "  no picture of the screen: $($_.Exception.Message)" }
}
function Wait-For([scriptblock]$that, [int]$seconds) {
  for ($i = 0; $i -lt $seconds * 5; $i++) { if (& $that) { return $true }; Start-Sleep -Milliseconds 200 }
  $false
}
function Set-Keyboard([string]$which) {
  [Keys]::Ask($keyboards[$which])
  if (-not (Wait-For { [Keys]::Language() -eq $languages[$which] } 5)) { throw "Word's keyboard stays $('{0:X4}' -f [Keys]::Language()), asked for $('{0:X4}' -f $languages[$which])" }
  Start-Sleep -Milliseconds 300
}

# types the parts into the file with Word's window in front, and saves it
function Send-ToWord([string]$path, [string[]]$parts) {
  $running = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
  if ($running) { throw "A Word runs already: $($running.Id -join ', ')" }
  $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe').'(default)'
  $process = Start-Process $exe -ArgumentList '/q', "`"$path`"" -PassThru
  try {
    if (-not (Wait-For { $process.Refresh(); $process.MainWindowHandle -ne [IntPtr]::Zero -and $process.MainWindowTitle -match [regex]::Escape([IO.Path]::GetFileNameWithoutExtension($path)) } 60)) { throw "Word shows no window with the file: '$($process.MainWindowTitle)'" }
    Start-Sleep -Seconds 2
    foreach ($try in 1..5) {
      [Keys]::ToFront($process.MainWindowHandle); Start-Sleep -Milliseconds 700
      "  in front: $([Keys]::Front())" | Out-Host
      if ([Keys]::FrontProcess() -ne $process.Id) { continue }
      [Keys]::Press(0x1B, 0); Start-Sleep -Milliseconds 300      # Esc: out of the menu Alt opened, or a window over the document
      if ([Keys]::Front() -match '^OpusApp ') { break }
    }
    if ([Keys]::FrontProcess() -ne $process.Id) { throw "Word does not come to the front: $([Keys]::Front())" }
    [Keys]::Press(0x23, 0x11); Start-Sleep -Milliseconds 200         # Ctrl+End
    $keys = foreach ($part in $parts) {
      $which = $part.Substring(0, 1)
      Set-Keyboard $which
      "$which{0:X4}:" -f [Keys]::Language()
      foreach ($letter in $part.Substring(2).ToCharArray()) { [Keys]::Type($letter, $keyboards[$which]); Start-Sleep -Milliseconds 80 }
    }
    "  keys: $($keys -join ' ')" | Out-Host
    Start-Sleep -Milliseconds 500
    Save-Screen ($path -replace '\.docx$', '.png') | Out-Host
    $was = (Get-Item $path).LastWriteTimeUtc
    [Keys]::Press(0x53, 0x11)                                         # Ctrl+S
    if (-not (Wait-For { (Get-Item $path -ErrorAction SilentlyContinue).LastWriteTimeUtc -gt $was } 20)) { throw "Word did not save the file; in front: $([Keys]::Front())" }
    Start-Sleep -Seconds 1
  } catch {
    Save-Screen ($path -replace '\.docx$', '-failed.png') | Out-Host
    throw
  } finally {
    if (-not $process.HasExited) { $process.Kill(); $null = $process.WaitForExit(15000) }
  }
}

$texts = @(
  @('bracket-before', @('H:של (', 'E:abc', 'H:) ועוד')),
  @('bracket-after', @('H:של (', 'E:abc) ', 'H:ועוד')),
  @('bracket-between', @('H:של (', 'E:abc)', 'H: ועוד')),
  @('bracket-both-latin', @('H:של ', 'E:(abc) ', 'H:ועוד')),
  @('stop-before', @('H:של ', 'E:abc', 'H:. ועוד')),
  @('stop-after', @('H:של ', 'E:abc. ', 'H:ועוד')),
  @('words-before', @('H:גופן ', 'E:abc def', 'H: ועוד')),
  @('words-after', @('H:גופן ', 'E:abc def ', 'H:ועוד')),
  @('part-before', @('H:גופן ', 'E:part 12', 'H: ועוד')),
  @('part-after', @('H:גופן ', 'E:part 12 ', 'H:ועוד')),
  @('part-digits-hebrew', @('H:גופן ', 'E:part ', 'H:12 ועוד')),
  @('digit-latin-hebrew-key', @('H:סרט 3', 'E:D', 'H: ועוד')),
  @('digit-latin-english-key', @('H:סרט ', 'E:3D', 'H: ועוד')),
  @('digit-latin-after', @('H:סרט ', 'E:3D ', 'H:ועוד')),
  @('number-hebrew-key', @(, 'H:של 12 ועוד')),
  @('number-english-key', @('H:של ', 'E:12', 'H: ועוד'))
)
$sent = @()
foreach ($entry in $texts) {
  $name = "keys-$($entry[0])"
  if ($Only -and $name -notmatch $Only) { continue }
  "================ KEYS $name`: $($entry[1] -join ' | ')"
  $path = Join-Path $folder "$name.docx"
  foreach ($try in 1, 2) {
    Write-Docx $path $true @()
    try { Send-ToWord $path $entry[1]; break } catch { "  try $try not sent: $($_.Exception.Message)" }
  }
  $sent += , @($name, $path, (-join ($entry[1] | ForEach-Object { $_.Substring(2) })))
}

# what arrived, and how Word draws it
. "$PSScriptRoot/word-probe-cases.ps1"
foreach ($one in $sent) {
  $script:path = $one[1]; $script:text = $one[2]
  Invoke-WordCase $one[0] {
    param($unused)
    $opened = $script:word.Documents.Open($script:path, $false, $true, $false)
    if ($null -eq $opened) { throw 'Word did not open the file' }
    if (-not $opened.Paragraphs.Item(1).Range.Text.TrimEnd("`r")) { throw 'the file is empty: no key arrived' }
    Show-Look $opened $true $script:text ($script:path -replace '\.docx$', '.pdf')
    $opened.Close(0)
  }
  Show-Runs $script:path
}
Complete-WordCases

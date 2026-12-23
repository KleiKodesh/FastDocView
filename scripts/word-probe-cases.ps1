# Word for a probe's cases (word-automation-probe.yml), dot-sourced by the probe: . "$PSScriptRoot/word-probe-cases.ps1"
#   Invoke-WordCase 'name' { param($doc) ... }          a new document handed to the block; its output is printed. A failed case is made again, up to
#                                                       three times, each time in a new Word (a Word that rejected a call may go on answering with nothing).
#   Invoke-WordCase 'name' { ... } -SaveAs $path        the document saved there as .docx when the block is done
#   Complete-WordCases                                  last line of the probe: closes Word, prints "CASES made n of m", fails when a case was not made
# $script:word is the Word in use. What Word refuses on purpose is an answer: catch it in the block and print it with another word than FAILED.
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr callee, int ticks, int rejectType);
  [PreserveSig] int MessagePending(IntPtr callee, int ticks, int pendingType);
}
// a busy Word rejects calls (RPC_E_CALL_REJECTED): each is tried again for a minute
public class WaitForWord : IOleMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter old);
  public static int Register() { IOleMessageFilter old; return CoRegisterMessageFilter(new WaitForWord(), out old); }
  public int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info) { return 0; }
  public int RetryRejectedCall(IntPtr callee, int ticks, int rejectType) { return ticks < 60000 ? 250 : -1; }
  public int MessagePending(IntPtr callee, int ticks, int pendingType) { return 2; }
}
'@
$filter = [WaitForWord]::Register()
if ($filter -ne 0) { throw "The message filter was not set: $filter (apartment $([Threading.Thread]::CurrentThread.GetApartmentState()))." }
$script:word = $null; $script:wordId = 0; $script:casesAsked = 0; $script:casesNotMade = @()

function Start-ProbeWord {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $true; $script:word.DisplayAlerts = 0
  $script:wordId = Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1 -ExpandProperty Id
}
function Stop-ProbeWord {
  if ($script:word) { try { $script:word.Quit(0) } catch { } }
  if ($script:wordId) {   # only the one started here
    $process = Get-Process -Id $script:wordId -ErrorAction SilentlyContinue
    if ($process -and -not $process.WaitForExit(5000)) { Stop-Process -Id $script:wordId -Force -ErrorAction SilentlyContinue; [void]$process.WaitForExit(5000) }
  }
  $script:word = $null; $script:wordId = 0
}
function Invoke-WordCase([string]$name, [scriptblock]$make, [string]$SaveAs = '') {
  $script:casesAsked++
  "================ CASE $name"
  foreach ($try in 1, 2, 3) {
    try {
      if ($null -eq $script:word) { Start-ProbeWord }
      $doc = $script:word.Documents.Add()
      if ($null -eq $doc) { throw 'Word gave no document' }
      & $make $doc
      if ($SaveAs) { $doc.SaveAs2($SaveAs, 16) }
      $doc.Close(0)
      "CASE $name made"
      return
    } catch {
      "CASE $name try $try FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"
      Stop-ProbeWord
    }
  }
  $script:casesNotMade += $name
}
function Complete-WordCases {
  Stop-ProbeWord
  "CASES made $($script:casesAsked - $script:casesNotMade.Count) of $($script:casesAsked)"
  if ($script:casesNotMade) { throw "Not made: $($script:casesNotMade -join ', ')" }
}

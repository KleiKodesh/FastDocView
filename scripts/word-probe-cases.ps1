# Word for a probe's cases (word-automation-probe.yml), dot-sourced by the probe: . "$PSScriptRoot/word-probe-cases.ps1"
# Word stays hidden: shown, this unactivated Word turns down every call some seconds after its start, and does so until it is closed; a new
# one that is shown does it again (runs 51420725298, 51422756027, 51422849320, 51444285892, 51445732967; not seen in a run of a hidden one).
#   Invoke-WordCase 'name' { param($doc) ... }          a new document handed to the block; its output is printed. A failed case is made again, up to
#                                                       three times, each time in a new Word, started once the old one's process is gone.
#   Invoke-WordCase 'name' { ... } -SaveAs $path        the document saved there as .docx when the block is done
#   Invoke-WordCase 'name' { ... } -Seconds 120         a try that takes longer has its Word closed, and so fails (90 when not said)
#   Complete-WordCases                                  last line of the probe: closes Word, prints "CASES made n of m", fails when a case was not made
# m is the cases the probe came to: one that makes them from a list says itself when an entry is missing. No two may have one name.
# A block reads the probe's variables, but for $SaveAs, $Seconds and the $case... ones used below. A program it runs (not a Word call) does not
# fail the case by its exit code.
# A property Word fails to give is empty in a block, without an error: an empty answer in a green log may be a failed read.
# A probe that stops before that line has its Word closed when PowerShell ends.
# $script:word is the Word in use. What Word refuses on purpose is an answer: catch it in the block and print it with another word than FAILED.
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr callee, int ticks, int rejectType);
  [PreserveSig] int MessagePending(IntPtr callee, int ticks, int pendingType);
}
// a busy Word rejects calls (RPC_E_CALL_REJECTED): each is tried again for so many milliseconds
public class WaitForWord : IOleMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter old);
  public static int Register() { IOleMessageFilter old; return CoRegisterMessageFilter(new WaitForWord(), out old); }
  public static int Patience = 20000;
  // the Word that was started: closed when PowerShell ends too, for a probe that stopped before its last line
  public static System.Diagnostics.Process Word;
  static WaitForWord() { AppDomain.CurrentDomain.ProcessExit += (sender, e) => Kill(Word); }
  static void Kill(System.Diagnostics.Process process) {
    try { if (process != null) process.Kill(); } catch (InvalidOperationException) { } catch (System.ComponentModel.Win32Exception) { }   // it has ended, or is ending
  }
  static System.Threading.Timer limit;
  // closes that Word when the time is up (a call that never returns then fails); 0 seconds: no limit any more
  public static void Limit(int seconds) {
    if (limit != null) { limit.Dispose(); limit = null; }
    var process = Word;
    if (seconds > 0) limit = new System.Threading.Timer(_ => Kill(process), null, seconds * 1000, -1);
  }
  public int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info) { return 0; }
  public int RetryRejectedCall(IntPtr callee, int ticks, int rejectType) { return ticks < Patience ? 250 : -1; }
  public int MessagePending(IntPtr callee, int ticks, int pendingType) { return 2; }
}
'@
$filter = [WaitForWord]::Register()
if ($filter -ne 0) { throw "The message filter was not set: $filter (apartment $([Threading.Thread]::CurrentThread.GetApartmentState()))." }
$script:word = $null; $script:wordId = 0; $script:casesAsked = @(); $script:casesMade = 0; $script:casesNotMade = @()

function Start-ProbeWord {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application
  $process = $null
  foreach ($look in 1..20) {
    $process = Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object Id -notin $before | Select-Object -First 1
    if ($process) { break }
    Start-Sleep -Milliseconds 250
  }
  if (-not $process) {
    # not found: closed through its object, unless a Word was running before, which this may be
    if (-not $before) { try { $script:word.Quit(0) } catch { } }
    $script:word = $null
    throw "No new Word process was found (running before: $($before -join ', '))."
  }
  $null = $process.Handle      # held open: the object stays this process, also when its number is given to another
  [WaitForWord]::Word = $process; $script:wordId = $process.Id
  $script:word.Visible = $false; $script:word.DisplayAlerts = 0
  if (-not $script:word.Version) { throw 'The new Word does not answer.' }
  "Word $($script:word.Version) build $($script:word.Build), process $script:wordId"
}
function Stop-ProbeWord {   # only the Word started here; returns when its process is gone
  [WaitForWord]::Limit(0)
  $process = [WaitForWord]::Word
  if ($process -and -not $process.HasExited) {
    $patience = [WaitForWord]::Patience; [WaitForWord]::Patience = 2000      # a Word that turns calls down is not asked for long
    try { $script:word.Quit(0) } catch { } finally { [WaitForWord]::Patience = $patience }
    if (-not $process.WaitForExit(5000)) {
      try { $process.Kill() } catch { }
      if (-not $process.WaitForExit(15000)) { throw "Word's process $script:wordId does not end." }
    }
  }
  $script:word = $null; $script:wordId = 0; [WaitForWord]::Word = $null
}
function Invoke-WordCase([string]$caseName, [scriptblock]$caseBlock, [string]$SaveAs = '', [int]$Seconds = 90) {
  $ErrorActionPreference = 'Stop'      # whatever the probe set: an error in a case is a failed try
  if ($caseName -in $script:casesAsked) { throw "Two cases are named $caseName." }
  $script:casesAsked += $caseName
  "================ CASE $caseName"
  foreach ($caseTry in 1, 2, 3) {
    try {
      if ($null -eq $script:word) { Start-ProbeWord }
      [WaitForWord]::Limit($Seconds)
      $caseDocument = $script:word.Documents.Add()
      if ($null -eq $caseDocument) { throw 'Word gave no document' }
      & $caseBlock $caseDocument
      if ($SaveAs) { $caseDocument.SaveAs2($SaveAs, 16) }
      do {      # not $caseDocument alone: Word closes it itself, unused, when the block opens a file
        # what is read from a Word that is gone is $null, without an error, and the count of $null is 0
        $caseDocuments = $script:word.Documents
        if ([WaitForWord]::Word.HasExited -or $null -eq $caseDocuments) { throw 'Word does not answer any more.' }
        $caseOpen = $caseDocuments.Count
        if ($caseOpen) { $caseDocuments.Item(1).Close(0) }
      } while ($caseOpen)
      [WaitForWord]::Limit(0)
      $script:casesMade++
      "CASE $caseName made"
      return
    } catch {
      "CASE $caseName try $caseTry FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"
      Stop-ProbeWord
    }
  }
  $script:casesNotMade += $caseName
}
function Complete-WordCases {
  Stop-ProbeWord
  "CASES made $script:casesMade of $($script:casesAsked.Count)"
  if ($script:casesMade -ne $script:casesAsked.Count) { throw "Not made: $($script:casesAsked.Count - $script:casesMade) ($($script:casesNotMade -join ', '))" }
}

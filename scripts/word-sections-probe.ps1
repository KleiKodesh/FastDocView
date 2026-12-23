# What real Word writes when a section break is inserted, deleted, pasted or made by "Apply to" (app repo: docs/SECTIONS-MILESTONE.md).
# Each case is made by COM in Word, saved as .docx, and the parts that matter are printed. Prints what Word wrote; fails when a case could not be made.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-sections-probe.ps1 -Only <regex of case names>.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Dump([string]$file, [bool]$rsids) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try {
    foreach ($entry in $zip.Entries | Sort-Object FullName) {
      if ($entry.FullName -notmatch '^word/(document|settings|header\d*|footer\d*)\.xml$|_rels/document\.xml\.rels') { continue }
      $reader = [IO.StreamReader]::new($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose()
      if ($entry.FullName -eq 'word/settings.xml') {
        $xml = (([regex]::Matches($xml, '<w:(evenAndOddHeaders|mirrorMargins|endnotePr|footnotePr|trackRevisions|pos|compatSetting w:name="compatibilityMode")\b[^>]*?>')) | ForEach-Object { $_.Value }) -join ' '
      } elseif ($entry.FullName -match 'rels') {
        $xml = (([regex]::Matches($xml, '<Relationship [^>]*/>')) | ForEach-Object { $_.Value } | Where-Object { $_ -match '/(header|footer)"' } | ForEach-Object { $_ -replace 'Type="[^"]*/', 'Type="' }) -join ' '
      } else {
        $start = if ($entry.FullName -eq 'word/document.xml') { $xml.IndexOf('<w:body>') } else { [Math]::Max(0, $xml.IndexOf('<w:p ')) }
        $xml = [regex]::Replace($xml.Substring($start), ' w14:(paraId|textId)="[0-9A-F]+"', '')
        if (-not $rsids) { $xml = [regex]::Replace($xml, ' w:rsid\w*="[0-9A-F]+"', '') }
        $xml = $xml -replace '(<w:(p|tbl|sectPr)[ >])', "`n`$1"
      }
      if ($xml) { "-- $($entry.FullName): $xml" }
    }
  } finally { $zip.Dispose() }
}

# A busy Word rejects calls: they are tried again for a minute (IOleMessageFilter), then the case is made once more in a new Word.
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr callee, int ticks, int rejectType);
  [PreserveSig] int MessagePending(IntPtr callee, int ticks, int pendingType);
}
public class WaitForWord : IOleMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter old);
  public static int Register() { IOleMessageFilter old; return CoRegisterMessageFilter(new WaitForWord(), out old); }
  public int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info) { return 0; }
  public int RetryRejectedCall(IntPtr callee, int ticks, int rejectType) { return ticks < 60000 ? 250 : -1; }
  public int MessagePending(IntPtr callee, int ticks, int pendingType) { return 2; }
}
'@
"message filter: $([WaitForWord]::Register()), apartment $([Threading.Thread]::CurrentThread.GetApartmentState())"
$script:failed = @(); $script:cases = 0
$script:sel = $null; $script:word = $null; $script:wordId = 0
function StartWord {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $true; $script:word.DisplayAlerts = 0; Start-Sleep 2
  $script:wordId = Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1 -ExpandProperty Id
}
function StopWord {
  try { $script:word.Quit(0) } catch { }
  Start-Sleep 2
  if ($script:wordId) { Stop-Process -Id $script:wordId -Force -ErrorAction SilentlyContinue }   # only the one this script started
  $script:word = $null; $script:wordId = 0
}
StartWord
"Word $($word.Version) build $($word.Build)"

function Case([string]$name, [scriptblock]$make, [switch]$rsids) {
  if ($Only -and $name -notmatch $Only) { return }
  "================ CASE $name"; $script:cases++
  $file = Join-Path $folder "$name.docx"
  foreach ($try in 1, 2) {
    $doc = $null; $failed = $false
    try {
      if ($null -eq $script:word) { StartWord }
      $doc = $script:word.Documents.Add()
      $doc.Content.Text = "one`rtwo`rthree`rfour"
      $script:sel = $script:word.Selection
      & $make $doc
      "sections: $($doc.Sections.Count) paragraphs: $($doc.Paragraphs.Count)"
      $doc.SaveAs2($file, 16)
    } catch { $failed = $true; "CASE $name try $try FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)" }
    try { if ($doc) { $doc.Close(0) } } catch { $failed = $true }
    if (-not $failed) { "CASE $name made"; break }
    StopWord
    if ($try -eq 2) { $script:failed += $name }
  }
  if (Test-Path $file) { Dump $file ([bool]$rsids) }
}

# The caret inside a paragraph (counted from 1), after so many characters; below zero = before its mark.
function Caret($doc, [int]$paragraph, [int]$character) {
  $range = $doc.Paragraphs.Item($paragraph).Range
  $at = if ($character -lt 0) { $range.End - 1 } else { $range.Start + $character }
  $script:sel.SetRange($at, $at)
}
function SectionStart($doc, [int]$section) { $at = $doc.Sections.Item($section).Range.Start; $script:sel.SetRange($at, $at) }
function Pick($doc, [int]$first, [int]$last) { $script:sel.SetRange($doc.Paragraphs.Item($first).Range.Start, $doc.Paragraphs.Item($last).Range.End) }
function InsertBreak([int]$kind) { $script:sel.InsertBreak($kind) }   # 2 next page, 3 continuous, 4 even page, 5 odd page
# Headers that name their section, so that what a section shows can be read from the parts.
function Heads($doc, [int]$section, [string]$text, [switch]$first, [switch]$even) {
  $s = $doc.Sections.Item($section)
  if ($first) { $s.PageSetup.DifferentFirstPageHeaderFooter = -1 }
  $kinds = @(1); if ($first) { $kinds += 2 }; if ($even) { $kinds += 3 }
  foreach ($which in $kinds) {
    if ($section -gt 1) { $s.Headers.Item($which).LinkToPrevious = $false }
    $s.Headers.Item($which).Range.Text = "$text $(@('', 'default', 'first', 'even')[$which])"
  }
}
function Shown($doc) {
  foreach ($s in $doc.Sections) {
    $heads = foreach ($which in 1, 2, 3) { "$($s.Headers.Item($which).Range.Text.Trim()) (linked $($s.Headers.Item($which).LinkToPrevious))" }
    "section $($s.Index): start $($s.PageSetup.SectionStart) orient $($s.PageSetup.Orientation) left $($s.PageSetup.LeftMargin) right $($s.PageSetup.RightMargin) columns $($s.PageSetup.TextColumns.Count) headers: $($heads -join ' | ')"
  }
}
function Basic([string]$command, [hashtable]$named) {
  $names = [string[]]@($named.Keys); $values = [object[]]@($names | ForEach-Object { $named[$_] })
  [void][System.__ComObject].InvokeMember($command, [Reflection.BindingFlags]::InvokeMethod, $null, $script:word.WordBasic, $values, $null, $null, $names)
}

try {
  # 1. Insert
  Case 'insert-inside' { param($d) Caret $d 3 2; InsertBreak 2 }
  Case 'insert-inside-continuous' { param($d) Caret $d 3 2; InsertBreak 3 }
  Case 'insert-start' { param($d) Caret $d 3 0; InsertBreak 4 } -rsids
  Case 'insert-end' { param($d) Caret $d 3 (-1); InsertBreak 5 }
  Case 'insert-document-start' { param($d) Caret $d 1 0; InsertBreak 2 }
  Case 'insert-document-end' { param($d) Caret $d 4 (-1); InsertBreak 2 }
  Case 'insert-over-selection' { param($d) $script:sel.SetRange($d.Paragraphs.Item(2).Range.Start + 1, $d.Paragraphs.Item(3).Range.Start + 2); InsertBreak 2 }
  Case 'insert-heading-start' { param($d) $p = $d.Paragraphs.Item(3); $p.Style = -2; $p.SpaceBefore = 30; $p.Range.Font.Italic = 1; Caret $d 3 0; InsertBreak 2 }
  Case 'insert-heading-inside' { param($d) $p = $d.Paragraphs.Item(3); $p.Style = -2; $p.SpaceBefore = 30; $p.Range.Font.Italic = 1; Caret $d 3 2; InsertBreak 2 }
  Case 'insert-list-start' { param($d) $d.Range($d.Paragraphs.Item(2).Range.Start, $d.Paragraphs.Item(4).Range.End).ListFormat.ApplyNumberDefault(); Caret $d 3 0; InsertBreak 2; foreach ($p in $d.Paragraphs) { "label '$($p.Range.ListFormat.ListString)'" } }
  Case 'insert-list-inside' { param($d) $d.Range($d.Paragraphs.Item(2).Range.Start, $d.Paragraphs.Item(4).Range.End).ListFormat.ApplyNumberDefault(); Caret $d 3 2; InsertBreak 2; foreach ($p in $d.Paragraphs) { "label '$($p.Range.ListFormat.ListString)'" } }
  Case 'insert-rtl' { param($d) $d.Content.ParagraphFormat.ReadingOrder = 0; $d.Sections.Item(1).PageSetup.SectionDirection = 0; Caret $d 3 0; InsertBreak 2 }
  Case 'insert-twice' { param($d) Caret $d 3 0; InsertBreak 2; InsertBreak 3 }
  Case 'insert-middle-section' { param($d)
    Caret $d 2 0; InsertBreak 3; [void]$d.Sections.Item(2).PageSetup.TextColumns.SetCount(2)
    Caret $d ($d.Paragraphs.Count) 0; InsertBreak 5; Shown $d
    Caret $d 4 0; InsertBreak 4; Shown $d }
  Case 'insert-in-table' { param($d) $t = $d.Tables.Add($d.Paragraphs.Item(3).Range, 3, 2); $t.Cell(2, 2).Range.Text = 'cell'; $at = $t.Cell(2, 2).Range.Start; $script:sel.SetRange($at, $at); InsertBreak 2 }
  Case 'insert-before-table' { param($d) $t = $d.Tables.Add($d.Paragraphs.Item(3).Range, 2, 2); $at = $t.Range.Start; $script:sel.SetRange($at, $at); InsertBreak 2 }
  Case 'insert-after-table' { param($d) $t = $d.Tables.Add($d.Paragraphs.Item(3).Range, 2, 2); $at = $t.Range.End; $script:sel.SetRange($at, $at); InsertBreak 2 }
  Case 'insert-with-headers' { param($d) $d.PageSetup.OddAndEvenPagesHeaderFooter = -1; Heads $d 1 'one' -first -even; $n = $d.Sections.Item(1).Footers.Item(1).PageNumbers; $n.RestartNumberingAtSection = $true; $n.StartingNumber = 7; $n.NumberStyle = 1; Caret $d 3 0; InsertBreak 2; Shown $d }
  Case 'insert-with-headers-continuous' { param($d) Heads $d 1 'one' -first; Caret $d 3 0; InsertBreak 3; Shown $d }
  Case 'insert-with-notes' { param($d) [void]$d.Footnotes.Add($d.Paragraphs.Item(1).Range); $s = $d.Sections.Item(1); $s.Range.FootnoteOptions.NumberingRule = 1; $s.Range.FootnoteOptions.NumberStyle = 1; $s.PageSetup.LineNumbering.Active = -1; $s.PageSetup.VerticalAlignment = 1; Caret $d 3 0; InsertBreak 2 }
  # 2. Delete
  foreach ($kind in 2, 3) {
    Case "delete-backspace-$kind" { param($d) Caret $d 3 0; InsertBreak $kind; $d.Sections.Item(1).PageSetup.LeftMargin = 36; $d.Sections.Item(2).PageSetup.RightMargin = 100; Shown $d; SectionStart $d 2; $script:sel.TypeBackspace(); Shown $d }
    Case "delete-backspace-in-text-$kind" { param($d) Caret $d 3 2; InsertBreak $kind; $d.Sections.Item(1).PageSetup.LeftMargin = 36; SectionStart $d 2; $script:sel.TypeBackspace(); Shown $d }
    Case "delete-key-$kind" { param($d) Caret $d 3 2; InsertBreak $kind; $d.Sections.Item(1).PageSetup.LeftMargin = 36; $at = $d.Sections.Item(1).Range.End - 1; $script:sel.SetRange($at, $at); [void]$script:sel.Delete(); Shown $d }
  }
  Case 'delete-selection-over' { param($d) Caret $d 3 0; InsertBreak 2; $d.Sections.Item(1).PageSetup.LeftMargin = 36; $script:sel.SetRange($d.Paragraphs.Item(2).Range.Start + 1, $d.Paragraphs.Item(4).Range.Start + 2); [void]$script:sel.Delete(); Shown $d }
  Case 'delete-headers-second-linked' { param($d) Caret $d 3 0; InsertBreak 2; Heads $d 1 'one'; SectionStart $d 2; $script:sel.TypeBackspace(); Shown $d }
  Case 'delete-headers-both-own' { param($d) Caret $d 3 0; InsertBreak 2; Heads $d 1 'one' -first; Heads $d 2 'two'; Shown $d; SectionStart $d 2; $script:sel.TypeBackspace(); Shown $d }
  Case 'delete-headers-middle' { param($d) Caret $d 2 0; InsertBreak 2; Caret $d ($d.Paragraphs.Count) 0; InsertBreak 2; Heads $d 1 'one'; Heads $d 2 'two'; Shown $d; SectionStart $d 2; $script:sel.TypeBackspace(); Shown $d }
  Case 'delete-headers-last' { param($d) Caret $d 2 0; InsertBreak 2; Caret $d ($d.Paragraphs.Count) 0; InsertBreak 2; Heads $d 1 'one'; Heads $d 2 'two'; SectionStart $d 3; $script:sel.TypeBackspace(); Shown $d }
  # 3. "Apply to" of the dialogs: 0 this section, 1 this point forward, 2 the selected sections, 3 the selected text, 4 the whole document
  Case 'columns-selection-object' { param($d) Pick $d 2 3; [void]$script:sel.PageSetup.TextColumns.SetCount(2); Shown $d }
  foreach ($to in 1, 3, 4) {
    Case "apply-columns-$to" { param($d) if ($to -eq 3) { Pick $d 2 3 } else { Caret $d 3 0 }; Basic 'FormatColumns' @{ Columns = 2; ApplyColsTo = $to }; Shown $d }
    Case "apply-setup-$to" { param($d) if ($to -eq 3) { Pick $d 2 3 } else { Caret $d 3 0 }; Basic 'FilePageSetup' @{ LeftMargin = '36 pt'; ApplyPropsTo = $to }; Shown $d }
  }
  Case 'apply-columns-part-of-paragraph' { param($d) $script:sel.SetRange($d.Paragraphs.Item(2).Range.Start + 1, $d.Paragraphs.Item(3).Range.Start + 2); Basic 'FormatColumns' @{ Columns = 2; ApplyColsTo = 3 }; Shown $d }
  Case 'apply-columns-with-headers' { param($d) Heads $d 1 'one' -first; Pick $d 2 3; Basic 'FormatColumns' @{ Columns = 2; ApplyColsTo = 3 }; Shown $d }
  # 4. Paste
  Case 'paste-with-break' { param($d) Caret $d 3 0; InsertBreak 3; $d.Sections.Item(1).PageSetup.LeftMargin = 36; $d.Sections.Item(2).PageSetup.RightMargin = 100; Pick $d 2 4; $script:sel.Copy(); Caret $d ($d.Paragraphs.Count) (-1); $script:sel.Paste(); Shown $d }
  Case 'paste-break-only' { param($d) Caret $d 3 0; InsertBreak 2; $d.Sections.Item(1).PageSetup.LeftMargin = 36; Pick $d 3 3; $script:sel.Copy(); Caret $d ($d.Paragraphs.Count) 0; $script:sel.Paste(); Shown $d }
  Case 'paste-with-headers' { param($d) Caret $d 3 0; InsertBreak 2; Heads $d 1 'one'; Heads $d 2 'two'; Pick $d 2 4; $script:sel.Copy(); Caret $d ($d.Paragraphs.Count) (-1); $script:sel.Paste(); Shown $d }
  Case 'paste-to-other-document' { param($d) Caret $d 3 0; InsertBreak 2; Heads $d 1 'one'; $d.Sections.Item(1).PageSetup.LeftMargin = 36; Pick $d 2 4; $script:sel.Copy()
    $other = $script:word.Documents.Add(); $file2 = Join-Path $folder 'paste-target.docx'
    try { $other.Content.Text = "left`rright"; $script:word.Selection.SetRange(5, 5); $script:word.Selection.Paste(); Shown $other; $other.SaveAs2($file2, 16) } finally { $other.Close(0) }
    Dump $file2 $false }
  # 5. What a section holds
  Case 'section-start-kinds' { param($d) Caret $d 3 0; InsertBreak 2; $d.Sections.Item(1).PageSetup.SectionStart = 4; $d.Sections.Item(2).PageSetup.SectionStart = 1; Shown $d }
  Case 'section-borders' { param($d) Caret $d 3 0; InsertBreak 2; foreach ($side in -1, -2, -3, -4) { $d.Sections.Item(2).Borders.Item($side).LineStyle = 1 } }
  Case 'section-endnotes-at-end' { param($d) Caret $d 3 0; InsertBreak 2; $d.Endnotes.Location = 0; [void]$d.Endnotes.Add($d.Paragraphs.Item(1).Range); [void]$d.Endnotes.Add($d.Paragraphs.Item(4).Range); $d.Sections.Item(1).PageSetup.SuppressEndnotes = -1 }
  Case 'section-line-numbers' { param($d) Caret $d 3 0; InsertBreak 2; $l = $d.Sections.Item(2).PageSetup.LineNumbering; $l.Active = -1; $l.StartingNumber = 4; $l.CountBy = 5; $l.DistanceFromText = 18; $l.RestartMode = 2 }
  Case 'section-chapter-numbers' { param($d) $n = $d.Sections.Item(1).Footers.Item(1).PageNumbers; $n.IncludeChapterNumber = $true; $n.HeadingLevelForChapter = 0; $n.ChapterPageSeparator = 0; [void]$n.Add() }
  # 6. Track changes on
  Case 'tracked-insert' { param($d) $d.TrackRevisions = $true; Caret $d 3 2; InsertBreak 2; "revisions $($d.Revisions.Count)" }
  Case 'tracked-insert-start' { param($d) $d.TrackRevisions = $true; Caret $d 3 0; InsertBreak 3; "revisions $($d.Revisions.Count)" }
  Case 'tracked-delete' { param($d) Caret $d 3 0; InsertBreak 2; $d.Sections.Item(1).PageSetup.LeftMargin = 36; $d.TrackRevisions = $true; SectionStart $d 2; $script:sel.TypeBackspace(); "revisions $($d.Revisions.Count)"; Shown $d }
  Case 'tracked-setup' { param($d) Caret $d 3 0; InsertBreak 2; $d.TrackRevisions = $true; $d.Sections.Item(2).PageSetup.LeftMargin = 36; "revisions $($d.Revisions.Count)" }
} finally { StopWord }
"CASES made $($script:cases - $script:failed.Count) of $script:cases"
if ($script:failed) { throw "$($script:failed.Count) cases failed: $($script:failed -join ', ')" }

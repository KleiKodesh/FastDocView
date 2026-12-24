# What real Word writes for captions, own counters, cross-references and dates (the Hebrew calendar among them), and what it computes for them:
# NOTES "Putting fields in". Each case is made by Word itself and saved; its body, the bookmarks and the styles used are printed. Asserts nothing.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-fields-probe.ps1 [-Part counting] (no quotes): parts captions, names, counting, references, dates.
param([string]$Part = '')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Read-Part([string]$file, [string]$name) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try { $entry = $zip.GetEntry($name); if (-not $entry) { return '' }; $reader = [IO.StreamReader]::new($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose(); $xml } finally { $zip.Dispose() }
}
function Write-Part([string]$file, [string]$name, [string]$text) {
  $zip = [IO.Compression.ZipFile]::Open($file, 'Update')
  try { $entry = $zip.GetEntry($name); if ($entry) { $entry.Delete() }; $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open()); $writer.Write($text); $writer.Dispose() } finally { $zip.Dispose() }
}
function Dump([string]$file, [string]$styles = 'Caption|FootnoteReference|EndnoteReference') {
  $xml = [regex]::Replace((Read-Part $file 'word/document.xml'), ' (w:rsid\w*|w14:paraId|w14:textId)="[0-9A-Fa-f]+"', '')
  $body = [regex]::Match($xml, '<w:body>(.*)<w:sectPr', 'Singleline').Groups[1].Value
  '---- body'; $body -replace '(?=<w:p[ >])', "`n"
  '---- styles'; ([regex]::Matches((Read-Part $file 'word/styles.xml'), "<w:style [^>]*w:styleId=`"($styles)`".*?</w:style>", 'Singleline') | ForEach-Object { $_.Value }) -join "`n"
}
# A busy Word rejects calls: they are tried again for 20 s (IOleMessageFilter). Each case has a Word of its own, made again up to three times (as
# word-headers-probe.ps1), not shown, and ended after 90 s: a call that never comes back ends too. A failed try prints the windows Word had open.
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
  public int RetryRejectedCall(IntPtr callee, int ticks, int rejectType) { return ticks < 20000 ? 250 : -1; }
  public int MessagePending(IntPtr callee, int ticks, int pendingType) { return 2; }
}
public static class WordWindows {
  delegate bool Each(IntPtr window, IntPtr data);
  [DllImport("user32.dll")] static extern bool EnumWindows(Each each, IntPtr data);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out int process);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, System.Text.StringBuilder text, int size);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, System.Text.StringBuilder text, int size);
  public static string Of(int process) {
    var found = new System.Text.StringBuilder();
    EnumWindows((window, data) => { int owner; GetWindowThreadProcessId(window, out owner); if (owner == process && IsWindowVisible(window)) { var title = new System.Text.StringBuilder(200); var kind = new System.Text.StringBuilder(200); GetWindowText(window, title, 200); GetClassName(window, kind, 200); found.Append("[" + kind + ": " + title + "] "); } return true; }, IntPtr.Zero);
    return found.ToString();
  }
}
'@
"message filter: $([WaitForWord]::Register()), apartment $([Threading.Thread]::CurrentThread.GetApartmentState())"
$script:failed = @(); $script:made = 0; $script:asked = 0
$script:word = $null; $script:wordId = 0; $script:guard = $null
function StartWord([int]$seconds = 90) {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $false; $script:word.DisplayAlerts = 0
  $script:wordId = Get-Process WINWORD | Where-Object Id -notin $before | Select-Object -First 1 -ExpandProperty Id
  $script:guard = Start-Process pwsh -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', "Start-Sleep $seconds; Stop-Process -Id $($script:wordId) -Force"
}
function StopWord {
  if ($script:guard) { Stop-Process -Id $script:guard.Id -Force -ErrorAction SilentlyContinue; $script:guard = $null }
  try { $script:word.Quit(0) } catch { }
  Start-Sleep 1
  if ($script:wordId) { Stop-Process -Id $script:wordId -Force -ErrorAction SilentlyContinue }   # only the one this script started
  $script:word = $null; $script:wordId = 0
}
try {
  function Case([string]$part, [string]$name, [scriptblock]$make) {
    if ($script:Part -and $part -notmatch "^($script:Part)$") { return }
    "================ CASE $name"
    $script:asked++; $path = Join-Path $folder "$name.docx"; $done = $false
    foreach ($try in 1..3) {
      try {
        StartWord
        if ($script:asked -eq 1) { "Word $($word.Version) build $($word.Build), system culture $((Get-Culture).Name), time zone $((Get-TimeZone).Id)" }
        $doc = $word.Documents.Add(); & $make $doc $word.Selection
        $doc.SaveAs2($path, 16); $doc.Close(0); $done = $true
      } catch { "CASE $name try $try FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber) windows: $([WordWindows]::Of($script:wordId))" }
      StopWord
      if ($done) { break }
    }
    if ($done) { "CASE $name made"; $script:made++; Dump $path } else { $script:failed += $name }
  }
  # ---- captions: Selection.InsertCaption(Label, Title, TitleAutoText, Position 0 above / 1 below, ExcludeLabel)
  Case 'captions' 'caption-in-text' { param($d, $s) $s.TypeText('one'); $s.TypeParagraph(); $s.TypeText('two'); $s.InsertCaption('Figure', ': a title', '', 1, 0); $s.TypeText('|caret') }
  Case 'captions' 'caption-in-the-middle' { param($d, $s) $s.TypeText('onetwo'); [void]$s.MoveLeft(1, 3); $s.InsertCaption('Figure', ' t', '', 0, 0); $s.TypeText('|caret') }
  Case 'captions' 'caption-in-empty-paragraph' { param($d, $s) $s.TypeText('one'); $s.TypeParagraph(); $s.InsertCaption('Table', '', '', 1, 0) }
  Case 'captions' 'caption-table-above' { param($d, $s) $t = $d.Tables.Add($s.Range, 2, 2); $t.Select(); $word.Selection.InsertCaption('Table', ' t', '', 0, 0) }
  Case 'captions' 'caption-table-below' { param($d, $s) $t = $d.Tables.Add($s.Range, 2, 2); $t.Select(); $word.Selection.InsertCaption('Table', ' t', '', 1, 0) }
  Case 'captions' 'caption-own-label' { param($d, $s) $l = $word.CaptionLabels.Add("$([char]0x05D0)$([char]0x05D9)$([char]0x05D5)$([char]0x05E8)"); $l.NumberStyle = 45; $s.TypeText('one'); $s.InsertCaption($l.Name, ' t', '', 1, 0); $l.NumberStyle = 0; $s.InsertCaption($l.Name, ' u', '', 1, 0) }
  Case 'captions' 'caption-own-label-spaces' { param($d, $s) $l = $word.CaptionLabels.Add('My Label'); $s.TypeText('one'); $s.InsertCaption('My Label', ' t', '', 1, 0); $l.Delete() }
  Case 'captions' 'caption-number-styles' { param($d, $s) $l = $word.CaptionLabels.Item('Figure'); foreach ($n in 0, 1, 2, 3, 4, 45, 47) { try { $l.NumberStyle = $n; "style $n read back: $($word.CaptionLabels.Item('Figure').NumberStyle)"; $s.InsertCaption('Figure', " style $n", '', 1, 0) } catch { "style $n : $($_.Exception.Message)" } }; $l.NumberStyle = 0 }
  Case 'captions' 'caption-no-label' { param($d, $s) $s.TypeText('one'); $s.InsertCaption('Figure', ' t', '', 1, 1) }
  Case 'captions' 'caption-chapter' { param($d, $s) $s.TypeText('Chapter'); $d.Paragraphs.Item(1).Style = 'Heading 1'; $lt = $word.ListGalleries.Item(3).ListTemplates.Item(5); $lt.ListLevels.Item(1).LinkedStyle = 'Heading 1'
    $d.Paragraphs.Item(1).Range.ListFormat.ApplyListTemplate($lt); $s.TypeParagraph(); $s.TypeText('text'); $l = $word.CaptionLabels.Item('Figure'); $l.IncludeChapterNumber = $true; $l.ChapterStyleLevel = 1; $l.Separator = 0; "chapter read back: $($word.CaptionLabels.Item('Figure').IncludeChapterNumber)"
    $s.InsertCaption('Figure', ' t', '', 1, 0); $l.IncludeChapterNumber = $false }
  Case 'captions' 'caption-right-to-left' { param($d, $s) $s.RtlPara(); $s.RtlRun(); $s.TypeText('one'); $s.InsertCaption('Figure', ' t', '', 1, 0) }
  # own counters: what Update makes of each code, with a heading for \s
  Case 'captions' 'counters' { param($d, $s) $s.TypeText('H'); $d.Paragraphs.Item(1).Style = 'Heading 1'; $s.TypeParagraph()
    foreach ($code in 'SEQ A', 'SEQ A \n', 'SEQ A \c', 'SEQ A \r 7', 'SEQ A', 'SEQ A \h', 'SEQ A \* hebrew1', 'SEQ A \r 0', 'SEQ a', 'SEQ B \c', 'SEQ A \s 1', 'SEQ A \r 3 \c', 'SEQ "A B"', 'SEQ A_B', 'SEQ', 'SEQ A Mark', 'SEQ A \* MERGEFORMAT') {
      $f = $d.Fields.Add($s.Range, -1, $code, $false); [void]$f.Update(); [void]$s.EndKey(6); "[$code] -> '$($f.Result.Text)'"; $s.TypeText(' ') } }
  # SEQ with a bookmark after the name: the bookmark there (on the second A, before and after the asking field), and one that is not; does it move A on?
  Case 'counting' 'counter-at-bookmark' { param($d, $s) foreach ($n in 1..3) { [void]$d.Fields.Add($s.Range, -1, 'SEQ A', $false); [void]$s.EndKey(6); $s.TypeText(' ') }
    [void]$d.Bookmarks.Add('Mark', $d.Fields.Item(2).Result)
    foreach ($code in 'SEQ A Mark', 'SEQ A', 'SEQ B Mark', 'SEQ B', 'SEQ A Late', 'SEQ A Nowhere', 'SEQ A', 'SEQ A') { [void]$d.Fields.Add($s.Range, -1, $code, $false); [void]$s.EndKey(6); $s.TypeText(' ') }
    [void]$d.Bookmarks.Add('Late', $d.Fields.Item($d.Fields.Count).Result); [void]$d.Fields.Update()
    "$($d.Fields.Count) fields: " + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # ') }
  # ---- counting: a body of lines '1:code # code' (style: 0 text, 1 to 3 a heading of that level), all fields updated twice, what each one shows printed by line
  function Lines($d, $s, [string[]]$lines) {
    $n = 0
    foreach ($line in $lines) { $n++; if ($n -gt 1) { $s.TypeParagraph() }
      $level = [int]$line.Substring(0, 1); $s.Style = $(if ($level) { "Heading $level" } else { 'Normal' }); $s.TypeText("line $n ")
      foreach ($code in ($line.Substring(2) -split ' # ' | Where-Object { $_ })) { [void]$d.Fields.Add($s.Range, -1, $code, $false); [void]$s.EndKey(6); $s.TypeText(' ') } }
    Shown $d 'updated'; Shown $d 'updated again' }
  function Shown($d, [string]$when) { [void]$d.Fields.Update()
    "${when}: " + (($d.Paragraphs | ForEach-Object { $p = $_; $of = @($p.Range.Fields | ForEach-Object { "$($_.Code.Text.Trim())->'$($_.Result.Text)'" }); if ($of.Count) { "[$($p.Style.NameLocal)] $($of -join ' ')" } }) -join ' # ') }
  # SEQ \s inside the heading that starts it over, a caption after it; twice
  Case 'counting' 'seq-in-heading' { param($d, $s) Lines $d $s '1:SEQ A \s 1', '0:SEQ A \s 1', '1:SEQ A \s 1', '0:SEQ A \s 1', '0:SEQ A \s 1' }
  Case 'counting' 'seq-in-heading-after-captions' { param($d, $s) Lines $d $s '0:SEQ A \s 1', '0:SEQ A \s 1', '1:SEQ A \s 1 # SEQ A \s 1', '0:SEQ A \s 1', '1:', '0:SEQ A \s 1', '0:SEQ A \s 1' }
  # which levels start it over: \s 1 after a heading 2, \s 2 after a heading 1, 2 and 3
  Case 'counting' 'seq-levels' { param($d, $s) Lines $d $s '1:', '0:SEQ A \s 1 # SEQ B \s 2', '2:SEQ A \s 1 # SEQ B \s 2', '0:SEQ A \s 1 # SEQ B \s 2', '3:', '0:SEQ A \s 1 # SEQ B \s 2', '1:', '0:SEQ A \s 1 # SEQ B \s 2' }
  # the \s of one field and another field of the same name without it, on both sides of a heading
  Case 'counting' 'seq-level-of-one-field' { param($d, $s) Lines $d $s '0:SEQ A \s 1', '0:SEQ A', '1:', '0:SEQ A', '0:SEQ A \s 1', '0:SEQ A', '1:', '0:SEQ A \s 1', '0:SEQ A \s 1 \c', '1:', '0:SEQ A \s 1 \c', '0:SEQ A \s 1' }
  # \h with a format switch
  Case 'counting' 'seq-hidden' { param($d, $s) Lines $d $s '0:SEQ A \h', '0:SEQ A \h \* ARABIC', '0:SEQ A \h \* MERGEFORMAT', '0:SEQ A \* MERGEFORMAT \h', '0:SEQ A \h \* hebrew1', '0:SEQ A \h \* CHARFORMAT', '0:SEQ A \h \r 9', '0:SEQ A \h \r 20 \* ARABIC', '0:SEQ A' }
  # a table row with a counter in it, and a heading, deleted while changes are tracked
  function Tracked($d, [scriptblock]$delete) { $d.TrackRevisions = $true; & $delete; $d.TrackRevisions = $false; "revisions: $($d.Revisions.Count)"
    foreach ($view in $true, $false) { $word.ActiveWindow.View.ShowRevisionsAndComments = $view; $word.ActiveWindow.View.RevisionsView = 0; Shown $d "changes shown $view" } }
  Case 'counting' 'seq-in-deleted-row' { param($d, $s) $t = $d.Tables.Add($s.Range, 3, 1)
    foreach ($row in 1..3) { $t.Cell($row, 1).Range.Text = "row $row "; $r = $t.Cell($row, 1).Range; [void]$r.MoveEnd(1, -1); $r.Collapse(0); [void]$d.Fields.Add($r, -1, 'SEQ A', $false) }
    [void]$s.EndKey(6); [void]$d.Fields.Add($s.Range, -1, 'SEQ A', $false); Shown $d 'whole'
    Tracked $d { $d.Tables.Item(1).Rows.Item(2).Delete() } }
  Case 'counting' 'seq-after-deleted-heading' { param($d, $s) Lines $d $s '0:SEQ A \s 1', '0:SEQ A \s 1', '1:', '0:SEQ A \s 1', '0:SEQ A \s 1'
    Tracked $d { [void]$d.Paragraphs.Item(3).Range.Delete() } }
  # references to a caption's number, one before it and one after, and a caption put in above both: what one update gives, and a second
  Case 'counting' 'ref-to-moved-caption' { param($d, $s) $s.TypeText('top'); $s.TypeParagraph(); [void]$d.Fields.Add($s.Range, -1, 'REF Cap', $false); [void]$s.EndKey(6); $s.TypeParagraph()
    $s.TypeText('Figure '); $from = $s.Start; $f = $d.Fields.Add($s.Range, -1, 'SEQ Figure', $false); [void]$s.EndKey(6); [void]$d.Bookmarks.Add('Cap', $d.Range($from - 7, $f.Result.End + 1)); $s.TypeParagraph()
    [void]$d.Fields.Add($s.Range, -1, 'REF Cap', $false); [void]$s.EndKey(6); [void]$d.Fields.Update(); Shown $d 'before'
    $r = $d.Range(0, 0); [void]$d.Fields.Add($r, -1, 'SEQ Figure', $false)
    "not updated: " + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # '); Shown $d 'one update'; Shown $d 'a second update' }
  # counter names: which name Word reads from each way of writing it (a name met before goes on counting), and what Word itself writes for such a label
  Case 'names' 'counter-names' { param($d, $s) $g = [char]0x05F4; $open = [char]0x201C; $close = [char]0x201D
    foreach ($code in 'SEQ "My Label"', 'SEQ My_Label', 'SEQ "My Label" \* ARABIC', "SEQ ${open}My Label${close}", 'SEQ My', "SEQ A${g}B", "SEQ `"A${g}B`"", 'SEQ "A\"B"', 'SEQ "A\"B"', 'SEQ "A\\B"', 'SEQ "A\\B"', 'SEQ "AB"', 'SEQ "A"', 'SEQ "A=B"', 'SEQ A=B') {
      try { $f = $d.Fields.Add($s.Range, -1, $code, $false); [void]$f.Update(); [void]$s.EndKey(6); "[$code] -> '$($f.Result.Text)' code '$($f.Code.Text)'" } catch { "[$code]: $($_.Exception.Message)" }; $s.TypeText(' ') }
    $hebrew = "$([char]0x05D0)$([char]0x05D9)$([char]0x05D5)$([char]0x05E8)"
    foreach ($name in 'My Label', "$hebrew $hebrew", "$([char]0x05E8)$([char]0x05E9)$g$([char]0x05D9)", 'Q"R', 'Q\R') {
      try { $l = $word.CaptionLabels.Add($name); $s.InsertCaption($name, ' t', '', 1, 0); $s.InsertCaption($name, ' u', '', 1, 0); $f = $d.Fields.Item($d.Fields.Count); [void]$f.Update(); "label [$name] -> code '$($f.Code.Text)' result '$($f.Result.Text)'"; $l.Delete() } catch { "label [$name]: $($_.Exception.Message)" } } }
  # a counter and a caption deleted while changes are tracked: which numbers the later ones get, shown with the changes and without them, and what a reference to a deleted one gives
  Case 'names' 'tracked-deletion' { param($d, $s) foreach ($n in 1..4) { [void]$d.Fields.Add($s.Range, -1, 'SEQ T', $false); [void]$s.EndKey(6); $s.TypeText(' ') }
    [void]$d.Bookmarks.Add('Second', $d.Fields.Item(2).Result); [void]$d.Fields.Add($s.Range, -1, 'REF Second', $false); [void]$s.EndKey(6); [void]$d.Fields.Update()
    $d.TrackRevisions = $true; $f = $d.Fields.Item(2); $f.Select(); [void]$word.Selection.Delete(); $d.TrackRevisions = $false
    foreach ($view in $true, $false) { $word.ActiveWindow.View.ShowRevisionsAndComments = $view; [void]$d.Fields.Update(); "changes shown ${view}: " + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # ') }
    $d.Revisions.AcceptAll(); [void]$d.Fields.Update(); 'accepted: ' + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # ') }
  # three captions, the second one's paragraph deleted while changes are tracked, updated and saved with the changes shown / not shown: the number Word stores for the third
  foreach ($shown in $true, $false) { Case 'names' "deleted-caption-shown-$shown" { param($d, $s) foreach ($n in 1..3) { $s.InsertCaption('Figure', " title $n", '', 1, 0); $s.EndKey(6) | Out-Null; $s.TypeParagraph() }
    $d.TrackRevisions = $true; $p = $d.Paragraphs | Where-Object { $_.Range.Text -match 'title 2' } | Select-Object -First 1; [void]$p.Range.Delete(); $d.TrackRevisions = $false
    $word.ActiveWindow.View.ShowRevisionsAndComments = $shown; $word.ActiveWindow.View.RevisionsView = 0; [void]$d.Fields.Update()
    "changes shown ${shown}: " + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # ') } }
  # keepNext on a table with a caption below it, and a caption for a picture
  Case 'names' 'caption-of-picture' { param($d, $s) Add-Type -AssemblyName System.Drawing; $file = Join-Path $folder 'dot.png'; $b = New-Object Drawing.Bitmap 20, 20; $b.Save($file); $b.Dispose()
    $s.TypeText('one'); $s.TypeParagraph(); $p = $d.InlineShapes.AddPicture($file, $false, $true, $s.Range); $p.Select(); $word.Selection.InsertCaption('Figure', ' t', '', 1, 0) }
  # ---- cross-references: Selection.InsertCrossReference(Type, Kind, Item, InsertAsHyperlink, IncludePosition, SeparateNumbers, SeparatorString)
  function Sources($d, $s) {
    $s.TypeText('First heading'); $d.Paragraphs.Item(1).Style = 'Heading 1'; $s.TypeParagraph(); $s.Style = 'Normal'
    $s.TypeText('text with a note'); $d.Footnotes.Add($s.Range).Range.Text = 'foot'; [void]$s.EndKey(6); $s.TypeText(' and an endnote'); $d.Endnotes.Add($s.Range).Range.Text = 'end'; [void]$s.EndKey(6); $s.TypeParagraph()
    $s.TypeText('item one'); $s.Range.ListFormat.ApplyNumberDefault(); $s.TypeParagraph(); $s.TypeText('item two'); $s.TypeParagraph(); $s.Range.ListFormat.RemoveNumbers(); $s.Style = 'Normal'
    $s.TypeText('marked'); $r = $d.Paragraphs.Item($d.Paragraphs.Count).Range; [void]$r.MoveEnd(1, -1); [void]$d.Bookmarks.Add('Mark', $r); [void]$s.EndKey(6)
    $s.InsertCaption('Figure', ': the title', '', 1, 0); [void]$s.EndKey(6); $s.TypeParagraph(); $s.Style = 'Normal'; $s.TypeText('refs: ')
  }
  $kinds = [ordered]@{ 'text' = -1; 'number-relative' = -2; 'number-no-context' = -3; 'number-full' = -4; 'page' = 7; 'position' = 15 }
  function References($d, $s, $type) { Sources $d $s; foreach ($k in $kinds.GetEnumerator()) { try { $s.TypeText("[$($k.Key)] "); $s.InsertCrossReference($type, $k.Value, 1, $true, $false); $s.TypeText(' ') } catch { "$type $($k.Key): $($_.Exception.Message)" } } }
  Case 'references' 'ref-heading' { param($d, $s) References $d $s 1 }
  Case 'references' 'ref-item' { param($d, $s) References $d $s 0 }
  Case 'references' 'ref-bookmark' { param($d, $s) References $d $s 2 }
  Case 'references' 'ref-notes' { param($d, $s) Sources $d $s; foreach ($p in @(3, 5), @(3, 16), @(3, 7), @(3, 15), @(4, 6), @(4, 17), @(4, 7)) { try { $s.TypeText("[$($p[0]) $($p[1])] "); $s.InsertCrossReference($p[0], $p[1], 1, $true, $false); $s.TypeText(' ') } catch { "note $($p -join ' '): $($_.Exception.Message)" } } }
  Case 'references' 'ref-caption' { param($d, $s) Sources $d $s; foreach ($k in 2, 3, 4, 7, 15) { try { $s.TypeText("[$k] "); $s.InsertCrossReference('Figure', $k, 1, $true, $false); $s.TypeText(' ') } catch { "caption ${k}: $($_.Exception.Message)" } } }
  # the relative number of an item of level 2 (1.1, or 1(a)), from a plain paragraph after the list and from a text box; then a paragraph whose number was taken off
  Case 'references' 'ref-relative-place' { param($d, $s) $s.Range.ListFormat.ApplyOutlineNumberDefault(); $s.TypeText('level one'); $s.TypeParagraph(); $s.Range.ListFormat.ListIndent(); $s.TypeText('level two'); $s.TypeParagraph(); $s.TypeText('level two again'); $s.TypeParagraph()
    $s.Range.ListFormat.RemoveNumbers(); $s.TypeText('after: '); foreach ($k in -2, -3, -4) { $s.InsertCrossReference(0, $k, 2, $true, $false); $s.TypeText(' ') }
    $box = $d.Shapes.AddTextbox(1, 300, 300, 200, 60); $box.TextFrame.TextRange.InsertCrossReference(0, -2, 2, $true, $false)
    "after the list: " + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # '); "in a box: $($box.TextFrame.TextRange.Text)"
    $d.Paragraphs.Item(2).Range.ListFormat.RemoveNumbers(); [void]$d.Fields.Update(); 'number taken off: ' + (($d.Fields | ForEach-Object { "$($_.Code.Text)->$($_.Result.Text)" }) -join ' # ') }
  Case 'references' 'ref-no-link-with-position' { param($d, $s) Sources $d $s; $s.InsertCrossReference(1, -1, 1, $false, $false); $s.TypeText(' '); $s.InsertCrossReference(1, -4, 1, $true, $true); $s.TypeText(' '); $s.InsertCrossReference(1, 7, 1, $true, $true) }
  Case 'references' 'ref-right-to-left' { param($d, $s) Sources $d $s; $s.TypeParagraph(); $s.RtlPara(); $s.RtlRun(); $s.InsertCrossReference(1, -1, 1, $true, $false); $s.TypeText(' '); $s.InsertCrossReference(1, 7, 1, $true, $false) }
  Case 'references' 'ref-edit-then-update' { param($d, $s) Sources $d $s; $s.InsertCrossReference('Figure', 3, 1, $true, $false); $r = $d.Range(0, 0); $r.InsertParagraphBefore(); $d.Range(0, 0).Select(); $word.Selection.InsertCaption('Figure', ' before', '', 0, 0); [void]$d.Fields.Update()
    foreach ($f in $d.Fields) { "$($f.Code.Text) -> $($f.Result.Text)" } }
  # ---- dates. InsertDateTime(DateTimeFormat, InsertAsField, InsertAsFullWidth, DateLanguage 10 = right to left, CalendarType 0 western, 2 Hebrew)
  Case 'dates' 'date-dialog-hebrew' { param($d, $s) $s.RtlPara(); $s.RtlRun(); foreach ($field in $true, $false) { foreach ($picture in 'd MMMM yyyy', 'dddd, d MMMM yyyy', 'dd/MM/yyyy') { foreach ($calendar in 0, 2) { try { $s.InsertDateTime($picture, $field, $false, 10, $calendar) } catch { "$picture $field ${calendar}: $($_.Exception.Message)" }; [void]$s.EndKey(6); $s.TypeParagraph() } } } }
  Case 'dates' 'date-dialog-hebrew-latin' { param($d, $s) foreach ($field in $true, $false) { try { $s.InsertDateTime('d MMMM yyyy', $field, $false, 0, 2) } catch { $_.Exception.Message }; [void]$s.EndKey(6); $s.TypeParagraph() } }
  Case 'dates' 'info-fields' { param($d, $s) $s.TypeText('Head'); $d.Paragraphs.Item(1).Style = 'Heading 1'; $s.TypeParagraph()
    foreach ($code in 'TITLE', 'SUBJECT', 'AUTHOR', 'FILENAME', 'FILENAME \p', 'NUMWORDS', 'PAGE', 'NUMPAGES', 'SECTIONPAGES', 'STYLEREF "Heading 1"', 'STYLEREF 1', 'DOCPROPERTY Title', 'DATE', 'TIME', 'CREATEDATE', 'SAVEDATE', 'PRINTDATE', 'DATE \@ "d MMMM yyyy" \h') {
      $f = $d.Fields.Add($s.Range, -1, $code, $false); [void]$f.Update(); [void]$s.EndKey(6); "[$code] -> '$($f.Result.Text)'"; $s.TypeText(' ') } }
  if (-not $Part -or 'dates' -match "^($Part)$") {
    # what Word shows for a date in the Hebrew calendar: the file's creation date set to each day, its CREATEDATE fields updated
    '================ CASE hebrew-dates'
    $script:asked++; $missing = 0
    StartWord 900
    $base = Join-Path $folder 'hebrew-dates.docx'
    $doc = $word.Documents.Add()
    $codes = 'CREATEDATE \h \@ "d MMMM yyyy"', 'CREATEDATE \h', 'CREATEDATE \h \@ "dddd, d MMMM yyyy"', 'CREATEDATE \h \@ "dd/MM/yy"', 'CREATEDATE \h \@ "d M y"', 'CREATEDATE \h \@ "ddd dd MMM yyyy HH:mm"', 'CREATEDATE \h \@ "yyyy"', 'CREATEDATE \h \@ "MMMM"', 'CREATEDATE \@ "dddd, d MMMM yyyy"'
    try {
      foreach ($hebrew in $true, $false) { foreach ($code in $codes) { $r = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1); $f = $doc.Fields.Add($r, -1, $code, $false)
        $p = $doc.Paragraphs.Item($doc.Paragraphs.Count).Range; if ($hebrew) { $p.LanguageID = 1037; $p.Select(); $word.Selection.RtlPara(); $word.Selection.RtlRun() }; $doc.Content.InsertParagraphAfter() } }
      $doc.SaveAs2($base, 16)
    } finally { $doc.Close(0) }
    $dates = '2026-12-23T10:00:00', '2026-12-23T23:30:00', '2026-12-24T00:10:00', '2024-02-10T12:00:00', '2024-03-10T12:00:00', '2024-03-11T12:00:00', '2024-04-08T12:00:00', '2024-04-09T12:00:00', '2025-02-28T12:00:00', '2025-03-14T12:00:00',
      '2023-09-15T12:00:00', '2023-09-16T12:00:00', '2023-09-30T12:00:00', '2023-10-01T12:00:00', '2023-10-15T12:00:00', '2023-11-14T12:00:00', '2023-12-13T12:00:00', '2024-01-11T12:00:00', '2024-05-09T12:00:00', '2024-06-07T12:00:00', '2024-07-07T12:00:00', '2024-08-05T12:00:00', '2024-09-04T12:00:00',
      '2022-11-24T12:00:00', '2022-12-24T12:00:00', '2023-02-22T12:00:00', '2024-02-09T12:00:00', '2024-12-01T12:00:00', '2024-12-02T12:00:00', '2024-12-31T12:00:00', '2025-01-01T12:00:00', '2025-03-01T12:00:00', '2027-02-08T12:00:00', '2027-03-10T12:00:00',
      '2024-10-02T12:00:00', '2026-09-12T12:00:00', '2027-10-02T12:00:00', '2039-09-19T12:00:00', '2040-09-08T12:00:00', '1939-09-14T12:00:00', '1984-09-27T12:00:00', '2239-09-30T12:00:00'
    foreach ($date in $dates) {
      $file = Join-Path $folder 'hebrew-dates-one.docx'; Copy-Item $base $file -Force
      $utc = [DateTime]::Parse($date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
      Write-Part $file 'docProps/core.xml' ([regex]::Replace((Read-Part $file 'docProps/core.xml'), '(<dcterms:created[^>]*>)[^<]*', "`${1}$utc"))
      try { $doc = $word.Documents.Open($file, $false, $false, $false); [void]$doc.Fields.Update(); $shown = @($doc.Fields | ForEach-Object { $_.Result.Text }); "DATE $date => $($shown -join ' # ')"; $doc.Close(0) } catch { "DATE $date not made: $($_.Exception.Message)"; $missing++; StopWord; StartWord 900 }
    }
    '---- saved fields'; $doc = $word.Documents.Open($base, $false, $false, $false); try { [void]$doc.Fields.Update(); $doc.Save() } finally { $doc.Close(0) }; Dump $base
    if ($missing) { "CASE hebrew-dates FAILED: $missing dates not made"; $script:failed += 'hebrew-dates' } else { 'CASE hebrew-dates made'; $script:made++ }
  }
} finally { StopWord }
"CASES made $($script:made) of $($script:asked)"
if ($script:failed.Count -or $script:made -eq 0) { "FAILED: $($script:failed -join ', ')"; exit 1 }

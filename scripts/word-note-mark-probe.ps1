# What Backspace and Delete do in Word at a footnote's mark inside text, with the caret before the mark and behind it: Word's own
# commands (Selection.TypeBackspace / Delete) and real keys (SendKeys, when the window takes them). Run by word-automation-probe.yml.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $true
$word.DisplayAlerts = 0
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Namespace Probe -Name Window -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr window);'
function State($doc) {
    $s = $word.Selection
    $text = $doc.Paragraphs(1).Range.Text -replace [char]2, '#' -replace "`r", ''
    "text '$text', notes $($doc.Footnotes.Count), selection $($s.Start)-$($s.End)"
}
foreach ($how in 'command', 'key') {
    foreach ($case in @(@('behind', 'Backspace', 4), @('before', 'Backspace', 3), @('before', 'Delete', 3), @('behind', 'Delete', 4))) {
        $doc = $word.Documents.Add()
        $doc.Range().Text = 'abcdef'
        [void]$doc.Footnotes.Add($doc.Range(3, 3), [ref][Type]::Missing, 'note')
        $word.Selection.SetRange($case[2], $case[2])
        "$how, caret $($case[0]) the mark, $($case[1]): $(State $doc)"
        foreach ($press in 1, 2) {
            try {
                if ($how -eq 'command') {
                    if ($case[1] -eq 'Backspace') { $word.Selection.TypeBackspace() } else { [void]$word.Selection.Delete() }
                }
                else {
                    $word.Activate()
                    [void][Probe.Window]::SetForegroundWindow([IntPtr]$word.ActiveWindow.Hwnd)
                    [System.Windows.Forms.SendKeys]::SendWait($(if ($case[1] -eq 'Backspace') { '{BACKSPACE}' } else { '{DELETE}' }))
                    Start-Sleep -Milliseconds 700
                }
            } catch { "   press $press failed: $($_.Exception.Message)" }
            "   after press ${press}: $(State $doc)"
        }
        $doc.Close(0)
    }
}
$word.Quit(0)

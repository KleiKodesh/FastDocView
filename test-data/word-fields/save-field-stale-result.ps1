# GitHub Actions only (no local Word). Opens field-stale-result-v1.rtf and .docx in Word 16 (COM, hidden, no alerts), saves Word's .doc of each, then PDFs with
# "update fields before printing" off (<name>.<kind>.pdf) and on (<name>.<kind>.print-update.pdf)
# and lists every field's Type / Locked / Result and every paragraph as Word holds it. Run: powershell -File save-field-stale-result.ps1
$ErrorActionPreference = 'Stop'
$base = Join-Path $PSScriptRoot 'field-stale-result-v1'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
function Show-Doc($d, $label) {
    foreach ($f in $d.Fields) { Write-Output ("$label field type=$($f.Type) locked=$($f.Locked) code=[$($f.Code.Text)] result=[$($f.Result.Text)]") }
    foreach ($p in $d.Paragraphs) { Write-Output ("$label para [" + $p.Range.Text.TrimEnd([char]13) + "]") }
}
try {
    $w.Visible = $false
    $w.DisplayAlerts = 0
    $w.Options.DoNotPromptForConvert = $true
    $savedUpdateAtPrint = $w.Options.UpdateFieldsAtPrint
    $w.Options.UpdateFieldsAtPrint = $false
    foreach ($kind in @('rtf', 'docx')) {
        $d = $w.Documents.Open("$base.$kind", $false, $true, $false)
        $d.ActiveWindow.View.Type = 3
        $d.ActiveWindow.View.ShowFieldCodes = $false
        Show-Doc $d $kind
        $d.SaveAs2("$base.from-$kind.doc", 0)
        $d.SaveAs2("$base.$kind.pdf", 17)
        $d.Close(0)
        $w.Options.UpdateFieldsAtPrint = $true
        $d = $w.Documents.Open("$base.$kind", $false, $true, $false)
        $d.ActiveWindow.View.Type = 3
        $d.SaveAs2("$base.$kind.print-update.pdf", 17)
        $d.Close(0)
        $w.Options.UpdateFieldsAtPrint = $false
        $d = $w.Documents.Open("$base.from-$kind.doc", $false, $true, $false)
        $d.ActiveWindow.View.Type = 3
        Show-Doc $d "doc-from-$kind"
        $d.SaveAs2("$base.from-$kind.doc.pdf", 17)
        $d.Close(0)
    }
    Write-Output 'saved'
}
finally {
    try { $w.Options.UpdateFieldsAtPrint = $(if ($null -ne $savedUpdateAtPrint) { $savedUpdateAtPrint } else { $false }) } catch { }
    try { $w.Quit(0) } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch { }
    foreach ($id in $mine) { try { Stop-Process -Id $id -Force -ErrorAction Stop } catch { } }
}

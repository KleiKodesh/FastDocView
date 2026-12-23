# Footnote / endnote settings per section in real Word (sources: test-data/word-notes/make-note-sections-docx.py).
#   -Part print : what Word prints (its cross-reference list holds every note's number as printed), its options per section, its PDF,
#                 and the w:footnotePr / w:endnotePr it writes back untouched
#   -Part edit  : note-sections-v1.docx changed by Word's own FootnoteOptions / EndnoteOptions, one change a file, and what it writes
# Run in GitHub Actions: word-automation-probe.yml, script "scripts/word-note-sections.ps1".
param([string]$Part = 'all')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$sources = (Resolve-Path (Join-Path $PSScriptRoot '../test-data/word-notes')).Path
$out = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $out | Out-Null

function Read-Part([string]$path, [string]$name) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try { $reader = New-Object IO.StreamReader($zip.GetEntry($name).Open()); try { $reader.ReadToEnd() } finally { $reader.Dispose() } } finally { $zip.Dispose() }
}
function Show-Xml([string]$path) {
    $number = 0
    foreach ($section in [regex]::Matches((Read-Part $path 'word/document.xml'), '<w:sectPr[ >].*?</w:sectPr>')) {
        $number++
        "    sectPr ${number}: " + (([regex]::Matches($section.Value, '<w:(foot|end)notePr>.*?</w:\1notePr>|<w:(foot|end)notePr/>') | ForEach-Object Value) -join ' ')
    }
    "    settings: " + (([regex]::Matches((Read-Part $path 'word/settings.xml'), '<w:(foot|end)notePr>.*?</w:\1notePr>|<w:(foot|end)notePr/>') | ForEach-Object Value) -join ' ')
}
function Show-Options($doc) {
    for ($i = 1; $i -le $doc.Sections.Count; $i++) {
        $f = $doc.Sections.Item($i).Range.FootnoteOptions; $e = $doc.Sections.Item($i).Range.EndnoteOptions
        "    section ${i}: footnotes place $($f.Location) rule $($f.NumberingRule) style $($f.NumberStyle) start $($f.StartingNumber); endnotes place $($e.Location) rule $($e.NumberingRule) style $($e.NumberStyle) start $($e.StartingNumber)"
    }
}
function Show-Numbers($doc) {
    foreach ($kind in 3, 4) {      # wdRefTypeFootnote, wdRefTypeEndnote
        $items = @($doc.GetCrossReferenceItems($kind))
        "    $(if ($kind -eq 3) { 'footnotes' } else { 'endnotes' }): " + (($items | ForEach-Object { ($_ -replace ' (foot|end)note \d+.*$', '').Trim() }) -join ' | ')
    }
}

[Console]::OutputEncoding = [Text.Encoding]::UTF8
$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0
"Word $($word.Version) build $($word.Build)"
$failed = 0
try {
    if ($Part -in 'all', 'print') {
        foreach ($file in Get-ChildItem $sources -Filter 'note-*-v1.docx') {
            "$($file.BaseName)"
            try {
                $doc = $word.Documents.Open($file.FullName, $false, $true)
                try {
                    if ($file.BaseName -ne 'note-labels-v1') { Show-Options $doc }
                    $doc.Repaginate(); Show-Numbers $doc
                    $doc.SaveAs2((Join-Path $out "$($file.BaseName)-word.pdf"), 17)
                    $saved = Join-Path $out "$($file.BaseName)-word.docx"; $doc.SaveAs2($saved, 12)
                } finally { $doc.Close(0) }
                if ($file.BaseName -ne 'note-labels-v1') { Show-Xml $saved }
            } catch { $failed++; "    FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)" }
        }
    }
    if ($Part -in 'all', 'edit') {
        $edits = [ordered]@{
            'untouched'                      = { param($d) }
            'section 2 format hebrew1'       = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.NumberStyle = 45 }
            'section 2 start 5'              = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.StartingNumber = 5 }
            'section 2 each section'         = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.NumberingRule = 1 }
            'section 2 each page'            = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.NumberingRule = 2 }
            'section 2 start 5 each section' = { param($d) $o = $d.Sections.Item(2).Range.FootnoteOptions; $o.NumberingRule = 1; $o.StartingNumber = 5 }
            'section 2 all four'             = { param($d) $o = $d.Sections.Item(2).Range.FootnoteOptions; $o.Location = 1; $o.NumberStyle = 45; $o.NumberingRule = 1; $o.StartingNumber = 5 }
            'section 2 all four, then defaults' = { param($d) $o = $d.Sections.Item(2).Range.FootnoteOptions; $o.Location = 1; $o.NumberStyle = 45; $o.NumberingRule = 1; $o.StartingNumber = 5
                                                  $o.Location = 0; $o.NumberStyle = 0; $o.StartingNumber = 1; $o.NumberingRule = 0 }
            'section 2 beneath text'         = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.Location = 1 }
            'last section format hebrew1'    = { param($d) $d.Sections.Item(4).Range.FootnoteOptions.NumberStyle = 45 }
            'sections 2-3 format hebrew1'    = { param($d) $d.Range($d.Sections.Item(2).Range.Start, $d.Sections.Item(3).Range.End - 1).FootnoteOptions.NumberStyle = 45 }
            'whole document all four'        = { param($d) $o = $d.Content.FootnoteOptions; $o.Location = 1; $o.NumberStyle = 45; $o.NumberingRule = 1; $o.StartingNumber = 5 }
            'whole document format through Footnotes' = { param($d) $d.Footnotes.NumberStyle = 45 }
            'section 2 endnotes format hebrew1' = { param($d) $d.Sections.Item(2).Range.EndnoteOptions.NumberStyle = 45 }
            'section 2 endnotes each section from 5' = { param($d) $o = $d.Sections.Item(2).Range.EndnoteOptions; $o.NumberingRule = 1; $o.StartingNumber = 5 }
            'section 2 endnotes decimal'     = { param($d) $d.Sections.Item(2).Range.EndnoteOptions.NumberStyle = 0 }
            'section 2 endnotes at section end' = { param($d) $d.Sections.Item(2).Range.EndnoteOptions.Location = 0 }
            'whole document endnotes at section end' = { param($d) $d.Content.EndnoteOptions.Location = 0 }
            'endnotes at section end, back to document end' = { param($d) $d.Content.EndnoteOptions.Location = 0; $d.Content.EndnoteOptions.Location = 1 }
            'section 2 endnotes each page'   = { param($d) $d.Sections.Item(2).Range.EndnoteOptions.NumberingRule = 2 }
            'section 2 start 16383'          = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.StartingNumber = 16383 }
            'section 2 start 16384'          = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.StartingNumber = 16384 }
            'section 2 start 0'              = { param($d) $d.Sections.Item(2).Range.FootnoteOptions.StartingNumber = 0 }
        }
        $number = 0
        foreach ($name in $edits.Keys) {
            $number++; "$name"
            $doc = $word.Documents.Open((Join-Path $sources 'note-sections-v1.docx'), $false, $true)
            $saved = Join-Path $out ('edit-{0:00}.docx' -f $number)
            try {
                try { & $edits[$name] $doc } catch { "    Word refuses: $($_.Exception.Message)" }
                Show-Options $doc; $doc.Repaginate(); Show-Numbers $doc; $doc.SaveAs2($saved, 12)
            } catch { $failed++; "    FAILED: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)" } finally { $doc.Close(0) }
            Show-Xml $saved
        }
    }
} finally { $word.Quit(0) }
if ($failed) { "$failed failures"; exit 1 }

# How real Word writes its built-in styles into styles.xml when they are first used (docs/EDIT-FIDELITY.md, "Built-in styles").
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-styles-probe.ps1. Everything it saves is in the artifact (probe-out).
#   alone: each command and each usual style by itself in a new document: what comes into styles.xml with it
#   all  : every built-in style used once in one document
#   both in: a new document of Word's own; minimal-v1.docx (no theme, no defaults, only Normal); alone also in the app's notebook (right to left, its
#   own defaults); with English Word, then with Hebrew Word;
#   -Ui defaults: every style in the app's notebook, whose defaults are others than Word's own: with the minimal document's it shows all that a style
#            says itself (Word leaves out what the document's defaults say already); and the fonts Word shows for a style of theme fonts without a theme part
#   mixed: a file of Hebrew Word in English Word, and the other way round
param([ValidateSet('both', 'english', 'hebrew', 'defaults')][string]$Ui = 'both')
$ErrorActionPreference = 'Stop'
$root = $PWD.Path; $folder = Join-Path $root 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$minimal = Join-Path $root 'test-data/word-edit-fidelity/minimal-v1.docx'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$script:failed = 0

function Read-Part([string]$path, [string]$part) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try { $entry = $zip.GetEntry($part); if (-not $entry) { return '' }; $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8); try { $reader.ReadToEnd() } finally { $reader.Dispose() } }
  finally { $zip.Dispose() }
}
# styleId -> the style's XML
function Get-Written([string]$path) {
  $found = New-Object System.Collections.Specialized.OrderedDictionary      # ids differ by case
  foreach ($m in [regex]::Matches((Read-Part $path 'word/styles.xml'), '<w:style .*?</w:style>', 'Singleline')) { $found[[regex]::Match($m.Value, 'w:styleId="([^"]*)"').Groups[1].Value] = $m.Value }
  $found
}
function Save-Close($doc, [string]$name) { $path = Join-Path $folder "$name.docx"; if (Test-Path $path) { Remove-Item $path }; $null = $doc.SaveAs2($path, 12); $null = $doc.Close(0); $path }
function Open-New($word, [string]$from) { if ($from) { $copy = Join-Path $folder ('from-' + [guid]::NewGuid().ToString('N') + '.docx'); Copy-Item $from $copy; $word.Documents.Open($copy) } else { $word.Documents.Add() } }

$commands = [ordered]@{
  footnote  = { param($doc) $null = $doc.Footnotes.Add($doc.Range(5, 5), [Type]::Missing, 'note') }
  endnote   = { param($doc) $null = $doc.Endnotes.Add($doc.Range(5, 5), [Type]::Missing, 'note') }
  comment   = { param($doc) $null = $doc.Comments.Add($doc.Paragraphs.Item(1).Range, 'comment') }
  hyperlink = { param($doc) $r = $doc.Paragraphs.Item(1).Range; $null = $r.MoveEnd(1, -1); $null = $doc.Hyperlinks.Add($r, 'https://example.com/') }
  bullets   = { param($doc) $doc.Paragraphs.Item(1).Range.ListFormat.ApplyBulletDefault() }
  numbers   = { param($doc) $doc.Paragraphs.Item(1).Range.ListFormat.ApplyNumberDefault() }
  table     = { param($doc) $null = $doc.Tables.Add($doc.Paragraphs.Last.Range, 2, 2, 1, 0) }
  header    = { param($doc) $doc.Sections.Item(1).Headers.Item(1).Range.Text = 'header' }
  footer    = { param($doc) $doc.Sections.Item(1).Footers.Item(1).Range.Text = 'footer' }
  pagenumber = { param($doc) $null = $doc.Sections.Item(1).Footers.Item(1).PageNumbers.Add(1) }
  caption   = { param($doc) $doc.Paragraphs.Item(1).Range.InsertCaption('Figure') }
  contents  = { param($doc) $doc.Paragraphs.Item(1).Style = -2; $doc.Paragraphs.Item(2).Style = -3; $doc.Content.InsertParagraphAfter(); $null = $doc.TablesOfContents.Add($doc.Paragraphs.Last.Range, $true, 1, 3) }
  index     = { param($doc) $null = $doc.Indexes.MarkEntry($doc.Paragraphs.Item(1).Range, 'entry'); $doc.Content.InsertParagraphAfter(); $null = $doc.Indexes.Add($doc.Paragraphs.Last.Range) }
  linenumbers = { param($doc) $doc.PageSetup.LineNumbering.Active = -1 }
}
# WdBuiltinStyle: headings 1-9, Title, Subtitle, Quote, Intense Quote, List Paragraph, No Spacing, Strong, Emphasis, Header, Footer, Caption, TOC 1-3, Hyperlink, List Bullet, List Number, Plain Text, Body Text
$usual = @(-2, -3, -4, -5, -6, -7, -8, -9, -10, -63, -75, -181, -182, -180, -158, -88, -89, -32, -33, -35, -20, -21, -22, -86, -49, -50, -91, -67)

function Invoke-Alone($word, [string]$set, [string]$from) {
  $empty = Get-Written (Save-Close (Set-Text (Open-New $word $from)) "$set-alone-nothing")
  "== $set, nothing used: $($empty.Keys -join ', ')" | Out-Host
  $cases = [ordered]@{}
  foreach ($name in $commands.Keys) { $cases[$name] = $commands[$name] }
  foreach ($number in $usual) { $cases["style$number"] = { param($doc, $n) $p = $doc.Paragraphs.Item(1).Range; if ($doc.Styles.Item([int]$n).Type -eq 2) { $null = $p.MoveEnd(1, -1) }; $p.Style = [int]$n } }
  foreach ($name in $cases.Keys) {
    try {
      $doc = Set-Text (Open-New $word $from)
      & $cases[$name] $doc ($name -replace '^style', '')
      $path = Save-Close $doc "$set-alone-$name"
      $doc = $null
      $written = Get-Written $path
      "-- ${set} ${name}:" | Out-Host
      foreach ($id in $written.Keys) { if ($written[$id] -ne $empty[$id]) { "   $(if ($empty.Contains($id)) { 'CHANGED ' })$($written[$id])" | Out-Host } }
      $body = [regex]::Match((Read-Part $path 'word/document.xml'), '<w:body>.*?(?=<w:sectPr)', 'Singleline').Value
      "   body: $($body.Substring(0, [Math]::Min(700, $body.Length)))" | Out-Host
    } catch { $script:failed++; "-- FAIL ${set} ${name}: $($_.Exception.Message)" | Out-Host; if ($doc) { try { $doc.Close(0) } catch { }; $doc = $null } }
  }
}
function Set-Text($doc) { $doc.Content.Text = "first line`rsecond line"; $doc }

function Invoke-All($word, [string]$set, [string]$from) {
  $doc = Open-New $word $from
  $doc.Content.Text = "start"
  $names = @(foreach ($style in $doc.Styles) { if ($style.BuiltIn) { [pscustomobject]@{ Local = $style.NameLocal; Type = $style.Type } } })
  "== $set, all: $($names.Count) built-in styles" | Out-Host
  $refused = 0
  foreach ($style in $names) {
    try {
      $doc.Content.InsertParagraphAfter(); $p = $doc.Paragraphs.Last.Range
      if ($style.Type -eq 3) { $t = $doc.Tables.Add($p, 1, 1); $t.Style = $style.Local; $doc.Content.InsertParagraphAfter() }
      else { $p.InsertBefore('x'); $p = $doc.Paragraphs.Last.Range; if ($style.Type -eq 2) { $null = $p.MoveEnd(1, -1) }; $p.Style = $style.Local; $doc.Content.InsertParagraphAfter(); $doc.Paragraphs.Last.Range.Style = -1; $doc.Paragraphs.Last.Range.Font.Reset() }
    } catch { $refused++; "   refused: $($style.Local) (type $($style.Type)): $($_.Exception.Message)" | Out-Host }
  }
  $path = Save-Close $doc "$set-all"
  $xml = Read-Part $path 'word/styles.xml'
  [IO.File]::WriteAllText((Join-Path $folder "$set-all.styles.xml"), $xml, (New-Object Text.UTF8Encoding($false)))
  $written = Get-Written $path
  "   written: $($written.Count), refused: $refused" | Out-Host
  "   $([regex]::Match($xml, '<w:docDefaults>.*?</w:docDefaults>', 'Singleline').Value)" | Out-Host
  foreach ($id in $written.Keys) { if ($written[$id] -notmatch 'w:type="table"') { "   $($written[$id])" | Out-Host } }
}

function Start-Word {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false; $word.DisplayAlerts = 0; $word.ScreenUpdating = $false
  "Word $($word.Version) build $($word.Build), UI language $($word.LanguageSettings.LanguageID(2))" | Out-Host
  $word
}
function Stop-Word($word) { $word.Quit(0); $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($word); [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep 5 }

# minimal-v1.docx with the defaults the app gives its notebooks (NotebookTemplate.cs)
function New-Notebook {
  $path = Join-Path $folder 'notebook.docx'; Copy-Item -Force $minimal $path
  $xml = Read-Part $path 'word/styles.xml'
  $defaults = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Frank Ruehl Libre" w:hAnsi="Frank Ruehl Libre" w:cs="Frank Ruehl Libre"/><w:rtl/><w:sz w:val="28"/><w:szCs w:val="28"/><w:lang w:val="he-IL" w:bidi="he-IL"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:bidi/><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
  $xml = [regex]::Replace([regex]::Replace($xml, '<w:docDefaults>.*?</w:docDefaults>', '', 'Singleline'), '(<w:styles\b[^>]*>)', "`$1$defaults")
  $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
  try { $zip.GetEntry('word/styles.xml').Delete(); $writer = New-Object IO.StreamWriter($zip.CreateEntry('word/styles.xml').Open(), (New-Object Text.UTF8Encoding($false))); $writer.Write($xml); $writer.Dispose() } finally { $zip.Dispose() }
  $path
}

function Invoke-Set([string]$language) {
  $word = Start-Word
  try {
    foreach ($kind in 'new', 'minimal', 'notebook') {
      $from = switch ($kind) { 'new' { '' } 'minimal' { $minimal } 'notebook' { New-Notebook } }
      try { Invoke-Alone $word "$language-$kind" $from } catch { $script:failed++; "FAIL $language-$kind alone: $($_.Exception.Message)" | Out-Host }
      if ($kind -eq 'notebook') { continue }
      try { Invoke-All $word "$language-$kind" $from } catch { $script:failed++; "FAIL $language-$kind all: $($_.Exception.Message)" | Out-Host }
    }
  } finally { Stop-Word $word }
}
function Invoke-Mixed([string]$language, [string]$other) {
  $from = Join-Path $folder "$other-new-alone-nothing.docx"
  if (-not (Test-Path $from)) { return }
  $word = Start-Word
  try { Invoke-Alone $word "$language-on-$other" $from } catch { $script:failed++; "FAIL $language on ${other}: $($_.Exception.Message)" | Out-Host } finally { Stop-Word $word }
}

function Install-Office([string]$content) {
  $config = Join-Path $root 'odt\styles-probe.xml'
  "<Configuration>$content<Display Level=`"None`" AcceptEULA=`"TRUE`" /><Property Name=`"AUTOACTIVATE`" Value=`"0`" /><Property Name=`"FORCEAPPSHUTDOWN`" Value=`"TRUE`" /><Updates Enabled=`"FALSE`" /></Configuration>" | Set-Content $config
  $p = Start-Process (Join-Path $root 'odt\setup.exe') -ArgumentList '/configure', "`"$config`"" -Wait -PassThru
  "Office Deployment Tool: exit code $($p.ExitCode)" | Out-Host
}
function Set-Ui([string]$tag) {
  $key = 'HKCU:\Software\Microsoft\Office\16.0\Common\LanguageResources'
  if (-not (Test-Path $key)) { New-Item -Force $key | Out-Null }
  Set-ItemProperty $key UILanguageTag $tag; Set-ItemProperty $key PreferredEditingLanguage $tag
  $normal = Join-Path $env:APPDATA 'Microsoft\Templates\Normal.dotm'; if (Test-Path $normal) { Remove-Item $normal }      # Word makes it again, in its language
}

if ($Ui -eq 'defaults') {
  $word = Start-Word
  try {
    Invoke-All $word 'english-notebook' (New-Notebook)
    $path = New-Notebook; $xml = Read-Part $path 'word/styles.xml'
    $xml = $xml.Replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:color w:val="112233" w:themeColor="accent1" w:themeShade="BF"/></w:rPr></w:style></w:styles>')
    $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
    try { "parts: $($zip.Entries.FullName -join ', ')"; $zip.GetEntry('word/styles.xml').Delete(); $writer = New-Object IO.StreamWriter($zip.CreateEntry('word/styles.xml').Open(), (New-Object Text.UTF8Encoding($false))); $writer.Write($xml); $writer.Dispose() } finally { $zip.Dispose() }
    $doc = Set-Text (Open-New $word $path); $p = $doc.Paragraphs.Item(1).Range; $p.Style = -5; $f = $p.Font
    "theme fonts without a theme part: $($f.Name), right to left $($f.NameBi), color $($f.Color) (of the text $($doc.Paragraphs.Item(2).Range.Font.Name), $($doc.Paragraphs.Item(2).Range.Font.NameBi))"
    $null = Save-Close $doc 'english-notebook-theme'
  } finally { Stop-Word $word }
}
if ($Ui -in 'both', 'english') { Invoke-Set 'english' }
if ($Ui -in 'both', 'hebrew') {
  $add = '<Add OfficeClientEdition="64" Channel="PerpetualVL2024"><Product ID="ProPlus2024Volume">{0}' + (-join ('Access', 'Excel', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'PowerPoint', 'Publisher' | ForEach-Object { "<ExcludeApp ID=`"$_`" />" })) + '</Product></Add>'
  Install-Office ($add -f '<Language ID="en-us" /><Language ID="he-il" />')
  Set-Ui 'he-il'
  $word = Start-Word; $language = $word.LanguageSettings.LanguageID(2); Stop-Word $word
  if ($language -ne 1037) {
    'The UI is not Hebrew yet: English is taken away' | Out-Host
    Install-Office '<Remove><Product ID="ProPlus2024Volume"><Language ID="en-us" /></Product></Remove>'
    Set-Ui 'he-il'
    $word = Start-Word; $language = $word.LanguageSettings.LanguageID(2); Stop-Word $word
    if ($language -ne 1037) { throw "Word's UI language is $language, not Hebrew" }
  }
  Invoke-Set 'hebrew'
  Invoke-Mixed 'hebrew' 'english'
  if ($Ui -eq 'both') { Set-Ui 'en-us'; Invoke-Mixed 'english' 'hebrew' }
}
Get-ChildItem $folder -Filter 'from-*.docx' | Remove-Item -ErrorAction SilentlyContinue
"done, $script:failed failed" | Out-Host

# What Word shows (ListFormat.ListString) for list labels at the edges, from .docx files written here part by part:
#   -Part formats: letter formats at large w:start values: "format value length first-10-characters last-character" (code points in hex)
#   -Part levels:  a bullet / decimal level whose w:lvlText is missing, empty or without w:val, and a malformed numbering.xml
# Run in GitHub Actions: word-automation-probe.yml, script "scripts/word-list-label-limits-probe.ps1".
param([ValidateSet('all', 'formats', 'levels')][string]$Part = 'all')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$out = Join-Path ([IO.Path]::GetTempPath()) 'word-list-label-limits'
New-Item -ItemType Directory -Force $out | Out-Null
$w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"'
$rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$pkg = 'http://schemas.openxmlformats.org/package/2006'
$type = 'application/vnd.openxmlformats-officedocument.wordprocessingml'

# one one-level list per entry of $levels (the w:lvl's inner XML), one paragraph each
function Write-Docx([string]$name, [string[]]$levels) {
    $path = Join-Path $out "$name.docx"
    Remove-Item $path -ErrorAction SilentlyContinue
    $abstract = ''; $nums = ''; $body = ''
    for ($i = 1; $i -le $levels.Count; $i++) {
        $abstract += "<w:abstractNum w:abstractNumId=`"$i`"><w:multiLevelType w:val=`"singleLevel`"/><w:lvl w:ilvl=`"0`">$($levels[$i - 1])</w:lvl></w:abstractNum>"
        $nums += "<w:num w:numId=`"$i`"><w:abstractNumId w:val=`"$i`"/></w:num>"
        $body += "<w:p><w:pPr><w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$i`"/></w:numPr></w:pPr><w:r><w:t>p$i</w:t></w:r></w:p>"
    }
    $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
    $parts = [ordered]@{
        '[Content_Types].xml' = "<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$type.document.main+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$type.numbering+xml`"/></Types>"
        '_rels/.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/numbering`" Target=`"numbering.xml`"/></Relationships>"
        'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
        'word/numbering.xml' = "<w:numbering $w>$abstract$nums</w:numbering>"
    }
    foreach ($part in $parts.Keys) {
        $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false)))
        $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$part]); $writer.Dispose()
    }
    $zip.Dispose()
    $path
}
function Hex([string]$s) { ($s.ToCharArray() | ForEach-Object { '{0:X4}' -f [int]$_ }) -join ' ' }

. "$PSScriptRoot/word-probe-cases.ps1"
function Read-Labels([string]$path, [scriptblock]$each) {
    Invoke-WordCase ([IO.Path]::GetFileNameWithoutExtension($path)) {
        $file = $script:word.Documents.Open($path, $false, $true)
        for ($i = 1; $i -le $file.Paragraphs.Count; $i++) { $format = $file.Paragraphs.Item($i).Range.ListFormat; & $each $i $format }
        $file.Close(0)
    }
}
try {
    if ($Part -in 'all', 'formats') {
        $formats = 'lowerLetter', 'upperLetter', 'hebrew1', 'hebrew2', 'russianLower', 'russianUpper', 'thaiLetters', 'arabicAlpha', 'arabicAbjad', 'chicago', 'lowerRoman', 'numberInDash',
                   'custom:a, ç, ĝ, ...', 'custom:А, Й, К, ...', 'custom:а, й, к, ...'
        foreach ($value in 520, 599, 660, 661, 700, 780, 781, 806, 807, 840, 841, 870, 871, 900, 901, 1000, 1230, 1231, 1234, 2000, 4000, 32767, 32768, 65535, 65536, 100000, 2147483647) {
            $levels = foreach ($format in $formats) {
                $fmt = if ($format -like 'custom:*') { "<mc:AlternateContent><mc:Choice Requires=`"w14`"><w:numFmt w:val=`"custom`" w:format=`"$($format.Substring(7))`"/></mc:Choice><mc:Fallback><w:numFmt w:val=`"decimal`"/></mc:Fallback></mc:AlternateContent>" }
                       else { "<w:numFmt w:val=`"$format`"/>" }
                "<w:start w:val=`"$value`"/>$fmt<w:lvlText w:val=`"%1`"/><w:lvlJc w:val=`"left`"/>"
            }
            Read-Labels (Write-Docx "start-$value" $levels) {
                param($i, $list)
                $label = [string]$list.ListString
                "LABEL`t$value`t$($formats[$i - 1])`t$($label.Length)`t$(Hex $label.Substring(0, [Math]::Min(4, $label.Length)))`t$(if ($label) { Hex $label.Substring($label.Length - 1) })`tvalue $($list.ListValue)"
            }
        }
    }
    if ($Part -in 'all', 'levels') {
        $cases = [ordered]@{}
        foreach ($format in 'bullet', 'decimal', 'lowerLetter') {
            $head = "<w:start w:val=`"3`"/><w:numFmt w:val=`"$format`"/>"
            $cases["$format, w:lvlText missing"] = "$head<w:lvlJc w:val=`"left`"/>"
            $cases["$format, w:lvlText empty"] = "$head<w:lvlText w:val=`"`"/><w:lvlJc w:val=`"left`"/>"
            $cases["$format, w:lvlText without w:val"] = "$head<w:lvlText/><w:lvlJc w:val=`"left`"/>"
            $cases["$format, w:lvlText null"] = "$head<w:lvlText w:null=`"1`"/><w:lvlJc w:val=`"left`"/>"
        }
        $cases['bullet, Symbol font, w:lvlText missing'] = '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlJc w:val="left"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>'
        $cases['w:numFmt and w:lvlText missing'] = '<w:start w:val="1"/><w:lvlJc w:val="left"/>'
        $names = @($cases.Keys)
        Read-Labels (Write-Docx 'levels' @($cases.Values)) { param($i, $list) "LEVEL`t$($names[$i - 1])`ttype $($list.ListType)`t[$(Hex ([string]$list.ListString))]" }
        Invoke-WordCase 'levels as text' {                                                                        # the labels as they are drawn
            $file = $script:word.Documents.Open((Join-Path $out 'levels.docx'), $false, $true)
            $file.SaveAs2((Join-Path $out 'levels.txt'), 7); $file.Close(0)
            Get-Content (Join-Path $out 'levels.txt') -Encoding Unicode | ForEach-Object { "TEXT`t[$(Hex $_)]" }
        }
        $path = Write-Docx 'malformed' @('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1" w:val="%1"/>')
        Invoke-WordCase 'malformed' {                                                                             # refused by Word: an answer too
            try { $file = $script:word.Documents.Open($path, $false, $true) } catch { "MALFORMED`trefused: $($_.Exception.Message)"; return }
            "MALFORMED`topened, [$($file.Paragraphs.Item(1).Range.ListFormat.ListString)]"; $file.Close(0)
        }
    }
}
finally { Stop-ProbeWord }
Complete-WordCases

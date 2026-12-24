# Does Word count, label and give a line to a list paragraph that ends a section, empty or holding only one thing? Every case is a .docx written here
# (its body: "one", the paragraph asked about, "three", "four", all items of one list), opened in Word: per paragraph its label, page and place
# down the page; saved beside it as .pdf (is the label drawn?), .doc and .rtf (files of the other formats for our own checks).
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/word-section-mark-probe.ps1 -Only <regex of case names>.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
. "$PSScriptRoot/word-probe-cases.ps1"

$ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
$page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
$section = "<w:sectPr>$page</w:sectPr>"
$item = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
function Item([string]$text, [string]$numbering = $item) { "<w:p><w:pPr>$numbering</w:pPr><w:r><w:t>$text</w:t></w:r></w:p>" }
# The paragraph that ends the section: its content, its numbering, its style, its mark's w:rPr and its spacing.
function Mark([string]$content = '', [string]$numbering = $item, [string]$style = '', [string]$markProperties = '', [string]$spacing = '') {
  $run = if ($markProperties) { "<w:rPr>$markProperties</w:rPr>" } else { '' }
  "<w:p><w:pPr>$style$numbering$spacing$run$section</w:pPr>$content</w:p>"
}
function Table { '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' }
$graphic = '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
$inline = "<w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"360000`" cy=`"360000`"/><wp:docPr id=`"1`" name=`"p`"/>$graphic</wp:inline></w:drawing></w:r>"
$anchored = "<w:r><w:drawing><wp:anchor distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`" simplePos=`"0`" relativeHeight=`"1`" behindDoc=`"0`" locked=`"0`" layoutInCell=`"1`" allowOverlap=`"1`"><wp:simplePos x=`"0`" y=`"0`"/><wp:positionH relativeFrom=`"column`"><wp:posOffset>2000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=`"paragraph`"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx=`"360000`" cy=`"360000`"/><wp:wrapNone/><wp:docPr id=`"1`" name=`"p`"/>$graphic</wp:anchor></w:drawing></w:r>"
$who = 'w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"'

function Write-Docx([string]$path, [string]$body, [string]$kind, [int]$mode) {
  Remove-Item $path -ErrorAction SilentlyContinue
  $type = if ($kind) { "<w:type w:val=`"$kind`"/>" } else { '' }
  $main = 'application/vnd.openxmlformats-officedocument.wordprocessingml'; $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $levels = -join (0..8 | ForEach-Object { "<w:lvl w:ilvl=`"$_`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%$($_ + 1).`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind w:left=`"$(720 * ($_ + 1))`" w:hanging=`"360`"/></w:pPr></w:lvl>" })
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"png`" ContentType=`"image/png`"/><Override PartName=`"/word/document.xml`" ContentType=`"$main.document.main+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$main.numbering+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$main.styles+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$main.settings+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/numbering`" Target=`"numbering.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/image`" Target=`"p.png`"/><Relationship Id=`"rId4`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId5`" Type=`"$rel/hyperlink`" Target=`"https://example.com/`" TargetMode=`"External`"/></Relationships>"
    'word/numbering.xml' = "<w:numbering $ns><w:abstractNum w:abstractNumId=`"1`"><w:multiLevelType w:val=`"multilevel`"/>$levels</w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"1`"/></w:num></w:numbering>"
    'word/styles.xml' = "<w:styles $ns><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Arial`" w:hAnsi=`"Arial`"/><w:sz w:val=`"24`"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/></w:style><w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"Counted`"><w:name w:val=`"Counted`"/><w:basedOn w:val=`"Normal`"/><w:pPr>$item</w:pPr></w:style></w:styles>"
    'word/settings.xml' = "<w:settings $ns><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"$mode`"/></w:compat></w:settings>"
    'word/document.xml' = "<w:document $ns><w:body>$body<w:sectPr>$type$page</w:sectPr></w:body></w:document>"
  }
  # a comment's and a note's part, only for a body that refers to them
  $asks = [ordered]@{ comments = 'commentReference'; footnotes = 'footnoteReference' }
  $contents = @{
    comments = '<w:comment w:id="0" w:author="a" w:date="2026-01-01T00:00:00Z" w:initials="a"><w:p><w:r><w:t>said</w:t></w:r></w:p></w:comment>'
    footnotes = '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>noted</w:t></w:r></w:p></w:footnote>'
  }
  foreach ($part in $asks.Keys) {
    if ($body -notmatch $asks[$part]) { continue }
    $parts['[Content_Types].xml'] = $parts['[Content_Types].xml'] -replace '</Types>', "<Override PartName=`"/word/$part.xml`" ContentType=`"$main.$part+xml`"/></Types>"
    $parts['word/_rels/document.xml.rels'] = $parts['word/_rels/document.xml.rels'] -replace '</Relationships>', "<Relationship Id=`"rId-$part`" Type=`"$rel/$part`" Target=`"$part.xml`"/></Relationships>"
    $parts["word/$part.xml"] = "<w:$part $ns>$($contents[$part])</w:$part>"
  }
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try {
    foreach ($name in $parts.Keys) {
      $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
      try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]) } finally { $writer.Dispose() }
    }
    $png = [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')
    $stream = $zip.CreateEntry('word/p.png').Open(); try { $stream.Write($png, 0, $png.Length) } finally { $stream.Dispose() }
  } finally { $zip.Dispose() }
}

function Case([string]$name, [string]$body, [string]$kind = '', [int]$mode = 15) {
  if ($Only -and $name -notmatch $Only) { return }
  $script:sourcePath = Join-Path $folder "$name.docx"; Write-Docx $script:sourcePath $body $kind $mode
  Invoke-WordCase $name {
    param($unused)
    $opened = $script:word.Documents.Open($script:sourcePath, $false, $true)
    if ($null -eq $opened) { throw 'Word did not open the file' }
    "mode $($opened.CompatibilityMode) pages $($opened.ComputeStatistics(2)) sections $($opened.Sections.Count) paragraphs $($opened.Paragraphs.Count)"
    if (-not $opened.Paragraphs.Count) { throw 'Word gave no paragraphs' }
    foreach ($paragraph in $opened.Paragraphs) {
      $range = $paragraph.Range; $start = $opened.Range($range.Start, $range.Start)
      $codes = -join ($range.Text.ToCharArray() | ForEach-Object { if ([int]$_ -lt 32) { "<$([int]$_)>" } else { $_ } })
      "  '$codes' label '$($range.ListFormat.ListString)' value $($range.ListFormat.ListValue) page $($start.Information(3)) top $($start.Information(6))"
    }
    $base = $script:sourcePath -replace '\.docx$', ''
    $opened.ExportAsFixedFormat("$base.pdf", 17)
    $opened.SaveAs2("$base.doc", 0); $opened.SaveAs2("$base.rtf", 6)
    $opened.Close(0)
  }
}
function Around([string]$middle) { (Item 'one') + $middle + (Item 'three') + (Item 'four') }

# 1. Empty: next page and continuous, in a list and not, in the compatibility modes, by a style, on another level
foreach ($mode in 11, 12, 14, 15) { Case "empty-mode-$mode" (Around (Mark)) '' $mode; Case "empty-continuous-mode-$mode" (Around (Mark)) 'continuous' $mode }
Case 'empty-no-list' (Around (Mark '' '')) 'continuous'
Case 'no-mark' (Around '') 'continuous'
Case 'empty-paragraph-no-section' (Around "<w:p><w:pPr>$item</w:pPr></w:p>") 'continuous'
Case 'empty-by-style' (Around (Mark '' '' '<w:pStyle w:val="Counted"/>')) 'continuous'
Case 'empty-level-2' ((Item 'one') + (Mark '' ($item -replace 'ilvl w:val="0"', 'ilvl w:val="1"')) + (Item 'sub' ($item -replace 'ilvl w:val="0"', 'ilvl w:val="1"')) + (Item 'four')) 'continuous'
Case 'empty-level-1-between-level-2' ((Item 'one') + (Item 'sub' ($item -replace 'ilvl w:val="0"', 'ilvl w:val="1"')) + (Mark) + (Item 'sub' ($item -replace 'ilvl w:val="0"', 'ilvl w:val="1"')) + (Item 'four')) 'continuous'
# 2. Where it stands
Case 'first-in-document' ((Mark) + (Item 'two') + (Item 'three')) 'continuous'
Case 'only-in-its-section' ((Item 'one') + (Mark) + (Mark) + (Item 'three')) 'continuous'
Case 'after-table' (Around ((Table) + (Mark))) 'continuous'
Case 'before-table' ((Item 'one') + (Mark) + (Table) + (Item 'four')) 'continuous'
# LibreOffice keeps the paragraph, numbered, after a framed one, and when all before it in its section are empty with a deleted mark
# (DomainMapper.cxx lcl_utext: GetIsPreviousParagraphFramed, bSingleParagraphAfterRedline)
$framed = '<w:framePr w:w="2000" w:h="600" w:hRule="exact" w:hSpace="180" w:wrap="around" w:vAnchor="text" w:hAnchor="page" w:x="8000" w:y="1"/>'
Case 'after-framed' ("<w:p><w:pPr>$framed$item</w:pPr><w:r><w:t>one</w:t></w:r></w:p>" + (Mark) + (Item 'three') + (Item 'four')) 'continuous'
Case 'after-framed-no-list' ((Item 'one') + "<w:p><w:pPr>$framed</w:pPr><w:r><w:t>framed</w:t></w:r></w:p>" + (Mark) + (Item 'three') + (Item 'four')) 'continuous'
Case 'after-deleted-empty' ((Item 'one') + (Mark '<w:r><w:t>two</w:t></w:r>') + "<w:p><w:pPr>$item<w:rPr><w:del $who/></w:rPr></w:pPr></w:p>" + (Mark) + (Item 'five')) 'continuous'
# 3. With one thing in it
Case 'text' (Around (Mark '<w:r><w:t>two</w:t></w:r>')) 'continuous'
Case 'empty-run' (Around (Mark '<w:r/>')) 'continuous'
Case 'empty-text' (Around (Mark '<w:r><w:t></w:t></w:r>')) 'continuous'
Case 'space' (Around (Mark '<w:r><w:t xml:space="preserve"> </w:t></w:r>')) 'continuous'
Case 'space-not-preserved' (Around (Mark '<w:r><w:t> </w:t></w:r>')) 'continuous'
Case 'text-spaces-not-preserved' (Around (Mark '<w:r><w:t> two </w:t></w:r><w:r><w:t>x</w:t></w:r>')) 'continuous'      # which spaces Word keeps
Case 'tab' (Around (Mark '<w:r><w:tab/></w:r>')) 'continuous'
Case 'line-break' (Around (Mark '<w:r><w:br/></w:r>')) 'continuous'
Case 'page-break' (Around (Mark '<w:r><w:br w:type="page"/></w:r>')) 'continuous'
Case 'column-break' (Around (Mark '<w:r><w:br w:type="column"/></w:r>')) 'continuous'
Case 'bookmark' (Around (Mark '<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>')) 'continuous'
Case 'bookmark-in-link-after-run' (Around (Mark '<w:r/><w:hyperlink w:anchor="here"><w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/></w:hyperlink>')) 'continuous'
# What holds no text itself: a link, a simple field, a tag, a content control, a tracked change - empty, holding an empty run or only a bookmark,
# alone or after an empty run
$bookmark = '<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>'
$holders = [ordered]@{
  'link-anchor' = '<w:hyperlink w:anchor="here">', '</w:hyperlink>'; 'link-address' = '<w:hyperlink r:id="rId5">', '</w:hyperlink>'; 'link-bare' = '<w:hyperlink>', '</w:hyperlink>'
  'simple-field' = '<w:fldSimple w:instr=" QUOTE &quot;&quot; ">', '</w:fldSimple>'; 'simple-field-blank' = '<w:fldSimple w:instr="">', '</w:fldSimple>'
  'smart-tag' = '<w:smartTag w:uri="urn:example" w:element="tag">', '</w:smartTag>'; 'custom-xml' = '<w:customXml w:uri="urn:example" w:element="tag">', '</w:customXml>'
  'content-control' = '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>', '</w:sdtContent></w:sdt>'
  'inserted' = "<w:ins $who>", '</w:ins>'; 'moved' = "<w:moveTo $who>", '</w:moveTo>'
}
foreach ($holder in $holders.Keys) {
  $open, $close = $holders[$holder]
  Case "holds-$holder-empty" (Around (Mark "$open$close")) 'continuous'
  Case "holds-$holder-run" (Around (Mark "$open<w:r/>$close")) 'continuous'
  Case "holds-$holder-bookmark" (Around (Mark "$open$bookmark$close")) 'continuous'
  Case "holds-$holder-bookmark-after-run" (Around (Mark "<w:r/>$open$bookmark$close")) 'continuous'
}
# What stands for a character: LibreOffice removes the paragraph with only an equation (appendStarMath does not set bParaChanged)
$math = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
Case 'sign-equation' (Around (Mark "<m:oMath $math><m:r><m:t>x</m:t></m:r></m:oMath>")) 'continuous'
Case 'sign-equation-paragraph' (Around (Mark "<m:oMathPara $math><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>")) 'continuous'
Case 'sign-equation-empty' (Around (Mark "<m:oMath $math/>")) 'continuous'
Case 'sign-comment' (Around (Mark '<w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>')) 'continuous'
Case 'sign-comment-range-only' (Around (Mark '<w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/>')) 'continuous'
Case 'sign-note' (Around (Mark '<w:r><w:footnoteReference w:id="1"/></w:r>')) 'continuous'
Case 'sign-symbol' (Around (Mark '<w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r>')) 'continuous'
Case 'sign-after-inserted-empty' ((Item 'one') + (Mark '<w:r><w:t>two</w:t></w:r>') + "<w:p><w:pPr>$item<w:rPr><w:ins $who/></w:rPr></w:pPr></w:p>" + (Mark) + (Item 'five')) 'continuous'
Case 'holds-run-then-bookmark' (Around (Mark "<w:r/>$bookmark")) 'continuous'
# Which white space of a w:t without xml:space="preserve" Word drops, and where the attribute may stand
foreach ($space in ([ordered]@{ 'tab' = '&#9;'; 'line-feed' = '&#10;'; 'return' = '&#13;'; 'no-break-space' = '&#160;'; 'ideographic-space' = '&#12288;'; 'em-space' = '&#8195;' }).GetEnumerator()) {
  Case "white-$($space.Key)" (Around (Mark "<w:r><w:t>$($space.Value)</w:t></w:r>")) 'continuous'
  Case "white-$($space.Key)-around-text" (Around (Mark "<w:r><w:t>$($space.Value)two$($space.Value)</w:t></w:r><w:r><w:t>x</w:t></w:r>")) 'continuous'
}
Case 'white-space-default' (Around (Mark '<w:r><w:t xml:space="default"> </w:t></w:r>')) 'continuous'
Case 'white-space-preserved-on-run' (Around (Mark '<w:r xml:space="preserve"><w:t> </w:t></w:r>')) 'continuous'
Case 'white-space-inside-text' (Around (Mark '<w:r><w:t>two  x</w:t></w:r>')) 'continuous'
Case 'white-space-deleted' (Around (Mark "<w:del $who><w:r><w:delText> </w:delText></w:r></w:del>")) 'continuous'
Case 'white-space-deleted-preserved' (Around (Mark "<w:del $who><w:r><w:delText xml:space=`"preserve`"> </w:delText></w:r></w:del>")) 'continuous'
Case 'white-tab-preserved' (Around (Mark '<w:r><w:t xml:space="preserve">&#9;</w:t></w:r>')) 'continuous'
Case 'picture-inline' (Around (Mark $inline)) 'continuous'
Case 'picture-anchored' (Around (Mark $anchored)) 'continuous'
Case 'field-empty' (Around (Mark '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>QUOTE ""</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')) 'continuous'
Case 'field-shown' (Around (Mark '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')) 'continuous'
Case 'field-hidden-entry' (Around (Mark '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>XE "entry"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')) 'continuous'
Case 'soft-hyphen' (Around (Mark '<w:r><w:softHyphen/></w:r>')) 'continuous'
Case 'hidden-text' (Around (Mark '<w:r><w:rPr><w:vanish/></w:rPr><w:t>two</w:t></w:r>')) 'continuous'
Case 'hidden-mark' (Around (Mark '' $item '' '<w:vanish/>')) 'continuous'
# 4. Tracked changes
Case 'inserted-text' (Around (Mark "<w:ins $who><w:r><w:t>two</w:t></w:r></w:ins>")) 'continuous'
Case 'deleted-text' (Around (Mark "<w:del $who><w:r><w:delText>two</w:delText></w:r></w:del>")) 'continuous'
Case 'inserted-mark' (Around (Mark '' $item '' "<w:ins $who/>")) 'continuous'
Case 'deleted-mark' (Around (Mark '' $item '' "<w:del $who/>")) 'continuous'
# An item that ends no section, its mark deleted or inserted: 'after-deleted-empty' shows that Word gives the empty one no number of its own
Case 'item-mark-deleted-empty' (Around "<w:p><w:pPr>$item<w:rPr><w:del $who/></w:rPr></w:pPr></w:p>") 'continuous'
Case 'item-mark-deleted-text' (Around "<w:p><w:pPr>$item<w:rPr><w:del $who/></w:rPr></w:pPr><w:r><w:t>two</w:t></w:r></w:p>") 'continuous'
Case 'item-mark-deleted-all' (Around "<w:p><w:pPr>$item<w:rPr><w:del $who/></w:rPr></w:pPr><w:del $who><w:r><w:delText>two</w:delText></w:r></w:del></w:p>") 'continuous'
Case 'item-mark-inserted-empty' (Around "<w:p><w:pPr>$item<w:rPr><w:ins $who/></w:rPr></w:pPr></w:p>") 'continuous'
# 5. Does the empty paragraph take a line? A page full but for it: 13.8 pt lines of Arial 12, 648 pt high, 46 of them
foreach ($lines in 45, 46, 47) {
  Case "full-page-$lines" ((-join (1..$lines | ForEach-Object { Item "l$_" })) + (Mark) + (Item 'after')) ''
  Case "full-page-continuous-$lines" ((-join (1..$lines | ForEach-Object { Item "l$_" })) + (Mark) + (Item 'after')) 'continuous'
}
# 6. Large text and spacing on the empty paragraph
Case 'empty-spacing' (Around (Mark '' $item '' '<w:sz w:val="72"/>' '<w:spacing w:before="480" w:after="480"/>')) 'continuous'
Complete-WordCases

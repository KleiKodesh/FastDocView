# What Word makes of values at and past the edge of what a table's properties may be (ECMA-376 wml.xsd takes most of them): put in with InsertXML, read back.
#   scripts/ask-word.sh scripts/word-table-limits-probe.ps1 --limit 15
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
$ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function Ask([string]$tblPr, [string]$trPr, [string]$tcPr) {
  $xml = "<pkg:package xmlns:pkg=`"http://schemas.microsoft.com/office/2006/xmlPackage`"><pkg:part pkg:name=`"/_rels/.rels`" pkg:contentType=`"application/vnd.openxmlformats-package.relationships+xml`"><pkg:xmlData><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`" Target=`"word/document.xml`"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name=`"/word/document.xml`" pkg:contentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"><pkg:xmlData><w:document xmlns:w=`"$ns`"><w:body><w:tbl><w:tblPr>$tblPr</w:tblPr><w:tblGrid><w:gridCol w:w=`"2000`"/></w:tblGrid><w:tr><w:trPr>$trPr</w:trPr><w:tc><w:tcPr>$tcPr</w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>"
  $d = $word.Documents.Add()
  try {
    $d.Content.InsertXML($xml)
    $x = New-Object Xml.XmlDocument; $x.LoadXml($d.Content.WordOpenXML); $t = $x.SelectSingleNode("//*[local-name()='body']/*[local-name()='tbl']")
    (@('tblPr', 'tblGrid', 'trPr', 'tcPr') | ForEach-Object { $n = $t.SelectSingleNode(".//*[local-name()='$_']"); if ($n) { $n.OuterXml -replace ' xmlns:\w+="[^"]*"', '' } }) -join ' '
  } catch { "ERROR $($_.Exception.Message -replace '\s+', ' ')" } finally { $d.Close(0) }
}
function Table([string]$one) { "tblPr $one => $(Ask $one '' '<w:tcW w:w="2000" w:type="dxa"/>')" }
function Row([string]$one) { "trPr $one => $(Ask '<w:tblW w:w="0" w:type="auto"/>' $one '<w:tcW w:w="2000" w:type="dxa"/>')" }
function Cell([string]$one) { "tcPr $one => $(Ask '<w:tblW w:w="0" w:type="auto"/>' '' $one)" }
try {
  "Word $($word.Version) $($word.Build)"
  foreach ($v in '31680', '31681', '32767', '100000', '-5', '12.5', '50%', '100pt') { Cell "<w:tcW w:w=`"$v`" w:type=`"dxa`"/>" }
  Cell '<w:tcW w:w="2500" w:type="pct"/>'; Cell '<w:tcW w:w="50%" w:type="pct"/>'; Cell '<w:tcW w:w="40000" w:type="pct"/>'
  foreach ($v in '-100', '31680', '31681', '5%') { Cell "<w:tcW w:w=`"2000`" w:type=`"dxa`"/><w:tcMar><w:left w:w=`"$v`" w:type=`"dxa`"/></w:tcMar>"; Table "<w:tblW w:w=`"0`" w:type=`"auto`"/><w:tblCellMar><w:left w:w=`"$v`" w:type=`"dxa`"/></w:tblCellMar>" }
  foreach ($v in '-20', '20', '1440', '31681') { Table "<w:tblW w:w=`"0`" w:type=`"auto`"/><w:tblCellSpacing w:w=`"$v`" w:type=`"dxa`"/>" }
  foreach ($v in '-5', '31681', '60%') { Table "<w:tblW w:w=`"$v`" w:type=`"dxa`"/>" }
  foreach ($v in '-500', '-31681', '31681') { Table "<w:tblW w:w=`"0`" w:type=`"auto`"/><w:tblInd w:w=`"$v`" w:type=`"dxa`"/>" }
  foreach ($v in '-5', '31680', '31681', '50%', '0') { Row "<w:trHeight w:val=`"$v`"/>" }
  foreach ($v in '0', '1', '96', '97', '255', '300') { Cell "<w:tcW w:w=`"2000`" w:type=`"dxa`"/><w:tcBorders><w:top w:val=`"single`" w:sz=`"$v`" w:space=`"0`" w:color=`"auto`"/></w:tcBorders>" }
  foreach ($v in '31', '32', '300') { Cell "<w:tcW w:w=`"2000`" w:type=`"dxa`"/><w:tcBorders><w:top w:val=`"single`" w:sz=`"4`" w:space=`"$v`" w:color=`"auto`"/></w:tcBorders>" }
  Cell '<w:tcW w:w="2000" w:type="dxa"/><w:tcBorders><w:top w:val="apples" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders>'
  Table '<w:tblW w:w="0" w:type="auto"/><w:jc w:val="both"/>'
  foreach ($v in 'A', '04A0') { Table "<w:tblW w:w=`"0`" w:type=`"auto`"/><w:tblLook w:val=`"$v`"/>" }
  foreach ($v in '720', '-720', '31681', '5%') { Table "<w:tblpPr w:leftFromText=`"180`" w:rightFromText=`"180`" w:vertAnchor=`"text`" w:horzAnchor=`"page`" w:tblpX=`"$v`" w:tblpY=`"100`"/><w:tblW w:w=`"0`" w:type=`"auto`"/>" }
  Cell '<w:tcW w:w="2000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="FF0000" w:themeFill="accent1" w:themeFillTint="9"/>'
} finally { $word.Quit(0) }

# Select-all paragraph edits on 50,000 paragraphs, this commit beside an earlier one on the same machine, the runs taken in turn
# (NOTES "Character-unit indents"), and on one table of -Rows rows of four cells, its style without parts, with banding, and with a part in character units. Every paragraph has a w14:paraId of its own, as Word writes them, so no two start tags are alike.
# Run in GitHub Actions: word-automation-probe.yml, input script = scripts/indent-speed-compare.ps1 (Word itself is not used),
# input harness = --paragraph-format (it installs .NET 10 and the submodules).
param([string]$Base = '14eca8bc', [int]$Paragraphs = 50000, [int]$Rounds = 5, [int]$Rows = 5000)
$ErrorActionPreference = 'Stop'
function Run([scriptblock]$command) { & $command; if ($LASTEXITCODE -ne 0) { throw "failed ($LASTEXITCODE): $command" } }
$work = Join-Path $env:RUNNER_TEMP 'indent-speed'; New-Item -ItemType Directory -Force $work | Out-Null
Run { git fetch -q --unshallow origin $env:GITHUB_REF_NAME }
$trees = [ordered]@{ base = (Join-Path $work 'base'); head = "$PWD" }
Run { git worktree add -q $trees.base $Base }
foreach ($name in $trees.Keys) {
  Run { git -C $trees[$name] submodule update -q --init --recursive }
  $folder = Join-Path $work "run-$name"; New-Item -ItemType Directory -Force $folder | Out-Null
  @"
<Project Sdk="Microsoft.NET.Sdk"><PropertyGroup><OutputType>Exe</OutputType><TargetFramework>net10.0</TargetFramework><Nullable>enable</Nullable><ImplicitUsings>enable</ImplicitUsings><AssemblyName>run-$name</AssemblyName></PropertyGroup>
<ItemGroup><ProjectReference Include="$($trees[$name])\FastDocView\FastDocView.csproj" /></ItemGroup></Project>
"@ | Set-Content (Join-Path $folder "run-$name.csproj")
  @'
using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using FastDocView;
using FastDocView.Docx;
int count = int.Parse(args[0]), rows = int.Parse(args[1]);
const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"S\"><w:name w:val=\"S\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:leftChars=\"300\" w:left=\"720\"/></w:pPr></w:style>"
    + "<w:style w:type=\"table\" w:styleId=\"TG\"><w:name w:val=\"Table Grid\"/></w:style>"
    + "<w:style w:type=\"table\" w:styleId=\"TS\"><w:name w:val=\"TS\"/><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr><w:tblStylePr w:type=\"band1Horz\"><w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"EEEEEE\"/></w:tcPr></w:tblStylePr></w:style>"
    + "<w:style w:type=\"table\" w:styleId=\"TU\"><w:name w:val=\"TU\"/><w:tblStylePr w:type=\"firstRow\"><w:pPr><w:ind w:leftChars=\"300\" w:left=\"720\"/></w:pPr></w:tblStylePr></w:style>";
var shapes = new (string Name, string Properties)[]
{
    ("no properties", ""), ("left=720", "<w:pPr><w:ind w:left=\"720\"/></w:pPr>"), ("units", "<w:pPr><w:ind w:leftChars=\"300\" w:left=\"720\" w:hangingChars=\"200\" w:hanging=\"480\"/></w:pPr>"), ("a style's units", "<w:pPr><w:pStyle w:val=\"S\"/></w:pPr>"),
    ("table, plain style", "TG"), ("table, banded style", "TS"), ("table, a part's units", "TU"),
};
var edits = new (string Name, DocxParagraphFormat Format)[]
{
    ("alignment", new() { Alignment = "center" }), ("start indent", new() { IndentStart = 2000 }), ("increase", new() { IndentSteps = 1 }), ("numbering", new() { List = "new:number:decimal:%1." }),
};
foreach (bool measured in new[] { false, true })      // the first pass over every shape and edit warms the compiler up
foreach ((string shape, string properties) in shapes)
{
    string path = Path.Combine(Path.GetDirectoryName(Environment.ProcessPath)!, "speed.docx");
    File.Delete(path);
    using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
    {
        void Part(string name, string xml) { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + xml); }
        const string M = "application/vnd.openxmlformats-officedocument.wordprocessingml.", O = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", R = "http://schemas.openxmlformats.org/package/2006/relationships";
        Part("[Content_Types].xml", $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"{M}document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{M}styles+xml\"/></Types>");
        Part("_rels/.rels", $"<Relationships xmlns=\"{R}\"><Relationship Id=\"r1\" Type=\"{O}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Part("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{R}\"><Relationship Id=\"r1\" Type=\"{O}/styles\" Target=\"styles.xml\"/></Relationships>");
        Part("word/styles.xml", $"<w:styles {W}>{Styles}</w:styles>");
        var body = new StringBuilder($"<w:document {W}><w:body>");
        bool inTable = shape.StartsWith("table");
        if (inTable)
        {
            body.Append($"<w:tbl><w:tblPr><w:tblStyle w:val=\"{properties}\"/><w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid>{string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"2000\"/>", 4))}</w:tblGrid>");
            for (int i = 0; i < rows; i++)
                body.Append("<w:tr><w:trPr><w:cantSplit/></w:trPr>").Append(string.Concat(Enumerable.Range(4 * i, 4).Select(cell =>
                    $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p w14:paraId=\"{0x10000000 + cell * 7:X8}\" w14:textId=\"77777777\"><w:r><w:t>cell number {cell} with a few words</w:t></w:r></w:p></w:tc>"))).Append("</w:tr>");
            body.Append("</w:tbl><w:p/>");
        }
        for (int i = 0; i < count && !inTable; i++) body.Append($"<w:p w14:paraId=\"{0x10000000 + i * 7:X8}\" w14:textId=\"77777777\">{properties}<w:r><w:t>paragraph number {i} with a line of text in it</w:t></w:r></w:p>");
        Part("word/document.xml", body.Append("</w:body></w:document>").ToString());
    }
    foreach ((string name, DocxParagraphFormat format) in edits)
    {
        if (shape.StartsWith("table") && format.List is not null) continue;      // no lists in cells
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, format)); document.Undo();      // compiled, the live body made
        GC.Collect(); GC.WaitForPendingFinalizers();
        long allocated = GC.GetAllocatedBytesForCurrentThread();
        var watch = Stopwatch.StartNew();
        document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(document.BlockCount - 1, format));
        if (measured) Console.WriteLine($"{shape}|{name}|{watch.Elapsed.TotalMilliseconds:0.0}|{(GC.GetAllocatedBytesForCurrentThread() - allocated) >> 20}");
    }
}
'@ | Set-Content (Join-Path $folder 'Program.cs')
  Run { dotnet build $folder -c Release -nologo -v q }
}
$times = @{}
foreach ($round in 1..$Rounds) {
  foreach ($name in $(if ($round % 2) { 'base', 'head' } else { 'head', 'base' })) {
    foreach ($line in Run { & (Join-Path $work "run-$name\bin\Release\net10.0\run-$name.exe") $Paragraphs $Rows }) {
      $shape, $edit, $ms, $mb = $line -split '\|'
      $times["$name|$shape|$edit"] += , [double]$ms; $times["mb|$name|$shape|$edit"] = $mb
    }
  }
}
"$Paragraphs paragraphs, all selected, ms (median, slowest of $Rounds; MB allocated): $Base -> this commit"
foreach ($key in $times.Keys | Where-Object { $_ -like 'head|*' } | Sort-Object) {
  $row = $key.Substring(5)
  $shown = foreach ($name in 'base', 'head') { $sorted = @($times["$name|$row"] | Sort-Object); "{0,7:0} / {1,-5:0} {2,4} MB" -f $sorted[[int][math]::Floor($sorted.Count / 2)], $sorted[-1], $times["mb|$name|$row"] }
  "{0,-34} {1} -> {2}" -f ($row -replace '\|', ', '), $shown[0], $shown[1]
}

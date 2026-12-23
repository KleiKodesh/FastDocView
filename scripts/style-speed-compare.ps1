# Select-all styles and formats on 50,000 paragraphs, this commit beside an earlier one on the same machine, the runs taken in turn (NOTES "Editing: paragraph
# marks and properties"). Every paragraph has a w14:paraId of its own, as Word writes them, so no two start tags are alike.
# Run in GitHub Actions: docx-package-save.yml, input speed_against = the commit to compare with.
param([Parameter(Mandatory)][string]$Base, [int]$Paragraphs = 50000, [int]$Rounds = 5, [int]$Rows = 5000)
$ErrorActionPreference = 'Stop'
function Run([scriptblock]$command) { & $command; if ($LASTEXITCODE -ne 0) { throw "failed ($LASTEXITCODE): $command" } }
$work = Join-Path $env:RUNNER_TEMP 'style-speed'; New-Item -ItemType Directory -Force $work | Out-Null
Run { git fetch -q --depth 1 origin $Base }
$trees = [ordered]@{ base = (Join-Path $work 'base'); head = "$PWD" }
Run { git worktree add -q $trees.base FETCH_HEAD }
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
const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/><w:sz w:val=\"32\"/></w:rPr></w:style>";
var shapes = new (string Name, string Properties, string Look)[]
{
    ("plain", "", ""), ("direct look", "<w:pPr><w:spacing w:after=\"120\"/><w:jc w:val=\"both\"/><w:rPr><w:b/></w:rPr></w:pPr>", "<w:rPr><w:b/><w:sz w:val=\"28\"/></w:rPr>"),
};
var edits = new (string Name, Func<int, DocxParagraphEdit> Edit)[]
{
    ("style", last => new DocxParagraphSetStyle(last, "heading 1")), ("bold", last => new DocxParagraphFormatRange(0, last, int.MaxValue, new DocxRunFormat(Bold: true))), ("clear", last => new DocxParagraphFormatRange(0, last, int.MaxValue, new DocxRunFormat(Clear: true), ResetParagraphs: true)),
};
foreach ((string shape, string properties, string look) in shapes)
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
        for (int i = 0; i < count && !inTable; i++) body.Append($"<w:p w14:paraId=\"{0x10000000 + i * 7:X8}\" w14:textId=\"77777777\">{properties}<w:r>{look}<w:t>paragraph number {i} with a line of text in it</w:t></w:r></w:p>");
        Part("word/document.xml", body.Append("</w:body></w:document>").ToString());
    }
    foreach ((string name, Func<int, DocxParagraphEdit> edit) in edits)
    {
        if (shape.StartsWith("table") && format.List is not null) continue;      // no lists in cells
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, edit(0)); document.Undo();      // compiled, the live body made
        GC.Collect(); GC.WaitForPendingFinalizers();
        long allocated = GC.GetAllocatedBytesForCurrentThread();
        var watch = Stopwatch.StartNew();
        document.ApplyParagraphEdit(0, edit(document.BlockCount - 1));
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

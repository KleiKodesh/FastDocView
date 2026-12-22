using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

// <file or folder>...: every .docx validated; exit 1 when one has an error. With --against <folder>, an error the folder's file
// of the same source (<name>-v1*.docx) has too is not the edit's: the first argument after it names that folder.
var paths = new List<string>();
var known = new HashSet<string>(StringComparer.Ordinal);
for (int i = 0; i < args.Length; i++)
{
    if (args[i] == "--against") { foreach (string file in FilesOf(args[++i])) foreach (string error in Errors(file)) known.Add(error); continue; }
    paths.AddRange(FilesOf(args[i]));
}
int bad = 0;
foreach (string path in paths)
{
    List<string> errors;
    try { errors = Errors(path).Where(error => !known.Contains(error)).ToList(); }
    catch (Exception exception) { errors = [exception.GetType().Name + ": " + exception.Message]; }
    if (errors.Count == 0) continue;
    bad++;
    Console.WriteLine($"FAIL {path}");
    foreach (string error in errors.Take(12)) Console.WriteLine("     " + error);
}
foreach (string error in known) Console.WriteLine("(in the sources already) " + error);
Console.WriteLine($"{paths.Count} files, {bad} with schema errors");
return bad == 0 && paths.Count > 0 ? 0 : 1;

static IEnumerable<string> FilesOf(string path) => Directory.Exists(path) ? Directory.EnumerateFiles(path, "*.docx", SearchOption.AllDirectories).Where(file => !file.EndsWith("word.docx") || file.EndsWith("-v1-word.docx")).OrderBy(file => file, StringComparer.Ordinal) : [path];

static List<string> Errors(string path)
{
    using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
    // the message without the place: the same fault elsewhere in the file is the same fault
    return new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document).Select(error => $"{error.Part?.Uri} {error.Description} [{error.Node?.LocalName}]").Distinct().ToList();
}

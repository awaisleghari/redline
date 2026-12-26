// Stress test tooling: Microsoft's own validator over every output, reporting only problems the uploads did not already have.
// Real contracts often carry faults of their own, so a fault counts against an engine only if neither upload has a fault of that kind.
// Usage: dotnet run -c Release -- <folder of pair folders> <results.jsonl> [threads]
using System.Collections.Concurrent;
using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var folder = args[0];
var results = args[1];
var threads = args.Length > 2 ? int.Parse(args[2]) : 3;
var done = File.Exists(results) ? File.ReadLines(results).Select(l => { var e = JsonDocument.Parse(l).RootElement; return e.GetProperty("id").GetString() + "|" + e.GetProperty("file").GetString(); }).ToHashSet() : [];
var gate = new object();

// The same fault in another place reads the same once numbers and quoted values are taken out.
static string Kind(ValidationErrorInfo e) => $"{e.Node?.LocalName}: {Regex.Replace(e.Description, @"'[^']*'|\d+", "~")}";
static Dictionary<string, (int, string)> Faults(string path)
{
    var found = new Dictionary<string, (int, string)>();
    try
    {
        using var document = WordprocessingDocument.Open(path, false);
        foreach (var e in new OpenXmlValidator(FileFormatVersions.Microsoft365) { MaxNumberOfErrors = 4000 }.Validate(document))
        {
            var kind = Kind(e);
            found[kind] = found.TryGetValue(kind, out var had) ? (had.Item1 + 1, had.Item2) : (1, $"[{e.Part?.Uri}] {e.Description} at {e.Path?.XPath}");
        }
    }
    catch (Exception x) { found["COULD NOT BE OPENED: " + x.GetType().Name] = (1, x.Message); }
    return found;
}

Parallel.ForEach(Directory.GetDirectories(folder).OrderBy(d => d, StringComparer.Ordinal), new ParallelOptions { MaxDegreeOfParallelism = threads }, dir =>
{
    var id = Path.GetFileName(dir);
    var outputs = Directory.GetFiles(dir, "*.docx").Where(f => Regex.IsMatch(Path.GetFileName(f), "^(rust|dotnet)-(tracked|static)")).Where(f => !done.Contains(id + "|" + Path.GetFileNameWithoutExtension(f))).ToList();
    if (outputs.Count == 0) return;
    var had = new HashSet<string>(Faults(Path.Combine(dir, "original.docx")).Keys.Concat(Faults(Path.Combine(dir, "modified.docx")).Keys));
    foreach (var path in outputs)
    {
        var fresh = Faults(path).Where(f => !had.Contains(f.Key)).ToDictionary(f => f.Key, f => new { count = f.Value.Item1, example = f.Value.Item2.Length > 400 ? f.Value.Item2[..400] : f.Value.Item2 });
        lock (gate) File.AppendAllText(results, JsonSerializer.Serialize(new { id, file = Path.GetFileNameWithoutExtension(path), faults = fresh }) + "\n");
    }
});

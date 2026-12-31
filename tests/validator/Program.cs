// Checks edited files with Microsoft's Open XML SDK validator.
//
//     cargo xtask corpus <folder> <results>
//     dotnet run --project tests/validator -- <results>
//
// Each folder in <results> holds a file before editing and one after each
// kind of edit. Real files often have errors that Office accepts, so only
// errors that the original doesn't have count.

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

if (args.Length != 1 || !Directory.Exists(args[0]))
{
    Console.Error.WriteLine("usage: validator <results>");
    return 2;
}

var originals = Directory.GetFiles(args[0], "before.*", SearchOption.AllDirectories);
Array.Sort(originals, StringComparer.Ordinal);
int edited = 0, failed = 0, unreadable = 0, alreadyInvalid = 0;
var output = new Lock();

Parallel.ForEach(
    originals,
    new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) },
    original =>
    {
        var folder = Path.GetDirectoryName(original)!;
        var name = Path.GetRelativePath(args[0], folder);
        Dictionary<string, List<string>> before;
        try
        {
            before = Errors(original);
        }
        catch (Exception e)
        {
            // The SDK can't judge edits to a file it can't open.
            Interlocked.Increment(ref unreadable);
            lock (output) Console.WriteLine($"skipped {name}: {e.Message}");
            return;
        }
        if (before.Count > 0) Interlocked.Increment(ref alreadyInvalid);

        foreach (var file in Directory.GetFiles(folder).Where(file => file != original).Order())
        {
            Interlocked.Increment(ref edited);
            var problems = new List<string>();
            try
            {
                foreach (var (error, places) in Errors(file))
                {
                    var known = before.TryGetValue(error, out var old) ? old.Count : 0;
                    if (places.Count > known)
                        problems.Add($"{places.Count - known} x {error}\n      such as {places[^1]}");
                }
            }
            catch (Exception e)
            {
                problems.Add($"can't be opened: {e.Message}");
            }
            if (problems.Count == 0) continue;
            Interlocked.Increment(ref failed);
            lock (output)
            {
                Console.WriteLine($"FAILED  {name}: {Path.GetFileNameWithoutExtension(file)}");
                foreach (var problem in problems) Console.WriteLine($"    {problem}");
            }
        }
    });

Console.WriteLine(
    $"{edited} edited files, {failed} with new errors; of {originals.Length} originals, "
    + $"{alreadyInvalid} had errors already and {unreadable} couldn't be opened");
// Finding nothing to check must not look like success.
return failed == 0 && edited > 0 ? 0 : 1;

// Each error in the file, with the places it occurs. Places move when
// something is inserted before them, so they aren't part of the error.
static Dictionary<string, List<string>> Errors(string path)
{
    using OpenXmlPackage package = Path.GetExtension(path).ToLowerInvariant()[1] switch
    {
        'd' => WordprocessingDocument.Open(path, false),
        'x' => SpreadsheetDocument.Open(path, false),
        _ => PresentationDocument.Open(path, false),
    };
    // 0 means no limit; the default stops at 1,000 errors.
    var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365) { MaxNumberOfErrors = 0 };
    using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(2));
    var errors = new Dictionary<string, List<string>>();
    foreach (var error in validator.Validate(package, timeout.Token))
    {
        var key = $"{error.Part?.Uri}: {error.Description}";
        if (!errors.TryGetValue(key, out var places)) errors[key] = places = [];
        places.Add(error.Path?.XPath ?? "");
    }
    return errors;
}

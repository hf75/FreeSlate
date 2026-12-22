using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace XlsxCheck;

/// <summary>
/// The test workbooks of other open-source projects (their readers', writers' and calculation engines' regression
/// files): real workbooks from many producers, damaged and fuzzed files among them. `fetch` downloads them at pinned
/// commits into <see cref="Repo.External"/>; they stay out of git (third-party files under their projects' licenses)
/// and are checked like the corpus, as workbooks named "external/&lt;source&gt;/…".
/// </summary>
public static class ExternalWorkbooks
{
    /// <summary>
    /// A repository's folders at a pinned commit, searched through (git trees API, so that folders of more than a
    /// thousand files come whole); every workbook lands in a subfolder named after the folders it was found in.
    /// </summary>
    sealed record Source(string Name, string Repository, string Commit, string License, string[] Folders);

    static readonly Source[] Sources =
    [
        new("libreoffice", "LibreOffice/core", "1746b16a564f59fcaf8c5670bb292748408da54e", "MPL-2.0",
            ["sc/qa", "chart2/qa/extras/data", "oox/qa/unit/data"]),
        new("poi", "apache/poi", "f3688f45b0de8934fb32736ba14efc5bbca4a580", "Apache-2.0", ["test-data/spreadsheet"]),
        new("tika", "apache/tika", "49e40e6ddaf44910111f6b8c44db1f768d39098b", "Apache-2.0",
            ["tika-parsers/tika-parsers-standard/tika-parsers-standard-modules/tika-parser-microsoft-module/src/test/resources/test-documents"]),
        new("openxml-sdk", "dotnet/Open-XML-SDK", "431ab05cf160248cc3885a4a766026d4f8243792", "MIT", ["test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles"]),
        new("xlsxwriter", "jmcnamara/XlsxWriter", "c111f6cd1c484381ec1423c9fd7b42fcdccd3204", "BSD-2-Clause", ["xlsxwriter/test/comparison/xlsx_files"]),
        new("closedxml", "ClosedXML/ClosedXML", "057f5976c788d97e8eac86d1a528bd5411d9386e", "MIT", ["ClosedXML.Tests/Resource"]),
        new("calamine", "tafia/calamine", "89850f232f0128fb886dc82201f9bb2c7c53dfbf", "MIT", ["tests"]),
        new("phpspreadsheet", "PHPOffice/PhpSpreadsheet", "8dadb72a8002a294af965cf67894a2cec220e33e", "MIT", ["tests/data", "samples/templates"]),
        new("exceljs", "exceljs/exceljs", "5bed18b45e824f409b08456b59b87430ded023ab", "MIT", ["spec/integration/data"]),
        new("excelize", "qax-os/excelize", "163c7cc0441a2c03d1602f7a1ea3050313567d70", "BSD-3-Clause", ["test"]),
        new("ironcalc", "ironcalc/IronCalc", "535bce3c9bba2ae7987b7cd709a1aeed2c7d8c7f", "MIT OR Apache-2.0", ["xlsx/tests"]),
    ];

    sealed record Content(
        [property: JsonPropertyName("name")] string Name,
        [property: JsonPropertyName("type")] string Type,
        [property: JsonPropertyName("sha")] string Sha);

    sealed record TreeEntry(
        [property: JsonPropertyName("path")] string Path,
        [property: JsonPropertyName("type")] string Type,
        [property: JsonPropertyName("size")] long? Size);

    sealed record Tree(
        [property: JsonPropertyName("tree")] List<TreeEntry> Entries,
        [property: JsonPropertyName("truncated")] bool Truncated);

    /// <summary>Folder names that say nothing about a workbook and stay out of its subfolder's name.</summary>
    static readonly string[] Silent = ["data", "test-data", "test_files", "TestFiles", "xlsx_files", "Resource"];

    /// <summary>Downloads the workbooks that are not there yet and writes each source's origin and license (sources.json).</summary>
    public static void Fetch(IReadOnlyCollection<string> only) => Fetch(only, Repo.Extensions, Repo.External);

    /// <summary>
    /// Downloads the files of other extensions from the same sources into a folder of their own (Excel 97-2003
    /// workbooks into <see cref="Repo.ExternalXls"/>, binary workbooks into <see cref="Repo.ExternalXlsb"/>,
    /// OpenDocument spreadsheets into <see cref="Repo.ExternalOds"/>), so that the checks of the Open XML workbooks do
    /// not take them up.
    /// </summary>
    public static void Fetch(IReadOnlyCollection<string> only, string[] extensions, string root)
    {
        using var http = new HttpClient { Timeout = TimeSpan.FromMinutes(2) };
        http.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 (compatible; corpus-fetch)");
        // An access token raises GitHub's limit of API calls (the downloads themselves are not API calls).
        if (Environment.GetEnvironmentVariable("GITHUB_TOKEN") is { Length: > 0 } token)
            http.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
        foreach (var source in Sources.Where(s => only.Count == 0 || only.Contains(s.Name)))
        {
            var target = Path.Combine(root, source.Name);
            var files = new List<(string File, string Origin)>();
            var wanted = new List<(string Path, string Url)>();
            foreach (var folder in source.Folders)
            {
                var (parent, name) = folder.LastIndexOf('/') is var slash and >= 0 ? (folder[..slash], folder[(slash + 1)..]) : ("", folder);
                List<Content> listing;
                Tree tree;
                try
                {
                    listing = http.GetFromJsonAsync<List<Content>>($"https://api.github.com/repos/{source.Repository}/contents/{parent}?ref={source.Commit}")
                        .GetAwaiter().GetResult() ?? [];
                    if (listing.FirstOrDefault(e => e.Name == name && e.Type == "dir") is not { } node)
                    {
                        Console.WriteLine($"  {source.Name,-14} {folder}: not found");
                        continue;
                    }
                    tree = http.GetFromJsonAsync<Tree>($"https://api.github.com/repos/{source.Repository}/git/trees/{node.Sha}?recursive=1")
                        .GetAwaiter().GetResult()!;
                }
                catch (HttpRequestException e)
                {
                    Console.WriteLine($"  {source.Name,-14} {folder}: {e.StatusCode} {e.Message}");
                    continue;
                }
                if (tree.Truncated)
                    Console.WriteLine($"  {source.Name,-14} {folder}: listing truncated");
                // Sources of several folders keep them apart by the first folder's name (LibreOffice's modules).
                var module = source.Folders.Length > 1 ? folder.Split('/')[0] : "";
                foreach (var entry in tree.Entries.Where(e => e.Type == "blob" && extensions.Contains(Path.GetExtension(e.Path), StringComparer.OrdinalIgnoreCase)))
                {
                    var directory = Path.GetDirectoryName(entry.Path)?.Replace('\\', '/') ?? "";
                    var into = string.Join('-', new[] { module }.Concat(directory.Split('/', StringSplitOptions.RemoveEmptyEntries))
                        .Where(p => p.Length > 0 && !Silent.Contains(p)));
                    var path = Path.Combine(target, into, Path.GetFileName(entry.Path));
                    if (!File.Exists(path) || new FileInfo(path).Length != entry.Size)
                        wanted.Add((path, $"https://raw.githubusercontent.com/{source.Repository}/{source.Commit}/"
                                          + string.Join('/', $"{folder}/{entry.Path}".Split('/').Select(Uri.EscapeDataString))));
                    files.Add((Path.GetRelativePath(target, path).Replace('\\', '/'), $"{folder}/{entry.Path}"));
                }
            }
            var failed = 0;
            Parallel.ForEachAsync(wanted, new ParallelOptions { MaxDegreeOfParallelism = 8 }, async (file, cancel) =>
            {
                try
                {
                    var bytes = await http.GetByteArrayAsync(file.Url, cancel);
                    Directory.CreateDirectory(Path.GetDirectoryName(file.Path)!);
                    await File.WriteAllBytesAsync(file.Path, bytes, cancel);
                }
                catch (HttpRequestException)
                {
                    Interlocked.Increment(ref failed);
                }
            }).GetAwaiter().GetResult();
            Directory.CreateDirectory(target);
            var record = new
            {
                repository = source.Repository,
                commit = source.Commit,
                license = source.License,
                files = files.OrderBy(f => f.File, StringComparer.Ordinal).Select(f => new { file = f.File, origin = f.Origin }),
            };
            File.WriteAllText(Path.Combine(target, "sources.json"), JsonSerializer.Serialize(record, new JsonSerializerOptions { WriteIndented = true }) + "\n");
            Console.WriteLine($"  {source.Name,-14} {files.Count,5} workbooks ({wanted.Count - failed} downloaded{(failed > 0 ? $", {failed} failed" : "")}) from {source.Repository}@{source.Commit[..10]}, {source.License}");
        }
    }
}

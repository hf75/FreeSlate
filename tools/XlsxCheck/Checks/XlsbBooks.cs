using System.Text.RegularExpressions;
using System.Xml;
using FreeSlate.Opc;

namespace XlsxCheck.Checks;

/// <summary>
/// The files the check of binary workbooks works with: a choice of the corpus's workbooks that Excel saves as .xlsb
/// (listed in tests/corpus/xlsx/questions/xlsb/books.txt, made by `xlsb choose`), and the projects' own binary
/// workbooks (`fetch --xlsb`). What Excel and the engine make of them lives under artifacts/xlsx/formats/xlsb.
/// </summary>
public static partial class XlsbBooks
{
    /// <summary>Where Excel's files and the engine's are kept: corpus/&lt;name&gt; and projects/&lt;name&gt; (not committed).</summary>
    public static string Root => Path.Combine(Repo.Artifacts, "formats", "xlsb");

    /// <summary>The folder of one workbook's files: "corpus/&lt;name&gt;" or "projects/&lt;name&gt;".</summary>
    public static string Folder(string key) => Path.Combine(Root, key.Replace('/', Path.DirectorySeparatorChar));

    /// <summary>The questions and Excel's answers the check keeps in the repository.</summary>
    public static string Questions => Path.Combine(Repo.Corpus, "questions", "xlsb");

    /// <summary>The list of the corpus's workbooks chosen for the check.</summary>
    public static string ListFile => Path.Combine(Questions, "books.txt");

    const int Wanted = 300;

    public static List<string> Chosen() =>
        File.Exists(ListFile) ? File.ReadAllLines(ListFile).Where(l => l.Length > 0 && !l.StartsWith('#')).ToList() : [];

    /// <summary>The projects' binary workbooks by their path below testbooks-xlsb, files made to break readers left out.</summary>
    public static List<string> Projects()
    {
        if (!Directory.Exists(Repo.ExternalXlsb))
            return [];
        return Directory.GetFiles(Repo.ExternalXlsb, "*", SearchOption.AllDirectories)
            .Where(f => Path.GetExtension(f).Equals(".xlsb", StringComparison.OrdinalIgnoreCase) && !Hostile().IsMatch(Path.GetFileName(f)))
            .Select(f => Path.GetRelativePath(Repo.ExternalXlsb, f).Replace('\\', '/'))
            .Order(StringComparer.Ordinal).ToList();
    }

    public static string ProjectFile(string name) => Path.Combine(Repo.ExternalXlsb, name.Replace('/', Path.DirectorySeparatorChar));

    [GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit|ofz", RegexOptions.IgnoreCase)]
    public static partial Regex Hostile();

    [GeneratedRegex(@"(?:_xlfn\.|_xlws\.)?([A-Z][A-Z0-9.]*)\(")]
    private static partial Regex Function();

    [GeneratedRegex(@"[A-Za-z0-9_ .']+:[A-Za-z0-9_ .']+'?!")]
    private static partial Regex ThreeD();

    /// <summary>
    /// Chooses the workbooks: of those Excel opens (no macros, no password, no file made to break readers, not too
    /// large), again and again the one that brings the most of what none chosen has yet (functions, kinds of values and
    /// formulas, number formats, fonts, fills, borders, alignments, merged cells, names, 3-D references, tables,
    /// hyperlinks, notes, conditional formats, validations, pictures, charts, pivot tables, external links, several
    /// sheets); the rest of the places by turns from each source.
    /// </summary>
    public static int Choose()
    {
        var candidates = new List<(string Name, long Size, HashSet<string> Features)>();
        foreach (var name in Repo.Workbooks())
        {
            var path = Repo.File(name);
            var size = new FileInfo(path).Length;
            if (Path.GetExtension(name).ToLowerInvariant() is ".xlsm" or ".xltm" || Hostile().IsMatch(Path.GetFileName(name)) || Repo.Password(name) != null
                || size > 3_000_000 || TruthFile.Load(name) is not { Failure: null, Skipped: null })
                continue;
            try
            {
                candidates.Add((name, size, Features(File.ReadAllBytes(path))));
            }
            catch (Exception e) when (e is InvalidDataException or XmlException or IOException or KeyNotFoundException or InvalidOperationException or FormatException)
            {
            }
        }
        var chosen = new List<string>();
        var covered = new HashSet<string>(StringComparer.Ordinal);
        var left = candidates.ToList();
        while (chosen.Count < Wanted && left.Count > 0)
        {
            var best = left.Select(c => (c, Gain: c.Features.Count(f => !covered.Contains(f))))
                .OrderByDescending(x => x.Gain).ThenBy(x => x.c.Size).ThenBy(x => x.c.Name, StringComparer.Ordinal).First();
            if (best.Gain == 0)
                break;
            chosen.Add(best.c.Name);
            covered.UnionWith(best.c.Features);
            left.Remove(best.c);
        }
        var bySource = left.GroupBy(c => c.Name.StartsWith("external/", StringComparison.Ordinal) ? c.Name.Split('/')[1] : "corpus")
            .Select(g => new Queue<string>(g.OrderBy(c => c.Size).ThenBy(c => c.Name, StringComparer.Ordinal).Select(c => c.Name))).ToList();
        while (chosen.Count < Wanted && bySource.Any(q => q.Count > 0))
        {
            foreach (var queue in bySource.Where(q => q.Count > 0))
            {
                if (chosen.Count < Wanted)
                    chosen.Add(queue.Dequeue());
            }
        }
        chosen.Sort(StringComparer.Ordinal);
        Directory.CreateDirectory(Questions);
        File.WriteAllLines(ListFile, new[] { "# The corpus workbooks Excel saves as .xlsb for `XlsxCheck xlsb` (chosen by `XlsxCheck xlsb choose`)." }.Concat(chosen));
        Console.WriteLine($"xlsb choose: {chosen.Count} of {candidates.Count} workbooks, {covered.Count} features covered");
        return 0;
    }

    /// <summary>What a workbook has, read from its parts' markup: the features the choice tries to cover.</summary>
    static HashSet<string> Features(byte[] bytes)
    {
        var features = new HashSet<string>(StringComparer.Ordinal);
        using var package = OpcPackage.Open(bytes);
        var workbook = package.FirstRelationship("/", "officeDocument")?.Target ?? throw new InvalidDataException("no workbook");
        var sheets = 0;
        foreach (var part in package.PartNames)
        {
            var type = package.ContentType(part);
            var kind = type.Contains('.') ? type[(type.LastIndexOf('.') + 1)..].Replace("+xml", "") : type;
            features.Add("part:" + kind);
            if (type.EndsWith("worksheet+xml", StringComparison.Ordinal))
                sheets++;
            if (!type.EndsWith("xml", StringComparison.Ordinal) || part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                continue;
            using var stream = new MemoryStream(package.ReadBytes(part), false);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element)
                    continue;
                var element = reader.LocalName;
                features.Add($"{kind}:{element}");
                if (reader.HasAttributes)
                {
                    while (reader.MoveToNextAttribute())
                    {
                        if (element is "c" && reader.LocalName == "t")
                            features.Add("cell:" + reader.Value);
                        else if (element is "f" && reader.LocalName == "t")
                            features.Add("formula:" + reader.Value);
                        else if (element is "numFmt" && reader.LocalName == "formatCode" && Regex.Replace(reader.Value, "[0#?]+", "0") is var shape)
                            features.Add("numFmt:" + shape[..Math.Min(12, shape.Length)]);
                        else if (element is "cfRule" && reader.LocalName == "type" || element is "dataValidation" && reader.LocalName == "type")
                            features.Add($"{element}:{reader.Value}");
                        else if (element is "border" or "left" or "right" or "top" or "bottom" && reader.LocalName == "style")
                            features.Add("border:" + reader.Value);
                        else if (element is "patternFill" && reader.LocalName == "patternType")
                            features.Add("fill:" + reader.Value);
                        else if (element is "alignment")
                            features.Add($"alignment:{reader.LocalName}={reader.Value}");
                    }
                    reader.MoveToElement();
                }
                if (element is "f" && !reader.IsEmptyElement)
                {
                    var text = reader.ReadElementContentAsString();
                    foreach (Match match in Function().Matches(text))
                        features.Add("fn:" + match.Groups[1].Value);
                    if (ThreeD().IsMatch(text))
                        features.Add("formula:3d");
                    if (text.Contains('['))
                        features.Add("formula:brackets");
                    if (text.Contains('{'))
                        features.Add("formula:array-constant");
                }
            }
        }
        features.Add(sheets switch { 0 => "sheets:0", 1 => "sheets:1", < 5 => "sheets:few", _ => "sheets:many" });
        return features;
    }
}

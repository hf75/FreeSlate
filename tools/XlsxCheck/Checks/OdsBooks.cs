using System.Text.RegularExpressions;
using System.Xml;
using FreeSlate.Opc;

namespace XlsxCheck.Checks;

/// <summary>
/// The files the OpenDocument check works with: a choice of the corpus's workbooks that Excel saves as .ods (listed in
/// tests/corpus/xlsx/questions/ods/books.txt, made by `ods choose`), and the projects' OpenDocument spreadsheets
/// (`fetch --ods`). What Excel and the engine make of them lives under artifacts/xlsx/formats/ods.
/// </summary>
public static partial class OdsBooks
{
    /// <summary>Where Excel's files and answers are kept: corpus/&lt;name&gt; and projects/&lt;name&gt; (not committed).</summary>
    public static string Root => Path.Combine(Repo.Artifacts, "formats", "ods");

    public static string Folder(string key) => Path.Combine(Root, key.Replace('/', Path.DirectorySeparatorChar));

    /// <summary>The list of the corpus's workbooks chosen for the check.</summary>
    public static string ListFile => Path.Combine(Repo.Corpus, "questions", "ods", "books.txt");

    /// <summary>How many workbooks the choice takes.</summary>
    const int Wanted = 300;

    public static List<string> Chosen() =>
        File.Exists(ListFile) ? File.ReadAllLines(ListFile).Where(l => l.Length > 0 && !l.StartsWith('#')).ToList() : [];

    /// <summary>
    /// The projects' OpenDocument spreadsheets (.ods) by their path below testbooks-ods, the files made to break readers left
    /// out. Flat files (.fods) are not among them: Excel opens one as XML data in a table of its own, not as a spreadsheet
    /// (measured).
    /// </summary>
    public static List<string> Projects()
    {
        if (!Directory.Exists(Repo.ExternalOds))
            return [];
        return Directory.GetFiles(Repo.ExternalOds, "*", SearchOption.AllDirectories)
            .Where(f => Path.GetExtension(f).Equals(".ods", StringComparison.OrdinalIgnoreCase) && !Hostile().IsMatch(Path.GetFileName(f)))
            .Select(f => Path.GetRelativePath(Repo.ExternalOds, f).Replace('\\', '/'))
            .Order(StringComparer.Ordinal).ToList();
    }

    public static string ProjectFile(string name) => Path.Combine(Repo.ExternalOds, name.Replace('/', Path.DirectorySeparatorChar));

    [GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit|ofz", RegexOptions.IgnoreCase)]
    private static partial Regex Hostile();

    [GeneratedRegex(@"(?:_xlfn\.|_xlws\.)?([A-Z][A-Z0-9.]*)\(")]
    private static partial Regex Function();

    [GeneratedRegex(@"[A-Za-z0-9_ .']+:[A-Za-z0-9_ .']+'?!")]
    private static partial Regex ThreeD();

    /// <summary>
    /// Chooses the workbooks: of those Excel opens (no macros, no password, no file made to break readers, not too
    /// large), again and again the one that brings the most of what none chosen has yet (functions, kinds of values,
    /// number formats, fonts, fills, borders, alignments, merged cells, names, 3-D references, tables, hyperlinks,
    /// notes, conditional formats, validations, pictures, charts, several sheets); the rest of the places by turns
    /// from each source.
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
        // The rest by turns from each source, the smaller first.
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
        Directory.CreateDirectory(Path.GetDirectoryName(ListFile)!);
        File.WriteAllLines(ListFile, new[] { "# The corpus workbooks Excel saves as .ods for `XlsxCheck ods` (chosen by `XlsxCheck ods choose`)." }.Concat(chosen));
        Console.WriteLine($"ods choose: {chosen.Count} of {candidates.Count} workbooks, {covered.Count} features covered");
        return 0;
    }

    /// <summary>What a workbook has, read from its parts' markup: the features the choice tries to cover.</summary>
    static HashSet<string> Features(byte[] bytes)
    {
        var features = new HashSet<string>(StringComparer.Ordinal);
        using var package = OpcPackage.Open(bytes);
        var workbook = package.FirstRelationship("/", "officeDocument")?.Target ?? throw new InvalidDataException("no workbook");
        var sheets = 0;
        foreach (var relation in package.Relationships(workbook))
        {
            if (relation.External || !package.Exists(relation.Target))
                continue;
            if (relation.Is("worksheet"))
            {
                sheets++;
                Sheet(package, relation.Target, features);
            }
            else if (relation.Is("chartsheet"))
                features.Add("chartsheet");
            else if (relation.Is("styles"))
                Styles(package.ReadBytes(relation.Target), features);
            else if (relation.Is("sharedStrings") && Contains(package.ReadBytes(relation.Target), "<r>"))
                features.Add("richtext");
        }
        features.Add(sheets switch { 1 => "sheets:1", 2 or 3 => "sheets:2-3", _ => "sheets:4+" });
        var book = package.ReadXml(workbook).Root!;
        foreach (var element in book.Descendants())
        {
            switch (element.Name.LocalName)
            {
                case "sheet" when (string?)element.Attribute("state") is { } state:
                    features.Add("sheet:" + state);
                    break;
                case "definedName":
                    features.Add(element.Attribute("localSheetId") != null ? "name:local" : "name");
                    if (element.Value.Contains('(', StringComparison.Ordinal))
                        features.Add("name:formula");
                    Formula(element.Value, features);
                    break;
                case "workbookProtection":
                    features.Add("protect:workbook");
                    break;
                case "workbookPr" when (string?)element.Attribute("date1904") is "1" or "true":
                    features.Add("date1904");
                    break;
            }
        }
        return features;
    }

    static void Sheet(OpcPackage package, string part, HashSet<string> features)
    {
        using var reader = XmlReader.Create(new MemoryStream(package.ReadBytes(part)), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            switch (reader.LocalName)
            {
                case "c":
                    if (reader.GetAttribute("t") is { } type)
                        features.Add("value:" + type);
                    break;
                case "f":
                    if (reader.GetAttribute("t") is { } kind)
                        features.Add("formula:" + kind);
                    Formula(reader.ReadElementContentAsString(), features);
                    break;
                case "row":
                    if (reader.GetAttribute("customHeight") is "1" or "true")
                        features.Add("row:height");
                    if (reader.GetAttribute("hidden") is "1" or "true")
                        features.Add("row:hidden");
                    if (reader.GetAttribute("outlineLevel") != null)
                        features.Add("row:outline");
                    break;
                case "col":
                    if (reader.GetAttribute("hidden") is "1" or "true")
                        features.Add("col:hidden");
                    if (reader.GetAttribute("customWidth") is "1" or "true")
                        features.Add("col:width");
                    break;
                case "cfRule":
                    features.Add("cf:" + reader.GetAttribute("type"));
                    break;
                case "dataValidation":
                    features.Add("dv:" + (reader.GetAttribute("type") ?? "none"));
                    break;
                case "pane" when reader.GetAttribute("state") is { } state:
                    features.Add("pane:" + state);
                    break;
                case "mergeCell" or "hyperlink" or "autoFilter" or "sheetProtection" or "tablePart" or "legacyDrawing" or "rowBreaks" or "colBreaks"
                    or "sparkline" or "printOptions" or "headerFooter" or "tabColor" or "sortState" or "protectedRange" or "ignoredError":
                    features.Add(reader.LocalName);
                    break;
            }
        }
        foreach (var relation in package.Relationships(part))
        {
            if (relation.External || !package.Exists(relation.Target))
                continue;
            if (relation.Is("drawing"))
            {
                foreach (var inner in package.Relationships(relation.Target).Where(r => !r.External && package.Exists(r.Target)))
                {
                    if (inner.Is("image"))
                        features.Add("picture");
                    else if (inner.Is("chart"))
                    {
                        foreach (var element in package.ReadXml(inner.Target).Root!.Descendants().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)))
                            features.Add("chart:" + element.Name.LocalName);
                    }
                }
                if (Contains(package.ReadBytes(relation.Target), "<xdr:sp>") || Contains(package.ReadBytes(relation.Target), "<xdr:sp "))
                    features.Add("shape");
            }
            else if (relation.Is("comments"))
                features.Add("notes");
            else if (relation.Type.EndsWith("/threadedComment", StringComparison.Ordinal))
                features.Add("threads");
            else if (relation.Is("table"))
                features.Add("table");
        }
    }

    static void Formula(string text, HashSet<string> features)
    {
        foreach (Match match in Function().Matches(text))
            features.Add("fn:" + match.Groups[1].Value);
        if (ThreeD().IsMatch(text))
            features.Add("ref:3d");
        if (text.Contains('[', StringComparison.Ordinal))
            features.Add(Regex.IsMatch(text, @"\[\d+\]") ? "ref:external" : "ref:structured");
        if (text.Contains('{', StringComparison.Ordinal))
            features.Add("array-constant");
        if (text.Contains('!', StringComparison.Ordinal))
            features.Add("ref:sheet");
    }

    static void Styles(byte[] bytes, HashSet<string> features)
    {
        using var reader = XmlReader.Create(new MemoryStream(bytes), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        var fonts = 0;
        var inFonts = false;
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "fonts")
                inFonts = false;
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            switch (reader.LocalName)
            {
                case "fonts":
                    inFonts = true;
                    break;
                case "font" when inFonts:
                    fonts++;
                    break;
                case "name" when inFonts:
                    features.Add("font:" + reader.GetAttribute("val"));
                    break;
                case "b" or "i" or "strike" or "u" or "vertAlign" or "outline" or "shadow" when inFonts:
                    features.Add("font:" + reader.LocalName + (reader.GetAttribute("val") is { } v and not "1" and not "true" ? "=" + v : ""));
                    break;
                case "numFmt":
                    var code = reader.GetAttribute("formatCode") ?? "";
                    foreach (var (pattern, feature) in NumberFormatKinds)
                    {
                        if (Regex.IsMatch(code, pattern))
                            features.Add("nf:" + feature);
                    }
                    break;
                case "xf":
                    if (reader.GetAttribute("numFmtId") is { } id and not "0")
                        features.Add("nf:" + id);
                    break;
                case "patternFill" when reader.GetAttribute("patternType") is { } pattern:
                    features.Add("fill:" + pattern);
                    break;
                case "gradientFill":
                    features.Add("fill:gradient");
                    break;
                case "left" or "right" or "top" or "bottom" or "diagonal" when reader.GetAttribute("style") is { } style:
                    features.Add("border:" + style);
                    if (reader.LocalName == "diagonal")
                        features.Add("border:diagonal");
                    break;
                case "alignment":
                    for (var more = reader.MoveToFirstAttribute(); more; more = reader.MoveToNextAttribute())
                        features.Add("align:" + reader.LocalName + (reader.LocalName is "horizontal" or "vertical" ? "=" + reader.Value : ""));
                    reader.MoveToElement();
                    break;
                case "protection":
                    features.Add("protection");
                    break;
                case "cellStyle" when reader.GetAttribute("builtinId") is null or "0":
                    features.Add("style:named");
                    break;
                case "dxf":
                    features.Add("dxf");
                    break;
            }
        }
        if (fonts > 3)
            features.Add("fonts:many");
    }

    static readonly (string Pattern, string Feature)[] NumberFormatKinds =
    [
        (@"[yY]{2}|[dD]{1,4}[^a-zA-Z]*[mM]|[mM]{3,}", "date"), (@"[hH]+.*[sS]|[hH]+:[mM]|AM/PM", "time"), (@"\[[hHmMsS]+\]", "elapsed"), ("%", "percent"),
        (@"\[\$[^\]]*\]", "locale"), ("[€£¥$]", "currency"), (@"\?/|#/|/\d", "fraction"), ("[eE][+-]", "scientific"), ("@", "text"),
        (@"\[(Red|Blue|Green|Black|White|Yellow|Cyan|Magenta|Color\d+)\]", "color"), (@"\[[<>=]", "condition"), (";", "sections"), (@"\*.", "fill"), ("_.", "space"),
        ("\"", "literal"), (@"\.0", "decimals"), (@"#,##", "thousands"), (@",+(;|$)", "scaled"), (@"\[\$-[0-9A-Fa-f]+\]", "lcid"),
    ];

    static bool Contains(byte[] bytes, string text) => bytes.AsSpan().IndexOf(System.Text.Encoding.ASCII.GetBytes(text)) >= 0;
}

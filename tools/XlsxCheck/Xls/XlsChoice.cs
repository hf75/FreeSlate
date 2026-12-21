using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;

namespace XlsxCheck.Xls;

/// <summary>
/// The corpus workbooks Excel saves as Excel 97-2003 workbooks for the checks of that format: a choice of some 300 that
/// between them have every kind of thing a workbook holds (values of every kind, number formats, fonts, fills, borders,
/// merged cells, formulas of many functions, names, 3-D references, tables, hyperlinks, notes, conditional formats,
/// validations, pictures, charts, several sheets, more rows and columns than the format holds), the smaller ones first.
/// The choice is kept in tests/corpus/xlsx/questions/xls/chosen.tsv with what each brought to it.
/// </summary>
public static partial class XlsChoice
{
    public static string Folder => Path.Combine(Repo.Corpus, "questions", "xls");

    static string ListFile => Path.Combine(Folder, "chosen.tsv");

    /// <summary>How many workbooks each feature should have among the chosen, functions three each; at most 210 for the features of make.</summary>
    const int Quota = 8, FunctionQuota = 3, Most = 300, MostForMake = 210;

    /// <summary>Workbooks with more cells than this stay out: Excel takes long with them and the checks learn nothing more.</summary>
    const long MostCells = 150_000;

    /// <summary>The chosen workbooks by name, as the list keeps them (made where there is none).</summary>
    public static List<string> Chosen()
    {
        if (!File.Exists(ListFile))
            Choose();
        return File.ReadLines(ListFile).Where(l => l.Length > 0 && l[0] != '#').Select(l => l.Split('\t')[0]).ToList();
    }

    /// <summary>Makes the choice anew from the corpus and writes the list.</summary>
    public static int Choose()
    {
        var candidates = new List<(string Name, long Size, HashSet<string> Features)>();
        foreach (var name in Repo.Workbooks())
        {
            var path = Repo.File(name);
            if (Path.GetExtension(name).ToLowerInvariant() is ".xlsm" or ".xltm" || Repo.Password(name) != null || Hostile().IsMatch(name))
                continue;
            if (Checks.TruthFile.Load(name) is { } truth && (truth.Failure != null || truth.Skipped != null))
                continue;
            var size = new FileInfo(path).Length;
            if (size > 4_000_000)
                continue;
            HashSet<string>? features;
            try
            {
                features = Features(path);
            }
            catch (Exception e) when (e is InvalidDataException or XmlException or IOException or KeyNotFoundException)
            {
                continue;
            }
            if (features != null)
                candidates.Add((name, size, features));
        }
        candidates.Sort((a, b) => a.Size != b.Size ? a.Size.CompareTo(b.Size) : string.CompareOrdinal(a.Name, b.Name));
        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        var chosen = new List<(string Name, List<string> Brought)>();
        // The features of the workbooks' make first, the functions their formulas call after them; in each pass the rarer
        // features before the common ones, so that a workbook bringing one of few is taken before the many with common ones.
        var rarity = candidates.SelectMany(c => c.Features).GroupBy(f => f).ToDictionary(g => g.Key, g => g.Count());
        foreach (var rare in new[] { 3, 30, int.MaxValue })
        {
            foreach (var (name, _, features) in candidates)
            {
                if (chosen.Count >= MostForMake || chosen.Any(c => c.Name == name))
                    continue;
                var brought = features.Where(f => !f.StartsWith("fn:", StringComparison.Ordinal) && rarity[f] <= rare && counts.GetValueOrDefault(f) < Quota)
                    .Order(StringComparer.Ordinal).ToList();
                if (brought.Count == 0)
                    continue;
                foreach (var feature in features)
                    counts[feature] = counts.GetValueOrDefault(feature) + 1;
                chosen.Add((name, brought));
            }
        }
        // The functions: each time the workbook that brings most of those still wanted, the smaller of two alike.
        var taken = chosen.Select(c => c.Name).ToHashSet(StringComparer.Ordinal);
        while (chosen.Count < Most)
        {
            (string Name, HashSet<string> Features, List<string> Brought)? best = null;
            foreach (var (name, _, features) in candidates)
            {
                if (taken.Contains(name))
                    continue;
                var brought = features.Where(f => f.StartsWith("fn:", StringComparison.Ordinal) && counts.GetValueOrDefault(f) < FunctionQuota).ToList();
                if (brought.Count > 0 && (best == null || brought.Count > best.Value.Brought.Count))
                    best = (name, features, brought);
            }
            if (best is not { } pick)
                break;
            foreach (var feature in pick.Features)
                counts[feature] = counts.GetValueOrDefault(feature) + 1;
            chosen.Add((pick.Name, pick.Brought.Order(StringComparer.Ordinal).ToList()));
            taken.Add(pick.Name);
        }
        Directory.CreateDirectory(Folder);
        var lines = new List<string> { "# workbook\tfeatures it was chosen for (XlsxCheck xlschoose)" };
        lines.AddRange(chosen.OrderBy(c => c.Name, StringComparer.Ordinal).Select(c => $"{c.Name}\t{string.Join(' ', c.Brought)}"));
        File.WriteAllLines(ListFile, lines);
        var missing = rarity.Keys.Where(f => !counts.ContainsKey(f)).Order(StringComparer.Ordinal).ToList();
        Console.WriteLine($"xlschoose: {chosen.Count} of {candidates.Count} workbooks chosen, {counts.Count} features{(missing.Count > 0 ? ", not covered: " + string.Join(' ', missing.Take(20)) : "")}");
        return 0;
    }

    [GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit", RegexOptions.IgnoreCase)]
    internal static partial Regex Hostile();

    [GeneratedRegex(@"\b(_xlfn\.|_xlws\.)?([A-Z][A-Z0-9]*(?:\.[A-Z0-9]+)*)\(", RegexOptions.CultureInvariant)]
    private static partial Regex Function();

    /// <summary>What a workbook has, by a look into its parts; null for one with too many cells.</summary>
    static HashSet<string>? Features(string path)
    {
        var features = new HashSet<string>(StringComparer.Ordinal);
        using var zip = ZipFile.OpenRead(path);
        var entries = zip.Entries.Select(e => e.FullName.Replace('\\', '/')).ToList();
        void Has(string feature) => features.Add(feature);
        if (entries.Any(e => e.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase))) Has("picture");
        if (entries.Any(e => e.StartsWith("xl/charts/chart", StringComparison.OrdinalIgnoreCase))) Has("chart");
        if (entries.Any(e => e.StartsWith("xl/chartsheets/", StringComparison.OrdinalIgnoreCase))) Has("chartsheet");
        if (entries.Any(e => e.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase))) Has("table");
        if (entries.Any(e => e.StartsWith("xl/comments", StringComparison.OrdinalIgnoreCase))) Has("notes");
        if (entries.Any(e => e.StartsWith("xl/threadedComments/", StringComparison.OrdinalIgnoreCase))) Has("threaded-comments");
        if (entries.Any(e => e.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase))) Has("external-link");
        if (entries.Any(e => e.StartsWith("xl/pivotTables/", StringComparison.OrdinalIgnoreCase))) Has("pivot");
        if (entries.Any(e => e.StartsWith("xl/drawings/drawing", StringComparison.OrdinalIgnoreCase))) Has("drawing");
        if (entries.Any(e => e.StartsWith("xl/ctrlProps/", StringComparison.OrdinalIgnoreCase))) Has("form-controls");
        if (entries.Any(e => e.StartsWith("xl/slicers/", StringComparison.OrdinalIgnoreCase))) Has("slicer");
        if (entries.Any(e => e.StartsWith("xl/queryTables/", StringComparison.OrdinalIgnoreCase))) Has("query-table");
        if (entries.Any(e => e.Equals("xl/metadata.xml", StringComparison.OrdinalIgnoreCase))) Has("metadata");
        long cells = 0;
        int sheets = 0;
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName.Replace('\\', '/');
            if (name.Equals("xl/workbook.xml", StringComparison.OrdinalIgnoreCase))
                Scan(entry, features, (reader, f) =>
                {
                    switch (reader.LocalName)
                    {
                        case "sheet":
                            sheets++;
                            if (reader.GetAttribute("state") is "hidden" or "veryHidden") f.Add("hidden-sheet");
                            break;
                        case "definedName":
                            f.Add(reader.GetAttribute("name")?.StartsWith("_xlnm.", StringComparison.Ordinal) == true ? "builtin-name" : "name");
                            if (reader.GetAttribute("localSheetId") != null) f.Add("sheet-name");
                            break;
                        case "workbookPr" when reader.GetAttribute("date1904") is "1" or "true": f.Add("1904"); break;
                        case "workbookProtection": f.Add("book-protection"); break;
                        case "calcPr" when reader.GetAttribute("iterate") is "1" or "true": f.Add("iterate"); break;
                    }
                });
            else if (name.Equals("xl/styles.xml", StringComparison.OrdinalIgnoreCase))
            {
                var xfs = 0;
                Scan(entry, features, (reader, f) =>
                {
                    switch (reader.LocalName)
                    {
                        case "numFmt": f.Add("number-format"); break;
                        case "font" when reader.Depth == 2: f.Add("fonts"); break;
                        case "b" or "i" or "u" or "strike": f.Add("font-" + reader.LocalName); break;
                        case "vertAlign": f.Add("font-script"); break;
                        case "patternFill" when reader.GetAttribute("patternType") is { } p && p != "none" && p != "gray125": f.Add(p == "solid" ? "fill" : "pattern-fill"); break;
                        case "gradientFill": f.Add("gradient-fill"); break;
                        case "left" or "right" or "top" or "bottom" when reader.GetAttribute("style") != null: f.Add("border"); break;
                        case "diagonal" when reader.GetAttribute("style") != null: f.Add("border-diagonal"); break;
                        case "alignment":
                            f.Add("alignment");
                            if (reader.GetAttribute("textRotation") != null) f.Add("rotation");
                            if (reader.GetAttribute("indent") != null) f.Add("indent");
                            if (reader.GetAttribute("wrapText") is "1" or "true") f.Add("wrap");
                            if (reader.GetAttribute("shrinkToFit") is "1" or "true") f.Add("shrink");
                            break;
                        case "protection": f.Add("cell-protection"); break;
                        case "indexedColors": f.Add("palette"); break;
                        case "color" when reader.GetAttribute("theme") != null: f.Add("theme-color"); break;
                        case "color" when reader.GetAttribute("tint") != null: f.Add("tint"); break;
                        case "dxf": f.Add("dxf"); break;
                        case "cellStyle" when reader.GetAttribute("builtinId") is not "0": f.Add("cell-style"); break;
                        case "tableStyle": f.Add("table-style"); break;
                        case "xf" when reader.Depth == 2: xfs++; break;
                    }
                });
                if (xfs > 4000) Has("many-formats");
            }
            else if (name.Equals("xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                Scan(entry, features, (reader, f) =>
                {
                    if (reader.LocalName == "r") f.Add("rich-text");
                    else if (reader.LocalName == "rPh") f.Add("phonetic");
                });
            else if (name.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                long here = 0;
                var formula = false;
                Scan(entry, features, (reader, f) =>
                {
                    switch (reader.LocalName)
                    {
                        case "c":
                            here++;
                            var t = reader.GetAttribute("t");
                            f.Add(t switch { "s" => "text", "str" => "formula-text", "b" => "logical", "e" => "error", "inlineStr" => "inline-text", "d" => "iso-date", _ => "number" });
                            if (reader.GetAttribute("cm") != null) f.Add("dynamic-array");
                            if (reader.GetAttribute("r") is { } at && Big(at)) f.Add("beyond-grid");
                            break;
                        case "f":
                            formula = true;
                            switch (reader.GetAttribute("t"))
                            {
                                case "array": f.Add("array-formula"); break;
                                case "shared": f.Add("shared-formula"); break;
                                case "dataTable": f.Add("data-table"); break;
                            }
                            break;
                        case "mergeCell": f.Add("merged"); break;
                        case "hyperlink": f.Add(reader.GetAttribute("location") != null && reader.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships") == null ? "hyperlink-inside" : "hyperlink"); break;
                        case "conditionalFormatting": f.Add("conditional-format"); break;
                        case "cfRule":
                            if (reader.GetAttribute("type") is { } kind) f.Add("cf-" + kind);
                            break;
                        case "dataValidation": f.Add("validation"); break;
                        case "pane":
                            f.Add(reader.GetAttribute("state") is "frozen" or "frozenSplit" ? "freeze" : "split");
                            break;
                        case "selection": f.Add("selection"); break;
                        case "sheetView":
                            if (reader.GetAttribute("zoomScale") is { } zoom && zoom != "100") f.Add("zoom");
                            if (reader.GetAttribute("rightToLeft") is "1" or "true") f.Add("right-to-left");
                            if (reader.GetAttribute("showGridLines") is "0" or "false") f.Add("no-gridlines");
                            if (reader.GetAttribute("view") is { } view && view != "normal") f.Add("view-" + view);
                            break;
                        case "sheetProtection": f.Add("sheet-protection"); break;
                        case "protectedRange": f.Add("protected-range"); break;
                        case "pageSetup": f.Add("page-setup"); break;
                        case "pageMargins": f.Add("margins"); break;
                        case "printOptions": f.Add("print-options"); break;
                        case "headerFooter": f.Add("header-footer"); break;
                        case "rowBreaks" or "colBreaks": f.Add("page-breaks"); break;
                        case "col":
                            if (reader.GetAttribute("width") != null) f.Add("column-width");
                            if (reader.GetAttribute("hidden") is "1" or "true") f.Add("hidden-column");
                            if (reader.GetAttribute("outlineLevel") != null) f.Add("outline");
                            break;
                        case "row":
                            if (reader.GetAttribute("ht") != null) f.Add("row-height");
                            if (reader.GetAttribute("hidden") is "1" or "true") f.Add("hidden-row");
                            if (reader.GetAttribute("outlineLevel") != null) f.Add("outline");
                            if (reader.GetAttribute("r") is { } r && long.TryParse(r, out var row) && row > 65536) f.Add("beyond-grid");
                            break;
                        case "autoFilter": f.Add("autofilter"); break;
                        case "sortState": f.Add("sort"); break;
                        case "tabColor": f.Add("tab-color"); break;
                        case "sparklineGroup": f.Add("sparkline"); break;
                        case "legacyDrawing": f.Add("vml"); break;
                        case "oleObject": f.Add("ole-object"); break;
                        case "control": f.Add("control"); break;
                        case "outlinePr": f.Add("outline-settings"); break;
                        case "ignoredError": f.Add("ignored-errors"); break;
                        case "scenario": f.Add("scenario"); break;
                    }
                }, formula: (formulaText, f) =>
                {
                    if (formulaText.Contains('!')) f.Add(formulaText.Contains('[') ? "external-ref" : "3d-ref");
                    if (formulaText.Contains(':') && formulaText.Contains('!') && Sheets3D().IsMatch(formulaText)) f.Add("multi-sheet-ref");
                    if (formulaText.Contains('{')) f.Add("array-constant");
                    if (formulaText.Length > 1000) f.Add("long-formula");
                    foreach (Match call in Function().Matches(formulaText))
                    {
                        f.Add("fn:" + call.Groups[2].Value);
                        if (call.Groups[1].Success) f.Add("newer-function");
                    }
                });
                if (formula) Has("formula");
                cells += here;
                if (cells > MostCells)
                    return null;
            }
        }
        if (sheets > 1) Has("sheets");
        if (sheets > 5) Has("many-sheets");
        return features;
    }

    [GeneratedRegex(@"[A-Za-z0-9_']+:[A-Za-z0-9_']+!", RegexOptions.CultureInvariant)]
    private static partial Regex Sheets3D();

    /// <summary>Whether a cell's address lies beyond the 65,536 rows and 256 columns of the format.</summary>
    static bool Big(string address)
    {
        var letters = 0;
        while (letters < address.Length && char.IsAsciiLetter(address[letters]))
            letters++;
        return letters > 2 || letters == 2 && string.CompareOrdinal(address[..2].ToUpperInvariant(), "IV") > 0
               || long.TryParse(address.AsSpan(letters), out var row) && row > 65536;
    }

    static void Scan(ZipArchiveEntry entry, HashSet<string> features, Action<XmlReader, HashSet<string>> element, Action<string, HashSet<string>>? formula = null)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true });
        string? current = null;
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                current = reader.LocalName;
                element(reader, features);
            }
            else if (formula != null && reader.NodeType == XmlNodeType.Text && current == "f")
                formula(reader.Value, features);
        }
    }
}

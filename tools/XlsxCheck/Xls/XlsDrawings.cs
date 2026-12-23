using System.Collections.Concurrent;
using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx.Xls;

namespace XlsxCheck.Xls;

/// <summary>
/// The drawings, controls, embedded objects and charts of old workbooks: the parts the engine makes of an .xls file beside those
/// of the .xlsx Excel saved of it, with the files the checks "xls" and "older" know. An anchor of a drawing, a control, an embedded
/// object and a chart is alike when its markup says the same; what a machine adds of its own does not count (languages, fonts for
/// other scripts beside the one named, numbers made up on saving), nor does what Excel measures of the window it had: the size its
/// letters are fitted to and how many labels of an axis it leaves out.
/// </summary>
public sealed partial class XlsDrawings : ICheckCommand
{
    public string Name => "xlsdrawings";

    public string Help => """
        [filter…]   drawings, controls, objects and charts of .xls files against Excel's (--verbose: every difference)
        """;

    static readonly string[] kinds = ["anchors", "controls", "objects", "charts"];

    /// <summary>What a file has of each kind: how many Excel wrote, how many of them are alike, what differs.</summary>
    sealed class Result
    {
        public readonly int[] All = new int[4], Alike = new int[4];
        public readonly List<string> Notes = [];
        public string? Failure;

        public override string ToString() => Failure ?? string.Join(", ", kinds.Select((k, i) => (k, i)).Where(k => All[k.i] > 0).Select(k => $"{k.k} {Alike[k.i]}/{All[k.i]}"));
    }

    public int Run(List<string> words, List<string> options)
    {
        var work = XlsCheck.Files(words).Concat(OlderCommand.Files(words)).Where(w => w.Xlsx != null).ToList();
        var results = new ConcurrentDictionary<string, Result>();
        Parallel.ForEach(work, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Math.Min(4, Environment.ProcessorCount / 2)) }, item =>
        {
            var result = new Result();
            try
            {
                using var excel = new ZipArchive(new MemoryStream(File.ReadAllBytes(item.Xlsx!)));
                if (!excel.Entries.Any(e => e.FullName.StartsWith("xl/drawings/", StringComparison.Ordinal) || e.FullName.StartsWith("xl/embeddings/", StringComparison.Ordinal)))
                    return;
                using var mine = new ZipArchive(new MemoryStream(XlsxParts.Write(XlsFile.Read(File.ReadAllBytes(item.Xls), null))));
                // Excel leaves out a drawing whose markup is damaged without a word, and refuses a workbook where a part names a prefix it does not know.
                foreach (var part in mine.Entries.Where(e => e.FullName.EndsWith(".xml", StringComparison.Ordinal) || e.FullName.EndsWith(".vml", StringComparison.Ordinal) || e.FullName.EndsWith(".rels", StringComparison.Ordinal)))
                {
                    using var stream = part.Open();
                    foreach (var element in XElement.Load(stream).DescendantsAndSelf())
                    {
                        foreach (var prefix in element.Attributes().Where(a => a.Name.LocalName is "Ignorable" or "Requires").SelectMany(a => a.Value.Split(' ')))
                        {
                            if (element.GetNamespaceOfPrefix(prefix) == null)
                                throw new InvalidDataException($"{part.FullName}: nothing tells what {prefix} stands for.");
                        }
                    }
                }
                Compare(new Parts(mine), new Parts(excel), result);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                result.Failure = $"{e.GetType().Name}: {e.Message.ReplaceLineEndings(" ")}";
            }
            if (result.Failure != null || result.All.Sum() > 0)
                results[item.Name] = result;
        });
        var lines = new Dictionary<string, string>();
        foreach (var (name, _, _) in work)
        {
            if (!results.TryGetValue(name, out var result))
                continue;
            lines[name] = result.ToString();
            if (options.Contains("--verbose"))
            {
                foreach (var note in result.Notes)
                    Console.WriteLine($"  {name}: {note}");
            }
            if (result.Failure != null)
                Console.WriteLine($"  {name}: {result.Failure}");
        }
        Console.WriteLine($"xlsdrawings: {results.Count} files; " + string.Join(", ", kinds.Select((k, i) => $"{k} {results.Values.Sum(r => r.Alike[i]):N0} of {results.Values.Sum(r => r.All[i]):N0} alike")));
        Checks.Baseline.Update("xlsdrawings", lines);
        return 0;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Packages

    /// <summary>The parts of a package and what they refer to.</summary>
    sealed class Parts(ZipArchive zip)
    {
        readonly Dictionary<string, Dictionary<string, (string Type, string Target)>> relationships = [];

        public bool Has(string part) => zip.GetEntry(part) != null;

        public XElement Read(string part)
        {
            using var stream = (zip.GetEntry(part) ?? throw new InvalidDataException("The package has no part " + part)).Open();
            return XElement.Load(stream);
        }

        /// <summary>What the numbers of a part's relationships stand for: their kind and the part.</summary>
        public Dictionary<string, (string Type, string Target)> Of(string part)
        {
            if (relationships.TryGetValue(part, out var known))
                return known;
            var result = new Dictionary<string, (string, string)>();
            var folder = part[..(part.LastIndexOf('/') + 1)];
            var file = folder + "_rels/" + part[folder.Length..] + ".rels";
            if (Has(file))
            {
                foreach (var element in Read(file).Elements())
                {
                    var target = (string?)element.Attribute("Target") ?? "";
                    if ((string?)element.Attribute("TargetMode") != "External")
                        target = new Uri(new Uri("http://package/" + folder), target).AbsolutePath.TrimStart('/');
                    var type = (string?)element.Attribute("Type") ?? "";
                    result[(string)element.Attribute("Id")!] = (type[(type.LastIndexOf('/') + 1)..], target);
                }
            }
            return relationships[part] = result;
        }

        public List<(string Name, string Part)> Sheets()
        {
            var of = Of("xl/workbook.xml");
            return [.. Read("xl/workbook.xml").Descendants().Where(e => e.Name.LocalName == "sheet").Select(e => ((string)e.Attribute("name")!, of[(string)e.Attributes().First(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)!].Target))];
        }
    }

    /// <summary>How many shapes a package holds on each of its worksheets: the anchors of its drawing and its notes.</summary>
    internal static Dictionary<string, int> Shapes(string file)
    {
        using var zip = new ZipArchive(new MemoryStream(File.ReadAllBytes(file)));
        var parts = new Parts(zip);
        var result = new Dictionary<string, int>();
        foreach (var (name, sheet) in parts.Sheets().Where(s => s.Part.StartsWith("xl/worksheets/", StringComparison.Ordinal)))
        {
            result[name] = parts.Of(sheet).Values.Sum(r => r.Type switch
            {
                "drawing" => parts.Read(r.Target).Descendants().Count(e => e.Name.LocalName.EndsWith("Anchor", StringComparison.Ordinal)),
                "comments" => parts.Read(r.Target).Descendants().Count(e => e.Name.LocalName == "comment"),
                _ => 0,
            });
        }
        return result;
    }

    static void Compare(Parts mine, Parts excel, Result result)
    {
        var own = mine.Sheets().ToDictionary(s => s.Name, s => s.Part);
        foreach (var (name, part) in excel.Sheets())
        {
            var theirs = Shown(excel, part);
            var ours = own.TryGetValue(name, out var found) ? Shown(mine, found) : [];
            foreach (var (key, (kind, markup)) in theirs)
            {
                result.All[kind]++;
                if (!ours.TryGetValue(key, out var other))
                {
                    result.Notes.Add($"{name} {key}: missing");
                    continue;
                }
                var differences = new List<string>();
                Same(other.Markup, markup, "", kind == 3, differences);
                if (differences.Count == 0)
                    result.Alike[kind]++;
                else
                    result.Notes.Add($"{name} {key}: {string.Join("; ", differences.Take(4))}{(differences.Count > 4 ? $" and {differences.Count - 4} more" : "")}");
            }
        }
    }

    /// <summary>What a sheet shows beside its cells, by kind and number, in the form it is compared in.</summary>
    static Dictionary<string, (int Kind, XElement Markup)> Shown(Parts parts, string sheet)
    {
        var result = new Dictionary<string, (int, XElement)>();
        var of = parts.Of(sheet);
        foreach (var (type, drawing) in of.Values.Where(r => r.Type == "drawing" && parts.Has(r.Target)))
        {
            var inside = parts.Of(drawing);
            var charts = 0;
            foreach (var anchor in parts.Read(drawing).Elements().Where(e => e.Name.LocalName.EndsWith("Anchor", StringComparison.Ordinal)))
            {
                foreach (var chart in anchor.Descendants().Where(e => e.Name.LocalName == "chart").ToList())
                {
                    if (inside.TryGetValue((string?)chart.Attributes().FirstOrDefault(a => a.Name.LocalName == "id") ?? "", out var target) && parts.Has(target.Target))
                        result["chart " + ++charts] = (3, Chart(parts.Read(target.Target)));
                }
                var number = (string?)anchor.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("id") ?? "?";
                result.TryAdd("drawing " + number, (0, Plain(anchor, inside)));
            }
        }
        foreach (var element in parts.Read(sheet).Descendants().Where(e => e.Name.LocalName is "control" or "oleObject" && e.Parent?.Name.LocalName == "Choice"))
        {
            var kind = element.Name.LocalName == "control" ? 1 : 2;
            var held = new XElement("held", Plain(element, of));
            if (kind == 1 && of.TryGetValue((string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None) ?? "", out var state) && parts.Has(state.Target))
                held.Add(Plain(parts.Read(state.Target), []));
            result.TryAdd($"{element.Name.LocalName} {(string?)element.Attribute("shapeId")}", (kind, held));
        }
        return result;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Markup as it is compared

    static readonly HashSet<string> machine = ["lang", "altLang", "panose", "pitchFamily", "charset", "Ignorable"];

    /// <summary>A copy without what a machine adds, relationships by what they stand for.</summary>
    static XElement Plain(XElement element, Dictionary<string, (string Type, string Target)> relationships)
    {
        var copy = new XElement(element.Name.LocalName);
        foreach (var attribute in element.Attributes())
        {
            if (attribute.IsNamespaceDeclaration || machine.Contains(attribute.Name.LocalName) || element.Name.LocalName == "fld" && attribute.Name.LocalName == "id")
                continue;
            var named = attribute.Name.Namespace.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal);
            copy.SetAttributeValue(attribute.Name.LocalName, named ? relationships.TryGetValue(attribute.Value, out var target) ? target.Type : "?" : attribute.Value);
        }
        foreach (var node in element.Nodes())
        {
            if (node is XText text && text.Value.Trim().Length > 0)
                copy.Add(new XText(text));
            else if (node is XElement child && child.Name.LocalName is not ("extLst" or "ea" or "cs" or "sym"))
                copy.Add(Plain(child, relationships));
        }
        return copy;
    }

    static readonly double[] usual = [0.7, 0.75, 1, 0.787401575, 0.984251969];

    static string? Said(XElement element, string child) => (string?)element.Element(child)?.Attribute("val");

    /// <summary>A chart in the form it is compared in: the numbers of its axes in turn, places Excel measured left out.</summary>
    static XElement Chart(XElement chart)
    {
        var plain = Plain(chart, []);
        var numbers = new Dictionary<string, string>();
        foreach (var axis in plain.Descendants().Where(e => e.Name.LocalName is "axId" or "crossAx"))
        {
            var number = (string?)axis.Attribute("val") ?? "";
            if (!numbers.TryGetValue(number, out var turn))
                numbers[number] = turn = "A" + numbers.Count.ToString(CultureInfo.InvariantCulture);
            axis.SetAttributeValue("val", turn);
        }
        foreach (var element in plain.Descendants().ToList())
        {
            switch (element.Name.LocalName)
            {
                case "layout" or "tickLblSkip" or "extLst" or "lang" when element.Name.LocalName != "lang" || element.Parent == plain:
                    element.Remove();
                    break;
                case "ln" when element.Element("noFill") != null:
                    // A line nobody sees has any width.
                    element.SetAttributeValue("w", null);
                    break;
                case "srgbClr":
                    element.Attributes().Where(a => a.Name.LocalName != "val").Remove();
                    break;
                case "pageMargins":
                    // Margins nobody chose are those of the paper and the country of the Excel that writes them.
                    foreach (var side in element.Attributes().Where(a => a.Name.LocalName.Length == 1 && double.TryParse(a.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var inches) && usual.Any(u => Math.Abs(u - inches) < 0.001)))
                        side.Value = "usual";
                    break;
                case "p":
                    // Parts of a text that look the same are one.
                    foreach (var run in element.Elements("r").ToList())
                    {
                        if (run.PreviousNode is XElement { Name.LocalName: "r" } before && XNode.DeepEquals(before.Element("rPr"), run.Element("rPr")) && before.Element("t") is { } words)
                        {
                            words.Value += run.Element("t")?.Value;
                            run.Remove();
                        }
                    }
                    break;
            }
        }
        return plain;
    }

    /// <summary>What tells one of several elements of a name from the others: the point, the series or the axis it is of.</summary>
    static string Key(XElement element, Dictionary<string, int> seen)
    {
        var name = element.Name.LocalName;
        if (name is "dPt" or "dLbl" or "legendEntry" or "pt")
            return name + (element.Attribute("idx")?.Value ?? Said(element, "idx"));
        if (name == "ser" && Said(element, "order") is { } order)
            return name + order;
        var number = seen[name] = seen.GetValueOrDefault(name) + 1;
        return name + "#" + number.ToString(CultureInfo.InvariantCulture);
    }

    static void Same(XElement mine, XElement excel, string path, bool chart, List<string> differences)
    {
        foreach (var name in mine.Attributes().Concat(excel.Attributes()).Select(a => a.Name).Distinct().ToList())
        {
            var (a, b) = ((string?)mine.Attribute(name), (string?)excel.Attribute(name));
            // Excel fits the letters of a chart to the size it has now.
            var fitted = chart && name == "sz" && int.TryParse(a, out var size) && int.TryParse(b, out var other) && Math.Abs(size - other) <= size * 0.07;
            // A chart nobody named has its name from the language of the Excel that wrote it.
            fitted |= name == "name" && b != null && a == b.Replace("Diagramm ", "Chart ", StringComparison.Ordinal);
            if (!fitted && !Equal(a, b, chart))
                differences.Add($"{path}@{name}: {a ?? "none"}, Excel {b ?? "none"}");
        }
        if (!mine.HasElements && !excel.HasElements && !Equal(mine.Value, excel.Value, chart))
            differences.Add($"{path}: {Cut(mine.Value)}, Excel {Cut(excel.Value)}");
        var (seen, seenThere) = (new Dictionary<string, int>(), new Dictionary<string, int>());
        var ours = mine.Elements().Select(e => (Key: Key(e, seen), Element: e)).ToList();
        var theirs = excel.Elements().Select(e => (Key: Key(e, seenThere), Element: e)).ToList();
        var known = new Dictionary<string, XElement>();
        foreach (var (key, element) in ours)
            known.TryAdd(key, element);
        foreach (var (key, element) in ours.Where(o => theirs.TrueForAll(t => t.Key != o.Key)))
            differences.Add($"{path}/{element.Name}: Excel has none");
        foreach (var (key, element) in theirs)
        {
            if (known.TryGetValue(key, out var other))
                Same(other, element, path + "/" + element.Name, chart, differences);
            else
                differences.Add($"{path}/{element.Name}: missing");
        }
        if (!ours.Select(o => o.Key).Where(k => theirs.Exists(t => t.Key == k)).SequenceEqual(theirs.Select(t => t.Key).Where(known.ContainsKey)))
            differences.Add($"{path}: in another order");
    }

    static string Cut(string text) => text.Length > 60 ? text[..60] + "…" : text;

    static bool Equal(string? a, string? b, bool chart)
    {
        if (a == b)
            return true;
        if (a == null || b == null)
            return false;
        if (double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y))
            return Math.Abs(x - y) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(x), Math.Abs(y)));
        // The codes of number formats in charts are those of the German Excel that wrote them, which says General for those with colors.
        return chart && (a.Contains('[') && b == "General" || a == b.Replace("#,#00", "0.0", StringComparison.Ordinal).Replace("0,000", "0.000", StringComparison.Ordinal)
            || Signs().Replace(a, "") == Signs().Replace(b.Replace("#.##0", "#,##0", StringComparison.Ordinal).Replace("0,0", "0.0", StringComparison.Ordinal), ""));
    }

    [GeneratedRegex(@"[\\""]")]
    private static partial Regex Signs();
}

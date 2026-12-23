using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// The names by which charts of the newer kinds refer to cells (measured): the chart's part says _xlchart.v1.3 where a
/// hidden name of the workbook says Sheet1!$B$2:$B$6, so that a version that does not know the chart keeps the reference
/// right as well when rows come and go. Each chart has names of its own, one for all equal references in it; Excel counts
/// them anew each time it saves.
/// </summary>
static class ExtendedNames
{
    const string Prefix = "_xlchart.";

    public static bool Is(string name) => name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>The version in the names of a kind (measured): 1 for those of Excel 2016, 2 for the funnel, 5 for maps.</summary>
    static string Version(ChartKind kind) => kind switch { ChartKind.Funnel => "v2.", ChartKind.RegionMap => "v5.", _ => "v1." };

    /// <summary>What a formula of a chart's part refers to: a name's reference, or the one it says itself.</summary>
    public static string? Resolve(Workbook book, string? formula) =>
        formula != null && Is(formula) ? book.Names.Find(formula, null)?.Text : formula;

    /// <summary>
    /// Gives the references of a chart their names: the one the chart has for an equal one, or a new one of the smallest number
    /// free. The numbers count on from kind to kind (measured: v1.3 to v1.5 for a waterfall beside a funnel with v2.0 to v2.2).
    /// </summary>
    /// <param name="chart">What the chart's part says so far; null for a new chart.</param>
    public static Func<string, string> Giver(Workbook book, ChartKind kind, XElement? chart)
    {
        var version = Prefix + Version(kind);
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var name in FormulasOf(chart).Select(f => f.Value).Where(n => n.StartsWith(version, StringComparison.OrdinalIgnoreCase)))
        {
            if (Resolve(book, name) is { } text)
                known.TryAdd(text, name);
        }
        return reference =>
        {
            if (known.TryGetValue(reference, out var had))
                return had;
            // A name of the workbook the user gave stands for itself (measured: [0]!Meine).
            if (!RangeRef.TryParse(Painting.ChartValues.SheetOf(Painting.ChartValues.Split(reference.Trim('(', ')'))[0]).Address, out _))
                return reference;
            var taken = book.Names.Where(n => n.Sheet == null && Is(n.Name)).Select(n => n.Name[(n.Name.LastIndexOf('.') + 1)..]).ToHashSet(StringComparer.Ordinal);
            var number = 0;
            while (taken.Contains(number.ToString(CultureInfo.InvariantCulture)))
                number++;
            var made = book.Names.Put(version + number.ToString(CultureInfo.InvariantCulture), reference, null);
            made.Hidden = true;
            return known[reference] = made.Name;
        };
    }

    static IEnumerable<XElement> FormulasOf(XElement? chart) => chart?.DescendantsAndSelf().Where(e => e.Name.Namespace == ExtendedXml.Cx && e.Name.LocalName is "f" or "nf") ?? [];

    /// <summary>The parts of the workbook that hold charts, of either sort.</summary>
    public static IEnumerable<string> Parts(Workbook book) =>
        book.Package.PartNames.Where(n => n.StartsWith("/xl/charts/", StringComparison.OrdinalIgnoreCase) && n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
            && !n.Contains("/_rels/", StringComparison.OrdinalIgnoreCase) && n.IndexOf('/', "/xl/charts/".Length) < 0);

    /// <summary>The formulas of the charts of the newer kinds, by the parts they stand in.</summary>
    static IEnumerable<(string Part, XElement Formula)> Formulas(Workbook book, IEnumerable<string> parts)
    {
        foreach (var part in parts.ToList())
        {
            if (!book.Package.ContentType(part).Contains("chartex", StringComparison.OrdinalIgnoreCase) || book.Parts.Read(part).Root is not { } root || root.Name.Namespace != ExtendedXml.Cx)
                continue;
            foreach (var formula in FormulasOf(root).ToList())
                yield return (part, formula);
        }
    }

    /// <summary>Takes away the names no chart refers to any more.</summary>
    public static void Sweep(Workbook book)
    {
        var names = book.Names.Where(n => n.Sheet == null && Is(n.Name)).ToList();
        if (names.Count == 0)
            return;
        var used = Formulas(book, Parts(book)).Select(f => f.Formula.Value).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var name in names.Where(n => !used.Contains(n.Name)))
            book.Names.Remove(name.Name);
    }

    /// <summary>
    /// Gives the charts of a sheet's copy names of their own: what says the sheet itself says its copy there, as the formulas of
    /// other charts do (measured; the workbook's names of other sorts belong to the copy, these to the workbook).
    /// </summary>
    /// <param name="rewritten">A reference as the copy says it; null for one that stays.</param>
    public static void Copy(Workbook book, IEnumerable<string> parts, Func<string, string?> rewritten) =>
        Give(book, parts, name => Resolve(book, name) is { } reference ? rewritten(reference) ?? reference : null);

    /// <summary>Gives charts that came along from another workbook names here for what they name there: the numbers of the names count in each workbook by themselves.</summary>
    public static void Take(Workbook from, Workbook book, IEnumerable<string> parts) => Give(book, parts, name => Resolve(from, name));

    /// <param name="reference">What a formula of the charts refers to; null for one that stays.</param>
    static void Give(Workbook book, IEnumerable<string> parts, Func<string, string?> reference)
    {
        foreach (var group in Formulas(book, parts).GroupBy(f => f.Part).ToList())
        {
            var root = group.First().Formula.Document!.Root!;
            var give = Giver(book, ExtendedXml.KindOf(root.Element(ExtendedXml.Cx + "chart")?.Element(ExtendedXml.Cx + "plotArea")?.Element(ExtendedXml.Cx + "plotAreaRegion")), null);
            foreach (var (_, formula) in group)
            {
                if (reference(formula.Value) is { } named)
                    formula.Value = give(named);
            }
            book.Parts.Write(group.Key, root.Document!);
        }
    }
}

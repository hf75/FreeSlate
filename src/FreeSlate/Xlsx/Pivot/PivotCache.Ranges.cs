using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>A range that a pivot table consolidates with others, and what stands for it in the table's filters.</summary>
/// <param name="Source">A range of a sheet, "North!A1:D4", with the names of its rows in the first column and those of its columns in the first row; a defined name; or a table, by its name.</param>
/// <param name="Items">The range's item in each of the filters, up to four; null where it has none in one.</param>
public sealed record PivotRange(string Source, params IReadOnlyList<string?> Items);

// A cache of several ranges (consolidation): cross tables made one list with the fields Row, Column, Value and Page1 to
// Page4 (measured: tests/corpus/xlsx/questions/make, p9).
public sealed partial class PivotCache
{
    /// <summary>The most filters a table of consolidated ranges has.</summary>
    const int MostPages = 4;

    XElement? Consolidation => SourceElement?.Element(Main + "consolidation");

    IEnumerable<XElement> RangeSets => Consolidation?.Element(Main + "rangeSets")?.Elements(Main + "rangeSet") ?? [];

    /// <summary>
    /// The ranges the cache consolidates, in their order; none for a cache with another source. They stay in the order they
    /// are given in, each with its own items: Excel brings them into alphabetical order and hands their items out by place,
    /// so that a range may end up with those of another one (measured), which is not repeated here.
    /// </summary>
    public IReadOnlyList<PivotRange> Ranges
    {
        get
        {
            var pages = Consolidation?.Element(Main + "pages")?.Elements(Main + "page").Take(MostPages)
                .Select(p => p.Elements(Main + "pageItem").Select(i => PivotMarkup.Decode((string?)i.Attribute("name"))).ToList()).ToList() ?? [];
            return [.. RangeSets.Select(set =>
            {
                var items = pages.Select((page, p) => PivotMarkup.Int(set, "i" + PivotMarkup.Text(p + 1)) is { } at && (uint)at < (uint)page.Count ? page[at] : null);
                return new PivotRange(Named(set), [.. items]);
            })];
        }
    }

    /// <summary>What a range is called: by its sheet and cells, one of another workbook with the name of that before it, or by its name.</summary>
    string Named(XElement set)
    {
        var outside = (string?)set.Attribute(XName.Get("id", RelationshipsNamespace)) is { } id
            ? Package.Relationships(Part).FirstOrDefault(r => r.Id == id)?.Target ?? "?" : null;
        var book = outside == null ? "" : $"[{outside[(outside.LastIndexOfAny(['/', '\\']) + 1)..]}]";
        if (PivotMarkup.Decode((string?)set.Attribute("name")) is { Length: > 0 } name)
            return book.Length == 0 ? name : book + name;
        return Culture.EnUS.SheetName(book + PivotMarkup.Decode((string?)set.Attribute("sheet"))) + "!" + (string?)set.Attribute("ref");
    }

    /// <summary>Whether some of the ranges are another workbook's.</summary>
    internal bool HasRangesOutside => RangeSets.Any(s => s.Attribute(XName.Get("id", RelationshipsNamespace)) != null);

    /// <summary>
    /// Has a cache that consolidates ranges consolidate others from now on, and refreshes it: the pivot tables keep the
    /// items the ranges still name.
    /// </summary>
    /// <exception cref="InvalidOperationException">The cache takes its records from elsewhere, or as for <see cref="Refresh()"/>.</exception>
    public void SetSource(IReadOnlyList<PivotRange> ranges)
    {
        if (SourceKind != PivotSourceKind.Consolidation)
            throw new InvalidOperationException("The pivot cache does not consolidate ranges.");
        var made = ConsolidationOf(Workbook, PivotTables is [var first, ..] ? first.Sheet : Workbook.Sheets[0], ranges, Main);
        Refresh(() => SourceElement!.ReplaceNodes(made));
    }

    /// <summary>The markup of ranges to be consolidated.</summary>
    /// <param name="sheet">The sheet a range without a sheet's name lies on.</param>
    internal static XElement ConsolidationOf(Workbook book, Worksheet sheet, IReadOnlyList<PivotRange> ranges, XNamespace main)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        if (ranges.Count == 0)
            throw new ArgumentException("There is no range to consolidate.", nameof(ranges));
        var pages = ranges.Max(r => r.Items.Count);
        if (pages > MostPages)
            throw new ArgumentException("A PivotTable report of several ranges has four filters at most.", nameof(ranges));
        // Refused by Excel: "two ranges, one without an item". An item may be empty: "two ranges, one with an empty item".
        if (ranges.Any(r => r.Items.Count != pages))
            throw new InvalidOperationException("All ranges to be consolidated need an item for each of the filters.");
        // Each range has an item of its own in the list, even where two are called the same ("three ranges, two filters").
        var items = Enumerable.Range(0, pages).Select(_ => new List<string>()).ToList();
        var sets = new List<XElement>();
        foreach (var range in ranges)
        {
            var source = PivotMaker.Source(book, sheet, range.Source, main);
            var set = new XElement(main + "rangeSet");
            for (var p = 0; p < range.Items.Count; p++)
            {
                if (range.Items[p] is not { Length: > 0 } item)
                    continue;
                set.SetAttributeValue("i" + PivotMarkup.Text(p + 1), PivotMarkup.Text(items[p].Count));
                items[p].Add(item);
            }
            set.Add(source.Attributes());
            sets.Add(set);
        }
        return new XElement(main + "consolidation", new XAttribute("autoPage", "0"),
            pages == 0 ? null : new XElement(main + "pages", new XAttribute("count", pages), items.Select(page =>
                new XElement(main + "page", new XAttribute("count", page.Count), page.Select(name => new XElement(main + "pageItem", new XAttribute("name", PivotMarkup.Encode(name)!)))))),
            new XElement(main + "rangeSets", new XAttribute("count", sets.Count), sets));
    }
}

using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>What of a workbook is published as a page of the web, in the numbers Excel gives it (XlSourceType).</summary>
public enum PublishedKind
{
    /// <summary>A sheet with all it holds.</summary>
    Sheet = 1,

    /// <summary>The cells a sheet prints.</summary>
    PrintArea,

    /// <summary>The cells the filter of a sheet is about.</summary>
    AutoFilter,

    /// <summary>A range.</summary>
    Range,

    /// <summary>The chart of a sheet that is one.</summary>
    Chart,

    /// <summary>A pivot table, by its name.</summary>
    PivotTable,

    /// <summary>The cells of a query, by its name.</summary>
    Query,
}

/// <summary>
/// A part of a workbook that is published as a page of the web (Excel's "Save as web page, publish"). The workbook keeps what is published, where to and under which title; <see cref="ToHtml"/> gives the page.
/// </summary>
public sealed class PublishedPart
{
    internal const string Section = "webPublishItems", Entry = "webPublishItem";

    static readonly string[] kinds = ["sheet", "printArea", "autoFilter", "range", "chart", "pivotTable", "query"];

    readonly int number;

    internal PublishedPart(Worksheet sheet, int number) => (Sheet, this.number) = (sheet, number);

    /// <summary>The sheet it is on.</summary>
    public Worksheet Sheet { get; }

    /// <summary>Whether the workbook still publishes it.</summary>
    public bool Exists => Sheet.Workbook.Sheets.Contains(Sheet) && Find(SheetSections.Find(Sheet, Section)) != null;

    XElement Element => Find(SheetSections.Find(Sheet, Section)) ?? throw new InvalidOperationException("The workbook does not publish this part any more.");

    /// <summary>What is published.</summary>
    public PublishedKind Kind => (PublishedKind)(Math.Max(0, Array.IndexOf(kinds, (string?)Element.Attribute("sourceType"))) + 1);

    /// <summary>The cells of a range as "$A$1:$B$2", the name of a pivot table or a query, else nothing.</summary>
    public string Source => Element is var element && (string?)element.Attribute("sourceRef") is { Length: > 0 } cells
        ? RangeRef.TryParse(cells, out var range) ? Publisher.Absolute(range) : cells : (string?)element.Attribute("sourceObject") ?? "";

    /// <summary>The name of the element of the page that holds the part: publishing it anew replaces what is in there.</summary>
    public string Id => (string?)Element.Attribute("divId") ?? "";

    /// <summary>What stands above it on the page.</summary>
    public string Title
    {
        get => Strings.XString.Decode((string?)Element.Attribute("title") ?? "");
        set => Change("title", value.Length == 0 ? null : RangeTables.Markup(value));
    }

    /// <summary>The file it is published to.</summary>
    public string FileName
    {
        get => Strings.XString.Decode((string?)Element.Attribute("destinationFile") ?? "");
        set => Change("destinationFile", RangeTables.Markup(value));
    }

    /// <summary>Whether it is published anew each time the workbook is saved, as programs do that heed it.</summary>
    public bool Republishes
    {
        get => SheetSections.Flag(Element, "autoRepublish", false);
        set => Change("autoRepublish", value ? "1" : null);
    }

    /// <summary>Whether the sheet has what is published: a pivot table or a query of the name, a filter.</summary>
    internal bool IsThere => Kind switch
    {
        PublishedKind.PivotTable => Sheet.PivotTable(Source) != null,
        PublishedKind.Query => Publisher.Query(Sheet, Source) != null,
        PublishedKind.AutoFilter => Sheet.AutoFilterRange != null,
        _ => true,
    };

    /// <summary>Publishes it no more. The page stays.</summary>
    public void Delete() => SheetSections.Change(Sheet, Section, list =>
    {
        Find(list)?.Remove();
        Count(list);
    });

    void Change(string name, string? value)
    {
        _ = Element;
        SheetSections.Change(Sheet, Section, list => Find(list)!.SetAttributeValue(name, value));
    }

    XElement? Find(XElement? list) => list?.Elements().FirstOrDefault(e => e.Name.LocalName == Entry && SheetSections.Number(e, "id") == number);

    static void Count(XElement list) => list.SetAttributeValue("count", list.HasElements ? list.Elements().Count() : null);

    /// <summary>What a workbook publishes in Excel's order: sheets first, then by the kind and what is published, the same as it was added.</summary>
    internal static List<PublishedPart> Of(Workbook book) => [.. book.Sheets.SelectMany(sheet => SheetSections.Find(sheet, Section)?.Elements().Where(e => e.Name.LocalName == Entry)
        .Select(e => new PublishedPart(sheet, SheetSections.Number(e, "id") is { } id ? (int)id : 0)).Where(p => p.Exists)
        .OrderBy(p => p.Kind).ThenBy(p => p.Source, StringComparer.OrdinalIgnoreCase) ?? Enumerable.Empty<PublishedPart>())];

    /// <param name="book">The name of the workbook, with which an id begins that is not given.</param>
    internal static PublishedPart Add(Worksheet sheet, PublishedKind kind, string file, string source, string? id, string title, string? book = null)
    {
        if (kind is < PublishedKind.Sheet or > PublishedKind.Query || kind == PublishedKind.Chart != (sheet.Kind == SheetKind.Chart))
            throw new InvalidOperationException("The sheet has nothing of that kind to publish.");
        ArgumentException.ThrowIfNullOrEmpty(file);
        RangeRef? cells = null;
        if (kind == PublishedKind.Range)
            cells = RangeRef.TryParse(source, out var range) ? range : throw new ArgumentException("A range is published by the address of its cells.", nameof(source));
        // A part takes the place of one with the same name on whatever sheet and page (measured).
        if (!string.IsNullOrEmpty(id))
        {
            foreach (var other in Of(sheet.Workbook).Where(p => string.Equals(p.Id, id, StringComparison.OrdinalIgnoreCase)))
                other.Delete();
        }
        var used = sheet.Workbook.Sheets.SelectMany(s => SheetSections.Find(s, Section)?.Elements() ?? []).Select(e => SheetSections.Number(e, "id")).ToHashSet();
        var number = 1;
        while (used.Contains(number))
            number++;
        book ??= Path.GetFileNameWithoutExtension(sheet.Workbook.FileName) is { Length: > 0 } name ? name : sheet.Name;
        SheetSections.Change(sheet, Section, list =>
        {
            var entry = new XElement(list.Name.Namespace + Entry, new XAttribute("id", number), new XAttribute("divId", RangeTables.Markup(string.IsNullOrEmpty(id) ? $"{book}_{number}" : id)),
                new XAttribute("sourceType", kinds[(int)kind - 1]));
            if (cells is { } where)
                entry.SetAttributeValue("sourceRef", where.ToMarkup());
            else if (kind is PublishedKind.PivotTable or PublishedKind.Query && source.Length > 0)
                entry.SetAttributeValue("sourceObject", RangeTables.Markup(source));
            entry.SetAttributeValue("destinationFile", RangeTables.Markup(file));
            if (title.Length > 0)
                entry.SetAttributeValue("title", RangeTables.Markup(title));
            list.Add(entry);
            Count(list);
        });
        return new PublishedPart(sheet, number);
    }

    /// <summary>
    /// The page with the part as it is now. In a page that is there already what stands in the part's element is replaced; one without the element gets it at its end.
    /// </summary>
    /// <param name="page">The page as it was published before, null for a new one.</param>
    /// <exception cref="InvalidOperationException">What is published is not there: a pivot table or a query of that name, the filter of the sheet.</exception>
    public string ToHtml(string? page = null)
    {
        var title = Title;
        return Publisher.Page(page, Id, title, title.Length > 0 ? title : Path.GetFileNameWithoutExtension(FileName.Replace('\\', '/')), Publisher.Content(Sheet, Kind, Source));
    }
}

public sealed partial class Worksheet
{
    /// <summary>Notes a part of the sheet that is published as a page of the web; <see cref="PublishedPart.ToHtml"/> gives the page.</summary>
    /// <param name="kind">What is published.</param>
    /// <param name="file">The file the page is written to.</param>
    /// <param name="source">The cells of a range, or the name of a pivot table or a query.</param>
    /// <param name="id">The name of the element that holds it on the page, one of its own where none is given. A part of the workbook that has the name is published no more.</param>
    /// <param name="title">What stands above it on the page.</param>
    /// <exception cref="InvalidOperationException">Another kind than <see cref="PublishedKind.Chart"/> for a chart sheet, or this one for any other.</exception>
    /// <exception cref="ArgumentException">No file, or cells that are none.</exception>
    public PublishedPart Publish(PublishedKind kind, string file, string source = "", string? id = null, string title = "") => PublishedPart.Add(this, kind, file, source, id, title);
}

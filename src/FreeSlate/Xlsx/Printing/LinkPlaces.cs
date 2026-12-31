using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The places in a workbook that links on its pages lead to. Excel's own PDF leaves such links out and keeps those to addresses
/// alone (measured with Excel 16); here they lead to where the place prints, or to the nearest cell that does.
/// </summary>
static class LinkPlaces
{
    /// <summary>What a place is called on the pages, its sheet and its first cell ("Data!A10"), however a link names it; null for one that is none.</summary>
    public static string? Name(Worksheet from, string? place) =>
        ControlCells.Find(from, place?.TrimStart('#')) is var (sheet, range) ? $"{sheet.Name}!{CellRef.ColumnName(range.Column)}{range.Row + 1}" : null;

    /// <summary>Names the places the objects of a drawing lead to (see Pptx.Links.Place), in a copy of them made to be drawn.</summary>
    public static void Name(XElement drawn, Worksheet sheet, string part)
    {
        foreach (var link in drawn.Descendants(Ns.A + "hlinkClick").Where(l => l.Parent?.Name.LocalName == "cNvPr"))
        {
            if (ObjectLinks.Read(sheet.Workbook.Package, part, link.Parent) is { Address: null, Location: { } place } && Name(sheet, place) is { } name)
                link.SetAttributeValue(MarkupCompatibility.Annotation + "place", name);
        }
    }

    /// <summary>Puts the places the links of all pages lead to on the pages they print on.</summary>
    public static void Settle(IReadOnlyList<PrintPage> pages, IReadOnlyList<PageScene> scenes, PrintJob job)
    {
        var painters = new Dictionary<PrintPage, PagePainter>();
        foreach (var name in scenes.SelectMany(s => Links(s.Items)).Distinct(StringComparer.Ordinal).ToList())
        {
            var end = name.LastIndexOf('!');
            if (end < 0 || !CellRef.TryParse(name.AsSpan(end + 1), out var cell))
                continue;
            var (nearest, least) = (-1, long.MaxValue);
            for (var i = 0; i < pages.Count; i++)
            {
                var page = pages[i];
                if (page.Notes != null || !page.Sheet.Sheet.HasCells || !page.Sheet.Sheet.Name.Equals(name[..end], StringComparison.OrdinalIgnoreCase))
                    continue;
                var far = (long)Outside(cell.Row, page.Rows) * Grid.Columns + Outside(cell.Column, page.Columns);
                if (far < least)
                    (nearest, least) = (i, far);
            }
            if (nearest < 0)
                continue;
            var on = pages[nearest];
            if (!painters.TryGetValue(on, out var painter))
                painters.Add(on, painter = PagePainter.Create(on, job));
            var (x, y) = painter.Begin(Math.Clamp(cell.Row, on.Rows.First, on.Rows.Last), Math.Clamp(cell.Column, on.Columns.First, on.Columns.Last));
            scenes[nearest].Places.Add(new BookmarkItem(name, x, y));
        }

        static int Outside(int at, Span span) => at < span.First ? span.First - at : Math.Max(0, at - span.Last);

        static IEnumerable<string> Links(List<SceneItem> items)
        {
            foreach (var item in items)
            {
                if (item is LinkAreaItem { Link.Href: ['#', ..] href })
                    yield return href[1..];
                else if (item is IHoldsItems holder)
                {
                    foreach (var inner in Links(holder.Items))
                        yield return inner;
                }
            }
        }
    }
}

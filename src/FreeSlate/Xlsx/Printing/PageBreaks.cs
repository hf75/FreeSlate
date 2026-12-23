namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The pages a sheet prints as the preview of its breaks shows them (n-breaks): the areas that print, the pages cut from
/// them with their numbers, and the lines around and between them.
/// </summary>
sealed class PageBreaks
{
    /// <summary>A page: the cells it prints, without the titles it repeats, and its number among the sheet's pages.</summary>
    public readonly record struct Page(RangeRef Cells, int Number);

    public List<RangeRef> Areas { get; } = [];
    public List<Page> Pages { get; } = [];

    /// <summary>The lines between pages and the edges of the areas, in this order.</summary>
    public List<PageLine> Lines { get; } = [];

    /// <summary>The percentage the sheet prints at.</summary>
    public int Scale { get; }

    public PageBreaks(Worksheet sheet)
    {
        var print = new SheetPrint(sheet);
        Scale = print.Scale;
        var settings = print.Settings;
        var numbers = print.Pages.Select((page, i) => (page, i + 1)).ToDictionary(p => p.page, p => p.Item2);
        foreach (var pages in print.Pages.Where(p => p.Notes == null).GroupBy(p => p.Area))
        {
            var area = new RangeRef(pages.Min(p => p.Rows.First), pages.Min(p => p.Columns.First), pages.Max(p => p.Rows.Last), pages.Max(p => p.Columns.Last));
            Areas.Add(area);
            Pages.AddRange(pages.Select(p => new Page(new RangeRef(p.Rows.First, p.Columns.First, p.Rows.Last, p.Columns.Last), numbers[p])));
            foreach (var rows in new[] { true, false })
            {
                var (first, last) = rows ? (area.Row, area.LastRow) : (area.Column, area.LastColumn);
                var byHand = settings.FitToPage ? [] : rows ? settings.RowBreaks : settings.ColumnBreaks;
                Lines.AddRange(pages.Select(p => rows ? p.Rows.First : p.Columns.First).Distinct().Where(at => at > first).Order()
                    .Select(at => new PageLine(area, rows, at, byHand.Contains(at) ? PageLineKind.ByHand : PageLineKind.Automatic)));
            }
            foreach (var rows in new[] { true, false })
            {
                Lines.Add(new PageLine(area, rows, rows ? area.Row : area.Column, PageLineKind.FirstEdge));
                Lines.Add(new PageLine(area, rows, (rows ? area.LastRow : area.LastColumn) + 1, PageLineKind.LastEdge));
            }
        }
    }
}

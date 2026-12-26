namespace FreeSlate.Pdf;

/// <summary>Goes through the pages and joins tables that go on from one to the next.</summary>
static class PdfTables
{
    // Measured, as shares of a page's height: from where on a table may go on on the next page, from where it does, and
    // how far down it may begin there.
    const double MayGoOn = 0.77, GoesOn = 0.87, BeginsAbove = 0.3;

    public static IEnumerable<PdfTable> Find(PdfDocument document, PdfTableOptions options)
    {
        var (count, end) = (0, Math.Min(options.LastPage ?? int.MaxValue, document.PageCount));
        // A table at the foot of a page is told when the next page is known.
        (FoundTable Table, int First, int Last, bool IsOpen)? held = null;
        for (var n = options.FirstPage; n <= end; n++)
        {
            var finder = new TableFinder(document.ReadPage(n), options.ReadsGapsAsSpaces, options.KeepsBorders);
            yield return new PdfTable($"Page{n:000}", finder.Page.Rows, n, n, true);
            var next = 0;
            if (held is { } h)
            {
                held = null;
                if (h.IsOpen && finder.Tables.Count > 0 && finder.RowsAbove <= 1 && finder.Tables[0] is var first && first.Top <= BeginsAbove * finder.Height && first.Rows[0].AsSpan().SequenceEqual(h.Table.Rows[0]))
                {
                    h = (h.Table with { Rows = [.. h.Table.Rows, .. first.Rows[1..]] }, h.First, n, false);
                    next = 1;
                    if (finder.Tables.Count == 1 && IsAtFoot(finder) is { } goesOn)
                    {
                        held = h with { IsOpen = goesOn };
                        continue;
                    }
                }
                yield return Told(h.Table, h.First, h.Last);
            }
            for (; next < finder.Tables.Count; next++)
            {
                if (options.JoinsPages && n < end && next == finder.Tables.Count - 1 && IsAtFoot(finder) is { } goesOn)
                    held = (finder.Tables[next], n, n, goesOn);
                else
                    yield return Told(finder.Tables[next], n, n);
            }
        }
        if (held is { } last)
            yield return Told(last.Table, last.First, last.Last);

        PdfTable Told(FoundTable table, int first, int last) => new($"Table{++count:000}", table.Rows, first, last, false);
    }

    /// <summary>Whether a page's last table stands at its foot, and whether so low that it may go on; null if it does not.</summary>
    static bool? IsAtFoot(TableFinder page)
        => page.RowsBelow > 1 || page.Tables[^1].Bottom < MayGoOn * page.Height ? null : page.Tables[^1].Bottom >= GoesOn * page.Height;
}

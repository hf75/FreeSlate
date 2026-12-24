using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>Which pages of a sheet have a header or footer.</summary>
public enum HeaderPages
{
    /// <summary>All pages, or where even pages or the first have others the rest of them.</summary>
    All,
    First,
    Even,
}

/// <summary>A margin of a page, dragged on the rulers of the page layout.</summary>
public enum PageEdge
{
    Left,
    Right,
    Top,
    Bottom,
}

/// <summary>
/// The left, the middle or the right part of a page's header or footer as the page layout shows it (<see cref="SheetWindow.PageTexts"/>): its text with the codes
/// <see cref="PageText"/> tells of, the pages that have it, and the place in the window where a program lets its user type.
/// </summary>
public sealed record PageTextPlace
{
    public bool IsFooter { get; init; }

    /// <summary>1 for the left part, 2 for the middle and 3 for the right one.</summary>
    public int Part { get; init; }

    /// <summary>The page, counted from 1 in the order they print, and which pages have the text.</summary>
    public int Page { get; init; }
    public HeaderPages Pages { get; init; }

    /// <summary>The text with its codes: "Page &amp;P of &amp;N".</summary>
    public string Text { get; init; } = "";

    /// <summary>The third of the room between the margins, from the distance of the header from the paper's edge to the cells; of a footer from the cells down.</summary>
    public WindowRect Bounds { get; init; }

    /// <summary>The first cell of the page.</summary>
    public CellRef Cell { get; init; }
}

// Headers and footers, the margins and the rulers of the page layout, as a program lets its user change them there.
public sealed partial class SheetWindow
{
    /// <summary>How far beside the line of a margin on the rulers the pointer still takes it.</summary>
    const int Near = 3;

    /// <summary>
    /// The parts of the headers and footers of the pages in the window; none in another mode than the page layout, and none where it hides the white space of the pages.
    /// </summary>
    public IReadOnlyList<PageTextPlace> PageTexts
    {
        get
        {
            if (Sheet.Kind == SheetKind.Chart || Current is not { Pages: { White: true } pages } at)
                return [];
            var (print, setup, places) = (pages.Print, Sheet.PageSetup, new List<PageTextPlace>());
            var (from, to) = setup.HeadersAlign ? (print.Left, print.PageWidth - print.Right) : (Paper.InchPixels(0.75), print.PageWidth - Paper.InchPixels(0.75));
            // A line has room even where the header begins at the cells.
            var (third, line) = (Math.Max(1, to - from) / 3.0, Paper.InchPixels(0.2) * pages.Unit);
            foreach (var down in pages.Down)
            foreach (var across in pages.Across)
            {
                var number = pages.Number(across, down);
                var (kind, headers) = OnPage(setup, number, (print.Settings.FirstPageNumber ?? 1) - 1 + number);
                var left = at.Flow.X(across.Start, across.Size);
                foreach (var footer in new[] { false, true })
                {
                    var text = footer ? headers.Footer : headers.Header;
                    var mirrored = HeaderFooter.Mirrored(print, text.ToString());
                    // The window's rows are a little higher than the printer's: those of a full page reach over its margin.
                    var cells = down.Start + PageLayout.Inside(print, pages.Unit, true, down.Lines, true, at.Device.RowHeight) + PageLayout.Lines(print, down.Lines, true).Sum(at.Device.RowHeight);
                    var (begin, end) = footer
                        ? (Math.Max(down.Start + (print.PageHeight - print.Bottom) * pages.Unit, cells), down.Start + (print.PageHeight - Paper.InchPixels(print.Settings.Footer)) * pages.Unit)
                        : (down.Start + Paper.InchPixels(print.Settings.Header) * pages.Unit, down.Start + print.Top * pages.Unit);
                    (begin, end) = footer ? (Math.Min(begin, end - line), end) : (begin, Math.Max(end, begin + line));
                    for (var part = 1; part <= 3; part++)
                    {
                        var side = mirrored ? 4 - part : part;
                        places.Add(new PageTextPlace
                        {
                            IsFooter = footer, Part = part, Page = number, Pages = kind, Text = part switch { 1 => text.Left, 2 => text.Center, _ => text.Right },
                            Bounds = new WindowRect(left + (from + (side - 1) * third) * pages.Unit, begin, third * pages.Unit, end - begin),
                            Cell = new CellRef(down.Lines.First, across.Lines.First),
                        });
                    }
                }
            }
            return places;
        }
    }

    /// <summary>The headers a page has, by its place among the sheet's pages and the number it prints as.</summary>
    static (HeaderPages Kind, (PageText Header, PageText Footer) Texts) OnPage(PageSetup setup, int index, int number) =>
        setup.DifferentFirstPage && index == 1 ? (HeaderPages.First, (setup.FirstHeader, setup.FirstFooter))
        : setup.DifferentEvenPages && number % 2 == 0 ? (HeaderPages.Even, (setup.EvenHeader, setup.EvenFooter))
        : (HeaderPages.All, (setup.Header, setup.Footer));

    /// <summary>The part of a header or footer under the pointer, which a click opens for typing; null for none. All of a page's margin above or below its cells belongs to them.</summary>
    public PageTextPlace? PageTextAt(double x, double y) =>
        HitTest(x, y) is { Part: WindowPart.PageHeader or WindowPart.PageFooter } hit
            ? PageTexts.FirstOrDefault(p => p.IsFooter == (hit.Part == WindowPart.PageFooter) && p.Part == hit.Level && p.Cell == hit.Cell) : null;

    /// <summary>
    /// Gives a part of a header or footer another text, codes among it, on all pages that have it (<see cref="PageTextPlace.Pages"/>): a single change of the sheet's
    /// <see cref="Worksheet.PageSetup"/>, before which a program begins a step of the workbook's History. An ampersand to be printed is typed twice.
    /// </summary>
    /// <exception cref="ArgumentException">The three parts have more than 255 characters together, or the text holds a code that ends the part (&amp;L, &amp;C, &amp;R).</exception>
    public void SetPageText(PageTextPlace place, string text)
    {
        ArgumentNullException.ThrowIfNull(place);
        ArgumentNullException.ThrowIfNull(text);
        PageText With(PageText had) => place.Part switch { 1 => had with { Left = text }, 2 => had with { Center = text }, _ => had with { Right = text } };
        if (text.Length > 0 && PageText.Parse("&C" + text) != new PageText(Center: text))
            throw new ArgumentException("The codes &L, &C and &R begin another part of the header.", nameof(text));
        var setup = Sheet.PageSetup;
        Sheet.PageSetup = (place.Pages, place.IsFooter) switch
        {
            (HeaderPages.First, false) => setup with { FirstHeader = With(setup.FirstHeader) },
            (HeaderPages.First, true) => setup with { FirstFooter = With(setup.FirstFooter) },
            (HeaderPages.Even, false) => setup with { EvenHeader = With(setup.EvenHeader) },
            (HeaderPages.Even, true) => setup with { EvenFooter = With(setup.EvenFooter) },
            (_, false) => setup with { Header = With(setup.Header) },
            _ => setup with { Footer = With(setup.Footer) },
        };
    }

    // ---------------------------------------------------------------- the margins on the rulers

    /// <summary>The strip of pages a ruler measures, that with the active cell, and where its cells' margins end on it, as it is laid out.</summary>
    (PageLayout.Strip Strip, double First, double Last)? Ruled(PageLayout pages, bool rows)
    {
        var (cell, print) = (ActiveCell, pages.Print);
        var line = rows ? cell.Row : cell.Column;
        var strip = (rows ? pages.Down : pages.Across).FirstOrDefault(s => line >= s.Lines.First && line <= s.Lines.Last);
        if (strip.Size == 0 || !pages.White)
            return null;
        var (before, after) = rows ? (print.Top, print.Bottom) : print.FromRight ? (print.Right, print.Left) : (print.Left, print.Right);
        return (strip, strip.Start + before * pages.Unit, strip.End - after * pages.Unit);
    }

    /// <summary>The margin whose line on a ruler of the page layout lies under the pointer, three pixels beside it too; null for none.</summary>
    public PageEdge? PageEdgeAt(double x, double y)
    {
        if (Sheet.Kind == SheetKind.Chart || x < 0 || y < 0 || x >= width || y >= height || Current is not { Pages: { White: true } pages, View.Ruler: true } at)
            return null;
        x = LaidOut(at, x);
        var (inColumns, inRows) = (y < PageLayout.RulerHigh + Near && x >= pages.Left, x < PageLayout.RulerWide + Near && y >= pages.Top);
        if (inColumns == inRows || Ruled(pages, inRows) is not var (_, first, last))
            return null;
        var place = inRows ? y : x;
        return Math.Abs(place - first) <= Near ? inRows ? PageEdge.Top : pages.Print.FromRight ? PageEdge.Right : PageEdge.Left
            : Math.Abs(place - last) <= Near ? inRows ? PageEdge.Bottom : pages.Print.FromRight ? PageEdge.Left : PageEdge.Right : null;
    }

    /// <summary>
    /// How wide a margin is in inches where its line is dragged to a place of the window, for the program to show while the pointer moves: whole pixels of the window, not below 0, and
    /// half an inch of the page at least stays between the margins.
    /// </summary>
    public double PageEdgeTo(PageEdge edge, double x, double y)
    {
        var margins = Sheet.PageSetup.Margins;
        var had = edge switch { PageEdge.Left => margins.Left, PageEdge.Right => margins.Right, PageEdge.Top => margins.Top, _ => margins.Bottom };
        if (Sheet.Kind == SheetKind.Chart || Current is not { Pages: { White: true } pages } at)
            return had;
        var rows = edge is PageEdge.Top or PageEdge.Bottom;
        if (Ruled(pages, rows) is not var (strip, _, _))
            return had;
        var first = edge is PageEdge.Top || edge == (pages.Print.FromRight ? PageEdge.Right : PageEdge.Left);
        var place = Math.Round(rows ? y : LaidOut(at, x));
        var (whole, other) = rows ? (pages.Print.PageHeight / 600.0, edge == PageEdge.Top ? margins.Bottom : margins.Top) : (pages.Print.PageWidth / 600.0, edge == PageEdge.Left ? margins.Right : margins.Left);
        var inches = (first ? place - strip.Start : strip.End - place) / pages.Unit / 600;
        return Math.Round(Math.Clamp(inches, 0, Math.Max(0, whole - other - 0.5)), 4);
    }

    /// <summary>Drags a margin to a place of the window (<see cref="PageEdgeTo"/>): a single change of the sheet's <see cref="Worksheet.PageSetup"/>, before which a program begins a step of the workbook's History.</summary>
    public void MovePageEdge(PageEdge edge, double x, double y)
    {
        var (setup, inches) = (Sheet.PageSetup, PageEdgeTo(edge, x, y));
        var margins = setup.Margins;
        Sheet.PageSetup = setup with
        {
            Margins = edge switch
            {
                PageEdge.Left => margins with { Left = inches }, PageEdge.Right => margins with { Right = inches }, PageEdge.Top => margins with { Top = inches }, _ => margins with { Bottom = inches },
            },
        };
    }
}

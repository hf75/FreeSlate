using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// Draws a page of a sheet as Excel prints it (catalog: engine.output), measured against Excel 16's PDF at 600 pixels per
/// inch (tests/corpus/xlsx/print). Excel draws the cells' fills first, then their texts, the gridlines and the borders,
/// then the headings and the frame; the header and footer come last (the cells are drawn by SheetPainter).
/// <list type="bullet">
/// <item>Gridlines are a pixel wide at the left and top edges of the cells, with one more at the right and bottom end;
/// they leave out the insides of merged cells, the edges of filled cells, the edges a text flows over and wherever a
/// border lies.</item>
/// <item>Headings are framed by lines of 8 pixels on the edges between their labels, and a frame of 8 pixels stands on
/// the outer edges of what prints.</item>
/// </list>
/// </summary>
sealed class PagePainter : SheetPainter
{
    const double Point = Paper.Point;

    readonly SheetPrint print;
    readonly PrintPage page;
    readonly PrintJob job;

    /// <summary>The top left of what the page prints (with the headings) and of its cells.</summary>
    readonly double left, top, cellsLeft, cellsTop;

    PagePainter(PrintPage page, PrintJob job, int[] rows, int[] columns, double left, double top)
        : base(page.Sheet, job.Paint, rows, columns, left + page.Sheet.HeadingWidth, top + page.Sheet.HeadingHeight)
    {
        this.page = page;
        this.job = job;
        print = page.Sheet;
        (this.left, this.top) = (left, top);
        (cellsLeft, cellsTop) = (xs[0], ys[0]);
    }

    static PagePainter Create(PrintPage page, PrintJob job)
    {
        var (print, settings) = (page.Sheet, page.Sheet.Settings);
        int[] rows = [.. page.RowList()], columns = [.. page.ColumnList()];
        var width = print.HeadingWidth + columns.Sum(print.ColumnWidth);
        var height = print.HeadingHeight + rows.Sum(print.RowHeight);
        // Centred, the cells move by half the room left, in whole pixels (tests/corpus/xlsx/print/p-center).
        var left = settings.CenterHorizontally ? print.Left + Math.Floor((print.PageWidth - print.Left - print.Right - width) / 2.0) - 4 : print.Left + 4;
        var top = settings.CenterVertically ? print.Top + Math.Floor((print.PageHeight - print.Top - print.Bottom - height) / 2.0) - 4 : print.Top + 4;
        return new PagePainter(page, job, rows, columns, left, top);
    }

    /// <summary>
    /// The cells a picture on a page shows, with the objects over them, as they print themselves: with the gridlines, the
    /// headings and the frame their sheet prints. They begin at the corner of the scene; their size is in printer pixels.
    /// </summary>
    public static (List<SceneItem> Items, double Width, double Height) Picture(SheetPrint print, Html.SvgPaint paint, int[] rows, int[] columns, out object? keeps)
    {
        var page = new PrintPage(print, 0, new Span(rows[0], rows[^1], false), new Span(columns[0], columns[^1], false));
        var painter = new PagePainter(page, new PrintJob("", "", default, print.Sheet.Workbook.Culture, paint), rows, columns, 0, 0);
        painter.Cells();
        painter.Around();
        keeps = painter.keeps;
        return (painter.items, painter.xs[^1], painter.ys[^1]);
    }

    /// <summary>Print titles stand beside the page's own columns, of which they are no neighbours.</summary>
    protected override bool Apart => page.Columns.Titles;

    /// <summary>A thin line is 8 pixels wide, scaled as the sheet is; each width is rounded by itself (c-linescale).</summary>
    protected override int LineWidth(int thins) => Math.Max(1, Scaled(8 * thins));

    protected override void Gridline(double x, double y, double width, double height) => Bar(x, y, width, height);

    /// <summary>A page's scene: its cells, gridlines, headings, frame, header and footer.</summary>
    public static PageScene Paint(PrintPage page, PrintJob job, int number, string paper)
    {
        var painter = Create(page, job);
        var scene = new PageScene { Number = number, Paper = paper, Width = page.Sheet.PageWidth * Point, Height = page.Sheet.PageHeight * Point };
        painter.Draw();
        scene.Items.AddRange(painter.items);
        scene.Keeps = painter.keeps;
        return scene;
    }

    void Draw()
    {
        if (sheet.Kind == SheetKind.Chart)
        {
            ChartSheet();
            HeaderFooter.Draw(page, job, items);
            return;
        }
        Cells();
        Around();
        HeaderFooter.Draw(page, job, items);
    }

    void Around()
    {
        if (print.Settings.Headings)
            Headings();
        if (print.Framed)
            Frame();
    }

    void Cells()
    {
        Merges();
        Fills();
        Marks();
        Sparklines();
        Texts();
        var borders = Borders();
        if (print.Settings.Gridlines)
            Gridlines();
        items.AddRange(borders);
        Drawings();
    }

    /// <summary>
    /// A chart sheet's chart: at the size its drawing gives it, its corner where the left and top margins meet, as Excel
    /// prints it whatever room the margins leave, and cut at the margins (tests/corpus/xlsx/print/d-charts' C1 and C2).
    /// </summary>
    void ChartSheet()
    {
        if (device.Drawings is not { } drawings)
            return;
        const double EmuPerPixel = 914400.0 / 600;
        var (width, height) = (Math.Max(0, print.PageWidth - print.Left - print.Right), Math.Max(0, print.PageHeight - print.Top - print.Bottom));
        foreach (var anchor in drawings.Anchors)
        {
            var (x, y) = (print.Left + anchor.ColumnOffset / EmuPerPixel, print.Top + anchor.RowOffset / EmuPerPixel);
            var drawn = drawings.Render(anchor, paint, x * Pt, y * Pt, anchor.Width / EmuPerPixel * Pt, anchor.Height / EmuPerPixel * Pt);
            if (drawn.Count > 0)
                items.Add(new ClipItem(print.Left * Pt, print.Top * Pt, width * Pt, height * Pt, drawn));
        }
        keeps = drawings.Pictures;
    }

    /// <summary>
    /// The row numbers and column letters, framed by lines of 8 pixels on the edges between them. Columns are named by
    /// their numbers, too, where the workbook names cells so (R1C1; measured with a workbook opened alone).
    /// </summary>
    void Headings()
    {
        var byNumbers = sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1;
        var font = styles.DefaultFont;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var resolved = PrintMetrics.Font(family, font.Family, font.Bold, font.Italic);
        var widths = print.Metrics.Widths(family, font.Family, pixels, font.Bold, font.Italic);
        var vertical = PrintMetrics.Vertical(resolved.Data, pixels);
        var line = print.HeadingHeight;
        var (headingRight, headingBottom) = (cellsLeft, cellsTop);
        // The edges between the row numbers and between the column letters, and the two that part them from the cells.
        Bar(cellsLeft - 4, top, 8, ys[^1] - top);
        Bar(left, cellsTop - 4, xs[^1] - left + 4, 8);
        for (var i = 0; i < rows.Length; i++)
        {
            if (print.RowHeight(rows[i]) == 0)
                continue;
            if (i > 0)
                Bar(left, ys[i] - 4, headingRight - left, 8);
            var label = (rows[i] + 1).ToString(CultureInfo.InvariantCulture);
            Label(label, left, headingRight, ys[i], ys[i + 1], widths, resolved, pixels, vertical, line);
        }
        for (var j = 0; j < columns.Length; j++)
        {
            if (print.ColumnWidth(columns[j]) == 0)
                continue;
            if (j > 0)
                Bar(xs[j] - 4, top, 8, headingBottom - top);
            Label(byNumbers ? (columns[j] + 1).ToString(CultureInfo.InvariantCulture) : CellRef.ColumnName(columns[j]), xs[j], xs[j + 1], top, headingBottom, widths, resolved, pixels, vertical, line);
        }
    }

    void Label(string text, double from, double to, double rowTop, double rowBottom, FontWidths widths, ResolvedFont font, int pixels,
        (int Ascent, int Descent, int Leading) vertical, int line)
    {
        var width = widths.Width(text);
        var x = from + Math.Floor((to - from - width) / 2) + 4;
        var baseline = rowBottom - (line - vertical.Ascent - vertical.Leading - 3);
        var label = Text(text, x, baseline, widths, font, pixels, RgbColor.Black, bold: false, italic: false);
        items.Add(new ClipItem(from * Pt, rowTop * Pt, (to - from) * Pt, (rowBottom - rowTop) * Pt, [label]));
    }

    /// <summary>The frame of 8 pixels on the outer edges of what the page prints.</summary>
    void Frame()
    {
        var (right, bottom) = (xs[^1], ys[^1]);
        Bar(left - 4, top - 4, right - left + 8, 8);
        Bar(left - 4, top - 4, 8, bottom - top + 8);
        Bar(left - 4, bottom - 4, right - left + 8, 8);
        Bar(right - 4, top - 4, 8, bottom - top + 8);
    }

    /// <summary>
    /// A line as Excel prints gridlines, headings' edges and frames: its pixels filled, and a stroke 0.14 points wide
    /// through the middle of its first row (or column) of pixels, from the middle of its first pixel to the middle of its
    /// last, with square ends; viewers draw that stroke at least a pixel wide at any zoom.
    /// </summary>
    void Bar(double x, double y, double width, double height)
    {
        if (width <= 0 || height <= 0)
            return;
        Rect(x, y, width, height);
        const double cap = Hairline / 2;
        if (width >= height)
            items.Add(new LineItem((x + 0.5) * Pt - cap, (y + 0.5) * Pt, (x + width - 0.5) * Pt + cap, (y + 0.5) * Pt, Hairline, RgbColor.Black));
        else
            items.Add(new LineItem((x + 0.5) * Pt, (y + 0.5) * Pt - cap, (x + 0.5) * Pt, (y + height - 0.5) * Pt + cap, Hairline, RgbColor.Black));
    }

    /// <summary>The width in points of the strokes Excel draws along its lines.</summary>
    const double Hairline = 0.14;
}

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
sealed partial class PagePainter : SheetPainter
{
    const double Point = Paper.Point;

    readonly SheetPrint print;
    readonly PrintPage page;
    readonly PrintJob job;

    /// <summary>The top left of what the page prints (with the headings) and of its cells.</summary>
    readonly double left, top, cellsLeft, cellsTop;

    PagePainter(PrintPage page, PrintJob job, double across, int[] rows, int[] columns, double left, double top)
        : base(page.Sheet, job.Paint, new(page.Sheet.FromRight, across), rows, columns, left + page.Sheet.HeadingWidth, top + page.Sheet.HeadingHeight)
    {
        this.page = page;
        this.job = job;
        print = page.Sheet;
        (blackened, bare) = (print.Settings.BlackAndWhite, print.Settings.BlackAndWhite || print.Settings.Draft);
        // A picture of cells has no pages before it.
        repeated = print.Pivots?.Labels(page);
        (this.left, this.top) = (left, top);
        (cellsLeft, cellsTop) = (xs[0], ys[0]);
    }

    internal static PagePainter Create(PrintPage page, PrintJob job)
    {
        var (print, settings) = (page.Sheet, page.Sheet.Settings);
        int[] rows = [.. page.RowList()], columns = [.. page.ColumnList()];
        var width = print.HeadingWidth + print.Extent(columns, rows: false);
        var height = print.HeadingHeight + print.Extent(rows, rows: true);
        // Centred, the cells move by half the room left, in whole pixels (tests/corpus/xlsx/print/p-center).
        // A sheet from right to left is laid out from the right margin, and turned as it is drawn (see SheetFlow).
        var before = print.FromRight ? print.Right : print.Left;
        var left = settings.CenterHorizontally ? before + Math.Floor((print.PageWidth - print.Left - print.Right - width) / 2.0) - print.Inside : before + print.Inside;
        var top = settings.CenterVertically ? print.Top + Math.Floor((print.PageHeight - print.Top - print.Bottom - height) / 2.0) - print.Inside : print.Top + print.Inside;
        return new PagePainter(page, job, print.PageWidth, rows, columns, left, top);
    }

    /// <summary>
    /// The cells a picture on a page shows, with the objects over them, as they print themselves: with the gridlines, the
    /// headings and the frame their sheet prints. They begin at the corner of the scene; their size is in printer pixels.
    /// </summary>
    public static (List<SceneItem> Items, double Width, double Height) Picture(SheetPrint print, Html.SvgPaint paint, int[] rows, int[] columns, out object? keeps)
    {
        var page = new PrintPage(print, 0, new Span(rows[0], rows[^1], false), new Span(columns[0], columns[^1], false));
        var painter = new PagePainter(page, new PrintJob("", "", default, print.Sheet.Workbook.Culture, paint), print.HeadingWidth + columns.Sum(print.ColumnWidth), rows, columns, 0, 0);
        painter.Cells();
        painter.Edges();
        keeps = painter.keeps;
        return (painter.items, painter.xs[^1], painter.ys[^1]);
    }

    // A sheet that prints in the sizes its file says keeps the same room at all sides of a cell's text, and each text stands on a
    // baseline of its own (see SaidSizes).
    protected override int Inset => print.Inside;

    protected override int Slack => print.AsSaid ? 0 : base.Slack;

    protected override int Padding(FontWidths own) => print.AsSaid ? print.Padding : base.Padding(own);

    protected override double Enter(int row, int column) => print.AsSaid ? print.Enter(row, column) : 0;

    protected override double? Across(int from, int to) => print.AsSaid ? print.Across(from, to) : null;

    protected override int Above(CellFont font) => print.AsSaid ? print.RoomAbove + Vertical(font).Ascent : base.Above(font);

    protected override double Middle(CellFont font, double rowTop, double rowBottom, bool merged) =>
        print.AsSaid ? Math.Round((rowTop + print.RoomAbove + rowBottom - print.RoomBelow - print.LineHeight(font)) / 2) + Vertical(font).Ascent : base.Middle(font, rowTop, rowBottom, merged);

    protected override int Spare(bool merged) => print.AsSaid ? -print.RoomAbove - print.RoomBelow : base.Spare(merged);

    protected override int MergedGap => print.AsSaid ? 0 : base.MergedGap;

    protected override int TopRise => print.AsSaid ? print.RoomAbove : base.TopRise;

    protected override int LastLine(int own, int shared) => print.AsSaid ? own : base.LastLine(own, shared);

    protected override int BottomGap(int i, CellFont font, bool merged) => print.AsSaid ? print.LineOf([font]).Last : base.BottomGap(i, font, merged);

    /// <summary>Print titles stand beside the page's own columns, of which they are no neighbours.</summary>
    protected override bool Apart => page.Columns.Titles;

    /// <summary>A thin line is 8 pixels wide, scaled as the sheet is; each width is rounded by itself (c-linescale).</summary>
    protected override int LineWidth(int thins) => Math.Max(1, Scaled(8 * thins));

    protected override void Gridline(double x, double y, double width, double height) => Bar(flow.FromRight && height > width ? x - width : x, y, width, height);

    /// <summary>
    /// Of a sheet from right to left Excel prints the lines of a thin pen between the columns, the gridlines, the headings'
    /// edges and the frame's sides 8 pixels right of where the lines across them and the texts say the columns part
    /// (c-borders-grid, c-borders and p-headings turned round).
    /// </summary>
    protected override double Aside => flow.FromRight && !overCells ? 8 : 0;

    /// <summary>
    /// Drawings begin 7 pixels left of where they are turned to, and where a sheet prints its gridlines and headings as much
    /// further right as those lines (d-objects, d-extent and d-layout turned round).
    /// </summary>
    protected override double DrawingsAside => !flow.FromRight ? 0 : print.Settings.Gridlines || print.Settings.Headings ? 1 : -7;

    /// <summary>A page's scene: its cells, gridlines, headings, frame, header and footer.</summary>
    public static PageScene Paint(PrintPage page, PrintJob job, int number, string paper)
    {
        var painter = Create(page, job);
        var scene = new PageScene
        {
            Number = number, Paper = paper, Width = page.Sheet.PageWidth * Point, Height = page.Sheet.PageHeight * Point, Glyphs = painter.sheet.Workbook.Glyphs,
            Fonts = painter.sheet.Workbook.Fonts, Tagged = job.Tags,
        };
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
            Around();
            return;
        }
        if (page.Notes is { } lines)
        {
            NotePage(lines);
            Around();
            return;
        }
        reaches = [];
        Cells();
        Boxes();
        Edges();
        Around();
        Links();
    }

    /// <summary>The page's header and footer.</summary>
    void Around()
    {
        HeaderFooter.Draw(page, job, paint, items);
        Keep(print.Pictures.Kept);
    }

    /// <summary>The headings beside the cells and the frame around them, where the sheet prints them.</summary>
    void Edges()
    {
        if (print.Settings.Headings)
            Headings();
        if (print.Framed && !print.Settings.Draft)
            Frame();
    }

    /// <summary>
    /// The cells with the objects over them. In black and white nothing is filled, so that the gridlines run on, and there are no
    /// data bars, icons, sparklines, pictures and check boxes in cells; a draft has nothing but the texts, in their colors
    /// (measured with w-black and w-draft, and with other workbooks of tests/corpus/xlsx/print given those options).
    /// </summary>
    void Cells()
    {
        Merges();
        if (!bare)
        {
            Fills();
            Marks();
            Sparklines();
        }
        Texts();
        if (print.Settings.Draft)
            return;
        var borders = Borders();
        if (print.Settings.Gridlines)
            Gridlines();
        items.AddRange(borders);
        Drawings();
        Traces();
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
            var from = items.Count;
            if (drawn.Count > 0)
                items.Add(new ClipItem(print.Left * Pt, print.Top * Pt, width * Pt, height * Pt, drawn));
            Met(from, anchor, x, y, anchor.Width / EmuPerPixel, anchor.Height / EmuPerPixel);
        }
        Keep(drawings.Pictures);
    }

    /// <summary>
    /// The row numbers and column letters, framed by lines of 8 pixels on the edges between them. A row's number stands on the
    /// baseline its texts share, whether the cell with the largest letters is on the page or not (v-formulas). Columns are
    /// named by their numbers, too, where the workbook names cells so (R1C1; measured with a workbook opened alone).
    /// </summary>
    void Headings()
    {
        var byNumbers = sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1;
        var font = styles.DefaultFont;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var resolved = styles.Faces.Font(family, font.Family, font.Bold, font.Italic);
        var widths = print.Metrics.Widths(family, font.Family, pixels, font.Bold, font.Italic);
        // The row numbers stand where the texts of their rows do, the column letters where the font of the size they print
        // in stands with its top 4 pixels under that of their row (scales, c-linescale).
        var (ascent, _, leading) = Vertical(font);
        // In a file of another program both stand in the middle of their boxes (measured with LibreOffice).
        int Middle(double height) => (int)Math.Round((height - print.LineHeight(font)) / 2) + print.LineHeight(font) - ascent;
        var letterGap = print.AsSaid ? Middle(print.HeadingHeight) : print.HeadingHeight - ascent - leading - 4;
        var (headingRight, headingBottom) = (cellsLeft, cellsTop);
        // A draft has the letters of the columns alone, no lines and no numbers of rows (w-draft, p-headings).
        var draft = print.Settings.Draft;
        // The edges between the row numbers and between the column letters, and the two that part them from the cells.
        if (!draft)
        {
            Bar(cellsLeft - 4, top, 8, ys[^1] - top);
            Bar(left, cellsTop - 4, xs[^1] - left + 4, 8);
        }
        for (var i = 0; i < rows.Length && !draft; i++)
        {
            if (print.RowHeight(rows[i]) == 0)
                continue;
            if (i > 0)
                Bar(left, ys[i] - 4, headingRight - left, 8);
            var label = (rows[i] + 1).ToString(CultureInfo.InvariantCulture);
            Label(label, left, headingRight, ys[i], ys[i + 1], widths, resolved, pixels, print.AsSaid ? Middle(ys[i + 1] - ys[i]) : RowGap(i));
        }
        for (var j = 0; j < columns.Length; j++)
        {
            if (print.ColumnWidth(columns[j]) == 0)
                continue;
            if (j > 0 && !draft)
                Bar(xs[j] - 4, top, 8, headingBottom - top);
            Label(byNumbers ? (columns[j] + 1).ToString(CultureInfo.InvariantCulture) : CellRef.ColumnName(columns[j]), xs[j], xs[j + 1], top, headingBottom, widths, resolved, pixels, letterGap);
        }
    }

    void Label(string text, double from, double to, double rowTop, double rowBottom, FontWidths widths, ResolvedFont font, int pixels, int gap)
    {
        var width = widths.Width(text);
        (from, to) = flow.FromRight ? (flow.X(to), flow.X(from)) : (from, to);
        // 4 pixels right of the middle, on a sheet from right to left 3 left of it.
        var room = Math.Floor((to - from - width) / 2);
        var x = print.AsSaid ? from + (to - from - width) / 2 : flow.FromRight ? to - room - 3 - width : from + room + 4;
        var label = Text(text, x, rowBottom - gap, widths, font, pixels, RgbColor.Black, bold: false, italic: false);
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
        x = flow.X(x, width) + (height > width ? Aside : 0);
        items.Add(new RectItem(x * Pt, y * Pt, width * Pt, height * Pt, RgbColor.Black));
        const double cap = Hairline / 2;
        if (width >= height)
            items.Add(new LineItem((x + 0.5) * Pt - cap, (y + 0.5) * Pt, (x + width - 0.5) * Pt + cap, (y + 0.5) * Pt, Hairline, RgbColor.Black));
        else
            items.Add(new LineItem((x + 0.5) * Pt, (y + 0.5) * Pt - cap, (x + 0.5) * Pt, (y + height - 0.5) * Pt + cap, Hairline, RgbColor.Black));
    }

    /// <summary>The width in points of the strokes Excel draws along its lines.</summary>
    const double Hairline = 0.14;
}

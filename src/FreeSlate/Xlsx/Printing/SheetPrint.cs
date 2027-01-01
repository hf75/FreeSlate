using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// A worksheet laid out into the pages Excel prints it on (catalog: engine.pagination), in printer pixels at 600 per
/// inch (measured with Excel 16, tests/corpus/xlsx/print/p-*):
/// <list type="bullet">
/// <item>What prints is the print area, else the cells from A1 to the last row and column that hold something or show a
/// fill or a border (a format that shows nothing, such as bold, does not count); a sheet without any prints no page.</item>
/// <item>The cells begin 4 pixels inside the margins: where gridlines or headings print, a frame 8 pixels wide stands on
/// the outer edges of what a page prints, half inside the margins. A page takes the rows and columns that fit with those
/// 8 pixels; the headings (the row numbers, as wide as three digits or more with room at both sides, and a row of
/// column letters as high as a default row) and the print titles take room from every page they print on.</item>
/// <item>Pages break where a row or column no longer fits and where the sheet breaks them by hand; fitted to pages, the
/// sheet prints at the largest whole percentage at which it takes no more pages than asked, and breaks by hand count
/// only in the direction that takes as many pages as it needs (p-fitbreaks). Pivot tables add to it (PivotPages).</item>
/// <item>Pages are numbered down, then over, unless the sheet says over, then down.</item>
/// <item>The last pages that show nothing of the sheet are not printed, unless it has a print area or print titles; those
/// before a page that shows something are (p-blankpages).</item>
/// </list>
/// </summary>
sealed partial class SheetPrint : SheetDevice
{
    public PrintSettings Settings { get; }
    public PrintMetrics Metrics { get; }

    /// <summary>The page's size and its margins in printer pixels.</summary>
    public int PageWidth { get; }
    public int PageHeight { get; }
    public int Left { get; }
    public int Right { get; }
    public int Top => TopAt(Scale);
    public int Bottom => BottomAt(Scale);

    readonly int top, bottom;

    int TopAt(int scale) => AsSaid ? Edge(footer: false, scale) : top;

    int BottomAt(int scale) => AsSaid ? Edge(footer: true, scale) : bottom;

    /// <summary>Whether the sheet's columns run from the right margin to the left.</summary>
    public bool FromRight { get; }

    /// <summary>The paper's number (as pageSetup numbers it) the pages print on; its name for the scene.</summary>
    public int PaperNumber { get; }

    /// <summary>The percentage the sheet prints at.</summary>
    public int Scale { get; private set; } = 100;

    /// <summary>The pages in the order they print.</summary>
    public List<PrintPage> Pages { get; } = [];

    /// <summary>The sheet's hyperlinks, which its pages lead on by.</summary>
    public IReadOnlyList<Hyperlink> Links => links ??= Sheet.Hyperlinks;

    IReadOnlyList<Hyperlink>? links;

    /// <summary>Whether a frame is drawn around what a page prints: where gridlines or headings print.</summary>
    public bool Framed => Settings.Gridlines || Settings.Headings;

    /// <summary>What the sheet's pivot tables make of its pages; null for cells a picture shows.</summary>
    public PivotPages? Pivots { get; }

    readonly Dictionary<int, int> rows = [], columns = [];
    int lastRow;

    /// <summary>How far inside the margins the cells begin, and what the frame around them takes of a page.</summary>
    public int Inside => AsSaid ? 0 : 4;

    /// <param name="view">How the sheet is shown, where the pages are those of a window's page layout; null for the way the first window shows it, as it prints.</param>
    public SheetPrint(Worksheet sheet, bool ignorePrintAreas = false, SheetView? view = null)
        : base(sheet, view: view)
    {
        (said, saidRows, saidColumns) = Said(sheet.Workbook.Said);
        Settings = PrintSettings.Read(sheet);
        if (ignorePrintAreas)
            Settings.Areas = [];
        Pivots = new PivotPages(sheet);
        if (Settings.TitleRows == null && Settings.TitleColumns == null)
            (Settings.TitleRows, Settings.TitleColumns) = (Pivots.TitleRows, Pivots.TitleColumns);
        Metrics = new PrintMetrics(sheet.Workbook);
        FromRight = View.RightToLeft;
        PaperNumber = Settings.PaperSize > 0 ? Settings.PaperSize : Settings.PaperLeftOut ? 1 : 9;
        if (said?.Pages.GetValueOrDefault(sheet)?.Paper is var (across, down) && Settings.PaperMillimetres == null && Paper.Number(across, down) == PaperNumber)
            Settings.PaperMillimetres = (across, down);
        var (width, height) = Settings.PaperMillimetres ?? Paper.Size(PaperNumber);
        var (w, h) = (Paper.Pixels(width), Paper.Pixels(height));
        if (Settings.Landscape)
            (w, h) = (h, w);
        (PageWidth, PageHeight) = (w, h);
        (Left, Right, top, bottom) = (Paper.InchPixels(Settings.Left), Paper.InchPixels(Settings.Right), Paper.InchPixels(Settings.Top), Paper.InchPixels(Settings.Bottom));
        if (sheet.Kind == SheetKind.Chart)
        {
            // A chart sheet prints its chart on one page (see PagePainter.ChartSheet).
            Pages.Add(new PrintPage(this, 0, new Span(0, -1, false), new Span(0, -1, false)));
            return;
        }
        var ranges = Ranges();
        if (ranges.Count == 0)
        {
            Scale = Settings.FitToPage ? 100 : Settings.Scale;
            NotePages.Add(this);
            return;
        }
        lastRow = ranges.Max(r => r.LastRow);
        if (Settings.FitToPage && (Settings.FitWidth > 0 || Settings.FitHeight > 0))
            Scale = AsSaid ? Fitted(ranges) : Fit(ranges);
        else
            Scale = Settings.Scale;
        Paginate(ranges, Scale, breaks: true, Pages);
        if (AsSaid)
            Pages.RemoveAll(page => !Holds(page));
        else if (Settings.Areas.Count == 0 && Settings.TitleRows == null && Settings.TitleColumns == null)
        {
            while (Pages.Count > 1 && !Shows(Pages[^1]))
                Pages.RemoveAt(Pages.Count - 1);
        }
        NotePages.Add(this);
    }

    SheetPrint(Worksheet sheet, LiveNesting nesting)
        : base(sheet)
    {
        (said, saidRows, saidColumns) = Said(sheet.Workbook.Said);
        Settings = PrintSettings.Read(sheet);
        // The page the picture is on says how its cells print.
        (Settings.BlackAndWhite, Settings.Draft, Settings.Errors) = (nesting.BlackAndWhite, false, "displayed");
        Metrics = new PrintMetrics(sheet.Workbook);
        FromRight = sheet.View.RightToLeft;
        Nesting = nesting;
    }

    /// <summary>The printer for cells of a sheet that a picture on a page shows, in their own size; without pages.</summary>
    public static SheetPrint ForPicture(Worksheet sheet, LiveNesting nesting) => new(sheet, nesting);

    /// <summary>
    /// The boxes of the notes that print where the sheet shows them: none in a workbook that shows none. A draft leaves them out as it
    /// does the objects of the sheet, but has the pages for both (n-notes given that option).
    /// </summary>
    public IEnumerable<SheetNotes.Box> PrintedBoxes => ShownBoxes.Where(b => !AsSaid || b.Said == null);

    IEnumerable<SheetNotes.Box> ShownBoxes =>
        Settings.Notes == PrintedNotes.AsDisplayed && Sheet.Workbook.ObjectDisplay != ObjectDisplay.None && Boxes is { } boxes ? boxes.Boxes.Where(b => b is { Shown: true, Prints: true }) : [];

    /// <summary>A column's width in printer pixels at a percentage.</summary>
    int ColumnAt(int column, int scale) => saidColumns?.Size(column, scale) ?? PrintMetrics.Scaled(Column100(column), scale);

    /// <summary>A row's height in printer pixels at a percentage.</summary>
    int RowAt(int row, int scale) => saidRows?.Size(row, scale) ?? PrintMetrics.Scaled(Row100(row), scale);

    /// <summary>A column's width in printer pixels at 100 percent; none for a hidden column.</summary>
    public int Column100(int column)
    {
        if (saidColumns != null)
            return saidColumns.Size(column, 100);
        if (columns.TryGetValue(column, out var width))
            return width;
        return columns[column] = Metrics.Column(Pixels(column));
    }

    /// <summary>A row's height in printer pixels at 100 percent; none for a hidden row.</summary>
    public int Row100(int row)
    {
        if (saidRows != null)
            return saidRows.Size(row, 100);
        if (rows.TryGetValue(row, out var height))
            return height;
        var line = Sheet.Cells.Row(row);
        if (IsHidden(line))
            height = 0;
        else
            height = Metrics.Row(line != null && !double.IsNaN(line.Height) ? line.Height : Fitted(row) * 0.75);
        return rows[row] = height;
    }

    public override double Point => Paper.Point;

    public override bool BlackAndWhite => Settings.BlackAndWhite;

    /// <summary>
    /// The text a cell prints: in place of an error nothing, two dashes or the error of a value that is not available, where the
    /// sheet asks for it (PageSetup.Errors). They stand as the error would, and what lies beside it does not flow over an empty
    /// one either; formulas, charts and objects print as they are (measured with w-errors).
    /// </summary>
    public override string Text(int row, int column)
    {
        var text = AsSaid ? Sheet.Text(row, column, 100, said!.Pages.GetValueOrDefault(Sheet)?.Zeros != false) : base.Text(row, column);
        if (Settings.Errors is not ("blank" or "dash" or "NA") || text.Length == 0 || Sheet[row, column].Kind != ValueKind.Error)
            return text;
        return Settings.Errors switch
        {
            "blank" => "",
            "dash" => "--",
            _ => Sheet.Shown(CellValue.From(CellError.NotAvailable), row, column, Sheet.ShownPixels(row, column, 100), 100),
        };
    }

    public override double Percent => Scale;

    public override int LineHeight(CellFont font) => AsSaid ? Line(font) is var (above, below) ? above + below : 0 : PrintMetrics.Scaled(Line100(font), Scale);

    /// <summary>What a line of a font takes above and below its baseline where the sheet prints as its file says: no more than the font does.</summary>
    (int Above, int Below) Line(CellFont font)
    {
        var (ascent, descent, _) = Vertical(Sheet.Workbook.Styles.Face(font).Data, FontPixels(font.Size));
        return (ascent, descent);
    }

    public override (int Ascent, int Descent, int Leading) Vertical(FontData data, int pixels)
    {
        if (!AsSaid)
            return base.Vertical(data, pixels);
        var (ascent, descent) = SaidSizes.Letters(data);
        var size = exact.GetValueOrDefault(pixels, pixels);
        return ((int)Math.Round(ascent * size, MidpointRounding.AwayFromZero), (int)Math.Round(descent * size, MidpointRounding.AwayFromZero), 0);
    }

    /// <summary>The sizes of fonts whole pixels stand for, with what is beyond these.</summary>
    readonly Dictionary<int, double> exact = [];

    public override FontWidths Widths(string family, int kind, int pixels, bool bold, bool italic, int full = 0)
    {
        if (!AsSaid)
            return base.Widths(family, kind, pixels, bold, italic, full);
        var size = exact.GetValueOrDefault(pixels, pixels);
        if (!saidWidths.TryGetValue((family, kind, size, bold, italic), out var widths))
            saidWidths[(family, kind, size, bold, italic)] = widths = new(Sheet.Workbook.Faces.Font(family, kind, bold, italic).Data, size);
        return widths;
    }

    readonly Dictionary<(string Family, int Kind, double Size, bool Bold, bool Italic), SaidWidths> saidWidths = [];

    int Line100(CellFont font)
    {
        var styles = Sheet.Workbook.Styles;
        return font.Name == styles.DefaultFont.Name && font.Size == styles.DefaultFont.Size
            ? Metrics.PrinterRow : PrintMetrics.PrinterLine(styles.Faces.Font(PrintMetrics.FamilyOf(font, styles), 0, font.Bold, font.Italic).Data, PrintMetrics.PrinterSize(font.Size));
    }

    /// <summary>
    /// What a line has below its baseline is, inside its cell, what a font of the size it prints in leaves of the line, and
    /// at the bottom of the cell what a font at 100 percent leaves of it, scaled as <see cref="RowGap"/> is (scales).
    /// </summary>
    public override (int Height, int Below, int Last) LineOf(IEnumerable<CellFont> fonts)
    {
        var (above, below, last) = (0, 0, 0);
        if (AsSaid)
        {
            foreach (var font in fonts)
            {
                var (ascent, descent) = Line(font);
                // Letters a third of the size lower, 58 percent as large, take what they reach below the others (measured with LibreOffice).
                if (font.VerticalAlign == FontVerticalAlign.Subscript)
                    descent = Math.Max(descent, (int)Math.Round(0.33 * FontPixels(font.Size), MidpointRounding.AwayFromZero) + Line(font with { Size = 0.58 * font.Size }).Below);
                (above, below) = (Math.Max(above, ascent), Math.Max(below, descent));
            }
            return (above + below, below, below + RoomBelow);
        }
        foreach (var font in fonts)
        {
            var data = Sheet.Workbook.Styles.Face(font).Data;
            var (height, line) = (LineHeight(font), Line100(font));
            var gap = Gap(data, font, FontPixels(font.Size), height);
            (above, below) = (Math.Max(above, height - gap), Math.Max(below, gap));
            last = Math.Max(last, PrintMetrics.ScaledBaseline(Gap(data, font, PrintMetrics.PrinterSize(font.Size), line) - 1 + Lowered(font), Scale));
        }
        return (above + below, below, last);
    }

    /// <summary>
    /// How much further a line reaches below its baseline for lowered letters: by the fifth of the size they stand lower, and a
    /// pixel (c-rich's H2O); a cell all of whose letters are lowered has the baseline of its row (c-fonts).
    /// </summary>
    static int Lowered(CellFont font) =>
        font.VerticalAlign == FontVerticalAlign.Subscript ? (int)Math.Round(PrintMetrics.PrinterSize(font.Size) / 5.0, MidpointRounding.AwayFromZero) + 1 : 0;

    /// <summary>
    /// The characters of stacked texts are as far apart as a font of the size they print in has its lines at 100 percent,
    /// and as far above the cell's bottom: Arial of 10 points at 70 percent 76 pixels, not 72 (r-stacked).
    /// </summary>
    public override (int Height, int Below, int Last) StackedLine(CellFont font)
    {
        if (AsSaid)
            return LineOf([font]);
        var data = Sheet.Workbook.Styles.Face(font).Data;
        var pixels = FontPixels(font.Size);
        var line = Scale == 100 ? Line100(font) : PrintMetrics.PrinterLine(data, pixels);
        var gap = Gap(data, font, pixels, line);
        return (line, gap, gap - 1);
    }

    /// <summary>What a line of so many pixels has below the baseline of a font.</summary>
    int Gap(FontData data, CellFont font, int pixels, int line)
    {
        var (ascent, _, leading) = Vertical(data, pixels);
        return line - ascent - leading - 3 + Accounting(font, pixels);
    }

    readonly List<CellFont> lowered = [];

    public override int RowGap(int row)
    {
        if (AsSaid)
            return LineOf([Sheet.Workbook.Styles.DefaultFont]).Last;
        lowered.Clear();
        var gap = Metrics.Baseline(Below(row, lowered));
        foreach (var font in lowered)
        {
            var data = Sheet.Workbook.Styles.Face(font).Data;
            gap = Math.Max(gap, Gap(data, font, PrintMetrics.PrinterSize(font.Size), Line100(font)) + Lowered(font));
        }
        return PrintMetrics.ScaledBaseline(gap, Scale);
    }

    public override int ColumnWidth(int column) => ColumnAt(column, Scale);

    public override int RowHeight(int row) => RowAt(row, Scale);

    (int Scale, LineSums Columns, LineSums Rows)? sums;

    (int Scale, LineSums Columns, LineSums Rows) Sums => sums is { } known && known.Scale == Scale ? known : (sums = (Scale, new(ColumnWidth), new(RowHeight))).Value;

    public override int ColumnsWide(int from, int to) => Sums.Columns.Between(from, to);

    public override int RowsHigh(int from, int to) => Sums.Rows.Between(from, to);

    HeaderPictures? pictures;

    /// <summary>The pictures of the sheet's headers and footers.</summary>
    public HeaderPictures Pictures => pictures ??= HeaderPictures.Read(Sheet, Settings.HeaderFooterPictures, Settings.BlackAndWhite);

    /// <summary>The size in printer pixels of the default font at the sheet's scale.</summary>
    public override int FontPixels(double points)
    {
        if (!AsSaid)
            return PrintMetrics.Scaled(PrintMetrics.PrinterSize(points), Scale);
        var size = points * Paper.Dpi / 72 * Scale / 100;
        var pixels = Math.Max(1, (int)Math.Round(size, MidpointRounding.AwayFromZero));
        exact.TryAdd(pixels, size);
        return pixels;
    }

    /// <summary>The widest digit of the default font at the scale, in printer pixels.</summary>
    public int Digit => DigitAt(Scale);

    /// <summary>At every scale turned texts are moved by as much as at 100 percent: 63 pixels a step for Calibri of 11 points (r-turned at 70 percent).</summary>
    public override int TurnedIndentStep
    {
        get
        {
            if (AsSaid)
                return IndentStep;
            var font = Sheet.Workbook.Styles.DefaultFont;
            return 3 * Widths(FontName, font.Family, PrintMetrics.PrinterSize(font.Size), false, false).Width(' ');
        }
    }

    int DigitAt(int scale)
    {
        var font = Sheet.Workbook.Styles.DefaultFont;
        return Math.Max(1, Widths(FontName, font.Family, PrintMetrics.Scaled(PrintMetrics.PrinterSize(font.Size), scale), font.Bold, font.Italic).DigitWidth);
    }

    /// <summary>A step of an indent is 10 points in a file of OpenDocument, whose own indents are part of the room around the text.</summary>
    public override int IndentStep => AsSaid ? around.Known ? 0 : OfPoints(10) : base.IndentStep;

    /// <summary>The room at both sides of a cell's text: 4 pixels and a quarter of the default font's widest digit, rounded up.</summary>
    public int Padding => AsSaid ? OfPoints((around.Room.Left + around.Room.Right) / 2) : 4 + (Digit + 3) / 4;

    /// <summary>The same at 100 percent for a cell of a font.</summary>
    int PaddingOf(FontWidths widths) => AsSaid ? (int)Math.Round(SaidSizes.Margin * Paper.Dpi / 72) : 4 + (widths.DigitWidth + 3) / 4;

    /// <summary>The headings' column of row numbers at a scale: three digits or as many as the last row has, and the room at both sides.</summary>
    int HeadingWidthAt(int scale)
    {
        if (!Settings.Headings)
            return 0;
        // A centimeter wide, and as high as a row usually is.
        if (AsSaid)
            return (int)Math.Round(SaidLines.Hundredths(28.35, scale) * Paper.Dpi / 2540);
        var digit = DigitAt(scale);
        var digits = Math.Max(3, (lastRow + 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
        return digits * digit + 2 * (4 + (digit + 3) / 4);
    }

    /// <summary>The headings' row of column letters at a scale: a line of the default font in the size it prints in (c-linescale).</summary>
    int HeadingHeightAt(int scale)
    {
        if (!Settings.Headings)
            return 0;
        if (AsSaid)
            return (int)Math.Round(SaidLines.Hundredths(12.8, scale) * Paper.Dpi / 2540);
        var font = Sheet.Workbook.Styles.DefaultFont;
        return PrintMetrics.PrinterLine(Sheet.Workbook.Faces.Font(FontName, font.Family, font.Bold, font.Italic).Data, PrintMetrics.Scaled(PrintMetrics.PrinterSize(font.Size), scale));
    }

    public int HeadingWidth => HeadingWidthAt(Scale);

    public int HeadingHeight => HeadingHeightAt(Scale);

    /// <summary>
    /// What prints: the print area's rectangles, else the rectangle from A1 to the last row and column that hold something
    /// or show a fill or a border; none for a sheet without such cells.
    /// </summary>
    List<RangeRef> Ranges()
    {
        if (Settings.Areas.Count > 0)
            return Settings.Areas;
        return WithDrawings((AsSaid ? Held() : Printed(Sheet)) is { } cells ? Overflowed(cells) : null) is { } range ? [range] : [];
    }

    /// <summary>
    /// A printed range widened by the objects that print with the sheet, the boxes of notes among them, and by its
    /// sparklines: Excel prints from A1 to the cell each object's last corner lies in, also where that corner lies on the
    /// cell's edge, and to each cell with a sparkline, also on a sheet with nothing else (d-extent, d-sparks, n-notes).
    /// </summary>
    RangeRef? WithDrawings(RangeRef? range)
    {
        foreach (var anchor in Placed)
        {
            var under = Under(anchor);
            var reach = new RangeRef(0, 0, under.LastRow, under.LastColumn);
            range = range is { } cells ? cells.Union(reach) : reach;
        }
        foreach (var (row, column) in Sparklines?.Cells ?? [])
        {
            var reach = new RangeRef(0, 0, row, column);
            range = range is { } cells ? cells.Union(reach) : reach;
        }
        return range;
    }

    /// <summary>
    /// The printed range with the columns behind it that its rows' last texts are wide enough for: Excel prints them too
    /// (c-overflow's H12 flows onto a second page), also where the text flows the other way, as from right to left or a
    /// Hebrew one does (r-last).
    /// </summary>
    RangeRef Overflowed(RangeRef range)
    {
        var last = range.LastColumn;
        for (var r = range.Row; r <= range.LastRow && r < Sheet.Cells.RowCount; r++)
            last = Math.Max(last, Reach(r));
        return new RangeRef(range.Row, range.Column, range.LastRow, last);
    }

    /// <summary>The last column the last text of a row flows into, or the last one before a column; -1 where the row's last value is none that flows.</summary>
    int Reach(int r, int before = Grid.Columns)
    {
        if (Sheet.Cells.Row(r) is not { Count: > 0 } row)
            return -1;
        var k = row.Count - 1;
        while (k >= 0 && (row.Cells[k].Kind == ValueKind.Empty || row.Cells[k].Column >= before))
            k--;
        if (k < 0)
            return -1;
        var styles = Sheet.Workbook.Styles;
        var column = row.Cells[k].Column;
        var format = Style(r, column);
        var alignment = format.Alignment;
        if (row.Cells[k].Kind != ValueKind.Text)
            return -1;
        if (alignment.TextRotation is > 0 and < 180 and not 90)
            return Slanted(r, column, format);
        if (alignment.WrapText || alignment.ShrinkToFit && !AsSaid || alignment.TextRotation != 0
            || alignment.Horizontal is not (HorizontalAlignment.General or HorizontalAlignment.Left or HorizontalAlignment.Center)
            || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed
            || Sheet.MergedRanges.Any(m => m.Contains(r, column)))
            return -1;
        var font = format.Font;
        var widths = Widths(PrintMetrics.FamilyOf(font, styles), font.Family, PrintMetrics.PrinterSize(font.Size), font.Bold, font.Italic);
        var text = Sheet.Text(r, column, 100);
        double Of(string line) => widths is SaidWidths exact && MissingGlyphs.None(line) ? exact.Exact(line) * font.Size * Paper.Dpi / 72 / exact.Size : WidthOf(line, font, widths);
        var width = (BreaksLines(Sheet.Workbook, alignment, text) ? text.Split('\n').Max(line => TextLines.Width(line, Of, SaidSizes.Stops * Paper.Dpi / 72)) : Of(text)) + widths.Lean;
        var edge = Column100(column);
        if (AsSaid)
            return Flows(width, font.Size, said!.RoomAt(Sheet, r, column).Room, column, alignment.Horizontal == HorizontalAlignment.Center);
        var padding = PaddingOf(widths);
        var end = alignment.Horizontal == HorizontalAlignment.Center ? (edge - width) / 2 + 4 + width : padding + width;
        var c = column;
        while (end > edge - padding && c + 1 < Grid.Columns)
        {
            c++;
            edge += Column100(c);
        }
        return c;
    }

    /// <summary>The objects that take their place on the pages.</summary>
    IEnumerable<SheetDrawings.Anchor> Placed => (Drawings?.Anchors ?? []).Concat(Drawings?.Unseen ?? []).Concat(PrintedBoxes.Select(b => b.Anchor)).Concat(SaidNotes).Concat(Marked);

    /// <summary>Whether a page shows anything of the sheet: a cell that holds or shows something, a text that flows into it, an object, a sparkline.</summary>
    bool Shows(PrintPage page)
    {
        var range = new RangeRef(page.Rows.First, page.Columns.First, page.Rows.Last, page.Columns.Last);
        if (Placed.Any(a => range.Intersects(AsSaid ? new RangeRef(a.Row, a.Column, a.ToRow, a.ToColumn) : Under(a)))
            || (Sparklines?.Cells ?? []).Any(c => range.Contains(c.Row, c.Column)) || Sheet.MergedRanges.Any(m => range.Intersects(m)))
            return true;
        var styles = Sheet.Workbook.Styles;
        for (var r = range.Row; r <= range.LastRow && r < Sheet.Cells.RowCount; r++)
        {
            if (Sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            for (var i = row.Count - 1; i >= 0 && row.Cells[i].Column >= range.Column; i--)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Column <= range.LastColumn && (cell.Kind != ValueKind.Empty || cell.HasFormula || Shows(styles.CellFormat(cell.Style))))
                    return true;
            }
            if (Reach(r) >= range.Column)
                return true;
        }
        return false;
    }

    /// <summary>
    /// The last column a slanted text lies over: its own, or one beside it that it reaches (r-turned, where the lines of a
    /// text turned by 60 degrees need a page more); from right to left it is cut at its cell.
    /// </summary>
    int Slanted(int row, int column, CellFormat format)
    {
        var (font, alignment) = (format.Font, format.Alignment);
        if (FromRight || alignment.Horizontal == HorizontalAlignment.Fill || Row100(row) == 0 || Sheet.MergedRanges.Any(m => m.Contains(row, column)))
            return column;
        var widths = Widths(PrintMetrics.FamilyOf(font, Sheet.Workbook.Styles), font.Family, PrintMetrics.PrinterSize(font.Size), font.Bold, font.Italic);
        var wraps = alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed
            || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed;
        var edge = Column100(column);
        if (AsSaid)
        {
            // A text that goes with the edge of its cell it leans away from to the right has the next column printed, however short it is,
            // unless it wraps or is aligned to the right (measured with LibreOffice).
            var room = said!.RoomAt(Sheet, row, column).Room;
            if (wraps || alignment.Horizontal == HorizontalAlignment.Right || room.Edge != (alignment.Degrees > 0 ? SaidEdge.Bottom : SaidEdge.Top))
                return column;
            var (_, x, _, wide, _) = SheetPainter.TurnedBox([new TextSpan(Sheet.Text(row, column, 100), widths, widths.Lean)], Line100(font), alignment, room,
                Paper.Dpi / 72.0, false, false, edge, Row100(row));
            do
                edge += Column100(++column);
            while (x + wide > edge && column + 1 < Grid.Columns);
            return column;
        }
        var end = SheetPainter.SlantedEnd(new TextSpan(Sheet.Text(row, column, 100), widths, widths.Lean), alignment, wraps, Edged(row, column, format), Line100(font), edge, Row100(row), PaddingOf(widths), TurnedIndentStep);
        while (end > edge && column + 1 < Grid.Columns)
            edge += Column100(++column);
        return column;
    }

    /// <summary>Whether a cell has a line at one of its edges, its own or that of the cell beside it.</summary>
    bool Edged(int row, int column, CellFormat format)
    {
        static bool Is(BorderEdge? line) => line is { Style: not BorderStyle.None };
        var border = format.Border;
        return Is(border.Left) || Is(border.Right) || Is(border.Top) || Is(border.Bottom)
            || column > 0 && Is(Style(row, column - 1).Border.Right) || column + 1 < Grid.Columns && Is(Style(row, column + 1).Border.Left)
            || row > 0 && Is(Style(row - 1, column).Border.Bottom) || row + 1 < Grid.Rows && Is(Style(row + 1, column).Border.Top);
    }

    /// <summary>The printer pixels the characters of a text take at 100 percent, those its font lacks in the fonts that have them.</summary>
    int WidthOf(string text, CellFont font, FontWidths widths)
    {
        if (MissingGlyphs.None(text))
            return widths.Width(text);
        var pixels = PrintMetrics.PrinterSize(font.Size);
        var data = Sheet.Workbook.Styles.Face(font).Data;
        var pieces = MissingGlyphs.Pieces(text, data, font.Bold, font.Italic, Sheet.Workbook.Faces) ?? [(0, text.Length, null)];
        return pieces.Sum(piece =>
        {
            var part = text.Substring(piece.Start, piece.Length);
            var (own, face) = piece.Family is { } family
                ? (Widths(family, font.Family, pixels, font.Bold, font.Italic), Sheet.Workbook.Faces.Font(family, font.Family, font.Bold, font.Italic).Data) : (widths, data);
            return ShapedWidths.Of(part, face, own, pixels)?.Sum() ?? own.Width(part);
        });
    }

    /// <summary>The rectangle from A1 to the last row and column that print something: a value, a fill or a border; merged cells count whole, wherever they are and whether they hold something or not (measured).</summary>
    internal static RangeRef? Printed(Worksheet sheet)
    {
        sheet.Load();
        var styles = sheet.Workbook.Styles;
        var shows = new Dictionary<int, bool>();
        int bottom = -1, right = -1;
        var cells = sheet.Cells;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Kind == ValueKind.Empty && !cell.HasFormula)
                {
                    if (!shows.TryGetValue(cell.Style, out var visible))
                        shows[cell.Style] = visible = Shows(styles.CellFormat(cell.Style));
                    if (!visible)
                        continue;
                }
                bottom = Math.Max(bottom, r);
                right = Math.Max(right, cell.Column);
            }
        }
        if (bottom < 0)
            return null;
        // Measured: a sheet prints from its first cell, A1, whatever it holds there (p-offset, p-nogrid-offset).
        var range = new RangeRef(0, 0, bottom, right);
        foreach (var merged in sheet.MergedRanges)
        {
            // Of cells merged down to the sheet's last row or right to its last column only what they hold counts; where they are whole columns these do too,
            // with their first row (measured with Excel 16).
            var (down, across) = (merged.LastRow == Grid.Rows - 1, merged.LastColumn == Grid.Columns - 1);
            if (!down && !across)
                range = range.Union(merged);
            else if (merged.Row == 0 && down && !across)
                range = range.Union(merged with { LastRow = 0 });
        }
        return range;
    }

    /// <summary>Whether an empty cell of a format prints something: a fill or a border.</summary>
    static bool Shows(CellFormat format)
    {
        var fill = format.Fill;
        if (fill.Gradient != null || fill.Pattern != FillPattern.None)
            return true;
        var border = format.Border;
        return border.Left.Style != BorderStyle.None || border.Right.Style != BorderStyle.None || border.Top.Style != BorderStyle.None
               || border.Bottom.Style != BorderStyle.None || (border.DiagonalUp || border.DiagonalDown) && border.Diagonal.Style != BorderStyle.None;
    }

    /// <summary>The largest whole percentage, 10 at the least, at which the sheet takes no more pages across and down than it is fitted to.</summary>
    int Fit(List<RangeRef> ranges)
    {
        for (var scale = 100; scale > 10; scale--)
        {
            var pages = new List<PrintPage>();
            Paginate(ranges, scale, breaks: false, pages);
            var fits = true;
            foreach (var group in pages.GroupBy(p => p.Area))
            {
                var across = group.Select(p => p.Columns).Distinct().Count();
                var down = group.Select(p => p.Rows).Distinct().Count();
                fits &= (Settings.FitWidth == 0 || across <= Settings.FitWidth) && (Settings.FitHeight == 0 || down <= Settings.FitHeight);
            }
            if (fits)
                return scale;
        }
        return 10;
    }

    /// <summary>The breaks set by hand that count: fitted to so many pages down, a sheet goes on over those of its rows, and over those of its columns fitted to so many across.</summary>
    public List<int> ByHand(bool rows) => Settings.FitToPage && (rows ? Settings.FitHeight : Settings.FitWidth) > 0 ? [] : rows ? Settings.RowBreaks : Settings.ColumnBreaks;

    /// <summary>The rows or columns that begin a page whatever room the one before has.</summary>
    List<int> Breaks(bool rows) => rows && Pivots is { Breaks.Count: > 0 } pivots ? [.. ByHand(rows).Union(pivots.Breaks).Order()] : ByHand(rows);

    /// <summary>What rows, or columns, count for where pages end at a scale, and how much of it a page has room for.</summary>
    (Func<int, int> Size, int Room) Measures(bool rows, int scale) =>
        AsSaid ? ((rows ? saidRows : saidColumns)!.Twips, SaidRoomFor(rows, scale))
        : rows ? (r => RowAt(r, scale), PageHeight - TopAt(scale) - BottomAt(scale) - 2 * Inside - HeadingHeightAt(scale))
        : (c => ColumnAt(c, scale), PageWidth - Left - Right - 2 * Inside - HeadingWidthAt(scale));

    void Paginate(List<RangeRef> ranges, int scale, bool breaks, List<PrintPage> pages)
    {
        List<int> rowBreaks = breaks ? Breaks(rows: true) : [], columnBreaks = breaks ? Breaks(rows: false) : [];
        var (height, tall) = Measures(rows: true, scale);
        var (width, wide) = Measures(rows: false, scale);
        for (var area = 0; area < ranges.Count; area++)
        {
            var range = ranges[area];
            // A print area of whole columns prints the rows the sheet has.
            var rowSpan = (range.Row, range.IsWholeColumns ? Math.Min(range.LastRow, Last(rows: true)) : range.LastRow);
            var columnSpan = (range.Column, range.IsWholeRows ? Math.Min(range.LastColumn, Last(rows: false)) : range.LastColumn);
            if (rowSpan.Item2 < rowSpan.Item1 || columnSpan.Item2 < columnSpan.Item1)
                continue;
            var down = Split(rowSpan, height, tall, rowBreaks, Settings.TitleRows);
            var across = Split(columnSpan, width, wide, columnBreaks, Settings.TitleColumns);
            if (Settings.OverThenDown)
            {
                foreach (var rowsOfPage in down)
                foreach (var columnsOfPage in across)
                    pages.Add(new PrintPage(this, area, rowsOfPage, columnsOfPage));
            }
            else
            {
                foreach (var columnsOfPage in across)
                foreach (var rowsOfPage in down)
                    pages.Add(new PrintPage(this, area, rowsOfPage, columnsOfPage));
            }
        }
    }

    /// <summary>The last row or column of the sheet that prints something, for a print area of whole columns or rows.</summary>
    int Last(bool rows)
    {
        var printed = WithDrawings(AsSaid ? Held() : Printed(Sheet));
        return printed == null ? -1 : rows ? printed.Value.LastRow : printed.Value.LastColumn;
    }

    /// <summary>
    /// Rows or columns broken into pages: each page takes those that fit into the room, at least one, and ends before a
    /// break set by hand; the titles take room from every page that does not begin among them.
    /// </summary>
    static List<Span> Split((int First, int Last) span, Func<int, int> size, int room, List<int> breaks, (int First, int Last)? titles) => [.. Cut(span, size, room, breaks, titles)];

    static IEnumerable<Span> Cut((int First, int Last) span, Func<int, int> size, int room, List<int> breaks, (int First, int Last)? titles)
    {
        var titleSize = 0;
        if (titles is { } t)
        {
            for (var i = t.First; i <= t.Last; i++)
                titleSize += size(i);
        }
        var breakAt = 0;
        var position = span.First;
        while (position <= span.Last)
        {
            var start = position;
            var withTitles = titles is { } own && start > own.Last;
            var free = room - (withTitles ? titleSize : 0);
            var used = 0;
            while (breakAt < breaks.Count && breaks[breakAt] <= start)
                breakAt++;
            var next = breakAt < breaks.Count ? breaks[breakAt] : int.MaxValue;
            while (position <= span.Last && position < next)
            {
                var extent = size(position);
                if (position > start && used + extent > free)
                    break;
                used += extent;
                position++;
            }
            yield return new Span(start, position - 1, withTitles);
            if (position == start)
                position++;
        }
    }

    /// <summary>The largest whole percentage up to the sheet's own at which rows (or columns) fit on one page, with the titles it repeats; 10 at the least.</summary>
    public int ScaleFor(bool rows, int first, int last)
    {
        for (var scale = Scale; scale > 10; scale--)
        {
            var (size, room) = Measures(rows, scale);
            if ((rows ? Settings.TitleRows : Settings.TitleColumns) is { } titles && first > titles.Last)
            {
                for (var line = titles.First; line <= titles.Last; line++)
                    room -= size(line);
            }
            for (var line = first; line <= last && room >= 0; line++)
                room -= size(line);
            if (room >= 0)
                return scale;
        }
        return 10;
    }

    /// <summary>The rows (or columns) of page after page from the sheet's first to its last one, as the page layout shows them: whatever it prints.</summary>
    public IEnumerable<Span> Strips(bool rows) => Measures(rows, Scale) is var (size, room) && rows
        ? Cut((0, Grid.Rows - 1), size, room, Breaks(rows), Settings.TitleRows)
        : Cut((0, Grid.Columns - 1), size, room, Breaks(rows), Settings.TitleColumns);

    /// <summary>The last row and column that would print without a print area; -1 for a sheet without any.</summary>
    public (int Row, int Column) LastUsed => WithDrawings((AsSaid ? Held() : Printed(Sheet)) is { } cells ? Overflowed(cells) : null) is { } used ? (used.LastRow, used.LastColumn) : (-1, -1);
}

/// <summary>A run of rows or of columns on a page, from First to Last; with the print titles before it where it has them.</summary>
readonly record struct Span(int First, int Last, bool Titles);

/// <summary>A page of a sheet: the rows and columns it prints.</summary>
sealed class PrintPage(SheetPrint sheet, int area, Span rows, Span columns)
{
    public SheetPrint Sheet { get; } = sheet;

    /// <summary>The print area the page belongs to.</summary>
    public int Area { get; } = area;

    public Span Rows { get; } = rows;

    public Span Columns { get; } = columns;

    /// <summary>The lines of notes a page after the sheet's cells prints; null for a page of cells.</summary>
    public List<NotePages.Line>? Notes { get; init; }

    /// <summary>The page's number among its sheet's pages, from 1; and the number it prints (&amp;P).</summary>
    public int Index { get; set; }

    public int Number { get; set; }

    /// <summary>The rows the page prints, the title rows first where it has them.</summary>
    public IEnumerable<int> RowList()
    {
        if (Rows.Titles && Sheet.Settings.TitleRows is { } titles)
        {
            for (var r = titles.First; r <= titles.Last; r++)
                yield return r;
        }
        for (var r = Rows.First; r <= Rows.Last; r++)
            yield return r;
    }

    public IEnumerable<int> ColumnList()
    {
        if (Columns.Titles && Sheet.Settings.TitleColumns is { } titles)
        {
            for (var c = titles.First; c <= titles.Last; c++)
                yield return c;
        }
        for (var c = Columns.First; c <= Columns.Last; c++)
            yield return c;
    }
}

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
/// sheet prints at the largest whole percentage at which it takes no more pages than asked, breaks by hand ignored.</item>
/// <item>Pages are numbered down, then over, unless the sheet says over, then down. Those at the end that show nothing are
/// left out, others are not; a part of merged cells counts, also of empty ones far from all others.</item>
/// </list>
/// </summary>
sealed class SheetPrint : SheetDevice
{
    public PrintSettings Settings { get; }
    public PrintMetrics Metrics { get; }

    /// <summary>The page's size and its margins in printer pixels.</summary>
    public int PageWidth { get; }
    public int PageHeight { get; }
    public int Left { get; }
    public int Right { get; }
    public int Top { get; }
    public int Bottom { get; }

    /// <summary>The paper's number (as pageSetup numbers it) the pages print on; its name for the scene.</summary>
    public int PaperNumber { get; }

    /// <summary>The percentage the sheet prints at.</summary>
    public int Scale { get; private set; } = 100;

    /// <summary>The pages in the order they print.</summary>
    public List<PrintPage> Pages { get; } = [];

    /// <summary>Whether a frame is drawn around what a page prints: where gridlines or headings print.</summary>
    public bool Framed => Settings.Gridlines || Settings.Headings;

    readonly Dictionary<int, int> rows = [], columns = [];
    int lastRow;

    public SheetPrint(Worksheet sheet, bool ignorePrintAreas = false)
        : base(sheet)
    {
        Settings = PrintSettings.Read(sheet);
        if (ignorePrintAreas)
            Settings.Areas = [];
        Metrics = new PrintMetrics(sheet.Workbook);
        PaperNumber = Settings.PaperSize > 0 ? Settings.PaperSize : 9;
        var (width, height) = Settings.PaperMillimetres ?? Paper.Size(PaperNumber);
        var (w, h) = (Paper.Pixels(width), Paper.Pixels(height));
        if (Settings.Landscape)
            (w, h) = (h, w);
        (PageWidth, PageHeight) = (w, h);
        (Left, Right, Top, Bottom) = (Paper.InchPixels(Settings.Left), Paper.InchPixels(Settings.Right), Paper.InchPixels(Settings.Top), Paper.InchPixels(Settings.Bottom));
        if (sheet.Kind == SheetKind.Chart)
        {
            // A chart sheet prints its chart on one page (see PagePainter.ChartSheet).
            Pages.Add(new PrintPage(this, 0, new Span(0, -1, false), new Span(0, -1, false)));
            return;
        }
        var ranges = Ranges();
        if (ranges.Count == 0)
            return;
        lastRow = ranges.Max(r => r.LastRow);
        if (Settings.FitToPage && (Settings.FitWidth > 0 || Settings.FitHeight > 0))
            Scale = Fit(ranges);
        else
            Scale = Settings.Scale;
        Paginate(ranges, Scale, manualBreaks: !Settings.FitToPage, Pages);
        // Measured for what a sheet without a print area prints.
        while (Settings.Areas.Count == 0 && !Framed && Pages.Count > 1 && !Shows(Pages[^1]))
            Pages.RemoveAt(Pages.Count - 1);
    }

    /// <summary>Whether a page shows something: a value, a fill, a border, a text that flows onto it, a part of merged cells, an object or a sparkline.</summary>
    bool Shows(PrintPage page)
    {
        var range = new RangeRef(page.Rows.First, page.Columns.First, page.Rows.Last, page.Columns.Last);
        if (page.Rows.Titles || page.Columns.Titles || flows.Exists(f => f.Intersects(range)) || Sheet.MergedRanges.Any(m => m.Intersects(range))
            || Drawings?.Anchors.Exists(a => new RangeRef(a.Row, a.Column, Math.Max(a.Row, a.ToRow), Math.Max(a.Column, a.ToColumn)).Intersects(range)) == true
            || Sparklines?.Cells.Any(c => range.Contains(c.Row, c.Column)) == true)
            return true;
        for (var r = range.Row; r <= range.LastRow && r < Sheet.Cells.RowCount; r++)
        {
            if (Sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var k = row.Find(range.Column);
            for (k = k < 0 ? ~k : k; k < row.Count && row.Cells[k].Column <= range.LastColumn; k++)
            {
                if (row.Cells[k].Kind != ValueKind.Empty || Shows(Sheet.Workbook.Styles.CellFormat(row.Cells[k].Style)))
                    return true;
            }
        }
        return false;
    }

    /// <summary>The cells the rows' last texts flow over (see <see cref="Overflowed"/>).</summary>
    readonly List<RangeRef> flows = [];

    /// <summary>A column's width in printer pixels at 100 percent; none for a hidden column.</summary>
    public int Column100(int column)
    {
        if (columns.TryGetValue(column, out var width))
            return width;
        return columns[column] = Metrics.Column(Pixels(column));
    }

    /// <summary>A row's height in printer pixels at 100 percent; none for a hidden row.</summary>
    public int Row100(int row)
    {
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

    public override double Percent => Scale;

    public override int LineHeight(CellFont font)
    {
        var styles = Sheet.Workbook.Styles;
        return PrintMetrics.Scaled(font.Name == styles.DefaultFont.Name && font.Size == styles.DefaultFont.Size
            ? Metrics.PrinterRow : PrintMetrics.RowOf(PrintMetrics.FamilyOf(font, styles), font.Size, font.Bold, font.Italic), Scale);
    }

    public override int ColumnWidth(int column) => PrintMetrics.Scaled(Column100(column), Scale);

    public override int RowHeight(int row) => PrintMetrics.Scaled(Row100(row), Scale);

    HeaderPictures? pictures;

    /// <summary>The pictures of the sheet's headers and footers.</summary>
    public HeaderPictures Pictures => pictures ??= HeaderPictures.Read(Sheet, Settings.HeaderFooterPictures);

    /// <summary>The size in printer pixels of the default font at the sheet's scale.</summary>
    public override int FontPixels(double points) => PrintMetrics.Scaled(PrintMetrics.PrinterSize(points), Scale);

    /// <summary>The widest digit of the default font at the scale, in printer pixels.</summary>
    public int Digit => DigitAt(Scale);

    int DigitAt(int scale)
    {
        var font = Sheet.Workbook.Styles.DefaultFont;
        return Math.Max(1, Widths(FontName, font.Family, PrintMetrics.Scaled(PrintMetrics.PrinterSize(font.Size), scale), font.Bold, font.Italic).DigitWidth);
    }

    /// <summary>The room at both sides of a cell's text: 4 pixels and a quarter of the default font's widest digit, rounded up.</summary>
    public int Padding => 4 + (Digit + 3) / 4;

    /// <summary>The headings' column of row numbers at a scale: three digits or as many as the last row has, and the room at both sides.</summary>
    int HeadingWidthAt(int scale)
    {
        if (!Settings.Headings)
            return 0;
        var digit = DigitAt(scale);
        var digits = Math.Max(3, (lastRow + 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
        return digits * digit + 2 * (4 + (digit + 3) / 4);
    }

    /// <summary>The headings' row of column letters at a scale: a line of the default font in the size it prints in (c-linescale).</summary>
    int HeadingHeightAt(int scale)
    {
        if (!Settings.Headings)
            return 0;
        var font = Sheet.Workbook.Styles.DefaultFont;
        return PrintMetrics.PrinterLine(PrintMetrics.Font(FontName, font.Family, font.Bold, font.Italic).Data, PrintMetrics.Scaled(PrintMetrics.PrinterSize(font.Size), scale));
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
        return WithDrawings(Printed(Sheet) is { } cells ? Overflowed(cells) : null) is { } range ? [range] : [];
    }

    /// <summary>
    /// A printed range widened by the objects that print with the sheet and by its sparklines: Excel prints from A1 to
    /// the cell each object's last corner lies in, also where that corner lies on the cell's edge, and to each cell with
    /// a sparkline, also on a sheet with nothing else (d-extent, d-sparks).
    /// </summary>
    RangeRef? WithDrawings(RangeRef? range)
    {
        foreach (var anchor in Drawings?.Anchors ?? [])
        {
            var reach = new RangeRef(0, 0, anchor.ToRow, anchor.ToColumn);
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
    /// The printed range with the columns right of it that its rows' last texts flow into: Excel prints them too
    /// (c-overflow's H12 flows onto a second page).
    /// </summary>
    RangeRef Overflowed(RangeRef range)
    {
        var styles = Sheet.Workbook.Styles;
        var last = range.LastColumn;
        var cells = Sheet.Cells;
        for (var r = range.Row; r <= range.LastRow && r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            var k = row.Count - 1;
            while (k >= 0 && row.Cells[k].Kind == ValueKind.Empty)
                k--;
            if (k < 0 || row.Cells[k].Kind != ValueKind.Text)
                continue;
            var column = row.Cells[k].Column;
            var format = Style(r, column);
            var alignment = format.Alignment;
            if (alignment.WrapText || alignment.ShrinkToFit || alignment.TextRotation != 0
                || alignment.Horizontal is not (HorizontalAlignment.General or HorizontalAlignment.Left or HorizontalAlignment.Center)
                || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed
                || Sheet.MergedRanges.Any(m => m.Contains(r, column)))
                continue;
            var font = format.Font;
            var widths = Widths(PrintMetrics.FamilyOf(font, styles), font.Family, PrintMetrics.PrinterSize(font.Size), font.Bold, font.Italic);
            var width = widths.Width(Sheet.Text(r, column, 100)) + widths.Lean;
            var padding = 4 + (widths.DigitWidth + 3) / 4;
            var edge = Column100(column);
            var end = alignment.Horizontal == HorizontalAlignment.Center ? (edge - width) / 2 + 4 + width : padding + width;
            var c = column;
            while (end > edge - padding && c + 1 < Grid.Columns)
            {
                c++;
                edge += Column100(c);
            }
            if (c > column)
                flows.Add(new RangeRef(r, column, r, c));
            last = Math.Max(last, c);
        }
        return new RangeRef(range.Row, range.Column, range.LastRow, last);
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
                if (cell.Kind == ValueKind.Empty)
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
            range = range.Union(merged);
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
            Paginate(ranges, scale, manualBreaks: false, pages);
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

    void Paginate(List<RangeRef> ranges, int scale, bool manualBreaks, List<PrintPage> pages)
    {
        var width = PageWidth - Left - Right - 8 - HeadingWidthAt(scale);
        var height = PageHeight - Top - Bottom - 8 - HeadingHeightAt(scale);
        for (var area = 0; area < ranges.Count; area++)
        {
            var range = ranges[area];
            // A print area of whole columns prints the rows the sheet has.
            var rowSpan = (range.Row, range.IsWholeColumns ? Math.Min(range.LastRow, Last(rows: true)) : range.LastRow);
            var columnSpan = (range.Column, range.IsWholeRows ? Math.Min(range.LastColumn, Last(rows: false)) : range.LastColumn);
            if (rowSpan.Item2 < rowSpan.Item1 || columnSpan.Item2 < columnSpan.Item1)
                continue;
            var down = Split(rowSpan, r => PrintMetrics.Scaled(Row100(r), scale), height, manualBreaks ? Settings.RowBreaks : [], Settings.TitleRows);
            var across = Split(columnSpan, c => PrintMetrics.Scaled(Column100(c), scale), width, manualBreaks ? Settings.ColumnBreaks : [], Settings.TitleColumns);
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
        var printed = WithDrawings(Printed(Sheet));
        return printed == null ? -1 : rows ? printed.Value.LastRow : printed.Value.LastColumn;
    }

    /// <summary>
    /// Rows or columns broken into pages: each page takes those that fit into the room, at least one, and ends before a
    /// break set by hand; the titles take room from every page that does not begin among them.
    /// </summary>
    static List<Span> Split((int First, int Last) span, Func<int, int> size, int room, List<int> breaks, (int First, int Last)? titles)
    {
        var pages = new List<Span>();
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
            pages.Add(new Span(start, position - 1, withTitles));
            if (position == start)
                position++;
        }
        return pages;
    }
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

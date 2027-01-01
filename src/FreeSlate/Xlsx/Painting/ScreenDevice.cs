using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A screen a sheet is shown on at a zoom, as Excel 16 shows it (measured in pictures of its window at 21 zooms from 50
/// to 400 percent, for seven fonts): every column and every row is as wide or high as its pixels at 100 percent times
/// the zoom, each rounded by itself; a font is as large as its points at that zoom are in whole pixels, below 8 points
/// Windows' small letters. A screen of more than 96 pixels to the inch shows a sheet as one of 96 does at as much more
/// zoom.
/// </summary>
/// <param name="like">A device the same sheet was shown on at another zoom: what it has read of the sheet is taken over.</param>
sealed partial class ScreenDevice(Worksheet sheet, double zoom, double dpi, ScreenDevice? like = null, SheetView? view = null) : SheetDevice(sheet, like, view)
{
    /// <summary>The size in pixels below which Excel takes Windows' small letters for every font (8 points).</summary>
    internal const int Small = 11;

    readonly Dictionary<int, int> columns = [], rows = [];
    readonly Dictionary<CellFont, (int Above, int Below)> lines = [];
    SheetOutline? rowOutline = like?.rowOutline, columnOutline = like?.columnOutline;
    Dictionary<long, bool>? filterButtons = like?.filterButtons;
    List<RangeRef>? filtered = like?.filtered;
    HashSet<long>? notes = like?.notes;

    /// <summary>How far above its lower line the baseline stands that each row's texts share, for the rows whose cells were drawn: the numbers in the headings stand on it.</summary>
    public Dictionary<int, int> RowGaps { get; } = [];

    public override double Point { get; } = 72 / dpi;

    public override double Percent { get; } = zoom * dpi / 96;

    public override int ColumnWidth(int column)
    {
        if (!columns.TryGetValue(column, out var width))
            columns[column] = width = PrintMetrics.Scaled(Paper != null ? (int)Math.Round(Paper.Column100(column) * 96 / 600.0) : Pixels(column), Percent);
        return width;
    }

    public override int RowHeight(int row)
    {
        if (!rows.TryGetValue(row, out var height))
            rows[row] = height = PrintMetrics.Scaled((int)ScreenHeight(row), Percent);
        return height;
    }

    /// <summary>What a line of a font has above and below its baseline; of the small letters, those of the bitmap font (asked of Windows at each size).</summary>
    public override (int Ascent, int Descent, int Leading) Vertical(FontData data, int pixels) => pixels switch
    {
        >= Small => base.Vertical(data, pixels),
        >= 8 => (pixels, 2, 0),
        7 => (7, 1, 0),
        >= 5 => (5, 1, 0),
        4 => (4, 1, 0),
        _ => (2, 1, 0),
    };

    public override int FontPixels(double points) => Math.Max(1, (int)Math.Round(points * Percent / 100 * 96 / 72, MidpointRounding.AwayFromZero));

    public override FontWidths Widths(string family, int kind, int pixels, bool bold, bool italic, int full = 0) =>
        Math.Max(pixels, full) < Small ? Sheet.Workbook.TextMeasurer.Font(TextMeasurer.SmallFonts, pixels * 0.75, bold, italic) : base.Widths(family, kind, pixels, bold, italic);

    /// <summary>
    /// How many pixels a row is higher for a line of medium width or more below it: the texts at its bottom and its
    /// number keep off that line, whatever height the row has; those at the top and in the middle do not, nor do turned
    /// and stacked ones; a merged cell goes by its first row (measured at 75, 100, 130 and 200 percent).
    /// </summary>
    public int Foot(int row) => Sheet.Cells.Row(row) is { } line && (line.Flags & RowFlags.ThickBottom) != 0 ? (int)Math.Round(Percent / 100, MidpointRounding.AwayFromZero) : 0;

    public override int LineHeight(CellFont font)
    {
        var (above, below) = Line(font);
        return PrintMetrics.Scaled(above + below, Percent);
    }

    /// <summary>What a line of a cell's font takes above its baseline and below it at 100 percent (see PrintMetrics.ScreenLine).</summary>
    (int Above, int Below) Line(CellFont font)
    {
        if (!lines.TryGetValue(font, out var line))
            lines[font] = line = PrintMetrics.ScreenLine(Data(font), font);
        return line;
    }

    FontData Data(CellFont font) => Sheet.Workbook.Styles.Face(font).Data;

    /// <summary>
    /// How far below the line above its cell the baseline of a text at the top stands: its font's size at the zoom, or its
    /// ascent where that is higher (14 fonts at 13 sizes).
    /// </summary>
    public int Above(CellFont font)
    {
        var pixels = FontPixels(font.Size);
        return Math.Max(pixels, Vertical(Data(font), pixels).Ascent);
    }

    /// <summary>
    /// How far above the line below its cell the baseline of a text at the bottom stands: 2 pixels more than its font
    /// reaches below (see PrintMetrics.ScreenLine) at 100 percent, and with the line scaled as the row is.
    /// </summary>
    public int Gap(CellFont font) => GapOf(Line(font).Below);

    /// <summary>What a line of a font in the size it has at the zoom takes below its baseline, and how far below it a check box beside the font's texts reaches.</summary>
    public (int Line, int Box) Below(CellFont font)
    {
        var pixels = FontPixels(font.Size);
        return (PrintMetrics.ScreenLine(Data(font), pixels).Below, pixels < Small ? 0 : Math.Max(0, Vertical(Data(font), pixels).Descent - 2));
    }

    public override int RowGap(int row) => GapOf(Below(row));

    /// <summary>The gap of the default font, which the row numbers leave.</summary>
    public int LeastGap => Gap(Sheet.Workbook.Styles.DefaultFont);

    int GapOf(int below) => PrintMetrics.Scaled(3 + below, Percent) - 1;

    /// <summary>
    /// The height a line of texts in some fonts takes in a cell, the furthest of them above the baseline and the furthest
    /// below it scaled as a row is, and how much of it lies below.
    /// </summary>
    public override (int Height, int Below, int Last) LineOf(IEnumerable<CellFont> fonts)
    {
        var (above, below) = (0, 0);
        foreach (var font in fonts)
        {
            var line = Line(font);
            (above, below) = (Math.Max(above, line.Above), Math.Max(below, line.Below));
        }
        return (PrintMetrics.Scaled(above + below, Percent), GapOf(below), GapOf(below));
    }

    /// <summary>
    /// The width of the row numbers down to a row: three digits of the default font or as many as the row's number has, a
    /// quarter of a digit at both sides, rounded up, and the line beside the cells.
    /// </summary>
    public int HeadingWidth(int lastRow)
    {
        var font = Sheet.Workbook.Styles.DefaultFont;
        var digit = Math.Max(1, Widths(FontName, font.Family, FontPixels(font.Size), font.Bold, font.Italic).DigitWidth);
        var digits = Math.Max(3, (lastRow + 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
        return digits * digit + 2 * ((digit + 3) / 4) + 1;
    }

    /// <summary>The height of the column letters: that of a row of the default font in the size it has at the zoom; the smallest letters take a pixel more.</summary>
    public int HeadingHeight => ZoomedLine(Sheet.Workbook.Styles.DefaultFont) + (FontPixels(Sheet.Workbook.Styles.DefaultFont.Size) < 8 ? 1 : 0);

    public override int ZoomedLine(CellFont font)
    {
        var (above, below) = ZoomedParts(font);
        return above + below;
    }

    /// <summary>What of <see cref="ZoomedLine"/> lies above the baseline and what below it.</summary>
    public (int Above, int Below) ZoomedParts(CellFont font) => PrintMetrics.ScreenLine(Data(font), FontPixels(font.Size));

    public override (int Height, int Below, int Last) StackedLine(CellFont font)
    {
        var (above, below) = ZoomedParts(font);
        return (above + below, below, below);
    }

    /// <summary>How far a step of an indent moves a text: three blanks of the default font at 100 percent.</summary>
    public override int IndentStep => PrintMetrics.Scaled(Sheet.IndentStep, Percent);

    public override string Text(int row, int column) => Sheet.Text(row, column, Math.Clamp(Percent, 10, 400), View.Zeros);

    public override bool OnPaper => false;

    // ---------------------------------------------------------------- what the window shows beside the cells' contents

    public SheetOutline RowOutline => rowOutline ??= Sheet.OutlineOf(rows: true);

    public SheetOutline ColumnOutline => columnOutline ??= Sheet.OutlineOf(rows: false);

    /// <summary>The cells with the button of a filter, by their keys, and whether their column filters.</summary>
    public Dictionary<long, bool> FilterButtons
    {
        get
        {
            Filters();
            return filterButtons!;
        }
    }

    /// <summary>Whether a row is one a filter has passed: Excel writes the numbers of the rows below the head of a filtered list in blue.</summary>
    public bool IsFiltered(int row)
    {
        Filters();
        return filtered!.Exists(r => row > r.Row && row <= r.LastRow);
    }

    void Filters()
    {
        if (filterButtons == null)
            filterButtons = Sorting.Filtering.Buttons(Sheet, filtered = []);
    }

    /// <summary>The cells with a note, by their keys.</summary>
    public HashSet<long> Notes => notes ??= [.. Sheet.Notes.Select(n => Grid.Key(n.Cell.Row, n.Cell.Column))];

    HashSet<long>? threads;

    /// <summary>The cells with a thread of comments, by their keys.</summary>
    public HashSet<long> Threads => threads ??= [.. Editing.CommentThreads.All(Sheet).Select(t => Grid.Key(t.Cell.Row, t.Cell.Column))];
}

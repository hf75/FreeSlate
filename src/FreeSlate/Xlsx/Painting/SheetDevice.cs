using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// What a sheet is drawn on, the printer (Printing.SheetPrint) or a screen (ScreenDevice): how large its rows, columns
/// and fonts are there, in the device's own pixels; and what the sheet shows beside its cells, read once.
/// </summary>
abstract class SheetDevice
{
    readonly Fitting fitting;
    readonly bool rowsHidden;

    SheetConditions? conditions;
    SheetTables? tables;
    PivotButton? pivotButton;
    SheetDrawings? drawings;
    SheetSparklines? sparklines;
    SheetNotes? boxes;
    bool drawingsRead, sparklinesRead, boxesRead;

    double? slope;

    /// <summary>How far aside the most slanted text the workbook has a format for goes to come one up; 0 where none is turned to something between level and upright.</summary>
    public double Slope => slope ??= Sheet.Workbook.Styles.CellFormats.Select(f => Math.Abs(f.Alignment.Degrees) is > 0 and < 90 and var degrees ? 1 / Math.Tan(degrees * Math.PI / 180) : 0).DefaultIfEmpty().Max();

    /// <param name="like">Another device of the same sheet, not changed since: what it has read of the sheet is taken over.</param>
    /// <param name="view">How the sheet is shown; null for the way the first window shows it.</param>
    protected SheetDevice(Worksheet sheet, SheetDevice? like = null, SheetView? view = null)
    {
        this.view = view;
        sheet.Load();
        Sheet = sheet;
        rowsHidden = sheet.Cells.HidesNew;
        fitting = like?.fitting ?? new Fitting(sheet);
        if (like != null)
        {
            (conditions, drawings, drawingsRead, sparklines, sparklinesRead) = (like.conditions, like.drawings, like.drawingsRead, like.sparklines, like.sparklinesRead);
            (boxes, boxesRead) = (like.boxes, like.boxesRead);
        }
        Formulas = sheet.HasCells && View.Formulas;
        FontName = PrintMetrics.FamilyOf(sheet.Workbook.Styles.DefaultFont, sheet.Workbook.Styles);
    }

    public Worksheet Sheet { get; }

    /// <summary>How the sheet is shown.</summary>
    public SheetView View => view ??= Sheet.View;

    SheetView? view;

    /// <summary>The order rows show in where a named view sorts them; null where each stands at its own place.</summary>
    public RowOrder? Order { get; init; }

    /// <summary>Set where the sheet is painted for a picture of its cells: what keeps those from showing themselves without end.</summary>
    public LiveNesting? Nesting { get; init; }

    /// <summary>The family Excel draws the workbook's default font in (a theme's font named by the theme).</summary>
    public string FontName { get; }

    /// <summary>The points of one of the device's pixels.</summary>
    public abstract double Point { get; }

    /// <summary>The percentage of its own size the sheet is drawn at.</summary>
    public abstract double Percent { get; }

    /// <summary>A column's width as it is drawn, in pixels; none for a hidden one.</summary>
    public abstract int ColumnWidth(int column);

    /// <summary>A row's height as it is drawn, in pixels; none for a hidden one.</summary>
    public abstract int RowHeight(int row);

    /// <summary>The pixels of the columns from one to before another together.</summary>
    public virtual int ColumnsWide(int from, int to)
    {
        var sum = 0;
        for (var column = from; column < to; column++)
            sum += ColumnWidth(column);
        return sum;
    }

    /// <summary>The pixels of the rows from one to before another together.</summary>
    public virtual int RowsHigh(int from, int to)
    {
        var sum = 0;
        for (var row = from; row < to; row++)
            sum += RowHeight(row);
        return sum;
    }

    /// <summary>A font's size in whole pixels, as large as it is drawn.</summary>
    public abstract int FontPixels(double points);

    /// <summary>The widths of a font's characters at a size in pixels; <paramref name="full"/> is the size of the font its raised or lowered letters are a part of.</summary>
    public virtual FontWidths Widths(string family, int kind, int pixels, bool bold, bool italic, int full = 0) =>
        Sheet.Workbook.TextMeasurer.Font(family, kind, pixels * 0.75, bold, italic);

    /// <summary>A font's ascent, descent and external leading at a size in pixels.</summary>
    public virtual (int Ascent, int Descent, int Leading) Vertical(FontData data, int pixels) => PrintMetrics.Vertical(data, pixels);

    /// <summary>The height of a row of a font as it is drawn, which the lines of a text that wraps are apart.</summary>
    public abstract int LineHeight(CellFont font);

    /// <summary>
    /// How far above its bottom the texts of a row that are aligned to the bottom have their baseline, so that the letters
    /// of the cell reaching furthest below it have room (gaps).
    /// </summary>
    public abstract int RowGap(int row);

    /// <summary>
    /// The height of a line of texts in some fonts as a cell's lines are apart, how much of it lies below the baseline, and
    /// how much of it does at the bottom of a cell.
    /// </summary>
    public abstract (int Height, int Below, int Last) LineOf(IEnumerable<CellFont> fonts);

    /// <summary>How much more accounting underlines take below the baseline of a font of so many pixels: 20 at 11 points on the printer (c-fonts).</summary>
    protected static int Accounting(CellFont font, int pixels) => font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting
        ? (int)Math.Round(pixels * 20 / 92.0, MidpointRounding.AwayFromZero) : 0;

    /// <summary>
    /// The height of a line of a font in the size it is drawn, where <see cref="LineHeight"/> is what a zoom makes of that
    /// at 100 percent.
    /// </summary>
    public virtual int ZoomedLine(CellFont font) => LineHeight(font);

    /// <summary>The line of a character of a stacked text, as <see cref="LineOf"/> tells those of others: that of the font in the size it is drawn.</summary>
    public abstract (int Height, int Below, int Last) StackedLine(CellFont font);

    /// <summary>How far a step of an indent moves a text: three blanks of the default font.</summary>
    public virtual int IndentStep
    {
        get
        {
            var font = Sheet.Workbook.Styles.DefaultFont;
            return 3 * Widths(FontName, font.Family, FontPixels(font.Size), false, false).Width(' ');
        }
    }

    /// <summary>How far a step of an indent moves a turned text.</summary>
    public virtual int TurnedIndentStep => IndentStep;

    /// <summary>
    /// Whether the line feeds of a cell's text end lines though the cell does not wrap: in files of OpenDocument that neither Excel
    /// nor this engine wrote, where each paragraph of a cell has a line of its own, which runs on over empty cells as a single one does (measured with LibreOffice).
    /// </summary>
    public static bool BreaksLines(Workbook book, CellAlignment alignment, string text) =>
        book.Said != null && alignment.Horizontal != HorizontalAlignment.Fill && alignment.TextRotation != 255 && text.AsSpan().ContainsAny('\n', '\r');

    /// <summary>The text a cell shows, fitted to its column as it is drawn.</summary>
    public virtual string Text(int row, int column) => Sheet.Text(row, column, 100);

    /// <summary>Whether the sheet is printed: objects that do not print with it are left out.</summary>
    public virtual bool OnPaper => true;

    /// <summary>Whether the sheet prints in black and white (PageSetup.BlackAndWhite, see <see cref="Printing.BlackShapes"/>).</summary>
    public virtual bool BlackAndWhite => false;

    /// <summary>Whether a row takes no room: it is hidden, or has no height of its own in a sheet that hides such rows.</summary>
    protected bool IsHidden(Row? row) => row != null && (row.Flags & RowFlags.Hidden) != 0 || (row == null || double.IsNaN(row.Height)) && rowsHidden;

    /// <summary>The height in pixels of the screen at 100 percent of a row that has none of its own: what its cells need.</summary>
    protected int Fitted(int row) => fitting.Row(row);

    /// <summary>What says how high rows are that follow what they hold.</summary>
    protected Fitting Fits => fitting;

    /// <summary>How far a row's cells reach below their baseline in pixels of the screen at 100 percent; and the fonts of lowered letters in texts of several.</summary>
    protected int Below(int row, List<CellFont>? lowered = null) => fitting.Below(row, lowered);

    /// <summary>Whether the sheet shows its formulas in place of what they give.</summary>
    public bool Formulas { get; }

    /// <summary>Whether cells that hold a data type show its icon before their text.</summary>
    public bool TypeIcons => !Sheet.HasCells || View.DataTypeIcons;

    /// <summary>
    /// What a cell shows in a sheet that shows its formulas: its formula in the culture's words, or what was entered, a
    /// number without its format in up to 15 digits (measured).
    /// </summary>
    public string Written(int row, int column) =>
        Sheet.FormulaLocal(row, column) is { Length: > 0 } formula ? formula
        : Sheet[row, column] is { Kind: ValueKind.Number } value ? Sheet.Workbook.Culture.General(value.Number, 21) : OnPaper ? Text(row, column) : Sheet.Text(row, column, 100);

    /// <summary>A column's own width in pixels at 100 percent; twice as much in a sheet that shows its formulas (measured).</summary>
    protected int Pixels(int column) => Formulas ? 2 * Sheet.ColumnPixels(column) : Sheet.ColumnPixels(column);

    /// <summary>A column's width on the screen at 100 percent, in pixels.</summary>
    public double ScreenWidth(int column) => Pixels(column);

    /// <summary>A row's height on the screen at 100 percent, in pixels: the whole ones in its points, of which a twip may be missing.</summary>
    public double ScreenHeight(int row)
    {
        var line = Sheet.Cells.Row(row);
        if (IsHidden(line))
            return 0;
        return line != null && !double.IsNaN(line.Height) ? line.Pixels : Fitted(row);
    }

    /// <summary>The sheet's conditional formats as they are drawn.</summary>
    public SheetConditions Conditions => conditions ??= Sheet.Conditions;

    /// <summary>The tables of the sheet whose styles format its cells.</summary>
    public SheetTables Tables => tables ??= Sheet.StyledTables;

    /// <summary>What the sheet's pivot tables do to their labels, and the button beside one as it is drawn.</summary>
    public PivotLabels Labels => Tables.Labels;

    public PivotButton PivotButton => pivotButton ??= OnPaper ? PivotButton.OnPaper(this) : PivotButton.OnScreen(Sheet, Percent);

    /// <summary>The format a cell is drawn with: its own over that of its table's style, and over both what the conditional formats make of it.</summary>
    public CellFormat Style(int row, int column)
    {
        var format = Sheet.Style(row, column);
        if (!Tables.IsEmpty)
            format = Tables.Apply(row, column, format);
        return Conditions.IsEmpty ? format : Conditions.Apply(row, column, format, out _, out _);
    }

    /// <summary>The sheet's drawing with the objects that are drawn; null for a sheet without such objects, and in a workbook that shows none.</summary>
    public SheetDrawings? Drawings
    {
        get
        {
            if (!drawingsRead)
                (drawings, drawingsRead) = (Sheet.Workbook.ObjectDisplay == ObjectDisplay.None ? null : SheetDrawings.Read(this), true);
            return drawings;
        }
    }

    /// <summary>The boxes of the sheet's notes; null for a sheet without any.</summary>
    public SheetNotes? Boxes
    {
        get
        {
            if (!boxesRead)
                (boxes, boxesRead) = (SheetNotes.Read(Sheet), true);
            return boxes;
        }
    }

    /// <summary>The sheet's sparklines; null for a sheet without any.</summary>
    public SheetSparklines? Sparklines
    {
        get
        {
            if (!sparklinesRead)
                (sparklines, sparklinesRead) = (SheetSparklines.Read(Sheet), true);
            return sparklines;
        }
    }
}

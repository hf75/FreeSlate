using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>
/// How wide a column and how high a row has to be for what its cells hold, as Excel 16 fits them on a screen of 96 dots
/// per inch (measured: tests/corpus/xlsx/questions/make/15-autofit, and the heights of 20 fonts at 20 sizes).
/// <list type="bullet">
/// <item>A column is as wide as its widest text with the cell's margin (a quarter of a digit at both sides, rounded up,
/// and a pixel for the grid line) and a thirty-fifth of the text more, 2 pixels at least. A number in General takes a
/// digit's width for each character, up to eleven; room a format leaves for a character (_x) counts as wide as the
/// character, a slanted font's lean counts twice. A text that wraps counts as wide as its lines are in the column as it
/// is. Cells merged with cells beside them and texts centred across cells do not count. The button of a filter takes 16
/// pixels beside a text on the left and at both sides of a centred one, none beside a text on the right.</item>
/// <item>A row is as high as its cells' lines, each with its highest letters, reach above the baseline and below it (<see cref="PrintMetrics.ScreenLine"/>),
/// the furthest of both, the default row at least; texts not aligned to the bottom count by themselves. Empty cells count
/// with their font. Cells merged with cells beside them count one line, cells merged with cells below nothing.</item>
/// <item>A check box is as wide as its font is high and up to 2 pixels more, a cell that shows an empty one asks for
/// nothing, nor does a picture. The icon of a data type takes the height of the font and a pixel beside the text.</item>
/// <item>A thick or double line between two rows makes both a pixel higher, a line of medium width the row above it.</item>
/// <item>A text turned by an angle counts with the box around its line, a text turned upright with its length, stacked
/// letters a line for each; what becomes of those that wrap stands in Fitting.Turned.</item>
/// <item>Excel fits a row again whenever one of its cells changes, and every row a file does not mark as set by hand when
/// it opens the file, whether the file gives it a height or not.</item>
/// </list>
/// </summary>
sealed partial class Fitting
{
    /// <summary>The widest column and the highest row there are, in pixels.</summary>
    const int WidestColumn = 1790, HighestRow = 546;

    readonly Worksheet sheet;
    readonly Workbook book;
    readonly Stylesheet styles;
    readonly Dictionary<int, Look> looks = [];
    readonly Dictionary<CellFormat, Look> tabled = new(ReferenceEqualityComparer.Instance);
    SheetTables? tables;
    PivotButton? pivotButton;
    readonly int above, below;
    readonly int standard, empty;
    readonly double? set;
    List<(int First, int Last, Look Look)>? tallColumns, linedColumns;
    Dictionary<long, bool>? buttons;
    int? unlisted;
    bool? typeIcons;
    readonly double zoom;
    Fitting? plain;

    /// <param name="zoom">The zoom in percent columns are fitted for, as Excel fits them to what its window shows; rows are always fitted at 100.</param>
    public Fitting(Worksheet sheet, double zoom = 100)
    {
        this.sheet = sheet;
        this.zoom = zoom;
        book = sheet.Workbook;
        styles = book.Styles;
        (above, below) = Line(styles.DefaultFont);
        DefaultRow = above + below;
        if (SheetSections.Find(sheet, "sheetFormatPr") is not { } defaults || SheetSections.Number(defaults, "defaultRowHeight") is not { } points || points <= 0)
            return;
        var pixels = (int)Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero);
        if (SheetSections.Flag(defaults, "customHeight", false))
            (standard, set) = (pixels, points);
        // An OpenDocument file says how high the rows without cells are even where the others follow what they hold.
        else if (book.Format == WorkbookFormat.OpenDocument && defaults.Attribute("customHeight") != null)
            (empty, set) = (pixels, points);
    }

    /// <summary>The height of a row of the workbook's default font, in pixels.</summary>
    public int DefaultRow { get; }

    /// <summary>The height of a row without a cell, in pixels.</summary>
    public int StandardRow => standard > 0 ? standard : empty > 0 ? empty : DefaultRow;

    /// <summary>Whether columns are fitted as though no cells were merged and no text wrapped, as those of a pivot table are before it merges its labels.</summary>
    public bool Flat { get; init; }

    /// <summary>
    /// Whether the cells are those of a pivot table laid out: there only the digits and the decimal separator of a number in
    /// General take a digit's width, a sign and what stands for an exponent their own (measured: make p13, "-1680" takes 40
    /// pixels, not 42, and "3,56281E+21" of the pivot table p024 takes 85, not 84).
    /// </summary>
    public bool Report { get; init; }

    /// <summary>What a cell format means for the room a cell needs.</summary>
    sealed class Look
    {
        public required CellFormat Format;
        public int Above, Below;
        /// <summary>How far its text is turned, in degrees from 1 to 90; 255 for stacked letters, 0 for a text lying as usual.</summary>
        public int Angle;
        /// <summary>Whether a turned text falls instead of rising.</summary>
        public bool Falls;
        public bool Wraps;
        /// <summary>Whether what the cell holds may make it higher than a line of its font.</summary>
        public bool Shapes => Wraps || Angle != 0;
        public bool Bottom;
        /// <summary>The lines above and below its cell.</summary>
        public Edge Over, Under;
    }

    /// <summary>How much a line between two rows takes: a pixel of the row above it, or of both.</summary>
    enum Edge : byte { Thin, Medium, Thick }

    static Edge EdgeOf(BorderEdge line) => line.Style switch
    {
        BorderStyle.Thick or BorderStyle.Double => Edge.Thick,
        BorderStyle.Medium or BorderStyle.MediumDashed or BorderStyle.MediumDashDot or BorderStyle.MediumDashDotDot or BorderStyle.SlantDashDot => Edge.Medium,
        _ => Edge.Thin,
    };

    const int Stacked = 255;

    Look LookOf(int style)
    {
        if (!looks.TryGetValue(style, out var look))
            looks.Add(style, look = Read(styles.CellFormat(style)));
        return look;
    }

    /// <summary>The look of a cell, its table's style counted: that makes heads and totals bold and so wider, but no row higher, for its lines as little as for its letters (measured).</summary>
    Look LookOf(int row, in Cell cell)
    {
        var look = LookOf(cell.Style);
        if ((tables ??= sheet.StyledTables).IsEmpty || tables.ApplyFont(row, cell.Column, look.Format) is var format && ReferenceEquals(format, look.Format))
            return look;
        if (!tabled.TryGetValue(format, out var styled))
        {
            tabled.Add(format, styled = Read(format));
            (styled.Above, styled.Below) = (look.Above, look.Below);
        }
        return styled;
    }

    Look Read(CellFormat format)
    {
        var alignment = format.Alignment;
        var (up, down) = Line(format.Font);
        return new Look
        {
            Format = format,
            Above = up,
            Below = down,
            Angle = alignment.TextRotation switch { Stacked => Stacked, > 90 and <= 180 => alignment.TextRotation - 90, > 0 and <= 90 => alignment.TextRotation, _ => 0 },
            Falls = alignment.TextRotation is > 90 and <= 180,
            // A text that fills its cell does not wrap, whatever else its format says.
            Wraps = alignment.Horizontal != HorizontalAlignment.Fill && (alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed
                || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed),
            Bottom = alignment.Vertical == VerticalAlignment.Bottom,
            Over = EdgeOf(format.Border.Top),
            Under = EdgeOf(format.Border.Bottom),
        };
    }

    (int Above, int Below) Line(CellFont font) => Line(font, styles);

    static (int Above, int Below) Line(CellFont font, Stylesheet styles) =>
        PrintMetrics.ScreenLine(styles.Face(font).Data, font);

    /// <summary>The range a cell is merged into; null for one that is not merged.</summary>
    RangeRef? Merged(int row, int column) => sheet.MergedAt(row, column);

    // ---------------------------------------------------------------- the texts

    FontWidths Widths(CellFont font) =>
        book.TextMeasurer.Shown(font.Name, font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3, font.Bold, font.Italic, zoom, font.Family);

    /// <summary>
    /// The spans of a text in one format: one, or where its font lacks some of its characters one for each piece in the font
    /// that has them, the last with the lean of the cell's font where that is slanted.
    /// </summary>
    IEnumerable<TextSpan> Spans(string text, CellFont font, FontWidths widths)
    {
        if (MissingGlyphs.None(text))
            return [new TextSpan(text, widths, widths.Lean)];
        var size = font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3;
        var pixels = TextMeasurer.PixelsPerEm(size * zoom / 100);
        var data = styles.Face(font).Data;
        if (MissingGlyphs.Pieces(text, data, font.Bold, font.Italic, book.Faces) is not { } pieces)
            return [new TextSpan(text, widths, widths.Lean, ShapedWidths.Of(text, data, widths, pixels))];
        return pieces.Select((piece, k) =>
        {
            var part = text.Substring(piece.Start, piece.Length);
            var own = piece.Family is { } family ? book.TextMeasurer.Shown(family, size, font.Bold, font.Italic, zoom, font.Family) : widths;
            var face = piece.Family is { } other ? book.Faces.Font(other, font.Family, font.Bold, font.Italic).Data : data;
            return new TextSpan(part, own, k == pieces.Count - 1 ? widths.Lean : 0, ShapedWidths.Of(part, face, own, pixels));
        });
    }

    /// <summary>A cell's text as it stands whole, in the fonts of its runs, with what it needs beyond its characters' widths.</summary>
    /// <param name="Alone">Whether its line feeds end lines though its cell does not wrap (see <see cref="SheetDevice.BreaksLines"/>).</param>
    readonly record struct Content(List<TextSpan> Spans, List<(int Above, int Below)> Reach, int Extra, bool Wraps, bool Whole, bool Alone)
    {
        /// <summary>Whether the text is broken into lines in a cell that wraps or does not.</summary>
        public bool Breaks(bool wraps) => Wraps && (wraps || Alone);

        /// <summary>The pixels of a text on one line, a slanted font's lean twice.</summary>
        public int Width => Spans.Sum(s => s.Width + 2 * s.Lean) + Extra;

        /// <summary>How far one line of the text reaches above the baseline and below it.</summary>
        public (int Above, int Below) Line => (Reach.Max(r => r.Above), Reach.Max(r => r.Below));

        /// <summary>How far some lines of the text reach above the last one's baseline and below it: each is as high as its own runs, that of its line feed among them.</summary>
        public (int Above, int Below) Stacked(List<TextLine> lines)
        {
            if (Reach.Count == 1)
                return (Reach[0].Above + (lines.Count - 1) * (Reach[0].Above + Reach[0].Below), Reach[0].Below);
            var (height, below) = (0, 0);
            for (var k = 0; k < lines.Count; k++)
            {
                var (up, down) = (0, 0);
                foreach (var run in TextLines.Runs(lines, k))
                    (up, down) = (Math.Max(up, Reach[run].Above), Math.Max(down, Reach[run].Below));
                (height, below) = (height + up + down, down);
            }
            return (height - below, below);
        }
    }

    Content? ContentOf(int row, int column, in Cell cell, Look look)
    {
        var shown = sheet.Whole(cell.Value, row, column);
        var value = RichShown.Of(cell.Value, book.Culture);
        var text = value.Kind == ValueKind.Text ? ShownText.Cut(shown.Text) : shown.Text;
        if (text.Length == 0)
            return null;
        var font = look.Format.Font;
        var alone = value.Kind == ValueKind.Text && !look.Wraps && SheetDevice.BreaksLines(book, look.Format.Alignment, text);
        if (value.Kind == ValueKind.Text && sheet.RichText(row, column) is { } rich && rich.Text == text && rich.Runs(font, sheet.Workbook.Styles.DefaultFont) is { Count: > 0 } runs)
        {
            var (spans, reach) = (new List<TextSpan>(), new List<(int Above, int Below)>());
            foreach (var run in runs)
            {
                spans.AddRange(Spans(run.Text, run.Font, Widths(run.Font)));
                while (reach.Count < spans.Count)
                    reach.Add(Line(run.Font));
            }
            return new Content(spans, reach, 0, true, Whole(text, look), alone);
        }
        var own = Widths(font);
        var extra = 0;
        if (shown.IsGeneralNumber && value.Kind == ValueKind.Number)
        {
            if (!Report)
                extra = text.Length * own.DigitWidth - own.Width(text);
            else
            {
                foreach (var c in text)
                    extra += char.IsAsciiDigit(c) || c is ',' or '.' ? own.DigitWidth - own.Width(c) : 0;
            }
        }
        foreach (var blank in shown.Blanks)
            extra += own.Width(blank) - own.Width(' ');
        var pieces = Spans(text, font, own).ToList();
        return new Content(pieces, Enumerable.Repeat((look.Above, look.Below), pieces.Count).ToList(), extra, value.Kind == ValueKind.Text, Whole(text, look), alone);
    }

    /// <summary>Whether the spaces a line of a text breaks after have to fit on it: on a sheet from right to left, and where the text does not simply go from left to right.</summary>
    bool Whole(string text, Look look) => sheet.View.RightToLeft || !ReadingOrder.IsPlain(text, look.Format.Alignment);

    /// <summary>The room at both sides of a cell's text and the pixel of its grid line: a quarter of the widest digit at each side, rounded up.</summary>
    internal static int Margin(int digit) => 2 * Side(digit) + 1;

    static int Side(int digit) => (digit + 3) / 4;

    int Pixels(CellFont font) => Math.Max(1, (int)Math.Round(font.Size * zoom / 75, MidpointRounding.AwayFromZero));

    /// <summary>What the icon of a data type takes beside the text of its cell: the height of the font and a pixel at 100 percent.</summary>
    int Icon(in Cell cell, Look look) => cell.Rich is { Kind: RichKind.Entity or RichKind.LinkedEntity } && look.Angle == 0 && (typeIcons ??= sheet.View.DataTypeIcons)
        ? Pixels(look.Format.Font) + Math.Max(1, Worksheet.Zoomed(1, zoom)) : 0;

    /// <summary>What a check box asks of its column: its side, which is the height of the font, up to 2 pixels more (measured with fonts of 6 to 40 points), and the margin.</summary>
    int Box(CellFont font)
    {
        var side = Pixels(font);
        var more = side switch { < 12 => 2, 12 or 14 => 1, 13 => 0, _ => (side % 8) switch { 0 or 2 => 1, 1 => 0, _ => 2 } };
        return side + more + Margin(Widths(font).DigitWidth) + 1;
    }

    /// <summary>The cell a text of so many pixels needs: its margin, and room for a text that turns out wider elsewhere.</summary>
    static int Held(int width, int digit) => width + Margin(digit) + Math.Max(2, width / 35);

    /// <summary>The lines of a text that wraps in a room of so many pixels, a text of one line where the room is none.</summary>
    static List<TextLine> Lines(in Content content, int room) => TextLines.Break(content.Spans, room > 0 && !content.Alone ? room : int.MaxValue, content.Whole);

    static int Round(double value) => (int)Math.Floor(value + 0.5);

    static (double Cos, double Sin) Turned(int angle) => (Math.Cos(angle * Math.PI / 180), Math.Sin(angle * Math.PI / 180));

    // ---------------------------------------------------------------- columns

    /// <summary>The pixels the columns from one to another need for the cells in some rows; 0 for a column whose cells ask for nothing.</summary>
    /// <param name="cramped">Whether only numbers count that do not fit (see IsCramped).</param>
    public int[] Columns(int first, int last, int firstRow, int lastRow, bool cramped = false)
    {
        var needed = new int[last - first + 1];
        for (var r = firstRow; r <= Math.Min(lastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } line)
                continue;
            var k = line.Find(first);
            for (k = k < 0 ? ~k : k; k < line.Count && line.Cells[k].Column <= last; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Kind == ValueKind.Empty || cramped && !IsCramped(r, cell))
                    continue;
                // In a zoomed window a text needs no less than it does at 100 percent, a number what it takes at the zoom (measured).
                var width = Column(r, cell.Column, cell) * 100 / zoom;
                if (zoom != 100 && cell.Kind == ValueKind.Text)
                    width = Math.Max(width, (plain ??= new Fitting(sheet) { Flat = Flat, Report = Report }).Column(r, cell.Column, cell));
                needed[cell.Column - first] = Math.Max(needed[cell.Column - first], cramped ? (int)width : (int)Math.Round(width, MidpointRounding.AwayFromZero));
            }
        }
        for (var i = 0; i < needed.Length; i++)
            needed[i] = Math.Min(needed[i], WidestColumn);
        return needed;
    }

    /// <summary>
    /// Whether a cell's number, logical value or error does not fit its column, so that Excel widens the column where it
    /// may (measured): not in cells shrunk, turned or merged, and not a number in the general format that is shown with
    /// fewer decimals instead.
    /// </summary>
    bool IsCramped(int row, in Cell cell)
    {
        if (cell.Kind is not (ValueKind.Number or ValueKind.Logical or ValueKind.Error))
            return false;
        var alignment = sheet.Workbook.Styles.CellFormat(cell.Style).Alignment;
        if (alignment.ShrinkToFit || alignment.TextRotation != 0 || Merged(row, cell.Column) != null)
            return false;
        var whole = sheet.Whole(cell.Value, row, cell.Column);
        var decimals = whole.IsGeneralNumber && cell.Kind == ValueKind.Number && !whole.Text.Contains('E') && whole.Text.AsSpan().ContainsAnyExcept("-0123456789");
        return whole.Text.Length > 0 && !decimals
            && whole.Text != sheet.Text(row, cell.Column, 100);
    }

    /// <summary>
    /// The pixels the lines of a cell's text take one below the other where the cells it is merged with are so many pixels
    /// wide together, all of them but the margin (measured: a text of 49 pixels has one line in 54, one of 50 has two, while one
    /// cell alone keeps two more); 0 for a cell that holds nothing.
    /// </summary>
    public int Lines(int row, int column, int pixels)
    {
        if (sheet.Cells.Row(row) is not { } line || line.Find(column) is not (>= 0 and var at))
            return 0;
        ref readonly var cell = ref line.Cells[at];
        var look = LookOf(row, cell);
        if (ContentOf(row, column, cell, look) is not { } content)
            return 0;
        var (up, down) = content.Breaks(look.Wraps)
            ? content.Stacked(Lines(content, pixels - Margin(Widths(look.Format.Font).DigitWidth) - sheet.Indent(look.Format.Alignment, zoom))) : content.Line;
        return up + down;
    }

    int Column(int row, int column, in Cell cell)
    {
        var look = LookOf(row, cell);
        var alignment = look.Format.Alignment;
        if (alignment.Horizontal == HorizontalAlignment.CenterContinuous || !Flat && Merged(row, column) is { } range && range.LastColumn > range.Column)
            return 0;
        if (cell.Kind == ValueKind.Logical && look.Format.Control == CellControl.CheckBox)
            return Box(look.Format.Font) + Button(row, column, cell, HorizontalAlignment.General);
        if (ContentOf(row, column, cell, look) is not { } content)
            return 0;
        var digit = Widths(look.Format.Font).DigitWidth;
        if (look.Angle != 0 && content.Breaks(look.Wraps) && !Flat)
            return TurnedColumn(content, look, row, digit);
        var (above, below) = Zoomed(content.Line);
        if (look.Angle == Stacked)
            return Held(above + below - 2, digit);
        // Distributed lines keep their indent at both sides (texts).
        var indent = look.Angle == 0 ? sheet.Indent(alignment, zoom) * (alignment.Horizontal == HorizontalAlignment.Distributed ? 2 : 1) : 0;
        if (look.Angle == 0 && (tables ??= sheet.StyledTables).Labels.Find(row, column) is { } label)
            indent = (pivotButton ??= PivotButton.OnScreen(sheet, zoom)).Beside((digit + 3) / 4).Indent(label, indent);
        indent += Icon(cell, look);
        var width = content.Width;
        if (content.Breaks(look.Wraps) && !Flat)
            width = Longest(Lines(content, Worksheet.Zoomed(sheet.OwnPixels(column), zoom) - Held(0, digit) - sheet.Indent(alignment, zoom) * (BothSides(alignment.Horizontal) ? 2 : 1) - Icon(cell, look)));
        if (look.Angle == 90)
            return Held(above + below - 1, digit);
        if (look.Angle > 0)
        {
            var (cos, sin) = Turned(look.Angle);
            return Held(Round(width * cos + (above + below) * sin), digit);
        }
        return Held(width + indent, digit) + Button(row, column, cell, alignment.Horizontal);
    }

    (int Above, int Below) Zoomed((int Above, int Below) line) => (Worksheet.Zoomed(line.Above, zoom), Worksheet.Zoomed(line.Below, zoom));

    /// <summary>What a filter's button takes beside a cell's text.</summary>
    int Button(int row, int column, in Cell cell, HorizontalAlignment alignment)
    {
        var button = Worksheet.Zoomed(16, zoom);
        if (!(buttons ??= Sorting.Filtering.Buttons(sheet)).ContainsKey(Grid.Key(row, column)) && !sheet.StyledTables.Labels.Spaced(row, column))
            return 0;
        return alignment switch
        {
            HorizontalAlignment.Right => 0,
            HorizontalAlignment.Center => 2 * button,
            HorizontalAlignment.General => cell.Kind switch { ValueKind.Number => 0, ValueKind.Text => button, _ => 2 * button },
            _ => button,
        };
    }

    // ---------------------------------------------------------------- rows

    /// <summary>Has the rows a sheet lists without a height follow what they hold, though it sets one for all its rows.</summary>
    public static void Follow(Worksheet sheet)
    {
        sheet.Load();
        for (var r = 0; r < sheet.Cells.RowCount; r++)
        {
            if (sheet.Cells.Row(r) is { } row && double.IsNaN(row.Height))
                sheet.Cells.Edit(r)!.Flags |= RowFlags.Fitted;
        }
    }

    /// <summary>
    /// Marks the rows Excel fits as it opens a file whose sheet sets a height for all its rows; the others have that
    /// height, whatever they hold (measured with sheets of 15.75 and 30 points: a row of 10 points beside one the file
    /// says to be 20 high is 12.75 high). Where the file gives any row a height, it fits all it lists; where it gives none
    /// one, as Google's files do, those behind the first row whose fonts need more than the sheet's height, and that row
    /// keeps the sheet's height as well.
    /// </summary>
    public static void Opened(Worksheet sheet)
    {
        if (SheetSections.Find(sheet, "sheetFormatPr") is not { } defaults || !SheetSections.Flag(defaults, "customHeight", false)
            || SheetSections.Number(defaults, "defaultRowHeight") is not (> 0 and var points))
            return;
        var cells = sheet.Cells;
        var fits = false;
        for (var r = 0; r < cells.RowCount && !fits; r++)
            fits = cells.Row(r) is { } row && !double.IsNaN(row.Height);
        var tall = new Dictionary<int, bool>();
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            if (fits)
                cells.Edit(r)!.Flags |= RowFlags.Fitted;
            else
                fits = (row.Flags & RowFlags.CustomFormat) != 0 && Tall(row.Style) || HoldsTall(row);
        }

        bool HoldsTall(Row row)
        {
            for (var k = 0; k < row.Count; k++)
            {
                if (Tall(row.Cells[k].Style))
                    return true;
            }
            return false;
        }

        // No font needs twice its size: most do not have to be measured.
        bool Tall(int style)
        {
            if (!tall.TryGetValue(style, out var found))
            {
                var styles = sheet.Workbook.Styles;
                var font = styles.CellFormat(style).Font;
                tall.Add(style, found = font.Size * 2 > points && Line(font, styles) is var (above, below) && above + below > Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero));
            }
            return found;
        }
    }

    /// <summary>Whether the sheet sets a height for all its rows.</summary>
    public bool SetsRows => standard > 0;

    /// <summary>The height in pixels a row has that is given none: what its cells need, or the sheet's own height where it sets one for its rows and the row was not fitted.</summary>
    public int Row(int row) => sheet.Cells.Row(row) is { } line && Follows(line) ? Fitted(line, row) : Unlisted;

    /// <summary>Whether a row the sheet lists is as high as its cells need where it is given no height.</summary>
    public bool Follows(Row line) => standard > 0 ? (line.Flags & RowFlags.Fitted) != 0 : empty == 0 || line.Count > 0;

    /// <summary>The height in pixels of the rows the sheet does not list: the one the sheet sets for them, else what the formats of its columns need.</summary>
    public int Unlisted => standard > 0 ? standard : empty > 0 ? empty : unlisted ??= Fitted(null, 0);

    /// <summary>That height in points, as the sheet says it where it does.</summary>
    public double UnlistedPoints => set ?? Unlisted * 0.75;

    /// <summary>The pixels a row's cells need, the default row at least.</summary>
    public int Fitted(int row) => Fitted(sheet.Cells.Row(row), row);

    /// <summary>The pixels those of a row's cells need that are merged with no others.</summary>
    public int Apart(int row) => Fitted(sheet.Cells.Row(row), row, apart: true);

    int Fitted(Row? line, int row, bool apart = false)
    {
        var (up, down, whole) = (above, below, 0);
        void Count(int a, int b) => (up, down) = (Math.Max(up, a), Math.Max(down, b));
        void Plain(Look look)
        {
            if (look.Bottom)
                Count(look.Above, look.Below);
            else
                whole = Math.Max(whole, look.Above + look.Below);
        }
        Others(line, Plain);
        for (var k = 0; line != null && k < line.Count; k++)
        {
            ref readonly var cell = ref line.Cells[k];
            var look = LookOf(row, cell);
            var range = Merged(row, cell.Column);
            if (range is { } r && (apart || r.LastRow > r.Row))
                continue;
            var kind = RichShown.Kind(cell, book.Culture);
            if (kind == ValueKind.Empty || kind != ValueKind.Text && look.Angle == 0 || !look.Shapes && cell.TextItem is not Strings.RichText)
            {
                Plain(look);
                continue;
            }
            if (ContentOf(row, cell.Column, cell, look) is not { } content)
            {
                Plain(look);
                continue;
            }
            var (a, b) = content.Line;
            var digit = Widths(look.Format.Font).DigitWidth;
            if (look.Angle != 0 && content.Breaks(look.Wraps) && range == null)
            {
                whole = Math.Max(whole, TurnedRow(content, look, cell.Column, digit));
                continue;
            }
            if (look.Angle == Stacked)
            {
                whole = Math.Max(whole, content.Spans.Sum(s => s.Text.EnumerateRunes().Count()) * (a + b) + 2);
                continue;
            }
            var width = content.Width;
            var guides = look.Angle == 0 ? Guides(row, cell) : 0;
            if (content.Breaks(look.Wraps) && range == null)
            {
                var lines = Lines(content, RoomOf(cell.Column, look.Format.Alignment, digit) - Icon(cell, look));
                (a, b) = content.Stacked(lines);
                guides *= lines.Count;
            }
            a += guides;
            if (look.Angle == 90)
                whole = Math.Max(whole, Held(width, digit));
            else if (look.Angle > 0)
            {
                var (cos, sin) = Turned(look.Angle);
                whole = Math.Max(whole, Round(width * sin + (a + b) * cos) + 2 * Round(Side(digit) * sin) + 1);
            }
            else if (look.Bottom)
                Count(a, b);
            else
                whole = Math.Max(whole, a + b);
        }
        // The room for wide lines goes by what the row says of them (thickTop, thickBot), not by its cells: Excel marks a
        // row when a line is drawn, and a file's row that is not marked gets no room for the lines its cells have.
        var marks = line?.Flags ?? RowFlags.None;
        return Math.Min(Math.Max(up + down, whole) + ((marks & RowFlags.ThickTop) != 0 ? 1 : 0) + ((marks & RowFlags.ThickBottom) != 0 ? 1 : 0), HighestRow);
    }

    /// <summary>The room for the lines of a text that wraps in a column, at 100 percent.</summary>
    int RoomOf(int column, CellAlignment alignment, int digit) =>
        sheet.OwnPixels(column) - Held(0, digit) - sheet.Indent(alignment, 100) * (BothSides(alignment.Horizontal) ? 2 : 1);

    /// <summary>Whether the lines of a text that wraps keep its indent at both sides: those that are centred or reach from side to side do (r-align).</summary>
    public static bool BothSides(HorizontalAlignment horizontal) =>
        horizontal is HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Justify or HorizontalAlignment.Distributed;

    /// <summary>What a line of a cell's phonetic guides takes over each line of its text, where the workbook shows them.</summary>
    int Guides(int row, in Cell cell)
    {
        if (!book.DrawsPhonetics || cell.HasFormula || cell.TextItem is not Strings.RichText text || !sheet.ShowsPhonetic(row, cell.Column)
            || Strings.PhoneticGuide.Of(text, styles.Fonts) is not { } guide)
            return 0;
        var (up, down) = Line(guide.Font ?? (styles.Fonts.Count > 0 ? styles.Fonts[0] : styles.DefaultFont));
        return up + down;
    }

    /// <summary>The looks of a row's cells the sheet does not list, those of the row or of its columns, as far as they may need more than the default font.</summary>
    void Others(Row? line, Action<Look> count)
    {
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
        {
            count(LookOf(line.Style));
            return;
        }
        foreach (var (first, last, look) in TallColumns)
        {
            if (line == null || Listed(line, first, last) <= last - first)
                count(look);
        }
    }

    /// <summary>
    /// How far the cells of a row reach below the baseline their texts at the bottom share, in pixels at 100 percent (see
    /// PrintMetrics.ScreenLine): the furthest of all that are aligned to the bottom, empty ones and those the sheet does not
    /// list among them by the row's format or their columns'; not of turned cells, also empty ones, nor of cells merged with
    /// cells below them; of a text in several fonts these and the cell's own, of one that wraps its last line's (gaps, v-rows).
    /// So the default font counts but where the whole row has a smaller one, whose texts of 8 points stand lower than those in
    /// General cells of 11, and where nothing else does.
    /// </summary>
    /// <param name="lowered">Takes the fonts of the lowered letters in texts of several fonts among them.</param>
    public int Below(int row, List<CellFont>? lowered = null)
    {
        var line = sheet.Cells.Row(row);
        var down = -1;
        void Count(Look look) => down = look is { Bottom: true, Angle: 0 } ? Math.Max(down, look.Below) : down;
        if ((line == null || (line.Flags & RowFlags.CustomFormat) == 0) && AllFormatted)
        {
            foreach (var (first, last, look) in Formatted)
            {
                if (line == null || Listed(line, first, last) <= last - first)
                    Count(look);
            }
        }
        else
        {
            if (line == null || (line.Flags & RowFlags.CustomFormat) == 0)
                down = below;
            Others(line, Count);
        }
        for (var k = 0; line != null && k < line.Count; k++)
        {
            ref readonly var cell = ref line.Cells[k];
            var look = LookOf(row, cell);
            if (!look.Bottom || look.Angle != 0)
                continue;
            var range = Merged(row, cell.Column);
            if (range is { } r && r.LastRow > r.Row)
                continue;
            var reach = look.Below;
            if (cell.Kind == ValueKind.Text && cell.TextItem is Strings.RichText rich && ContentOf(row, cell.Column, cell, look) is { } content)
            {
                lowered?.AddRange(rich.Runs(look.Format.Font, sheet.Workbook.Styles.DefaultFont).Select(r => r.Font).Where(f => f.VerticalAlign == FontVerticalAlign.Subscript));
                reach = Math.Max(reach, content.Breaks(look.Wraps) && range == null
                    ? content.Stacked(Lines(content, RoomOf(cell.Column, look.Format.Alignment, Widths(look.Format.Font).DigitWidth))).Below
                    : content.Line.Below);
            }
            down = Math.Max(down, reach);
        }
        return down < 0 ? below : down;
    }

    bool? allFormatted;

    /// <summary>Whether every column of the sheet has a format of its own, so that no cell has the default one.</summary>
    bool AllFormatted => allFormatted ??= Formatted.Sum(r => r.Last - r.First + 1) >= Grid.Columns;

    readonly Dictionary<int, (Edge Over, Edge Under)> edges = [];

    /// <summary>The widest lines above and below the cells of a row.</summary>
    (Edge Over, Edge Under) Edges(int row)
    {
        if (row < 0)
            return default;
        if (edges.TryGetValue(row, out var known))
            return known;
        var (over, under) = (Edge.Thin, Edge.Thin);
        void Count(Look look) => (over, under) = ((Edge)Math.Max((byte)over, (byte)look.Over), (Edge)Math.Max((byte)under, (byte)look.Under));
        var line = sheet.Cells.Row(row);
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
            Count(LookOf(line.Style));
        else
        {
            foreach (var (first, last, look) in LinedColumns)
            {
                if (line == null || Listed(line, first, last) <= last - first)
                    Count(look);
            }
        }
        for (var k = 0; line != null && k < line.Count; k++)
            Count(LookOf(line.Cells[k].Style));
        return edges[row] = (over, under);
    }

    /// <summary>The marks of a row that is higher for a wide line at its top or at its bottom, as its cells and those beside it have them.</summary>
    public RowFlags Marks(int row) =>
        (Edges(row).Over == Edge.Thick || Edges(row - 1).Under == Edge.Thick ? RowFlags.ThickTop : 0)
        | (Edges(row).Under > Edge.Thin || Edges(row + 1).Over > Edge.Thin ? RowFlags.ThickBottom : 0);

    /// <summary>Whether a format has a line above or below that rows are higher for.</summary>
    public static bool Wide(CellFormat format) => EdgeOf(format.Border.Top) > Edge.Thin || EdgeOf(format.Border.Bottom) > Edge.Thin;

    /// <summary>The columns with a format of their own.</summary>
    IEnumerable<(int First, int Last, Look Look)> Formatted => ColumnList.Read(sheet).Runs.Where(r => r.Look.Style != 0).Select(r => (r.First, r.Last, LookOf(r.Look.Style)));

    /// <summary>Those whose font needs a higher row than the default one.</summary>
    List<(int First, int Last, Look Look)> TallColumns => tallColumns ??= Formatted.Where(r => r.Look.Above > above || r.Look.Below > below).ToList();

    /// <summary>Those whose cells have wide lines above or below.</summary>
    List<(int First, int Last, Look Look)> LinedColumns => linedColumns ??= Formatted.Where(r => r.Look.Over > Edge.Thin || r.Look.Under > Edge.Thin).ToList();

    /// <summary>How many of the cells from one column to another a row lists.</summary>
    public static int Listed(Row line, int first, int last)
    {
        var (from, to) = (line.Find(first), line.Find(last));
        return (to < 0 ? ~to : to + 1) - (from < 0 ? ~from : from);
    }
}

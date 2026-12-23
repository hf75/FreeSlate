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
/// letters a line for each.</item>
/// <item>Excel fits a row again whenever one of its cells changes, and every row a file does not mark as set by hand when
/// it opens the file, whether the file gives it a height or not.</item>
/// </list>
/// </summary>
sealed class Fitting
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
    readonly int standard;
    List<(int First, int Last, Look Look)>? tallColumns, linedColumns;
    Dictionary<long, RangeRef>? merged;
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
        var defaults = SheetSections.Find(sheet, "sheetFormatPr");
        standard = defaults != null && SheetSections.Flag(defaults, "customHeight", false) && SheetSections.Number(defaults, "defaultRowHeight") is { } points and > 0
            ? (int)Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero) : 0;
    }

    /// <summary>The height of a row of the workbook's default font, in pixels.</summary>
    public int DefaultRow { get; }

    /// <summary>The height of a row without a cell, in pixels.</summary>
    public int StandardRow => standard > 0 ? standard : DefaultRow;

    /// <summary>What a cell format means for the room a cell needs.</summary>
    sealed class Look
    {
        public required CellFormat Format;
        public int Above, Below;
        /// <summary>How far its text is turned, in degrees from 1 to 90; 255 for stacked letters, 0 for a text lying as usual.</summary>
        public int Angle;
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
            Wraps = alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed
                || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed,
            Bottom = alignment.Vertical == VerticalAlignment.Bottom,
            Over = EdgeOf(format.Border.Top),
            Under = EdgeOf(format.Border.Bottom),
        };
    }

    (int Above, int Below) Line(CellFont font) =>
        PrintMetrics.ScreenLine(PrintMetrics.Font(PrintMetrics.FamilyOf(font, styles), font.Family, font.Bold, font.Italic).Data, font);

    /// <summary>The range a cell is merged into; null for one that is not merged.</summary>
    RangeRef? Merged(int row, int column)
    {
        if (merged == null)
        {
            merged = [];
            foreach (var range in sheet.MergedRanges)
            {
                // Only the first cell of merged ones holds something; the others are empty and as if they were not there.
                for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
                {
                    if (sheet.Cells.Row(r) is not { } line)
                        continue;
                    for (var k = 0; k < line.Count; k++)
                    {
                        if (line.Cells[k].Column >= range.Column && line.Cells[k].Column <= range.LastColumn)
                            merged[Grid.Key(r, line.Cells[k].Column)] = range;
                    }
                }
            }
        }
        return merged.Count > 0 && merged.TryGetValue(Grid.Key(row, column), out var found) ? found : null;
    }

    // ---------------------------------------------------------------- the texts

    FontWidths Widths(CellFont font) =>
        book.TextMeasurer.Shown(font.Name, font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3, font.Bold, font.Italic, zoom, font.Family);

    /// <summary>A cell's text as it stands whole, in the fonts of its runs, with what it needs beyond its characters' widths.</summary>
    readonly record struct Content(List<TextSpan> Spans, List<(int Above, int Below)> Reach, int Extra, bool Wraps)
    {
        /// <summary>The pixels of a text on one line, a slanted font's lean twice.</summary>
        public int Width => Spans.Sum(s => s.Widths.Width(s.Text) + 2 * s.Lean) + Extra;

        /// <summary>How far one line of the text reaches above the baseline and below it.</summary>
        public (int Above, int Below) Line => (Reach.Max(r => r.Above), Reach.Max(r => r.Below));

        /// <summary>How far some lines of the text reach above the last one's baseline and below it: each is as high as its own runs, that of its line feed among them.</summary>
        public (int Above, int Below) Stacked(List<TextLine> lines)
        {
            if (Reach.Count == 1)
                return (Reach[0].Above + (lines.Count - 1) * (Reach[0].Above + Reach[0].Below), Reach[0].Below);
            var (height, below, before) = (0, 0, 0);
            foreach (var line in lines)
            {
                var (up, down) = (0, 0);
                foreach (var run in line.Pieces.Select(p => p.Run).Append(line.Feed))
                {
                    if (run >= 0)
                        (up, down, before) = (Math.Max(up, Reach[run].Above), Math.Max(down, Reach[run].Below), run);
                }
                // An empty last line has the font of the line feed before it.
                if (up + down == 0)
                    (up, down) = Reach[before];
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
        if (value.Kind == ValueKind.Text && sheet.RichText(row, column) is { } rich && rich.Text == text && rich.Runs(font) is { Count: > 0 } runs)
        {
            var spans = new List<TextSpan>();
            foreach (var run in runs)
            {
                var widths = Widths(run.Font);
                spans.Add(new TextSpan(run.Text, widths, widths.Lean));
            }
            return new Content(spans, runs.Select(r => Line(r.Font)).ToList(), 0, true);
        }
        var own = Widths(font);
        var extra = 0;
        if (shown.IsGeneralNumber && value.Kind == ValueKind.Number)
            extra = text.Length * own.DigitWidth - own.Width(text);
        foreach (var blank in shown.Blanks)
            extra += own.Width(blank) - own.Width(' ');
        return new Content([new TextSpan(text, own, own.Lean)], [(look.Above, look.Below)], extra, value.Kind == ValueKind.Text);
    }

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
    static List<TextLine> Lines(in Content content, int room) => TextLines.Break(content.Spans, room > 0 ? room : int.MaxValue);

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
                    width = Math.Max(width, (plain ??= new Fitting(sheet)).Column(r, cell.Column, cell));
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

    int Column(int row, int column, in Cell cell)
    {
        var look = LookOf(row, cell);
        var alignment = look.Format.Alignment;
        if (alignment.Horizontal == HorizontalAlignment.CenterContinuous || Merged(row, column) is { } range && range.LastColumn > range.Column)
            return 0;
        if (cell.Kind == ValueKind.Logical && look.Format.Control == CellControl.CheckBox)
            return Box(look.Format.Font) + Button(row, column, cell, HorizontalAlignment.General);
        if (ContentOf(row, column, cell, look) is not { } content)
            return 0;
        var digit = Widths(look.Format.Font).DigitWidth;
        var (above, below) = Zoomed(content.Line);
        if (look.Angle == Stacked)
            return Held(above + below - 2, digit);
        var indent = look.Angle == 0 ? sheet.Indent(alignment, zoom) : 0;
        if (look.Angle == 0 && (tables ??= sheet.StyledTables).Labels.Find(row, column) is { } label)
            indent = (pivotButton ??= PivotButton.OnScreen(sheet, zoom)).Beside((digit + 3) / 4).Indent(label, indent);
        indent += Icon(cell, look);
        var width = content.Width;
        if (look.Wraps && content.Wraps)
        {
            // A text turned upright wraps at the row's height, where the row has one set.
            var room = look.Angle switch
            {
                0 => Worksheet.Zoomed(sheet.OwnPixels(column), zoom) - Held(0, digit) - indent,
                90 when sheet.Cells.Row(row) is { } own && (own.Flags & RowFlags.CustomHeight) != 0 => (int)Math.Round(own.Height * zoom / 75, MidpointRounding.AwayFromZero) - Held(0, digit),
                _ => 0,
            };
            var lines = Lines(content, room);
            width = lines.Max(l => l.Width);
            (above, below) = Zoomed(content.Stacked(lines));
        }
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
        if (!(buttons ??= Sorting.Filtering.Buttons(sheet)).ContainsKey(Grid.Key(row, column)))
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

    /// <summary>The height in pixels a row has that is given none: what its cells need, or the sheet's own height for rows it holds nothing in.</summary>
    public int Row(int row) => sheet.Cells.Row(row) is { } line ? Fitted(line, row) : Unlisted;

    /// <summary>The height in pixels of the rows the sheet does not list: the one the sheet sets for them, else what the formats of its columns need.</summary>
    public int Unlisted => standard > 0 ? standard : unlisted ??= Fitted(null, 0);

    /// <summary>The pixels a row's cells need, the default row at least.</summary>
    public int Fitted(int row) => Fitted(sheet.Cells.Row(row), row);

    int Fitted(Row? line, int row)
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
        // Cells the sheet does not list have the format of their row or their column.
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
            Plain(LookOf(line.Style));
        else
        {
            foreach (var (first, last, look) in TallColumns)
            {
                if (line == null || Listed(line, first, last) <= last - first)
                    Plain(look);
            }
        }
        for (var k = 0; line != null && k < line.Count; k++)
        {
            ref readonly var cell = ref line.Cells[k];
            var look = LookOf(row, cell);
            var range = Merged(row, cell.Column);
            if (range is { } r && r.LastRow > r.Row)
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
            if (look.Angle == Stacked)
            {
                whole = Math.Max(whole, content.Spans.Sum(s => s.Text.EnumerateRunes().Count()) * (a + b) + 2);
                continue;
            }
            var width = content.Width;
            if (look.Wraps && content.Wraps && range == null)
            {
                var lines = Lines(content, look.Angle == 0 ? sheet.OwnPixels(cell.Column) - Held(0, digit) - sheet.Indent(look.Format.Alignment, 100) - Icon(cell, look) : 0);
                width = lines.Max(l => l.Width);
                (a, b) = content.Stacked(lines);
            }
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
    static int Listed(Row line, int first, int last)
    {
        var (from, to) = (line.Find(first), line.Find(last));
        return (to < 0 ? ~to : to + 1) - (from < 0 ? ~from : from);
    }
}

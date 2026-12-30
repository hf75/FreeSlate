using System.Collections.Concurrent;
using System.Xml.Linq;
using FreeSlate.Fonts;
using FreeSlate.Text;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// What a file of OpenDocument says of the widths of its columns and the heights of its rows, in points. A workbook keeps
/// whole pixels of the screen of the ones and quarters of them of the others, as Excel does. Where neither Excel nor this
/// engine wrote the file, it prints as the programs print it that write such files: in the sizes it says, while Excel's
/// pages are larger than what it shows (see <see cref="PrintMetrics"/>).
/// </summary>
sealed class SaidSizes
{
    /// <summary>The room at each side of a cell's text, where its style says nothing else: 0.35 millimeters.</summary>
    public const double Margin = 0.35 / 25.4 * 72;

    /// <summary>How far the stops of tabs stand apart, whatever the file says of them: 7.2 millimeters (measured with LibreOffice 26.8).</summary>
    public const double Stops = 7.2 / 25.4 * 72;

    readonly Dictionary<int, double> widths = [], heights = [];

    static int Quarters(double points) => (int)Math.Round(points * 16 / 3);

    public void Width(int pixels, double points) => widths.TryAdd(pixels, points);

    public void Height(double kept, double points) => heights.TryAdd(Quarters(kept), points);

    /// <summary>The points of a column so many pixels wide.</summary>
    public double WidthOf(int pixels) => widths.TryGetValue(pixels, out var points) ? points : pixels * 0.75;

    /// <summary>The points of a column of a sheet: what the file says of it while nothing has changed, for columns that differ by less than a pixel.</summary>
    public double WidthOf(Worksheet sheet, int column, int pixels) =>
        (Revision == null || sheet.Workbook.Revision == Revision) && Columns.TryGetValue(sheet, out var runs) && At(runs, column) is { First: >= 0 } said ? said.Points : WidthOf(pixels);

    /// <summary>The points of a row that is kept so high.</summary>
    public double HeightOf(double kept) => heights.TryGetValue(Quarters(kept), out var points) ? points : kept;

    /// <summary>The points of a row of a sheet: what the file says of it while nothing has changed, for rows that differ by less than a quarter of a pixel.</summary>
    public double HeightOf(Worksheet sheet, int row, double kept) =>
        (Revision == null || sheet.Workbook.Revision == Revision) && Heights.TryGetValue(sheet, out var runs) && At(runs, row) is { First: >= 0 } said ? said.Points : HeightOf(kept);

    /// <summary>The points the file says of a row, be it one that follows what it holds.</summary>
    public double Told(Worksheet sheet, int row, double kept) => Rows.TryGetValue(sheet, out var said) && At(said.Runs, row) is { First: >= 0, Points: > 0 } run ? run.Points : HeightOf(sheet, row, kept);

    /// <summary>
    /// What the file says of rows that follow what they hold, run by run of rows it says once, with how many of a sheet's columns
    /// count for what these need; and the state of the workbook this is from.
    /// </summary>
    public Dictionary<Worksheet, (int Columns, List<SaidRun> Runs)> Rows { get; } = [];

    /// <summary>What the file says of the heights of the other rows, run by run.</summary>
    public Dictionary<Worksheet, List<SaidRun>> Heights { get; } = [];

    /// <summary>What the file says of the widths of columns, run by run.</summary>
    public Dictionary<Worksheet, List<SaidRun>> Columns { get; } = [];

    /// <summary>The state of the workbook as it was read; null as long as it is being read.</summary>
    public int? Revision { get; set; }

    /// <summary>The cells whose formula gives nothing: they show nothing, where in Excel a formula gives 0 at least.</summary>
    public Dictionary<Worksheet, HashSet<(int Row, int Column)>> Nothing { get; } = [];

    /// <summary>What the file says of such a row; <see cref="SaidRun.None"/> where it says nothing, or once anything has changed.</summary>
    public SaidRun RowOf(Worksheet sheet, int row) => sheet.Workbook.Revision == Revision && Rows.TryGetValue(sheet, out var said) ? At(said.Runs, row) : SaidRun.None;

    static SaidRun At(List<SaidRun> runs, int line)
    {
        var (low, high) = (0, runs.Count - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            if (runs[middle].First > line)
                high = middle - 1;
            else if (runs[middle].Last < line)
                low = middle + 1;
            else
                return runs[middle];
        }
        return SaidRun.None;
    }

    /// <summary>The families to take one after the other for one a computer lacks.</summary>
    public Dictionary<string, List<string>> StandIns { get; set; } = [];

    readonly ConcurrentDictionary<(BookFonts Fonts, string Name), string> families = [];

    /// <summary>The family cells are shown in: the one their format names, else the first there is of those that stand in for it.</summary>
    public string Family(string name, BookFonts fonts) => families.GetOrAdd((fonts, name), key =>
    {
        bool Has(string? family) => family != null && key.Fonts.Resolver.TryResolveFamily(family, false, false) != null;
        return Has(key.Name) ? key.Name : (StandIns.GetValueOrDefault(key.Name) ?? []).Prepend(MetricTwins.OriginalOf(key.Name)).FirstOrDefault(Has) ?? key.Name;
    });

    /// <summary>What the styles of conditions say beside, by the sheet and the rule's rank on it.</summary>
    public Dictionary<(Worksheet Sheet, int Priority), SaidLook> Looks { get; } = [];

    /// <summary>What the style says that a condition gives a cell; null where none holds for it, and once anything has changed.</summary>
    public SaidLook? LookAt(Worksheet sheet, int row, int column) =>
        Looks.Count > 0 && sheet.Workbook.Revision == Revision && sheet.Conditions.RankAt(row, column) is { } rank ? Looks.GetValueOrDefault((sheet, rank)) : null;

    /// <summary>The room around the text of a cell, and whether the file says it: then an indent is part of it.</summary>
    public (SaidRoom Room, bool Known) RoomAt(Worksheet sheet, int row, int column)
    {
        var style = sheet.FormatIndex(row, column);
        return !Rooms.TryGetValue(style, out var room) ? (SaidRoom.Usual, false)
            : (LookAt(sheet, row, column)?.Over(room, sheet.Workbook.Styles.CellFormat(style).Alignment.Horizontal) ?? room, true);
    }

    /// <summary>The lines around a cell.</summary>
    public SaidBorder BorderAt(Worksheet sheet, int row, int column) =>
        Borders.GetValueOrDefault(sheet.FormatIndex(row, column)) is var border && LookAt(sheet, row, column) is { } look ? look.Over(border) : border;

    /// <summary>The room around the texts of cells by the index of their format. A format set since has the usual one.</summary>
    public Dictionary<int, SaidRoom> Rooms { get; } = [];

    /// <summary>The lines around cells by the index of their format, where it has any. Those of a format set since are as wide as Excel's.</summary>
    public Dictionary<int, SaidBorder> Borders { get; } = [];

    /// <summary>Keeps what a style says that a workbook's format has no word for; false where the format is that of another style already, which says something else.</summary>
    public bool Keep(int format, SaidRoom room, SaidBorder border)
    {
        if (!Rooms.TryAdd(format, room))
            return Rooms[format] == room && Borders.GetValueOrDefault(format) == border;
        if (border != default)
            Borders[format] = border;
        return true;
    }

    /// <summary>The formats of dates that stand in the order of the reader's language.</summary>
    public HashSet<string> Dates { get; set; } = [];

    /// <summary>The most decimals numbers without a format of their own show (style:decimal-places of the usual cell); below zero where the file says none.</summary>
    public int Decimals { get; set; } = -1;

    /// <summary>What a cell shows of a value, by the widths the file says of columns, paddings and letters, whatever the sheet is drawn on.</summary>
    public string Text(Worksheet sheet, NumberFormat format, in CellValue value, int row, int column, CellFormat style, CellFont font)
    {
        var (book, alignment) = (sheet.Workbook, style.Alignment);
        if (value.Kind == ValueKind.Number && value.Number == 0 && Nothing.TryGetValue(sheet, out var empty) && empty.Contains((row, column)) && book.Revision == Revision)
            return "";
        if (Dates.Contains(format.Code))
            format = NumberFormat.Parse(Ods.OdsNumberFormats.InOrder(format.Code, book.Culture));
        var widths = new SaidWidths(book.Styles.Face(font).Data, font.Size);
        var room = double.PositiveInfinity;
        var around = RoomAt(sheet, row, column) is (var said, true) ? said : SaidRoom.Usual with { Left = Margin + alignment.Indent * 10 };
        if (alignment.TextRotation == 0 && !alignment.ShrinkToFit)
        {
            room = -around.Left - around.Right;
            for (var (c, last) = (column, sheet.MergedAt(row, column)?.LastColumn ?? column); c <= last; c++)
                room += WidthOf(sheet, c, sheet.ColumnPixels(c));
        }
        return SaidText.Of(format, value, book.Culture, book.Date1904, room, widths.Exact, Decimals, around.Language);
    }

    /// <summary>
    /// How the controls of forms look in the program that wrote the file, as shapes, by the sheet and their number on it, and what
    /// each was when the file was read: one that has changed since looks as it does in Excel. Controls stand on whole pixels; Off is
    /// by how much their edges lie beside those in the file, in EMU.
    /// </summary>
    public Dictionary<(Worksheet Sheet, int Id), (XElement Shape, string State, (long Left, long Top, long Right, long Bottom) Off)> Controls { get; } = [];

    /// <summary>
    /// How the notes a sheet shows look in the program that wrote the file, by the sheet and by what the workbook keeps of each (<see cref="SheetNotes.State"/>): one that has changed since
    /// looks as it does in Excel.
    /// </summary>
    public Dictionary<(Worksheet Sheet, string State), SaidNote> Notes { get; } = [];

    /// <summary>What the file says of the sheets' headers and footers.</summary>
    public Dictionary<Worksheet, SaidPage> Pages { get; } = [];

    /// <summary>
    /// How far a font's letters reach above the baseline and below it, in shares of its size: as its horizontal header says, or
    /// its typographic metrics where the font asks for them, without any leading (measured with LibreOffice 26.8 and twelve fonts).
    /// </summary>
    public static (double Ascent, double Descent) Letters(FontData font) =>
        font.Typo is { Use: true } typo ? (typo.Ascender, typo.Descender)
        : font.Hhea is var hhea && hhea.Ascender + hhea.Descender > 0 ? (hhea.Ascender, hhea.Descender) : (font.WinAscent, font.WinDescent);
}

/// <summary>What a cell keeps free around its text, in points; an indent is part of it.</summary>
readonly record struct SaidRoom(double Left, double Top, double Right, double Bottom)
{
    public static SaidRoom Usual { get; } = new(SaidSizes.Margin, SaidSizes.Margin, SaidSizes.Margin, SaidSizes.Margin);

    /// <summary>
    /// Whether the file puts the text at the cell's bottom itself: paragraphs a cell has no room for are left out at the end where it
    /// says nothing of that, and cut off at the top where it does (measured with LibreOffice).
    /// </summary>
    public bool AtBottom { get; init; }

    /// <summary>The part of the room at the left or right that is the cell's indent.</summary>
    public double Indent { get; init; }

    /// <summary>The edge of its cell a slanted text goes with.</summary>
    public SaidEdge Edge { get; init; }

    /// <summary>Whether what the cell holds does not print (style:print-content); its fill and its lines do anyway (measured).</summary>
    public bool Unprinted { get; init; }

    /// <summary>The language of the separators in the cell's number where its format does not say it; 0 for none.</summary>
    public int Language { get; init; }
}

/// <summary>What a line around a cell is drawn with.</summary>
enum SaidPen { None, Solid, Dotted, Dashed, FineDashed, DashDot, DashDotDot, Double }

/// <summary>
/// A line around a cell as wide as the file says, in points. A double one is a line away from the cell, a room and a line at the
/// cell; the others have their first width alone.
/// </summary>
readonly record struct SaidLine(SaidPen Pen, double Outer, double Gap = 0, double Inner = 0)
{
    public double Width => Outer + Gap + Inner;

    /// <summary>How long the strokes of a broken line are and the rooms between them, in points, whatever its width (measured with LibreOffice 26.8); null for one that is not broken.</summary>
    public double[]? Strokes => Pen switch
    {
        SaidPen.Dotted => [0.5, 1],
        SaidPen.Dashed => [8, 2.5],
        SaidPen.FineDashed => [3, 1],
        SaidPen.DashDot => [8, 2.5, 2.5, 2.5],
        SaidPen.DashDotDot => [8, 2.5, 2.5, 2.5, 2.5, 2.5],
        _ => null,
    };
}

/// <summary>The lines around a cell, and across it, as the file says them.</summary>
readonly record struct SaidBorder(SaidLine Left, SaidLine Right, SaidLine Top, SaidLine Bottom, SaidLine Diagonal);

/// <summary>What a slanted text goes with (style:rotation-align): it stands within its cell, or moves along its own direction the further it is from an edge or the middle.</summary>
enum SaidEdge { Inside, Bottom, Top, Center }

/// <summary>A run of rows the file says once that follow what they hold, or of columns.</summary>
/// <param name="First">The first of them.</param>
/// <param name="Last">The last one.</param>
/// <param name="Points">How high, or wide, the file says each is.</param>
/// <param name="Named">How many cells the file names in each, from the first column on.</param>
readonly record struct SaidRun(int First, int Last, double Points, int Named)
{
    public static readonly SaidRun None = new(-1, -1, 0, 0);
}

/// <summary>What the file says of the room for a sheet's headers and footers, and the margins, in inches, the workbook keeps for them.</summary>
/// <param name="Most">How many pages the sheet takes at the most, across and down together; 0 where the file does not say.</param>
sealed record SaidPage(double Top, double Header, SaidBand Above, double Bottom, double Footer, SaidBand Below, int Most)
{
    /// <summary>Whether cells whose value is zero print; how the window shows them is said elsewhere.</summary>
    public bool Zeros { get; init; } = true;

    /// <summary>The paper's sides in millimeters, upright, where a workbook keeps the number of one that is as large to a millimeter.</summary>
    public (double Width, double Height)? Paper { get; init; }
}

/// <summary>
/// The room for headers or footers in points: how high they are, more where they need it unless that is <paramref name="Fixed"/>;
/// how much of it stays free towards the cells; how far they begin and end inside the page's margins.
/// </summary>
sealed record SaidBand(double Height, double Gap, double Left, double Right, bool Fixed)
{
    public static SaidBand None { get; } = new(0, 0, 0, 0, true);
}

/// <summary>
/// Rows or columns on paper in the sizes a file says: each is as many whole hundredths of a millimeter as its twentieths
/// of a point make, times the scale, and so they are added up before that is rounded to the printer's pixels (measured with
/// LibreOffice 26.8: 0.889 inches are 2257 of them, 1.23 centimeters 1229, 0.6 centimeters at 130 percent 599 times 1.3).
/// </summary>
/// <param name="points">How large a row or a column is; 0 for a hidden one.</param>
sealed class SaidLines(Func<int, double> points)
{
    readonly List<double> sizes = [];
    readonly Dictionary<int, List<double>> ends = [];

    /// <summary>The printer pixels a row or column takes at a percentage.</summary>
    public int Size(int line, int scale)
    {
        if (!ends.TryGetValue(scale, out var known))
            ends[scale] = known = [];
        while (known.Count <= line)
            known.Add((known.Count > 0 ? known[^1] : 0) + Hundredths(Points(known.Count), scale));
        return (int)(Pixels(known[line]) - (line > 0 ? Pixels(known[line - 1]) : 0));
    }

    /// <summary>Where a row or column begins at 100 percent and how large it is, in hundredths of a millimeter.</summary>
    public (double Start, double Size) Place(int line)
    {
        Size(line, 100);
        var known = ends[100];
        var start = line > 0 ? known[line - 1] : 0;
        return (start, known[line] - start);
    }

    readonly List<long> before = [0];

    /// <summary>
    /// Where a row or column begins at 100 percent for the objects over the cells, in whole hundredths of a millimeter: here the twentieths of a point are added up
    /// before that is rounded (measured).
    /// </summary>
    public double Edge(int line)
    {
        while (before.Count <= line)
            before.Add(before[^1] + Twips(before.Count - 1));
        return Math.Round(before[line] * 2540 / 1440.0, MidpointRounding.AwayFromZero);
    }

    /// <summary>The row or column a place lies in, given in such hundredths; on the edge of two it is in the second.</summary>
    /// <param name="near">One it is not far from.</param>
    /// <param name="last">The last there is.</param>
    public int Holding(double place, int near, int last)
    {
        place = Math.Round(place);
        while (near > 0 && Edge(near) > place)
            near--;
        while (near < last && Edge(near + 1) <= place)
            near++;
        return near;
    }

    double Points(int line)
    {
        while (sizes.Count <= line)
            sizes.Add(points(sizes.Count));
        return sizes[line];
    }

    /// <summary>The twentieths of a point a row or column has at 100 percent.</summary>
    public int Twips(int line) => (int)Math.Round(Points(line) * 20);

    /// <summary>The printer pixels a row or column counts for where a page's cells are centred: what is said, nothing cut off (measured).</summary>
    public double Exact(int line, int scale) => Size(line, scale) == 0 ? 0 : Math.Round(sizes[line] * 20) / 20 * Paper.Dpi / 72 * scale / 100;

    /// <summary>The hundredths of a millimeter so many points take at a percentage: at 100 percent whole ones.</summary>
    public static double Hundredths(double points, int scale) => Math.Floor(Math.Round(points * 20) * 2540 / 1440 + 1e-6) * scale / 100;

    static double Pixels(double hundredths) => Math.Round(hundredths * Paper.Dpi / 2540, MidpointRounding.AwayFromZero);
}

/// <summary>The widths of a font's characters in the size a file says, not in that of whole pixels, nor rounded to these one by one.</summary>
/// <param name="font">The font.</param>
/// <param name="size">Its size in pixels, with what is beyond the whole ones.</param>
sealed class SaidWidths(FontData font, double size) : FontWidths
{
    readonly Dictionary<int, double> known = [];

    public double Size { get; } = size;

    internal override bool IsExact => true;

    /// <summary>A tab shows nothing, unless the lines of its text are laid out one by one (<see cref="TextLines.Break(IReadOnlyList{TextSpan}, double, double)"/>).</summary>
    internal override double Exact(int character)
    {
        if (character == '\t')
            return 0;
        if (!known.TryGetValue(character, out var width))
            known[character] = width = (double)font.GlyphAdvance(font.GlyphFor(character)) / font.UnitsPerEm * Size;
        return width;
    }

    public override int Width(int character) => (int)Math.Round(Exact(character), MidpointRounding.AwayFromZero);

    public double Exact(string text)
    {
        var width = 0.0;
        for (var k = 0; k < text.Length; k++)
            width += Exact(char.IsHighSurrogate(text[k]) && k + 1 < text.Length ? char.ConvertToUtf32(text[k], text[++k]) : text[k]);
        return width;
    }

    /// <summary>The widths of a text's characters in whole pixels that add up to where each stands; that of a pair of surrogates on the first of them.</summary>
    public int[] Each(string text)
    {
        var widths = new int[text.Length];
        var (at, before) = (0.0, 0);
        for (var k = 0; k < text.Length; k++)
        {
            var paired = char.IsHighSurrogate(text[k]) && k + 1 < text.Length && char.IsLowSurrogate(text[k + 1]);
            at += text[k] is '\n' or '\r' ? 0 : Exact(paired ? char.ConvertToUtf32(text[k], text[k + 1]) : text[k]);
            var here = (int)Math.Round(at, MidpointRounding.AwayFromZero);
            (widths[k], before) = (here - before, here);
            if (paired)
                k++;
        }
        return widths;
    }
}

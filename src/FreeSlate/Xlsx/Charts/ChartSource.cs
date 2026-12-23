using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Charts;

/// <summary>How the categories of a series are kept: texts, numbers (and dates), or texts of several levels.</summary>
enum CategoryKind
{
    Texts,
    Numbers,
    Levels,
}

/// <summary>
/// What a chart makes of a range of cells, as Excel does (measured, questions/make/12-chart-data): which rows and columns
/// name the series and the categories, and whether the series are its rows or its columns.
/// </summary>
sealed class ChartSource
{
    public List<SeriesSource> Series { get; } = [];
    public CategoryKind Kind { get; private set; }
    public int Points { get; private set; }

    /// <summary>The number format of the categories where those are numbers; null without categories.</summary>
    public string? CategoryFormat { get; private set; }

    public string ValueFormat { get; private set; } = "General";
    public bool Dates { get; private set; }

    /// <param name="byRows">Whether the rows are the series; null for what Excel makes of the range's shape: the longer side has the points.</param>
    public static ChartSource Read(Worksheet home, string data, ChartKind kind, bool? byRows)
    {
        var (sheet, rows, columns) = Lines(home, data);
        CellValue At(int r, int c) => sheet[rows[r], columns[c]];
        bool Empty(int r, int c) => At(r, c).Kind == ValueKind.Empty;
        // A date names a category as a text does.
        bool Names(int r, int c) => At(r, c).Kind == ValueKind.Text || At(r, c).Kind == ValueKind.Number && sheet.Style(rows[r], columns[c]).NumberFormat(sheet.Workbook.Culture).IsDateTime;
        int headRows, headColumns;
        if (Empty(0, 0) && rows.Count > 1 && columns.Count > 1)
        {
            // The empty corner tells how many rows and columns of names there are.
            (headRows, headColumns) = (1, 1);
            while (headRows < rows.Count - 1 && Empty(headRows, 0))
                headRows++;
            while (headColumns < columns.Count - 1 && Empty(0, headColumns))
                headColumns++;
        }
        else
        {
            // A single row begins with the name of its series, if with any.
            headColumns = rows.Count == 1 && columns.Count > 1 && Names(0, 0) ? 1 : 0;
            while (headColumns < columns.Count - 1 && Enumerable.Range(1, rows.Count - 1).All(r => Names(r, headColumns) || Empty(r, headColumns)) && Enumerable.Range(1, rows.Count - 1).Any(r => Names(r, headColumns)))
                headColumns++;
            headRows = 0;
            while (headRows < rows.Count - 1 && Enumerable.Range(headColumns, columns.Count - headColumns).All(c => Names(headRows, c)))
                headRows++;
        }
        var (high, wide) = (rows.Count - headRows, columns.Count - headColumns);
        var inRows = byRows ?? high <= wide;
        var map = kind == ChartKind.RegionMap;
        if (map)
        {
            // The columns of a map are its series whatever the range's shape (measured: A1:E2 is a place and the values of four
            // series), and of several lines of names only the first has the places, the others words that color them as values do.
            inRows = byRows == true;
            (headRows, headColumns) = (inRows ? Math.Min(headRows, 1) : headRows, inRows ? headColumns : Math.Min(headColumns, 1));
            (high, wide) = (rows.Count - headRows, columns.Count - headColumns);
        }
        var found = new ChartSource { Points = inRows ? wide : high };
        string Reference(List<int> r, List<int> c) => ChartSource.Reference(sheet, r, c);
        var names = headRows > 0 ? rows[..headRows] : [];
        var sides = headColumns > 0 ? columns[..headColumns] : [];
        var (valueRows, valueColumns) = (rows[headRows..], columns[headColumns..]);
        // The lines that name the categories, and those that hold the series.
        var categories = inRows ? (names.Count > 0 ? Reference(names, valueColumns) : null) : sides.Count > 0 ? Reference(valueRows, sides) : null;
        var levels = inRows ? names.Count : sides.Count;
        var lines = inRows ? valueRows : valueColumns;
        string Values(int line) => inRows ? Reference([line], valueColumns) : Reference(valueRows, [line]);
        string? Name(int line) => inRows ? sides.Count > 0 ? Reference([line], sides) : null : names.Count > 0 ? Reference(names, [line]) : null;
        var first = categories != null ? inRows ? (names[0], valueColumns[0]) : (valueRows[0], sides[0]) : default;
        var start = 0;
        // The cell that names the categories, which only a map keeps.
        var corner = map && names.Count > 0 && sides.Count > 0 ? Reference([names[0]], [sides[0]]) : null;
        if ((ChartMarkup.IsScatter(kind) || map) && categories == null && lines.Count > 1)
        {
            // Pairs of numbers: the first line holds the x values; that of a map the places.
            categories = Values(lines[0]);
            corner = map ? Name(lines[0]) : null;
            first = inRows ? (lines[0], valueColumns[0]) : (valueRows[0], lines[0]);
            levels = 1;
            start = 1;
        }
        if (categories != null)
        {
            var cells = ChartCells.Of(home, categories)?.Read(false);
            var numbers = levels == 1 && cells is { HasText: false };
            found.Kind = levels > 1 ? CategoryKind.Levels : numbers ? CategoryKind.Numbers : CategoryKind.Texts;
            // Points have a format of their x values only where those are numbers.
            found.CategoryFormat = numbers ? cells!.FirstFormat : ChartMarkup.IsScatter(kind) ? null : "General";
            found.Dates = numbers && cells!.AreDates;
        }
        found.ValueFormat = lines.Count > start ? sheet.Style(inRows ? lines[start] : valueRows[0], inRows ? valueColumns[0] : lines[start]).NumberFormatCode : "General";
        var bubbles = kind is ChartKind.Bubble or ChartKind.Bubble3D;
        // A map colors its places by words where the first series holds some.
        var words = map && lines.Count > start && (inRows ? sheet[lines[start], valueColumns[0]] : sheet[valueRows[0], lines[start]]).Kind == ValueKind.Text;
        for (var i = start; i < lines.Count; i += bubbles ? 2 : 1)
            found.Series.Add(new SeriesSource(Values(lines[i]), Name(lines[i]), categories, bubbles && i + 1 < lines.Count ? Values(lines[i + 1]) : null, found.Kind) { CategoryName = corner, Words = words });
        return found;
    }

    /// <summary>The source of a chart whose series are known: the formats of its axes are those of the first cells.</summary>
    public static ChartSource Of(Worksheet home, IEnumerable<SeriesSource> series)
    {
        var found = new ChartSource();
        found.Series.AddRange(series);
        if (found.Series.Count == 0)
            return found;
        var first = found.Series[0];
        found.Kind = first.Kind;
        if (Cells(home, first.Values) is var (sheet, range))
        {
            found.Points = (int)Math.Min(range.Count, 1 << 16);
            found.ValueFormat = sheet.Style(range.Row, range.Column).NumberFormatCode;
        }
        if (first.Categories is { } categories && ChartCells.Of(home, categories)?.Read(false) is { } cells)
        {
            var numbers = found.Kind == CategoryKind.Numbers && !cells.HasText;
            found.CategoryFormat = numbers ? cells.FirstFormat : "General";
            found.Dates = numbers && cells.AreDates;
        }
        return found;
    }

    /// <summary>The first area a reference of a chart names; null for one that names no cells.</summary>
    public static (Worksheet Sheet, RangeRef Range)? Cells(Worksheet home, string formula)
    {
        var (prefix, address) = ChartValues.SheetOf(ChartValues.Split(formula.Trim().TrimStart('=').Trim('(', ')'))[0]);
        var sheet = prefix is null or "[0]" ? home : home.Workbook.Sheet(prefix);
        return sheet is { HasCells: true } && RangeRef.TryParse(address, out var range) ? (sheet, range) : null;
    }

    /// <summary>A reference as a chart keeps it, from one as a user writes it: B2:B5 on this sheet, Data!B2:B5, a defined name.</summary>
    public static string Absolute(Worksheet home, string reference)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(reference);
        var text = reference.Trim().TrimStart('=').Trim();
        if (text.Length > 1 && text[0] == '(' && text[^1] == ')')
            text = text[1..^1];
        var areas = new List<string>();
        foreach (var part in ChartValues.Split(text))
        {
            var (prefix, address) = ChartValues.SheetOf(part);
            var sheet = prefix is null or "[0]" ? home : home.Workbook.Sheet(prefix) ?? throw new ArgumentException($"The workbook has no sheet {prefix}.", nameof(reference));
            if (RangeRef.TryParse(address, out var range))
                areas.Add(sheet.Absolute(Worksheet.Checked(range)));
            else if (home.Workbook.Names.FirstOrDefault(n => n.Name.Equals(address, StringComparison.OrdinalIgnoreCase) && (n.Sheet == null || n.Sheet == sheet)) is { } name)
                areas.Add((name.Sheet != null ? Culture.EnUS.SheetName(name.Sheet.Name) : "[0]") + "!" + name.Name);
            else
                throw new ArgumentException($"'{part}' names no cells.", nameof(reference));
        }
        return areas.Count == 1 ? areas[0] : $"({string.Join(",", areas)})";
    }

    /// <summary>How the categories a reference names are kept: texts where one of the cells holds one, else numbers; levels where it takes in several lines.</summary>
    public static CategoryKind KindOf(Worksheet home, string categories) => ChartCells.Of(home, categories) is not { } cells ? CategoryKind.Texts
        : cells.IsBlock ? CategoryKind.Levels : cells.Read(false).HasText ? CategoryKind.Texts : CategoryKind.Numbers;

    /// <summary>A reference as a chart keeps it whose cells stand in one line, as Excel wants those of names, values, sizes and labels.</summary>
    public static string Line(Worksheet home, string reference)
    {
        var formula = Absolute(home, reference);
        if (ChartCells.Of(home, formula) is { HasBlock: true })
            throw new InvalidOperationException("The cells of a name, of values, sizes and labels stand in one row or in one column.");
        return formula;
    }

    /// <summary>Rows and columns of cells as a chart names them: Sheet1!$B$2:$C$5, areas apart in brackets.</summary>
    static string Reference(Worksheet sheet, List<int> rows, List<int> columns)
    {
        static List<(int First, int Last)> Runs(List<int> lines)
        {
            var runs = new List<(int First, int Last)>();
            foreach (var line in lines)
            {
                if (runs.Count > 0 && runs[^1].Last + 1 == line)
                    runs[^1] = (runs[^1].First, line);
                else
                    runs.Add((line, line));
            }
            return runs;
        }
        var areas = Runs(rows).SelectMany(r => Runs(columns).Select(c => sheet.Absolute(new RangeRef(r.First, c.First, r.Last, c.Last)))).ToList();
        return areas.Count == 1 ? areas[0] : $"({string.Join(",", areas)})";
    }

    /// <summary>
    /// The rows and columns a reference takes in, areas beside one another (A1:A5,C1:C5) or beneath one another as one;
    /// whole columns and rows only as far as the sheet has cells.
    /// </summary>
    static (Worksheet Sheet, List<int> Rows, List<int> Columns) Lines(Worksheet home, string data)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(data);
        var text = data.Trim().TrimStart('=');
        if (text.Length > 1 && text[0] == '(' && text[^1] == ')')
            text = text[1..^1];
        var sheet = home;
        var areas = new List<RangeRef>();
        foreach (var part in ChartValues.Split(text))
        {
            var (prefix, address) = ChartValues.SheetOf(part);
            if (prefix != null)
                sheet = home.Workbook.Sheet(prefix) ?? throw new ArgumentException($"The workbook has no sheet {prefix}.", nameof(data));
            RangeRef range;
            if (prefix == null && home.Workbook.Tables.FirstOrDefault(t => t.Name.Equals(address, StringComparison.OrdinalIgnoreCase)) is { } table)
                (sheet, range) = (table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows });
            else if (!RangeRef.TryParse(address, out range))
                throw new ArgumentException($"'{part}' names no cells.", nameof(data));
            if ((range.IsWholeColumns || range.IsWholeRows) && sheet.UsedRange is { } used)
                range = new RangeRef(range.Row, range.Column, Math.Min(range.LastRow, used.LastRow), Math.Min(range.LastColumn, used.LastColumn));
            areas.Add(range);
        }
        static List<int> Run(int first, int last) => [.. Enumerable.Range(first, last - first + 1)];
        if (areas.TrueForAll(a => a.Row == areas[0].Row && a.LastRow == areas[0].LastRow))
            return (sheet, Run(areas[0].Row, areas[0].LastRow), [.. areas.SelectMany(a => Run(a.Column, a.LastColumn))]);
        if (areas.TrueForAll(a => a.Column == areas[0].Column && a.LastColumn == areas[0].LastColumn))
            return (sheet, [.. areas.SelectMany(a => Run(a.Row, a.LastRow))], Run(areas[0].Column, areas[0].LastColumn));
        throw new ArgumentException("The areas of a chart's data stand beside or beneath one another, as high or as wide as one another.", nameof(data));
    }
}

using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// The cells a chart's reference leads to: those that hold something with their places among all that show. A reference may
/// name areas apart, whole columns, or a defined name, which stands for cells, works them out (OFFSET) or gives values itself.
/// </summary>
sealed class ChartCells
{
    /// <summary>A cell that holds something.</summary>
    /// <param name="Index">Its place among all cells that show, the empty ones counted as well.</param>
    /// <param name="Format">The code of its number format.</param>
    public readonly record struct Held(int Index, CellValue Value, Worksheet? Sheet, int Row, int Column, string Format);

    /// <summary>More cells than are looked at: as many as a column has.</summary>
    const int Most = Grid.Rows;

    /// <summary>A rectangle of cells, or the values a name gives.</summary>
    sealed record Area(Worksheet Sheet, RangeRef Range, CellValue[,]? Values);

    readonly List<Area> areas;

    ChartCells(List<Area> areas) => this.areas = areas;

    /// <summary>How many cells show, with those that are empty.</summary>
    public int Count { get; private set; }

    /// <summary>How many of them lie within what the sheet uses.</summary>
    public int Used { get; private set; }

    public List<Held> Filled { get; } = [];

    /// <summary>
    /// The number format of the whole: that of the second cell (measured with sixty-eight patterns of formats: 0.00 for one of
    /// 0%, 0.00, 0%, 0%, and of one cell its own), whatever the others have.
    /// </summary>
    public string Format { get; private set; } = "General";

    /// <summary>The number format of the first cell, which axes take.</summary>
    public string FirstFormat { get; private set; } = "General";

    /// <summary>Whether a cell holds a text, or an entity, a link or a picture, which are called by theirs.</summary>
    public bool HasText => Filled.Exists(h => h.Value is { Kind: ValueKind.Text } or { Kind: ValueKind.Error, Rich: { Kind: not RichKind.Error } });

    /// <summary>The cells a reference names; null for one that leads to none: a sheet that is gone, another workbook, an error.</summary>
    /// <param name="sheet">The sheet the chart lies on, whose names a reference may use.</param>
    public static ChartCells? Of(Worksheet sheet, string? formula)
    {
        var areas = new List<Area>();
        return formula != null && Add(areas, sheet, formula, 0) && areas.Count > 0 ? new ChartCells(areas) : null;
    }

    static bool Add(List<Area> areas, Worksheet sheet, string formula, int depth)
    {
        var text = formula.Trim();
        if (text.StartsWith('='))
            text = text[1..].Trim();
        while (text.Length > 1 && text[0] == '(' && text[^1] == ')')
            text = text[1..^1].Trim();
        foreach (var part in ChartValues.Split(text))
        {
            var (prefix, address) = ChartValues.SheetOf(part);
            // [0] is the workbook itself, before a name of its own.
            var target = prefix is not (null or "[0]") ? sheet.Workbook.Sheet(prefix) : sheet;
            if (target == null)
                return false;
            if (RangeRef.TryParse(address, out var range))
            {
                if (!target.HasCells)
                    return false;
                areas.Add(new Area(target, range, null));
                continue;
            }
            if (depth > 4 || areas.Count > 1 << 12 || ChartValues.Named(sheet.Workbook, prefix != null ? target : sheet, address) is not { } named)
                return false;
            if (!Add(areas, target, named, depth + 1) && !Work(areas, target, named))
                return false;
        }
        return true;
    }

    /// <summary>What a name gives that calculates: cells, or values of its own (=Sheet1!$C$2:$C$4*2).</summary>
    static bool Work(List<Area> areas, Worksheet sheet, string formula)
    {
        var home = sheet.HasCells ? sheet : sheet.Workbook.Sheets.FirstOrDefault(s => s.HasCells);
        if (home == null || Formulas.FormulaParser.TryParse(formula, 0, 0) is not { } parsed)
            return false;
        try
        {
            if (sheet.Workbook.Calculator.Refer(parsed, home, 0, 0) is { } cells)
            {
                areas.Add(new Area(cells.Sheet, cells.Range, null));
                return true;
            }
            var values = sheet.Workbook.EvaluateArray(formula, home);
            // An error is what a reference that no longer leads anywhere gives.
            if (values is { Length: 1 } && values[0, 0].Kind == ValueKind.Error)
                return false;
            areas.Add(new Area(home, new RangeRef(0, 0, values.GetLength(0) - 1, values.GetLength(1) - 1), values));
            return true;
        }
        catch (Exception exception) when (exception is Formulas.FormulaException or FormatException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            return false;
        }
    }

    /// <summary>Whether the cells run down a column; null for a single one.</summary>
    public bool? Down => areas[0].Range is var range && range.LastRow > range.Row ? true : range.LastColumn > range.Column ? false : areas.Count > 1 ? areas[1].Range.Row != range.Row : null;

    /// <summary>Whether the cells take in several rows and several columns: levels of names, where they name points.</summary>
    public bool IsBlock => areas.Exists(a => a.Range.Row != areas[0].Range.Row || a.Range.LastRow != a.Range.Row) && areas.Exists(a => a.Range.Column != areas[0].Range.Column || a.Range.LastColumn != a.Range.Column);

    /// <summary>Whether one of the areas is several rows high and several columns wide.</summary>
    public bool HasBlock => areas.Exists(a => a.Range.LastRow > a.Range.Row && a.Range.LastColumn > a.Range.Column);

    /// <summary>Whether the cells are one area of a sheet.</summary>
    public bool IsPlain => areas is [{ Values: null }];

    /// <summary>The places of the cells, row by row: of one line those along it, of a block those of its rows.</summary>
    public IEnumerable<(Worksheet Sheet, int Row, int Column)> Places()
    {
        foreach (var (sheet, range, _) in areas)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                    yield return (sheet, r, c);
            }
        }
    }

    /// <summary>The lines of cells, beside one another where they run down.</summary>
    public int Lines(bool down) => areas[0].Range is var range && down ? range.Columns : range.Rows;

    /// <summary>Whether a line of the cells is hidden itself: the column of cells that run down.</summary>
    public bool Hides(bool down, int line = 0) =>
        areas.TrueForAll(a => a.Values == null && (down ? HidesColumn(a.Sheet, a.Range.Column + line) : HidesRow(a.Sheet, a.Range.Row + line)));

    /// <summary>Whether the column or row the cells lie in is hidden: one of several cells that are hidden leaves the others.</summary>
    public bool IsHidden => Down is { } down ? Hides(down) : Hides(true) || Hides(false);

    static bool HidesColumn(Worksheet sheet, int column) => sheet.ColumnPixels(column) == 0;

    static bool HidesRow(Worksheet sheet, int row) => sheet.Cells.Row(row) is { } stored ? (stored.Flags & RowFlags.Hidden) != 0 : sheet.Cells.HidesNew;

    /// <summary>Reads the cells.</summary>
    /// <param name="visibleOnly">Whether those of hidden rows and columns are left out.</param>
    /// <param name="line">The one of several lines beside one another; none for all cells row by row.</param>
    public ChartCells Read(bool visibleOnly, bool down = true, int line = -1)
    {
        var read = new ChartCells(areas);
        long count = 0;
        foreach (var area in areas)
        {
            var (sheet, range) = (area.Sheet, area.Range);
            if (line >= 0)
                range = down ? new RangeRef(range.Row, range.Column + line, range.LastRow, range.Column + line) : new RangeRef(range.Row + line, range.Column, range.Row + line, range.LastColumn);
            if (area.Values is { } values)
            {
                for (var r = range.Row; r <= range.LastRow; r++)
                {
                    for (var c = range.Column; c <= range.LastColumn; c++, count++)
                    {
                        if (values[r, c].Kind != ValueKind.Empty && count < Most)
                            read.Filled.Add(new Held((int)count, values[r, c], null, r, c, "General"));
                    }
                }
                read.Used = (int)Math.Min(count, Most);
                continue;
            }
            var used = sheet.UsedRange is { } all ? all : new RangeRef(0, 0, 0, 0);
            var columns = new List<int>();
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (!visibleOnly || !HidesColumn(sheet, c))
                    columns.Add(c);
            }
            if (columns.Count == 0)
                continue;
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                // Beyond the rows the sheet keeps no row is hidden on its own, and none holds anything.
                if (count > 1 && r > used.LastRow && r >= sheet.Cells.RowCount)
                {
                    if (!visibleOnly || !sheet.Cells.HidesNew)
                        count += (long)(range.LastRow - r + 1) * columns.Count;
                    break;
                }
                if (visibleOnly && HidesRow(sheet, r))
                    continue;
                for (var k = 0; k < columns.Count && count + k < 2; k++)
                {
                    read.Format = Code(sheet, r, columns[k]);
                    if (count + k == 0)
                        read.FirstFormat = read.Format;
                }
                for (var k = 0; k < columns.Count && columns[k] <= used.LastColumn && count + k < Most; k++)
                {
                    var value = sheet[r, columns[k]];
                    if (value.Kind != ValueKind.Empty)
                        read.Filled.Add(new Held((int)count + k, value, sheet, r, columns[k], Code(sheet, r, columns[k])));
                }
                count += columns.Count;
                if (r <= used.LastRow)
                    read.Used = (int)Math.Min(count, Most);
            }
        }
        read.Count = (int)Math.Min(count, Most);
        return read;
    }

    /// <summary>The number format of a cell; a file may name the general one in capitals.</summary>
    static string Code(Worksheet sheet, int row, int column) => sheet.Style(row, column).NumberFormatCode is var code && code.Equals("General", StringComparison.OrdinalIgnoreCase) ? "General" : code;

    /// <summary>What a cell shows, as charts write it.</summary>
    public static string Text(in Held held, Workbook book) => held.Value.Kind switch
    {
        ValueKind.Text => held.Value.Text,
        _ when held.Sheet is { } sheet => sheet.Called(held.Row, held.Column),
        _ => book.Styles.Format(0, book.Culture).Format(held.Value, book.Culture, book.Date1904).Text,
    };

    /// <summary>
    /// Whether what names the points is all dates, by which an axis becomes one of dates (measured: one number among them that
    /// shows as such, and it is one of words). Times of a day alone are none.
    /// </summary>
    public bool AreDates => Filled.Count > 0 && Filled.TrueForAll(h => h.Value.Kind == ValueKind.Number && h.Sheet != null) && Filled.Select(h => h.Format).Distinct().All(Formulas.BroughtFormat.IsDate);

    /// <summary>The sheets the cells lie on.</summary>
    public IEnumerable<Worksheet> Sheets => areas.Select(a => a.Sheet);
}

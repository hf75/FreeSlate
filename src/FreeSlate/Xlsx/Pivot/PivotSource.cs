using System.Globalization;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The source of a pivot cache as the workbook's sheets hold it now: its fields, named by the headers in its first row,
/// and their values, record by record.
/// </summary>
sealed partial class PivotSource
{
    internal const string NoList = "The PivotTable field name is not valid. To create a PivotTable report, you must use data that is organized as a list with labeled columns.";
    internal const string NoReference = "The source of the PivotTable report is no range, table or name of the workbook.";
    internal const string Outside = "The source of the PivotTable report is not in the workbook: a refresh would need its data.";

    /// <summary>The fields' names, each once (letters in either case alike).</summary>
    public required string[] Names { get; init; }

    /// <summary>For each field its value in each record.</summary>
    public required PivotValue[][] Values { get; init; }

    /// <summary>For each field the number format of its values.</summary>
    public required int[] Formats { get; init; }

    public required int Count { get; init; }

    /// <summary>Reads what a cache takes its records from.</summary>
    /// <param name="unnamed">What a column is called that has no header, by its number in the sheet; none may be without one where this is null, as in Excel.</param>
    /// <exception cref="InvalidOperationException">The source is outside the workbook, is not there, or is no list.</exception>
    public static PivotSource Read(PivotCache cache, Func<int, string>? unnamed = null)
    {
        if (cache.SourceKind == PivotSourceKind.Consolidation)
            return cache.HasRangesOutside ? throw new InvalidOperationException(Outside) : Consolidated(cache);
        var (sheet, range) = Find(cache);
        return Read(sheet, range, unnamed);
    }

    /// <summary>Where a cache's source lies now.</summary>
    internal static (Worksheet Sheet, RangeRef Range) Find(PivotCache cache)
    {
        var book = cache.Workbook;
        var sheet = cache.SourceSheet is { } named ? book.Sheet(named) : null;
        switch (cache.SourceKind)
        {
            case PivotSourceKind.Range:
                if (sheet is not { HasCells: true } || cache.SourceRange is not { } range)
                    throw new InvalidOperationException(NoReference);
                return (sheet, range);
            case PivotSourceKind.Table or PivotSourceKind.Name:
                return Named(book, cache.SourceName!, sheet) ?? throw new InvalidOperationException(NoReference);
            default:
                throw new InvalidOperationException(Outside);
        }
    }

    /// <summary>The cells a table's or a defined name stands for; null where it stands for none.</summary>
    public static (Worksheet Sheet, RangeRef Range)? Named(Workbook book, string name, Worksheet? scope)
    {
        if (book.Tables[name] is { } table)
            return (table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows });
        // A name may stand for a formula that gives a range (OFFSET); a table's part is written like one ("Sales[#All]").
        var sheet = scope is { HasCells: true } ? scope : book.Sheets.FirstOrDefault(s => s.HasCells);
        double? Ask(string function)
        {
            try
            {
                var value = book.Evaluate($"={function}({name})", sheet);
                return value.IsNumber ? value.Number : null;
            }
            catch (Exception e) when (e is FormatException or NotSupportedException or InvalidOperationException)
            {
                return null;
            }
        }
        if (Ask("AREAS") is not 1 || Ask("_xlfn.SHEET") is not { } number || Ask("ROW") is not { } row || Ask("COLUMN") is not { } column
            || Ask("ROWS") is not { } rows || Ask("COLUMNS") is not { } columns || number < 1 || number > book.Sheets.Count)
            return null;
        var top = (int)row - 1;
        var left = (int)column - 1;
        return (book.Sheets[(int)number - 1], new RangeRef(top, left, top + (int)rows - 1, left + (int)columns - 1));
    }

    /// <summary>
    /// Reads a range: the headers of its first row and the records below them. Rows below the last one the sheet uses
    /// count as one blank record together (measured: A1:C20 and A:C over seven rows both have six records and a blank one).
    /// </summary>
    public static PivotSource Read(Worksheet sheet, RangeRef range, Func<int, string>? unnamed = null)
    {
        if (range.Rows < 2)
            throw new InvalidOperationException("A PivotTable report needs a row of headers and at least one row of data below it.");
        var book = sheet.Workbook;
        sheet.Load();
        var styles = book.Styles;
        var names = new string[range.Columns];
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var c = 0; c < names.Length; c++)
        {
            var value = sheet[range.Row, range.Column + c];
            var text = value.IsText ? value.Text : sheet.Called(range.Row, range.Column + c);
            if (text.Length == 0)
                text = unnamed?.Invoke(range.Column + c) ?? throw new InvalidOperationException(NoList);
            names[c] = Unique(text, taken);
            taken.Add(names[c]);
        }
        var used = Math.Max(sheet.UsedRange?.LastRow ?? 0, range.Row);
        var last = Math.Min(range.LastRow, used);
        var count = last - range.Row + (range.LastRow > last ? 1 : 0);
        var values = new PivotValue[names.Length][];
        for (var c = 0; c < values.Length; c++)
            values[c] = new PivotValue[count];
        // A field has the number format all its cells have, the blank ones too, else none (measured with 1,793 fields).
        var formats = new int?[names.Length];
        void Formatted(int c, int style)
        {
            var format = styles.CellFormat(style).NumberFormatId;
            // A code that is a built-in format's own under another number.
            if (format >= 164)
                format = styles.EnsureNumberFormat(styles.Code(format));
            formats[c] = formats[c] is { } common && common != format ? 0 : format;
        }
        var dates = new Dictionary<int, bool>();
        for (var row = range.Row + 1; row <= last; row++)
        {
            for (var c = 0; c < values.Length; c++)
            {
                if (!sheet.Cells.TryGet(row, range.Column + c, out var cell))
                {
                    Formatted(c, sheet.StyleIndex(row, range.Column + c));
                    continue;
                }
                Formatted(c, cell.Style);
                if (cell.Kind == ValueKind.Empty)
                    continue;
                // Entities, links and pictures by their texts. Excel tells two entities of one text apart, and its labels hold the
                // entities themselves (measured), which a cache of a file has no place for: it keeps them as Berlin2 and Berlin3.
                var value = cell.Kind == ValueKind.Error && cell.Rich is { Kind: not RichKind.Error } thing ? PivotValue.FromText(RichShown.Text(thing, book.Culture, book.Date1904)) : PivotValue.FromCell(cell.Value);
                if (value.Kind == PivotValueKind.Number && value.Number is >= 0 and < LastDay)
                {
                    if (!dates.TryGetValue(cell.Style, out var date))
                        dates[cell.Style] = date = styles.Format(styles.CellFormat(cell.Style).NumberFormatId, book.Culture).IsDateTime;
                    if (date)
                        value = PivotValue.FromDate(value.Number);
                }
                values[c][row - range.Row - 1] = value;
            }
        }
        for (var c = 0; c < formats.Length && range.LastRow > last; c++)
            Formatted(c, sheet.StyleIndex(last + 1, range.Column + c));
        return new PivotSource { Names = names, Values = values, Formats = [.. formats.Select(f => f ?? 0)], Count = count };
    }

    const double LastDay = 2_958_466;

    /// <summary>A name with the smallest number that makes it one not taken yet (Amount, Amount2, Amount3).</summary>
    internal static string Unique(string name, ICollection<string> taken, int from = 2)
    {
        if (!taken.Contains(name))
            return name;
        for (var n = from; ; n++)
        {
            var made = name + n.ToString(CultureInfo.InvariantCulture);
            if (!taken.Contains(made))
                return made;
        }
    }
}

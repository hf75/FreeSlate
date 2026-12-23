using System.Globalization;

namespace FreeSlate.Xlsx.Pivot;

// Several ranges read as one list, as Excel consolidates them: cross tables with the names of their rows in the first
// column and those of their columns in the first row (measured: tests/corpus/xlsx/questions/make, p9; the comments name
// its blocks).
sealed partial class PivotSource
{
    /// <summary>Whether every field lists its values as items: those of consolidated ranges do, the values too.</summary>
    public bool Shared { get; init; }

    /// <summary>The most values the engine reads from ranges at once: a file may name whole sheets.</summary>
    const int MostRecords = 1 << 24;

    /// <summary>
    /// Reads the ranges a cache consolidates: a record for each cell of them that is no label, row by row, blank ones as
    /// well, with the names of its row and its column, its value, and the range's item in each of the filters.
    /// </summary>
    static PivotSource Consolidated(PivotCache cache)
    {
        var (book, ranges) = (cache.Workbook, cache.Ranges);
        var pages = ranges.Count == 0 ? 0 : ranges.Max(r => r.Items.Count);
        var areas = ranges.Select(r => Area(book, cache, r.Source)).ToList();
        // Refused by Excel: "a range of labels alone", "a range of headers alone".
        if (areas.Exists(a => a.Range.Rows < 2 || a.Range.Columns < 2))
            throw new InvalidOperationException("A range to be consolidated holds names in its first column and its first row, and values beside them: it needs two rows and two columns at least.");
        var count = areas.Sum(a => (long)(a.Range.Rows - 1) * (a.Range.Columns - 1));
        if (count > MostRecords)
            throw new InvalidOperationException("The ranges to be consolidated hold more values than can be read.");
        var values = new PivotValue[3 + pages][];
        for (var f = 0; f < values.Length; f++)
            values[f] = new PivotValue[count];
        var dates = new Dictionary<int, bool>();
        var record = 0;
        for (var i = 0; i < areas.Count; i++)
        {
            var (sheet, range) = areas[i];
            sheet.Load();
            var headers = new PivotValue[range.Columns];
            for (var c = 1; c < headers.Length; c++)
                headers[c] = Read(sheet, range.Row, range.Column + c, dates);
            var items = Enumerable.Range(0, pages).Select(p => p < ranges[i].Items.Count && ranges[i].Items[p] is { Length: > 0 } item ? PivotValue.FromText(item) : default).ToArray();
            for (var r = 1; r < range.Rows; r++)
            {
                var name = Read(sheet, range.Row + r, range.Column, dates);
                for (var c = 1; c < headers.Length; c++, record++)
                {
                    (values[0][record], values[1][record], values[2][record]) = (name, headers[c], Read(sheet, range.Row + r, range.Column + c, dates));
                    for (var p = 0; p < pages; p++)
                        values[3 + p][record] = items[p];
                }
            }
        }
        // The fields keep the names they were given in the language of the one who made them.
        var words = PivotWords.For(book.Culture);
        var names = new[] { words.Row, words.Column, words.Value }.Concat(Enumerable.Range(1, pages).Select(p => string.Format(CultureInfo.InvariantCulture, words.Page, p))).ToArray();
        var known = cache.Fields.Where(f => f.IsDatabaseField).Select(f => f.Name).ToList();
        for (var f = 0; f < names.Length && f < known.Count; f++)
            names[f] = known[f];
        return new PivotSource { Names = names, Values = values, Formats = new int[names.Length], Count = (int)count, Shared = true };
    }

    /// <summary>
    /// The cells of a range to be consolidated: "North!A1:D4", or what a name stands for. The name of a table stands for its
    /// data here, without its headers ("names of ranges": the first record of the table gives the names of the columns).
    /// </summary>
    static (Worksheet Sheet, RangeRef Range) Area(Workbook book, PivotCache cache, string source)
    {
        if (book.Tables[source] is { } table)
            return (table.Sheet, table.DataRange);
        var bang = source.LastIndexOf('!');
        if (RangeRef.TryParse(source.AsSpan(bang + 1), out var range))
        {
            // Refused by Excel, which reads whole columns as the source of a table ("whole columns").
            if (range.IsWholeColumns || range.IsWholeRows)
                throw new InvalidOperationException("Whole columns and rows cannot be consolidated.");
            var sheet = bang < 0 ? cache.PivotTables is [var first, ..] ? first.Sheet : null : book.Sheet(source[..bang].Trim('\'').Replace("''", "'", StringComparison.Ordinal));
            return (sheet is { HasCells: true } ? sheet : throw new InvalidOperationException(NoReference), range);
        }
        return Named(book, source, null) ?? throw new InvalidOperationException(NoReference);
    }

    /// <summary>A cell's value as a cache keeps it: a number under the format of a date is a date.</summary>
    static PivotValue Read(Worksheet sheet, int row, int column, Dictionary<int, bool> dates)
    {
        if (!sheet.Cells.TryGet(row, column, out var cell) || cell.Kind == ValueKind.Empty)
            return default;
        var value = PivotValue.FromCell(cell.Value);
        if (value.Kind != PivotValueKind.Number || value.Number is not (>= 0 and < LastDay))
            return value;
        var styles = sheet.Workbook.Styles;
        // The formats of all sheets are the workbook's.
        if (!dates.TryGetValue(cell.Style, out var date))
            dates[cell.Style] = date = styles.Format(styles.CellFormat(cell.Style).NumberFormatId, sheet.Workbook.Culture).IsDateTime;
        return date ? PivotValue.FromDate(value.Number) : value;
    }
}

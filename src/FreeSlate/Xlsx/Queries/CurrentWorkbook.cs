using System.Globalization;
using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What the workbook a query lives in gives it (Excel.CurrentWorkbook()): its tables and named ranges with their names and
/// contents. Measured: the tables come first, then the names, those of a sheet with its name before theirs (Data!Box); a
/// name of a constant is left out. A table has the columns its headers name, a range Column1, Column2 …, all of any type. A
/// number the cell shows as a date is a date with its time, an empty cell is null, an error an error, and a table without
/// rows has one of nulls. (Hidden names are listed by Excel too, but their contents are an error there; here they are left out.)
/// </summary>
static class CurrentWorkbook
{
    static readonly MKeys Keys = MKeys.Of("Content", "Name");
    static readonly MFunctionType Signature = new(MKeys.Empty, [], 0, MType.Table);

    /// <summary>The function the queries call.</summary>
    public static MFunction Function(Workbook book) => MFunction.Of(Signature, _ => Contents(book));

    static MTable Contents(Workbook book)
    {
        var rows = new List<MRecord>();
        void Add(string name, Func<MValue> content) => rows.Add(new MRecord(Keys, MDelayed.Of(content), MText.Of(name)));
        foreach (var table in book.Tables)
            Add(table.Name, () => Content(table.Sheet, table.DataRange, [.. table.Columns.Select(c => c.Name)]));
        foreach (var name in book.Names)
        {
            if (!name.Hidden && !name.IsBuiltIn && Places.Read(book, name.Formula, name.Sheet) is var (sheet, range))
                Add(name.ToString(), () => Content(sheet, range, [.. Enumerable.Range(1, range.Columns).Select(i => "Column" + i.ToString(CultureInfo.InvariantCulture))]));
        }
        return MTable.Of(MTableType.Of(MRecordType.Of(Keys, [MType.Any, MType.Text])), rows);
    }

    static MTable Content(Worksheet sheet, RangeRef range, string[] names)
    {
        var keys = MKeys.Of(names);
        return MTable.Stream(MTableType.OfAny(keys), () => Rows(sheet, range, keys));
    }

    static IEnumerable<MRecord> Rows(Worksheet sheet, RangeRef range, MKeys keys)
    {
        sheet.Load();
        var (book, dates) = (sheet.Workbook, new Dictionary<int, bool>());
        // Rows below the last one the sheet uses are there too, empty: a range of whole columns ends with what is used.
        var last = Math.Min(range.LastRow, range.Rows == Grid.Rows ? sheet.UsedRange?.LastRow ?? range.Row : range.LastRow);
        for (var row = range.Row; row <= last; row++)
        {
            var cells = new MReference[keys.Count];
            for (var c = 0; c < cells.Length; c++)
                cells[c] = sheet.Cells.TryGet(row, range.Column + c, out var cell) ? Of(cell.Value, IsDate(cell.Style)) : MNull.Value;
            yield return new MRecord(keys, cells);
        }

        bool IsDate(int style)
        {
            if (!dates.TryGetValue(style, out var date))
                dates[style] = date = book.Styles.Format(book.Styles.CellFormat(style).NumberFormatId, book.Culture).IsDateTime;
            return date;
        }

        MReference Of(CellValue value, bool date) => value.Kind switch
        {
            ValueKind.Number => date && DateSerial.ToDateTime(value.Number, book.Date1904) is { } moment ? new MDateTime(moment) : MNumber.Of(value.Number),
            ValueKind.Text => MText.Of(value.Text),
            ValueKind.Logical => MLogical.Of(value.Logical),
            ValueKind.Error => MDelayed.Of(() => throw new MException("DataFormat.Error", $"Invalid cell value '{value.Error.Text()}'.")),
            _ => MNull.Value,
        };
    }
}

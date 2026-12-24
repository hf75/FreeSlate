using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// CopyFromRecordset: the engine reads no databases, but the program may give macros an object that does.
sealed partial class RangeObject
{
    /// <summary>
    /// Writes the records of a set from the one it stands on to the last below the first cell, without the names of the fields, and tells how many there were. The set is an object of the program
    /// with the members those of ADO and DAO have for it: EOF, MoveNext, and Fields with Count and Item, which counts from 0 and gives a Value. A text stays one, whatever it looks like, but for an
    /// apostrophe that begins it; Null and no text empty a cell; dates get a format for dates over any other (measured with a set made in memory).
    /// </summary>
    async ValueTask<VbaValue> CopyRecordsAsync(VbaArguments a)
    {
        var records = a[0].AsObject ?? throw ExcelErrors.Mismatch();
        var fields = records.Call("Fields").AsObject ?? throw ExcelErrors.MethodFailed("CopyFromRecordset", "Range");
        var (row, column, limit) = (Area.Row, Area.Column, a.Has(1) ? a[1].ToInt32() : Grid.Rows);
        if (limit < 0 || a.Has(2) && a[2].ToInt32() < 1)
            throw new VbaException(-2147467259, "Range.CopyFromRecordset");
        var width = Math.Min(fields.Call("Count").ToInt32(), Math.Min(a.Has(2) ? a[2].ToInt32() : Grid.Columns, Grid.Columns - column));
        var most = Math.Min(limit, Grid.Rows - row);
        var count = 0;
        for (; count < most && !records.Call("EOF").ToBoolean(); count++)
        {
            for (var c = 0; c < width; c++)
            {
                var item = fields.Call("Item", c);
                Put(row + count, column + c, item.AsObject is { } field ? field.Call("Value") : item);
            }
            records.Call("MoveNext");
        }
        if (count > 0 && width > 0)
            await Excel.Changed(sheet, [new RangeRef(row, column, row + count - 1, column + width - 1)]);
        return count;
    }

    void Put(int row, int column, VbaValue value)
    {
        switch (value.Kind)
        {
            case VbaKind.Null or VbaKind.Empty:
                sheet.SetValue(row, column, CellValue.Empty);
                break;
            case VbaKind.Date:
                sheet.SetValue(row, column, value.ToDouble());
                sheet.SetNumberFormat(row, column, "m/d/yyyy");
                break;
            case VbaKind.String when value.ToText() is var text:
                if (text.Length > 32767)
                    text = text[..32767];
                if (text.StartsWith('\''))
                    sheet.Enter(row, column, text);
                else
                    sheet.SetValue(row, column, text.Length == 0 ? CellValue.Empty : text);
                break;
            default:
                sheet.SetValue(row, column, CellValues.From(value));
                break;
        }
    }
}

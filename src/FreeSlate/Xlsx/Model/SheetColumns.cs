using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Model;

/// <summary>
/// What columns of a sheet become in the data model. The kinds of values in a column say its type (measured, questions/cube/sheets): numbers alone
/// are whole numbers where each is one of 32 bits, else decimal ones, whatever their formats are; numbers shown as dates alone are dates (but not
/// negative ones, nor those behind the year 9999: these are numbers); TRUE and FALSE alone are logical values. Where two kinds stand together, or
/// an error among them, all are texts: those the cells show ("31.01.2024", "50%", "0.333333333", "#N/A"), of cells with texts the text itself, whatever
/// its format adds. Empty cells are blank and have no say; a column of nothing else is one of texts.
/// </summary>
static class SheetColumns
{
    /// <summary>The longest name of a column Excel gives; longer headers are cut.</summary>
    const int LongestName = 100;

    enum Kinds
    {
        None,
        Number,
        Date,
        Logical,
        Mixed,
    }

    /// <summary>Reads a range whose first row are the headers.</summary>
    public static List<(string Name, ModelData Data)> Read(Worksheet sheet, RangeRef range)
    {
        sheet.Load();
        var (book, last) = (sheet.Workbook, Math.Min(range.LastRow, Math.Max(sheet.UsedRange?.LastRow ?? 0, range.Row)));
        var dates = new Dictionary<int, bool>();
        var columns = new List<(string, ModelData)>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var column = range.Column; column <= range.LastColumn; column++)
        {
            var header = Shown(sheet, range.Row, column, sheet[range.Row, column]).Trim();
            if (header.Length > LongestName)
                header = header[..(char.IsHighSurrogate(header[LongestName - 1]) ? LongestName - 1 : LongestName)];
            var name = header;
            for (var number = 1; !names.Add(name); number++)
                name = header + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            columns.Add((name, Read(sheet, range.Row + 1, last, range.LastRow, column, dates)));
        }
        return columns;
    }

    static ModelData Read(Worksheet sheet, int first, int last, int end, int column, Dictionary<int, bool> dates)
    {
        var (kinds, whole) = (Kinds.None, true);
        for (var row = first; row <= last; row++)
        {
            if (!sheet.Cells.TryGet(row, column, out var cell) || cell.Kind == ValueKind.Empty)
                continue;
            var kind = cell.Kind switch
            {
                ValueKind.Number => IsDate(cell.Style, cell.Number) ? Kinds.Date : Kinds.Number,
                ValueKind.Logical => Kinds.Logical,
                _ => Kinds.Mixed,
            };
            if (kind == Kinds.Number)
                whole &= cell.Number is >= int.MinValue and <= int.MaxValue && cell.Number == Math.Floor(cell.Number);
            kinds = kinds == Kinds.None || kinds == kind ? kind : Kinds.Mixed;
            if (kinds == Kinds.Mixed)
                break;
        }
        var type = kinds switch
        {
            Kinds.Number => whole ? ModelType.WholeNumber : ModelType.DecimalNumber,
            Kinds.Date => ModelType.Date,
            Kinds.Logical => ModelType.TrueFalse,
            _ => ModelType.Text,
        };
        return ModelData.From(type, Values());

        IEnumerable<ModelValue> Values()
        {
            for (var row = first; row <= end; row++)
            {
                if (row > last || !sheet.Cells.TryGet(row, column, out var cell) || cell.Kind == ValueKind.Empty)
                {
                    yield return ModelValue.Blank;
                    continue;
                }
                yield return type switch
                {
                    ModelType.WholeNumber => ModelValue.Of((long)cell.Number),
                    ModelType.DecimalNumber => ModelValue.Of(cell.Number),
                    ModelType.Date => ModelValue.OfDate(Days(cell.Number, sheet.Workbook.Date1904)),
                    ModelType.TrueFalse => ModelValue.Of(cell.Number != 0),
                    _ => ModelValue.Of(Text(row, cell)),
                };
            }
        }

        bool IsDate(int style, double number)
        {
            // A format shows dates where one of its sections does, whichever takes the number (measured: 5 as "General;dd/mm/yyyy" is a date).
            if (!dates.TryGetValue(style, out var date))
                dates[style] = date = Array.Exists(sheet.Workbook.Styles.Format(sheet.Workbook.Styles.CellFormat(style).NumberFormatId, sheet.Workbook.Culture).NumberSections, s => s.Kind == SectionKind.Date);
            return date && number >= 0 && number < (sheet.Workbook.Date1904 ? Dax.DaxDates.Last + 1 - 1462 : Dax.DaxDates.Last + 1);
        }

        string Text(int row, in Cell cell)
        {
            if (cell.Kind != ValueKind.Number || sheet.Workbook.Date1904 || cell.Number is < 1 or >= 61 || !IsDate(cell.Style, cell.Number))
                return Shown(sheet, row, column, cell.Value);
            // As texts dates before March 1900 are a day earlier than the cell shows, counted from 1899-12-30 (measured: 1 is "31.12.1899").
            return cell.Number < 2 ? Dax.DaxDates.Text(Math.Floor(cell.Number), sheet.Workbook.Culture) : Shown(sheet, row, column, CellValue.From(cell.Number - 1));
        }
    }

    /// <summary>
    /// The day a number stands for, counted as the model counts: from 1899-12-30. Excel counts its days before March 1900 from a day later, for the
    /// 29th of February 1900 it takes for one (measured: 1 is the 1st of January 1900, 60 the 1st of March; times alone stay what they are).
    /// </summary>
    static double Days(double number, bool date1904) => date1904 ? number + 1462 : number is >= 1 and < 61 ? number + 1 : number;

    /// <summary>The text a cell shows where its column is wide enough; texts are what they are, and numbers no date stands for are plain ones (-1, not #).</summary>
    static string Shown(Worksheet sheet, int row, int column, CellValue value)
    {
        if (value.IsEmpty)
            return "";
        if (value.Kind == ValueKind.Text)
            return value.Text;
        var book = sheet.Workbook;
        var shown = book.Styles.Format(sheet.Style(row, column).NumberFormatId, book.Culture).Format(value, book.Culture, book.Date1904);
        return (shown.Overflow ? NumberFormat.General.Format(value, book.Culture, book.Date1904) : shown).Text;
    }
}

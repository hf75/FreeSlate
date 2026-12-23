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
    enum Kinds
    {
        None,
        Number,
        Date,
        Logical,
        Mixed,
    }

    /// <summary>Reads a table of the workbook, but for its row of totals. One whose headers are hidden has the names of its columns.</summary>
    public static List<(string Name, ModelData Data)> Read(Table table)
    {
        var range = table.Range with { LastRow = table.Range.LastRow - table.TotalsRows };
        return table.HeaderRows > 0 ? Read(table.Sheet, range) : Read(table.Sheet, range, [.. table.Columns.Select(c => c.Name)]);
    }

    /// <summary>Reads a range whose first row are the headers.</summary>
    /// <param name="headers">The headers where no row has them.</param>
    /// <exception cref="InvalidOperationException">There is no row below the headers, or a header shows nothing.</exception>
    public static List<(string Name, ModelData Data)> Read(Worksheet sheet, RangeRef range, string[]? headers = null)
    {
        sheet.Load();
        if (headers == null && range.Rows < 2)
            throw new InvalidOperationException("A table of the data model needs a row with the names of its columns and rows below it.");
        var (first, last) = (headers == null ? range.Row + 1 : range.Row, Math.Min(range.LastRow, Math.Max(sheet.UsedRange?.LastRow ?? 0, range.Row)));
        var dates = new Dictionary<int, bool>();
        var columns = new List<(string, ModelData)>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var column = range.Column; column <= range.LastColumn; column++)
        {
            var header = headers?[column - range.Column] ?? Shown(sheet, range.Row, column, sheet[range.Row, column], Culture.EnUS);
            if (header.Length == 0)
                throw new InvalidOperationException($"The column {CellRef.ColumnName(column)} has no name in the row {range.Row + 1}.");
            header = Name(header);
            var name = header;
            for (var number = 2; !names.Add(name); number++)
                name = Numbered(header, number);
            columns.Add((name, Read(sheet, first, last, range.LastRow, column, dates)));
        }
        return columns;
    }

    /// <summary>
    /// The name a header gives a column of the model (measured, questions/make/40-model): what the cell shows in English, also in a German Excel
    /// ("TRUE", "0.5", "#N/A"), with blanks for ends of lines and tabs, none at its ends, and cut to 100 characters. A header of blanks is an "A".
    /// Excel refuses a range with a number that has a fraction and shows places behind the point (0.5 as "0.0", not as "50.00%"), which seems to be
    /// no intention: here it gives a name as others do.
    /// </summary>
    public static string Name(string header)
    {
        const string blank = "A";
        var name = string.Concat(header.Select(c => c is '\n' or '\r' or '\t' ? ' ' : c)).Trim();
        if (name.Length > DataModel.LongestName)
            name = name[..(char.IsHighSurrogate(name[DataModel.LongestName - 1]) ? DataModel.LongestName - 1 : DataModel.LongestName)].TrimEnd();
        return name.Length == 0 ? blank : name;
    }

    /// <summary>The name of a column where others before it have it: the second one called Qty is "Qty 2", the third "Qty 3".</summary>
    public static string Numbered(string name, int number)
    {
        var behind = " " + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
        return name[..Math.Min(name.Length, DataModel.LongestName - behind.Length)] + behind;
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
            var culture = sheet.Workbook.Culture;
            if (cell.Kind != ValueKind.Number || sheet.Workbook.Date1904 || cell.Number is < 1 or >= 61 || !IsDate(cell.Style, cell.Number))
                return Shown(sheet, row, column, cell.Value, culture);
            // As texts dates before March 1900 are a day earlier than the cell shows, counted from 1899-12-30 (measured: 1 is "31.12.1899").
            return cell.Number < 2 ? Dax.DaxDates.Text(Math.Floor(cell.Number), culture) : Shown(sheet, row, column, CellValue.From(cell.Number - 1), culture);
        }
    }

    /// <summary>
    /// The day a number stands for, counted as the model counts: from 1899-12-30. Excel counts its days before March 1900 from a day later, for the
    /// 29th of February 1900 it takes for one (measured: 1 is the 1st of January 1900, 60 the 1st of March; times alone stay what they are).
    /// </summary>
    static double Days(double number, bool date1904) => date1904 ? number + 1462 : number is >= 1 and < 61 ? number + 1 : number;

    /// <summary>The text a cell shows where its column is wide enough; texts are what they are, and numbers no date stands for are plain ones (-1, not #).</summary>
    static string Shown(Worksheet sheet, int row, int column, CellValue value, Culture culture)
    {
        if (value.IsEmpty)
            return "";
        if (value.Kind == ValueKind.Text)
            return value.Text;
        var book = sheet.Workbook;
        var shown = book.Styles.Format(sheet.Style(row, column).NumberFormatId, culture).Format(value, culture, book.Date1904);
        return (shown.Overflow ? NumberFormat.General.Format(value, culture, book.Date1904) : shown).Text;
    }
}

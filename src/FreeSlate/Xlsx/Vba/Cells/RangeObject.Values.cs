using FreeSlate.Vba;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Vba;

/// <summary>How a property of a range gives and takes what cells hold.</summary>
enum CellNotation : byte
{
    Value, Value2, Formula, FormulaR1C1, FormulaLocal, FormulaR1C1Local, Formula2, Formula2R1C1, Formula2Local, Formula2R1C1Local,
}

/// <summary>What Value gives a number as: Excel goes by the first section of the cell's format (measured).</summary>
enum NumberLook : byte
{
    Number, Date, Money,
}

// What cells hold, given and taken: Value, Value2, Text. Measured from Excel: what the kinds of values of programs become, how arrays are laid over cells.
sealed partial class RangeObject
{
    static void DescribeValues(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("Value([RangeValueDataType])", (o, a) => o.ReadValue(a));
        t.Let("Value([RangeValueDataType])", (o, a, value) => o.WriteAsync(value, CellNotation.Value));
        t.Get("Value2", o => o.Read(o.Area, true));
        t.Let("Value2", (o, a, value) => o.WriteAsync(value, CellNotation.Value2));
        t.Get("_Default([RowIndex], [ColumnIndex])", (o, a) => a.Has(0) || a.Has(1) ? o.Item(a) : o.Read(o.Area, false));
        t.Let("_Default([RowIndex], [ColumnIndex])", (o, a, value) => (a.Has(0) || a.Has(1) ? o.Item(a) : o).WriteAsync(value, CellNotation.Value));
        t.Hide("_Default");
        t.Default("_Default");
        t.Get("Item(RowIndex, [ColumnIndex])", (o, a) => o.Item(a));
        t.Let("Item(RowIndex, [ColumnIndex])", (o, a, value) => o.Item(a).WriteAsync(value, CellNotation.Value));
        t.Get("Text", o => o.ReadText());
        t.Get("PrefixCharacter", o => o.Alike((sheet, r, c) => sheet.Style(r, c).QuotePrefix && !sheet.HasFormula(r, c) && sheet[r, c].IsText) is { } mark ? (VbaValue)(mark ? "'" : "") : VbaValue.Null);
    }

    /// <summary>The most cells a macro reads or writes one by one: Excel runs out of memory somewhere beyond.</summary>
    internal const long MostCells = 1 << 25;

    // ---- Read

    VbaValue ReadValue(VbaArguments a)
    {
        if (a.Has(0))
        {
            switch (a[0].ToInt32())
            {
                case 10:
                    break;
                case 11 or 12:
                    throw ExcelErrors.NotDone("Range.Value as XML");
                default:
                    throw ExcelErrors.Failed();
            }
        }
        return Read(Area, false);
    }

    /// <summary>What an area holds: a value for one cell, an array by rows and columns that counts from 1 for several.</summary>
    /// <param name="plain">Whether dates and amounts of money are plain numbers.</param>
    VbaValue Read(RangeRef area, bool plain)
    {
        Excel.Settle(sheet, area);
        if (area.IsSingleCell)
            return ValueAt(area.Row, area.Column, plain);
        var array = Table(area);
        var kept = (Style: -1, Look: NumberLook.Number);
        var last = Math.Min(area.LastRow, sheet.Cells.RowCount - 1);
        for (var r = area.Row; r <= last; r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var end = Math.Min(area.LastColumn, row.Cells[row.Count - 1].Column);
            for (var c = area.Column; c <= end; c++)
            {
                var value = sheet[r, c];
                if (value.IsEmpty)
                    continue;
                if (plain || !value.IsNumber)
                {
                    array[r - area.Row + 1, c - area.Column + 1] = CellValues.Of(value);
                    continue;
                }
                if (sheet.FormatIndex(r, c) is var style && style != kept.Style)
                    kept = (style, Excel.LookOf(Book, style));
                array[r - area.Row + 1, c - area.Column + 1] = NumberAs(value.Number, kept.Look);
            }
        }
        return array;
    }

    /// <summary>An array of Variants for the cells of an area.</summary>
    static VbaArray Table(RangeRef area) => area.Count <= MostCells ? new VbaArray(VbaKind.Variant, (1, area.Rows), (1, area.Columns)) : throw new VbaException(7);

    VbaValue ValueAt(int row, int column, bool plain)
    {
        var value = sheet[row, column];
        return value.IsNumber && !plain ? NumberAs(value.Number, Excel.LookOf(Book, sheet.FormatIndex(row, column))) : CellValues.Of(value);
    }

    /// <summary>The number of a cell as the value of a program: a Date, a Currency with four places, or a Double.</summary>
    /// <exception cref="VbaException">Error 6: no date is so late, no amount so large.</exception>
    VbaValue NumberAs(double number, NumberLook look)
    {
        switch (look)
        {
            case NumberLook.Date:
                if (Book.Date1904)
                    number += 1462;
                return number is >= -657434 and < 2958466 ? VbaValue.Date(number) : throw new VbaException(6);
            case NumberLook.Money:
                var amount = Math.Round(number * 10000, MidpointRounding.AwayFromZero);
                return Math.Abs(amount) < 9.2233720368547748E+18 ? VbaValue.Currency((long)amount) : throw new VbaException(6);
            default:
                return VbaValue.Double(number);
        }
    }

    /// <summary>The longest text of a cell Text gives (measured).</summary>
    const int LongestShown = 8221;

    /// <summary>What the cells show; Null where they do not show the same.</summary>
    VbaValue ReadText()
    {
        string? text = null;
        foreach (var area in Areas)
        {
            Excel.Settle(sheet, area);
            var last = Math.Min(area.LastRow, sheet.Cells.RowCount - 1);
            for (var r = area.Row; r <= last; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    var shown = Shown(r, c);
                    if (text != null && text != shown)
                        return VbaValue.Null;
                    text = shown;
                }
            }
            // The rows below the last one that holds anything show nothing.
            if (area.LastRow <= last)
                continue;
            if (text is { Length: > 0 })
                return VbaValue.Null;
            text = "";
        }
        return text!.Length > LongestShown ? text[..LongestShown] : text;
    }

    string Shown(int row, int column) => sheet.MergedRange(row, column) is { } merged && (merged.Row != row || merged.Column != column) ? ""
        // Macro sheets show what stands in their cells (measured).
        : sheet.Kind == SheetKind.Macro && sheet.HasFormula(row, column) ? sheet.FormulaLocal(row, column) ?? "" : sheet.Text(row, column);

    // ---- Written

    /// <summary>
    /// Gives the cells a value, a formula, or the values of an array. Rows a filter hides are left out, and cells a merged one covers; a part of an array
    /// formula stays as it is, without an error. Whatever the cells take they take, before the error for others they do not.
    /// </summary>
    internal ValueTask WriteAsync(VbaValue value, CellNotation notation)
    {
        var areas = Areas;
        if (value.AsObject is { } held)
        {
            // An object counts by its value; that of several cells is nothing Excel takes, without an error.
            if (held is not RangeObject { HasSeveral: false } from)
                throw ExcelErrors.Failed();
            if (!from.Area.IsSingleCell)
                return default;
            value = from.Read(from.Area, false);
        }
        else if (value.IsNothing)
            throw ExcelErrors.Failed();
        var laid = value.AsArray is { } array ? new Laid(array) : null;
        if (laid is { IsNothing: true })
            return default;
        if (areas.Sum(a => a.Count) > MostCells)
        {
            // Whole columns and more are emptied at once, not cell by cell.
            if (!value.IsEmpty && !value.IsNull)
                throw new VbaException(7);
            foreach (var area in areas)
                sheet.ClearCells(area, CellClear.Contents);
            return Excel.Changed(sheet, [.. areas]);
        }
        var writer = new Writer(this, notation);
        // A cell alone is written, whether anybody sees it or not (measured).
        foreach (var area in areas is [{ IsSingleCell: true }] ? areas : Visible(areas))
        {
            if (Book.Tables.Count == 0)
                writer.Write(area, value, laid);
            else
                TableEditor.Give(sheet, area, areas.Count == 1, () => writer.Write(area, value, laid));
        }
        // Where the user calculates, a formula is calculated once when it is entered (measured).
        if (writer.GaveFormula && !Excel.CalculatesItself)
        {
            foreach (var area in areas)
                sheet.Calculate(area);
        }
        var told = Excel.Changed(sheet, [.. areas]);
        return writer.Refused == null ? told : Refuse(told, writer.Refused);

        static async ValueTask Refuse(ValueTask told, Exception refused)
        {
            await told;
            throw refused;
        }
    }

    /// <summary>The areas without the rows a filter hides.</summary>
    internal IReadOnlyList<RangeRef> Visible(IReadOnlyList<RangeRef> areas) => FilteredRows.Left(sheet, areas);

    /// <summary>An array over cells: two dimensions by rows and columns, one dimension as a row that every row of the cells takes (measured).</summary>
    sealed class Laid
    {
        readonly VbaArray array;
        readonly int rows, columns;

        /// <exception cref="VbaException">Error 13 for more than two dimensions.</exception>
        public Laid(VbaArray array)
        {
            if (array.Rank > 2)
                throw ExcelErrors.Mismatch();
            this.array = array;
            (rows, columns) = array.Rank == 2 ? (array.Upper() - array.Lower() + 1, array.Upper(1) - array.Lower(1) + 1) : (0, array.Length);
            IsNothing = array.Length == 0;
            for (var i = 0; !IsNothing && array.Kind == VbaKind.Variant && i < array.Length; i++)
                IsNothing = array.ElementAt(i).IsArray;
        }

        /// <summary>Whether there is nothing to write: an array without elements, or one with arrays in it, which Excel does not take, without an error.</summary>
        public bool IsNothing { get; }

        /// <summary>Whether it is one row, which every row of the cells takes.</summary>
        public bool IsRow => rows == 0;

        /// <summary>The value for a cell, counted from the first of its area; #N/A beyond the array.</summary>
        public VbaValue At(int row, int column) =>
            column >= columns || rows > 0 && row >= rows ? VbaValue.Error(2042) : rows > 0 ? array[array.Lower() + row, array.Lower(1) + column] : array[array.Lower() + column];
    }

    /// <summary>Writes values into cells one by one.</summary>
    sealed class Writer
    {
        readonly Worksheet sheet;
        readonly CellNotation notation;
        readonly Worksheet.Given given;
        readonly bool isProtected, merges;
        readonly double epoch;

        /// <summary>The cell a formula for all cells is meant for: the first of the range, whichever cells it has besides (measured: J3 of H1:H2,J3 gets =C3 for =A1).</summary>
        readonly CellRef corner;

        /// <summary>Formulas for several cells, each read once for the cell it is meant for.</summary>
        readonly Dictionary<(string Text, CellRef Cell), Formulas.Formula> read = [];

        /// <summary>What Excel says once all is written, where a cell did not take its value.</summary>
        public Exception? Refused { get; private set; }

        public Writer(RangeObject range, CellNotation notation)
        {
            sheet = range.sheet;
            corner = range.first.First;
            this.notation = notation;
            given = GivenAs(notation, range.Book);
            isProtected = Refusals.Protection(sheet) != null;
            merges = sheet.MergedRanges.Count > 0;
            epoch = range.Book.Date1904 ? 1462 : 0;
        }

        /// <summary>Whether a cell was given a formula.</summary>
        public bool GaveFormula { get; private set; }

        public void Write(RangeRef area, VbaValue value, Laid? laid)
        {
            for (var r = area.Row; r <= area.LastRow; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    if (merges && sheet.MergedRange(r, c) is { } merged && (merged.Row != r || merged.Column != c))
                        continue;
                    if (sheet.Filling(r, c) is var (_, tied, table) && (tied?.Range ?? table!.Range) is var all && (table != null || !IsSpill(r, c)) && !all.IsSingleCell)
                    {
                        // The whole of an array formula makes way, a part of it does not.
                        if (!area.Contains(all))
                            continue;
                        sheet.ClearCells(all, CellClear.Contents);
                    }
                    if (isProtected && !sheet.CanEdit(r, c))
                    {
                        Refused = ExcelErrors.Failed("The cell is protected.");
                        continue;
                    }
                    try
                    {
                        // A row repeated repeats its formulas as a copy does (measured: =A1 in each row's first cell gives =A1, =A2, =A3).
                        Put(r, c, laid == null ? value : laid.At(r - area.Row, c - area.Column), laid == null ? corner : laid.IsRow ? new CellRef(area.Row, c) : new CellRef(r, c));
                    }
                    catch (Exception e) when (e is InvalidOperationException or FormatException or ArgumentException && (r != area.Row || c != area.Column))
                    {
                        Refused = e;
                    }
                }
            }
        }

        bool IsSpill(int row, int column) => sheet.IsDynamicArray(row, column) || sheet.ArrayRange(row, column) is { } range && sheet.IsDynamicArray(range.Row, range.Column);

        void Put(int row, int column, in VbaValue value, CellRef meant)
        {
            switch (value.Kind)
            {
                case VbaKind.String:
                    PutText(row, column, value.ToText(), meant);
                    break;
                case VbaKind.Empty or VbaKind.Null:
                    sheet.SetValue(row, column, CellValue.Empty);
                    break;
                case VbaKind.Boolean:
                    sheet.SetValue(row, column, value.ToBoolean());
                    break;
                case VbaKind.Error:
                    sheet.SetValue(row, column, value.ErrorNumber - 2000 is var error && Enum.IsDefined((CellError)error) ? (CellError)error : throw ExcelErrors.Failed());
                    break;
                case VbaKind.Date when notation != CellNotation.Value2:
                    var days = value.ToDouble() - epoch;
                    sheet.GiveDate(row, column, days >= 0 ? days : throw ExcelErrors.Failed());
                    break;
                case VbaKind.Currency when notation != CellNotation.Value2:
                    sheet.GiveMoney(row, column, value.ToDecimal());
                    break;
                case VbaKind.Object or VbaKind.Array or VbaKind.Record:
                    throw ExcelErrors.Failed();
                default:
                    var number = value.ToDouble();
                    if (value.Kind == VbaKind.Date)
                        number = number >= epoch ? number - epoch : throw ExcelErrors.Failed();
                    if (!double.IsFinite(number))
                        throw ExcelErrors.Failed();
                    // Numbers nearer to zero than Excel's smallest are zero, and there is no zero below zero.
                    sheet.SetValue(row, column, double.IsNormal(number) ? number : 0);
                    break;
            }
        }

        void PutText(int row, int column, string text, CellRef meant)
        {
            var isFormula = Worksheet.IsGivenFormula(text);
            GaveFormula |= isFormula;
            if (!isFormula || meant == new CellRef(row, column))
            {
                sheet.Give(row, column, text, given);
                return;
            }
            // A formula for many cells is that of the one it is meant for, moved as a copy moves it.
            if (!read.TryGetValue((text, meant), out var known))
                read[(text, meant)] = known = sheet.ReadGiven(text, meant.Row, meant.Column, given);
            sheet.GiveFormula(row, column, known, given.Dynamic);
        }
    }

    /// <summary>How texts are meant that a property takes.</summary>
    static Worksheet.Given GivenAs(CellNotation notation, Workbook book)
    {
        var local = notation is CellNotation.FormulaLocal or CellNotation.FormulaR1C1Local or CellNotation.Formula2Local or CellNotation.Formula2R1C1Local;
        var numbers = notation is CellNotation.FormulaR1C1 or CellNotation.FormulaR1C1Local or CellNotation.Formula2R1C1 or CellNotation.Formula2R1C1Local;
        return new Worksheet.Given(local ? book.Culture : Culture.EnUS, numbers ? ReferenceStyle.R1C1 : ReferenceStyle.A1, notation >= CellNotation.Formula2);
    }

    // ---- What cells have in common

    /// <summary>Something all cells have alike; null where they differ. Rows without anything count as one.</summary>
    T? Alike<T>(Func<Worksheet, int, int, T> of) where T : struct, IEquatable<T>
    {
        T? common = null;
        foreach (var area in Areas)
        {
            Excel.Settle(sheet, area);
            var last = Math.Min(area.LastRow, Math.Max(area.Row, sheet.Cells.RowCount));
            for (var r = area.Row; r <= last; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    var one = of(sheet, r, c);
                    if (common is { } known && !known.Equals(one))
                        return null;
                    common = one;
                }
            }
        }
        return common;
    }
}

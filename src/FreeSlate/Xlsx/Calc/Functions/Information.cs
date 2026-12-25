using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// What a value is, and what a cell holds.
static partial class Functions
{
    static void RegisterInformation()
    {
        const FunctionFlags any = FunctionFlags.TakesErrors;
        Set("ISBLANK", static (ref Args a) => a[0].Kind is Kind.Empty or Kind.Missing, any);
        Set("ISNUMBER", static (ref Args a) => a[0].IsNumber, any);
        Set("ISTEXT", static (ref Args a) => a[0].IsText, any);
        Set("ISNONTEXT", static (ref Args a) => !a[0].IsText, any);
        Set("ISLOGICAL", static (ref Args a) => a[0].IsLogical, any);
        Set("ISERROR", static (ref Args a) => a[0].IsError, any);
        Set("ISERR", static (ref Args a) => a[0].IsError && a[0].Error != CellError.NotAvailable, any);
        Set("ISNA", static (ref Args a) => a[0].IsError && a[0].Error == CellError.NotAvailable, any);
        // The cells of several sheets are no reference to Excel.
        Set("ISREF", static (ref Args a) => a[0].IsReference && a[0].Reference.LastSheet == null, any);
        Set("NA", static (ref Args a) => Value.NA);
        Set("TYPE", static (ref Args a) => a[0].Kind switch
        {
            Kind.Text => 2,
            Kind.Logical => 4,
            Kind.Error => 16,
            Kind.Array => 64,
            Kind.Reference => a[0].Reference.IsSingleCell ? TypeOf(a.E.One(a[0])) : a[0].Reference.IsSimple ? 64 : 16,
            Kind.Lambda or Kind.Rich => 128,
            _ => 1,
        }, any);
        Set("ERROR.TYPE", static (ref Args a) => !a[0].IsError ? Value.NA : a[0].Error switch
        {
            CellError.Null => 1,
            CellError.DivisionByZero => 2,
            CellError.Value => 3,
            CellError.Reference => 4,
            CellError.Name => 5,
            CellError.Number => 6,
            CellError.NotAvailable => 7,
            CellError.GettingData => 8,
            CellError.Spill => 9,
            CellError.Connect => 10,
            CellError.Blocked => 11,
            CellError.Unknown => 12,
            CellError.Field => 13,
            CellError.Calculation => 14,
            _ => Value.NA,
        }, any);
        // N and T take the first cell of a range.
        Set("N", static (ref Args a) => First(a.E, a[0]) switch
        {
            { Kind: Kind.Number or Kind.Logical } v => Value.Raw(v.Number),
            { Kind: Kind.Error } v => v,
            _ => Value.Zero,
        });
        Set("T", static (ref Args a) => First(a.E, a[0]) switch
        {
            { Kind: Kind.Text } v => v,
            { Kind: Kind.Error } v => v,
            _ => Value.NoText,
        });
        Set("ISEVEN", static (ref Args a) => Parity(ref a) is { } odd ? Value.Of(!odd) : a.Failure);
        Set("ISODD", static (ref Args a) => Parity(ref a) is { } odd ? Value.Of(odd) : a.Failure);
        Set("ISFORMULA", static (ref Args a) => OfCells(ref a, static (sheet, row, column) => sheet.HasFormula(row, column)));
        // The formula as Excel shows it in the workbook's language and way to name cells (=ZS(-2)+ZS(-1) by numbers in
        // German, measured), an array formula between its braces.
        Set("FORMULATEXT", static (ref Args a) => OfCells(ref a, static (sheet, row, column) =>
            sheet.Shown(row, column, sheet.Workbook.Culture, braces: true, sheet.Workbook.ReferenceStyle) is { } text ? Value.Of(text) : Value.NA));
        Set("SHEET", static (ref Args a) =>
        {
            if (a.Count == 0)
                return a.E.Sheet.Index + 1;
            if (a[0].IsReference)
                return a[0].Reference.Sheet.Index + 1;
            if (a[0].IsError)
                return a[0];
            return a[0].IsText && a.E.Book.Sheet(a[0].Text) is { } named ? named.Index + 1 : Value.NA;
        });
        Set("SHEETS", static (ref Args a) =>
        {
            if (!a.Has(0))
                return a.E.Book.Sheets.Count;
            if (!a[0].IsReference)
                return a[0].IsError ? a[0] : Value.NA;
            var reference = a[0].Reference;
            return reference.LastSheet == null ? 1 : Math.Abs(reference.LastSheet.Index - reference.Sheet.Index) + 1;
        });
        RegisterCellAndInfo();
    }

    /// <summary>An error with Excel's number for the reason, which Excel tells beside the cell and files keep (measured, for the functions that have one).</summary>
    static Value Behind(CellError error, int reason) => Value.Of(Rich.RichMaker.Error(error, reason));

    /// <summary>#VALUE! for a function made by LAMBDA that is given too many or too few values, with the place of that function among the arguments, as Excel tells it (measured: 1 for MAP(A1:A2,LAMBDA(a,b,1)) and for one called itself, 2 for REDUCE and MAKEARRAY).</summary>
    public static Value Miscalled(int argument) => Value.Of(Rich.RichMaker.Miscalled(argument));

    static Value TypeOf(in Value value) => value.Kind switch
    {
        Kind.Text => 2,
        Kind.Logical => 4,
        Kind.Error => 16,
        Kind.Rich => 128,
        _ => 1,
    };

    /// <summary>One value of an argument that may be a range: the range's first cell.</summary>
    static Value First(Evaluator e, in Value value)
    {
        switch (value.Kind)
        {
            case Kind.Reference:
                var reference = value.Reference;
                // Of several rectangles the first cell of the first; the cells of several sheets are no value.
                if (reference.LastSheet != null)
                    return Value.BadValue;
                return e.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
            case Kind.Array:
                return e.One(value);
            default:
                return value;
        }
    }

    /// <summary>Whether a number, cut to a whole one, is odd; null with the arguments failed where it is no number (a logical value is none here).</summary>
    static bool? Parity(ref Args a)
    {
        var value = a.E.One(a[0]);
        if (value.IsLogical)
        {
            a.Fail(CellError.Value);
            return null;
        }
        var number = a.Number(0);
        if (a.Failed)
            return null;
        // The whole part of the number without its sign; a number closer than about a ten-billionth below a whole one is
        // that one (measured: 1.9999999999 is even, 1.9999999998 is odd).
        return Math.Floor(Math.Abs(number) + 1.5E-10) % 2 == 1;
    }

    /// <summary>A function of a cell, for each cell of a range.</summary>
    static Value OfCells(ref Args a, Func<Worksheet, int, int, Value> of)
    {
        if (!a[0].IsReference)
            return a[0].IsError ? a[0] : Value.BadValue;
        // Of several rectangles the first counts.
        var reference = a[0].Reference;
        if (reference.LastSheet != null)
            return Value.BadValue;
        var range = reference.Range;
        if (range.IsSingleCell)
            return of(reference.Sheet, range.Row, range.Column);
        if (range.Count > ArrayValue.Largest)
            return Value.BadNumber;
        var result = new ArrayValue(range.Rows, range.Columns);
        for (var r = 0; r < range.Rows; r++)
        {
            for (var c = 0; c < range.Columns; c++)
                result[r, c] = of(reference.Sheet, range.Row + r, range.Column + c);
        }
        return Value.Of(result);
    }
}

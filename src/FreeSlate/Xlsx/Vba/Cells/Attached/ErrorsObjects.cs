using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What Excel's error checking says of a cell, check by check. (A range of several cells has no such object.)</summary>
sealed class ErrorsObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ErrorsObject>("Errors", t =>
    {
        t.Get("Item(Index) As Error", Find);
        t.Get("_Default(Index) As Error", Find);
        t.Hide("_Default");
        t.Default("_Default");
        t.Inherits(Shared);

        // The checks by their numbers (XlErrorChecks), as the engine has them bit by bit; Excel has six numbers more, of which nothing is ever said (measured).
        static VbaValue Find(ErrorsObject o, VbaArguments a) => a[0].ToInt32() is >= 1 and <= 16 and var number ? new ErrorObject(o, o.cells, number <= 10 ? (ErrorCheck)(1 << number - 1) : ErrorCheck.None) : throw ExcelErrors.Failed();
    });

    readonly RangeObject cells = cells;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

/// <summary>A check of a cell: whether the cell fails it, and whether that is ignored.</summary>
sealed class ErrorObject(ErrorsObject all, RangeObject cells, ErrorCheck check) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ErrorObject>("Error", t =>
    {
        t.Get("Value As Boolean", o =>
        {
            o.Excel.Settle(o.Book);
            return (o.Sheet.ErrorChecks(o.Cell.Row, o.Cell.Column) & o.Check) != 0;
        });
        t.Property("Ignore As Boolean", o => (o.Sheet.IgnoredErrors(o.Cell.Row, o.Cell.Column) & o.Check) != 0, (o, value) =>
        {
            var ignore = value.ToBoolean();
            if (o.Check != ErrorCheck.None)
                o.Sheet.IgnoreErrors(new RangeRef(o.Cell), o.Check, ignore);
        });
        t.Inherits(Shared);
    });

    ErrorCheck Check => check;

    CellRef Cell => cells.Area.First;

    public override VbaType Type => Described;

    public override VbaObject? Parent => all;
}

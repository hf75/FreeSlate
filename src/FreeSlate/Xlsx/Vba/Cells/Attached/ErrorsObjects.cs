using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What Excel's error checking says of a cell, check by check: of a range of several cells that of the first.</summary>
sealed class ErrorsObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ErrorsObject>("Errors", t =>
    {
        t.Get("Item(Index) As Error", Find);
        t.Get("_Default(Index) As Error", Find);
        t.Hide("_Default");
        t.Default("_Default");
        t.Inherits(Shared);

        // The checks by their numbers (XlErrorChecks), as the engine has them bit by bit.
        static VbaValue Find(ErrorsObject o, VbaArguments a) => a[0].ToInt32() is >= 1 and <= 10 and var number ? new ErrorObject(o.cells, (ErrorCheck)(1 << number - 1)) : throw ExcelErrors.Failed();
    });

    readonly RangeObject cells = cells;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

/// <summary>A check of a cell: whether the cell fails it, and whether that is ignored.</summary>
sealed class ErrorObject(RangeObject cells, ErrorCheck check) : SheetPart(cells.Sheet)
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
            foreach (var area in o.Cells.Areas)
                o.Sheet.IgnoreErrors(area, o.Check, value.ToBoolean());
        });
        t.Inherits(Shared);
    });

    RangeObject Cells => cells;

    ErrorCheck Check => check;

    CellRef Cell => cells.Area.First;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

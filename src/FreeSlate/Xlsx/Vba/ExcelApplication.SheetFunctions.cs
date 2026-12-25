using FreeSlate.Vba;
using FreeSlate.Vba.Library;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The functions of worksheets macros call: WorksheetFunction.Sum(Range("A1:A9")), Application.VLookup(…). What becomes of arguments and results was measured (questions vbaexcel1/10 and 20).
public sealed partial class ExcelApplication
{
    /// <summary>
    /// A workbook nobody sees, whose calculation works these functions out: whatever the language of the user and of his workbooks is, macros are answered in English (measured with a German Excel: Text(1234.5,
    /// "#,##0.00") is "1,234.50", Sum("1.5") is 1.5).
    /// </summary>
    Workbook? bare;

    /// <summary>
    /// Works out a function of worksheets for a macro. Called by WorksheetFunction, arguments and result have the types of its declaration, and an error value raises error 1004; called by Application, everything
    /// is taken and given as it is, error values too (Application.Match without a match is Error 2042).
    /// </summary>
    internal VbaValue Work(SheetFunction function, VbaArguments a, bool isTyped)
    {
        // Null at the end is no argument at all, elsewhere it is one left empty as Empty is (measured: Sum(Null) is an error, Sum(Empty) 0).
        var count = a.Count;
        while (count > 0 && a[count - 1] is { IsMissing: true } or { IsNull: true })
            count--;
        if (count < function.Least || function.Function is { } known && (count < known.Least || count > known.Most))
            throw ExcelErrors.Failed();
        var given = count == 0 ? [] : new Value[count];
        var whole = 0u;
        for (var i = 0; i < count; i++)
        {
            var value = a[i];
            if (isTyped && function.TakesCells(i) && value.Kind != VbaKind.Object && !value.IsMissing)
                throw new VbaException(424);
            given[i] = Given(value);
            if (value.Kind is VbaKind.Byte or VbaKind.Integer or VbaKind.Long && given[i].Number is >= short.MinValue and <= short.MaxValue)
                whole |= 1u << i;
        }
        // What the engine does not calculate, and data from outside, nobody gives here: Excel raises an error too where nothing answers (measured for RTD, WebService and the Thai functions).
        var result = Value.BadValue;
        var passesOn = -1;
        if (function.Function is { IsAvailable: true } working && !function.Name.Contains("Thai", StringComparison.Ordinal) && !function.Name.StartsWith("RoundBaht", StringComparison.Ordinal) && !Refuses(working.Name, whole, given))
        {
            result = Calculated(working, given) ?? result;
            passesOn = PassesOn(working.Name);
        }
        if (result.Kind == Kind.Error)
            return isTyped ? throw ExcelErrors.CannotGet(function.Name, "WorksheetFunction") : VbaValue.Error(2000 + (int)result.Error);
        // These give an array even where it holds one value (measured), and these no empty one: Choose(1, Empty) is 0.
        if (function.Name is "Mode_Mult" or "Trend" or "Growth" && result.Kind != Kind.Array)
            result = Value.Of(new ArrayValue(1, 1, [result]));
        else if (function.Name is "Choose" or "IfError" or "IfNa" && result.Kind == Kind.Empty)
            result = Value.Of(0);
        // One value turned is that value here, where formulas have an array of it (measured: Transpose(5) is 5).
        else if (function.Name == "Transpose" && given[0].Kind != Kind.Array && result.Kind == Kind.Array && result.Array.Count == 1)
            result = result.Array.First;
        var gives = Taken(result, passesOn >= 0 && (whole >> passesOn & 1) != 0);
        if (!isTyped || function.Result == VbaKind.Variant || gives.Kind == function.Result)
            return gives;
        return gives.Kind is VbaKind.Array or VbaKind.Object or VbaKind.Error ? throw ExcelErrors.Mismatch() : (a.Caller?.Region ?? VbaRegion.English).Convert(gives, function.Result);
    }

    /// <summary>A function that asks something outside the workbook, whose answer the macro waits for.</summary>
    internal async ValueTask<VbaValue> WorkAsync(SheetFunction function, VbaArguments a, bool isTyped)
    {
        var asked = ActiveWorkbook?.Calculator.Answers;
        try
        {
            var value = Work(function, a, isTyped);
            if (asked?.Waiting == null)
                return value;
        }
        catch (VbaException) when (asked?.Waiting != null)
        {
            // Not there yet.
        }
        await asked!.Waiting!;
        asked.Arrived();
        return Work(function, a, isTyped);
    }

    /// <summary>Application.RTD: the formulas that show live values are calculated where these changed, or every value is asked for anew first.</summary>
    internal void RenewLive(bool anew)
    {
        foreach (var book in Workbooks)
        {
            if (anew)
                book.Live.AskAgain(LiveKind.RealTime);
            book.Recalculate();
        }
    }

    Value? Calculated(Function function, Value[] given)
    {
        // What stands outside is asked through the workbook in front: it knows the sources.
        if (function.Name is "RTD" or "WEBSERVICE" && ActiveWorkbook is { } active)
            return active.Calculator.Call(function, given, active.Sheets[0]);
        // The one cell itself, not its value (measured: Single(Range("B2")) is a Range).
        if (function.Name == "SINGLE" && given[0] is { IsReference: true, Reference.IsSingleCell: true })
            return given[0];
        bare ??= Workbook.Create();
        var calculator = bare.Calculator;
        calculator.Now = Host.Now;
        // What SUMIF adds may lie beyond the cells it is given.
        if (function.Name is "SUMIF" or "AVERAGEIF" && given.Length > 2 && given[0].IsReference && given[2].IsReference)
        {
            var (tested, added) = (given[0].Reference.Range, given[2].Reference);
            Settle(added.Sheet, new RangeRef(added.Range.Row, added.Range.Column, Math.Min(Grid.Rows - 1, added.Range.Row + tested.Rows - 1), Math.Min(Grid.Columns - 1, added.Range.Column + tested.Columns - 1)));
        }
        return calculator.Call(function, given, bare.Sheets[0]);
    }

    /// <summary>
    /// Whole numbers of up to 16 bits are handed over in a form some functions of arrays do not take for numbers where they stand alone (measured: SumProduct(5, 6) is 0, SumProduct(5#, 6#) 30; Mode(1, 2, 2) and MMult(2, 3)
    /// are errors).
    /// </summary>
    static bool Refuses(string function, uint whole, Value[] given)
    {
        if (whole == 0)
            return false;
        switch (function)
        {
            case "SUMPRODUCT" or "MODE" or "MODE.SNGL" or "MODE.MULT" or "LOOKUP":
                for (var i = function == "LOOKUP" ? 1 : 0; i < given.Length; i++)
                {
                    if ((whole >> i & 1) != 0)
                        given[i] = Value.Of(new ArrayValue(1, 1, [Value.Of("")]));
                }
                return false;
            case "FREQUENCY" or "SUMXMY2" or "SUMX2MY2" or "SUMX2PY2" or "MMULT" or "MDETERM" or "MINVERSE":
                return true;
            case "PROB" or "LINEST" or "LOGEST":
                return (whole & 3) != 0;
            case "TREND" or "GROWTH":
                return (whole & 7) != 0;
            default:
                return false;
        }
    }

    /// <summary>The argument whose values a function gives back as they are: such a whole number stays one (measured: TypeName(WorksheetFunction.Index(5, 1)) is "Long", that of Max(5, 6) "Double"). -1 for others.</summary>
    static int PassesOn(string function) => function switch { "INDEX" or "UNIQUE" or "SORT" or "SORTBY" or "FILTER" => 0, "XLOOKUP" => 2, _ => -1 };

    /// <summary>
    /// An argument as the calculation takes it: cells as a reference to them. A date and an amount of money become texts, in English, which are read as numbers where one is wanted (measured:
    /// IsText(#1/2/2020#) is True, and Match does not find a day among days).
    /// </summary>
    Value Given(VbaValue value)
    {
        switch (value.Kind)
        {
            case VbaKind.Object:
                return value.AsObject switch { null => throw ExcelErrors.Invalid(), RangeObject cells => Referred(cells), _ => throw ExcelErrors.Failed() };
            case VbaKind.Array:
                return Value.Of(Given(value.AsArray!));
            case VbaKind.Empty or VbaKind.Null:
                return Value.Missing;
            case VbaKind.Record:
                throw ExcelErrors.Mismatch();
            default:
                return value.IsMissing ? Value.Missing : Plain(value, VbaRegion.English);
        }
    }

    Value Referred(RangeObject cells)
    {
        Reference? next = null;
        for (var i = cells.Areas.Count - 1; i >= 0; i--)
        {
            Settle(cells.Sheet, cells.Areas[i]);
            next = new Reference(cells.Sheet, cells.Areas[i], null, next);
        }
        return Value.Of(next!);
    }

    static Value Plain(in VbaValue value, VbaRegion region)
    {
        switch (value.Kind)
        {
            case VbaKind.String:
                var text = value.ToText();
                return text.Length <= Operators.LongestText ? Value.Of(text) : Value.BadValue;
            case VbaKind.Boolean:
                return Value.Of(value.ToBoolean());
            case VbaKind.Error:
                return Value.Fail(CellValues.ErrorOf(value.ErrorNumber));
            case VbaKind.Date:
                return Value.Of(DateText(value.ToDouble(), region));
            case VbaKind.Currency:
                // The pattern of an amount leaves the room of a parenthesis behind one that has none (measured, in English: "$1.50 ", "($1.50)").
                var amount = FreeSlate.Vba.Library.Formatting.Number(value, 'C', -1, -2, -2, -2, region);
                return Value.Of(amount.StartsWith(region.Culture.CurrencySymbol, StringComparison.Ordinal) ? amount + " " : amount);
            default:
                return Value.Raw(value.ToDouble());
        }
    }

    /// <summary>A day and a time with two blanks between them, the days before March 1900 as Excel counts them; one before 1900 is error 5 (all measured).</summary>
    static string DateText(double date, VbaRegion region)
    {
        if (date < 0)
            throw ExcelErrors.Invalid();
        var (day, second) = VbaDates.Split(date);
        var time = second == 0 && day != 0 ? "" : VbaDates.TimeText(second, region);
        if (day == 0)
            return time;
        var text = day == 60 ? VbaDates.DayText(day, region).Replace("28", "29", StringComparison.Ordinal) : VbaDates.DayText(day < 60 ? day + 1 : day, region);
        return time.Length == 0 ? text : text + "  " + time;
    }

    /// <summary>
    /// An array: one of one dimension is a row, lists in a list are its rows. Its dates and amounts become texts in the user's language (measured, in German: "02.01.2020"). Null in it, a third dimension,
    /// lists of different lengths are error 13, one never given a size is error 5.
    /// </summary>
    ArrayValue Given(VbaArray array)
    {
        if (array.Rank == 0)
            throw ExcelErrors.Invalid();
        if (array.Rank > 2 || array.Length == 0)
            throw ExcelErrors.Mismatch();
        var region = VbaRegion.Current;
        if (array.Rank == 2)
        {
            var held = Sized(array.Upper() - array.Lower() + 1, array.Upper(1) - array.Lower(1) + 1);
            for (var r = 0; r < held.Rows; r++)
            {
                for (var c = 0; c < held.Columns; c++)
                    held[r, c] = Item(array[array.Lower() + r, array.Lower(1) + c], region);
            }
            return held;
        }
        if (array.ElementAt(0).AsArray is not { Rank: 1 } first)
        {
            var row = Sized(1, array.Length);
            for (var c = 0; c < row.Columns; c++)
                row[0, c] = Item(array.ElementAt(c), region);
            return row;
        }
        var lines = Sized(array.Length, first.Length);
        for (var r = 0; r < lines.Rows; r++)
        {
            if (array.ElementAt(r).AsArray is not { Rank: 1 } line || line.Length != first.Length)
                throw ExcelErrors.Mismatch();
            for (var c = 0; c < lines.Columns; c++)
                lines[r, c] = Item(line.ElementAt(c), region);
        }
        return lines;
    }

    /// <summary>
    /// An array of the size Excel makes of so many rows and columns: columns are counted with 16 bits (measured: of a list of 70,000 values there are 4,464, and Transpose gives as many for so many rows).
    /// </summary>
    static ArrayValue Sized(int rows, int columns)
    {
        columns &= 0xFFFF;
        return columns == 0 || rows == 0 || (long)rows * columns > ArrayValue.Largest ? throw ExcelErrors.Mismatch() : new ArrayValue(rows, columns);
    }

    Value Item(VbaValue value, VbaRegion region)
    {
        switch (value.Kind)
        {
            case VbaKind.Empty:
                return Value.Empty;
            case VbaKind.Object:
                return value.AsObject switch { null => throw ExcelErrors.Invalid(), RangeObject cells => Item(cells.GetDefault(), region), _ => throw ExcelErrors.Failed() };
            case VbaKind.Array:
                return value.AsArray is { Length: 1 } single ? Item(single.ElementAt(0), region) : throw ExcelErrors.Mismatch();
            case VbaKind.Null or VbaKind.Record:
                throw ExcelErrors.Mismatch();
            default:
                return value.IsMissing ? Value.Empty : Plain(value, region);
        }
    }

    /// <summary>
    /// What a function gave: cells as a Range, one row of values as a list that counts from 1, several rows as an array of two dimensions. Values that nothing was done with are Empty where the cell is, where
    /// others have 0 (measured: Index and VLookup, Choose and IfError).
    /// </summary>
    /// <param name="value">What the calculation gave.</param>
    /// <param name="keepsWhole">Whether numbers are whole ones that were given as such.</param>
    static VbaValue Taken(in Value value, bool keepsWhole)
    {
        switch (value.Kind)
        {
            case Kind.Reference:
                return CellsOf(value.Reference) is { } cells ? cells : VbaValue.Error(2023);
            case Kind.Missing:
                return VbaValue.Double(0);
            case Kind.Array:
                var array = value.Array;
                var columns = array.Columns & 0xFFFF;
                if (columns == 0)
                    throw ExcelErrors.Mismatch();
                var values = array.Rows == 1 ? new VbaArray(VbaKind.Variant, (1, columns)) : new VbaArray(VbaKind.Variant, (1, array.Rows), (1, columns));
                for (var r = 0; r < array.Rows; r++)
                {
                    for (var c = 0; c < columns; c++)
                    {
                        var item = Taken(array[r, c] is { IsReference: true } inside ? Value.BadValue : array[r, c], keepsWhole);
                        if (array.Rows == 1)
                            values[c + 1] = item;
                        else
                            values[r + 1, c + 1] = item;
                    }
                }
                return values;
            default:
                return keepsWhole && value.IsNumber && value.Number is >= short.MinValue and <= short.MaxValue && Math.Floor(value.Number) == value.Number ? (int)value.Number : CellValues.Of(value.ToCell());
        }
    }
}

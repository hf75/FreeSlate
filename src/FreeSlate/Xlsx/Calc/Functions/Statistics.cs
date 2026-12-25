namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What a cell must be to count for COUNTIF, SUMIF and their like: a value to be equal to, or a comparison written
/// as a text (">5", "<>", "a*"). What follows the comparison sign is read as a number, a date, a logical value or an
/// error where it reads as one, and is a text with wildcards otherwise.
/// </summary>
readonly struct Criterion
{
    enum Test : byte
    {
        Equal,
        NotEqual,
        Less,
        LessEqual,
        Greater,
        GreaterEqual,
    }

    readonly Test test;
    readonly Kind kind;
    readonly double number;
    readonly string? text;
    readonly Wildcards? wildcards;

    /// <summary>The entity, picture or link a cell must hold: one of the same content.</summary>
    readonly RichValue? rich;
    readonly Culture culture;
    readonly Calculator calc;

    /// <summary>By the rules of Lotus 1-2-3: a number, "=7" too, asks for no text that reads as it, and "&lt;>x" for texts alone.</summary>
    readonly bool lotus;

    Criterion(Test test, Kind kind, double number, string? text, Calculator calc, bool lotus = false, RichValue? rich = null)
    {
        (this.test, this.kind, this.number, this.text, this.calc, this.lotus, this.rich) = (test, kind, number, text, calc, lotus, rich);
        culture = calc.Culture;
        // A tilde is a sign like any other to Lotus.
        wildcards = text != null && Wildcards.Has(text) ? new Wildcards(lotus ? text.Replace("~", "~~", StringComparison.Ordinal) : text) : null;
    }

    public static Criterion Of(in Value criterion, Calculator calc, bool lotus = false)
    {
        if (lotus && criterion.IsText && Lotus(criterion.Text, calc) is { } asked)
            return asked;
        switch (criterion.Kind)
        {
            case Kind.Number:
                return new Criterion(Test.Equal, Kind.Number, criterion.Number, null, calc, lotus);
            case Kind.Logical:
                return new Criterion(Test.Equal, Kind.Logical, criterion.Number, null, calc, lotus);
            case Kind.Error:
                return new Criterion(Test.Equal, Kind.Error, criterion.Number, null, calc, lotus);
            case Kind.Rich:
                return new Criterion(Test.Equal, Kind.Rich, 0, null, calc, lotus, criterion.Rich);
            case Kind.Text:
                break;
            default:
                // An empty cell as a criterion is a zero.
                return new Criterion(Test.Equal, Kind.Number, 0, null, calc, lotus);
        }
        var written = criterion.Text;
        var (test, length) = written switch
        {
            _ when written.StartsWith(">=", StringComparison.Ordinal) => (Test.GreaterEqual, 2),
            _ when written.StartsWith("<=", StringComparison.Ordinal) => (Test.LessEqual, 2),
            _ when written.StartsWith("<>", StringComparison.Ordinal) => (Test.NotEqual, 2),
            _ when written.StartsWith('>') => (Test.Greater, 1),
            _ when written.StartsWith('<') => (Test.Less, 1),
            _ when written.StartsWith('=') => (Test.Equal, 1),
            _ => (Test.Equal, 0),
        };
        var operand = written[length..];
        if (operand.Length == 0)
        {
            // "=" alone asks for empty cells, "<>" alone for cells that hold something; an empty text for cells empty or holding one.
            return new Criterion(test, length == 0 ? Kind.Text : Kind.Empty, 0, "", calc, lotus);
        }
        if (calc.TryNumber(operand, out var number))
            return new Criterion(test, Kind.Number, number, operand, calc, lotus);
        if (calc.Culture.IsTrue(operand))
            return new Criterion(test, Kind.Logical, 1, null, calc, lotus);
        if (calc.Culture.IsFalse(operand))
            return new Criterion(test, Kind.Logical, 0, null, calc, lotus);
        if (operand[0] == '#')
        {
            // An error value by its name in the workbook's language. The older errors compare by their numbers. The
            // names of the newer ones compare with no cell at all, neither with the error nor with a text, and "#CALC!"
            // is such a name in English wherever it is written; the culture's own names for #CALC! and #UNKNOWN! are
            // texts like any other (measured in German: "#KALK!" counts the cells that hold this text).
            if (operand.Equals("#CALC!", StringComparison.OrdinalIgnoreCase) || operand.Equals("#PYTHON!", StringComparison.OrdinalIgnoreCase))
                return new Criterion(test, Kind.Lambda, 0, null, calc, lotus);
            if (calc.Culture.TryParseError(operand, out var error) && error is not (CellError.Calculation or CellError.Unknown))
                return new Criterion(test, error <= CellError.GettingData ? Kind.Error : Kind.Lambda, (double)error, null, calc, lotus);
        }
        return new Criterion(test, Kind.Text, 0, operand, calc, lotus);
    }

    /// <summary>
    /// What a text asks for by the rules of Lotus 1-2-3, where they differ (measured): without a sign in front it is a text,
    /// whatever it reads as ("7" takes the text "7" and no number); a tilde in front asks for the texts that are others ("~a*"
    /// takes "b"), and so does "&lt;>" before anything ("&lt;>7" takes every text but "7", and no number); "~" alone asks for
    /// the texts that are not empty.
    /// </summary>
    static Criterion? Lotus(string written, Calculator calc)
    {
        if (written.Length == 0)
            return null;
        if (written[0] == '~')
            return new Criterion(Test.NotEqual, Kind.Text, 0, written[1..], calc, lotus: true);
        if (written.StartsWith("<>", StringComparison.Ordinal))
            return written.Length == 2 ? null : new Criterion(Test.NotEqual, Kind.Text, 0, written[2..], calc, lotus: true);
        if (written[0] is not ('=' or '<' or '>'))
            return new Criterion(Test.Equal, Kind.Text, 0, written, calc, lotus: true);
        return null;
    }

    /// <summary>Whether the criterion counts empty cells too.</summary>
    public bool MatchesEmpty => Matches(Value.Empty);

    public bool Matches(in Value cell)
    {
        switch (kind)
        {
            case Kind.Lambda:
                // The name of an error that compares with no cell: only "<>" holds, and for every cell.
                return test == Test.NotEqual;
            case Kind.Rich:
                return cell.IsRich && cell.Rich == rich;
            case Kind.Empty:
                // "=": cells that hold nothing; "<>": cells that hold something; another sign alone asks for no cell.
                return test switch
                {
                    Test.Equal => cell.IsEmpty,
                    Test.NotEqual => !cell.IsEmpty,
                    _ => false,
                };
            case Kind.Number:
                {
                    bool? order = cell.Kind switch
                    {
                        Kind.Number => true,
                        // A text that reads as the number is equal to it, and still counts as unequal to it:
                        // "=23" takes the text "23", and so does "<>23".
                        Kind.Text when test == Test.Equal && !lotus => calc.TryNumber(cell.Text, out var read) && read == number ? null : false,
                        _ => false,
                    };
                    if (order == null)
                        return test == Test.Equal;
                    if (order == false)
                        return test == Test.NotEqual;
                    var compared = cell.Number.CompareTo(number);
                    return test switch
                    {
                        Test.Equal => compared == 0,
                        Test.NotEqual => compared != 0,
                        Test.Less => compared < 0,
                        Test.LessEqual => compared <= 0,
                        Test.Greater => compared > 0,
                        _ => compared >= 0,
                    };
                }
            case Kind.Logical:
                {
                    if (cell.Kind != Kind.Logical)
                        return test == Test.NotEqual;
                    var compared = cell.Number.CompareTo(number);
                    return test switch
                    {
                        Test.Equal => compared == 0,
                        Test.NotEqual => compared != 0,
                        Test.Less => compared < 0,
                        Test.LessEqual => compared <= 0,
                        Test.Greater => compared > 0,
                        _ => compared >= 0,
                    };
                }
            case Kind.Error:
                {
                    if (cell.Kind != Kind.Error)
                        return test == Test.NotEqual;
                    // Error values stand in the order of their numbers: #DIV/0! is less than #N/A.
                    var compared = cell.Number.CompareTo(number);
                    return test switch
                    {
                        Test.Equal => compared == 0,
                        Test.NotEqual => compared != 0,
                        Test.Less => compared < 0,
                        Test.LessEqual => compared <= 0,
                        Test.Greater => compared > 0,
                        _ => compared >= 0,
                    };
                }
            default:
                {
                    if (lotus && test == Test.NotEqual && (cell.Kind != Kind.Text || text!.Length == 0))
                        return cell.IsText && cell.Text.Length > 0;
                    if (text!.Length == 0)
                        return cell.IsEmpty || cell.IsText && cell.Text.Length == 0;
                    if (cell.Kind != Kind.Text)
                        return test == Test.NotEqual;
                    if (test is Test.Equal or Test.NotEqual)
                    {
                        var same = wildcards != null ? wildcards.Match(cell.Text, culture) : culture.Same(cell.Text, text);
                        return same == (test == Test.Equal);
                    }
                    var compared = culture.Compare(cell.Text, text);
                    return test switch
                    {
                        Test.Less => compared < 0,
                        Test.LessEqual => compared <= 0,
                        Test.Greater => compared > 0,
                        _ => compared >= 0,
                    };
                }
        }
    }
}

// Counting and summing by criteria, and the first of the statistics.
static partial class Functions
{
    static void RegisterStatistics()
    {
        // A criterion may be an error value: the cells that hold it count.
        const FunctionFlags any = FunctionFlags.TakesErrors;
        Set("COUNTIF", static (ref Args a) => Conditional(ref a, Condensing.Count, values: -1, criteria: 0), any);
        Set("COUNTIFS", static (ref Args a) => Conditional(ref a, Condensing.Count, values: -1, criteria: 0), any);
        Set("SUMIF", static (ref Args a) => Conditional(ref a, Condensing.Sum, values: a.Count > 2 ? 2 : 0, criteria: 0, pairs: 1, anchored: true), any);
        Set("AVERAGEIF", static (ref Args a) => Conditional(ref a, Condensing.Average, values: a.Count > 2 ? 2 : 0, criteria: 0, pairs: 1, anchored: true), any);
        Set("SUMIFS", static (ref Args a) => Conditional(ref a, Condensing.Sum, values: 0, criteria: 1), any);
        Set("AVERAGEIFS", static (ref Args a) => Conditional(ref a, Condensing.Average, values: 0, criteria: 1), any);
        Set("MAXIFS", static (ref Args a) => Conditional(ref a, Condensing.Most, values: 0, criteria: 1), any);
        Set("MINIFS", static (ref Args a) => Conditional(ref a, Condensing.Least, values: 0, criteria: 1), any);
        Set("COUNTBLANK", static (ref Args a) =>
        {
            if (!a[0].IsReference)
                return a[0].IsError ? a[0] : Value.BadValue;
            // One rectangle of cells, not several.
            if (a[0].Reference.Next != null)
                return Value.BadValue;
            // Cells that hold nothing or an empty text.
            long filled = 0;
            a.E.Scan(a[0].Reference, ref filled, static (ref long n, in Value cell) =>
            {
                if (!(cell.IsText && cell.Text.Length == 0))
                    n++;
                return true;
            });
            return (double)(a.E.CountCells(a[0].Reference) - filled);
        });
        Set("MEDIAN", static (ref Args a) =>
        {
            var numbers = new List<double>();
            if (!a.E.Numbers(a.From(0), numbers, all: false, out var failure))
                return failure;
            if (numbers.Count == 0)
                return Value.BadNumber;
            numbers.Sort();
            var middle = numbers.Count / 2;
            if ((numbers.Count & 1) != 0)
                return numbers[middle];
            // The middle between two numbers; of two too small to divide it is their plain mean (measured: MEDIAN(EXP(-740),EXP(-740)) is that number).
            var sum = Arithmetic.Add(numbers[middle - 1], numbers[middle]);
            return Arithmetic.TooSmall(sum) ? sum / 2 : Arithmetic.Divide(sum, 2);
        });
        Set("LARGE", static (ref Args a) => Ranked(ref a, largest: true));
        Set("SMALL", static (ref Args a) => Ranked(ref a, largest: false));
    }

    /// <summary>LARGE and SMALL: the k-th largest or smallest of the numbers.</summary>
    static Value Ranked(ref Args a, bool largest)
    {
        var numbers = new List<double>();
        if (!a.E.Numbers(a.From(0)[..1], numbers, all: false, out var failure))
            return failure;
        var k = a.Number(1);
        if (a.Failed)
            return a.Failure;
        // The place is one of those there are; a fraction of a place counts down for SMALL and up for LARGE.
        if (!(k >= 1 && k <= numbers.Count))
            return Value.BadNumber;
        var place = (long)(largest ? Math.Ceiling(k) : Math.Floor(k));
        numbers.Sort();
        return numbers[(int)(largest ? numbers.Count - place : place - 1)];
    }

    enum Condensing
    {
        Count,
        Sum,
        Average,
        Most,
        Least,
    }

    /// <summary>
    /// The functions that count, sum or average the cells of a range where cells of other ranges meet criteria: each
    /// pair of a range and a criterion narrows the cells that count; all ranges have one shape. For SUMIF and
    /// AVERAGEIF the range of values begins at its first cell and takes the shape of the range of the criterion.
    /// </summary>
    static Value Conditional(ref Args a, Condensing how, int values, int criteria, int pairs = -1, bool anchored = false)
    {
        var e = a.E;
        if (pairs < 0)
            pairs = (a.Count - criteria) / 2;
        if (pairs < 1)
            return Value.BadValue;
        Span<Block> ranges = pairs <= 8 ? new Block[8].AsSpan(0, pairs) : new Block[pairs];
        var tests = new Criterion[pairs];
        for (var i = 0; i < pairs; i++)
        {
            ref readonly var range = ref a[criteria + 2 * i];
            if (!range.IsReference || !range.Reference.IsSimple)
                return range.IsError ? range : Value.BadValue;
            if (!Block.From(e, range, out ranges[i], out var failure))
                return failure;
            if (ranges[i].Rows != ranges[0].Rows || ranges[i].Columns != ranges[0].Columns)
                return Value.BadValue;
            var criterion = e.One(a[criteria + 2 * i + 1]);
            if (IsTooLong(criterion))
                return Value.BadValue;
            tests[i] = Criterion.Of(criterion, e.Calc, e.Lotus);
        }
        var (rows, columns) = (ranges[0].Rows, ranges[0].Columns);
        Block data = default;
        if (values >= 0)
        {
            ref readonly var given = ref a[values];
            if (!given.IsReference || !given.Reference.IsSimple)
                return given.IsError ? given : Value.BadValue;
            var reference = given.Reference;
            if (anchored)
            {
                // From the first cell on, as large as the range of the criterion, as far as the sheet goes.
                var first = reference.Range;
                reference = new Reference(reference.Sheet, new RangeRef(first.Row, first.Column,
                    Math.Min(first.Row + rows - 1, Grid.Rows - 1), Math.Min(first.Column + columns - 1, Grid.Columns - 1)));
            }
            else if (reference.Range.Rows != rows || reference.Range.Columns != columns)
                return Value.BadValue;
            Block.From(e, Value.Of(reference), out data, out _);
        }
        // Beyond the rows the sheets have cells in, every cell is empty.
        var filled = values >= 0 ? data.FilledRows : 0;
        for (var i = 0; i < pairs; i++)
            filled = Math.Max(filled, ranges[i].FilledRows);
        filled = Math.Min(filled, rows);
        var tally = new Tally();
        var (least, most) = (double.PositiveInfinity, double.NegativeInfinity);
        long count = 0;
        for (var r = 0; r < filled; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var met = true;
                for (var i = 0; i < pairs && met; i++)
                    met = tests[i].Matches(ranges[i][r, c]);
                if (!met)
                    continue;
                if (how == Condensing.Count)
                {
                    count++;
                    continue;
                }
                if (r >= data.Rows || c >= data.Columns)
                    continue;
                var value = data[r, c];
                if (value.IsError)
                    return value;
                if (value.IsRich)
                    return Value.BadValue;
                if (!value.IsNumber)
                    continue;
                tally.Add(value.Number);
                (least, most) = (Math.Min(least, value.Number), Math.Max(most, value.Number));
            }
        }
        if (how == Condensing.Count)
        {
            // The empty cells beyond count where every criterion takes an empty cell.
            var beyond = (long)(rows - filled) * columns;
            if (beyond > 0)
            {
                var empties = true;
                for (var i = 0; i < pairs && empties; i++)
                    empties = tests[i].MatchesEmpty;
                if (empties)
                    count += beyond;
            }
            return (double)count;
        }
        return how switch
        {
            Condensing.Sum => Value.Of(tally.Settled),
            Condensing.Average => tally.Count == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(tally.Settled, tally.Count)),
            Condensing.Most => tally.Count == 0 ? Value.Zero : Value.Raw(most),
            _ => tally.Count == 0 ? Value.Zero : Value.Raw(least),
        };
    }
}

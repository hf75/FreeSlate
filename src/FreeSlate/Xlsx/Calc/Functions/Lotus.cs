namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// How a function follows the rules of Lotus 1-2-3: whether it counts the texts and logical values in its ranges and those
/// in its arrays as numbers, and the code it is calculated by in place of its own.
/// </summary>
readonly record struct LotusRule(bool Cells, bool Items, Call? Call = null);

// What single functions do otherwise on a sheet calculated by the rules of Lotus 1-2-3 (see Evaluator.Lotus.cs), as measured
// with the questions in tests/corpus/xlsx/questions/lotus.
static partial class Functions
{
    static readonly Dictionary<string, LotusRule> lotusRules = [];

    /// <summary>What a function does otherwise by the rules of Lotus 1-2-3; nothing for most.</summary>
    public static LotusRule LotusRuleOf(Function function) => lotusRules.GetValueOrDefault(function.Name);

    static void RegisterLotus()
    {
        // The texts and logical values among the cells and in arrays are numbers to the functions Lotus had, and to a few of
        // their kin: SUM(A1:A3) over 3, "x" and TRUE is 4, but AVERAGE, MAX, STDEV and COUNT pass over them as ever.
        foreach (var name in (ReadOnlySpan<string>)["SUM", "SUMSQ", "PRODUCT", "AVEDEV", "DEVSQ", "GEOMEAN", "STDEVP", "STDEV.P", "VARP", "VAR.P",
                     "NPV", "MIRR", "ZTEST", "Z.TEST", "FREQUENCY"])
            lotusRules[name] = new(true, true);
        // These count them among the cells, not in arrays; to AND, OR and XOR a text there is FALSE.
        foreach (var name in (ReadOnlySpan<string>)["HARMEAN", "KURT", "SKEW", "SKEW.P", "MEDIAN", "LARGE", "SMALL", "TRIMMEAN", "IRR", "RANK", "RANK.EQ", "RANK.AVG",
                     "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC",
                     "AND", "OR", "XOR"])
            lotusRules[name] = new(true, false);
        // The remainder has the sign of the number divided, not the divisor's: MOD(-5,3) is -2.
        lotusRules["MOD"] = new(false, false, static (ref Args a) =>
        {
            var (n, d) = (a.Number(0), a.Number(1));
            if (a.Failed)
                return a.Failure;
            if (Arithmetic.IsNothing(d))
                return Value.DivisionByZero;
            if (Math.Abs(n / d) >= 1125900000000.0)
                return Value.BadNumber;
            var r = n % d;
            return r == 0 ? Value.Zero : Arithmetic.TooSmall(r) ? Value.BadNumber : r;
        });
        // A month is one of twelve and a day one the month has: DATE(2020,13,1) and DATE(2019,2,29) are #NUM!, where the
        // calendar goes on otherwise. The 29th of February 1900 is a day to Lotus as it is to Excel.
        lotusRules["DATE"] = new(false, false, static (ref Args a) =>
        {
            var (year, month, day) = (Arithmetic.Near(a.Number(0)), Arithmetic.Near(a.Number(1)), Arithmetic.Near(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (year is < 0 or >= 10000 || month is < 1 or > 12 || day < 1)
                return Value.BadNumber;
            var y = (int)year < 1900 ? (int)year + 1900 : (int)year;
            return day <= (y == 1900 && month == 2 ? 29 : DateTime.DaysInMonth(y, (int)month)) && DateSerial.FromDate(y, (int)month, 1, a.E.Calc.Date1904) is { } first
                ? first + day - 1 : Value.BadNumber;
        });
        // DAYS reads the days of texts as ever: DAYS("5",1) is 4 and DAYS("a",1) #VALUE!, where "5"-1 is -1 here.
        var days = Known("DAYS").Call!;
        lotusRules["DAYS"] = new(false, false, (ref Args a) =>
        {
            a.E.Lotus = false;
            var result = days(ref a);
            a.E.Lotus = true;
            return result;
        });
        // The texts of a range are 0 to MINA and MAXA as ever, those of an array are nothing: MINA({"a",2,3}) is 2.
        lotusRules["MINA"] = new(false, false, static (ref Args a) => Extreme(ref a, least: true, Evaluator.Counting.All | Evaluator.Counting.NotItems));
        lotusRules["MAXA"] = new(false, false, static (ref Args a) => Extreme(ref a, least: false, Evaluator.Counting.All | Evaluator.Counting.NotItems));
        // One occurrence alone cannot be asked for: which one is no text (SUBSTITUTE("aa","a","b",1) is #VALUE!).
        var substitute = Known("SUBSTITUTE").Call!;
        lotusRules["SUBSTITUTE"] = new(false, false, (ref Args a) => a.Absent(3) ? substitute(ref a) : Value.BadValue);
        // What an argument says itself has to be a text; what stands in cells and arrays is written as a text as ever:
        // CONCAT(5) is #VALUE!, CONCAT(A1) is "5" and CONCAT({1,2}) "12". The second argument of TEXTJOIN is no text.
        foreach (var (name, other) in (ReadOnlySpan<(string, int)>)[("CONCAT", -1), ("TEXTJOIN", 1)])
        {
            var joined = Known(name).Call!;
            lotusRules[name] = new(false, false, (ref Args a) =>
            {
                for (var i = 0; i < a.Count; i++)
                {
                    if (i != other && a[i].Kind is Kind.Number or Kind.Logical)
                        return Value.BadValue;
                }
                return joined(ref a);
            });
        }
    }

    /// <summary>
    /// Whether one of the calculations of SUBTOTAL and AGGREGATE counts texts and logical values, as the function of its
    /// name does: PRODUCT, STDEVP, SUM and VARP, MEDIAN and the six that look for a place or a share.
    /// </summary>
    static bool LotusCounts(Evaluator e, int calculation) => e.Lotus && calculation is 6 or 8 or 9 or 11 or 12 or >= 14;

    /// <summary>
    /// Where MATCH, VLOOKUP and HLOOKUP find what has to be equal; -1 where they do not. A text is found where it is the
    /// same to the letter, capital ones apart from small ones. A number is found among the numbers and logical values (1 finds
    /// TRUE), and zero in an empty cell too; a range without any gives its last cell for zero (measured: MATCH(0,A1:A3,0) over
    /// 1, 2 and 3 is 3).
    /// </summary>
    static int LotusEqual(Evaluator e, in Value lookup, in Block block, bool vertical, bool wildcards)
    {
        var count = vertical ? block.Rows : block.Columns;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        switch (KindOf(lookup))
        {
            case Kind.Text:
                var pattern = wildcards && Wildcards.Has(lookup.Text) ? new Wildcards(lookup.Text) : null;
                for (var i = 0; i < filled; i++)
                {
                    var cell = vertical ? block[i, 0] : block[0, i];
                    if (cell.IsText && (pattern != null ? pattern.Match(cell.Text, null) : string.Equals(cell.Text, lookup.Text, StringComparison.Ordinal)))
                        return i;
                }
                return -1;
            case Kind.Number:
                var number = lookup.IsNumber ? lookup.Number : 0;
                for (var i = 0; i < filled; i++)
                {
                    var cell = vertical ? block[i, 0] : block[0, i];
                    if (cell.Kind is Kind.Number or Kind.Logical ? cell.Number == number : number == 0 && cell.IsEmpty)
                        return i;
                }
                return number != 0 || !block.IsRange ? -1 : filled < count ? filled : count - 1;
            default:
                return Find(e, lookup, block, vertical, 0);
        }
    }

    /// <summary>
    /// Where LOOKUP, and VLOOKUP and HLOOKUP with a number, find the last value not greater than the one looked up; -1 where
    /// there is none. They go from the first value on and stop at one that is equal, or before the first that is greater, whatever
    /// comes after it. To a number no text and no empty cell is greater, -1 too (measured: over five texts and three empty
    /// cells it finds the last of them); a text goes by the texts alone.
    /// </summary>
    static int LotusUpTo(Evaluator e, in Value lookup, in Block block, bool vertical)
    {
        var count = vertical ? block.Rows : block.Columns;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        var last = -1;
        switch (KindOf(lookup))
        {
            case Kind.Text:
                for (var i = 0; i < filled; i++)
                {
                    var cell = vertical ? block[i, 0] : block[0, i];
                    if (!cell.IsText)
                        continue;
                    var order = e.Culture.Compare(cell.Text, lookup.Text);
                    if (order == 0)
                        return i;
                    if (order > 0)
                        break;
                    last = i;
                }
                return last;
            case Kind.Number:
                var number = lookup.IsNumber ? lookup.Number : 0;
                for (var i = 0; i < filled; i++)
                {
                    var cell = vertical ? block[i, 0] : block[0, i];
                    if (cell.IsError)
                        continue;
                    if (cell.Kind is Kind.Number or Kind.Logical)
                    {
                        if (cell.Number == number)
                            return i;
                        if (cell.Number > number)
                            return last;
                    }
                    last = i;
                }
                return count - 1;
            default:
                return Find(e, lookup, block, vertical, 1);
        }
    }

    /// <summary>
    /// Where MATCH finds a number in a range with the mode 1 or -1; -1 where it does not. Here a text is no longer passed over: it is 0 to
    /// the number, and the place found is that of the number behind it. Measured with 256 searches over texts at every place of
    /// lists of one to six cells, which all agree; over 10, 20, "x", 40, 50, 60 the numbers from 20 to 39 are found at 2, those
    /// from 40 to 49 at 4, and 0 too; 5, 50 and 60 nowhere.
    /// </summary>
    static int LotusPlace(double number, in Block block, bool vertical, bool downwards)
    {
        var values = block;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        var (low, high, best, passed) = (0, (vertical ? block.Rows : block.Columns) - 1, -1, false);
        if (downwards)
        {
            // From the first value on to the last before a smaller one; a text is never smaller.
            for (var i = 0; i < filled; i++)
            {
                if (Number(i, out var value) && value <= number)
                    return value == number ? i : i - 1;
            }
            return high;
        }
        while (low <= high)
        {
            var middle = low + (high - low) / 2;
            if (Number(middle, out var value))
            {
                if (value > number)
                {
                    high = middle - 1;
                    continue;
                }
                // Behind a text with a number after it nothing is found but that number.
                if (passed)
                    return -1;
                if (value == number)
                {
                    while (middle + 1 < filled && Number(middle + 1, out var next) && next == number)
                        middle++;
                    return middle;
                }
                (best, low) = (middle, middle + 1);
                continue;
            }
            var at = middle;
            while (at < high && !Number(++at, out _))
            {
            }
            if (number < 0 || at == middle)
            {
                high = middle - 1;
                continue;
            }
            if (number == 0)
                return at;
            best = at;
            if (!Number(at, out _))
                high = middle - 1;
            else
                (low, passed) = (at + 1, at < high);
        }
        if (passed)
        {
            // The number behind the text was not compared yet: from it back to the first that is not greater.
            while (best >= 0 && (!Number(best, out var value) || value > number))
                best--;
        }
        return best;

        bool Number(int i, out double value)
        {
            var cell = i >= filled ? default : vertical ? values[i, 0] : values[0, i];
            value = cell.Kind is Kind.Number or Kind.Logical ? cell.Number : 0;
            return cell.Kind is Kind.Number or Kind.Logical or Kind.Empty;
        }
    }
}

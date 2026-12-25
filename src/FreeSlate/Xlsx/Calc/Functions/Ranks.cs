using System.Globalization;

namespace FreeSlate.Xlsx.Calc;

// Order: ranks, percentiles and quartiles.
static partial class Functions
{
    static void RegisterRanks()
    {
        Set("PERCENTILE", static (ref Args a) => Percentile(ref a, exclusive: false, quartile: false));
        Set("PERCENTILE.INC", static (ref Args a) => Percentile(ref a, exclusive: false, quartile: false));
        Set("PERCENTILE.EXC", static (ref Args a) => Percentile(ref a, exclusive: true, quartile: false));
        Set("QUARTILE", static (ref Args a) => Percentile(ref a, exclusive: false, quartile: true));
        Set("QUARTILE.INC", static (ref Args a) => Percentile(ref a, exclusive: false, quartile: true));
        Set("QUARTILE.EXC", static (ref Args a) => Percentile(ref a, exclusive: true, quartile: true));
        Set("PERCENTRANK", static (ref Args a) => PercentRank(ref a, exclusive: false));
        Set("PERCENTRANK.INC", static (ref Args a) => PercentRank(ref a, exclusive: false));
        Set("PERCENTRANK.EXC", static (ref Args a) => PercentRank(ref a, exclusive: true));
        Set("RANK", static (ref Args a) => Rank(ref a, average: false));
        Set("RANK.EQ", static (ref Args a) => Rank(ref a, average: false));
        Set("RANK.AVG", static (ref Args a) => Rank(ref a, average: true));
    }

    /// <summary>
    /// The numbers of PERCENTILE, QUARTILE and PERCENTRANK, in order: as MEDIAN takes them (a number, a logical value
    /// or a text that reads as a number written as an argument counts; of ranges and arrays only the numbers).
    /// </summary>
    static bool Sorted(ref Args a, List<double> numbers, out Value failure)
    {
        if (!a.E.Numbers(a.From(0)[..1], numbers, all: false, out failure))
            return false;
        numbers.Sort();
        return true;
    }

    /// <summary>
    /// PERCENTILE and QUARTILE: the number at a share of the way through the numbers in order, between two of them in
    /// proportion. The place counts from one: p(n-1)+1 for the inclusive forms and p(n+1) for the exclusive ones, and
    /// what lies beyond the whole place is that place's share of the step to the next number (measured: all 976
    /// results of the three forms of both; counted from zero instead, the fraction keeps digits the place counted from
    /// one has lost, and 30 results come out a step apart). The share is read before the numbers, and its range checked
    /// after them; QUARTILE takes its quarter cut down to a whole one, but none below zero (measured: -0.5 is #NUM!).
    /// The exclusive forms need the place among the numbers.
    /// </summary>
    static Value Percentile(ref Args a, bool exclusive, bool quartile)
    {
        var share = a.Number(1);
        if (a.Failed)
            return a.Failure;
        var numbers = new List<double>();
        return Sorted(ref a, numbers, out var failure) ? AtShare(numbers, share, exclusive, quartile) : failure;
    }

    /// <summary>The number PERCENTILE or QUARTILE finds at a share (a quarter for QUARTILE) of numbers in order.</summary>
    static Value AtShare(List<double> numbers, double share, bool exclusive, bool quartile)
    {
        if (numbers.Count == 0)
            return Value.BadNumber;
        if (quartile)
        {
            if (!(share >= 0 && share < 5))
                return Value.BadNumber;
            share = Math.Floor(share) / 4;
        }
        if (!(share >= 0 && share <= 1))
            return Value.BadNumber;
        var n = numbers.Count;
        var place = exclusive ? share * (n + 1) : share * (n - 1) + 1;
        if (!(place >= 1 && place <= n))
            return Value.BadNumber;
        var whole = (int)Math.Floor(place);
        var fraction = place - whole;
        var low = numbers[whole - 1];
        if (whole == n || fraction == 0)
            return low;
        return Value.Of(low + fraction * (numbers[whole] - low));
    }

    /// <summary>
    /// PERCENTRANK: where a number stands among the numbers, as a share: its place counted from zero over n-1, or for
    /// PERCENTRANK.EXC its place counted from one over n+1, and 1 for a single number, whatever the count of decimal
    /// places (PERCENTRANK(5,5,-1) is 1); between two numbers the share
    /// of the lower one and the share of the step to the next (measured: of 795 results with up to fifteen places, 5
    /// differ where the place is divided as a whole). The share is cut, not rounded, to the count of decimal places
    /// asked for (3 where it is left out): the share times ten to that count, rounded to fifteen digits with a five
    /// away from zero, cut to a whole number and divided again (measured: PERCENTRANK(E1:E4,3,17) is
    /// 0.6666666666666671 that way). A number outside the numbers is #N/A, after the errors among the numbers; a count
    /// below one #NUM!, after that; a count beyond 308, or a step between two numbers too large for a number, #DIV/0!.
    /// </summary>
    static Value PercentRank(ref Args a, bool exclusive)
    {
        var x = a.Number(1);
        var significance = a.Has(2) ? a.Number(2) : 3;
        if (a.Failed)
            return a.Failure;
        var numbers = new List<double>();
        if (!Sorted(ref a, numbers, out var failure))
            return failure;
        var n = numbers.Count;
        if (n == 0 || x < numbers[0] || x > numbers[^1])
            return Value.NA;
        if (n == 1)
            return 1;
        var digits = Math.Truncate(significance);
        if (digits < 1)
            return Value.BadNumber;
        // The numbers below x; where x is among them its place, else the place in proportion between its neighbours.
        int low = 0, high = n;
        while (low < high)
        {
            var middle = (low + high) >>> 1;
            if (numbers[middle] < x)
                low = middle + 1;
            else
                high = middle;
        }
        double divisor = exclusive ? n + 1 : n - 1, share;
        if (numbers[low] == x)
            share = (exclusive ? low + 1 : low) / divisor;
        else
        {
            var step = numbers[low] - numbers[low - 1];
            if (!double.IsFinite(step))
                return Value.DivisionByZero;
            share = (exclusive ? low : low - 1) / divisor + (x - numbers[low - 1]) / step / divisor;
        }
        var scale = digits <= 308 ? Operators.Ten((int)digits) : double.PositiveInfinity;
        var cut = Math.Floor(Fifteen(share * scale)) / scale;
        return double.IsFinite(cut) ? cut : Value.DivisionByZero;
    }

    /// <summary>
    /// A number rounded to fifteen digits, a five in the sixteenth away from zero as its seventeen digits show it:
    /// PERCENTRANK rounds that way where the share lies exactly between two fifteen-digit numbers (measured: a share of
    /// 0.8987775065566585 to fifteen places is 0.898777506556659).
    /// </summary>
    static double Fifteen(double value)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        // "-d.dddddddddddddddd E+xxx": seventeen digits and the exponent of the first.
        Span<char> text = stackalloc char[32];
        value.TryFormat(text, out var written, "E16", CultureInfo.InvariantCulture);
        var negative = text[0] == '-';
        var first = negative ? 1 : 0;
        var e = text[..written].IndexOf('E');
        var exponent = int.Parse(text[(e + 1)..written], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        long whole = text[first] - '0';
        for (var i = first + 2; i < first + 16; i++)
            whole = whole * 10 + (text[i] - '0');
        if (text[first + 16] >= '5')
            whole++;
        Span<char> result = stackalloc char[40];
        var length = 0;
        if (negative)
            result[length++] = '-';
        whole.TryFormat(result[length..], out var digits, default, CultureInfo.InvariantCulture);
        length += digits;
        result[length++] = 'E';
        (exponent - 14).TryFormat(result[length..], out var exponentLength, default, CultureInfo.InvariantCulture);
        return double.Parse(result[..(length + exponentLength)], NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    /// <summary>What RANK counts of the cells of its range.</summary>
    struct Ranking
    {
        public double Number;
        public long Above, Below, Equal;
        public Value Failure;
    }

    /// <summary>
    /// RANK, RANK.EQ and RANK.AVG: the place of a number among the numbers of a range, from the largest down or with an
    /// order other than zero from the smallest up; numbers are compared exactly (0.30000000000000004 is above 0.3). The
    /// range must be one, but may be several rectangles or reach over sheets; a cell counted twice counts twice. Of equal
    /// numbers RANK gives the first place, RANK.AVG the mean of their places. A number not among them is #N/A, an error
    /// among them the result; an order written as text is #VALUE!, a number too near zero to be one is zero (measured:
    /// RANK(4,A1:A8,"1") is #VALUE!, with EXP(-740) the order is from the largest).
    /// </summary>
    static Value Rank(ref Args a, bool average)
    {
        var number = a.Number(0);
        var ascending = false;
        if (a.Count > 2)
        {
            if (a[2].Kind == Kind.Text)
                return a.Failed ? a.Failure : Value.BadValue;
            ascending = !Arithmetic.IsNothing(a.Number(2));
        }
        if (a.Failed)
            return a.Failure;
        if (!a[1].IsReference)
            return a[1].IsError ? a[1] : Value.BadValue;
        var ranking = new Ranking { Number = number };
        a.E.Scan(a[1].Reference, ref ranking, static (ref Ranking r, in Value cell) =>
        {
            if (cell.IsNumber)
            {
                if (cell.Number > r.Number)
                    r.Above++;
                else if (cell.Number < r.Number)
                    r.Below++;
                else
                    r.Equal++;
            }
            else if (cell.IsError)
            {
                r.Failure = cell;
                return false;
            }
            return true;
        });
        if (ranking.Failure.Kind == Kind.Error)
            return ranking.Failure;
        if (ranking.Equal == 0)
            return Value.NA;
        var before = ascending ? ranking.Below : ranking.Above;
        return average ? before + 1 + (ranking.Equal - 1) / 2.0 : (double)(before + 1);
    }
}

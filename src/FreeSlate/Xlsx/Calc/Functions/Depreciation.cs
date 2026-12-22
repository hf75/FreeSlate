namespace FreeSlate.Xlsx.Calc;

// What an asset loses in value over its life: by the straight line, by the sum of the years' digits, by a declining
// balance (fixed, double, or switching to the straight line), and by the French ways of AMORLINC and AMORDEGRC.
static partial class Functions
{
    static void RegisterDepreciation()
    {
        Set("SLN", static (ref Args a) =>
        {
            var (cost, salvage, life) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            // measured: a life that counts as nothing divides by zero (SLN(2400,300,EXP(-740))), a negative one is taken.
            if (Arithmetic.TooSmall(life))
                return Value.DivisionByZero;
            return Value.Of(Arithmetic.Divide(Arithmetic.Subtract(cost, salvage), life));
        });
        Set("SYD", static (ref Args a) =>
        {
            var (cost, salvage, life, period) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3));
            if (a.Failed)
                return a.Failure;
            // measured: neither the life nor the period is cut to a whole number, and a cost below the salvage is taken.
            if (salvage < 0 || life <= 0 || period <= 0 || period > life)
                return Value.BadNumber;
            var digits = Arithmetic.Add(Arithmetic.Subtract(life, period), 1);
            var share = Arithmetic.Multiply(Arithmetic.Multiply(Arithmetic.Subtract(cost, salvage), digits), 2);
            return Value.Of(Arithmetic.Divide(share, Arithmetic.Multiply(life, Arithmetic.Add(life, 1))));
        });
        Set("DB", static (ref Args a) =>
        {
            var (cost, salvage, life, period) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3));
            // The months of the first year as the older functions read a whole number (measured: 6.9999999 is 7, 12.5 is 12).
            var months = a.Near(4, 12);
            if (a.Failed)
                return a.Failure;
            // measured: a life of 2^31 periods or more is none (2147483647 is taken, 2147483648 is #NUM!).
            if (months < 1 || months > 12 || cost < 0 || salvage < 0 || life <= 0 || period <= 0 || life >= 2147483648.0)
                return Value.BadNumber;
            // The period is cut to a whole one, one below 1 being the first. The one after the life holds the months
            // the first year lacked, so there is none where that year was a whole one.
            var whole = Math.Max(1, Math.Truncate(period));
            if (whole > life + 1 || months == 12 && whole > life)
                return Value.BadNumber;
            if (cost == 0)
                return Value.Zero;
            // The rate that leaves the salvage after the life, rounded to three places (measured: DB(1000000,100000,6,1)
            // is 319000, at 0.319), its root taken through the logarithm.
            var ratio = Arithmetic.Divide(salvage, cost);
            var root = ratio == 0 ? 0 : FinanceMath.Exp(Arithmetic.Divide(1, life) * FinanceMath.Ln(ratio));
            var rate = Rounded(Arithmetic.Subtract(1, root), 3, Rounding.Nearest);
            var first = Arithmetic.Multiply(Arithmetic.Multiply(cost, rate), Arithmetic.Divide(months, 12));
            var book = Arithmetic.Subtract(cost, first);
            if (whole > life)
            {
                // The months left over, on the value after all periods before, the first included even where it is
                // the period asked for (measured: DB(1000000,100000,0.5,1,7) is 174281.25, the 5 months after the 7 of
                // the first year). The product is the processor's, in 64 binary digits (measured: of 24 such periods,
                // 19 agree so and 14 with every step rounded to a double; the others are one unit in the last place off).
                for (var (i, taken) = (2.0, first); i < whole && taken != 0; i++)
                {
                    taken = Arithmetic.Multiply(book, rate);
                    book = Arithmetic.Subtract(book, taken);
                }
                return Value.Of(FinanceMath.InRegisters(book, rate, 12 - months, 12));
            }
            var loss = first;
            for (var i = 2.0; i <= whole && loss != 0; i++)
            {
                loss = Arithmetic.Multiply(book, rate);
                book = Arithmetic.Subtract(book, loss);
            }
            return Value.Of(loss);
        });
        Set("DDB", static (ref Args a) =>
        {
            var (cost, salvage, life, period) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3));
            var factor = a.Number(4, 2);
            if (a.Failed)
                return a.Failure;
            if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || factor <= 0 || period > life)
                return Value.BadNumber;
            // measured: a period below 1 is the first (DDB(2400,300,10,0.5) is 480), a broken one is taken as it is.
            return Value.Of(DecliningPeriod(cost, salvage, life, Math.Max(period, 1), factor));
        });
        Set("VDB", static (ref Args a) =>
        {
            var (cost, salvage, life, start, end) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4));
            // A factor left out is 2, one left empty 0 (measured: VDB(2400,300,10,0,1,,FALSE) is 210, the straight line).
            var factor = a.Number(5, 2);
            var noSwitch = a.Bool(6, false);
            if (a.Failed)
                return a.Failure;
            if (cost < 0 || salvage < 0 || start < 0 || end < start || end > life || factor < 0)
                return Value.BadNumber;
            // A life of 0 that the start and the end keep to divides by it (measured: VDB(2400,300,0,0,0)).
            if (life == 0)
                return Value.DivisionByZero;
            return Value.Of(noSwitch ? DecliningSum(cost, salvage, life, start, end, factor) : SwitchedDecline(cost, salvage, life, start, end, factor));
        });
        Set("AMORLINC", static (ref Args a) => Amortization(ref a, degressive: false));
        Set("AMORDEGRC", static (ref Args a) => Amortization(ref a, degressive: true));
    }

    /// <summary>
    /// DDB of a period: the value after the periods before at the rate of the factor over the life (all of it at
    /// most), less what that would take below the salvage, and nothing where the value is below it already.
    /// </summary>
    static double DecliningPeriod(double cost, double salvage, double life, double period, double factor)
    {
        var rate = Math.Min(Arithmetic.Divide(factor, life), 1);
        var before = Arithmetic.Subtract(period, 1);
        // measured: the first period takes the cost as it is, others the cost times the power of what is left.
        var value = before == 0 ? cost : Arithmetic.Multiply(cost, FinanceMath.Power(Arithmetic.Subtract(1, rate), before));
        var loss = Math.Min(Arithmetic.Multiply(value, rate), Arithmetic.Subtract(value, salvage));
        return Math.Max(loss, 0);
    }

    /// <summary>
    /// The most periods the depreciations step through one by one, about a million; beyond, #NUM! (not measured: Excel
    /// was not asked about lives so long, which no asset has).
    /// </summary>
    const double MostPeriods = 1 << 20;

    /// <summary>
    /// VDB without the switch: the DDB of every period from the start to the end, those broken by the start or the
    /// end in part (measured: VDB(2400,300,10,0,1E-10,2,TRUE) is 4.800000397153781E-08, the part of the period being
    /// the end plus one less the period, and VDB(2400,300,10,0.25,0.75,2,TRUE) 240, the half of the first one's 480).
    /// </summary>
    static double DecliningSum(double cost, double salvage, double life, double start, double end, double factor)
    {
        var (low, high) = (Math.Floor(start), Math.Ceiling(end));
        if (high - low > MostPeriods)
            return double.NaN;
        var sum = 0.0;
        for (var step = 1.0; step <= high - low; step++)
        {
            var period = low + step;
            var loss = DecliningPeriod(cost, salvage, life, period, factor);
            if (period == low + 1 && start > low)
                loss = Arithmetic.Multiply(loss, Arithmetic.Subtract(Math.Min(end, low + 1), start));
            else if (period == high && end < high)
                loss = Arithmetic.Multiply(loss, Arithmetic.Subtract(Arithmetic.Add(end, 1), high));
            sum = Arithmetic.Add(sum, loss);
        }
        return sum;
    }

    /// <summary>
    /// VDB with the switch to the straight line. Measured: Excel steps through the periods from the start's part of a
    /// period on, so that a broken start begins a short first period and every period after it is broken the same way
    /// (VDB(2400,300,10,7.3,9.1,1.5) is 274.58524196808514, 1.8 periods of the line found at 5.3); the value goes down
    /// by what each period takes, and the line, once found, is kept as it was (the same 75.6448546875 for
    /// VDB(2400,300,10,6,6.5,1.5) up to VDB(2400,300,10,9,9.5,1.5)) and taken times the rest of the span at once
    /// (VDB(2400,300,10,5,10,1.5) is 764.89275, where four additions would end in 764.8927500000001). A short first
    /// period lowers the value only (measured: VDB(0,300,10,0.5,1) is -150, as VDB(0,300,10,0,0.5) is). Of 167 such
    /// answers of Excel's, all agree to the last digit.
    /// </summary>
    static double SwitchedDecline(double cost, double salvage, double life, double start, double end, double factor)
    {
        var rate = Math.Min(Arithmetic.Divide(factor, life), 1);
        var (whole, value, loss, straight) = (Math.Floor(start), cost, 0.0, false);
        var shift = Arithmetic.Subtract(start, whole);
        if (shift > 0)
        {
            var part = Arithmetic.Multiply(SwitchPeriod(value, salvage, life, rate, out _), shift);
            if (part > 0)
                value = Arithmetic.Subtract(value, part);
        }
        // The whole periods before the start, the life left counted from the short first period on.
        var steps = 0.0;
        for (var period = 0.0; period < whole && !straight; period++)
        {
            if (++steps > MostPeriods)
                return double.NaN;
            loss = SwitchPeriod(value, salvage, Arithmetic.Subtract(Arithmetic.Subtract(life, shift), period), rate, out straight);
            value = Arithmetic.Subtract(value, loss);
        }
        var (sum, at) = (0.0, start);
        var periods = Math.Ceiling(Arithmetic.Subtract(end, start));
        for (var period = 0.0; period < periods; period++)
        {
            if (!straight)
            {
                if (++steps > MostPeriods)
                    return double.NaN;
                loss = SwitchPeriod(value, salvage, Arithmetic.Subtract(Arithmetic.Subtract(life, start), period), rate, out straight);
            }
            if (straight || period == periods - 1)
                return Arithmetic.Add(sum, Arithmetic.Multiply(loss, Arithmetic.Subtract(end, at)));
            sum = Arithmetic.Add(sum, loss);
            value = Arithmetic.Subtract(value, loss);
            at = Arithmetic.Add(at, 1);
        }
        return sum;
    }

    /// <summary>
    /// A period of VDB with the switch: the straight line over the life left where it gives more than the declining
    /// balance, else the declining balance, at most what is above the salvage.
    /// </summary>
    static double SwitchPeriod(double value, double salvage, double life, double rate, out bool straight)
    {
        var declining = Arithmetic.Multiply(value, rate);
        var left = Arithmetic.Subtract(value, salvage);
        var line = Arithmetic.Divide(left, life);
        straight = line > declining;
        return straight ? line : Math.Min(declining, left);
    }

    /// <summary>
    /// AMORLINC and AMORDEGRC, the French depreciation: the first period runs from the day bought to the end of the
    /// first period, as a part of a year by the basis, and every period after it is a whole year.
    /// </summary>
    static Value Amortization(ref Args a, bool degressive)
    {
        var (cost, bought, first, salvage, period, rate) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4), a.Number(5));
        var basis = Math.Truncate(a.Number(6, 0));
        if (a.Failed)
            return a.Failure;
        // measured: days are cut to whole ones and must be days of the calendar, the first period not before the day
        // bought; the basis is cut to a whole one and 2 (actual/360) is none here.
        var date1904 = a.E.Calc.Date1904;
        var (day, end) = (Math.Floor(bought), Math.Floor(first));
        if (day < 0 || end > LastSerial(date1904) || day > end || basis is < 0 or > 4 or 2)
            return Value.BadNumber;
        if (cost <= 0 || salvage < 0 || salvage > cost || rate <= 0 || period < 0)
            return Value.BadNumber;
        var part = AmortizedYear((int)day, (int)end, (int)basis, date1904);
        // measured: a period between 0 and 1 is the first whole one in AMORLINC; AMORDEGRC answers whatever an earlier
        // calculation left (55, 353 or 5E-324), here the same as AMORLINC.
        var whole = period == 0 ? 0 : Math.Max(1, Math.Truncate(period));
        return degressive ? Degressive(cost, salvage, whole, rate, part) : Value.Of(Linear(cost, salvage, whole, rate, part));
    }

    /// <summary>
    /// AMORLINC: the cost times the rate each year, the first year's part of it, until what is above the salvage is
    /// spent (measured: AMORLINC(2400,39679,39813,300,6,0.15,1) is 168.19672131147536, the rest after five full years).
    /// </summary>
    static double Linear(double cost, double salvage, double whole, double rate, double part)
    {
        var room = Arithmetic.Subtract(cost, salvage);
        var loss = Math.Min(Arithmetic.Multiply(Arithmetic.Multiply(part, rate), cost), room);
        if (whole == 0)
            return loss;
        var (yearly, left) = (Arithmetic.Multiply(cost, rate), Arithmetic.Subtract(room, loss));
        for (var year = 1; year <= whole; year++)
        {
            if (left <= 0)
                return 0;
            if (year > MostPeriods)
                return double.NaN;
            loss = Math.Min(yearly, left);
            left = Arithmetic.Subtract(left, loss);
        }
        return loss;
    }

    /// <summary>
    /// AMORDEGRC: the rate times a coefficient by the life it means (1.5 up to 4 years, 2 up to 6, 2.5 beyond; a life
    /// of 2 years or less is none), on what is left of the cost, rounded to whole units; the year before the last takes
    /// half of what is left and the last the rest; once what is left is below the salvage, nothing.
    /// </summary>
    static Value Degressive(double cost, double salvage, double whole, double rate, double part)
    {
        var life = Arithmetic.Divide(1, rate);
        if (life <= 2)
            return Value.BadNumber;
        // measured: an asset worth no more than its salvage loses nothing at all, also not in the first period.
        if (salvage == cost)
            return Value.Zero;
        var yearly = Arithmetic.Multiply(rate, life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5);
        // The first period rounded, and taken off as rounded; the years after taken off as they are before rounding
        // (measured: AMORDEGRC(2400,39679,39813,300,2,0.05,0) is 250, of 250.47 after the 286.25 of the year before,
        // where 286 taken off would leave 250.5).
        var loss = Math.Min(WholeUnits(Arithmetic.Multiply(Arithmetic.Multiply(part, yearly), cost)), Arithmetic.Subtract(cost, salvage));
        if (whole == 0)
            return Value.Of(loss);
        var value = Arithmetic.Subtract(cost, loss);
        var left = Arithmetic.Subtract(value, salvage);
        var last = Math.Ceiling(life) - 1;
        double exact = 0;
        for (var year = 1; year <= whole; year++)
        {
            if (left < 0 || year > last)
                return Value.Zero;
            if (year > MostPeriods)
                return Value.BadNumber;
            exact = year == last - 1 ? Arithmetic.Multiply(value, 0.5) : year == last ? value : Arithmetic.Multiply(yearly, value);
            left = Arithmetic.Subtract(left, exact);
            value = Arithmetic.Subtract(value, exact);
        }
        return Value.Of(WholeUnits(exact));
    }

    /// <summary>
    /// A depreciation of AMORDEGRC rounded to whole units, from its fifteen digits (measured: 876.5 is 877, and of
    /// 1E+300 the fifteen digits are kept).
    /// </summary>
    static double WholeUnits(double value) => Rounded(Operators.Round15(value), 0, Rounding.Nearest);

    /// <summary>
    /// The part of a year from the day bought to the end of the first period. Measured: by bases 0 and 4 as YEARFRAC
    /// counts; by 1 the actual days over the days of the year bought in, by 3 over 365; in the actual days a
    /// 29 February counts as the 28th (from 29 February 2008 to 31 December 2008 are 307 days, to 1 March 2 days, from
    /// 1 January to 29 February 58). A first period of no days is a whole year (measured where it ends the day bought:
    /// AMORDEGRC(2400,39679,39679,300,0,0.15,0) is 900, the whole 37.5 percent).
    /// </summary>
    static double AmortizedYear(int bought, int end, int basis, bool date1904)
    {
        double part;
        if (basis is 1 or 3)
        {
            var days = end - bought + (LeapDay(bought, date1904) ? 1 : 0) - (LeapDay(end, date1904) ? 1 : 0);
            var year = DateSerial.ToDate(bought, date1904).Year;
            part = Arithmetic.Divide(days, basis == 3 || !DateSerial.IsLeapYear(year) ? 365 : 366);
        }
        else
            part = YearFraction(bought, end, basis, date1904).Number;
        return part == 0 ? 1 : part;
    }

    /// <summary>Whether a day is a 29 February that was (not the one of 1900 that the count from 1900 has).</summary>
    static bool LeapDay(int day, bool date1904)
    {
        var (year, month, date) = DateSerial.ToDate(day, date1904);
        return month == 2 && date == 29 && DateSerial.IsLeapYear(year);
    }
}

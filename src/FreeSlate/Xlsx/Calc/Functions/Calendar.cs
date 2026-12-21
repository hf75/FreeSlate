namespace FreeSlate.Xlsx.Calc;

// Working days, weeks, and the time between two dates.
static partial class Functions
{
    static void RegisterCalendar()
    {
        Set("WEEKNUM", static (ref Args a) =>
        {
            // The day is checked before the kind of week is read (measured: WEEKNUM(-1,"a") is #NUM!).
            if (DayOf(ref a, 0) is not { } day)
                return a.Failure;
            // Left empty, the kind is 1; a fraction is read as the whole number below it, a number just below a whole one
            // being that one (1.9999999 is 2, 2.9999997 is 2).
            var type = a.Has(1) ? Arithmetic.Near(a.Number(1)) : 1;
            if (a.Failed)
                return a.Failure;
            var date1904 = a.E.Calc.Date1904;
            if (type == 21)
                return IsoWeek(day, date1904);
            // The day each week begins with, 0 for Sunday: 1 and 17 Sunday, 2 and 11 Monday, 12 to 16 Tuesday to Saturday.
            // Measured: a kind below zero or from 22 on has no answer of its own in Excel, it gives what the WEEKNUM
            // calculated before it left behind (WEEKNUM(45000,22) is 12 after WEEKNUM(45000,2), #NUM! after
            // WEEKNUM(45000,20)); here it is #NUM! like the other kinds that are none.
            var first = type switch
            {
                1 or 17 => 0,
                2 or 11 => 1,
                >= 12 and <= 16 => (int)type - 10,
                _ => -1,
            };
            if (first < 0)
                return Value.BadNumber;
            // The week with 1 January is the first; the weekday is the one Excel names, so in January and February 1900
            // the weeks are counted from a 1 January that is a Sunday, and day 0 lies in the week before the first.
            var year = DateSerial.ToDate(day, date1904).Year;
            var january = FirstOfYear(year, date1904);
            var before = (DateSerial.DayOfWeek(january, date1904) - first + 7) % 7;
            return (double)(FloorDivide(day - january + before, 7) + 1);
        });
        Set("ISOWEEKNUM", static (ref Args a) => DayOf(ref a, 0) is { } day ? IsoWeek(day, a.E.Calc.Date1904) : a.Failure);
        Set("DAYS360", static (ref Args a) =>
        {
            // All three are read before the dates are checked (measured: DAYS360(-1,2,"a") is #VALUE!); the method is a
            // logical value, a text only as the word for one.
            var (start, end, european) = (a.Number(0), a.Number(1), a.Bool(2, false));
            if (a.Failed)
                return a.Failure;
            var date1904 = a.E.Calc.Date1904;
            // The days are read as DAY reads them, to the second (measured: DAYS360(0,1.9999999) is 2).
            if (DayToSecond(start, date1904) is not { } first || DayToSecond(end, date1904) is not { } last)
                return Value.BadNumber;
            var (y1, m1, d1) = DateSerial.ToDate(first, date1904);
            var (y2, m2, d2) = DateSerial.ToDate(last, date1904);
            if (european)
            {
                // Every 31st is a 30th.
                d1 = Math.Min(d1, 30);
                d2 = Math.Min(d2, 30);
            }
            else
            {
                // The American method: a start on the last day of its month is the 30th, the last of February too;
                // an end on the 31st is the 30th where the start is the 30th now.
                if (d1 == 31 || m1 == 2 && d1 == DateSerial.DaysInMonth(y1, 2, date1904))
                    d1 = 30;
                if (d2 == 31 && d1 == 30)
                    d2 = 30;
            }
            return (double)((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1));
        });
        Set("YEARFRAC", static (ref Args a) =>
        {
            // The basis is read and checked first, then the start, then the end (measured: YEARFRAC("a",-1,9) is #NUM!,
            // YEARFRAC(-1,1,"a") #VALUE!, YEARFRAC(-1,1/0,1) #NUM!): its failure is made to come before the others'.
            var raw = a.Has(2) ? a.Number(2) : 0;
            if (a.Failed)
                return a.Failure;
            // Cut toward zero: 4.9999999 is 4; below zero there is none, though -0.5 would be cut to 0.
            if (raw < 0 || raw >= 5)
            {
                FailAt(ref a, CellError.Number, -1);
                return a.Failure;
            }
            var basis = (int)raw;
            if (DayOf(ref a, 0) is not { } start || DayOf(ref a, 1) is not { } end)
                return a.Failure;
            return YearFraction(start, end, basis, a.E.Calc.Date1904);
        });
        Set("DATEDIF", static (ref Args a) =>
        {
            // All three are read before anything is checked (measured: DATEDIF(-1,"a","X") is #VALUE!, DATEDIF(-1,2,1/0) #DIV/0!).
            var (start, end, unit) = (a.Number(0), a.Number(1), a.Text(2));
            if (a.Failed)
                return a.Failure;
            var date1904 = a.E.Calc.Date1904;
            // A day is the whole day, but one so near the end of 31 December 9999 that it reads as the next day to the
            // second is none (measured: DATEDIF(44000,45099.9999999,"D") is 1099, DATEDIF(44000,2958465.9999999,"D") #NUM!).
            if (DayToSecond(start, date1904) == null || DayToSecond(end, date1904) == null)
                return Value.BadNumber;
            var (first, last) = ((int)Math.Floor(start), (int)Math.Floor(end));
            if (first > last)
                return Value.BadNumber;
            return DateDifference(first, last, unit.ToUpperInvariant(), date1904) is { } result ? result : Value.BadNumber;
        });
        // The working days take the errors among their arguments themselves: Excel reads the weekend of the .INTL forms
        // at a place of its own in the order, and makes an error given for it #NUM! or #VALUE!.
        Set("WORKDAY", static (ref Args a) => Workday(ref a, false), FunctionFlags.TakesErrors);
        Set("WORKDAY.INTL", static (ref Args a) => Workday(ref a, true), FunctionFlags.TakesErrors);
        Set("NETWORKDAYS", static (ref Args a) => NetWorkdays(ref a, false), FunctionFlags.TakesErrors);
        Set("NETWORKDAYS.INTL", static (ref Args a) => NetWorkdays(ref a, true), FunctionFlags.TakesErrors);
    }

    /// <summary>Saturday and Sunday, the weekend unless another is asked for, as bits by the day of the week (bit 0 Sunday).</summary>
    const int SaturdaySunday = 1 | 1 << 6;

    /// <summary>
    /// WORKDAY and WORKDAY.INTL: the working day so many working days after the start, or before it for a count below
    /// zero, the start itself not counted; neither weekend days nor holidays are working days.
    /// </summary>
    static Value Workday(ref Args a, bool intl)
    {
        // The start is read and checked before the count is read (measured: WORKDAY(-1,"a") is #NUM!).
        if (DayOf(ref a, 0) is not { } start)
            return a.Failure;
        var days = a.Number(1);
        if (a.Failed)
            return a.Failure;
        // The count is cut to the whole number below it. Where the start moved by as many days lies outside the
        // calendar, there is no day to find before anything else is read (measured: WORKDAY(45000,-0.5) is the working
        // day before, WORKDAY(45000,2913466,"abc") is #NUM!, WORKDAY(45000,2913465,"abc") #VALUE!).
        var date1904 = a.E.Calc.Date1904;
        var last = LastSerial(date1904);
        var count = Math.Floor(days);
        if (!(start + count >= 0 && start + count <= last))
        {
            FailAt(ref a, CellError.Number, 1);
            return a.Failure;
        }
        // Nothing to count: the start as it is, whatever the weekend and the holidays (measured: WORKDAY(45000,0,1/0)
        // is 45000, so is WORKDAY.INTL(45000,0,"1111111"), and WORKDAY(45004,0) is the Sunday 45004).
        if (count == 0)
            return start;
        // A single holiday, written or in one cell, is read next; then a weekend by mask, then a weekend by number, and
        // only then holidays in a range or an array, and whether the single one is a day of the calendar (measured:
        // WORKDAY.INTL(45000,1,"abc",1/0) is #DIV/0!, WORKDAY.INTL(45000,1,99,"abc") #VALUE!, but
        // WORKDAY.INTL(45000,1,"1111111",-1) #VALUE! and WORKDAY.INTL(45000,1,99,{1,#N/A}) #NUM!).
        var at = intl ? 3 : 2;
        var given = a.Count > at ? a[at] : Value.Missing;
        var several = given.Kind == Kind.Array || given.Kind == Kind.Reference && !given.Reference.IsSingleCell;
        var single = several ? Value.Missing : given.Kind == Kind.Reference ? a.E.One(given) : given;
        if (!HolidayNumber(a.E, single, out var one, out var failure))
        {
            FailAt(ref a, failure, at);
            return a.Failure;
        }
        var weekend = SaturdaySunday;
        var asked = intl && a.Has(2) ? a.E.One(a[2]) : Value.Missing;
        if (asked.Kind == Kind.Text)
        {
            // No working day at all is no weekend here (measured: WORKDAY.INTL(45000,5,"1111111") is #VALUE!).
            weekend = WeekendByMask(asked.Text);
            if (weekend is < 0 or 127)
            {
                FailAt(ref a, CellError.Value, 2);
                return a.Failure;
            }
        }
        else if (asked.Kind != Kind.Missing)
        {
            // A number cut to a whole one, a logical value as 1 or 0; an error given is #NUM! here (measured:
            // WORKDAY.INTL(45000,5,1/0) is #NUM!, WORKDAY.INTL(45000,5,TRUE) the weekend 1).
            weekend = asked.Kind is Kind.Number or Kind.Logical or Kind.Empty ? WeekendByNumber(asked.Number) : -1;
            if (weekend < 0)
            {
                FailAt(ref a, CellError.Number, 2);
                return a.Failure;
            }
        }
        var holidays = new List<int>();
        if (several ? !Holidays(a.E, given, last, holidays, out failure) : !Holiday(one, last, holidays, out failure))
        {
            FailAt(ref a, failure, at);
            return a.Failure;
        }
        // The holidays on working days beyond the start, the nearest first: each one passed makes one working day more to go.
        var forward = count > 0;
        var ahead = new List<int>();
        foreach (var holiday in holidays)
        {
            if ((forward ? holiday > start : holiday < start) && !IsWeekend(holiday, weekend, date1904))
                ahead.Add(holiday);
        }
        ahead.Sort();
        if (!forward)
            ahead.Reverse();
        var perWeek = WorkingDaysPerWeek(weekend);
        long day = start;
        var left = (long)count;
        var next = 0;
        while (true)
        {
            day = Step(day, left, weekend, perWeek, date1904);
            var passed = 0;
            for (; next < ahead.Count && (forward ? ahead[next] <= day : ahead[next] >= day); next++)
            {
                if (next == 0 || ahead[next] != ahead[next - 1])
                    passed++;
            }
            if (passed == 0)
                break;
            left = forward ? passed : -passed;
        }
        return day >= 0 && day <= last ? (double)day : a.Fail(CellError.Number);
    }

    /// <summary>
    /// NETWORKDAYS and NETWORKDAYS.INTL: the working days from the start to the end, both counted, below zero where the
    /// end comes first.
    /// </summary>
    static Value NetWorkdays(ref Args a, bool intl)
    {
        // The weekend is read before anything else, and an error given for it is #VALUE! (measured:
        // NETWORKDAYS.INTL("a",1,99) is #NUM!, NETWORKDAYS.INTL(-1,1,"abc") #VALUE!, NETWORKDAYS.INTL(1/0,1,99) #NUM!,
        // NETWORKDAYS.INTL(1,2,1/0) #VALUE!). A mask of seven weekend days is one: there is no working day.
        var weekend = SaturdaySunday;
        if (intl && a.Has(2))
        {
            var asked = a.E.One(a[2]);
            weekend = asked.Kind switch
            {
                Kind.Text => WeekendByMask(asked.Text),
                Kind.Number or Kind.Logical or Kind.Empty => WeekendByNumber(asked.Number),
                _ => -1,
            };
            if (weekend < 0)
            {
                FailAt(ref a, asked.Kind is Kind.Number or Kind.Logical or Kind.Empty ? CellError.Number : CellError.Value, -1);
                return a.Failure;
            }
        }
        // Then the start and the end, each read and checked (measured: NETWORKDAYS(-1,"a") is #NUM!), then the holidays.
        if (DayOf(ref a, 0) is not { } start || DayOf(ref a, 1) is not { } end)
            return a.Failure;
        var date1904 = a.E.Calc.Date1904;
        var at = intl ? 3 : 2;
        var given = a.Count > at ? a[at] : Value.Missing;
        var holidays = new List<int>();
        if (!Holidays(a.E, given, LastSerial(date1904), holidays, out var failure))
        {
            FailAt(ref a, failure, at);
            return a.Failure;
        }
        var (first, last) = start <= end ? (start, end) : (end, start);
        long days = last - first + 1;
        var count = days / 7 * WorkingDaysPerWeek(weekend);
        for (var day = first + days / 7 * 7; day <= last; day++)
        {
            if (!IsWeekend(day, weekend, date1904))
                count++;
        }
        // A holiday on a working day between the two is none. Measured: NETWORKDAYS.INTL asks a holiday given as a
        // single value, not in a range or an array, whether it falls on Monday to Friday, whatever the weekend is
        // (NETWORKDAYS.INTL(45000,45020,11,45003) is 18, the Saturday not counted off; with {45003} or a cell it is 17;
        // NETWORKDAYS.INTL(45000,45020,"1111111",45001) is -1).
        var holidayWeekend = given.Kind is Kind.Reference or Kind.Array ? weekend : SaturdaySunday;
        holidays.Sort();
        for (var i = 0; i < holidays.Count; i++)
        {
            var holiday = holidays[i];
            if ((i == 0 || holiday != holidays[i - 1]) && holiday >= first && holiday <= last && !IsWeekend(holiday, holidayWeekend, date1904))
                count--;
        }
        return (double)(start <= end ? count : -count);
    }

    /// <summary>
    /// The holidays WORKDAY and NETWORKDAYS are given, as whole days, read in the order they are written: false with
    /// the failure of the first that is none. An error is that error, a logical value, an empty text and a text that
    /// reads as no number are #VALUE!, a day outside the calendar is #NUM! (measured: holidays {-1,"abc"} are #NUM!,
    /// {"abc",#N/A} #VALUE!); a text in a cell reads as a number too, empty cells are passed over.
    /// </summary>
    static bool Holidays(Evaluator e, in Value given, int last, List<int> into, out Value failure)
    {
        failure = default;
        switch (given.Kind)
        {
            case Kind.Missing:
            case Kind.Empty:
                return true;
            case Kind.Reference:
                {
                    // Several rectangles are no list of days (measured: (C1,C3) is #VALUE!).
                    if (!given.Reference.IsSimple)
                    {
                        failure = Value.BadValue;
                        return false;
                    }
                    var walk = new HolidayWalk { E = e, Last = last, Into = into };
                    e.Scan(given.Reference, ref walk, static (ref HolidayWalk w, in Value cell) =>
                        Holiday(w.E, cell, w.Last, w.Into, out w.Failure));
                    failure = walk.Failure;
                    return failure.Kind != Kind.Error;
                }
            case Kind.Array:
                {
                    var array = given.Array;
                    foreach (ref readonly var item in array.Held)
                    {
                        if (!(item.IsReference ? Holidays(e, item, last, into, out failure) : Holiday(e, item, last, into, out failure)))
                            return false;
                    }
                    return array.IsDense || Holiday(e, array.Rest, last, into, out failure);
                }
            default:
                return Holiday(e, given, last, into, out failure);
        }
    }

    struct HolidayWalk
    {
        public Evaluator E;
        public int Last;
        public List<int> Into;
        public Value Failure;
    }

    /// <summary>One holiday (see <see cref="Holidays"/>); an empty value is none.</summary>
    static bool Holiday(Evaluator e, in Value value, int last, List<int> into, out Value failure) =>
        HolidayNumber(e, value, out var number, out failure) && Holiday(number, last, into, out failure);

    /// <summary>A holiday read as a number, not yet checked against the calendar; null for an empty value or none given.</summary>
    static bool HolidayNumber(Evaluator e, in Value value, out double? number, out Value failure)
    {
        (number, failure) = (null, default);
        switch (value.Kind)
        {
            case Kind.Empty:
            case Kind.Missing:
                return true;
            case Kind.Number:
                number = value.Number;
                return true;
            case Kind.Text:
                if (!e.ToNumber(value, out var read, out failure))
                    return false;
                number = read;
                return true;
            case Kind.Error:
                failure = value;
                return false;
            default:
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>A holiday read as a number taken as a day of the calendar (a time of day cut off), #NUM! where it is none.</summary>
    static bool Holiday(double? number, int last, List<int> into, out Value failure)
    {
        failure = default;
        if (number is not { } day)
            return true;
        if (!(day >= 0 && day < last + 1))
        {
            failure = Value.BadNumber;
            return false;
        }
        into.Add((int)Math.Floor(day));
        return true;
    }

    /// <summary>
    /// The weekend a mask of seven digits names, Monday first, 1 for a day of the weekend; -1 for a text that is none
    /// (measured: "1" is none, nor is " 000001" or "0000O11").
    /// </summary>
    static int WeekendByMask(string mask)
    {
        if (mask.Length != 7)
            return -1;
        var weekend = 0;
        for (var i = 0; i < 7; i++)
        {
            if (mask[i] is not ('0' or '1'))
                return -1;
            if (mask[i] == '1')
                weekend |= 1 << (i + 1) % 7;
        }
        return weekend;
    }

    /// <summary>
    /// The weekend a number names: 1 to 7 two days (Saturday and Sunday, Sunday and Monday, and so on to Friday and
    /// Saturday), 11 to 17 one day (Sunday to Saturday); the fraction is cut off (measured: 1.9999999 is 1, 10.9999999
    /// is none); -1 for a number that is none.
    /// </summary>
    static int WeekendByNumber(double number)
    {
        var code = Math.Truncate(number);
        if (code is >= 1 and <= 7)
            return 1 << ((int)code + 5) % 7 | 1 << ((int)code + 6) % 7;
        if (code is >= 11 and <= 17)
            return 1 << ((int)code - 11);
        return -1;
    }

    static int WorkingDaysPerWeek(int weekend)
    {
        var days = 7;
        for (var bits = weekend; bits != 0; bits &= bits - 1)
            days--;
        return days;
    }

    /// <summary>Whether a day falls on the weekend; the weekday is the one Excel names (day 1 is a Sunday), also for days outside the calendar.</summary>
    static bool IsWeekend(long day, int weekend, bool date1904) =>
        (weekend >> (int)(((day + (date1904 ? 5 : 6)) % 7 + 7) % 7) & 1) != 0;

    /// <summary>The working day so many working days after a day, or before it for a count below zero, holidays aside; whole weeks at once.</summary>
    static long Step(long day, long count, int weekend, int perWeek, bool date1904)
    {
        var direction = count > 0 ? 1 : -1;
        var left = Math.Abs(count);
        var weeks = (left - 1) / perWeek;
        day += direction * weeks * 7;
        left -= weeks * perWeek;
        while (left > 0)
        {
            day += direction;
            if (!IsWeekend(day, weekend, date1904))
                left--;
        }
        return day;
    }

    /// <summary>DATEDIF of two days in order by a unit written in capitals; null for a unit that is none.</summary>
    static double? DateDifference(int start, int end, string unit, bool date1904)
    {
        var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
        var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
        // The months and days past the whole years: a month is whole where the end's day is not before the start's.
        var months = ((m2 - m1 - (d2 < d1 ? 1 : 0)) % 12 + 12) % 12;
        // The days past the whole months, counted from the start's day in the month before the end's: that month's days
        // less the start's day, and on to the end (measured: below zero where that month is the shorter, DATEDIF of
        // 31 January and 1 March 2023 by MD is -2).
        var (y, m) = m2 == 1 ? (y2 - 1, 12) : (y2, m2 - 1);
        var days = d2 >= d1 ? d2 - d1 : DateSerial.DaysInMonth(y, m, date1904) - d1 + d2;
        switch (unit)
        {
            case "D":
                return end - start;
            case "Y":
                return y2 - y1 - (m2 < m1 || m2 == m1 && d2 < d1 ? 1 : 0);
            case "M":
                return (y2 - y1) * 12 + m2 - m1 - (d2 < d1 ? 1 : 0);
            case "YM":
                return months;
            case "MD":
                return days;
            case "YD":
                // The whole months from the start's month on, by the start's calendar, and the days past them (measured:
                // from 15 January 2023 to 1 March 2024 are 46 days, February counted with the end's 29 through the days;
                // from 1 January 2023 to 1 March 2024 are 59, February with the start's 28). A February in the year after
                // the start's has 29 days in every fourth year, in 2100 too (measured: from 1 December 2099 to 1 March
                // 2100 are 91 days, from 1 January 2100 to 1 March 2100 are 59).
                for ((y, m) = (y1, m1); months > 0; months--)
                {
                    days += m == 2 && y != y1 ? (y % 4 == 0 ? 29 : 28) : DateSerial.DaysInMonth(y, m, date1904);
                    (y, m) = m == 12 ? (y + 1, 1) : (y, m + 1);
                }
                return days;
            default:
                return null;
        }
    }

    /// <summary>YEARFRAC of two days, by a basis from 0 to 4.</summary>
    static Value YearFraction(int start, int end, int basis, bool date1904)
    {
        if (start > end)
            (start, end) = (end, start);
        switch (basis)
        {
            case 2:
                return Arithmetic.Divide(end - start, 360);
            case 3:
                return Arithmetic.Divide(end - start, 365);
            case 0:
            case 4:
                {
                    var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
                    var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
                    if (basis == 4)
                    {
                        d1 = Math.Min(d1, 30);
                        d2 = Math.Min(d2, 30);
                    }
                    else
                    {
                        // The American method as YEARFRAC has it, unlike DAYS360's: an end on the 31st stays where the
                        // start became the 30th only as the last of February, both days are the 30th where both are the
                        // last of February, and the last of February is the calendar's (measured: YEARFRAC(59,61) is
                        // 1/360, 28 February 1900 being the last; YEARFRAC of 28 February 2022 and 31 December 2022 is 301/360).
                        var (last1, last2) = (m1 == 2 && d1 == LastOfFebruary(y1), m2 == 2 && d2 == LastOfFebruary(y2));
                        if (d1 == 31 && d2 == 31)
                            (d1, d2) = (30, 30);
                        else if (d1 == 31)
                            d1 = 30;
                        else if (d1 == 30 && d2 == 31)
                            d2 = 30;
                        else if (last1 && last2)
                            (d1, d2) = (30, 30);
                        else if (last1)
                            d1 = 30;
                    }
                    return Arithmetic.Divide((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1), 360);
                }
            default:
                {
                    if (start == end)
                        return Value.Zero;
                    var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
                    var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
                    double days = end - start;
                    if (y1 == y2 || y2 == y1 + 1 && (m1 > m2 || m1 == m2 && d1 >= d2))
                    {
                        double length;
                        if (y1 == y2)
                            length = DateSerial.IsLeapYear(y1) ? 366 : 365;
                        else
                            length = LeapDayBetween(y1, m1, d1, y2, m2, d2) ? 366 : 365;
                        return Arithmetic.Divide(days, length);
                    }
                    // Over more than a year: the average length of the years the two days are in, by the calendar
                    // (measured: 1900 has 365 days here, though its days are counted with a 29 February).
                    var years = y2 - y1 + 1;
                    long total = 0;
                    for (var y = y1; y <= y2; y++)
                        total += DateSerial.IsLeapYear(y) ? 366 : 365;
                    return Arithmetic.Divide(days, Arithmetic.Divide(total, years));
                }
        }
    }

    static int LastOfFebruary(int year) => DateSerial.IsLeapYear(year) ? 29 : 28;

    /// <summary>Whether a 29 February lies between two dates less than a year apart, the two days themselves included.</summary>
    static bool LeapDayBetween(int y1, int m1, int d1, int y2, int m2, int d2)
    {
        if (DateSerial.IsLeapYear(y1) && (m1 < 2 || m1 == 2 && d1 <= 29))
            return true;
        return DateSerial.IsLeapYear(y2) && (m2 > 2 || m2 == 2 && d2 == 29);
    }

    /// <summary>
    /// A number as the day DAY, MONTH and YEAR read in it: to the second, half a second ahead, so 1.9999999 is day 2;
    /// null where that is no day of the calendar.
    /// </summary>
    static int? DayToSecond(double number, bool date1904)
    {
        var last = LastSerial(date1904) + 1L;
        if (!(number >= 0 && number < last))
            return null;
        var seconds = DateSerial.ToSeconds(number);
        return seconds >= last * 86400 ? null : (int)(seconds / 86400);
    }

    /// <summary>
    /// An argument as the number of a day: the time of day is cut off, not rounded (measured with WEEKNUM, ISOWEEKNUM,
    /// WORKDAY, DATEDIF: 45003.99999999999 is day 45003). Null with the arguments failed at the argument's own place
    /// where it names no day, so that a later argument's error comes after it (WEEKNUM(-1,1/0) is #NUM!).
    /// </summary>
    static int? DayOf(ref Args a, int index)
    {
        var number = a.Number(index);
        if (a.Failed)
            return null;
        if (!(number >= 0 && number < LastSerial(a.E.Calc.Date1904) + 1))
        {
            FailAt(ref a, CellError.Number, index);
            return null;
        }
        return (int)Math.Floor(number);
    }

    /// <summary>The number of the last day there is, 31 December 9999, counted from the workbook's first day.</summary>
    static int LastSerial(bool date1904) => DateSerial.LastDay - (date1904 ? DateSerial.Shift1904 : 0);

    /// <summary>Makes the result an error found at an argument's place: an error of an argument written before it still comes first, one written after it does not.</summary>
    static void FailAt(ref Args a, CellError error, int index) => FailAt(ref a, Value.Fail(error), index);

    static void FailAt(ref Args a, in Value failure, int index)
    {
        if (!a.Failed || index < a.FailedAt)
            (a.Failed, a.Failure, a.FailedAt) = (true, failure, index);
    }

    /// <summary>The number of 1 January of a year, also of the year before the workbook's first day (then below zero).</summary>
    static int FirstOfYear(int year, bool date1904)
    {
        if (DateSerial.FromDate(year, 1, 1, date1904) is { } serial)
            return serial;
        // The year before the first: 1899 or 1903, a year of 365 days.
        return (DateSerial.FromDate(year + 1, 1, 1, date1904) ?? 0) - 365;
    }

    static int FloorDivide(int a, int b) => a >= 0 ? a / b : -((-a + b - 1) / b);

    /// <summary>
    /// The week of ISO 8601: weeks begin on Monday, and the first of a year is the one with its first Thursday. The
    /// weekday is the one Excel names (measured: ISOWEEKNUM(1) is 52, day 1 being a Sunday to Excel, ISOWEEKNUM(2) is 1).
    /// </summary>
    static Value IsoWeek(int day, bool date1904)
    {
        // Monday 1 to Sunday 7; the week belongs to the year its Thursday is in.
        var weekday = (DateSerial.DayOfWeek(day, date1904) + 6) % 7 + 1;
        var thursday = day - weekday + 4;
        var first = date1904 ? -1 : 1;
        var year = thursday >= first ? DateSerial.ToDate(thursday, date1904).Year : date1904 ? 1903 : 1899;
        return (double)((thursday - FirstOfYear(year, date1904)) / 7 + 1);
    }
}

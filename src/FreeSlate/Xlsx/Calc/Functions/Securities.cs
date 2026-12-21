namespace FreeSlate.Xlsx.Calc;

// Bonds and bills: prices, yields, accrued interest, coupon dates.
static partial class Functions
{
    static void RegisterSecurities()
    {
        RegisterCoupons();
        RegisterDiscounts();
        RegisterBonds();
    }

    // The coupon dates and the days around a settlement. The four arguments are read and checked one after the other,
    // the maturity together with whether it comes after the settlement (measured: COUPDAYS(-1,"a",2,0) is #NUM!,
    // COUPDAYS(46000,45000,"a",0) #NUM!, COUPDAYS(45000,46000,9,"a") #NUM!, COUPDAYS(45000,46000,"a",9) #VALUE!).
    static void RegisterCoupons()
    {
        Set("COUPPCD", static (ref Args a) => CouponArguments(ref a, out var bond) ? (double)bond.Previous : a.Failure);
        Set("COUPNCD", static (ref Args a) => CouponArguments(ref a, out var bond) ? (double)bond.Next : a.Failure);
        Set("COUPNUM", static (ref Args a) =>
        {
            if (!CouponArguments(ref a, out var bond))
                return a.Failure;
            // A coupon date before the first day has no number: the count is #NUM! (measured: COUPNUM(1,400,2,0)), the
            // other coupon functions go on from day 0.
            return bond.Early ? Value.BadNumber : (double)bond.Count;
        });
        Set("COUPDAYBS", static (ref Args a) => CouponArguments(ref a, out var bond) ? CouponDaysBefore(bond) : a.Failure);
        Set("COUPDAYSNC", static (ref Args a) => CouponArguments(ref a, out var bond) ? CouponDaysAfter(bond) : a.Failure);
        Set("COUPDAYS", static (ref Args a) => CouponArguments(ref a, out var bond) ? CouponDays(bond) : a.Failure);
    }

    // The securities that are bought at a discount or pay their interest at maturity, and the treasury bills.
    static void RegisterDiscounts()
    {
        // Measured for all five: the basis is read and checked first (DISC("a",46000,97,100,9) is #NUM!,
        // DISC(-1,46000,97,100,"a") #VALUE!), then the settlement and the maturity each as it is read; the two numbers
        // are read before anything about them is checked, the order of the dates included (DISC(46000,45000,"a",100,0)
        // is #VALUE!). The days and the year are YEARFRAC's, and the last digits come out of these orders of operations.
        Set("DISC", static (ref Args a) =>
        {
            if (!DiscountArguments(ref a, out var settlement, out var maturity, out var price, out var redemption, out var basis))
                return a.Failure;
            (BondNumber days, BondNumber year) = BondYear(settlement, maturity, basis, a.E.Calc.Date1904);
            return (1 - price / (BondNumber)redemption) * (year / days);
        });
        Set("INTRATE", static (ref Args a) =>
        {
            if (!DiscountArguments(ref a, out var settlement, out var maturity, out var investment, out var redemption, out var basis))
                return a.Failure;
            (BondNumber days, BondNumber year) = BondYear(settlement, maturity, basis, a.E.Calc.Date1904);
            return (redemption - (BondNumber)investment) / investment * (year / days);
        });
        Set("YIELDDISC", static (ref Args a) =>
        {
            if (!DiscountArguments(ref a, out var settlement, out var maturity, out var price, out var redemption, out var basis))
                return a.Failure;
            (BondNumber days, BondNumber year) = BondYear(settlement, maturity, basis, a.E.Calc.Date1904);
            return (redemption - (BondNumber)price) / price * (year / days);
        });
        Set("PRICEDISC", static (ref Args a) =>
        {
            if (!DiscountArguments(ref a, out var settlement, out var maturity, out var discount, out var redemption, out var basis))
                return a.Failure;
            (BondNumber days, BondNumber year) = BondYear(settlement, maturity, basis, a.E.Calc.Date1904);
            return redemption - (BondNumber)discount * redemption * days / year;
        });
        Set("RECEIVED", static (ref Args a) =>
        {
            if (!DiscountArguments(ref a, out var settlement, out var maturity, out var investment, out var discount, out var basis))
                return a.Failure;
            (BondNumber days, BondNumber year) = BondYear(settlement, maturity, basis, a.E.Calc.Date1904);
            var part = 1 - (BondNumber)discount * days / year;
            // Nothing is received where the discount eats up the investment (measured: RECEIVED(0,46000,97,0.05,0) is #NUM!).
            return part <= 0 ? Value.BadNumber : investment / part;
        });
        Set("ACCRINTM", static (ref Args a) =>
        {
            // Measured: the two dates are each checked as they are read, the rest only after the basis is read
            // (ACCRINTM("a",45000,0.05,1000,9) is #VALUE!, ACCRINTM(44000,45000,-1,1000,"a") #VALUE!); a par left
            // empty is 1000, and interest on the day of issue is 0 (ACCRINTM(44000,44000,…) is 0).
            if (!BondDate(ref a, 0, out var issue) || !BondDate(ref a, 1, out var settlement))
                return a.Failure;
            var rate = a.Number(2);
            var par = a.Has(3) ? a.Number(3) : 1000;
            var raw = a.Number(4, 0);
            if (a.Failed)
                return a.Failure;
            if (issue > settlement || rate <= 0 || par <= 0 || !BasisOf(raw, out var basis))
                return a.Fail(CellError.Number);
            (BondNumber days, BondNumber year) = BondYear(issue, settlement, basis, a.E.Calc.Date1904);
            return (BondNumber)par * rate * (days / year);
        });
        Set("PRICEMAT", static (ref Args a) =>
        {
            if (!MaturityArguments(ref a, out var settlement, out var maturity, out var issue, out var rate, out var yield, out var basis))
                return a.Failure;
            if (rate < 0 || yield < 0)
                return a.Fail(CellError.Number);
            (BondNumber toMaturity, BondNumber toSettlement, BondNumber fromSettlement, BondNumber year) = MaturityYears(issue, settlement, maturity, basis, a.E.Calc.Date1904);
            return (100 + toMaturity / year * rate * 100) / (1 + fromSettlement / year * yield) - toSettlement / year * rate * 100;
        });
        Set("YIELDMAT", static (ref Args a) =>
        {
            if (!MaturityArguments(ref a, out var settlement, out var maturity, out var issue, out var rate, out var price, out var basis))
                return a.Failure;
            if (rate < 0 || price <= 0)
                return a.Fail(CellError.Number);
            (BondNumber toMaturity, BondNumber toSettlement, BondNumber fromSettlement, BondNumber year) = MaturityYears(issue, settlement, maturity, basis, a.E.Calc.Date1904);
            var paid = (BondNumber)price / 100 + toSettlement / year * rate;
            return (1 + toMaturity / year * rate - paid) / paid * (year / fromSettlement);
        });
        Set("TBILLPRICE", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var discount))
                return a.Failure;
            if (discount <= 0)
                return a.Fail(CellError.Number);
            var price = 100 * (1 - (BondNumber)discount * days / 360);
            return price <= 0 ? Value.BadNumber : price;
        });
        Set("TBILLYIELD", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var price))
                return a.Failure;
            if (price <= 0)
                return a.Fail(CellError.Number);
            return (100 - (BondNumber)price) / price * (360 / (BondNumber)days);
        });
        Set("TBILLEQ", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var discount))
                return a.Failure;
            if (discount <= 0)
                return a.Fail(CellError.Number);
            BondNumber price = 100 - 100 * (BondNumber)discount * days / 360;
            if (price <= 0)
                return Value.BadNumber;
            if (days <= 182)
                return 365 * (BondNumber)discount / (360 - discount * (BondNumber)days);
            // Beyond half a year the yield of a bond with one coupon after half a year that has the bill's price (the
            // Treasury's formula for the coupon-equivalent yield), the root of a quadratic. Measured: the price is
            // taken in this order and a bill of 366 days runs one year (TBILLEQ(45000,45366,0.05) is
            // 0.05285727770682813).
            BondNumber part = days / (BondNumber)(days > 365 ? days : 365);
            var b = 2 * part - 1;
            var root = BondRoot(part * part - b * (1 - 1 / (price / 100)));
            return (-2 * part + 2 * root) / b;
        });
    }

    // Bonds that pay coupons: accrued interest, prices, yields and durations.
    static void RegisterBonds()
    {
        Set("ACCRINT", static (ref Args a) =>
        {
            // Measured: the three dates are each checked as they are read; then the rate, the par, the frequency and
            // the method are read, the frequency checked, the basis read, and only then the rest is checked
            // (ACCRINT(44000,44100,44500,-0.05,"a",2,0,1) is #VALUE!, ACCRINT(44000,44100,44500,0.05,1000,3,0,"a")
            // #VALUE!, ACCRINT(44000,44100,44500,0.05,1000,3,"a",1) #NUM!, ACCRINT(44000,44100,43000,0.05,1000,2,0,"a")
            // #VALUE!). The method is a logical value: a number is TRUE but for 0, a text is #VALUE! (also "1"), left
            // out or empty between commas it is TRUE, an empty cell FALSE. A par left empty is 1000.
            if (!BondDate(ref a, 0, out var issue) || !BondDate(ref a, 1, out var first) || !BondDate(ref a, 2, out var settlement))
                return a.Failure;
            var rate = a.Number(3);
            var par = a.Has(4) ? a.Number(4) : 1000;
            var frequency = a.Number(5);
            if (a.Failed)
                return a.Failure;
            var fromIssue = true;
            if (a.Has(7))
            {
                if (a.E.One(a[7]).Kind == Kind.Text)
                {
                    BondFail(ref a, Value.BadValue, 7);
                    return a.Failure;
                }
                fromIssue = a.Number(7) != 0;
                if (a.Failed)
                    return a.Failure;
            }
            if (!FrequencyOf(frequency, out var times))
            {
                BondFail(ref a, 5);
                return a.Failure;
            }
            var raw = a.Number(6, 0);
            if (a.Failed)
                return a.Failure;
            if (rate <= 0 || par <= 0 || !BasisOf(raw, out var basis) || issue >= settlement)
                return a.Fail(CellError.Number);
            var periods = AccruedPeriods(issue, first, settlement, times, basis, fromIssue, a.E.Calc.Date1904);
            if (double.IsNaN(periods))
                return a.Fail(CellError.Number);
            return (BondNumber)par * rate / times * periods;
        });
    }

    // ---- Arithmetic -------------------------------------------------------------------------------------------------

    /// <summary>
    /// A number of these functions, calculated with the four operations as Excel's operators do them (Arithmetic):
    /// each result in 64 binary digits, then stored in 53. Measured: the last digits of DISC, INTRATE, PRICEDISC,
    /// RECEIVED, YIELDDISC, PRICEMAT, YIELDMAT and the bills come out so in every case asked (plain doubles miss one
    /// in a few thousand: INTRATE(31,45352,97,100,0) is 0.0002492449378468514, not ...515).
    /// </summary>
    readonly struct BondNumber(double value)
    {
        readonly double value = value;

        public static implicit operator BondNumber(double value) => new(value);
        public static implicit operator double(BondNumber number) => number.value;
        public static implicit operator Value(BondNumber number) => Value.Of(number.value);
        public static BondNumber operator +(BondNumber a, BondNumber b) => new(Arithmetic.Add(a.value, b.value));
        public static BondNumber operator -(BondNumber a, BondNumber b) => new(Arithmetic.Subtract(a.value, b.value));
        public static BondNumber operator *(BondNumber a, BondNumber b) => new(Arithmetic.Multiply(a.value, b.value));
        public static BondNumber operator /(BondNumber a, BondNumber b) => new(Arithmetic.Divide(a.value, b.value));
        public static BondNumber operator -(BondNumber a) => new(-a.value);
    }

    /// <summary>
    /// A square root rounded as the operations are: in 64 binary digits, then in 53, so that a root lying very near
    /// the middle between two numbers goes to the even one (measured with TBILLEQ, one root in a thousand).
    /// </summary>
    static double BondRoot(double number)
    {
        var root = Math.Sqrt(number);
        if (!double.IsFinite(root) || root < 1E-290)
            return root;
        // What the root lacks of the true one: the rest of the number, exactly, over twice the root.
        var rest = Math.FusedMultiplyAdd(-root, root, number) / (2 * root);
        if (rest == 0)
            return root;
        var next = rest > 0 ? Math.BitIncrement(root) : Math.BitDecrement(root);
        var half = Math.Abs(next - root) * 0.5;
        if (Math.Abs(rest) < half - half * (1.0 / 2048))
            return root;
        return (BitConverter.DoubleToInt64Bits(root) & 1) == 0 ? root : next;
    }

    // ---- Reading the arguments ------------------------------------------------------------------------------------

    /// <summary>
    /// An argument as a day of a security: what is behind the decimal point is cut off; a number below zero or beyond
    /// 31 December 9999 is #NUM! at the argument's place (measured: 45000.9999999 is 45000, 2958465.5 is a day, 2958466 and
    /// -0.0000001 are not).
    /// </summary>
    static bool BondDate(ref Args a, int index, out int day)
    {
        day = 0;
        var number = a.Number(index);
        if (a.Failed)
            return false;
        if (!(number >= 0 && number < BondLastDay(a.E.Calc.Date1904) + 1.0))
        {
            BondFail(ref a, index);
            return false;
        }
        day = (int)number;
        return true;
    }

    /// <summary>The basis as it is read: a number from 0 to below 5, cut to a whole one (measured: -0.0000001 and 5 are #NUM!, 4.99999999999 is 4).</summary>
    static bool BasisOf(double number, out int basis)
    {
        basis = number >= 0 && number < 5 ? (int)number : -1;
        return basis >= 0;
    }

    /// <summary>The frequency as it is read: cut to a whole number, which must be 1, 2 or 4 (measured: 1.99999999999 is 1, 4.9999999 is 4).</summary>
    static bool FrequencyOf(double number, out int frequency)
    {
        frequency = number >= 1 && number < 5 ? (int)number : 0;
        return frequency is 1 or 2 or 4;
    }

    /// <summary>
    /// A basis read and checked before all other arguments: its failure comes before any of theirs, a text that is no
    /// number too (measured: DISC(-1,46000,97,100,"a") is #VALUE!).
    /// </summary>
    static bool BasisFirst(ref Args a, int index, out int basis)
    {
        basis = 0;
        var number = a.Number(index, 0);
        if (a.Failed)
        {
            BondFail(ref a, a.Failure, -1);
            return false;
        }
        if (!BasisOf(number, out basis))
        {
            BondFail(ref a, -1);
            return false;
        }
        return true;
    }

    /// <summary>The failure of an argument found where Excel finds it: one written before it still comes first, one written after it does not.</summary>
    static void BondFail(ref Args a, int index) => BondFail(ref a, Value.Fail(CellError.Number), index);

    static void BondFail(ref Args a, in Value failure, int index)
    {
        if (!a.Failed || index < a.FailedAt)
            (a.Failed, a.Failure, a.FailedAt) = (true, failure, index);
    }

    /// <summary>The settlement, maturity, frequency and basis of the coupon functions, and the coupon dates around the settlement.</summary>
    static bool CouponArguments(ref Args a, out Coupons bond)
    {
        bond = default;
        if (!BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity))
            return false;
        if (settlement >= maturity)
        {
            BondFail(ref a, 1);
            return false;
        }
        var frequency = a.Number(2);
        if (a.Failed)
            return false;
        if (!FrequencyOf(frequency, out var times))
        {
            BondFail(ref a, 2);
            return false;
        }
        var raw = a.Number(3, 0);
        if (a.Failed)
            return false;
        if (!BasisOf(raw, out var basis))
        {
            BondFail(ref a, 3);
            return false;
        }
        bond = new Coupons(settlement, maturity, times, basis, a.E.Calc.Date1904);
        return true;
    }

    /// <summary>The arguments of DISC, INTRATE, PRICEDISC, RECEIVED and YIELDDISC: two dates, two positive numbers, a basis.</summary>
    static bool DiscountArguments(ref Args a, out int settlement, out int maturity, out double first, out double second, out int basis)
    {
        (settlement, maturity, first, second) = (0, 0, 0, 0);
        if (!BasisFirst(ref a, 4, out basis) || !BondDate(ref a, 0, out settlement) || !BondDate(ref a, 1, out maturity))
            return false;
        first = a.Number(2);
        second = a.Number(3);
        if (a.Failed)
            return false;
        if (settlement >= maturity || first <= 0 || second <= 0)
        {
            a.Fail(CellError.Number);
            return false;
        }
        return true;
    }

    /// <summary>
    /// The arguments of PRICEMAT and YIELDMAT: the basis first, then the settlement, the maturity and the issue each
    /// checked as it is read, then the rate and the yield or price (measured: PRICEMAT(45000,46000,-1,"a",0.06,0) is
    /// #NUM!, PRICEMAT(45000,46000,44000,-1,"a",0) #VALUE!, PRICEMAT(46000,45000,44000,0.05,"a",0) #VALUE!). A security
    /// settled on its day of issue is #NUM! too (measured: PRICEMAT(45000,46000,45000,0.05,0.06,0)).
    /// </summary>
    static bool MaturityArguments(ref Args a, out int settlement, out int maturity, out int issue, out double rate, out double last, out int basis)
    {
        (settlement, maturity, issue, rate, last) = (0, 0, 0, 0, 0);
        if (!BasisFirst(ref a, 5, out basis) || !BondDate(ref a, 0, out settlement) || !BondDate(ref a, 1, out maturity) || !BondDate(ref a, 2, out issue))
            return false;
        rate = a.Number(3);
        last = a.Number(4);
        if (a.Failed)
            return false;
        if (settlement >= maturity || issue >= settlement)
        {
            a.Fail(CellError.Number);
            return false;
        }
        return true;
    }

    /// <summary>
    /// The days from issue to maturity and to settlement, from settlement to maturity, and the year they are counted
    /// in. Measured: the year is the one of issue to settlement for all three (actual days), and the days from
    /// settlement to maturity are those from issue to maturity less those from issue to settlement (30/360).
    /// </summary>
    static (double ToMaturity, double ToSettlement, double FromSettlement, double Year) MaturityYears(int issue, int settlement, int maturity, int basis, bool date1904)
    {
        var (toMaturity, _) = BondYear(issue, maturity, basis, date1904);
        var (toSettlement, year) = BondYear(issue, settlement, basis, date1904);
        return (toMaturity, toSettlement, toMaturity - toSettlement, year);
    }

    /// <summary>
    /// The days of a treasury bill and its third argument: the dates each checked as they are read, the rest after
    /// the third is read (measured: TBILLPRICE(-1,45200,"a") is #NUM!, TBILLPRICE(45200,45000,"a") #VALUE!). A bill
    /// matures within a year: at the latest on the same day of the next year, a 29 February going on to 1 March
    /// (measured: from 29 February 2024, 366 days are allowed, from 1 March 2024 365).
    /// </summary>
    static bool BillArguments(ref Args a, out double days, out double third)
    {
        (days, third) = (0, 0);
        if (!BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity))
            return false;
        third = a.Number(2);
        if (a.Failed)
            return false;
        var date1904 = a.E.Calc.Date1904;
        var (year, month, day) = DateSerial.ToDate(settlement, date1904);
        var latest = DateSerial.FromDate(year + 1, month, day, date1904) ?? BondLastDay(date1904);
        if (settlement >= maturity || maturity > latest)
        {
            a.Fail(CellError.Number);
            return false;
        }
        days = maturity - settlement;
        return true;
    }

    // ---- Days and years ---------------------------------------------------------------------------------------------

    /// <summary>The number of the last day there is, 31 December 9999, counted from the workbook's first day.</summary>
    static int BondLastDay(bool date1904) => DateSerial.LastDay - (date1904 ? DateSerial.Shift1904 : 0);

    /// <summary>
    /// The days between two dates and the length of the year they are counted in, as YEARFRAC has them (its fraction
    /// is the one by the other): 30/360 the American way (YEARFRAC's, not DAYS360's), actual days in actual years,
    /// actual days in 360 or 365, 30/360 the European way.
    /// </summary>
    static (double Days, double Year) BondYear(int start, int end, int basis, bool date1904)
    {
        switch (basis)
        {
            case 0:
                return (Days360Bond(start, end, date1904), 360);
            case 1:
                return (end - start, ActualYear(start, end, date1904));
            case 2:
                return (end - start, 360);
            case 3:
                return (end - start, 365);
            default:
                return (Days360European(start, end, date1904), 360);
        }
    }

    /// <summary>
    /// YEARFRAC's 30/360: an end on the 31st stays where the start became the 30th only as the last of February, both
    /// days are the 30th where both are the last of February, and the last of February is the calendar's.
    /// </summary>
    static int Days360Bond(int start, int end, bool date1904)
    {
        var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
        var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
        var (last1, last2) = (m1 == 2 && d1 == MonthDays(y1, 2), m2 == 2 && d2 == MonthDays(y2, 2));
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
        return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
    }

    /// <summary>30/360 the European way: every 31st is a 30th.</summary>
    static int Days360European(int start, int end, bool date1904)
    {
        var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
        var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
        return (y2 - y1) * 360 + (m2 - m1) * 30 + (Math.Min(d2, 30) - Math.Min(d1, 30));
    }

    /// <summary>30/360 with every last day of a month the 30th, at both ends.</summary>
    static int Days360MonthEnds(int start, int end, bool date1904)
    {
        var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
        var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
        if (d1 == MonthDays(y1, m1))
            d1 = 30;
        if (d2 == MonthDays(y2, m2))
            d2 = 30;
        return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
    }

    /// <summary>
    /// YEARFRAC's year of actual days: within a year 365 or 366 (366 where a 29 February lies between), over more than
    /// a year the average length of the years the two days are in.
    /// </summary>
    static double ActualYear(int start, int end, bool date1904)
    {
        var (y1, m1, d1) = DateSerial.ToDate(start, date1904);
        var (y2, m2, d2) = DateSerial.ToDate(end, date1904);
        if (y1 == y2)
            return DateSerial.IsLeapYear(y1) ? 366 : 365;
        if (y2 == y1 + 1 && (m1 > m2 || m1 == m2 && d1 >= d2))
        {
            var leap = DateSerial.IsLeapYear(y1) && (m1 < 2 || m1 == 2 && d1 <= 29) || DateSerial.IsLeapYear(y2) && (m2 > 2 || m2 == 2 && d2 == 29);
            return leap ? 366 : 365;
        }
        long total = 0;
        for (var y = y1; y <= y2; y++)
            total += DateSerial.IsLeapYear(y) ? 366 : 365;
        return Arithmetic.Divide(total, y2 - y1 + 1);
    }

    /// <summary>The days of a month by the calendar (February 1900 has 28).</summary>
    static int MonthDays(int year, int month) => month switch
    {
        2 => DateSerial.IsLeapYear(year) ? 29 : 28,
        4 or 6 or 9 or 11 => 30,
        _ => 31,
    };

    /// <summary>
    /// The number of a date, also of one before the workbook's first day (then zero or below): counted on from day 0
    /// backwards by the calendar, with Excel's 29 February 1900 from 1 March 1900 on.
    /// </summary>
    static int BondSerial(int year, int month, int day, bool date1904)
    {
        var days = CivilDays(year, month, day);
        if (date1904)
            return (int)(days - CivilDays(1904, 1, 1));
        var serial = (int)(days - CivilDays(1899, 12, 31));
        return days >= CivilDays(1900, 3, 1) ? serial + 1 : serial;
    }

    /// <summary>Days since 1 January 1970 of a date of the calendar (Howard Hinnant's days_from_civil); a day 0 is the last of the month before.</summary>
    static long CivilDays(int year, int month, int day)
    {
        long y = month <= 2 ? year - 1 : year;
        var era = (y >= 0 ? y : y - 399) / 400;
        var yearOfEra = y - era * 400;
        var dayOfYear = (153 * (month + (month > 2 ? -3 : 9)) + 2) / 5 + day - 1;
        var dayOfEra = yearOfEra * 365 + yearOfEra / 4 - yearOfEra / 100 + dayOfYear;
        return era * 146097 + dayOfEra - 719468;
    }

    // ---- Accrued interest -------------------------------------------------------------------------------------------

    /// <summary>
    /// ACCRINT's time from the issue to the settlement in coupon periods; NaN where a coupon date it needs lies
    /// outside the calendar (measured: ACCRINT(1,44100,44500,…) and ACCRINT(44000,44100,2958465,…) are #NUM!).
    /// Measured with issues, first interest dates and settlements around month ends, every frequency and basis:
    /// <list type="bullet">
    /// <item>The coupon dates go on from the first interest date period by period, each from the one before, on the
    /// last day of the month where the first interest date is a last day, else on the same day or the last of a
    /// shorter month (so the day may drift to the 28th).</item>
    /// <item>Up to the first interest date the settlement's part is counted from the coupon date before the first
    /// interest date, even where the settlement lies before that (then it is negative); after it, from the coupon
    /// date before the settlement. From there the periods go back to the one with the issue: each whole period
    /// counts one, the issue's period the days from the issue to its end over its length.</item>
    /// <item>With the method FALSE (0) the whole periods are left out and the settlement's part is counted from the
    /// coupon date before the first interest date, whatever the settlement.</item>
    /// <item>The days are those of the basis (30/360 YEARFRAC's way, actual, 30/360 European); the length of a period
    /// is 360 or 365 by the frequency, for actual days the days of the period that ends on the first interest date;
    /// but the issue's period has its own length by the basis (for 30/360 with every month end the 30th).</item>
    /// <item>Issue and settlement in the same period: the days between them over the normal length.</item>
    /// </list>
    /// The parts are added from the settlement back: its part, one for each whole period, then the issue's part.
    /// </summary>
    static double AccruedPeriods(int issue, int first, int settlement, int frequency, int basis, bool fromIssue, bool date1904)
    {
        var months = 12 / frequency;
        var start = DateSerial.ToDate(first, date1904);
        var endOfMonth = start.Day >= MonthDays(start.Year, start.Month);
        var before = BondMonths(start, -months, endOfMonth);
        // Measured: a first interest date on day 0 is #NUM!, on day 1 not (ACCRINT(44000,1,44500,0.05,1000,2,0,1)
        // is 68.47222222222223); a coupon date before day 1 only where it is needed.
        if (first < (date1904 ? 0 : 1))
            return double.NaN;
        var hasBefore = BondValid(before, date1904, out var beforeDay);
        double normal;
        if (basis == 1)
        {
            if (!hasBefore)
                return double.NaN;
            normal = first - beforeDay;
        }
        else
            normal = basis == 3 ? 365.0 / frequency : 360.0 / frequency;
        // The coupon date the settlement's part is counted from.
        (int Year, int Month, int Day) last;
        int lastDay;
        if (!fromIssue || settlement <= first)
        {
            if (!hasBefore)
                return double.NaN;
            (last, lastDay) = (before, beforeDay);
        }
        else
        {
            (last, lastDay) = (start, first);
            while (true)
            {
                var next = BondMonths(last, months, endOfMonth);
                if (!BondValid(next, date1904, out var nextDay))
                    return double.NaN;
                if (nextDay >= settlement)
                    break;
                (last, lastDay) = (next, nextDay);
            }
        }
        if (issue > lastDay)
            return AccrualDays(issue, settlement, basis, date1904) / (BondNumber)normal;
        var (high, highDay) = (last, lastDay);
        var whole = 0;
        while (true)
        {
            var low = BondMonths(high, -months, endOfMonth);
            if (!BondValid(low, date1904, out var lowDay))
                return double.NaN;
            if (lowDay < issue)
            {
                var sum = AccrualDays(lastDay, settlement, basis, date1904) / (BondNumber)normal;
                if (fromIssue)
                    for (var i = 0; i < whole; i++)
                        sum += 1;
                return sum + AccrualDays(issue, highDay, basis, date1904) / (BondNumber)IssueLength(lowDay, highDay, basis, frequency, date1904);
            }
            (high, highDay) = (low, lowDay);
            whole++;
        }
    }

    /// <summary>The days from one date to another by a basis, counted forward or back.</summary>
    static double AccrualDays(int start, int end, int basis, bool date1904) => basis switch
    {
        0 => Days360Bond(start, end, date1904),
        4 => Days360European(start, end, date1904),
        _ => end - start,
    };

    /// <summary>The length of the coupon period with the issue, by the basis.</summary>
    static double IssueLength(int start, int end, int basis, int frequency, bool date1904) => basis switch
    {
        0 => Days360MonthEnds(start, end, date1904),
        1 => end - start,
        2 => 360.0 / frequency,
        3 => 365.0 / frequency,
        _ => Days360European(start, end, date1904),
    };

    /// <summary>
    /// A date some months on (back, for a negative count): on the last day of its month where <paramref name="endOfMonth"/>,
    /// else on the same day or the last of a shorter month.
    /// </summary>
    static (int Year, int Month, int Day) BondMonths((int Year, int Month, int Day) date, int months, bool endOfMonth)
    {
        var total = date.Year * 12 + date.Month - 1 + months;
        var (year, month) = (total / 12, total % 12 + 1);
        var length = MonthDays(year, month);
        return (year, month, endOfMonth ? length : Math.Min(date.Day, length));
    }

    /// <summary>Whether a date lies between the workbook's first day and 31 December 9999, and its number.</summary>
    static bool BondValid((int Year, int Month, int Day) date, bool date1904, out int day)
    {
        day = date.Year is < 1899 or > 9999 ? -1 : BondSerial(date.Year, date.Month, date.Day, date1904);
        return day >= (date1904 ? 0 : 1) && day <= BondLastDay(date1904);
    }

    // ---- Coupons ----------------------------------------------------------------------------------------------------

    /// <summary>
    /// The coupon dates around a settlement. Measured with every settlement of two years against maturities on and
    /// before month ends: the coupon dates are the maturity moved back by whole periods, each directly from the
    /// maturity; a maturity on the last day of its month has its coupons on last days, others on the same day or the
    /// last of a shorter month, by the calendar (from 28 February 1901 back to 28 February 1900). A previous coupon date
    /// before the first day is day 0.
    /// </summary>
    readonly struct Coupons
    {
        public Coupons(int settlement, int maturity, int frequency, int basis, bool date1904)
        {
            (Settlement, Maturity, Frequency, Basis, Date1904) = (settlement, maturity, frequency, basis, date1904);
            Months = 12 / frequency;
            var (y, m, d) = DateSerial.ToDate(maturity, date1904);
            var (sy, sm, _) = DateSerial.ToDate(settlement, date1904);
            var endOfMonth = d >= MonthDays(y, m);
            // The periods back to the settlement's month, then on until the date is not after the settlement.
            var count = Math.Max(1, ((y - sy) * 12 + m - sm) / Months - 1);
            while (CouponDate(y, m, d, endOfMonth, count * Months, date1904) > settlement)
                count++;
            while (count > 1 && CouponDate(y, m, d, endOfMonth, (count - 1) * Months, date1904) <= settlement)
                count--;
            Count = count;
            Next = count == 1 ? maturity : CouponDate(y, m, d, endOfMonth, (count - 1) * Months, date1904);
            var previous = CouponDate(y, m, d, endOfMonth, count * Months, date1904);
            Early = previous < (date1904 ? 0 : 1);
            Previous = Early ? 0 : previous;
        }

        public readonly int Settlement, Maturity, Frequency, Basis, Months;
        public readonly bool Date1904;

        /// <summary>The coupon date before or on the settlement (0 where it is before the first day), the one after it, and the number of coupons to come.</summary>
        public readonly int Previous, Next, Count;

        /// <summary>Whether the previous coupon date lies before the first day.</summary>
        public readonly bool Early;
    }

    /// <summary>A date some months before another, on the last day of its month where the first is, else on the same day or the last of a shorter month.</summary>
    static int CouponDate(int year, int month, int day, bool endOfMonth, int monthsBack, bool date1904)
    {
        var total = year * 12 + month - 1 - monthsBack;
        var (y, m) = (total / 12, total % 12 + 1);
        var length = MonthDays(y, m);
        return BondSerial(y, m, endOfMonth ? length : Math.Min(day, length), date1904);
    }

    /// <summary>COUPDAYBS: from the previous coupon date to the settlement (measured: YEARFRAC's 30/360 for basis 0).</summary>
    static double CouponDaysBefore(in Coupons bond) => bond.Basis switch
    {
        0 => Days360Bond(bond.Previous, bond.Settlement, bond.Date1904),
        4 => Days360European(bond.Previous, bond.Settlement, bond.Date1904),
        _ => bond.Settlement - bond.Previous,
    };

    /// <summary>
    /// COUPDAYSNC: from the settlement to the next coupon date. Measured for basis 0: the period from the previous to the
    /// next coupon date with every month end the 30th, less the days before the settlement (COUPDAYBS); so the days
    /// to the same next coupon date differ with the frequency.
    /// </summary>
    static double CouponDaysAfter(in Coupons bond) => bond.Basis switch
    {
        0 => Days360MonthEnds(bond.Previous, bond.Next, bond.Date1904) - Days360Bond(bond.Previous, bond.Settlement, bond.Date1904),
        4 => Days360European(bond.Settlement, bond.Next, bond.Date1904),
        _ => bond.Next - bond.Settlement,
    };

    /// <summary>
    /// COUPDAYS: the days of the period with the settlement, 360 or 365 by the frequency but for actual days. Measured
    /// for those with every settlement of two years: the next coupon date is found going back from the maturity period
    /// by period, each from the one before and on the same day or the last of a shorter month (so the day may drift to
    /// the 28th), and the period ends there and begins one period before, on the last day of the month where the end is
    /// one by the workbook's calendar; where that beginning is after the settlement, the period is the one before.
    /// </summary>
    static double CouponDays(in Coupons bond)
    {
        if (bond.Basis == 3)
            return 365.0 / bond.Frequency;
        if (bond.Basis != 1)
            return 360.0 / bond.Frequency;
        var (y, m, d) = DateSerial.ToDate(bond.Maturity, bond.Date1904);
        var (ny, nm, nd) = (y, m, d);
        while (true)
        {
            var total = y * 12 + m - 1 - bond.Months;
            (y, m) = (total / 12, total % 12 + 1);
            d = Math.Min(d, MonthDays(y, m));
            if (BondSerial(y, m, d, bond.Date1904) <= bond.Settlement)
                break;
            (ny, nm, nd) = (y, m, d);
        }
        var (py, pm, pd) = PeriodBefore(ny, nm, nd, bond.Months, bond.Date1904);
        if (BondSerial(py, pm, pd, bond.Date1904) > bond.Settlement)
        {
            (ny, nm, nd) = (py, pm, pd);
            (py, pm, pd) = PeriodBefore(ny, nm, nd, bond.Months, bond.Date1904);
        }
        return BondSerial(ny, nm, nd, bond.Date1904) - BondSerial(py, pm, pd, bond.Date1904);
    }

    /// <summary>The date a period before another, on the last of its month where the other is the last of its month by the workbook's calendar.</summary>
    static (int Year, int Month, int Day) PeriodBefore(int year, int month, int day, int months, bool date1904)
    {
        var total = year * 12 + month - 1 - months;
        var (y, m) = (total / 12, total % 12 + 1);
        var length = MonthDays(y, m);
        return (y, m, day >= DateSerial.DaysInMonth(year, month, date1904) ? length : Math.Min(day, length));
    }
}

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
            var par = a[3].IsMissing ? 1000 : a.Number(3);
            var raw = a.Number(4, 0);
            if (a.Failed)
                return a.Failure;
            if (issue > settlement || rate <= 0 || par <= 0 || !BasisOf(raw, out var basis))
                return a.Fail(CellError.Number);
            (FlushNumber days, FlushNumber year) = BondYear(issue, settlement, basis, a.E.Calc.Date1904);
            return (FlushNumber)par * rate * (days / year);
        });
        Set("PRICEMAT", static (ref Args a) =>
        {
            if (!MaturityArguments(ref a, out var settlement, out var maturity, out var issue, out var rate, out var yield, out var basis))
                return a.Failure;
            if (rate < 0 || yield < 0)
                return a.Fail(CellError.Number);
            (FlushNumber toMaturity, FlushNumber toSettlement, FlushNumber fromSettlement, FlushNumber year) = MaturityYears(issue, settlement, maturity, basis, a.E.Calc.Date1904);
            return (100 + toMaturity / year * rate * 100) / (1 + fromSettlement / year * yield) - toSettlement / year * rate * 100;
        });
        Set("YIELDMAT", static (ref Args a) =>
        {
            if (!MaturityArguments(ref a, out var settlement, out var maturity, out var issue, out var rate, out var price, out var basis))
                return a.Failure;
            if (rate < 0 || price <= 0)
                return a.Fail(CellError.Number);
            (FlushNumber toMaturity, FlushNumber toSettlement, FlushNumber fromSettlement, FlushNumber year) = MaturityYears(issue, settlement, maturity, basis, a.E.Calc.Date1904);
            var paid = (FlushNumber)price / 100 + toSettlement / year * rate;
            return (1 + toMaturity / year * rate - paid) / paid * (year / fromSettlement);
        });
        Set("TBILLPRICE", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var discount))
                return a.Failure;
            if (discount <= 0)
                return a.Fail(CellError.Number);
            // A price of exactly nothing is one, below it is none (measured: TBILLPRICE(0,180,2) is 0).
            var price = 100 * (1 - (FlushNumber)discount * days / 360);
            return price < 0 ? Value.BadNumber : price;
        });
        Set("TBILLYIELD", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var price))
                return a.Failure;
            if (price <= 0)
                return a.Fail(CellError.Number);
            return (100 - (FlushNumber)price) / price * (360 / (FlushNumber)days);
        });
        Set("TBILLEQ", static (ref Args a) =>
        {
            if (!BillArguments(ref a, out var days, out var discount))
                return a.Failure;
            if (discount <= 0)
                return a.Fail(CellError.Number);
            BondNumber price = 100 - 100 * (BondNumber)discount * days / 360;
            // At a price of exactly nothing the shorter bills yield 0, the longer ones nothing (measured: TBILLEQ(0,180,2)
            // is 0, TBILLEQ(45000,45360,1) #NUM!).
            if (price <= 0)
                return price == 0 && days <= 182 ? Value.Zero : Value.BadNumber;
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
            // out or empty between commas it is TRUE, an empty cell FALSE. A par left empty is 1000. A bad method decides
            // before all others (ACCRINT(1/0,44100,44500,0.05,1000,2,0,"a") is #VALUE!), and it is the one argument
            // of these functions that takes TRUE and FALSE.
            var fromIssue = true;
            if (a.Has(7))
            {
                var method = a.E.One(a[7]);
                if (method.Kind == Kind.Text)
                {
                    BondFail(ref a, Value.BadValue, 7);
                    return a.Failure;
                }
                fromIssue = method.Kind == Kind.Logical ? a.Bool(7) : a.Number(7) != 0;
                if (a.Failed)
                    return a.Failure;
            }
            if (!BondDate(ref a, 0, out var issue) || !BondDate(ref a, 1, out var first) || !BondDate(ref a, 2, out var settlement))
                return a.Failure;
            var rate = a.Number(3);
            var par = a[4].IsMissing ? 1000 : a.Number(4);
            var frequency = a.Number(5);
            if (a.Failed)
                return a.Failure;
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
            return (FlushNumber)par * rate / times * periods;
        });
        Set("PRICE", static (ref Args a) =>
        {
            if (!BondArguments(ref a, out var bond, out var rate, out var yield, out var redemption))
                return a.Failure;
            if (rate < 0 || yield < 0 || redemption <= 0)
                return a.Fail(CellError.Number);
            var price = BondPrice(bond, rate, yield, redemption);
            return double.IsFinite(price) ? price : a.Fail(CellError.Number);
        });
        Set("YIELD", static (ref Args a) =>
        {
            if (!BondArguments(ref a, out var bond, out var rate, out var price, out var redemption))
                return a.Failure;
            if (rate < 0 || price <= 0 || redemption <= 0)
                return a.Fail(CellError.Number);
            var yield = BondYield(bond, rate, price, redemption);
            return double.IsFinite(yield) ? yield : a.Fail(CellError.Number);
        });
        Set("DURATION", static (ref Args a) =>
        {
            if (!DurationArguments(ref a, out var bond, out var rate, out var yield))
                return a.Failure;
            var duration = BondDuration(bond, rate, yield);
            return double.IsFinite(duration) ? duration : a.Fail(CellError.Number);
        });
        Set("MDURATION", static (ref Args a) =>
        {
            if (!DurationArguments(ref a, out var bond, out var rate, out var yield))
                return a.Failure;
            // Measured: DURATION over 1 + yield / frequency, to the last digit.
            var duration = BondDuration(bond, rate, yield);
            return double.IsFinite(duration) ? (BondNumber)duration / (1 + (BondNumber)yield / bond.Frequency) : a.Fail(CellError.Number);
        });
        Set("ODDLPRICE", static (ref Args a) =>
        {
            // Measured with 1,000 prices over every frequency and basis, all agree to the last digit.
            if (!OddLastArguments(ref a, true, out var odd, out var rate, out var yield, out var redemption))
                return a.Failure;
            var coupon = (FlushNumber)100 * rate / odd.Frequency;
            return ((FlushNumber)redemption + odd.Counted * coupon) / (1 + odd.ToCome * yield / odd.Frequency) - odd.Accrued * coupon;
        });
        Set("ODDLYIELD", static (ref Args a) =>
        {
            // Measured with 1,000 yields over every frequency and basis, all agree to the last digit: the money back
            // less the money paid, over the money paid, over the periods to come (no solver). With no days to come
            // the yield is 0 (measured: ODDLYIELD(45290,45291,45107,0.05,99,100,2,1)).
            if (!OddLastArguments(ref a, false, out var odd, out var rate, out var price, out var redemption))
                return a.Failure;
            var coupon = (FlushNumber)100 * rate / odd.Frequency;
            var back = (FlushNumber)redemption + odd.Counted * coupon;
            var paid = (FlushNumber)price + odd.Accrued * coupon;
            return (back - paid) / paid * ((FlushNumber)odd.Frequency / odd.ToCome);
        });
        Set("ODDFPRICE", static (ref Args a) =>
        {
            if (!OddFirstArguments(ref a, true, out var odd, out var rate, out var yield, out var redemption))
                return a.Failure;
            var price = OddFirstPrice(odd, rate, yield, redemption);
            return double.IsFinite(price) ? price : a.Fail(CellError.Number);
        });
        Set("ODDFYIELD", static (ref Args a) =>
        {
            if (!OddFirstArguments(ref a, false, out var odd, out var rate, out var price, out var redemption))
                return a.Failure;
            var yield = OddFirstYield(odd, rate, price, redemption);
            return double.IsFinite(yield) ? yield : a.Fail(CellError.Number);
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
    /// A number of the functions in which a step whose result is beyond the doubles gives 0, as a division by 0 does,
    /// and the calculation goes on: ACCRINT, ACCRINTM, PRICEMAT, YIELDMAT, ODDLPRICE, ODDLYIELD, TBILLPRICE and
    /// TBILLYIELD (measured: ACCRINT(44000,44100,44500,5,9E307,2,0) is 0, PRICEMAT(45000,46000,44000,0.05,9E307,0)
    /// 113.66666666666667 as with a yield of 0, ODDLPRICE(45000,46000,44900,1E306,0.06,100,2,0) -2.777777777777778E+307
    /// without the redemption and coupons, TBILLPRICE(45000,45300,1E307) 100, YIELDMAT(45000,46000,44000,0,1E-307,0) 0).
    /// In the others the result is #NUM! (PRICE, YIELD, DURATION, MDURATION, INTRATE, RECEIVED, PRICEDISC,
    /// YIELDDISC and TBILLEQ asked so).
    /// </summary>
    readonly struct FlushNumber(double value)
    {
        readonly double value = value;

        public static implicit operator FlushNumber(double value) => new(value);
        public static implicit operator double(FlushNumber number) => number.value;
        public static implicit operator Value(FlushNumber number) => Value.Of(number.value);
        public static FlushNumber operator +(FlushNumber a, FlushNumber b) => Flush(Arithmetic.Add(a.value, b.value));
        public static FlushNumber operator -(FlushNumber a, FlushNumber b) => Flush(Arithmetic.Subtract(a.value, b.value));
        public static FlushNumber operator *(FlushNumber a, FlushNumber b) => Flush(Arithmetic.Multiply(a.value, b.value));
        public static FlushNumber operator /(FlushNumber a, FlushNumber b) => Flush(Arithmetic.Divide(a.value, b.value));

        static FlushNumber Flush(double result) => new(double.IsFinite(result) ? result : 0);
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

    /// <summary>
    /// The arguments of PRICE, YIELD, DURATION and MDURATION: the basis first, then the settlement and the maturity
    /// each checked as it is read, then the three numbers and the frequency read; only then are the order of the
    /// dates and the frequency checked (measured: PRICE(-1,46000,0.05,0.06,100,2,"a") is #VALUE!,
    /// PRICE(-1,"a",0.05,0.06,100,2,0) #NUM!, PRICE(46000,45000,"a",0.06,100,2,0) #VALUE!,
    /// PRICE(45000,46000,0.05,0.06,-1,"a",0) #VALUE!). A coupon date before the first day is #NUM! (measured:
    /// PRICE(1,1000,0.05,0.06,100,2,0)).
    /// </summary>
    static bool BondArguments(ref Args a, out Coupons bond, out double first, out double second, out double third)
    {
        (bond, first, second, third) = (default, 0, 0, 0);
        if (!BasisFirst(ref a, 6, out var basis) || !BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity))
            return false;
        first = a.Number(2);
        second = a.Number(3);
        third = a.Number(4);
        var frequency = a.Number(5);
        if (a.Failed)
            return false;
        if (settlement >= maturity || !FrequencyOf(frequency, out var times))
        {
            a.Fail(CellError.Number);
            return false;
        }
        bond = new Coupons(settlement, maturity, times, basis, a.E.Calc.Date1904);
        if (bond.Early)
        {
            a.Fail(CellError.Number);
            return false;
        }
        return true;
    }

    /// <summary>
    /// The arguments of DURATION and MDURATION, not in PRICE's order: the settlement and the maturity each checked as it
    /// is read, then the rate, the yield and the frequency read, the frequency checked, the basis read, and only then
    /// the rest checked (measured: DURATION(-1,46000,0.05,0.06,2,"a") is #NUM!, DURATION(45000,46000,0.05,0.06,3,"a")
    /// #NUM!, DURATION(46000,45000,0.05,0.06,2,"a") #VALUE!, DURATION(45000,46000,-1,0.06,2,"a") #VALUE!). A coupon
    /// date before the first day is #NUM! (measured: DURATION(1,46000,0.05,0.06,2,0)).
    /// </summary>
    static bool DurationArguments(ref Args a, out Coupons bond, out double rate, out double yield)
    {
        (bond, rate, yield) = (default, 0, 0);
        if (!BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity))
            return false;
        rate = a.Number(2);
        yield = a.Number(3);
        var frequency = a.Number(4);
        if (a.Failed)
            return false;
        if (!FrequencyOf(frequency, out var times))
        {
            a.Fail(CellError.Number);
            return false;
        }
        var number = a.Number(5, 0);
        if (a.Failed)
            return false;
        if (!BasisOf(number, out var basis) || settlement >= maturity || rate < 0 || yield < 0)
        {
            a.Fail(CellError.Number);
            return false;
        }
        bond = new Coupons(settlement, maturity, times, basis, a.E.Calc.Date1904);
        if (bond.Early)
        {
            a.Fail(CellError.Number);
            return false;
        }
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
    /// A period that begins before 1900 has the days of the real calendar, without Excel's 29 February 1900, but for the
    /// one before that ends after day 0: it has the days from day 0 on. A settlement on day 0 is one on 30 December 1899
    /// (measured with all settlements and maturities around the first days: COUPDAYS(1,365,1,1) is 365,
    /// COUPDAYS(30,121,4,1) 31, COUPDAYS(0,182,2,1) 184 where COUPDAYS(1,182,2,1) is 181).
    /// </summary>
    static double CouponDays(in Coupons bond)
    {
        if (bond.Basis == 3)
            return 365.0 / bond.Frequency;
        if (bond.Basis != 1)
            return 360.0 / bond.Frequency;
        var settlement = bond.Settlement == 0 && !bond.Date1904 ? -1 : bond.Settlement;
        var (y, m, d) = DateSerial.ToDate(bond.Maturity, bond.Date1904);
        var (ny, nm, nd) = (y, m, d);
        while (true)
        {
            var total = y * 12 + m - 1 - bond.Months;
            (y, m) = (total / 12, total % 12 + 1);
            d = Math.Min(d, MonthDays(y, m));
            if (BondSerial(y, m, d, bond.Date1904) <= settlement)
                break;
            (ny, nm, nd) = (y, m, d);
        }
        var (py, pm, pd) = PeriodBefore(ny, nm, nd, bond.Months, bond.Date1904);
        var earlier = BondSerial(py, pm, pd, bond.Date1904) > settlement;
        if (earlier)
        {
            (ny, nm, nd) = (py, pm, pd);
            (py, pm, pd) = PeriodBefore(ny, nm, nd, bond.Months, bond.Date1904);
        }
        var end = BondSerial(ny, nm, nd, bond.Date1904);
        if (py >= 1900 || bond.Date1904)
            return end - BondSerial(py, pm, pd, bond.Date1904);
        return earlier && end >= 1 ? end : CivilDays(ny, nm, Math.Min(nd, MonthDays(ny, nm))) - CivilDays(py, pm, pd);
    }

    /// <summary>The date a period before another, on the last of its month where the other is the last of its month by the workbook's calendar.</summary>
    static (int Year, int Month, int Day) PeriodBefore(int year, int month, int day, int months, bool date1904)
    {
        var total = year * 12 + month - 1 - months;
        var (y, m) = (total / 12, total % 12 + 1);
        var length = MonthDays(y, m);
        return (y, m, day >= DateSerial.DaysInMonth(year, month, date1904) ? length : Math.Min(day, length));
    }

    // ---- Prices and yields ------------------------------------------------------------------------------------------

    /// <summary>
    /// The length of a coupon period in PRICE's sum: 360 or 365 days by the frequency, for actual days the days from the
    /// previous to the next coupon date (measured: not COUPDAYS's period, whose day may drift).
    /// </summary>
    static double PriceDays(in Coupons bond) => bond.Basis switch
    {
        1 => bond.Next - bond.Previous,
        3 => 365.0 / bond.Frequency,
        _ => 360.0 / bond.Frequency,
    };

    /// <summary>
    /// PRICE: the coupons and the redemption, each discounted to the settlement, less the interest accrued since the
    /// previous coupon date. Measured with 800 prices over every frequency and basis, all agree to the last digit: the
    /// days before the settlement are COUPDAYBS's, the days after it the period less those (not COUPDAYSNC's); the
    /// coupons are added from the first on, then the redemption, then the accrued interest is taken off; each power is
    /// e to the exponent times the logarithm (<see cref="BondPower"/>). With one coupon to come the discount is simple
    /// interest. Not a number where a power is beyond the doubles (measured: PRICE(45000,46000,0.05,1E300,100,2,0) is
    /// #NUM!).
    /// </summary>
    static double BondPrice(in Coupons bond, double rate, double yield, double redemption)
    {
        var length = PriceDays(bond);
        var f = bond.Frequency;
        var coupon = (BondNumber)100 * rate / f;
        var accrued = coupon * ((BondNumber)CouponDaysBefore(bond) / length);
        var part = ((BondNumber)length - CouponDaysBefore(bond)) / length;
        if (bond.Count == 1)
            return (coupon + redemption) / (1 + part * yield / f) - accrued;
        var v = 1 + (BondNumber)yield / f;
        BondNumber total = 0;
        for (var k = 1; k <= bond.Count; k++)
        {
            var power = BondPower(v, (BondNumber)(k - 1) + part);
            if (!double.IsFinite(power) || power == 0)
                return double.NaN;
            total += coupon / power;
        }
        var last = BondPower(v, (BondNumber)(bond.Count - 1) + part);
        return total + (BondNumber)redemption / last - accrued;
    }

    /// <summary>
    /// A power as PRICE takes it. A whole exponent by squaring and multiplying from the lowest bit on (measured: with
    /// the settlement on a coupon date every exponent is whole, and Excel's prices then differ from the true powers by
    /// up to seven units in the last place, as these products do); any other exponent as e to the exponent times the
    /// natural logarithm, each rounded (measured: the true powers rounded once miss three of 400 prices). A negative base
    /// has a power only for a whole exponent, as YIELD's guesses may need (measured: YIELD(45000,52305,0,100000,100,4,0)
    /// is -7.669103741559116).
    /// </summary>
    static double BondPower(double number, double exponent)
    {
        if (exponent == Math.Floor(exponent) && Math.Abs(exponent) <= int.MaxValue)
        {
            var bits = (long)Math.Abs(exponent);
            double power = 1, square = number;
            while (bits != 0)
            {
                if ((bits & 1) != 0)
                    power = Arithmetic.Multiply(power, square);
                bits >>= 1;
                if (bits != 0)
                    square = Arithmetic.Multiply(square, square);
            }
            return exponent < 0 ? Arithmetic.Divide(1, power) : power;
        }
        return number > 0 ? Extended.Exp(Arithmetic.Multiply(exponent, Extended.Log(number))) : double.NaN;
    }

    /// <summary>
    /// YIELD: the yield at which PRICE gives the price, found with Newton's method; with one coupon to come in closed form.
    /// Measured with 6,000 yields, also of prices far from par:
    /// <list type="bullet">
    /// <item>The first guess comes from a formula of the rate r, the price P against 100 (not the redemption) and the
    /// years to maturity T, in this order: 4 (T r 100 + (100 - P)) / ((2 T P + 200 T) + (P - 100)) (<see
    /// cref="YieldYears"/>; measured: 93 of 97 yields Excel gives without a step agree to the last digit, the others by
    /// one unit; YIELD(45000,46096,0.05,115,100,1,0) is 5.444771921533335E-18, not 0, as T r rounds up).</item>
    /// <item>Each step is the price less the given price over the slope of the price; the guess the step was found at is
    /// the yield once the step is below 1E-10 in size, so Excel's yields lie up to 1E-10 below the exact one.</item>
    /// <item>After 100 steps the guess is the yield as it stands (measured: YIELD(45000,81525,0,100000,100,2,0) is
    /// -0.9434908131546518, far from the exact -0.0676); a price that cannot be found on the way is #NUM!.</item>
    /// </list>
    /// </summary>
    static double BondYield(in Coupons bond, double rate, double price, double redemption)
    {
        var f = bond.Frequency;
        if (bond.Count == 1)
        {
            // Measured: the period is 360 days for 30/360 but the actual one for the other bases, and the days to
            // maturity are those of the basis.
            var length = bond.Basis is 0 or 4 ? 360.0 / f : bond.Next - bond.Previous;
            var remaining = bond.Basis switch
            {
                0 => Days360Bond(bond.Settlement, bond.Maturity, bond.Date1904),
                4 => Days360European(bond.Settlement, bond.Maturity, bond.Date1904),
                _ => bond.Maturity - bond.Settlement,
            };
            if (remaining == 0)
                return double.NaN;
            var paid = (BondNumber)price / 100 + (BondNumber)CouponDaysBefore(bond) / length * ((BondNumber)rate / f);
            var back = (BondNumber)redemption / 100 + (BondNumber)rate / f;
            return (back - paid) / paid * ((BondNumber)f * length / remaining);
        }
        var years = YieldYears(bond);
        BondNumber t = years;
        var guess = 4 * (t * rate * 100 + (100 - (BondNumber)price)) / ((2 * t * price + 200 * t) + ((BondNumber)price - 100));
        for (var i = 0; i < 100; i++)
        {
            if (!BondSlope(bond, rate, guess, redemption, out var value, out var slope))
                return double.NaN;
            var step = ((BondNumber)value - price) / slope;
            if (!double.IsFinite(step))
                return double.NaN;
            if (Math.Abs(step) < 1E-10)
                return guess;
            guess -= step;
        }
        return guess;
    }

    /// <summary>
    /// PRICE at a yield and its slope there, for YIELD's steps: the slope by the derivative of each power, not by a
    /// difference (measured: differences of the price over 1E-4 to 1E-8 bring far fewer of Excel's yields). Fails
    /// where a power of the slope is beyond the doubles (measured: YIELD(45000,63262,0.2,0.1,100,4,0) is #NUM!, though
    /// the price at the last guess has a value).
    /// </summary>
    static bool BondSlope(in Coupons bond, double rate, BondNumber yield, double redemption, out double value, out double slope)
    {
        slope = 0;
        value = BondPrice(bond, rate, yield, redemption);
        if (!double.IsFinite(value))
            return false;
        var length = PriceDays(bond);
        var part = ((BondNumber)length - CouponDaysBefore(bond)) / length;
        return PriceSlope(bond.Frequency, bond.Count, part, rate, yield, redemption, out slope);
    }

    /// <summary>
    /// The slope of the price of a number of coupons, one a period, the first discounted over a part of a period, and
    /// the redemption with the last: each power's derivative. Fails where a power is beyond the doubles.
    /// </summary>
    static bool PriceSlope(int frequency, int count, double part, double rate, BondNumber yield, double redemption, out double slope)
    {
        slope = 0;
        var f = frequency;
        var coupon = (BondNumber)100 * rate / f;
        var v = 1 + yield / f;
        double total = 0;
        for (var k = 1; k <= count; k++)
        {
            var exponent = (k - 1) + part;
            var power = BondPower(v, exponent + 1);
            if (!double.IsFinite(power))
                return false;
            total -= exponent * coupon / (f * power);
        }
        var last = (count - 1) + part;
        var lastPower = BondPower(v, last + 1);
        if (!double.IsFinite(lastPower))
            return false;
        total -= last * redemption / (f * lastPower);
        slope = total;
        return double.IsFinite(slope) && slope != 0;
    }

    /// <summary>
    /// DURATION: the times of the coupons and the redemption in periods, weighted by their present values as PRICE has
    /// them (a redemption of 100), over the sum of those values and the frequency. Measured with 1,000 durations over
    /// every frequency and basis: 766 of 795 with more than one coupon to come agree to the last digit, the others by one
    /// or two units, with each coupon's time times its value, the redemption's time times 100 over its power, and the
    /// redemption added after the coupons. With one coupon to come the time is 1 less the days before the settlement over
    /// the period, not the days after it over the period (measured: DURATION(45000,45001,0.05,0.06,2,0) is
    /// 0.002777777777777768); about half of those agree to the last digit, the others by a few units.
    /// </summary>
    static double BondDuration(in Coupons bond, double rate, double yield)
    {
        var length = PriceDays(bond);
        var f = bond.Frequency;
        var before = CouponDaysBefore(bond);
        var part = bond.Count == 1 ? 1 - (BondNumber)before / length : ((BondNumber)length - before) / length;
        var coupon = (BondNumber)100 * rate / f;
        var v = 1 + (BondNumber)yield / f;
        BondNumber weighted = 0, total = 0;
        for (var k = 1; k <= bond.Count; k++)
        {
            var exponent = (BondNumber)(k - 1) + part;
            var power = BondPower(v, exponent);
            if (!double.IsFinite(power) || power == 0)
                return double.NaN;
            var present = coupon / power;
            weighted += exponent * present;
            total += present;
        }
        var lastExponent = (BondNumber)(bond.Count - 1) + part;
        var last = BondPower(v, lastExponent);
        weighted += lastExponent * (BondNumber)100 / last;
        total += (BondNumber)100 / last;
        return weighted / total / f;
    }

    /// <summary>
    /// The years from settlement to maturity in YIELD's first guess. Measured with the guesses Excel's steps start
    /// from: 30/360 by the basis for bases 0 and 4 (in 360); for the others the whole years from the settlement on,
    /// and the actual days left over in 360 days (basis 2), 365 (basis 3), or 365 or 366 by whether the maturity's
    /// year is a leap year (basis 1).
    /// </summary>
    static double YieldYears(in Coupons bond)
    {
        var (s, m, date1904) = (bond.Settlement, bond.Maturity, bond.Date1904);
        if (bond.Basis == 0)
            return Days360Bond(s, m, date1904) / 360.0;
        if (bond.Basis == 4)
            return Days360European(s, m, date1904) / 360.0;
        var (year, month, day) = DateSerial.ToDate(s, date1904);
        var whole = 0;
        var anchor = s;
        while (true)
        {
            var next = YearsOn(year, month, day, whole + 1, date1904);
            if (next > m)
                break;
            (whole, anchor) = (whole + 1, next);
        }
        var maturityYear = DateSerial.ToDate(m, date1904).Year;
        var length = bond.Basis switch
        {
            1 => DateSerial.IsLeapYear(maturityYear) ? 366 : 365,
            2 => 360,
            _ => 365,
        };
        return whole + (BondNumber)(m - anchor) / length;
    }

    /// <summary>A date some years on, a 29 February on the 28th where the year has none.</summary>
    static int YearsOn(int year, int month, int day, int years, bool date1904)
    {
        var y = year + years;
        return BondSerial(y, month, Math.Min(day, MonthDays(y, month)), date1904);
    }

    // ---- Odd last periods -------------------------------------------------------------------------------------------

    /// <summary>
    /// The arguments of ODDLPRICE and ODDLYIELD: the three dates each checked as it is read, then the rate, the yield
    /// or price and the redemption read, the frequency read and checked, the basis read, and only then the rest checked
    /// (measured: ODDLPRICE(45000,46000,44900,0.05,0.06,100,3,"a") is #NUM!, ODDLPRICE(45000,46000,44900,-1,0.06,100,2,"a")
    /// #VALUE!). The last interest date must come before the settlement and that before the maturity; the rate and a
    /// yield must not be below 0, a price and the redemption must be above.
    /// </summary>
    static bool OddLastArguments(ref Args a, bool price, out OddLast odd, out double rate, out double second, out double redemption)
    {
        (odd, rate, second, redemption) = (default, 0, 0, 0);
        if (!BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity) || !BondDate(ref a, 2, out var last))
            return false;
        rate = a.Number(3);
        second = a.Number(4);
        redemption = a.Number(5);
        var frequency = a.Number(6);
        if (a.Failed)
            return false;
        if (!FrequencyOf(frequency, out var times))
        {
            a.Fail(CellError.Number);
            return false;
        }
        var number = a.Number(7, 0);
        if (a.Failed)
            return false;
        if (!BasisOf(number, out var basis) || last >= settlement || settlement >= maturity || rate < 0 || (price ? second < 0 : second <= 0) || redemption <= 0
            || !OddLastPeriods(settlement, maturity, last, times, basis, a.E.Calc.Date1904, out odd))
        {
            a.Fail(CellError.Number);
            return false;
        }
        return true;
    }

    /// <summary>The sums over the quasi-coupon periods of an odd last period, each part over its period's length.</summary>
    readonly record struct OddLast(FlushNumber Counted, FlushNumber Accrued, FlushNumber ToCome, int Frequency);

    /// <summary>
    /// The quasi-coupon periods from the last interest date to the maturity. Measured with 2,000 prices and yields over
    /// every frequency and basis, and with settlements and maturities around drifted quasi-coupon dates:
    /// <list type="bullet">
    /// <item>The number of periods is that of the dates counted on from the last interest date, on the last day of the
    /// month where it is one, until one is not before the maturity; #NUM! where they pass 31 December 9999 before
    /// (measured: ODDLPRICE(2958405,2958465,2958281,…,1,0) is #NUM!, with frequency 2 not).</item>
    /// <item>The periods themselves go on from the last interest date, each date from the one before, on the same day
    /// or the last of a shorter month (so the day may drift to the 28th); the last may end before the maturity.</item>
    /// <item>Of each period are counted: its days, in the last period up to the maturity; the days before the
    /// settlement, all of those counted where the settlement is after the period's end; and the days from the
    /// settlement or the period's beginning to its end or the maturity, whichever is first. Each over the period's
    /// length (measured: ODDLPRICE(45259,45260,44985,0.05,0.06,100,4,1) is 100, with 45258 100.02717391304348).</item>
    /// <item>For basis 0 the length and the days counted are 30/360 with every month end the 30th, the days around the
    /// settlement YEARFRAC's 30/360; for basis 4 all are European 30/360, for the others actual days.</item>
    /// </list>
    /// Not a number (#NUM!) either where the coupon date on or before the last interest date in the maturity's
    /// schedule is before the first day (measured: ODDLPRICE(45000,45100,152,…,2,0) is #NUM!, with 182 not).
    /// </summary>
    static bool OddLastPeriods(int settlement, int maturity, int last, int frequency, int basis, bool date1904, out OddLast odd)
    {
        odd = default;
        var months = 12 / frequency;
        if (new Coupons(last, maturity, frequency, basis, date1904).Early)
            return false;
        var start = DateSerial.ToDate(last, date1904);
        var endOfMonth = start.Day >= MonthDays(start.Year, start.Month);
        var count = 0;
        while (true)
        {
            var date = BondMonths(start, ++count * months, endOfMonth);
            if (date.Year > 9999)
                return false;
            if (BondSerial(date.Year, date.Month, date.Day, date1904) >= maturity)
                break;
        }
        FlushNumber counted = 0, accrued = 0, toCome = 0;
        var (y, m, d) = start;
        var from = last;
        for (var i = 1; i <= count; i++)
        {
            var total = y * 12 + m - 1 + months;
            (y, m) = (total / 12, total % 12 + 1);
            d = Math.Min(d, MonthDays(y, m));
            var to = BondSerial(y, m, d, date1904);
            FlushNumber length = OddDays(from, to, basis, true, date1904);
            var days = OddDays(from, i == count ? maturity : Math.Min(to, maturity), basis, true, date1904);
            counted += days / length;
            if (settlement > to)
                accrued += days / length;
            else if (settlement > from)
                accrued += OddDays(from, settlement, basis, false, date1904) / length;
            if (settlement < to)
                toCome += OddDays(Math.Max(from, settlement), Math.Min(to, maturity), basis, false, date1904) / length;
            from = to;
        }
        odd = new OddLast(counted, accrued, toCome, frequency);
        return true;
    }

    /// <summary>The days of a part of a quasi-coupon period: for basis 0 with every month end the 30th or YEARFRAC's 30/360.</summary>
    static double OddDays(int start, int end, int basis, bool monthEnds, bool date1904) => basis switch
    {
        0 => monthEnds ? Days360MonthEnds(start, end, date1904) : Days360Bond(start, end, date1904),
        4 => Days360European(start, end, date1904),
        _ => end - start,
    };

    // ---- Odd first periods ------------------------------------------------------------------------------------------

    /// <summary>
    /// The arguments of ODDFPRICE and ODDFYIELD: the four dates each checked as it is read, then the rate, the yield or
    /// price and the redemption read, the frequency read and checked, the basis read, and only then the rest checked.
    /// The issue must come before the settlement, that before the first coupon and that before the maturity; the rate
    /// and a yield must not be below 0, a price and the redemption must be above.
    /// </summary>
    static bool OddFirstArguments(ref Args a, bool price, out OddFirst odd, out double rate, out double second, out double redemption)
    {
        (odd, rate, second, redemption) = (default, 0, 0, 0);
        if (!BondDate(ref a, 0, out var settlement) || !BondDate(ref a, 1, out var maturity) || !BondDate(ref a, 2, out var issue)
            || !BondDate(ref a, 3, out var first))
            return false;
        rate = a.Number(4);
        second = a.Number(5);
        redemption = a.Number(6);
        var frequency = a.Number(7);
        if (a.Failed)
            return false;
        if (!FrequencyOf(frequency, out var times))
        {
            a.Fail(CellError.Number);
            return false;
        }
        var number = a.Number(8, 0);
        if (a.Failed)
            return false;
        if (!BasisOf(number, out var basis) || issue >= settlement || settlement >= first || first >= maturity || rate < 0
            || (price ? second < 0 : second <= 0) || redemption <= 0
            || !OddFirstPeriods(settlement, maturity, issue, first, times, basis, a.E.Calc.Date1904, out odd))
        {
            a.Fail(CellError.Number);
            return false;
        }
        return true;
    }

    /// <summary>
    /// What ODDFPRICE discounts by: the coupons after the first coupon date, the whole quasi-coupon periods from the
    /// settlement's to the first coupon date, the part of the settlement's period still to come, and the sums of the
    /// first coupon's days and of the days accrued, each over its quasi-coupon period's length. For ODDFYIELD's steps
    /// also the coupon dates from the settlement to the maturity (COUPNUM), the days from the settlement to the first
    /// coupon date over the length of the settlement's quasi-coupon period, and YIELD's years to maturity.
    /// </summary>
    readonly record struct OddFirst(int Frequency, int After, int Whole, double Part, double Counted, double Accrued, double Length,
        int Remaining, double Ahead, double Years);

    /// <summary>
    /// The quasi-coupon periods from the issue to the first coupon date. Measured with 1,700 prices over every frequency
    /// and basis, with issues around the quasi-coupon dates and settlements around month ends:
    /// <list type="bullet">
    /// <item>The first coupon date must be one of the maturity's coupon dates, and neither the quasi-coupon date before
    /// it nor the one on or before the issue may lie before the first day (#NUM! otherwise).</item>
    /// <item>The first period is short or long by the days from the issue to the first coupon date against the length
    /// of the period before the first coupon date: 360 or 365 days by the frequency, for actual days the days of that
    /// period; as many days are #NUM! (measured: ODDFPRICE(44910,45351,44893,44985,0.07,0.06,100,4,0) is #NUM!, with
    /// basis 1 99.62449600725563).</item>
    /// <item>A short first period counts the days from the issue to the first coupon date and from the issue to the
    /// settlement over that length; the part to come is the days from the settlement to the first coupon date over it.</item>
    /// <item>A long one has as many quasi-coupon periods as there are dates directly back from the first coupon date
    /// (each on the last day of a month where the first coupon date is one) until one is not after the issue; the
    /// periods themselves go back from the first coupon date each from the one after it, on the same day or the last
    /// of a shorter month (so the day may drift to the 28th).</item>
    /// <item>There every whole period counts one for the first coupon, the issue's period the days from the issue to
    /// its end (none where the issue is not before it); the accrued days are those from the period's beginning (or the
    /// issue) to its end or the settlement, whichever is first; each over the period's length: 360 or 365 by the
    /// frequency, for actual days the days of the period; both summed from the first coupon date back (measured: the
    /// last digits of the prices).</item>
    /// <item>The settlement's period and the whole periods after it go back from the first coupon date directly, each
    /// on the last day of a month where the first coupon date is one. The part to come is the period's length less the
    /// days before the settlement for bases 0, 1 and 4, the actual days to the period's end for bases 2 and 3.</item>
    /// <item>With a first coupon date at a month end and a settlement that is none, one whole period more is counted,
    /// except where the settlement lies in the month of a quasi-coupon date before the first coupon date (measured:
    /// ODDFPRICE(45198,45657,44941,45291,0,0.06,100,4,1) discounts by 4.565217391304348 periods, not 3.56...).</item>
    /// </list>
    /// The days are those of the basis: YEARFRAC's 30/360 for basis 0, the European 30/360 for basis 4, else actual.
    /// </summary>
    static bool OddFirstPeriods(int settlement, int maturity, int issue, int first, int frequency, int basis, bool date1904, out OddFirst odd)
    {
        odd = default;
        var months = 12 / frequency;
        var coupons = new Coupons(first, maturity, frequency, basis, date1904);
        if (coupons.Early || coupons.Previous != first)
            return false;
        var start = DateSerial.ToDate(first, date1904);
        var endOfMonth = start.Day >= MonthDays(start.Year, start.Month);
        int Back(int periods) => CouponDate(start.Year, start.Month, start.Day, endOfMonth, periods * months, date1904);
        // Measured: a quasi-coupon date before the first day is #NUM!, the one before the first coupon date as the one
        // on or before the issue (ODDFPRICE(45000,46022,181,45291,…) is #NUM!, 182 is not; 1 January 1900 is allowed).
        var firstDay = date1904 ? 0 : 1;
        if (Back(1) < firstDay)
            return false;
        // Short or long by the days from the issue to the first coupon date against a normal period's.
        var normalFirst = OddFirstLength(Back(1), first, basis, frequency);
        var firstDays = AccrualDays(issue, first, basis, date1904);
        if (firstDays == normalFirst)
            return false;
        double counted, accrued, part;
        var whole = 0;
        var regular = new Coupons(settlement, maturity, frequency, basis, date1904);
        var years = YieldYears(regular);
        if (firstDays < normalFirst)
        {
            part = (BondNumber)AccrualDays(settlement, first, basis, date1904) / normalFirst;
            odd = new OddFirst(frequency, coupons.Count, 0, part, firstDays, AccrualDays(issue, settlement, basis, date1904), normalFirst,
                regular.Count, part, years);
            return true;
        }
        // The number of quasi-coupon periods by the dates directly back from the first coupon date, the periods
        // themselves drifting back from it.
        var periods = 1;
        while (Back(periods) > issue)
            periods++;
        if (Back(periods) < firstDay)
            return false;
        var dates = new int[periods + 1];
        dates[periods] = first;
        var (y, m, d) = start;
        for (var i = periods - 1; i >= 0; i--)
        {
            var total = y * 12 + m - 1 - months;
            (y, m) = (total / 12, total % 12 + 1);
            d = Math.Min(d, MonthDays(y, m));
            dates[i] = BondSerial(y, m, d, date1904);
        }
        BondNumber dc = 0, ac = 0;
        for (var i = periods - 1; i >= 0; i--)
        {
            var (from, to) = (dates[i], dates[i + 1]);
            BondNumber length = OddFirstLength(from, to, basis, frequency);
            if (i == 0)
            {
                if (issue < to)
                {
                    dc += AccrualDays(issue, to, basis, date1904) / length;
                    ac += AccrualDays(issue, Math.Min(settlement, to), basis, date1904) / length;
                }
            }
            else
            {
                dc += 1;
                var begin = Math.Max(from, issue);
                if (settlement >= to)
                    ac += AccrualDays(begin, to, basis, date1904) / length;
                else if (settlement > begin)
                    ac += AccrualDays(begin, settlement, basis, date1904) / length;
            }
        }
        (counted, accrued) = (dc, ac);
        // The settlement's quasi-coupon period, directly back from the first coupon date.
        var back = 1;
        while (Back(back) > settlement)
            back++;
        var (low, high) = (Back(back), Back(back - 1));
        BondNumber normal = OddFirstLength(low, high, basis, frequency);
        part = basis is 2 or 3
            ? (BondNumber)(high - settlement) / normal
            : (normal - AccrualDays(low, settlement, basis, date1904)) / normal;
        whole = back - 1;
        var (sy, sm, sd) = DateSerial.ToDate(settlement, date1904);
        var apart = (start.Year - sy) * 12 + start.Month - sm;
        if (endOfMonth && sd < MonthDays(sy, sm) && (apart % months != 0 || apart == 0))
            whole++;
        var ahead = (BondNumber)AccrualDays(settlement, first, basis, date1904) / normal;
        odd = new OddFirst(frequency, coupons.Count, whole, part, counted, accrued, 1, regular.Count, ahead, years);
        return true;
    }

    /// <summary>The length of a quasi-coupon period: 360 or 365 days by the frequency, for actual days the days of the period.</summary>
    static double OddFirstLength(int start, int end, int basis, int frequency) => basis switch
    {
        1 => end - start,
        3 => 365.0 / frequency,
        _ => 360.0 / frequency,
    };

    /// <summary>
    /// ODDFPRICE: the redemption discounted over all periods, the first coupon by its days over the periods to it, the
    /// coupons after the first coupon date each over its own periods, less the interest accrued; added in this order
    /// (measured: all 1,485 prices of the question files agree to the last digit). A power beyond the doubles is NaN.
    /// </summary>
    static double OddFirstPrice(in OddFirst odd, double rate, double yield, double redemption)
    {
        var f = odd.Frequency;
        var coupon = (BondNumber)100 * rate / f;
        var v = 1 + (BondNumber)yield / f;
        var toFirst = (BondNumber)odd.Whole + odd.Part;
        var power = BondPower(v, toFirst);
        var last = BondPower(v, odd.After + toFirst);
        if (!double.IsFinite(power) || power == 0 || !double.IsFinite(last) || last == 0)
            return double.NaN;
        BondNumber coupons = 0;
        for (var k = 1; k <= odd.After; k++)
        {
            var discount = BondPower(v, k + toFirst);
            if (!double.IsFinite(discount) || discount == 0)
                return double.NaN;
            coupons += coupon / discount;
        }
        return (BondNumber)redemption / last + coupon * odd.Counted / odd.Length / power + coupons - coupon * odd.Accrued / odd.Length;
    }

    /// <summary>
    /// ODDFYIELD: the yield at which ODDFPRICE gives the price, found with YIELD's steps. Measured with 1,056 yields over
    /// every frequency and basis, short and long first periods, also of prices far from par and of yields below 0:
    /// <list type="bullet">
    /// <item>The first guess is YIELD's, with the price against 100 and YIELD's years from the settlement to the
    /// maturity (measured: the yields Excel gives without a step).</item>
    /// <item>The slope is not ODDFPRICE's: it is YIELD's for as many coupons as there are coupon dates from the
    /// settlement to the maturity, the first discounted over the days from the settlement to the first coupon date in
    /// periods of the settlement's quasi-coupon period (measured: with it 910 of the 1,056 yields agree to the last
    /// digit and the others within 2E-14; with ODDFPRICE's own slope 256 do). So with a long first period the steps
    /// may swing about the yield and take long, or never end.</item>
    /// <item>Each step is the price less the given price over the slope; the guess the step was found at is the yield
    /// once the step is below 1E-10 in size, and after 100 steps the guess as it stands; but a step below 1E-10 at the
    /// 100th guess is #NUM! (measured: ODDFYIELD(43329,43464,43259,43373,0,119.3,100,4,0) stops at the 99th guess
    /// with -0.27497775536967856, with a price of 119.6 at the 100th and is #NUM!, with 119.8 it does not stop and is
    /// -0.28126009038842503).</item>
    /// <item>A price that cannot be found on the way is #NUM!.</item>
    /// </list>
    /// </summary>
    static double OddFirstYield(in OddFirst odd, double rate, double price, double redemption)
    {
        BondNumber t = odd.Years;
        var guess = 4 * (t * rate * 100 + (100 - (BondNumber)price)) / ((2 * t * price + 200 * t) + ((BondNumber)price - 100));
        for (var i = 0; i < 100; i++)
        {
            var value = OddFirstPrice(odd, rate, guess, redemption);
            if (!double.IsFinite(value) || !PriceSlope(odd.Frequency, odd.Remaining, odd.Ahead, rate, guess, redemption, out var slope))
                return double.NaN;
            var step = ((BondNumber)value - price) / slope;
            if (!double.IsFinite(step))
                return double.NaN;
            if (Math.Abs(step) < 1E-10)
                return i == 99 ? double.NaN : guess;
            guess -= step;
        }
        return guess;
    }
}

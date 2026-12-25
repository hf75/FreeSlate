namespace FreeSlate.Xlsx.Calc;

// Money over time: loans, investments, depreciation, securities.
static partial class Functions
{
    static void RegisterFinancial()
    {
        Set("PV", static (ref Args a) =>
        {
            var (rate, periods, payment, future, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4));
            if (a.Failed)
                return a.Failure;
            // A rate that counts as nothing is no interest at all (measured: EXP(-740) is, -EXP(-740) is not).
            if (Arithmetic.IsNothing(rate))
                return Value.Of(-(future + payment * periods));
            var growth = FinanceMath.Power(1 + rate, periods);
            if (double.IsNaN(growth))
                return Value.BadNumber;
            if (growth == 0 || double.IsNegativeInfinity(growth))
                return Value.DivisionByZero;
            var annuity = (growth - 1) / rate * (Arithmetic.IsNothing(type) ? 1 : 1 + rate) * payment;
            return Value.Of(-(future + annuity) / growth);
        });
        Set("FV", static (ref Args a) =>
        {
            var (rate, periods, payment, present, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4));
            if (a.Failed)
                return a.Failure;
            if (Arithmetic.IsNothing(rate))
                return Value.Of(-(present + payment * periods));
            var growth = FinanceMath.Power(1 + rate, periods);
            if (double.IsNaN(growth))
                return Value.BadNumber;
            if (double.IsNegativeInfinity(growth))
                return Value.DivisionByZero;
            var annuity = (growth - 1) / rate * (Arithmetic.IsNothing(type) ? 1 : 1 + rate) * payment;
            return Value.Of(-(present * growth + annuity));
        });
        Set("NPER", static (ref Args a) =>
        {
            var (rate, payment, present, future, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4));
            if (a.Failed)
                return a.Failure;
            if (Arithmetic.IsNothing(rate))
                return Arithmetic.TooSmall(payment) ? Value.DivisionByZero : Value.Of(-(present + future) / payment);
            var paid = payment * (Arithmetic.IsNothing(type) ? 1 : 1 + rate);
            var ratio = (paid - future * rate) / (paid + present * rate);
            if (!(ratio > 0))
                return Value.BadNumber;
            // No logarithm of a rate of -100% or less (measured: NPER(-1,-100,1000) is #NUM!).
            var step = FinanceMath.Ln(1 + rate);
            if (!double.IsFinite(step))
                return Value.BadNumber;
            if (step == 0)
                return Value.DivisionByZero;
            return Value.Of(FinanceMath.Ln(ratio) / step);
        });
        Set("PMT", static (ref Args a) =>
        {
            var (rate, periods, present, future, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4));
            if (a.Failed)
                return a.Failure;
            return Payment(rate, periods, present, future, type != 0, out var payment) is { } failure ? Value.Fail(failure) : Value.Of(payment);
        });
        Set("IPMT", static (ref Args a) => PaymentPart(ref a, interest: true));
        Set("PPMT", static (ref Args a) => PaymentPart(ref a, interest: false));
        Set("ISPMT", static (ref Args a) =>
        {
            var (rate, period, periods, present) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3));
            if (a.Failed)
                return a.Failure;
            if (periods == 0)
                return Value.DivisionByZero;
            // Measured: the difference of the periods first, then the value, the rate and the division, in this order.
            var interest = (period - periods) * present * rate / periods;
            return Value.Of(Arithmetic.TooSmall(interest) ? 0 : interest);
        });
        Set("CUMIPMT", static (ref Args a) => Cumulative(ref a, interest: true));
        Set("CUMPRINC", static (ref Args a) => Cumulative(ref a, interest: false));
        Set("RATE", static (ref Args a) =>
        {
            var (periods, payment, present, future, type, guess) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4), a.Number(5, 0.1));
            if (a.Failed)
                return a.Failure;
            // A guess of -100% or less is no rate at all (measured: -1 and -1.5 are #VALUE!, -0.99 is tried).
            if (guess <= -1)
                return Value.Fail(CellError.Value);
            return Rate(periods, payment, present, future, !Arithmetic.IsNothing(type), guess) is { } rate ? Value.Of(rate) : Value.BadNumber;
        });
        RegisterCashFlows();
        RegisterRates();
    }

    /// <summary>
    /// IPMT and PPMT: the interest in a payment, and what is left of it for the debt. The period may be broken; it must
    /// be at least 1 and below the number of periods plus 1 (measured: 10.5 of 10 periods is answered, 11 is #NUM!).
    /// With payments at the beginning the first holds no interest, and that is answered before anything else is
    /// looked at (IPMT(-1,1,10,1000,0,1) is 0, where -1 is no rate for any other period). Each part is found on its
    /// own and not as the payment less the other: measured, both keep their digits where the other is all of the
    /// payment, for rates of 1E-16 and of 1E+200 alike.
    /// </summary>
    static Value PaymentPart(ref Args a, bool interest)
    {
        var (rate, period, periods, present, future, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4), a.Number(5));
        if (a.Failed)
            return a.Failure;
        if (period < 1 || period >= periods + 1)
            return Value.BadNumber;
        var beginning = type != 0;
        if (interest && beginning && period == 1)
            return Value.Zero;
        if (Payment(rate, periods, present, future, beginning, out var payment) is { } failure)
            return Value.Fail(failure);
        if (beginning && period == 1)
            return Value.Of(payment);
        return Value.Of(interest ? Interest(rate, period, periods, present, future, beginning) : Repayment(rate, period, periods, present, future, beginning));
    }

    /// <summary>
    /// The interest in the payment of a period: the rate on what is owed after the period before, which is what the
    /// payments still to come are worth then, less the future value; with payments at the beginning it is paid a
    /// period later, and worth a period's interest less.
    /// </summary>
    static double Interest(double rate, double period, double periods, double present, double future, bool beginning)
    {
        if (rate == 0)
            return 0;
        var step = FinanceMath.Log1p(rate);
        var all = -FinanceMath.Expm1(-periods * step);
        var left = -FinanceMath.Expm1(-(periods - period + 1) * step);
        var interest = -rate * ((present + future) * left / all - future);
        if (beginning)
            interest /= 1 + rate;
        return Arithmetic.TooSmall(interest) ? 0 : interest;
    }

    /// <summary>The repayment in the payment of a period: the first repayment, grown by the rate for each period since.</summary>
    static double Repayment(double rate, double period, double periods, double present, double future, bool beginning)
    {
        if (rate == 0)
            return -(present + future) / periods;
        var step = FinanceMath.Log1p(rate);
        var all = -FinanceMath.Expm1(-periods * step);
        var later = FinanceMath.Exp(-(periods - period + 1) * step);
        var repayment = -(present + future) * rate * later / all;
        if (beginning)
            repayment /= 1 + rate;
        return Arithmetic.TooSmall(repayment) ? 0 : repayment;
    }

    /// <summary>
    /// CUMIPMT and CUMPRINC: the interest, or the repayment, of the payments from one period to another of a loan. All
    /// arguments are numbers (TRUE is #VALUE!); rate, periods and present value must be positive, the type 0 or 1
    /// exactly. The first period counts from the next whole one, the last up to the one before (measured: from 1.5 to
    /// 5.5 is from 2 to 5), but the bounds are checked as written: from 2.5 to 2.7 is no period at all and 0. The
    /// interest is the payments less the repayments, and loses its digits to that where the rate is near zero
    /// (measured: CUMIPMT(1E-300,10,1000,2,5,0) is 0).
    /// </summary>
    static Value Cumulative(ref Args a, bool interest)
    {
        var (rate, periods, present, first, last, type) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4), a.Number(5));
        if (a.Failed)
            return a.Failure;
        if (rate <= 0 || periods <= 0 || present <= 0 || first < 1 || last < first || last > periods || type is not (0 or 1))
            return Value.BadNumber;
        var beginning = type == 1;
        if (Payment(rate, periods, present, 0, beginning, out var payment) is { } failure)
            return Value.Fail(failure);
        var (repaid, count) = (0.0, 0.0);
        for (var period = Math.Ceiling(first); period <= Math.Floor(last); period++)
        {
            repaid += beginning && period == 1 ? payment : Repayment(rate, period, periods, present, 0, beginning);
            count++;
        }
        return Value.Of(interest ? count * payment - repaid : repaid);
    }

    /// <summary>
    /// RATE: the rate at which the present value, the payments and the future value come to nothing, as in
    /// pv * (1 + rate)^nper + pmt * (1 + rate * type) * ((1 + rate)^nper - 1) / rate + fv = 0. Measured, Excel finds it
    /// with the secant method: from the guess and a second rate 0.001 below it where the sum is positive there, above
    /// it where it is not, each next rate is where the line through the last two sums crosses zero. It stops at a rate
    /// that moved less than 1E-7 and whose sum is within 1E-7 of zero. After 200 steps it takes the last rate if that
    /// moved less than 1E-7 and its sum is within 1E-4 of zero, and fails otherwise; it fails too where the sum cannot be
    /// calculated or the rate found is -99.99999% or less, though it may go below that on the way (measured: RATE(10,0,1000,-1)
    /// finds its rate so). Where two sums are the same, the earlier rate is moved up by 0.001 and its sum taken anew.
    /// Where the answer is zero the sums near it are lost in rounding,
    /// and Excel's answers there are some rate within about 1E-8 of zero: these are met only where every digit of
    /// every step is calculated as Excel does.
    /// </summary>
    static double? Rate(double periods, double payment, double present, double future, bool beginning, double guess)
    {
        var previous = guess;
        var before = Balance(guess, periods, payment, present, future, beginning);
        var rate = guess - (before > 0 ? 0.001 : -0.001);
        var now = Balance(rate, periods, payment, present, future, beginning);
        for (var step = 1; ; step++)
        {
            if (now == before)
            {
                previous += 0.001;
                before = Balance(previous, periods, payment, present, future, beginning);
            }
            var next = rate - now * (rate - previous) / (now - before);
            if (!double.IsFinite(next))
                return null;
            var after = Balance(next, periods, payment, present, future, beginning);
            if (double.IsNaN(after))
                return null;
            if (Math.Abs(next - rate) < 1E-7 && Math.Abs(after) < (step == 200 ? 1E-4 : 1E-7))
                return next > -0.9999999 ? next : null;
            if (step == 200)
                return null;
            (previous, before, rate, now) = (rate, now, next, after);
        }
    }

    /// <summary>What is left at the end at a rate: the present value grown, the payments grown, and the future value.</summary>
    static double Balance(double rate, double periods, double payment, double present, double future, bool beginning)
    {
        if (rate == 0)
            return present + payment * periods + future;
        var growth = FinanceMath.Power(1 + rate, periods);
        return present * growth + (growth - 1) / rate * (beginning ? 1 + rate : 1) * payment + future;
    }

    /// <summary>
    /// The payment of an annuity, as PMT and the functions built on it calculate it; the error where there is none.
    /// Unlike PV and FV, PMT keeps its digits for small rates: measured, its results lie within a few units of the last
    /// digit of the true value from 1E-16 to 0.3, so the growth is found through logarithms of 1 + rate and powers of e
    /// less one. Excel's own digits come from a way of calculating not found: this one meets them in about two of three
    /// questions and is a unit or a few of the last digit away in the others.
    /// </summary>
    static CellError? Payment(double rate, double periods, double present, double future, bool beginning, out double payment)
    {
        payment = 0;
        if (rate == 0)
        {
            if (periods == 0)
                return CellError.Number;
            payment = -(present + future) / periods;
            return null;
        }
        if (rate <= -1)
            return CellError.Number;
        var x = periods * FinanceMath.Log1p(rate);
        // What a payment at the end of each period is worth now, per unit paid: 1 - (1 + rate)^-periods over the rate.
        var discount = -FinanceMath.Expm1(-x);
        if (discount == 0 || !double.IsFinite(discount) || Arithmetic.TooSmall(rate))
            return CellError.Number;
        payment = (present + future) * rate / discount - future * rate;
        if (beginning)
            payment /= 1 + rate;
        payment = -payment;
        return double.IsFinite(payment) ? null : CellError.Number;
    }
}

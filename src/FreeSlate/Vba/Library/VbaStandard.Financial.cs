namespace FreeSlate.Vba.Library;

/// <summary>
/// The financial functions, from the equation they all solve: what is lent now, the payments and the balance at the end are worth nothing together,
/// pv · q^n + pmt · (1 + r · due) · (q^n − 1) / r + fv = 0 with q = 1 + r (measured: tests/corpus/xlsx/questions/vba/08-math; what is found by trying, Rate and
/// IRR, may differ in the last digits).
/// </summary>
static partial class VbaStandard
{
    static void DescribeFinancial(VbaModuleBuilder m)
    {
        m.Function("SLN(Cost As Double, Salvage As Double, Life As Double) As Double", a => D(a, 2) is not 0 and var life ? (D(a, 0) - D(a, 1)) / life : throw VbaErrors.Invalid(), "The depreciation of a thing for one period, the same for all.");
        m.Function("SYD(Cost As Double, Salvage As Double, Life As Double, Period As Double) As Double", a =>
        {
            var (cost, salvage, life, period) = (D(a, 0), D(a, 1), D(a, 2), D(a, 3));
            if (salvage < 0 || period > life || period <= 0)
                throw VbaErrors.Invalid();
            return (cost - salvage) / (life * (life + 1)) * (life + 1 - period) * 2;
        }, "The depreciation of a thing for a period by the sum of the years' digits.");
        m.Function("DDB(Cost As Double, Salvage As Double, Life As Double, Period As Double, [Factor]) As Double", Declining, "The depreciation of a thing for a period by a declining balance.");
        m.Function("IPmt(Rate As Double, Per As Double, NPer As Double, PV As Double, [FV], [Due]) As Double", a => Interest(a), "The interest in a payment.");
        m.Function("PPmt(Rate As Double, Per As Double, NPer As Double, PV As Double, [FV], [Due]) As Double", a =>
        {
            var interest = Interest(a);
            return Payment(D(a, 0), D(a, 2), D(a, 3), Double(a, 4), Due(a, 5)) - interest;
        }, "The principal in a payment.");
        m.Function("Pmt(Rate As Double, NPer As Double, PV As Double, [FV], [Due]) As Double", a => Payment(D(a, 0), D(a, 1), D(a, 2), Double(a, 3), Due(a, 4)), "The payment that pays a loan back.");
        m.Function("PV(Rate As Double, NPer As Double, Pmt As Double, [FV], [Due]) As Double", a =>
        {
            var (rate, count, payment, end) = (D(a, 0), D(a, 1), D(a, 2), Double(a, 3));
            if (rate == 0)
                return -end - payment * count;
            var growth = Math.Pow(1 + rate, count);
            return -(end + payment * (1 + rate * Due(a, 4)) * ((growth - 1) / rate)) / growth;
        }, "What payments are worth now.");
        m.Function("FV(Rate As Double, NPer As Double, Pmt As Double, [PV], [Due]) As Double", a => Balance(D(a, 0), D(a, 1), D(a, 2), Double(a, 3), Due(a, 4)), "What payments are worth at the end.");
        m.Function("NPer(Rate As Double, Pmt As Double, PV As Double, [FV], [Due]) As Double", a =>
        {
            var (rate, payment, now, end) = (D(a, 0), D(a, 1), D(a, 2), Double(a, 3));
            if (rate <= -1)
                throw VbaErrors.Invalid();
            if (rate == 0)
                return payment == 0 ? throw VbaErrors.Invalid() : -(now + end) / payment;
            var paid = payment * (1 + rate * Due(a, 4)) / rate;
            var (above, below) = (paid - end, paid + now);
            if (above < 0 && below < 0)
                (above, below) = (-above, -below);
            return above > 0 && below > 0 ? (Math.Log(above) - Math.Log(below)) / Math.Log(1 + rate) : throw VbaErrors.Invalid();
        }, "How many payments pay a loan back.");
        m.Function("Rate(NPer As Double, Pmt As Double, PV As Double, [FV], [Due], [Guess]) As Double", a =>
        {
            var (count, payment, now, end, due) = (D(a, 0), D(a, 1), D(a, 2), Double(a, 3), Due(a, 4));
            if (count <= 0)
                throw VbaErrors.Invalid();
            return Solve(rate => -Balance(rate, count, payment, now, due) + end, Double(a, 5, 0.1));
        }, "The interest of a loan for one period.");
        m.Function("IRR(ValueArray() As Double, [Guess]) As Double", a =>
        {
            var values = Amounts(a, 0);
            if (!System.Array.Exists(values, v => v > 0) || !System.Array.Exists(values, v => v < 0))
                throw VbaErrors.Invalid();
            // What is left of the smallest digits is measured by the size of the amounts.
            var size = values.Max(Math.Abs);
            return Solve(rate => Worth(rate, values) / size, Double(a, 1, 0.1));
        }, "The interest at which amounts are worth nothing together.");
        m.Function("MIRR(ValueArray() As Double, FinanceRate As Double, ReinvestRate As Double) As Double", a =>
        {
            var values = Amounts(a, 0);
            var (finance, reinvest) = (D(a, 1), D(a, 2));
            if (finance == -1 || reinvest == -1 || values.Length < 2)
                throw VbaErrors.Invalid();
            var spent = Worth(finance, [.. values.Select(v => Math.Min(v, 0))]);
            if (spent == 0)
                throw VbaErrors.Raise(VbaErrors.DivisionByZero);
            var earned = Worth(reinvest, [.. values.Select(v => Math.Max(v, 0))]);
            var ratio = -earned * Math.Pow(1 + reinvest, values.Length) / (spent * (1 + finance));
            return ratio < 0 ? throw VbaErrors.Invalid() : Math.Pow(ratio, 1.0 / (values.Length - 1)) - 1;
        }, "The interest of amounts, those spent financed at one rate and those earned reinvested at another.");
        m.Function("NPV(Rate As Double, ValueArray() As Double) As Double", a => D(a, 0) != -1 ? Worth(D(a, 0), Amounts(a, 1)) : throw VbaErrors.Invalid(), "What amounts at the ends of periods are worth now.");
    }

    static double D(in VbaArguments a, int index) => a[index].Number;

    /// <summary>1 where payments are due at the beginning of a period.</summary>
    static double Due(in VbaArguments a, int index) => Double(a, index) != 0 ? 1 : 0;

    static double Balance(double rate, double count, double payment, double now, double due)
    {
        if (rate == 0)
            return -now - payment * count;
        var growth = Math.Pow(1 + rate, count);
        return -now * growth - payment / rate * (1 + rate * due) * (growth - 1);
    }

    static double Payment(double rate, double count, double now, double end, double due)
    {
        if (count == 0)
            throw VbaErrors.Invalid();
        if (rate == 0)
            return (-end - now) / count;
        var growth = Math.Pow(1 + rate, count);
        return (-end - now * growth) / ((1 + rate * due) * (growth - 1)) * rate;
    }

    static double Interest(in VbaArguments a)
    {
        var (rate, period, count, now, end, due) = (D(a, 0), D(a, 1), D(a, 2), D(a, 3), Double(a, 4), Due(a, 5));
        if (period <= 0 || period >= count + 1)
            throw VbaErrors.Invalid();
        if (due != 0 && period == 1)
            return 0;
        // The balance before the payment bears the interest.
        var payment = Payment(rate, count, now, end, due);
        return due != 0 ? (Balance(rate, period - 2, payment, now, 1) - payment) * rate : Balance(rate, period - 1, payment, now, 0) * rate;
    }

    static VbaValue Declining(VbaArguments a)
    {
        var (cost, salvage, life, period, factor) = (D(a, 0), D(a, 1), D(a, 2), D(a, 3), Double(a, 4, 2));
        if (factor <= 0 || salvage < 0 || period <= 0 || period > life)
            throw VbaErrors.Invalid();
        if (cost <= 0)
            return 0.0;
        var share = Math.Min(factor / life, 1);
        var left = cost * Math.Pow(1 - share, period - 1);
        return Math.Max(0, Math.Min(left * share, left - salvage));
    }

    static double[] Amounts(in VbaArguments a, int index)
    {
        var array = a[index].AsArray ?? throw VbaErrors.Mismatch();
        if (array.Rank != 1)
            throw VbaErrors.Invalid();
        var amounts = new double[array.Length];
        for (var i = 0; i < amounts.Length; i++)
            amounts[i] = a.Region.ToDouble(array.Get(i));
        return amounts;
    }

    /// <summary>What amounts at the ends of the periods to come are worth now.</summary>
    static double Worth(double rate, double[] amounts)
    {
        var (sum, growth) = (0.0, 1.0);
        foreach (var amount in amounts)
        {
            growth *= 1 + rate;
            sum += amount / growth;
        }
        return sum;
    }

    /// <summary>The rate at which a function is 0, from a guess on along its secants; error 5 where it is not found in forty steps.</summary>
    static double Solve(Func<double, double> f, double guess)
    {
        if (guess <= -1)
            throw VbaErrors.Invalid();
        var (x0, x1) = (guess, guess + (guess == 0 ? 0.01 : guess * 0.01));
        var (y0, y1) = (f(x0), f(x1));
        for (var i = 0; i < 40; i++)
        {
            if (!double.IsFinite(y1) || y1 == y0)
                break;
            var next = x1 - y1 * (x1 - x0) / (y1 - y0);
            // Below -1 there are no rates: half the way there.
            if (next <= -1)
                next = (x1 - 1) / 2;
            if (Math.Abs(next - x1) <= 1e-14 * Math.Max(1, Math.Abs(next)))
                return next;
            (x0, y0, x1) = (x1, y1, next);
            y1 = f(x1);
            if (y1 == 0)
                return x1;
        }
        throw VbaErrors.Invalid();
    }
}

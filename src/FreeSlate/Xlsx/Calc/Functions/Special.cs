namespace FreeSlate.Xlsx.Calc;

// The gamma and error functions the distributions are built on.
static partial class Functions
{
    static void RegisterSpecial()
    {
        // Zero and the whole numbers below it are poles (#NUM!), as is everything from 171.625 on, where the result
        // no longer fits; a number too near to zero to divide by is #DIV/0! (measured: GAMMA(EXP(-740))). Far below
        // zero the result is too small for a number and 0 (measured: GAMMA(-171.5)).
        Set("GAMMA", static (ref Args a) =>
        {
            var x = a.Number(0);
            if (x != 0 && Arithmetic.TooSmall(x))
                return Value.DivisionByZero;
            return SpecialMath.Flush(SpecialMath.Gamma(x));
        });
        Set("GAMMALN", static (ref Args a) => LogGammaOf(a.Number(0)));
        Set("GAMMALN.PRECISE", static (ref Args a) => LogGammaOf(a.Number(0)));
        // ERF with two limits is the difference of the two, as Excel's minus forms it (measured: ERF(x,y) and
        // ERF(y)-ERF(x) agree to the last digit). A limit left empty is #N/A, not 0 (measured: ERF(1,) and ERF(,1)).
        Set("ERF", static (ref Args a) =>
        {
            if (!a.Has(0) || a.Count > 1 && !a.Has(1))
                return Value.NA;
            var lower = a.Number(0);
            if (!a.Has(1))
                return SpecialMath.Flush(SpecialMath.Erf(lower));
            var upper = a.Number(1);
            return SpecialMath.Flush(Arithmetic.Subtract(SpecialMath.Flush(SpecialMath.Erf(upper)), SpecialMath.Flush(SpecialMath.Erf(lower))));
        });
        Set("ERF.PRECISE", static (ref Args a) => SpecialMath.Flush(SpecialMath.Erf(a.Number(0))));
        Set("ERFC", static (ref Args a) => SpecialMath.Flush(SpecialMath.Erfc(a.Number(0))));
        Set("ERFC.PRECISE", static (ref Args a) => SpecialMath.Flush(SpecialMath.Erfc(a.Number(0))));
    }

    /// <summary>GAMMALN for numbers above zero up to 2.55E305, Cody's limit, beyond which it is #NUM! (measured:
    /// GAMMALN(2.55E305) is 1.7906725941420035E308, GAMMALN(2.56E305) #NUM!).</summary>
    static Value LogGammaOf(double x)
    {
        if (x <= 0 || x > 2.55e305)
            return Value.BadNumber;
        return SpecialMath.LogGamma(x);
    }
}

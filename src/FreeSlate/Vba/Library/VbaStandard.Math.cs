namespace FreeSlate.Vba.Library;

/// <summary>The functions of mathematics (measured: tests/corpus/xlsx/questions/vba/04-rounding, 08-math).</summary>
static partial class VbaStandard
{
    static void DescribeMath(VbaModuleBuilder m)
    {
        m.Function("Abs(Number)", a => Magnitude(a[0], a.Region), "A number without its sign.");
        m.Function("Atn(Number As Double) As Double", a => Math.Atan(a[0].Number), "The angle of a tangent.");
        m.Function("Cos(Number As Double) As Double", a => Math.Cos(Angle(a)), "The cosine of an angle.");
        m.Function("Exp(Number As Double) As Double", a => Math.Exp(a[0].Number) is var power && double.IsFinite(power) ? power : throw VbaErrors.Overflowed(), "The base of the natural logarithms to a power.");
        m.Function("Log(Number As Double) As Double", a => a[0].Number is > 0 and var number ? Math.Log(number) : throw VbaErrors.Invalid(), "The natural logarithm of a number.");
        m.Sub("Randomize([Number])", a => a.Machine.Random.Mix(a.Has(0) ? a.Region.ToDouble(a[0]) : Math.Floor(a.Region.Now().TimeOfDay.TotalSeconds * 128) / 128), "Lets Rnd begin anew.");
        m.Function("Rnd([Number]) As Single", a => VbaValue.Single(a.Has(0) ? a.Machine.Random.Next(a.Region.ToSingle(a[0])) : a.Machine.Random.Next()), "A number by chance from 0 to less than 1.");
        m.Function("Sin(Number As Double) As Double", a => Math.Sin(Angle(a)), "The sine of an angle.");
        m.Function("Sqr(Number As Double) As Double", a => a[0].Number is >= 0 and var number ? Math.Sqrt(number) : throw VbaErrors.Invalid(), "The square root of a number.");
        m.Function("Tan(Number As Double) As Double", a => Math.Tan(Angle(a)), "The tangent of an angle.");
        m.Function("Sgn(Number)", a => a[0].kind switch
        {
            VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
            VbaKind.Error or VbaKind.Array => throw VbaErrors.Mismatch(),
            _ => VbaValue.Integer((short)Math.Sign(a.Region.ToDouble(a[0]))),
        }, "The sign of a number: -1, 0 or 1.");
        m.Function("Round(Number, [NumDigitsAfterDecimal As Long = 0])", a => Rounded(a[0], Long(a, 1), a.Region), "A number with so many decimals, a 5 rounded to the even neighbor.");
    }

    /// <summary>An angle, which the processor takes up to 2^63 (measured: Sin(1E+300) is an error).</summary>
    static double Angle(in VbaArguments a) => a[0].Number is > -9223372036854775808.0 and < 9223372036854775808.0 and var angle ? angle : throw VbaErrors.Invalid();

    static VbaValue Magnitude(in VbaValue value, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Null or VbaKind.Byte:
                return value;
            case VbaKind.Empty:
                return VbaValue.Integer(0);
            case VbaKind.Integer or VbaKind.Boolean:
                return VbaValue.Integer(VbaConvert.Integer(Math.Abs(value.bits)));
            case VbaKind.Long:
                return VbaValue.Long(VbaConvert.Long(Math.Abs(value.bits)));
            case VbaKind.LongLong:
                return value.bits == long.MinValue ? throw VbaErrors.Overflowed() : VbaValue.LongLong(Math.Abs(value.bits));
            case VbaKind.Currency:
                return value.bits == long.MinValue ? throw VbaErrors.Overflowed() : VbaValue.Currency(Math.Abs(value.bits));
            case VbaKind.Decimal:
                return VbaValue.Decimal(Math.Abs(value.DecimalValue));
            case VbaKind.Single:
                return VbaValue.Single((float)Math.Abs(value.Number));
            case VbaKind.Double:
                return VbaValue.Double(Math.Abs(value.Number));
            case VbaKind.Date:
                return VbaValue.Date(Math.Abs(value.Number));
            case VbaKind.String:
                return VbaValue.Double(Math.Abs(region.ParseDouble(value.Characters)));
            default:
                throw VbaErrors.Mismatch();
        }
    }

    /// <summary>
    /// Round: whole numbers stay as they are; a Double is rounded by its product with the power of ten: 2.675 has a product of 267.5, so that
    /// Round(2.675, 2) is 2.68, and Round(1.005, 2) is 1.
    /// </summary>
    static VbaValue Rounded(in VbaValue value, int digits, VbaRegion region)
    {
        if (digits is < 0 or > 22)
            throw VbaErrors.Invalid();
        switch (value.kind)
        {
            case VbaKind.Null or VbaKind.Integer or VbaKind.Long or VbaKind.Byte or VbaKind.LongLong:
                return value;
            case VbaKind.Empty:
                return VbaValue.Integer(0);
            case VbaKind.Boolean:
                return VbaValue.Integer((short)value.bits);
            case VbaKind.Double:
                return VbaValue.Double(Near(value.Number, digits));
            case VbaKind.Single:
                return VbaValue.Single((float)Near(value.Number, digits));
            case VbaKind.Date:
                return VbaValue.Date(Near(value.Number, digits));
            case VbaKind.String:
                return VbaValue.Double(Near(region.ParseDouble(value.Characters), digits));
            case VbaKind.Currency:
                return VbaValue.Currency(VbaConvert.Currency(decimal.Round(VbaConvert.FromCurrency(value.bits), Math.Min(digits, 4), MidpointRounding.ToEven)));
            case VbaKind.Decimal:
                return VbaValue.Decimal(decimal.Round(value.DecimalValue, digits, MidpointRounding.ToEven));
            default:
                throw VbaErrors.Mismatch();
        }
    }

    static double Near(double number, int digits)
    {
        var power = Powers[digits];
        var product = number * power;
        // What rounds to nothing is 0, not the -0 of a number below it, which would be written with its sign (measured).
        return double.IsFinite(product) ? Math.Round(product, MidpointRounding.ToEven) / power + 0.0 : number;
    }

    /// <summary>The powers of ten a double holds exactly.</summary>
    static readonly double[] Powers = [1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22];
}

/// <summary>
/// The numbers Rnd gives. Each comes from the one before, x · 1140671485 + 12820163 modulo 2^24, as Microsoft documents it (KB 231847, "RND and RANDOMIZE
/// alternatives"); what a negative number and Randomize make of x is measured (tests/corpus/xlsx/questions/vba/08-math).
/// </summary>
sealed class RandomNumbers
{
    const int First = 327680;

    int x = First;

    public float Next()
    {
        x = (int)((x * 1140671485L + 12820163) & 0xFFFFFF);
        return x / 16777216f;
    }

    /// <summary>Rnd(0) gives the last number again, Rnd of a negative one begins with that.</summary>
    public float Next(float number)
    {
        if (number > 0)
            return Next();
        if (number == 0)
            return x / 16777216f;
        var bits = BitConverter.SingleToUInt32Bits(number);
        x = (int)((bits + (bits >> 24)) & 0xFFFFFF);
        return Next();
    }

    /// <summary>Randomize: the upper half of the number's bits goes into the upper two bytes of x; the lowest stays.</summary>
    public void Mix(double number)
    {
        var upper = (uint)(BitConverter.DoubleToInt64Bits(number) >> 32);
        x = (int)(((upper & 0xFFFF) ^ (upper >> 16)) << 8 | (uint)x & 0xFF);
    }
}

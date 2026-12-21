using System.Globalization;

namespace FreeSlate.Xlsx.Calc;

// CONVERT: a measure in another unit.
static partial class Functions
{
    static void RegisterUnits()
    {
        Set("CONVERT", static (ref Args a) => Units.Convert(ref a));
    }
}

/// <summary>
/// The units CONVERT knows, by the names Microsoft's documentation gives them (case counts: "m" is a metre, "M" nothing),
/// and how it converts. Each unit has a factor to the base unit of its kind; the bases are the ones Excel's own last
/// digits show (grams, ångströms, seconds, pascals, dynes, ergs, watts, gauss, litres, square ångströms, bits, metres
/// per second), and every factor is Excel's answer to CONVERT(1, unit, base). A measure goes from one unit to another
/// as (x · from) / to, then times ten to the difference of the prefixes' powers and two to the difference of the binary
/// prefixes' (measured: CONVERT(0.1,"lbm","g") is 45.35923700000001, CONVERT(3.7,"mi","m") 5954.5728,
/// CONVERT(1/3,"ft","in") 4, CONVERT(45678.9,"Ys","zsec") 4.5678899999999996E+49).
/// </summary>
static class Units
{
    enum Kind : byte { Weight, Distance, Time, Pressure, Force, Energy, Power, Magnetism, Temperature, Volume, Area, Information, Speed }

    /// <summary>
    /// Which prefixes a unit takes: none, the decimal ones (k, m, da or e for ten, ...), these squared or cubed (km2 is
    /// a million m2), or the decimal and the binary ones (ki, Mi, ... up to Yi; only bits and bytes).
    /// </summary>
    enum Prefixes : byte { None, Decimal, Squared, Cubed, Binary }

    enum Scale : byte { None, Celsius, Fahrenheit, Kelvin, Rankine, Reaumur }

    readonly record struct Unit(Kind Kind, double Factor, Prefixes Prefixes, Scale Scale = Scale.None);

    /// <summary>A unit as a name stands for it: the unit, the power of ten and the power of two of its prefix.</summary>
    readonly record struct Reading(Unit Unit, int Ten, int Two);

    static readonly Dictionary<string, Unit> Table = new(StringComparer.Ordinal)
    {
        // Weight, in grams
        ["g"] = new(Kind.Weight, 1, Prefixes.Decimal),
        ["sg"] = new(Kind.Weight, 14593.902937206363, Prefixes.None),
        ["lbm"] = new(Kind.Weight, 453.59237, Prefixes.None),
        ["u"] = new(Kind.Weight, 1.660538782e-24, Prefixes.Decimal),
        ["ozm"] = new(Kind.Weight, 28.349523125, Prefixes.None),
        ["grain"] = new(Kind.Weight, 0.06479891, Prefixes.None),
        ["cwt"] = new(Kind.Weight, 45359.237, Prefixes.None),
        ["shweight"] = new(Kind.Weight, 45359.237, Prefixes.None),
        ["uk_cwt"] = new(Kind.Weight, 50802.34544, Prefixes.None),
        ["lcwt"] = new(Kind.Weight, 50802.34544, Prefixes.None),
        ["hweight"] = new(Kind.Weight, 50802.34544, Prefixes.None),
        ["stone"] = new(Kind.Weight, 6350.29318, Prefixes.None),
        ["ton"] = new(Kind.Weight, 907184.74, Prefixes.None),
        ["uk_ton"] = new(Kind.Weight, 1016046.9088, Prefixes.None),
        ["LTON"] = new(Kind.Weight, 1016046.9088, Prefixes.None),
        ["brton"] = new(Kind.Weight, 1016046.9088, Prefixes.None),
        // Distance, in ångströms
        ["m"] = new(Kind.Distance, 10000000000, Prefixes.Decimal),
        ["mi"] = new(Kind.Distance, 16093440000000, Prefixes.None),
        ["Nmi"] = new(Kind.Distance, 18520000000000, Prefixes.None),
        ["in"] = new(Kind.Distance, 254000000, Prefixes.None),
        ["ft"] = new(Kind.Distance, 3048000000, Prefixes.None),
        ["yd"] = new(Kind.Distance, 9144000000, Prefixes.None),
        ["ang"] = new(Kind.Distance, 1, Prefixes.Decimal),
        ["ell"] = new(Kind.Distance, 11430000000, Prefixes.None),
        ["ly"] = new(Kind.Distance, 9.4607304725808e+25, Prefixes.Decimal),
        ["parsec"] = new(Kind.Distance, 3.0856775812815533e+26, Prefixes.Decimal),
        ["pc"] = new(Kind.Distance, 3.0856775812815533e+26, Prefixes.Decimal),
        ["Picapt"] = new(Kind.Distance, 3527777.777777778, Prefixes.None),
        ["Pica"] = new(Kind.Distance, 3527777.777777778, Prefixes.None),
        ["pica"] = new(Kind.Distance, 42333333.333333336, Prefixes.None),
        ["survey_mi"] = new(Kind.Distance, 16093472186944.373, Prefixes.None),
        // Time, in seconds
        ["yr"] = new(Kind.Time, 31557600, Prefixes.None),
        ["day"] = new(Kind.Time, 86400, Prefixes.None),
        ["d"] = new(Kind.Time, 86400, Prefixes.None),
        ["hr"] = new(Kind.Time, 3600, Prefixes.None),
        ["mn"] = new(Kind.Time, 60, Prefixes.None),
        ["min"] = new(Kind.Time, 60, Prefixes.None),
        ["sec"] = new(Kind.Time, 1, Prefixes.Decimal),
        ["s"] = new(Kind.Time, 1, Prefixes.Decimal),
        // Pressure, in pascals
        ["Pa"] = new(Kind.Pressure, 1, Prefixes.Decimal),
        ["p"] = new(Kind.Pressure, 1, Prefixes.Decimal),
        ["atm"] = new(Kind.Pressure, 101325, Prefixes.Decimal),
        ["at"] = new(Kind.Pressure, 101325, Prefixes.Decimal),
        ["mmHg"] = new(Kind.Pressure, 133.322, Prefixes.Decimal),
        ["psi"] = new(Kind.Pressure, 6894.757293168362, Prefixes.None),
        ["Torr"] = new(Kind.Pressure, 133.32236842105263, Prefixes.None),
        // Force, in dynes
        ["N"] = new(Kind.Force, 100000, Prefixes.Decimal),
        ["dyn"] = new(Kind.Force, 1, Prefixes.Decimal),
        ["dy"] = new(Kind.Force, 1, Prefixes.Decimal),
        ["lbf"] = new(Kind.Force, 444822.16152605, Prefixes.None),
        ["pond"] = new(Kind.Force, 980.665, Prefixes.Decimal),
        // Energy, in ergs
        ["J"] = new(Kind.Energy, 10000000, Prefixes.Decimal),
        ["e"] = new(Kind.Energy, 1, Prefixes.Decimal),
        ["c"] = new(Kind.Energy, 41840000, Prefixes.Decimal),
        ["cal"] = new(Kind.Energy, 41868000, Prefixes.Decimal),
        ["eV"] = new(Kind.Energy, 1.602176487e-12, Prefixes.Decimal),
        ["ev"] = new(Kind.Energy, 1.602176487e-12, Prefixes.Decimal),
        ["HPh"] = new(Kind.Energy, 26845195376961.73, Prefixes.None),
        ["hh"] = new(Kind.Energy, 26845195376961.73, Prefixes.None),
        ["Wh"] = new(Kind.Energy, 36000000000, Prefixes.Decimal),
        ["wh"] = new(Kind.Energy, 36000000000, Prefixes.Decimal),
        ["flb"] = new(Kind.Energy, 13558179.483314004, Prefixes.None),
        ["BTU"] = new(Kind.Energy, 10550558526.2, Prefixes.None),
        ["btu"] = new(Kind.Energy, 10550558526.2, Prefixes.None),
        // Power, in watts
        ["HP"] = new(Kind.Power, 745.6998715822702, Prefixes.None),
        ["h"] = new(Kind.Power, 745.6998715822702, Prefixes.None),
        ["PS"] = new(Kind.Power, 735.49875, Prefixes.None),
        ["W"] = new(Kind.Power, 1, Prefixes.Decimal),
        ["w"] = new(Kind.Power, 1, Prefixes.Decimal),
        // Magnetism, in gauss
        ["T"] = new(Kind.Magnetism, 10000, Prefixes.Decimal),
        ["ga"] = new(Kind.Magnetism, 1, Prefixes.Decimal),
        // Temperatures: see Temperature.
        ["C"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Celsius),
        ["cel"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Celsius),
        ["F"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Fahrenheit),
        ["fah"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Fahrenheit),
        ["K"] = new(Kind.Temperature, 1, Prefixes.Decimal, Scale.Kelvin),
        ["kel"] = new(Kind.Temperature, 1, Prefixes.Decimal, Scale.Kelvin),
        ["Rank"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Rankine),
        ["Reau"] = new(Kind.Temperature, 1, Prefixes.None, Scale.Reaumur),
        // Volume, in litres
        ["tsp"] = new(Kind.Volume, 0.00492892159375, Prefixes.None),
        ["tspm"] = new(Kind.Volume, 0.005, Prefixes.None),
        ["tbs"] = new(Kind.Volume, 0.01478676478125, Prefixes.None),
        ["oz"] = new(Kind.Volume, 0.0295735295625, Prefixes.None),
        ["cup"] = new(Kind.Volume, 0.2365882365, Prefixes.None),
        ["pt"] = new(Kind.Volume, 0.473176473, Prefixes.None),
        ["us_pt"] = new(Kind.Volume, 0.473176473, Prefixes.None),
        ["uk_pt"] = new(Kind.Volume, 0.56826125, Prefixes.Decimal),
        ["qt"] = new(Kind.Volume, 0.946352946, Prefixes.None),
        ["uk_qt"] = new(Kind.Volume, 1.1365225, Prefixes.None),
        ["gal"] = new(Kind.Volume, 3.785411784, Prefixes.None),
        ["uk_gal"] = new(Kind.Volume, 4.54609, Prefixes.None),
        ["l"] = new(Kind.Volume, 1, Prefixes.Decimal),
        ["L"] = new(Kind.Volume, 1, Prefixes.Decimal),
        ["lt"] = new(Kind.Volume, 1, Prefixes.Decimal),
        ["ang3"] = new(Kind.Volume, 1e-27, Prefixes.Cubed),
        ["ang^3"] = new(Kind.Volume, 1e-27, Prefixes.Cubed),
        ["barrel"] = new(Kind.Volume, 158.987294928, Prefixes.None),
        ["bushel"] = new(Kind.Volume, 35.23907016688, Prefixes.None),
        ["ft3"] = new(Kind.Volume, 28.316846592, Prefixes.None),
        ["ft^3"] = new(Kind.Volume, 28.316846592, Prefixes.None),
        ["in3"] = new(Kind.Volume, 0.016387064, Prefixes.None),
        ["in^3"] = new(Kind.Volume, 0.016387064, Prefixes.None),
        ["ly3"] = new(Kind.Volume, 8.467866646237152e+50, Prefixes.None),
        ["ly^3"] = new(Kind.Volume, 8.467866646237152e+50, Prefixes.None),
        ["m3"] = new(Kind.Volume, 1000, Prefixes.Cubed),
        ["m^3"] = new(Kind.Volume, 1000, Prefixes.Cubed),
        ["mi3"] = new(Kind.Volume, 4168181825440.5796, Prefixes.None),
        ["mi^3"] = new(Kind.Volume, 4168181825440.5796, Prefixes.None),
        ["yd3"] = new(Kind.Volume, 764.554857984, Prefixes.None),
        ["yd^3"] = new(Kind.Volume, 764.554857984, Prefixes.None),
        ["Nmi3"] = new(Kind.Volume, 6352182208000, Prefixes.None),
        ["Nmi^3"] = new(Kind.Volume, 6352182208000, Prefixes.None),
        ["Picapt3"] = new(Kind.Volume, 4.39039566186557e-08, Prefixes.None),
        ["Picapt^3"] = new(Kind.Volume, 4.39039566186557e-08, Prefixes.None),
        ["Pica3"] = new(Kind.Volume, 4.39039566186557e-08, Prefixes.None),
        ["Pica^3"] = new(Kind.Volume, 4.39039566186557e-08, Prefixes.None),
        ["GRT"] = new(Kind.Volume, 2831.6846592, Prefixes.None),
        ["regton"] = new(Kind.Volume, 2831.6846592, Prefixes.None),
        ["MTON"] = new(Kind.Volume, 1132.67386368, Prefixes.None),
        // Area, in square ångströms
        ["uk_acre"] = new(Kind.Area, 4.0468564224e+23, Prefixes.None),
        ["us_acre"] = new(Kind.Area, 4.046872609874252e+23, Prefixes.None),
        ["ang2"] = new(Kind.Area, 1, Prefixes.Squared),
        ["ang^2"] = new(Kind.Area, 1, Prefixes.Squared),
        ["ar"] = new(Kind.Area, 1e+22, Prefixes.Decimal),
        ["ft2"] = new(Kind.Area, 9.290304e+18, Prefixes.None),
        ["ft^2"] = new(Kind.Area, 9.290304e+18, Prefixes.None),
        ["ha"] = new(Kind.Area, 1e+24, Prefixes.None),
        ["in2"] = new(Kind.Area, 6.4516e+16, Prefixes.None),
        ["in^2"] = new(Kind.Area, 6.4516e+16, Prefixes.None),
        ["ly2"] = new(Kind.Area, 8.95054210748189e+51, Prefixes.None),
        ["ly^2"] = new(Kind.Area, 8.95054210748189e+51, Prefixes.None),
        ["m2"] = new(Kind.Area, 1e+20, Prefixes.Squared),
        ["m^2"] = new(Kind.Area, 1e+20, Prefixes.Squared),
        ["Morgen"] = new(Kind.Area, 2.5e+23, Prefixes.None),
        ["mi2"] = new(Kind.Area, 2.589988110336e+26, Prefixes.None),
        ["mi^2"] = new(Kind.Area, 2.589988110336e+26, Prefixes.None),
        ["Nmi2"] = new(Kind.Area, 3.429904e+26, Prefixes.None),
        ["Nmi^2"] = new(Kind.Area, 3.429904e+26, Prefixes.None),
        ["Picapt2"] = new(Kind.Area, 12445216049382.715, Prefixes.None),
        ["Pica2"] = new(Kind.Area, 12445216049382.715, Prefixes.None),
        ["Pica^2"] = new(Kind.Area, 12445216049382.715, Prefixes.None),
        ["Picapt^2"] = new(Kind.Area, 12445216049382.715, Prefixes.None),
        ["yd2"] = new(Kind.Area, 8.3612736e+19, Prefixes.None),
        ["yd^2"] = new(Kind.Area, 8.3612736e+19, Prefixes.None),
        // Information, in bits
        ["bit"] = new(Kind.Information, 1, Prefixes.Binary),
        ["byte"] = new(Kind.Information, 8, Prefixes.Binary),
        // Speed, in metres per second
        ["admkn"] = new(Kind.Speed, 0.5147733333333333, Prefixes.None),
        ["kn"] = new(Kind.Speed, 0.5144444444444445, Prefixes.None),
        ["m/h"] = new(Kind.Speed, 0.0002777777777777778, Prefixes.Decimal),
        ["m/hr"] = new(Kind.Speed, 0.0002777777777777778, Prefixes.Decimal),
        ["m/s"] = new(Kind.Speed, 1, Prefixes.Decimal),
        ["m/sec"] = new(Kind.Speed, 1, Prefixes.Decimal),
        ["mph"] = new(Kind.Speed, 0.44704, Prefixes.Decimal),
    };

    /// <summary>
    /// The decimal prefixes and their powers of ten; "e" is ten as well, as "da" (measured: CONVERT(1,"em","m") is 10,
    /// CONVERT(1,"Em","m") 1E+18).
    /// </summary>
    static int DecimalPrefix(char prefix) => prefix switch
    {
        'Y' => 24, 'Z' => 21, 'E' => 18, 'P' => 15, 'T' => 12, 'G' => 9, 'M' => 6, 'k' => 3, 'h' => 2, 'e' => 1, 'd' => -1,
        'c' => -2, 'm' => -3, 'u' => -6, 'n' => -9, 'p' => -12, 'f' => -15, 'a' => -18, 'z' => -21, 'y' => -24, _ => 0,
    };

    /// <summary>The binary prefixes and their powers of two, only in these spellings (measured: "Kibit" and "kiB" are #N/A).</summary>
    static int BinaryPrefix(ReadOnlySpan<char> prefix) => prefix switch
    {
        "ki" => 10, "Mi" => 20, "Gi" => 30, "Ti" => 40, "Pi" => 50, "Ei" => 60, "Zi" => 70, "Yi" => 80, _ => 0,
    };

    static int Power(Prefixes prefixes) => prefixes switch { Prefixes.Squared => 2, Prefixes.Cubed => 3, _ => 1 };

    /// <summary>
    /// What a name can stand for: the unit of that name, then a prefix of two letters on a unit, then one of one letter.
    /// A name may stand for two units: "pc" is a parsec and a picocalorie.
    /// </summary>
    static int Read(string name, Span<Reading> readings)
    {
        var count = 0;
        if (Table.TryGetValue(name, out var unit))
            readings[count++] = new(unit, 0, 0);
        if (name.Length > 2 && Table.TryGetValue(name[2..], out unit) && unit.Prefixes != Prefixes.None)
        {
            if (name.StartsWith("da", StringComparison.Ordinal))
                readings[count++] = new(unit, Power(unit.Prefixes), 0);
            else if (unit.Prefixes == Prefixes.Binary && BinaryPrefix(name.AsSpan(0, 2)) is var two and > 0)
                readings[count++] = new(unit, 0, two);
        }
        if (name.Length > 1 && Table.TryGetValue(name[1..], out unit) && unit.Prefixes != Prefixes.None
            && DecimalPrefix(name[0]) is var ten and not 0)
            readings[count++] = new(unit, ten * Power(unit.Prefixes), 0);
        return count;
    }

    /// <summary>
    /// CONVERT(number, from, to): #N/A where a name is no unit or the two are of different kinds (measured:
    /// CONVERT(1,"m","g"), CONVERT(1,"M","m") and CONVERT(1," m","m") are #N/A); a name standing for two units takes the
    /// one of the other's kind (measured: CONVERT(3.7,"pc","J") is 1.54808E-11, CONVERT(3.7,"pc","m") parsecs). A result
    /// too large is #NUM!, one too small 0.
    /// </summary>
    public static Value Convert(ref Args a)
    {
        var number = a.Number(0);
        var fromName = a.Text(1);
        var toName = a.Text(2);
        if (a.Failed)
            return a.Failure;
        Span<Reading> froms = stackalloc Reading[3], tos = stackalloc Reading[3];
        var fromCount = Read(fromName, froms);
        var toCount = Read(toName, tos);
        for (var i = 0; i < fromCount; i++)
            for (var j = 0; j < toCount; j++)
                if (froms[i].Unit.Kind == tos[j].Unit.Kind)
                    return Finish(froms[i].Unit.Kind == Kind.Temperature ? Temperature(number, froms[i], tos[j]) : Measure(number, froms[i], tos[j]));
        return Value.NA;
    }

    static Value Finish(double result)
    {
        if (!double.IsFinite(result))
            return Value.BadNumber;
        return Arithmetic.TooSmall(result) ? 0 : result;
    }

    /// <summary>
    /// The amount times the one unit's factor, divided by the other's; where the product overflows, the amount divided
    /// first (measured: CONVERT(1.71E+298,"m","ly") is 1.8074714261820925E+282, the product first, CONVERT(1.8E+298,"m","ly")
    /// 1.9026015012443078E+282 and CONVERT(1E+300,"ly","ly") 1E+300, the quotient first). A product too small is not
    /// saved (measured: CONVERT(1E-300,"u","u") is 0).
    /// </summary>
    static double Measure(double number, Reading from, Reading to)
    {
        var result = number * from.Unit.Factor;
        result = double.IsInfinity(result) ? number / to.Unit.Factor * from.Unit.Factor : result / to.Unit.Factor;
        if (from.Ten != to.Ten)
            result *= Ten(from.Ten - to.Ten);
        if (from.Two != to.Two)
            result = Math.ScaleB(result, from.Two - to.Two);
        return result;
    }

    /// <summary>
    /// Temperatures by a formula for each pair of scales, as Excel writes them (measured over 16 amounts each: Réaumur
    /// to Fahrenheit is x·1.8/0.8 + 32, Fahrenheit to Réaumur (x − 32)·0.8/1.8, Rankine to Fahrenheit x − 459.67, Rankine
    /// to kelvin x/1.8). Only kelvins take prefixes, and these count in some pairs only: one on the kelvins converted
    /// where they go to Celsius, Fahrenheit or kelvins, one on the kelvins converted to where they come from anything but
    /// Réaumur (measured: CONVERT(2,"kK","C") is 1726.85, CONVERT(2,"kK","Rank") 3.6, CONVERT(2,"Rank","kK")
    /// 0.0011111111111111111, CONVERT(2,"Reau","kK") 275.65).
    /// </summary>
    static double Temperature(double number, Reading from, Reading to)
    {
        var (source, target) = (from.Unit.Scale, to.Unit.Scale);
        if (from.Ten != 0 && target is Scale.Celsius or Scale.Fahrenheit or Scale.Kelvin)
            number *= Ten(from.Ten);
        var x = number;
        var result = source == target ? x : (source, target) switch
        {
            (Scale.Celsius, Scale.Fahrenheit) => x * 1.8 + 32,
            (Scale.Celsius, Scale.Kelvin) => x + 273.15,
            (Scale.Celsius, Scale.Rankine) => (x + 273.15) * 1.8,
            (Scale.Celsius, Scale.Reaumur) => x * 0.8,
            (Scale.Fahrenheit, Scale.Celsius) => (x - 32) / 1.8,
            (Scale.Fahrenheit, Scale.Kelvin) => (x - 32) / 1.8 + 273.15,
            (Scale.Fahrenheit, Scale.Rankine) => x + 459.67,
            (Scale.Fahrenheit, Scale.Reaumur) => (x - 32) * 0.8 / 1.8,
            (Scale.Kelvin, Scale.Celsius) => x - 273.15,
            (Scale.Kelvin, Scale.Fahrenheit) => (x - 273.15) * 1.8 + 32,
            (Scale.Kelvin, Scale.Rankine) => x * 1.8,
            (Scale.Kelvin, Scale.Reaumur) => (x - 273.15) * 0.8,
            (Scale.Rankine, Scale.Celsius) => x / 1.8 - 273.15,
            (Scale.Rankine, Scale.Fahrenheit) => x - 459.67,
            (Scale.Rankine, Scale.Kelvin) => x / 1.8,
            (Scale.Rankine, Scale.Reaumur) => (x / 1.8 - 273.15) * 0.8,
            (Scale.Reaumur, Scale.Celsius) => x / 0.8,
            (Scale.Reaumur, Scale.Fahrenheit) => x * 1.8 / 0.8 + 32,
            (Scale.Reaumur, Scale.Kelvin) => x / 0.8 + 273.15,
            _ => (x / 0.8 + 273.15) * 1.8,
        };
        if (to.Ten != 0 && source != Scale.Reaumur)
            result /= Ten(to.Ten);
        return result;
    }

    static readonly double[] Tens = new double[2 * MostTen + 1];

    const int MostTen = 144;

    /// <summary>Ten to a power, the double nearest it (measured: CONVERT(1,"mm3","m3") is 1E-09, not 0.001³).</summary>
    static double Ten(int power)
    {
        ref var ten = ref Tens[power + MostTen];
        if (ten == 0)
            ten = double.Parse(string.Concat("1E", power.ToString(CultureInfo.InvariantCulture)), NumberStyles.Float, CultureInfo.InvariantCulture);
        return ten;
    }
}

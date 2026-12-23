using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Calc;

// The functions that show a number through a number format: TEXT with a code in the workbook's language, FIXED and
// DOLLAR with formats of their own. They show values the way cells show them (FreeSlate.Xlsx.Formats).
static partial class Functions
{
    /// <summary>The longest format code TEXT takes (measured: 255 zeros are taken, 256 are #VALUE!).</summary>
    const int LongestCode = 255;

    /// <summary>The most decimals FIXED and DOLLAR show (measured: 127 are taken, 128 are #VALUE!).</summary>
    const int MostDecimals = 127;

    static void RegisterTextFormats()
    {
        // TEXT(value, format): the format code is written as the workbook's users write codes ("TT.MM.JJJJ",
        // "#.##0,00", "Standard" in German; "General" and "[Red]" are no codes there). A code Excel does not take,
        // and a value the format cannot show (where a cell shows # signs), are #VALUE!. An empty code shows numbers
        // as nothing and texts as they are.
        Set("TEXT", static (ref Args a) =>
        {
            var value = Formatted(ref a, 0);
            var code = a.Text(1);
            if (a.Failed)
                return a.Failure;
            if (code.Length > LongestCode)
                return Value.BadValue;
            return NumberFormat.TryFormatLocal(value, code, a.E.Culture, a.E.Calc.Date1904, out var text) ? Limited(text) : Value.BadValue;
        });
        // FIXED(number, decimals, no_commas). Decimals are read toward zero, a number just below a whole one being
        // that one (measured: 1.9 is 1, -1.5 is -1, 0.99999999999 is 1); one left empty between commas is two, as
        // one left out. The format has one section, so a negative number that shows only zeros shows without its
        // sign (measured: FIXED(-0.004,2) is "0,00").
        Set("FIXED", static (ref Args a) =>
        {
            var number = a.Number(0);
            var places = a.Has(1) ? Arithmetic.NearCut(a.Number(1)) : 2;
            var plain = a.Bool(2);
            if (a.Failed)
                return a.Failure;
            return Decimals(ref a, number, places, plain ? "0" : "#,##0", currency: false);
        });
        // DOLLAR(number, decimals): the number in the culture's currency format. One left empty between commas is
        // no decimals here (measured: DOLLAR(1234.5,) is "1.235 €"). The format has a section for negative numbers,
        // so a negative number that shows only zeros keeps its minus (measured: DOLLAR(-0.004,2) is "-0,00 €").
        Set("DOLLAR", static (ref Args a) =>
        {
            var number = a.Number(0);
            var places = a.Absent(1) ? 2 : Arithmetic.NearCut(a.Number(1));
            if (a.Failed)
                return a.Failure;
            return Decimals(ref a, number, places, "", currency: true);
        });
    }

    /// <summary>
    /// TEXT's value as the format takes it: a text that reads as a number (a date, a time, a percentage, an amount of
    /// money) is that number, read the way VALUE reads it (measured: " 12 " and "12 €" are 12, "(12)" is -12, "1.5" is
    /// the first of May in German). Other texts and the logical values go to the format's section for texts, and
    /// nothing is zero.
    /// </summary>
    static CellValue Formatted(ref Args a, int index)
    {
        ref readonly var value = ref a[index];
        return value.Kind switch
        {
            Kind.Number => CellValue.From(value.Number),
            Kind.Text => a.E.Calc.TryNumber(value.Text.Trim(' '), out var number) ? CellValue.From(number) : CellValue.From(value.Text),
            Kind.Logical => a.E.Lotus ? CellValue.From(value.Number) : CellValue.From(value.Logical),
            _ => CellValue.From(0.0),
        };
    }

    /// <summary>
    /// A number shown with a count of decimals the way FIXED and DOLLAR show it. A count to the left of the point
    /// rounds the number as ROUND does and shows it without decimals (measured: FIXED(5678.567,-4) is "10.000");
    /// the decimals themselves are rounded by the format, on the number's fifteen digits.
    /// </summary>
    static Value Decimals(ref Args a, double number, double places, string digits, bool currency)
    {
        if (places > MostDecimals)
            return Value.BadValue;
        if (places < 0)
        {
            number = Rounded(number, places < -400 ? -400 : (int)places, Rounding.Nearest);
            places = 0;
        }
        var decimals = places == 0 ? "" : "." + new string('0', (int)places);
        var culture = a.E.Culture;
        var format = currency ? NumberFormat.Entered(CurrencyCode(culture, decimals), culture) : NumberFormat.Parse(digits + decimals);
        if (format == null)
            return Value.BadValue;
        var shown = format.Format(CellValue.From(number), culture, a.E.Calc.Date1904);
        return shown.Overflow ? Value.BadValue : Limited(shown.Text);
    }

    /// <summary>
    /// The culture's currency format with a count of decimals, as an American Excel writes codes (a dollar sign stands
    /// for the culture's currency): its built-in format for amounts with two decimals (measured in German:
    /// "-1.234,57 €"). Not measured: whether an American Excel's DOLLAR keeps the room its format leaves for a
    /// parenthesis; it is left out here.
    /// </summary>
    static string CurrencyCode(Culture culture, string decimals)
    {
        var code = culture.Words.BuiltIn.TryGetValue(7, out var known) ? known : "$#,##0.00_);($#,##0.00)";
        return code.Replace("0.00", "0" + decimals, StringComparison.Ordinal).Replace("_)", "", StringComparison.Ordinal);
    }
}

using System.Globalization;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// A number as the General format shows it. General has room for eleven characters as wide as a digit, the decimal
/// separator and an exponent's letter and sign counted among them, and fewer in a narrow column: the number is rounded
/// to what fits, and written with an exponent where that shows more of it. Measured from Excel 16.
/// </summary>
static class GeneralNumber
{
    /// <summary>The most characters General ever uses for a number's size.</summary>
    public const int MostCells = 11;

    /// <summary>
    /// In place of a count of characters: the shortest form a number has, which is what a column too narrow for the
    /// count shows where the form's own pixels fit all the same.
    /// </summary>
    public const int Shortest = 0;

    /// <summary>
    /// A number's size in at most so many characters; null where not even its whole part or a single digit with an
    /// exponent fits. An exponent of three digits makes the shortest form one character longer than five: it is given
    /// all the same, and whether it fits is the column's pixels to say.
    /// </summary>
    public static string? Text(Digits15 number, int cells, char decimalSeparator)
    {
        if (number.IsZero)
            return cells >= 1 || cells == Shortest ? "0" : null;
        if (cells == Shortest)
            return Least(number);
        cells = Math.Min(cells, MostCells);
        if (cells < 1)
            return null;
        var needed = number.Digits.Length;

        // Written out: the whole part has to fit, then as many decimals as there is room for behind a separator.
        string? plain = null;
        var plainShows = 0;
        var whole = Math.Max(number.Point, 1);
        if (whole <= cells)
        {
            var places = cells - whole >= 2 ? cells - whole - 1 : 0;
            number.Round(places, out var before, out var after);
            after = after.TrimEnd('0');
            // Rounding up can make the whole part a digit longer than there is room.
            if (Math.Max(before.Length, 1) + (after.Length > 0 ? after.Length + 1 : 0) <= cells)
            {
                plain = (before.Length == 0 ? "0" : before) + (after.Length > 0 ? decimalSeparator + after : "");
                plainShows = Math.Min(needed, Math.Max(0, number.Point + places));
            }
        }

        // With an exponent, from five characters on: one digit, or several with a separator, in what the letter, the
        // sign and the exponent's digits leave.
        string? scientific = null;
        var scientificShows = 0;
        if (cells >= 5)
        {
            var exponentDigits = Math.Abs(number.Exponent) >= 100 ? 3 : 2;
            while (true)
            {
                var room = cells - 2 - exponentDigits;
                var mantissa = room >= 3 ? room - 1 : 1;
                var rounded = number.Significant(mantissa);
                var exponent = rounded.Exponent;
                if (Math.Abs(exponent) >= 100 && exponentDigits == 2)
                {
                    // Rounded up to the next power of ten the exponent is a digit longer: once more with less room.
                    exponentDigits = 3;
                    continue;
                }
                var digits = rounded.Digits;
                scientific = digits[..1] + (digits.Length > 1 ? decimalSeparator + digits[1..] : "") + (exponent < 0 ? "E-" : "E+")
                             + Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture);
                scientificShows = Math.Min(needed, mantissa);
                break;
            }
        }
        // The exponent wins only where it shows more of the number's digits.
        if (scientific != null && (plain == null || scientificShows > plainShows))
            return scientific;
        return plain;
    }

    /// <summary>A number's size with all its digits and no exponent, as General writes it beside [DBNum1].</summary>
    public static string All(Digits15 number, char decimalSeparator)
    {
        number.Round(Math.Max(0, number.Digits.Length - number.Point), out var whole, out var fraction);
        return (whole.Length == 0 ? "0" : whole) + (fraction.Length > 0 ? decimalSeparator + fraction : "");
    }

    /// <summary>
    /// The shortest form: the whole part alone, rounded, where it has no more digits than a single digit with its
    /// exponent has characters, and that digit with the exponent else.
    /// </summary>
    static string Least(Digits15 number)
    {
        number.Round(0, out var whole, out _);
        if (whole.Length <= 5)
            return whole.Length == 0 ? "0" : whole;
        var rounded = number.Significant(1);
        return rounded.Digits[..1] + "E+" + rounded.Exponent.ToString("00", CultureInfo.InvariantCulture);
    }
}

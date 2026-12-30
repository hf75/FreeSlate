using System.Globalization;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// What cells show of numbers in files of OpenDocument that neither Excel nor this engine wrote: what the programs show in them
/// that write such files (measured with LibreOffice 26.8, some thousand cells of all widths). A number without a format of its own
/// has all its digits where there is room for them, else as many decimals as fit, and an exponent where its whole part does not
/// fit or it is below a ten-thousandth; what does not fit in any form shows three number signs.
/// </summary>
static class SaidText
{
    const string TooWide = "###";

    /// <summary>How much more room a number has to have than its signs take, in points.</summary>
    const double Reserve = 0.2;

    /// <summary>What stands for a digit a number does not have (?): a blank as wide as one.</summary>
    internal const char NoDigit = '\u2007';

    /// <summary>How many blanks stand for the room of a sign (_x): by its kind, not by its width in the cell's font.</summary>
    internal static int Room(string? sign) => sign switch
    {
        [' ' or '!' or '"' or '\'' or '(' or ')' or '*' or ',' or '-' or '.' or '/' or ':' or ';' or 'I' or '[' or '\\' or ']' or '`' or 'f' or 'i' or 'j' or 'l' or 'r' or 't' or '{' or '|' or '}'] => 1,
        ['%' or '@' or 'G' or 'M' or 'N' or 'O' or 'Q' or 'W' or 'm'] => 3,
        _ => 2,
    };

    /// <param name="room">The cell's width without what it keeps free at its sides, in the unit <paramref name="width"/> measures in.</param>
    /// <param name="decimals">The most decimals the file has numbers without a format of their own show; below zero where it says none.</param>
    /// <param name="language">The language of the separators where the format does not name one; 0 for that of the culture.</param>
    public static string Of(NumberFormat format, in CellValue value, Culture culture, bool date1904, double room, Func<string, double> width, int decimals = -1, int language = 0)
    {
        if ((format.IsGeneral || format.GeneralLanguage != 0) && value.Kind == ValueKind.Number)
            return Standard(value.Number, room, width, format.IsGeneral ? culture.DecimalSeparator : SaidLanguage.Signs(format.GeneralLanguage).Decimal, decimals);
        var shown = format.Format(value, culture, date1904, GeneralNumber.MostCells, said: true, decimals, language);
        if (value.Kind == ValueKind.Text && shown.FillAt < 0)
            return ShownText.Cut(shown.Text);
        var free = room - width(shown.Text);
        if (shown.Overflow || free < 0)
            return value.Kind == ValueKind.Text ? ShownText.Cut(shown.Text) : TooWide;
        return shown.FillAt < 0 || string.IsNullOrEmpty(shown.Fill) || width(shown.Fill) is not (> 0 and var each) ? shown.Text
            : shown.Text.Insert(shown.FillAt, string.Concat(Enumerable.Repeat(shown.Fill, Math.Min(ShownText.LongestText, (int)(free / each)))));
    }

    /// <summary>A number in the standard format, in full and without its sign.</summary>
    internal static string Whole(Digits15 number, double size, char separator, int decimals)
    {
        if (number.IsZero)
            return "0";
        // Where a file says how many decimals such numbers have, that many at most stand in a plain number and all of them before an exponent.
        if (decimals >= 0 && size <= 1e15)
            return Plain(number, decimals, separator);
        if (decimals >= 0)
        {
            number = number.Significant(decimals + 1);
            return Scientific(new Digits15(number.Digits.PadRight(decimals + 1, '0'), number.Point), separator, 2);
        }
        // Whole numbers keep up to sixteen digits.
        if (size < 1e16 && size == Math.Floor(size))
            return ((long)size).ToString(CultureInfo.InvariantCulture);
        if (size >= 1e15)
            return Scientific(number, separator, 3);
        var places = number.Digits.Length - number.Point;
        return size >= 1e-4 || size >= 1e-9 && places <= 16 ? Plain(number, places, separator) : Scientific(number, separator, 2);
    }

    static string Standard(double value, double room, Func<string, double> width, char separator, int decimals)
    {
        var number = Digits15.Of(value);
        var size = Math.Abs(value);
        var whole = Whole(number, size, separator, decimals);
        if (whole == "0")
            return width(whole) <= room ? whole : TooWide;
        var sign = value < 0 ? "-" : "";
        whole = sign + whole;
        if (width(whole) <= room)
            return whole;
        room -= Reserve;
        if (size is >= 1e-4 and < 1e15)
        {
            // As many decimals as fit; what is nothing without them loses its sign.
            for (var places = Math.Clamp(number.Digits.Length - number.Point, 0, decimals < 0 ? 20 : Math.Min(20, decimals)); places >= 0; places--)
            {
                var plain = Plain(number, places, separator);
                plain = plain == "0" ? plain : sign + plain;
                // Before a single decimal the sign needs the room of a digit.
                if (width(plain) + (plain.Length > 1 && plain[^2] == separator ? width("0") - width(separator.ToString()) : 0) <= room)
                    return plain;
            }
        }
        for (var digits = number.Digits.Length; digits >= 1; digits--)
        {
            var brief = sign + Scientific(number.Significant(digits), separator, 2);
            // Two digits before an exponent below zero need as much room as before one above it.
            if (width(digits == 2 ? brief.Replace("E-", "E+", StringComparison.Ordinal) : brief) <= room)
                return brief;
        }
        return TooWide;
    }

    static string Plain(Digits15 number, int places, char separator)
    {
        number.Round(Math.Max(0, places), out var before, out var after);
        after = after.TrimEnd('0');
        return (before.Length == 0 ? "0" : before) + (after.Length > 0 ? separator + after : "");
    }

    static string Scientific(Digits15 number, char separator, int least) =>
        number.Digits[..1] + (number.Digits.Length > 1 ? separator + number.Digits[1..] : "") + (number.Exponent < 0 ? "E-" : "E+")
        + Math.Abs(number.Exponent).ToString(new string('0', least), CultureInfo.InvariantCulture);
}

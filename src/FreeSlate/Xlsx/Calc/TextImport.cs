using System.Globalization;
using System.Text;
using FreeSlate.Mashup;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// How IMPORTTEXT and IMPORTCSV make cells of a file of text. Texts are read as the system reads them for programs, not as a cell reads what is
/// typed: in German "1.5" is 15 and "1/2" a day of this year. Measured (questions live/03-import, 04-import-values).
/// </summary>
/// <param name="skip">How many rows to leave out at the beginning, at the end where it is negative.</param>
/// <param name="take">How many of the others to take, the last ones where it is negative; no number for all.</param>
sealed class TextImport(CsvForm form, Encoding code, Culture culture, double skip, double take)
{
    /// <summary>What an argument that is wrong gives, and a file that is not there.</summary>
    public static readonly Value Wrong = Value.Of(RichMaker.Error(CellError.Value));

    public Value Read(byte[] bytes, Workbook book)
    {
        var reader = new CsvReader(new Characters(bytes, code), form);
        var rows = new List<string[]>();
        var cells = new List<MText?>();
        while (reader.Read(cells))
            rows.Add(cells.ConvertAll(c => c!.Text).ToArray());
        var (first, count) = Part(rows.Count, Math.Truncate(skip), Math.Truncate(take));
        if (count == 0)
            return Value.Fail(CellError.Calculation);
        var region = VbaRegion.Of(culture, book.Clock);
        var taken = rows.GetRange(first, count);
        // The first row taken that is no blank line says how many columns there are: what another has beyond them is one error.
        var columns = taken.Find(r => r is not [""])?.Length ?? 1;
        var made = new ArrayValue(count, Math.Min(taken.Max(r => r.Length), columns + 1));
        for (var r = 0; r < count; r++)
        {
            for (var c = 0; c < made.Columns; c++)
                made[r, c] = c >= taken[r].Length ? Value.Of("") : c >= columns ? Wrong : Of(taken[r][c], region, book.Date1904);
        }
        return Value.Of(made);
    }

    static (int First, int Count) Part(int rows, double skip, double take)
    {
        var left = (int)Math.Max(rows - Math.Abs(skip), 0);
        var first = skip > 0 ? rows - left : 0;
        var count = double.IsNaN(take) ? left : (int)Math.Min(Math.Abs(take), left);
        return (take < 0 ? first + left - count : first, count);
    }

    static Value Of(string text, VbaRegion region, bool is1904)
    {
        var plain = text.AsSpan().Trim();
        if (plain.IsEmpty)
            return Value.Of(text);
        if (plain.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || plain.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return Value.Of(plain.Length == 4);
        var isPercent = plain[^1] == '%' || plain[0] == '%';
        var digits = isPercent ? (plain[^1] == '%' ? plain[..^1] : plain[1..]).Trim() : plain;
        if (!IsStrange(digits, region) && region.TryParseDouble(digits.ToString(), out var number))
            return Value.Of(isPercent ? number / 100 : number);
        return Day(plain, region) is not var (date, isTime) ? Value.Of(text) : Dated(date, isTime, is1904, region.Culture);
    }

    /// <summary>
    /// What is a number for VBA and none here: one in another notation, one with a D before its exponent, one with a blank behind its sign, and one that
    /// groups the digits behind its point.
    /// </summary>
    static bool IsStrange(ReadOnlySpan<char> text, VbaRegion region) =>
        text.IsEmpty || text[0] == '&' || text.Length > 1 && text[0] is '+' or '-' or '(' && char.IsWhiteSpace(text[1])
        || text.IndexOfAny('d', 'D') >= 0 || text.IndexOf(region.Point) is >= 0 and var point && text[point..].Contains(region.Group);

    /// <summary>A text as a date in the count of other programs, and whether it says a time of day alone.</summary>
    static (double Date, bool IsTime)? Day(ReadOnlySpan<char> text, VbaRegion region)
    {
        // Digits in groups of three are no month with its year.
        if (text.Length > 4 && char.IsWhiteSpace(text[^4]) && !text.ContainsAnyExcept("0123456789 \u00A0"))
            return null;
        // The notation of ISO 8601: with a zone the time is shown in that of the system.
        if (text.Length > 11 && text[10] == 'T' && text[4] == '-')
        {
            return DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var at)
                ? (at.LocalDateTime - new DateTime(1899, 12, 30)) is var since ? (since.TotalDays, false) : null : null;
        }
        return VbaDates.TryRead(text.ToString(), region, out var date) ? (date, date is >= 0 and < 1) : null;
    }

    static Value Dated(double date, bool isTime, bool is1904, Culture culture)
    {
        if (isTime)
            return Shown(date, culture, 21);
        // Before March 1900 the days of cells are one behind, for they count a 29 February 1900.
        var day = is1904 ? date - 1462 : date < 61 ? date - 1 : date;
        return day < 0 ? Value.Fail(CellError.Number) : Shown(day, culture, day == Math.Floor(day) ? 14 : 22);
    }

    /// <summary>A number with one of the formats that follow the user's region.</summary>
    static Value Shown(double number, Culture culture, int format) => Value.Of(RichValue.Formatted(number, culture.Words.BuiltIn[format]));
}

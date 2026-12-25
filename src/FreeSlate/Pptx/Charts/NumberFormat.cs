using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using CellFormat = FreeSlate.Xlsx.Formats.NumberFormat;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Shows the numbers of charts by number format codes (ECMA-376 Part 1, §18.8.31), as the cells of a workbook show them
/// (catalog: chart.numberFormat): Excel, PowerPoint and Word have one engine for both. What a format cannot show, such as a day
/// below zero, leaves its place in a chart empty, where a cell fills with # signs (measured: xlsx/print/c-formats).
/// </summary>
public static class NumberFormat
{
    /// <summary>A number in a format, in the words and signs of a culture; the invariant one shows it as in the United States.</summary>
    public static string Format(double value, string? code, CultureInfo? culture = null) => Format(value, code, culture, false);

    /// <param name="date1904">Whether days are counted from 1904 on.</param>
    /// <param name="letters">How many characters there is room for: numbers in General are rounded to them, others are cut.</param>
    /// <param name="general">How many General has room for.</param>
    internal static string Format(double value, string? code, CultureInfo? culture, bool date1904, int letters = int.MaxValue, int general = int.MaxValue)
    {
        if (!double.IsFinite(value) || letters < 1)
            return "";
        var language = Language(culture);
        // General has room for eleven characters beside the sign, which counts where there are fewer.
        var room = Math.Min(letters, general);
        var cells = room > GeneralNumber.MostCells ? GeneralNumber.MostCells : Math.Clamp(value < 0 ? room - 1 : room, FewestCells, GeneralNumber.MostCells);
        var shown = Of(code, language).Format(value, language, date1904, cells);
        // Days and times below zero are left out also where days count from 1904, whose cells show them.
        var text = shown.Overflow || shown.IsDateTime && value < 0 ? "" : shown.Text;
        return text.Length > letters ? text[..letters] : text;
    }

    /// <summary>General shows a number with no fewer characters than these, which are cut like others where there is less room (1E+05, -1235).</summary>
    const int FewestCells = 5;

    /// <summary>
    /// The color the format code gives a value: [Black], [Blue], [Cyan], [Green], [Magenta], [Red], [White], [Yellow] or
    /// [Color1] to [Color56] in the section that formats it (measured: LibreOffice's chart2/tdf137691_dataTable, value
    /// axis labels of "$"#,##0_);[Red]\("$"#,##0\) red below zero); null where it names none.
    /// </summary>
    public static RgbColor? Color(double value, string? code)
    {
        if (string.IsNullOrWhiteSpace(code) || !code.Contains('[') || !double.IsFinite(value))
            return null;
        return Of(code, Culture.EnUS).Format(value, Culture.EnUS).Color is { } color ? RgbColor.FromHex(color.Rgb.ToString("X6", CultureInfo.InvariantCulture)) : null;
    }

    /// <summary>A number as the General format shows it: with up to eleven characters, the separator among them, an exponent for very large and small values.</summary>
    public static string General(double value, CultureInfo culture) => Format(value, null, culture);

    /// <summary>
    /// Whether a format makes numbers days to an axis that finds out by itself what it is: one of its sections for numbers
    /// names a day, a month or a year; hours, minutes and seconds alone do not (measured on 36 formats: xlsx/print/c-dates).
    /// </summary>
    internal static bool NamesDays(string? code) => !string.IsNullOrWhiteSpace(code)
        && Array.Exists(CellFormat.Parse(code).NumberSections, s => Array.Exists(s.Tokens, t => t.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Era or TokenKind.EraYear or TokenKind.Buddhist));

    /// <summary>
    /// The format of a code. The built-in formats of days and times (numbers 14 to 22) are known by their American codes and show as those of
    /// the language (measured in German: m/d/yyyy is 31.12.2024, mmm-yy Okt 25, h:mm 06:00); those of money are not. German
    /// or French Offices write General by its own name into the data of their charts (LibreOffice's forum-mso-de-138303).
    /// </summary>
    static CellFormat Of(string? code, Culture language)
    {
        if (string.IsNullOrWhiteSpace(code) || code.Trim().Equals("Standard", StringComparison.OrdinalIgnoreCase))
            return CellFormat.General;
        // Most files write the signs between the pieces of a date behind a backslash.
        return CellFormat.BuiltInId(code.Contains('\\') ? code.Replace("\\", "", StringComparison.Ordinal) : code) is >= 14 and <= 22 and var id
            ? CellFormat.BuiltIn(id, language) : CellFormat.Parse(code);
    }

    /// <summary>What the workbooks' own formats need to know of a culture, with the separators its user has.</summary>
    static Culture Language(CultureInfo? culture)
    {
        if (culture is not { Name.Length: > 0 })
            return Culture.EnUS;
        var language = Culture.Get(culture.Name);
        return culture.NumberFormat is { NumberDecimalSeparator: [var point], NumberGroupSeparator: [var group] } && point != group ? language.WithSeparators(point, group) : language;
    }
}

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// The text a cell shows for a value: the format's text fitted to the column. A number in General is rounded to the
/// digits there is room for, counted in widths of a digit, and shown with an exponent where that shows more of it; what
/// a format with fixed places makes of a number, a date, a logical value or an error has to fit as it is, and the cell
/// shows # signs where it does not; a fill character is repeated as often as there is room. Texts are not held to the
/// column: they flow over its edge. Measured from Excel 16, pixel by pixel.
/// </summary>
static class ShownText
{
    /// <summary>What a cell's alignment changes about what it shows.</summary>
    /// <param name="Indent">The pixels the cell's indent takes from its room.</param>
    /// <param name="BothSides">
    /// The content is distributed across the cell and indented at both sides: what a format repeats to fill the cell
    /// beside a number has the room between the two, the content itself only has to clear one, and so has a text.
    /// </param>
    /// <param name="Whole">
    /// The content is shrunk to fit, or turned so that the column does not hold it: everything shows whole, nothing
    /// is repeated to fill the cell.
    /// </param>
    /// <param name="Repeats">The alignment repeats the content across the cell.</param>
    public readonly record struct Layout(int Indent = 0, bool Whole = false, bool Repeats = false, bool BothSides = false);

    /// <summary>A text shows so many characters at most.</summary>
    public const int LongestText = 8221;

    /// <summary>A text as a cell shows it: its first 8,221 characters.</summary>
    public static string Cut(string text) => text.Length > LongestText ? text[..LongestText] : text;

    /// <param name="pixels">The column's width in pixels.</param>
    /// <param name="font">The widths of the cell's font.</param>
    /// <param name="constant">
    /// The value was put into the cell and is not a formula's: a number put into a General cell keeps the room of one
    /// digit in a column too narrow for any, a formula's does not.
    /// </param>
    /// <param name="lent">The widths of a text that may have signs the cell's font has not.</param>
    public static string Of(NumberFormat format, in CellValue value, Culture culture, bool date1904, int pixels, FontWidths font, bool constant = true, Layout layout = default, Func<string, FontWidths>? lent = null)
    {
        var shown = format.Format(value, culture, date1904, GeneralNumber.MostCells);
        font = lent?.Invoke(shown.Text) ?? font;
        var text = value.Kind == ValueKind.Text;
        // A text the format adds nothing to is shown as it is.
        if (text && shown.FillAt < 0 && shown.Text.Length == value.Text.Length)
            return Cut(shown.Text);
        // The cell keeps a margin free at both sides: a quarter of a digit's width each, rounded up, and a pixel for the
        // grid line; and at its end what the font's text reaches beyond its characters, which for a slanted font is a
        // fifth of its ascent.
        var digit = font.DigitWidth;
        var room = pixels - (2 * ((digit + 3) / 4) + 1) - font.Lean;
        var hash = Math.Max(1, font.Width('#'));
        // What a format makes of a text has 255 characters at most; a longer one shows # signs.
        if (text && shown.Text.Length > MostCharacters)
            return Hashes(room / hash);
        if (!shown.Bound)
            return shown.Text;
        if (shown.Overflow)
            return Hashes(room / hash);
        if (layout.Whole)
            return shown.Text;
        if (shown.IsGeneralNumber && value.Kind == ValueKind.Number)
        {
            // The digits are chosen for the whole cell; an indent then has to leave them their room. A number put
            // into a cell in the General format shows one # sign at least.
            var general = General(format, value, culture, date1904, shown.Text, room, font, constant);
            if (general != null && (layout.Indent == 0 || font.Width(general) + layout.Indent <= room))
                return general;
            return Hashes(format.IsGeneral && constant ? Math.Max(1, room / hash) : room / hash);
        }
        var width = font.Width(shown.Text);
        if (width + layout.Indent > room)
        {
            // A text with a fill character gives way to # signs like a number, but not in an indented cell and not
            // where the alignment repeats the content: there it shows without the fill.
            return text && (layout.Indent > 0 || layout.Repeats) ? shown.Text : Hashes(room / hash);
        }
        if (shown.FillAt < 0 || string.IsNullOrEmpty(shown.Fill))
            return shown.Text;
        // A cell shows 255 characters at most.
        var each = font.Width(shown.Fill);
        var free = room - width - (layout.BothSides && !text ? 2 * layout.Indent : layout.Indent);
        var count = each > 0 ? Math.Min(free / each, (MostCharacters - shown.Text.Length) / shown.Fill.Length) : 0;
        return count <= 0 ? shown.Text : shown.Text.Insert(shown.FillAt, Repeat(shown.Fill, count));
    }

    const int MostCharacters = 255;

    static string Hashes(int count) => count <= 0 ? "" : new string('#', Math.Min(count, MostCharacters));

    static string Repeat(string text, int count) => text.Length == 1 ? new string(text[0], count) : string.Concat(Enumerable.Repeat(text, count));

    /// <summary>A General number in the room of a column; null where it does not fit in any form.</summary>
    static string? General(NumberFormat format, in CellValue value, Culture culture, bool date1904, string whole, int room, FontWidths font, bool constant)
    {
        var digit = font.DigitWidth;
        var negative = value.Number < 0;
        // What stands around the number takes its room first: the minus sign, and the literals of a format that has more than General.
        var around = negative ? font.Width('-') : 0;
        if (!format.IsGeneral)
        {
            var number = GeneralNumber.Text(Digits15.Of(value.Number), GeneralNumber.MostCells, culture.DecimalSeparator) ?? "";
            around = Math.Max(around, font.Width(whole) - font.Width(number));
        }
        var cells = room - around >= 0 ? (room - around) / digit : -1;
        if (cells < 1)
        {
            // In the General format a number put into the cell keeps one digit in any column, however narrow, even a
            // hidden one; a negative number, one below a ten-thousandth and the value of a formula do not.
            if (!constant || !format.IsGeneral || negative || value.Number is > 0 and < 1e-4)
                return Least(format, value, culture, date1904, room, font);
            cells = 1;
        }
        var exponent = false;
        for (cells = Math.Min(cells, GeneralNumber.MostCells); cells >= 1; cells--)
        {
            var shown = format.Format(value, culture, date1904, cells);
            if (shown.Overflow)
                return exponent ? null : Least(format, value, culture, date1904, room, font);
            // Written out, the number fits by the count of its characters; with an exponent it has to fit by its
            // pixels too, with fewer digits where it does not, and where it does not fit at all it is not written out
            // in its place.
            if (!shown.Text.Contains('E'))
                return exponent ? null : shown.Text;
            if (font.Width(shown.Text) <= room)
                return shown.Text;
            exponent = true;
        }
        return null;
    }

    /// <summary>
    /// Where the count of characters leaves no form, the number's shortest one is shown if its own pixels fit: the
    /// count takes every character for as wide as the widest digit, and a font whose digits differ in width (the small
    /// font of a zoomed-out window does) has room for more than the count says.
    /// </summary>
    static string? Least(NumberFormat format, in CellValue value, Culture culture, bool date1904, int room, FontWidths font)
    {
        var shown = format.Format(value, culture, date1904, GeneralNumber.Shortest);
        return !shown.Overflow && font.Width(shown.Text) <= room ? shown.Text : null;
    }
}

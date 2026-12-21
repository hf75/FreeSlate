namespace FreeSlate.Xlsx.Calc;

// The text functions that count bytes, and the conversions between narrow and wide characters: LENB, LEFTB, RIGHTB,
// MIDB, FINDB, SEARCHB, REPLACEB, ASC, DBCS and PHONETIC. Excel counts bytes only where a language written with
// double bytes (Japanese, Chinese, Korean) is set up for editing. Measured without one (English interface, no East
// Asian editing language; tests/corpus/xlsx/questions/text/15-bytes.txt), a byte is a unit of UTF-16: LENB counts the
// units, MIDB, FINDB, SEARCHB and REPLACEB count places in units, so a character beyond the basic plane is two of
// them and may be cut in half, while LEFTB and RIGHTB are LEFT and RIGHT, which count such a character as one where
// the workbook does. ASC and DBCS leave a text as it is, PHONETIC has no reading to give.
static partial class Functions
{
    /// <summary>
    /// Whether the workbook is calculated as with a language written with double bytes set up for editing. Then Excel
    /// counts such a language's characters as two bytes, ASC makes wide characters narrow and DBCS the other way, and
    /// PHONETIC gives the reading kept with a cell: none of that was measured, so the functions are not calculated then.
    /// </summary>
    static bool DoubleBytes => false;

    static void RegisterTextBytes()
    {
        if (DoubleBytes)
        {
            foreach (var name in (string[])["LENB", "LEFTB", "RIGHTB", "MIDB", "FINDB", "SEARCHB", "REPLACEB", "ASC", "DBCS", "PHONETIC"])
                Set(name, static (ref Args a) => a.E.NotAvailable("text functions of a language written with double bytes"));
            RegisterThai();
            return;
        }
        Set("LENB", static (ref Args a) => a.Text(0).Length);
        // Measured: LEFTB("😀a", 1) is the whole character, as LEFT gives it; MIDB("a😀b", 2, 1) is its first half.
        Alias("LEFTB", "LEFT");
        Alias("RIGHTB", "RIGHT");
        Set("MIDB", static (ref Args a) =>
        {
            // As MID: the start from one, the count from none, each cut to the whole number below.
            var (text, start, count) = (a.Text(0), a.Number(1), a.Number(2));
            if (start < 1 || count < 0 || start >= 2147483649.0 || count >= 2147483648.0)
                return Value.BadValue;
            var from = Math.Floor(start) - 1;
            if (from >= text.Length)
                return Value.NoText;
            return text.Substring((int)from, (int)Math.Min(text.Length - from, Math.Floor(count)));
        });
        Set("FINDB", static (ref Args a) => UnitPosition(ref a, wildcards: false));
        Set("SEARCHB", static (ref Args a) => UnitPosition(ref a, wildcards: true));
        Set("REPLACEB", static (ref Args a) =>
        {
            // As REPLACE: neither the start nor the count may be more than the longest text has units, nor the result.
            var (text, start, count, by) = (a.Text(0), Arithmetic.Near(a.Number(1)), Arithmetic.Near(a.Number(2)), a.Text(3));
            if (start < 1 || count < 0 || start > Operators.LongestText || count > Operators.LongestText)
                return Value.BadValue;
            var from = (int)Math.Min(text.Length, start - 1);
            var to = (int)Math.Min(text.Length, from + count);
            return Limited(string.Concat(text.AsSpan(0, from), by, text.AsSpan(to)));
        });
        // A text as it is: there are no wide characters to make narrow or narrow ones to make wide (measured:
        // ASC("ａｂｃ") and DBCS("ｶﾀｶﾅ") are what they were given).
        Set("ASC", static (ref Args a) => a.Text(0));
        Set("DBCS", static (ref Args a) => a.Text(0));
        // PHONETIC(reference): no reading is kept or made, whatever the cells hold (measured: #N/A for texts, numbers,
        // empty cells, ranges and the cells of another sheet); an error it is given, such as #NULL! of an empty
        // intersection, is the result.
        Set("PHONETIC", static (ref Args a) => a[0].IsError ? a[0] : Value.NA);
        RegisterThai();
    }

    /// <summary>
    /// FINDB and SEARCHB: FIND and SEARCH with every place counted in units of UTF-16 (measured: FINDB("b", "😀b") is
    /// 3, FIND 2), however the workbook counts characters.
    /// </summary>
    static Value UnitPosition(ref Args a, bool wildcards)
    {
        var (find, within, start) = (a.Text(0), a.Text(1), Arithmetic.Near(a.Number(2, 1)));
        if (a.Failed)
            return a.Failure;
        // FINDB may start right behind the last unit, and finds nothing but the empty text there.
        if (start < 1 || start > within.Length + (wildcards ? 0 : 1))
            return Value.BadValue;
        var from = (int)start - 1;
        var found = -1;
        if (!wildcards)
            found = within.IndexOf(find, from, StringComparison.Ordinal);
        else if (!Wildcards.Has(find))
            found = a.E.Culture.IndexOf(within, find, from);
        else
        {
            var pattern = new Wildcards(find, open: true);
            for (var at = from; at <= within.Length && found < 0; at++)
            {
                if (pattern.Match(within.AsSpan(at), a.E.Culture))
                    found = at;
            }
        }
        return found < 0 ? Value.BadValue : found + 1;
    }
}

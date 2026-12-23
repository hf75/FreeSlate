namespace FreeSlate.Xlsx.Formulas;

// The names of sheets before an exclamation mark, as users type them: files write quotes around those that need them.
sealed partial class FormulaParser
{
    /// <summary>The place right behind a sign: the digits there are the number's.</summary>
    int signed = -1;

    /// <summary>
    /// A reference to a sheet whose name begins with a digit, or to a range of sheets whose first does, without the quotes
    /// files write; null where the digits are a number. Excel takes them (measured: =2024!A1 is ='2024'!A1, so are
    /// =1.5!A1, =1E5!A1 and =1Two!A1; =SUM(2024:End!A1) adds up the sheets from 2024 to End) but right behind a sign, which
    /// is the number's (=-2024!A1 is refused; =1-2024!A1, =-(2024!A1) and =-2024:2025!A1 are not). In A1 two numbers of
    /// rows that go on as a word are refused (=SUM(2024:1Two!A1), which Excel reads by numbers then).
    /// </summary>
    Node? NumberedSheet()
    {
        var end = at;
        while (end < text.Length && (char.IsLetterOrDigit(text[end]) || text[end] is '_' or '.'))
            end++;
        if (end >= text.Length || text[end] is not ('!' or ':'))
            return null;
        var first = text[at..end];
        string? last = null;
        if (text[end] == ':')
        {
            var from = ++end;
            while (end < text.Length && IsNameChar(text[end]))
                end++;
            if (end == from || end >= text.Length || text[end] != '!')
                return null;
            last = text[from..end];
            var (row, behind) = (at, from);
            if (syntax != Syntax.File && !syntax.ByNumbers && RowAt(ref row, out _, out _) && text[row] == ':' && RowAt(ref behind, out _, out _) && text[behind] != '!')
                throw Error("Rows go on as none do");
        }
        else if (at == signed && syntax != Syntax.File)
            throw Error("The name of a sheet stands behind a sign");
        at = end + 1;
        return Behind(new SheetPrefix("'" + (last == null ? first : first + ":" + last) + "'", null, first, last));
    }

    /// <summary>
    /// What follows the names of sheets and their exclamation mark. Typed, blanks may stand before it (measured:
    /// =Data! A1 is =Data!A1; behind two sheets they end Excel, and are refused here).
    /// </summary>
    Node Behind(SheetPrefix sheets)
    {
        while (syntax.Culture != null && sheets.Last == null && at < text.Length && text[at] == ' ')
            at++;
        return After(sheets) ?? NameAfter(sheets);
    }

    /// <summary>
    /// The names of sheets before an exclamation mark, typed without quotes, with them where a file needs them, whether
    /// the workbook has the sheets or not (measured: =R!R1C1 is ='R'!$A$1, =SUM(Data:R!A1) is =SUM('Data:R'!A1)).
    /// </summary>
    string Sheets(string first, string? last)
    {
        var written = last == null ? first : first + ":" + last;
        return syntax == Syntax.File || Culture.EnUS.SheetName(first) == first && (last == null || Culture.EnUS.SheetName(last) == last) ? written : "'" + written + "'";
    }

    /// <summary>Refuses the first name of a sheet typed without quotes that reads as something else (see <see cref="Culture.HidesSheet"/>).</summary>
    void Unquoted(string sheet)
    {
        if (syntax.Culture is { } culture && culture.HidesSheet(sheet))
            throw Error("The name of this sheet stands between quotes");
    }
}

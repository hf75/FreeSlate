using System.Globalization;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Calc;

// CELL and INFO: what Excel tells of a cell and of itself (measured: tests/corpus/xlsx/questions/info).
static partial class Functions
{
    static void RegisterCellAndInfo()
    {
        Set("CELL", Cell);
        Set("INFO", Info);
    }

    /// <summary>What CELL tells, in English: a text names one of them in English, or in the workbook's language.</summary>
    static readonly string[] CellKinds = ["address", "col", "color", "contents", "filename", "format", "parentheses", "prefix", "protect", "row", "type", "width"];

    /// <summary>
    /// What INFO tells, in English. "mode" and "osreturncode" are Lotus 1-2-3's, which Excel answers as it has always
    /// answered them (measured: 1 and 0); the three about memory are of Excels long gone: they are #N/A.
    /// </summary>
    static readonly string[] InfoKinds = ["directory", "numfile", "origin", "osversion", "recalc", "release", "system", "mode", "osreturncode", "memavail", "memused", "totmem"];

    /// <summary>The English word a text names among those a function takes, in the letters' case it likes; null where it names none (blanks around it count).</summary>
    static string? Named(string text, string[] english, Dictionary<string, string> local)
    {
        foreach (var word in english)
        {
            if (string.Equals(word, text, StringComparison.OrdinalIgnoreCase))
                return word;
        }
        return local.GetValueOrDefault(text);
    }

    /// <summary>
    /// CELL(kind, reference): of the first cell of the reference (of the cell selected in the window where there is
    /// none) its place, its value, its number format's class, its alignment's prefix, its protection, its type, its
    /// column's width or the file it lies in.
    /// </summary>
    static Value Cell(ref Args a)
    {
        var e = a.E;
        var asked = a[0];
        if (asked.IsError)
            return asked;
        var words = e.Book.Culture.Info;
        if (!asked.IsText || Named(asked.Text, CellKinds, words.CellKinds) is not { } kind)
            return Value.BadValue;
        Worksheet sheet;
        int row, column;
        if (a.Count < 2)
        {
            // The cell selected in the workbook's window, on the sheet in front.
            sheet = e.Book.ActiveSheet;
            (row, column) = sheet.Viewed().Selected;
        }
        else if (a[1].IsReference)
        {
            var reference = a[1].Reference;
            if (reference.LastSheet != null)
                return Value.BadValue;
            (sheet, row, column) = (reference.Sheet, reference.Range.Row, reference.Range.Column);
        }
        else
            return a[1].IsError ? a[1] : Value.BadValue;
        var culture = e.Book.Culture;
        switch (kind)
        {
            case "address":
                {
                    // A cell of another sheet is named with its workbook and sheet, as from another workbook.
                    string? prefix = null;
                    if (sheet != e.Sheet)
                    {
                        if (e.Book.BookName(culture) is not { } book)
                            return e.NotAvailable("CELL(\"address\") of a workbook whose file is not known");
                        prefix = culture.SheetName("[" + book + "]" + sheet.Name) + "!";
                    }
                    // Of several rectangles the first cell of each, between the separators of the workbook's language (measured: "$B$3;$A$1").
                    var address = new System.Text.StringBuilder();
                    for (var area = a.Has(1) ? a[1].Reference : null; ; area = area.Next)
                    {
                        var (top, left) = area == null ? (row, column) : (area.Range.Row, area.Range.Column);
                        address.Append(prefix).Append(Place(e.Book, top, left));
                        if (area?.Next == null)
                            break;
                        address.Append(culture.ListSeparator);
                    }
                    return Value.Of(address.ToString());
                }
            case "col":
                return column + 1;
            case "row":
                return row + 1;
            case "contents":
                {
                    // The value of the cell; an empty one stays empty, which a cell shows as zero (measured: ISBLANK of it is TRUE).
                    return e.Calc.Read(sheet, row, column);
                }
            case "type":
                {
                    var value = e.Calc.Read(sheet, row, column);
                    return Value.Of(value.Kind switch { Kind.Empty => "b", Kind.Text => "l", _ => words.Value });
                }
            case "prefix":
                {
                    // A text that is typed in tells how it lies in its cell; a formula's text and other values tell nothing.
                    var value = e.Calc.Read(sheet, row, column);
                    if (value.Kind != Kind.Text || sheet.HasFormula(row, column))
                        return Value.NoText;
                    return Value.Of(sheet.Style(row, column).Alignment.Horizontal switch
                    {
                        HorizontalAlignment.Right => "\"",
                        HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => "^",
                        HorizontalAlignment.Fill => "\\",
                        _ => "'",
                    });
                }
            case "protect":
                return sheet.Style(row, column).Protection.Locked ? 1 : 0;
            case "format":
            case "color":
            case "parentheses":
                {
                    var (shown, colored, parentheses) = FormatClass(sheet.Style(row, column).NumberFormat(culture), culture);
                    return kind == "format" ? Value.Of(shown) : kind == "color" ? colored ? 1 : 0 : parentheses ? 1 : 0;
                }
            case "width":
                {
                    // Of the width the whole characters, and whether the column has the sheet's width.
                    var (characters, standard) = sheet.ToldWidth(column);
                    var width = new ArrayValue(1, 2);
                    width[0, 0] = Value.Raw(characters);
                    width[0, 1] = Value.Of(standard);
                    return Value.Of(width);
                }
            default:
                {
                    // filename: the file's folder, its name in brackets and the sheet's name; nothing for a workbook never saved.
                    var book = e.Book;
                    if (book.FileName != null)
                        return Value.Of(book.Folder + "[" + book.BookName(culture) + "]" + sheet.Name);
                    return book.New ? Value.NoText : e.NotAvailable("CELL(\"filename\") of a workbook whose file is not known");
                }
        }
    }

    /// <summary>A cell's address the way the workbook names cells: $C$1, by numbers in German Z1S3 (measured; ADDRESS stays with A1).</summary>
    static string Place(Workbook book, int row, int column) =>
        new RangeRef(row, column, row, column).Address(style: book.ReferenceStyle, culture: book.Culture);

    /// <summary>INFO(kind): what Excel tells of itself and of the workbook's window.</summary>
    static Value Info(ref Args a)
    {
        var e = a.E;
        var asked = a[0];
        if (asked.IsError)
            return asked;
        var words = e.Book.Culture.Info;
        if (!asked.IsText || Named(asked.Text, InfoKinds, words.InfoKinds) is not { } kind)
            return Value.BadValue;
        var book = e.Book;
        switch (kind)
        {
            case "directory":
                return book.Folder is { } folder ? Value.Of(folder) : e.NotAvailable("INFO(\"directory\") of a workbook whose file is not known");
            case "numfile":
                return book.Sheets.Count(s => s.Kind == SheetKind.Worksheet);
            case "origin":
                {
                    // The cell at the top left of the window, after "$A:" as for a sheet of Lotus 1-2-3.
                    var corner = book.ActiveSheet.Viewed().TopLeft;
                    return Value.Of("$A:" + Place(book, corner.Row, corner.Column));
                }
            case "osversion":
                // What Excel 16 says on the 64 bits of Windows 10 and 11.
                return Value.Of("Windows (64-bit) NT 10.00");
            case "recalc":
                return Value.Of(book.CalculationMode == CalculationMode.Manual ? words.Manual : words.Automatic);
            case "release":
                return Value.Of("16.0");
            case "system":
                return Value.Of("pcdos");
            case "mode":
                return 1;
            case "osreturncode":
                return 0;
            default:
                return Value.NA;
        }
    }

    /// <summary>
    /// What CELL tells of a number format (measured): its class with the decimals of its first section ("F2", "C0",
    /// ",2", "P0", "S2", a date's or a time's kind "D1" to "D9", "G" for what has no class), "-" behind it where a color
    /// "()" where the first section has a parenthesis; in the letters of the culture's
    /// language. The currency sign is a built-in format's, a dollar sign as it is, or the culture's own sign between
    /// quotes, as files have it (measured in German: "€" between quotes is the currency sign, "$" between quotes, \$, \€
    /// and [$€-407] are not).
    /// </summary>
    internal static (string Class, bool Colored, bool Parentheses) FormatClass(NumberFormat format, Culture culture)
    {
        var words = culture.Info;
        if (!format.IsValid || format.IsGeneral)
            return (words.General, false, false);
        var sections = format.NumberSections;
        var numbers = sections.Length;
        if (numbers == 0)
            return (words.General, false, false);
        var first = sections[0];
        // A color for the numbers of the first or the second section, where there are two at least; a color of the zero's
        // or the text's section, or of a format with one section, counts not.
        var colored = numbers >= 2 && (sections[0].Color != 0 || sections[1].Color != 0);
        // An opening parenthesis of the first section for numbers, written as it is or after a backslash: not between
        // quotes, not as the character of a blank or a fill.
        var parentheses = false;
        if (numbers > 0)
        {
            foreach (var token in first.Tokens)
                parentheses |= token is { Kind: TokenKind.Literal, Text: { } text } && token.Raw is [not ('"' or '['), ..] && text.Contains('(');
        }
        string shown;
        if (sections.All(s => s.Tokens.Length == 0))
            shown = words.Hidden;
        else
        {
            shown = first.Kind switch
            {
                SectionKind.Date => DateClass(first, words),
                SectionKind.Number when first.HasDigits && !first.Fraction => NumberClass(first, culture),
                _ => words.General,
            };
        }
        return (shown + (colored ? "-" : "") + (parentheses ? "()" : ""), colored, parentheses);
    }

    /// <summary>
    /// A number section's class: a currency sign before a percent sign before an exponent before grouped thousands, each
    /// with the decimals of the section, fifteen at most.
    /// </summary>
    static string NumberClass(FormatSection section, Culture culture)
    {
        var words = culture.Info;
        var quoted = "\"" + culture.CurrencySymbol + "\"";
        var letter = section.Tokens.Any(t => t.Kind == TokenKind.Currency || t.Kind == TokenKind.Literal && (t.Raw == "$" || t.Raw == quoted)) ? words.Currency
            : section.Percents > 0 ? words.Percent
            : section.Scientific ? words.Scientific
            : section.Grouping ? words.Grouped
            : words.Fixed;
        return letter + Math.Min(section.DecimalDigits, 15).ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// A date section's class, by the order of its days, months and years: day month year D1, day month D2, month year
    /// D3, month day year D4, month day D5; weekdays and a language in brackets ([$-409]) count as days, so that
    /// "[$-409]mmm-yy" is D1 as Excel has it, and the year of an era (e) as something else ("d/m/e" is D2, "e/m/d"
    /// none). Without days, months and years: hours minutes seconds and AM/PM D6, hours
    /// minutes and AM/PM D7, hours minutes seconds D8, hours minutes D9. What else the section is has no class.
    /// </summary>
    static string DateClass(FormatSection section, InfoWords words)
    {
        Span<char> parts = stackalloc char[8];
        Span<char> times = stackalloc char[8];
        var (count, timed, elapsed) = (0, 0, false);
        foreach (var token in section.Tokens)
        {
            var part = token.Kind switch
            {
                TokenKind.Day => token.Count <= 2 ? 'd' : 'w',
                TokenKind.Month => 'm',
                TokenKind.Year => 'y',
                TokenKind.EraYear or TokenKind.Buddhist => 'e',
                TokenKind.Literal when token.Raw.StartsWith("[$", StringComparison.Ordinal) && token.Raw.Contains('-') => 'd',
                _ => '\0',
            };
            if (part != '\0')
            {
                if (count < parts.Length)
                    parts[count++] = part;
                continue;
            }
            var time = token.Kind switch
            {
                TokenKind.Hour => 'h',
                TokenKind.Minute => 'n',
                TokenKind.Second => 's',
                TokenKind.AmPm => 'a',
                _ => '\0',
            };
            elapsed |= token.Kind is TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds;
            if (time != '\0' && timed < times.Length)
                times[timed++] = time;
        }
        var order = parts[..count];
        if (count > 0)
        {
            var kind = order switch
            {
                ['d', 'm', 'y', ..] => 1,
                ['d', 'm', ..] => 2,
                ['m', 'y', ..] => 3,
                ['m', 'd', 'y', ..] => 4,
                ['m', 'd', ..] => 5,
                _ => 0,
            };
            return kind == 0 ? words.General : words.Date + kind.ToString(CultureInfo.InvariantCulture);
        }
        if (elapsed)
            return words.General;
        var clock = times[..timed] switch
        {
            ['h', 'n', 's', 'a'] => 0,
            ['h', 'n', 'a'] => 1,
            ['h', 'n', 's'] => 2,
            ['h', 'n'] => 3,
            _ => -1,
        };
        return clock < 0 ? words.General : words.Time + (words.FirstTime + clock).ToString(CultureInfo.InvariantCulture);
    }
}

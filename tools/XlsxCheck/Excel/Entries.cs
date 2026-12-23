using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Xml.Linq;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel what becomes of text a user types into a cell: a number, a date or a time, a percentage, an amount of
/// money, a fraction, a logical value, an error value, text, a formula; and the number format Excel gives the cell with
/// it, in cells of the general format and in cells formatted before. Each text goes into a cell of its own as typed in
/// Excel's language (FormulaLocal, a formula Formula2Local as today's Excel takes it); what the cell then holds goes to
/// tests/corpus/xlsx/questions/entries.tsv, which `XlsxCheck entered` holds the engine against. A line: the cell's
/// format before (Excel's own notation), the text typed, what the cell holds (n number, s text, b logical, e error,
/// f formula, refused), the value (a formula's text), the number format after as the saved file has it (a built-in
/// format's number, else its code), as Excel shows it in its language, the text the cell shows, the prefix character.
/// Tabs, line breaks and backslashes are written as \t, \n and \\.
/// </summary>
public static class Entries
{
    /// <summary>Texts typed into cells of the general format, as a user of German Excel types them.</summary>
    static readonly string[] Typed =
    [
        // Numbers.
        "5", "-5", "+5", "5,5", "-5,5", "0,5", ",5", "-,5", "5,", "05", "00123", "0123,40", "1.234", "1.234,5", "1.234,56",
        "1.234,567", "-1.234,5", "1.234.567", "1.234.567,891", "12.34", "1.23", "1.2345", "123.4567", "1,234", "1 234",
        "1 234,5", "123456789012", "1234567890123456789", "123,456789012345678", "0,1234567890123456789", "1E5", "1e5",
        "1,5E-3", "-1E-3", "1E+03", "1,23E+10", "1E307", "1E308", "1E-307", "1E-400", "1E400", "5 ", " 5", "  5,5  ", "5 5",
        "--5", "+-5", "-+5", "(5)", "(5,5)", "-(5)", "(-5)", "( 5 )", "5-", "5+", "1,5,5", "1..5", "0", "-0", "0,0", "000",
        "0,000", "1.000,00", "12,50", "1.234,0", "1.000,",
        // Numbers at the edges of what VALUE reads (tests/corpus/xlsx/questions/text/19-parts-more.txt).
        "%5 €", "%5€", "0E400", "0E-400", "1E000003", "1E00003", "1E-309", "0,0000001E-302", "0E5", "00000E1",
        "00000000000000000000000000000000000000000000000000000000000000001", "000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000001", "0,00000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000001", "10000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000",
        // Percentages.
        "5%", "5 %", "%5", "-5%", "5,5%", "5,55%", "5,555%", "0,5%", "1.234%", "1.234,5%", "(5%)", "(5)%", "5%%", "1E2%",
        "50%", "100%", "0%", "-0,5%", "12,50%", "5,0%", "5,%",
        // Amounts of money.
        "5€", "5 €", "€5", "€ 5", "-5 €", "€-5", "-€5", "(5 €)", "5,5 €", "5,50 €", "5,555 €", "1.234 €", "1.234,5 €",
        "€1.234,56", "5 EUR", "$5", "5$", "€", "5 € 5", "5%€", "€5%", "-5,50 €", "0 €", "5,00 €", "5,0 €", "5, €",
        // Fractions.
        "1/2", "3/4", "1/3", "12/13", "0 1/2", "1 1/2", "1 3/4", "-1 1/2", "1 1/16", "1 2/3", "1 10/16", "0 3/100", "1 1/0",
        "2 4/2", "1 1/2%", "1 1/2 €", "0 0/1", "1 /2", "1/ 2", " 1 1/2", "10 1/4", "1 123/456", "0 1/3", "1 12/8", "0 15/7",
        "1 1/9", "1 9/10", "1 100/3", "13/2", "1/13", "0/5", "5/0", "1/2/3", "(1 1/2)", "1 1/2-", "1,5 1/2", "1.000 1/2",
        // Dates.
        "1.5.2026", "01.05.2026", "1.5.26", "1.5.99", "1.5.29", "1.5.30", "1.5.", "1.5", "5.2026", "05.2026", "5.26",
        "Mai 2026", "Mai 26", "1. Mai 2026", "1. Mai", "1 Mai 2026", "1-Mai-2026", "1-Mai-26", "1-Mai", "Mai-26", "Mai-2026",
        "mai 2026", "Mai", "1.Mai", "2026-05-01", "2026/5/1", "2026-5", "5/1/2026", "1/5/2026", "5/2026", "1-5-2026", "1-5",
        "1/5", "31.2.2026", "29.2.2024", "29.2.2026", "1.13.2026", "0.5.2026", "29.2.1900", "1.1.1900", "31.12.1899",
        "31.12.9999", "1.1.10000", "1.5.2026 12:30", "1.5.2026 12:30:45", "1.5.26 7:05", "Mai 2026 12:30", "Januar 2026",
        "Jan 2026", "Jän 2026", "März 2026", "Mrz 2026", "Mär 2026", "Okt 2026", "Dez 26", "Montag", "Mo 1.5.2026",
        "Freitag, 1. Mai 2026", "1.5.2026,5", "2026", "15.5.2026 ", " 1.5.2026", "1.5.2026 0:00", "1.5.2026 25:00",
        "12/2026", "1. Januar", "Januar", "1/2/2026 12:30", "1/2 12:30", "12:30 1.5.2026", "1.5.2026 12:30 PM",
        "1.5.2026 12 PM", "Mai 2026 25:00", "1.5.2026 12:30,5", "1.5.2026 12:30:45,5", "1.5.2026 12:", "1.5.2026 :30", "1.5.2026  12:30",
        // Times.
        "12:30", "12:30:45", "12:30:45,5", "12:30:45,55", "12:30:45,555", "0:30", "7:05", "07:05", "25:00", "100:00",
        "100:00:00", "10000:00", "12:60", "12:30:60", "1:2:3", "12:30 PM", "12:30 AM", "12 PM", "12 AM", "12:30PM",
        "12:30 p", "12:30 a", "-12:30", "12:", ":30", "12.30", "12h30", "30:30", "0:00", "24:00", "12:30:45 PM", "1:30,5",
        "30:15,5", "12:30:45,5 PM", "0:00:00,5",
        // Logical values.
        "WAHR", "FALSCH", "wahr", "Wahr", "falsch", "TRUE", "FALSE", " WAHR", "WAHR ",
        // Error values.
        "#DIV/0!", "#NV", "#N/A", "#WERT!", "#VALUE!", "#BEZUG!", "#NAME?", "#ZAHL!", "#NULL!", "#ÜBERLAUF!", "#SPILL!",
        "#CALC!", "#KALK!", "#FELD!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#CONNECT!", "#BUSY!", "#GETTING_DATA",
        "#div/0!", "#nv", " #NV", "#NV ",
        // Texts.
        "abc", "'5", "'=1+1", "'abc", "''abc", "'", "' 5", "-", "+", "--", "-abc", "+abc", "@abc", "@", "@5", "1+1", "5-3",
        "1-2-3", "A1", "SUMME(1)", "5 kg", "kg 5", "N/A", "0x1F", "Ab:12", "a:b", "12:ab", " ", "  abc  ", "a\nb", "\t5",
        // Formulas.
        "=1+1", "+1+1", "-1+1", "+A1", "-A1", "=A1", "=SUMME(1;2)", "=1,5+1", "+5", "=5", "==5", "= 5", "=WAHR",
        "=summe(1;2)", "=@A1", "=A1:A3", "=1/0", "@SUMME(1;2)", "+SUMME(1;2)", "-SUMME(1;2)", "=+5%", "=5%", "=\"a\"",
        "=(1", "=1+", "=SUMME(1;2", "=", "=A1#", "+5%", "-5%", "+5 €", "-1.5.2026", "+1.5.2026", "+12:30", "-WAHR",
        "=+5", "=+A1", "=-5", "=+5+1", "=1++5", "=-+5", "=--5", "=+(5)", "=+WAHR", "=+\"a\"", "=SUMME((1", "=(SUMME(1",
        "=SUMME(1;(2", "=1+(2", "=WENN(1;2", "=SUMME(1;2)+(3", "=+5%+1", "=+1,5", "=+1E3",
        // How the file keeps what a formula writes: numbers, references, names, as Excel writes them anew.
        "=tabelle1!a1", "=SUMME(A3:A1)", "=SUMME(B1:A2)", "=$a$1", "=a:a", "=SUMME(2:1)", "=SUMME(B:A)", "={1,50.2;3.4}",
        "=1E15", "=1E16", "=123456789012345678", "=0,000001", "=1E-7", "=1,23E-10", "=1,0", "=5,", "=,5", "=00123",
        "=1E+307", "=1,5E3", "=12345678901234,5", "=0,30000000000000004", "=1234567890123456", "=0,1234567890123456789",
        "=100000000000000000000", "=1E-20", "=0,0001", "=0,00001", "=99999999999999999", "=1,5E+300", "=+ 5", "= +5",
        "=1E400", "=1E-400", "=0,1+0,2", "=12345678901234567890,5", "=1,25E2", "=WAHR+falsch", "=#nv", "=summe(a1;B2)",
        "=TABELLE1!A1:a2", "=Tabelle1!$A$1", "=wenn(a1>0;\"x\";\"y\")",
        "=SUMME($B1:A$2)", "=SUMME(B$2:$A1)", "=SUMME($B$2:A1)", "=SUMME(B:$A)", "=SUMME($2:1)", "='Tabelle1'!A1", "='tabelle1'!A1",
        "=Tabelle1:Tabelle1!A1", "=SUMME(tabelle1:TABELLE1!A1)", "=foo(1)", "=FOO(1)+1", "=1E308", "=1E-308", "=1E-307", "=-0", "=1,5E-309",
        "5E", "1,5E3", "1.000.000", "1.000.00", "1.000.000,5", "-1.234", "(1.234 €)", "1E+5", "1e-5", "5E+", "0,0", "-,5",
    ];

    /// <summary>Digits of other scripts and what may stand around a fraction, typed into cells of the general format; how large its parts may be.</summary>
    static readonly string[] Written =
    [
        "\u07c5", "\uff15", "\u00b2", "1 \u0661/\u0662", "\u0665E\u0662",
        "\u20ac 1 1/2", "-\u20ac 1 1/2", "\u20ac -1 1/2", "+1 1/2", "- 1 1/2", "% 1 1/2", "%1 1/2", "-1 1/2 \u20ac", "(1 1/2) \u20ac", "\u20ac (1 1/2)", "(\u20ac 1 1/2)",
        "(1 1/2%)", "(1 1/2)%", "-(1 1/2)", "(-1 1/2)", "\u20ac 1 1/2 \u20ac", "1 1/2 %", "$ 1 1/2",
        "1 40000/5", "1 32768/5", "1 32767/5", "1 5/32767", "1 5/32768", "001 1/2", "1 001/2", "1 1/002", "1 000001/2", "1.000.000 1/2", "1 0/5",
        "1  1/2", "1 +1/2", "1.00 1/2", "123456789012345 1/2", "1234567890123456 1/2", "12345678901234567890 1/2",
    ];

    /// <summary>Fractions alone, typed into cells of a number's format, where they are no dates.</summary>
    static readonly string[] Slashed =
    [
        "1/2", "-1/2", "+1/2", "- 1/2", "\u20ac 1/2", "1/2 \u20ac", "% 1/2", "1/2%", "1/2 %", "(1/2)", "\u20ac (1/2)", "001/2", "1/002", "40000/5", "32768/5", "32767/5", "5/32767", "5/32768",
        "1 /2", "1/ 2", "1/0", "0/5", "1/2/3", "1.000/5", "1,5/2", "\u0661/\u0662", " 1/2", "1/2 ",
    ];

    /// <summary>
    /// More formats a cell has before, Excel's built-in ones of every kind and a few of a user's own, each with texts that
    /// tell which kind of entry changes it.
    /// </summary>
    static readonly string[] Probed =
    [
        "#.##0,00", "#.##0 €;-#.##0 €", "#.##0,00 €;-#.##0,00 €", "#.##0,00 €;[Rot]-#.##0,00 €", "#.##0 ;(#.##0)",
        "#.##0 ;[Rot](#.##0)", "#.##0,00;(#.##0,00)", "#.##0,00;[Rot](#.##0,00)", "_-* #.##0_-;-* #.##0_-;_-* \"-\"_-;_-@_-",
        "_-* #.##0 €_-;-* #.##0 €_-;_-* \"-\" €_-;_-@_-", "_-* #.##0,00_-;-* #.##0,00_-;_-* \"-\"??_-;_-@_-", "mm:ss", "mm:ss,0",
        "##0,0E+0", "TT. MMM JJ", "h:mm:ss AM/PM", "0,00 €", "TT.MM.JJ", "JJJJ-MM-TT", "0,000%", "# ???/???", "[hh]:mm",
    ];

    /// <summary>Texts that tell which kind of entry changes a cell's format.</summary>
    static readonly string[] Probes = ["5", "1E5", "5%", "5 €", "1 1/2", "1/2", "1.5.2026", "Mai 2026", "12:30", "1.5.2026 12:30", "'5"];

    /// <summary>Two texts typed one after the other into a cell of the general format: what the first leaves for the second.</summary>
    static readonly (string First, string Second)[] Sequences =
    [
        ("'5", "6"), ("'5", "abc"), ("'5", "=1+1"), ("'5", "1.5.2026"), ("5%", "7"), ("5%", "abc"), ("5%", "1/2"),
        ("1.5.2026", "8"), ("1.5.2026", "12:30"), ("1.5.2026", "abc"), ("1.5.2026", "1/2"), ("12:30", "1.5.2026"),
        ("5 €", "1.5.2026"), ("5 €", "5,5 €"), ("1 1/2", "5%"), ("1E5", "5"), ("5,5%", "5%"), ("1.234", "5"),
        ("1.234", "1.234,5"), ("=1+1", "5%"), ("abc", "5"), ("1.5.2026", ""),
    ];

    /// <summary>Formats a cell has before, in Excel's own notation, with what is typed into each.</summary>
    static readonly string[] Formats =
    [
        "@", "0%", "0,00", "TT.MM.JJJJ", "hh:mm", "# ?/?", "#.##0,00 €", "0,00E+00", "#.##0", "0", "0,00%", "TT.MM.JJJJ hh:mm",
        "[h]:mm:ss", "MMM JJ", "TTTT", "0 \"kg\"", "#.##0 €;[Rot]-#.##0 €", "_-* #.##0,00 €_-;-* #.##0,00 €_-;_-* \"-\"?? €_-;_-@_-",
        "# ??/??", "h:mm AM/PM", "[Rot]0,00", "0,0", "hh:mm:ss", "TT. MMM",
    ];

    /// <summary>Texts typed into cells formatted before.</summary>
    static readonly string[] Mixed =
    [
        "5", "-5", "5,5", "1.234,5", "1E5", "00123", "(5)", "5%", "5,5%", "5 €", "5,5 €", "1 1/2", "1 1/16", "1/2", "12/13",
        "5/2026", "1/5/2026", "13/2", "1.5.2026", "Mai 2026", "1.5", "1. Mai", "1.5.", "1.5.2026 12:30", "12:30", "12:30:45",
        "25:00", "12:30 PM", "12:30:45,5", "WAHR", "#NV", "abc", "'5", "=1+1", "1.234 €",
    ];

    [SupportedOSPlatform("windows")]
    public static int Run(string? output)
    {
        var asked = new List<(string Format, string Text)>();
        foreach (var text in Typed)
            asked.Add(("Standard", text));
        foreach (var format in Formats)
            foreach (var text in Mixed)
                asked.Add((format, text));
        foreach (var format in Probed)
            foreach (var text in Probes)
                asked.Add((format, text));
        foreach (var (first, second) in Sequences)
            asked.Add(("then:" + first, second));
        foreach (var text in Written)
            asked.Add(("Standard", text));
        foreach (var text in Slashed)
            asked.Add(("0,00", text));
        var lines = new StringBuilder();
        var answers = new List<(string Kind, string Value, string Local, string Text, string Prefix)>();
        var folder = Path.Combine(Path.GetTempPath(), "FreeSlate-entries-" + Environment.ProcessId);
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "entries.xlsx");
        // Runs of several working trees ask in turn.
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
        {
            Console.Error.WriteLine("entries: another run has held Excel for 20 minutes; try again.");
            return 1;
        }
        var refused = 0;
        try
        {
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromMinutes(10) };
            excel.Step(() =>
            {
                dynamic book = excel.Application.Workbooks.Add();
                try
                {
                    dynamic sheet = book.Worksheets[1];
                    sheet.Columns[1].ColumnWidth = 60;
                    for (var i = 0; i < asked.Count; i++)
                    {
                        var (format, text) = asked[i];
                        dynamic cell = sheet.Cells[i + 1, 1];
                        if (format.StartsWith("then:", StringComparison.Ordinal))
                            cell.FormulaLocal = format[5..];
                        else if (format != "Standard")
                            cell.NumberFormatLocal = format;
                        string kind, value;
                        try
                        {
                            // A formula as today's Excel takes it typed; anything else as typed into the cell.
                            if (text.StartsWith('=') && text.Length > 1)
                                cell.Formula2Local = text;
                            else
                                cell.FormulaLocal = text;
                            (string, string) held = Held(cell);
                            (kind, value) = held;
                        }
                        catch (COMException)
                        {
                            (kind, value) = ("refused", "");
                            refused++;
                        }
                        answers.Add((kind, value, (string)cell.NumberFormatLocal, (string)cell.Text, (string)cell.PrefixCharacter));
                    }
                    book.SaveAs(path, 51);
                }
                finally
                {
                    ExcelSession.Close(book);
                }
                return 0;
            });
        }
        finally
        {
            turn.Release();
        }
        var stored = StoredFormats(path, asked.Count);
        Directory.Delete(folder, recursive: true);
        for (var i = 0; i < asked.Count; i++)
        {
            var (format, text) = asked[i];
            var (kind, value, local, shown, prefix) = answers[i];
            lines.Append(Escape(format)).Append('\t').Append(Escape(text)).Append('\t').Append(kind).Append('\t').Append(Escape(value))
                .Append('\t').Append(Escape(stored[i])).Append('\t').Append(Escape(local)).Append('\t').Append(Escape(shown))
                .Append('\t').Append(Escape(prefix)).Append('\n');
        }
        File.WriteAllText(output ?? Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "entries.tsv"), lines.ToString(), new UTF8Encoding(false));
        Console.Error.WriteLine($"entries: {asked.Count} texts typed, {refused} refused");
        return 0;
    }

    /// <summary>
    /// The number format of each cell of the first column as the saved workbook has it: a built-in format's number, else
    /// the format's code; a quote prefix the cell's format has follows after a blank as "quoted".
    /// </summary>
    static string[] StoredFormats(string path, int count)
    {
        var result = Enumerable.Repeat("0", count).ToArray();
        using var zip = ZipFile.OpenRead(path);
        XElement Part(string name)
        {
            using var stream = (zip.GetEntry(name) ?? throw new InvalidDataException($"The saved workbook has no {name}.")).Open();
            return XDocument.Load(stream).Root!;
        }
        var styles = Part("xl/styles.xml");
        var main = styles.Name.Namespace;
        var codes = styles.Element(main + "numFmts")?.Elements(main + "numFmt")
            .ToDictionary(f => (int)f.Attribute("numFmtId")!, f => (string)f.Attribute("formatCode")!) ?? [];
        var formats = styles.Element(main + "cellXfs")!.Elements(main + "xf").ToList();
        var sheet = Part("xl/worksheets/sheet1.xml");
        foreach (var cell in sheet.Descendants(main + "c"))
        {
            if (!FreeSlate.Xlsx.CellRef.TryParse((string?)cell.Attribute("r"), out var place) || place.Column != 0 || place.Row >= count)
                continue;
            var format = formats[(int?)cell.Attribute("s") ?? 0];
            var id = (int?)format.Attribute("numFmtId") ?? 0;
            var written = codes.TryGetValue(id, out var code) ? code : id.ToString(CultureInfo.InvariantCulture);
            result[place.Row] = (string?)format.Attribute("quotePrefix") is "1" or "true" ? written + " quoted" : written;
        }
        return result;
    }

    /// <summary>What a cell holds: its kind and its value, a formula's text in English.</summary>
    static (string Kind, string Value) Held(dynamic cell)
    {
        if ((bool)cell.HasFormula)
            return ("f", (string)cell.Formula2);
        object? value = cell.Value2;
        return value switch
        {
            null => ("empty", ""),
            double number => ("n", number.ToString("R", CultureInfo.InvariantCulture)),
            string text => ("s", text),
            bool logical => ("b", logical ? "TRUE" : "FALSE"),
            int error => ("e", ErrorText(error)),
            _ => ("?", Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""),
        };
    }

    /// <summary>A cell's value (Value2) as a line of the file has it.</summary>
    public static string Value(object? value) => value switch
    {
        null => "",
        double number => number.ToString("R", CultureInfo.InvariantCulture),
        bool logical => logical ? "TRUE" : "FALSE",
        int error => ErrorText(error),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
    };

    static string ErrorText(int error)
    {
        var code = error - unchecked((int)0x800A0000) - 2000;
        return code is >= 0 and < 256 && Enum.IsDefined((FreeSlate.Xlsx.CellError)code) ? FreeSlate.Xlsx.CellErrors.Text((FreeSlate.Xlsx.CellError)code) : "#" + code;
    }

    /// <summary>A text for a line of the file: tabs, line breaks and backslashes written out.</summary>
    public static string Escape(string text) =>
        text.Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\n", "\\n").Replace("\r", "\\r");

    /// <summary>A text from a line of the file.</summary>
    public static string Unescape(string text)
    {
        if (text.IndexOf('\\') < 0)
            return text;
        var result = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '\\' && i + 1 < text.Length)
            {
                result.Append(text[++i] switch { 't' => '\t', 'n' => '\n', 'r' => '\r', var c => c });
                continue;
            }
            result.Append(text[i]);
        }
        return result.ToString();
    }
}

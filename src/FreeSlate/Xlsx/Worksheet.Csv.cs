using System.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

// Comma-separated files as Excel 16 reads and writes them (measured, XlsxCheck csvtruth and tests/corpus/xlsx/csv).
public sealed partial class Worksheet
{
    /// <summary>
    /// Of a value longer than this read from a file Excel keeps this many characters in the cell, passes over the next
    /// one and goes on with the rest in a new row (measured).
    /// </summary>
    const int LongestRead = 32759;

    /// <summary>
    /// The sheet as Excel saves it as a CSV file or a text file: the rows of the used range (<see cref="UsedRange"/>,
    /// so from its first row and column, empty cells with a format of their own included), each cell's value as its
    /// number format shows it in the culture (General numbers with up to eleven characters, whatever the column's
    /// width), values that hold the separator, the culture's list separator (also between tabs), a quotation mark, a
    /// tab or a line break between quotation marks, each row ended with a carriage return and a line feed. Formulas
    /// give the values they have: calculate first what changed.
    /// </summary>
    public byte[] ToCsv(CsvOptions? options = null)
    {
        options ??= new CsvOptions();
        var culture = options.Culture;
        var separator = options.Separator ?? (options.Encoding == CsvEncoding.Utf16 || options.TabDelimited ? '\t' : culture.ListSeparator);
        var text = new StringBuilder();
        if (UsedRange is { } used)
        {
            for (var row = used.Row; row <= used.LastRow; row++)
            {
                for (var column = used.Column; column <= used.LastColumn; column++)
                {
                    if (column > used.Column)
                        text.Append(separator);
                    var value = this[row, column];
                    if (value.IsEmpty)
                        continue;
                    var format = Style(row, column).NumberFormat(culture);
                    // A rich value as the text its cell shows, a picture as its alternative text (measured).
                    var shown = value.Rich is { } rich ? RichShown.Text(rich, format, culture, Workbook.Date1904) : format.Format(value, culture, Workbook.Date1904).Text;
                    if (shown.AsSpan().IndexOfAny(separator, culture.ListSeparator, '"') >= 0 || shown.AsSpan().IndexOfAny('\t', '\r', '\n') >= 0)
                        text.Append('"').Append(shown.Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
                    else
                        text.Append(shown);
                }
                text.Append("\r\n");
            }
        }
        else
            text.Append("\r\n");
        return options.Encoding switch
        {
            CsvEncoding.Utf8 => [0xEF, 0xBB, 0xBF, .. Encoding.UTF8.GetBytes(text.ToString())],
            CsvEncoding.Utf16 => [0xFF, 0xFE, .. Encoding.Unicode.GetBytes(text.ToString())],
            _ => Windows1252.Encode(text.ToString()),
        };
    }

    /// <inheritdoc cref="ToCsv(CsvOptions?)"/>
    public void SaveCsv(Stream output, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        output.Write(ToCsv(options));
    }

    /// <inheritdoc cref="ToCsv(CsvOptions?)"/>
    public void SaveCsv(string path, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        File.WriteAllBytes(path, ToCsv(options));
    }

    /// <summary>
    /// Reads a CSV file into the sheet, as <see cref="Workbook.OpenCsv(byte[], string, CsvOptions?)"/> describes;
    /// whether the formulas read are to be calculated, as in a CSV file, and not left for later, as in a text file.
    /// </summary>
    internal bool ReadCsv(ReadOnlySpan<byte> bytes, CsvOptions options)
    {
        var text = DecodeCsv(bytes, out var unicode, out var utf8);
        var culture = options.Culture;
        // Excel reads a file of UTF-16 as a text file whatever its name, and one of UTF-8 after a byte order mark as a
        // CSV file whatever its name (measured with .csv and .txt).
        var textFile = unicode || options.TabDelimited && !utf8;
        // A file of fewer than four bytes has its values separated by tabs (measured: "a,b" is one value), and so has
        // a text file (measured: "a,b<tab>c" is "a,b" and "c", and "a,b<tab>c" after a byte order mark of UTF-8 is
        // "a" and "b<tab>c").
        var separator = options.Separator ?? (textFile || bytes.Length < 4 ? '\t' : culture.ListSeparator);
        var at = 0;
        if (options.Separator == null && SeparatorLine(text, ref at) is { } named)
            separator = named;
        var year = (Workbook.Clock?.Invoke() ?? DateTime.Now).Year;
        var (row, column) = (0, 0);
        var field = new StringBuilder();
        var before = Culture.EarliestYear;
        // Excel reads the years of a text file as Windows' settings have them: 1950 to 2049 (measured).
        Culture.EarliestYear = 1950;
        try
        {
            while (at < text.Length && row < Grid.Rows)
            {
                // A value between quotation marks where it begins with one (two of them stand for one), then what
                // follows up to the separator as it stands; else the text up to the separator or the line's end.
                field.Clear();
                var quoted = text[at] == '"';
                if (quoted)
                    at++;
                var cut = false;
                while (at < text.Length)
                {
                    var c = text[at];
                    if (quoted)
                    {
                        if (c == '"')
                        {
                            if (at + 1 >= text.Length || text[at + 1] != '"')
                            {
                                quoted = false;
                                at++;
                                continue;
                            }
                            at++;
                        }
                    }
                    else if (c == separator || c is '\r' or '\n')
                        break;
                    field.Append(c);
                    at++;
                    if (field.Length == LongestRead && at < text.Length)
                    {
                        cut = true;
                        at++;
                        break;
                    }
                }
                if (column < Grid.Columns)
                    EnterRead(row, column, field.ToString(), culture, year, textFile);
                if (cut)
                {
                    (row, column) = (row + 1, 0);
                    continue;
                }
                if (at >= text.Length)
                    break;
                if (text[at] == separator)
                {
                    at++;
                    column++;
                    continue;
                }
                // A line ends with a carriage return, a line feed, or both.
                at += text[at] == '\r' && at + 1 < text.Length && text[at + 1] == '\n' ? 2 : 1;
                (row, column) = (row + 1, 0);
            }
        }
        finally
        {
            Culture.EarliestYear = before;
        }
        return !textFile;
    }

    /// <summary>
    /// The text of a file's bytes: UTF-8 after its byte order mark (a file of the mark alone is none), UTF-16 after
    /// its mark (little-endian only: big-endian is read as the code page), else the Windows code page of Western
    /// languages. Zero characters are left out, as Excel leaves them.
    /// </summary>
    static string DecodeCsv(ReadOnlySpan<byte> bytes, out bool unicode, out bool utf8)
    {
        (unicode, utf8) = (false, false);
        string text;
        if (bytes.Length > 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
        {
            utf8 = true;
            text = Encoding.UTF8.GetString(bytes[3..]);
        }
        else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
        {
            unicode = true;
            text = Encoding.Unicode.GetString(bytes[2..]);
        }
        else
            text = Windows1252.Decode(bytes);
        return text.Contains('\0') ? text.Replace("\0", "", StringComparison.Ordinal) : text;
    }

    /// <summary>
    /// The separator a first line "sep=;" names (in any case of letters, blanks after it, the line between quotation
    /// marks too), with the place after the line; null where the file begins otherwise. A line "sep=" with no
    /// character or more than one leaves the values separated by tabs, the line itself read as values where it holds
    /// more than one (measured).
    /// </summary>
    static char? SeparatorLine(string text, ref int at)
    {
        var start = text.StartsWith('"') ? 1 : 0;
        if (text.Length < start + 4 || !text.AsSpan(start, 4).Equals("sep=", StringComparison.OrdinalIgnoreCase))
            return null;
        var end = start + 4;
        if (end == text.Length || text[end] is '\r' or '\n')
        {
            at = LineAfter(text, end);
            return '\t';
        }
        var separator = text[end++];
        if (start == 1)
        {
            if (end >= text.Length || text[end] != '"')
                return '\t';
            end++;
        }
        while (end < text.Length && text[end] == ' ')
            end++;
        if (end < text.Length && text[end] is not ('\r' or '\n'))
            return '\t';
        at = LineAfter(text, end);
        return separator;

        static int LineAfter(string text, int end) =>
            end >= text.Length ? end : end + (text[end] == '\r' && end + 1 < text.Length && text[end + 1] == '\n' ? 2 : 1);
    }

    /// <summary>
    /// A value read from a file into a cell as Excel takes it: a formula where it begins with an equals sign and Excel
    /// takes the rest as one, or with a plus or minus sign and is no number ("-A1", "-(5)"), or with an at sign before
    /// a function's name ("@SUM(1)"); else a number with the format its notation brings, a date, a logical or an error
    /// value by the culture's names; else the text as it stands, an apostrophe in front included.
    /// </summary>
    void EnterRead(int row, int column, string text, Culture culture, int year, bool later)
    {
        if (text.Length == 0)
            return;
        if (text.Length > 1 && text[0] == '=')
        {
            if (!ReadFormula(row, column, text, culture, later))
                SetValue(row, column, CellValue.From(text));
            return;
        }
        if (text.Length > 1 && text[0] == '@')
        {
            if (!FunctionCalled(text.AsSpan(1), culture) || !ReadFormula(row, column, "=" + text[1..], culture, later))
                SetValue(row, column, CellValue.From(text));
            return;
        }
        if (text[0] == '#')
        {
            foreach (var error in Enum.GetValues<CellError>())
            {
                // Measured: no name of #BUSY! is read as the error.
                if (error != CellError.Busy && culture.Language.IsError(text, error))
                {
                    SetValue(row, column, CellValue.From(error));
                    return;
                }
            }
        }
        var value = culture.ReadEntry(text, Workbook.Date1904, year, slashIsDate: true, out var shape, file: true);
        if (value.IsText && text.Length > 1 && text[0] is '+' or '-' && ReadFormula(row, column, "=" + text, culture, later))
            return;
        SetValue(row, column, value);
        if (culture.EntryFormat(shape, file: true) is { } code)
            PutNumberFormat(row, column, code);
    }

    /// <summary>A part of a text a macro splits, read as from a file; formulas are calculated at once.</summary>
    internal void EnterSplit(int row, int column, string text, Culture culture) => EnterRead(row, column, text, culture, (Workbook.Clock?.Invoke() ?? DateTime.Now).Year, later: false);

    /// <summary>Whether a text begins with a function's name and its opening parenthesis: what makes "@SUM(1)" a formula.</summary>
    static bool FunctionCalled(ReadOnlySpan<char> text, Culture culture)
    {
        var open = text.IndexOf('(');
        if (open <= 0)
            return false;
        var name = text[..open].ToString();
        var english = culture.EnglishFunction(name);
        return Calc.Functions.Find(english) != null && culture.FunctionName(english).Equals(name, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Sets a formula read from a file as one of the older kind, as Excel enters it; false where Excel takes the text
    /// as none. One read from a text file is left for later as Excel leaves it: 0 until the workbook is calculated,
    /// and marked to be calculated then (ca, measured: =1+2 is 0 in the cell and in the CSV file saved).
    /// </summary>
    bool ReadFormula(int row, int column, string text, Culture culture, bool later)
    {
        string written;
        try
        {
            written = Plain(text, row, column, culture, close: false, ReferenceStyle.A1, out _, out _);
        }
        catch (FormatException)
        {
            return false;
        }
        SetFormula(row, column, written);
        if (later)
        {
            ref var cell = ref Formatted(row, column);
            cell.SetValue(CellValue.From(0.0));
            cell.Flags |= CellFlags.Always;
        }
        return true;
    }
}

/// <summary>The Windows code page of Western languages (1252), which Excel reads and writes text files in.</summary>
static class Windows1252
{
    /// <summary>The characters of the bytes 128 to 159; the five the code page leaves out stand for themselves.</summary>
    static readonly char[] High =
    [
        '\u20AC', '\u0081', '\u201A', '\u0192', '\u201E', '\u2026', '\u2020', '\u2021', '\u02C6', '\u2030', '\u0160', '\u2039', '\u0152', '\u008D', '\u017D', '\u008F',
        '\u0090', '\u2018', '\u2019', '\u201C', '\u201D', '\u2022', '\u2013', '\u2014', '\u02DC', '\u2122', '\u0161', '\u203A', '\u0153', '\u009D', '\u017E', '\u0178',
    ];

    public static string Decode(ReadOnlySpan<byte> bytes)
    {
        var text = new char[bytes.Length];
        for (var i = 0; i < bytes.Length; i++)
            text[i] = bytes[i] is >= 0x80 and < 0xA0 ? High[bytes[i] - 0x80] : (char)bytes[i];
        return new string(text);
    }

    /// <summary>
    /// The bytes of a text: a character the code page has no place for becomes a question mark, each half of a pair
    /// of surrogates one (measured: Excel writes no look-alike, "ā" is "?"); the control characters 128 to 159 stand
    /// for themselves.
    /// </summary>
    public static byte[] Encode(string text)
    {
        var bytes = new byte[text.Length];
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c < 0x100)
                bytes[i] = (byte)c;
            else
            {
                var at = Array.IndexOf(High, c);
                bytes[i] = at >= 0 ? (byte)(0x80 + at) : (byte)'?';
            }
        }
        return bytes;
    }
}

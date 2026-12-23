using System.Text;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Splits the texts of a column into columns (see <see cref="Worksheet.TextToColumns(RangeRef, CellRef, TextToColumnsOptions)"/>).</summary>
static class TextSplitter
{
    /// <summary>What Excel says when texts of several columns are to be split.</summary>
    const string OneColumn = "Only one column can be split at a time.";

    public static void Split(Worksheet sheet, RangeRef range, CellRef destination, TextToColumnsOptions options)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        Refusals.Unshared(sheet.Workbook);
        if (range.Columns != 1)
            throw new InvalidOperationException(OneColumn);
        sheet.Load();
        range = range with { LastRow = Math.Min(range.LastRow, Math.Max(range.Row, sheet.Cells.RowCount - 1)) };
        var lines = new List<string>[range.Rows];
        for (var i = 0; i < lines.Length; i++)
        {
            var text = sheet.Entered(range.Row + i, range.Column, options.Notation) ?? "";
            // Only the first line of a text is split (measured).
            if (text.IndexOf('\n') is >= 0 and var end)
                text = text[..end];
            var fields = text.Length == 0 ? [] : options.Starts != null ? Widths(text, options.Starts) : Fields(text, options);
            lines[i] = [.. fields.Where((_, f) => Kind(options, f) != TextColumnKind.Skip)];
        }
        var width = lines.Max(l => l.Count);
        var placed = new RangeRef(destination.Row, destination.Column, destination.Row + range.Rows - 1, destination.Column + Math.Max(width, 1) - 1);
        if (!new CellRef(placed.LastRow, placed.LastColumn).IsValid)
            throw new InvalidOperationException(Refusals.OffSheet);
        RangeEditor.Locked(sheet, placed);
        RangeEditor.Refuse(sheet, placed, merges: false, contents: true);
        // All the cells the longest line fills are written over, also those a shorter one has nothing for (measured).
        RangeEditor.Overwrite(sheet, placed, CellClear.Contents);
        TextColumnKind[] kinds = [.. Enumerable.Range(0, width + options.Columns.Count).Select(f => Kind(options, f)).Where(k => k != TextColumnKind.Skip)];
        var culture = sheet.Workbook.Culture;
        var read = options.Notation == null ? null : Culture.English(options.DecimalSeparator ?? culture.DecimalSeparator, options.ThousandsSeparator ?? culture.GroupSeparator);
        for (var i = 0; i < lines.Length; i++)
        {
            for (var f = 0; f < lines[i].Count; f++)
            {
                if (lines[i][f] is not { Length: > 0 } part)
                    continue;
                var (row, column) = (placed.Row + i, placed.Column + f);
                // What a macro splits is read as a text file in English is, with the separators of the user or those named (measured).
                if (read != null && kinds[f] == TextColumnKind.General)
                    sheet.EnterSplit(row, column, Trailed(part, options), read);
                else
                    Enter(sheet, row, column, part, kinds[f], options);
            }
        }
        TableEditor.Grow(sheet, placed, right: false);
        RangeEditor.Done(sheet.Workbook, [sheet]);
    }

    static TextColumnKind Kind(TextToColumnsOptions options, int field) => field < options.Columns.Count ? options.Columns[field] : TextColumnKind.General;

    /// <summary>
    /// The parts of a text between delimiters, as a text file has them: a part begun with the quotation mark reaches to
    /// the next single one, whatever stands between, two of them being one; what follows up to the delimiter belongs
    /// to it (measured: "x,y",z split at semicolons is x,y,z).
    /// </summary>
    internal static List<string> Fields(string text, TextToColumnsOptions options)
    {
        var fields = new List<string>();
        var field = new StringBuilder();
        for (var i = 0; ; i++)
        {
            if (field.Length == 0 && i < text.Length && text[i] == options.Quote)
            {
                for (i++; i < text.Length; i++)
                {
                    if (text[i] == options.Quote && (++i >= text.Length || text[i] != options.Quote))
                        break;
                    field.Append(text[i]);
                }
            }
            while (i < text.Length && !options.Delimiters.Contains(text[i]))
                field.Append(text[i++]);
            fields.Add(field.ToString());
            field.Clear();
            if (options.Consecutive)
            {
                while (i + 1 < text.Length && options.Delimiters.Contains(text[i + 1]))
                    i++;
            }
            if (i >= text.Length)
                return fields;
        }
    }

    /// <summary>The parts of a text that begin at given characters, without the blanks around them.</summary>
    internal static List<string> Widths(string text, IReadOnlyList<int> starts)
    {
        // The first part begins with the text, whatever the first place named (measured: 2, 4 cut abcdef into ab, cd, ef).
        int[] from = [.. starts.Prepend(0).Where(s => s >= 0).Distinct().Order()];
        var fields = new List<string>();
        for (var i = 0; i < from.Length && from[i] < text.Length; i++)
            fields.Add(text[from[i]..(i + 1 < from.Length ? Math.Min(from[i + 1], text.Length) : text.Length)].Trim(' '));
        return fields;
    }

    internal static void Enter(Worksheet sheet, int row, int column, string text, TextColumnKind kind, TextToColumnsOptions options)
    {
        var book = sheet.Workbook;
        var culture = book.Culture;
        if (kind == TextColumnKind.Text)
        {
            sheet.PutNumberFormat(row, column, "@");
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        if (kind != TextColumnKind.General && Date(text, kind, book) is var (date, shape))
        {
            sheet.SetValue(row, column, date);
            if (culture.EntryFormat(shape) is { } code)
                sheet.PutNumberFormat(row, column, code);
            return;
        }
        // An apostrophe is nothing but a character here, and what is no formula is a text (measured).
        if (text[0] == '\'')
        {
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        if (Number(text, options, book) is not { } typed)
        {
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        try
        {
            sheet.Take(row, column, typed, options.Read);
        }
        catch (FormatException)
        {
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        if (typed != text && sheet[row, column].IsText)
            sheet.SetValue(row, column, CellValue.From(text));
    }

    /// <summary>
    /// A text as the culture's user would type it: numbers written with other separators with the culture's own, a minus
    /// sign behind a number put before it. Null for a text that stays one because its separators are not those named,
    /// though they would make a number, a date or a time of it elsewhere (measured: 2,5 and 12'34 where the comma or the
    /// apostrophe separates thousands).
    /// </summary>
    static string? Number(string text, TextToColumnsOptions options, Workbook book)
    {
        var culture = book.Culture;
        var (point, group) = (options.DecimalSeparator ?? culture.DecimalSeparator, options.ThousandsSeparator ?? culture.GroupSeparator);
        var typed = Trailed(text, options);
        if (point == culture.DecimalSeparator && group == culture.GroupSeparator)
            return typed;
        var numeric = typed.Any(char.IsAsciiDigit) && typed.All(c => char.IsAsciiDigit(c) || c == point || c == group || c is ' ' or '+' or '-' or '(' or ')' or '%' or 'E' or 'e' || culture.CurrencySymbol.Contains(c));
        if (numeric && typed.Count(c => c == point) <= 1)
        {
            var own = typed.Replace(group.ToString(), "\u0001").Replace(point, culture.DecimalSeparator).Replace("\u0001", culture.GroupSeparator.ToString());
            if (own == typed)
                return typed;
            culture.ReadEntry(own, book.Date1904, 2000, true, out var shape);
            return shape is EntryShape.Date or EntryShape.DayMonth or EntryShape.MonthYear or EntryShape.DayMonthYear or EntryShape.DateTime or EntryShape.Time or EntryShape.TimeSeconds ? null : own;
        }
        // A text the culture's own separators would make a number is none with others.
        return typed.Any(char.IsAsciiDigit) && typed.All(c => char.IsAsciiDigit(c) || c == culture.DecimalSeparator || c == culture.GroupSeparator || c is ' ' or '+' or '-') && typed.Count(c => c == culture.DecimalSeparator) == 1
            ? null : typed;
    }

    /// <summary>A number with its minus sign put before it where it stands behind it.</summary>
    static string Trailed(string text, TextToColumnsOptions options) =>
        options.TrailingMinus && text.Length > 1 && text[^1] == '-' && text.TrimStart(' ') is { } number && char.IsAsciiDigit(number[0]) ? "-" + text[..^1].Trim(' ') : text;

    static readonly char[] between = ['.', '/', '-', ' '];

    /// <summary>
    /// A date whose parts stand in the order a column's kind names: three numbers with a point, slash, hyphen or blank
    /// between them, the month also by its name, or six or eight digits in a row; two numbers are a day and a month, in
    /// the order the culture does not have where the kind begins with the year (measured). Null for a text that is none.
    /// </summary>
    static (CellValue Value, EntryShape Shape)? Date(string text, TextColumnKind kind, Workbook book)
    {
        var order = kind switch
        {
            TextColumnKind.MonthDayYear => "mdy", TextColumnKind.DayMonthYear => "dmy", TextColumnKind.YearMonthDay => "ymd",
            TextColumnKind.MonthYearDay => "myd", TextColumnKind.DayYearMonth => "dym", _ => "ydm",
        };
        var culture = book.Culture;
        string[] parts;
        var trimmed = text.Trim(' ');
        if (trimmed.Length is 6 or 8 && trimmed.All(char.IsAsciiDigit))
        {
            var (from, year) = (0, trimmed.Length - 4);
            parts = new string[3];
            for (var i = 0; i < 3; i++)
            {
                var length = order[i] == 'y' ? year : 2;
                parts[i] = trimmed.Substring(from, length);
                from += length;
            }
        }
        else
            parts = trimmed.Split(between, StringSplitOptions.RemoveEmptyEntries);
        var today = book.Clock?.Invoke() ?? DateTime.Now;
        if (parts.Length == 2 && parts.All(p => p.Length <= 2 && p.All(char.IsAsciiDigit)))
        {
            var dayFirst = culture.DayFirst;
            if (kind is TextColumnKind.YearMonthDay or TextColumnKind.YearDayMonth)
                dayFirst = !dayFirst;
            else if (kind is TextColumnKind.MonthDayYear or TextColumnKind.DayMonthYear)
                dayFirst = kind == TextColumnKind.DayMonthYear;
            var (first, second) = (int.Parse(parts[0]), int.Parse(parts[1]));
            return Serial(today.Year, dayFirst ? second : first, dayFirst ? first : second) is { } day ? (day, EntryShape.DayMonth) : null;
        }
        if (parts.Length != 3)
            return null;
        var named = false;
        var values = new Dictionary<char, int>();
        for (var i = 0; i < 3; i++)
        {
            if (parts[i].Length <= 4 && parts[i].All(char.IsAsciiDigit))
                values[order[i]] = int.Parse(parts[i]);
            else if (order[i] == 'm' && culture.Month(parts[i]) is > 0 and var month)
                (values['m'], named) = (month, true);
            else
                return null;
        }
        if (parts[order.IndexOf('d')].Length > 2 || !named && parts[order.IndexOf('m')].Length > 2)
            return null;
        // Years of two digits are those from 1930 to 2029, as in a date typed; read from a file those from 1950 to 2049 (measured).
        var early = Culture.EarliestYear == 0 ? 1930 : Culture.EarliestYear;
        var full = values['y'] >= 100 ? values['y'] : values['y'] < early - 1900 ? 2000 + values['y'] : 1900 + values['y'];
        return Serial(full, values['m'], values['d']) is { } value ? (value, named ? EntryShape.DayMonthYear : EntryShape.Date) : null;

        CellValue? Serial(int y, int m, int d) =>
            m is >= 1 and <= 12 && d >= 1 && d <= DateSerial.DaysInMonth(y, m, book.Date1904) && DateSerial.FromDate(y, m, d, book.Date1904) is { } serial ? (CellValue?)CellValue.From((double)serial) : null;
    }
}

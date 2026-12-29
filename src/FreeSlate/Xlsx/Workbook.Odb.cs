using System.Globalization;
using System.Text;
using FreeSlate.Fonts;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;
using FreeSlate.Odf;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate;

// Databases of OpenDocument (.odb), which LibreOffice Base writes: each table a sheet.
public sealed partial class Workbook
{
    /// <summary>Opens a database of OpenDocument (.odb); see <see cref="OpenOdb(byte[], FontLocator?)"/>.</summary>
    public static Workbook OpenOdb(string path, FontLocator? fonts = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenOdb(File.ReadAllBytes(path), fonts);
    }

    /// <summary>
    /// Opens a database of OpenDocument (.odb) whose data lie in the file, as LibreOffice Base keeps them: each table becomes a
    /// sheet of its name with a table on it, its columns with their names, its values numbers, texts, logical values, dates and
    /// times. Rows beyond those of a sheet stay out, and so do bytes, pictures for one. The database's queries become queries of the
    /// workbook (<see cref="Queries"/>) that ask these tables; each is worked out when it is loaded or looked at. Forms and reports
    /// are not shown. A file that only names a database elsewhere is refused.
    /// </summary>
    /// <exception cref="InvalidDataException">The file is damaged, or its database lies outside of it.</exception>
    public static Workbook OpenOdb(byte[] bytes, FontLocator? fonts = null) => OpenOdb(bytes, null, fonts);

    static Workbook OpenOdb(byte[] bytes, string? password, FontLocator? fonts)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        using var package = OdfPackage.Open(bytes, password);
        var database = OdfDatabase.Read(package);
        var tables = database.Tables;
        var names = new List<string>();
        foreach (var table in tables)
        {
            var name = string.Concat(table.Name.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? '_' : c)).Trim('\'', ' ');
            name = name.Length == 0 ? "Table" : name.Length > 31 ? name[..31] : name;
            var free = name;
            for (var n = 2; names.Contains(free, StringComparer.OrdinalIgnoreCase); n++)
            {
                var behind = $" ({n})";
                free = name[..Math.Min(name.Length, 31 - behind.Length)] + behind;
            }
            names.Add(free);
        }
        var book = Create(names.Count > 0 ? [.. names] : ["Sheet1"]);
        book.Format = WorkbookFormat.Database;
        book.Package.Signed = OdfSigned.Of(package);
        if (fonts != null)
            book.Faces = BookFonts.Of(fonts);
        var known = new List<(string Name, string Formula)>();
        for (var i = 0; i < tables.Count; i++)
        {
            Fill(book.Sheets[i], tables[i]);
            if (book.Sheets[i].Tables.FirstOrDefault() is { } table)
                known.Add((tables[i].Name, $"Excel.CurrentWorkbook(){{[Name = {MWriter.TextText(table.Name)}]}}[Content]"));
        }
        // A query may ask others: they are named in the workbook as in the database.
        foreach (var query in database.Queries)
        {
            if (book.Queries[query.Name] == null && !known.Exists(k => k.Name == query.Name))
                known.Add((query.Name, MashupNames.Text(query.Name)));
        }
        foreach (var query in database.Queries)
        {
            var asked = Named(query.Statement, '"', '[', out var names2);
            var record = known.Where(k => k.Name != query.Name && names2.Contains(k.Name)).Select(k => $"{MashupNames.FieldText(k.Name)} = {k.Formula}");
            try
            {
                book.Queries.Add(query.Name, $"let\n    Tables = [{string.Join(", ", record)}],\n    Statement = {MWriter.TextText(asked)},\n    Function = Expression.Evaluate(SqlExpression.ToExpression(Statement, Tables), #shared),\n    Result = Function(Tables)\nin\n    Result", query.Remark);
            }
            catch (InvalidOperationException)
            {
                // A name no query of a workbook has, or one that is there already.
            }
        }
        return book;
    }

    /// <summary>A statement with its names in other marks ("name" or [name]), and the names and words in it.</summary>
    static string Named(string statement, char from, char to, out HashSet<string> names)
    {
        var (made, all) = (new StringBuilder(statement.Length), new HashSet<string>(StringComparer.Ordinal));
        static char Closing(char mark) => mark == '[' ? ']' : mark;
        for (var i = 0; i < statement.Length;)
        {
            var c = statement[i];
            if (c == from || c is '\'' or '"')
            {
                var text = new StringBuilder();
                for (i++; i < statement.Length; i++)
                {
                    if (statement[i] != Closing(c))
                        text.Append(statement[i]);
                    else if (i + 1 < statement.Length && statement[i + 1] == Closing(c))
                        text.Append(statement[i++]);
                    else
                        break;
                }
                i++;
                var (opened, closed) = c == from ? (to, Closing(to)) : (c, Closing(c));
                if (c == from)
                    all.Add(text.ToString());
                made.Append(opened).Append(text.Replace(closed.ToString(), new string(closed, 2))).Append(closed);
            }
            else if (char.IsLetter(c) || c == '_')
            {
                var start = i;
                while (i < statement.Length && (char.IsLetterOrDigit(statement[i]) || statement[i] == '_'))
                    i++;
                made.Append(statement, start, i - start);
                all.Add(statement[start..i]);
                all.Add(statement[start..i].ToUpperInvariant());
            }
            else
            {
                made.Append(c);
                i++;
            }
        }
        names = all;
        return made.ToString();
    }

    static void Fill(Worksheet sheet, DatabaseTable table)
    {
        var columns = Math.Min(table.Columns.Count, Grid.Columns);
        var rows = Math.Min(table.Rows.Count, Grid.Rows - 1);
        if (columns == 0)
            return;
        for (var c = 0; c < columns; c++)
        {
            var column = table.Columns[c];
            sheet[0, c] = column.Name.Length > 255 ? column.Name[..255] : column.Name;
            var format = column.Type switch
            {
                DatabaseType.Date => SourceCells.Format(SourceType.Date, sheet.Workbook.Culture),
                DatabaseType.Moment => SourceCells.Format(SourceType.DateTime, sheet.Workbook.Culture),
                DatabaseType.Time => SourceCells.Format(SourceType.Time, sheet.Workbook.Culture),
                DatabaseType.Decimal when column.Digits is > 0 and <= 30 => "0." + new string('0', column.Digits),
                _ => null,
            };
            for (var r = 0; r < rows; r++)
            {
                if (table.Rows[r][c] is not { } value || value is byte[])
                    continue;
                sheet[r + 1, c] = SourceCells.Of(value);
                if (format != null)
                    sheet.PutNumberFormat(r + 1, c, format);
            }
        }
        var range = new RangeRef(0, 0, Math.Max(1, rows), columns - 1);
        sheet.AddTable(range, Loading.TableName(sheet.Workbook, table.Name));
        sheet.AutoFitColumns(range);
        for (var c = 0; c < columns; c++)
        {
            // A column of long texts leaves room for the others.
            if (sheet.ColumnWidth(c) > 60)
                sheet.SetColumnWidth(c, c, 60);
        }
    }

    /// <summary>Saves the workbook as a database of OpenDocument (.odb); see <see cref="ToOdb"/>.</summary>
    public void SaveOdb(string path) => File.WriteAllBytes(path, ToOdb());

    /// <summary>
    /// The workbook's tables as the bytes of a database of OpenDocument (.odb) that LibreOffice Base opens: each table of a sheet
    /// becomes a table of the database, named as its sheet where that has no other; a sheet without tables is one itself, its
    /// first row the names of the columns where it holds nothing but texts. A column is of the type all its values have (whole or
    /// decimal numbers, dates, times, logical values, else texts), and the first one tells the rows apart where no two of its
    /// values are alike. Formulas are kept by their results, and nothing of how cells look is. The queries of a database that was
    /// opened are written as they stand; those of the workbook in the language M have no place in a database.
    /// </summary>
    public byte[] ToOdb()
    {
        var tables = new List<DatabaseTable>();
        foreach (var sheet in Sheets.Where(s => s.Kind == SheetKind.Worksheet))
        {
            var own = sheet.Tables.ToList();
            foreach (var table in own)
                tables.Add(Collected(sheet, own.Count == 1 ? sheet.Name : table.Name, table.ShowHeaders ? table.Columns.Select(c => c.Name).ToList() : [.. table.Columns.Select(c => c.Name)], table.IsEmpty ? null : table.DataRange, table.Range));
            if (own.Count > 0 || sheet.UsedRange is not { } used)
                continue;
            var first = Enumerable.Range(used.Column, used.LastColumn - used.Column + 1).Select(c => sheet[used.Row, c]).ToList();
            if (first.All(v => v.IsEmpty) && used.Row == used.LastRow)
                continue;
            var named = first.All(v => v.Kind == ValueKind.Text && v.Text.Length > 0);
            tables.Add(Collected(sheet, sheet.Name, named ? [.. first.Select(v => v.Text)] : [.. first.Select((_, i) => "Column" + (i + 1).ToString(CultureInfo.InvariantCulture))],
                named ? used.Row < used.LastRow ? used with { Row = used.Row + 1 } : null : used, used));
        }
        var queries = new List<DatabaseQuery>();
        foreach (var query in Queries)
        {
            if (query.Steps["Statement"]?.Formula is { } said && query.Steps["Function"]?.Formula.Contains("SqlExpression.ToExpression", StringComparison.Ordinal) == true
                && MashupFormula.Parse(said).Root is LiteralExpression { Value: MText { Text: { } statement } })
                queries.Add(new(query.Name, Named(statement, '[', '"', out _), query.Description));
        }
        return OdfDatabase.Write(tables, queries, Culture);
    }

    /// <summary>A range of cells as a table of a database.</summary>
    static DatabaseTable Collected(Worksheet sheet, string name, IReadOnlyList<string> names, RangeRef? data, RangeRef range)
    {
        var table = new DatabaseTable(name);
        var rows = data is { } cells ? cells.LastRow - cells.Row + 1 : 0;
        for (var r = 0; r < rows; r++)
            table.Rows.Add(new object?[names.Count]);
        for (var c = 0; c < names.Count; c++)
        {
            var place = range.Column + c;
            var (texts, numbers, logicals, days, times, dated, whole, places) = (0, 0, 0, 0, 0, 0, 0, 0);
            var (most, longest) = (0.0, 0);
            bool Fits(double value, int digits) => Math.Abs(value) < 1e15 && Math.Round(value, digits, MidpointRounding.AwayFromZero) == value;
            for (var r = 0; r < rows; r++)
            {
                var value = sheet[data!.Value.Row + r, place];
                if (value.Kind == ValueKind.Text)
                    (texts, longest) = (texts + 1, Math.Max(longest, value.Text.Length));
                else if (value.Kind == ValueKind.Logical)
                    logicals++;
                else if (value.Kind == ValueKind.Number)
                {
                    var format = sheet.Style(data.Value.Row + r, place).NumberFormat(sheet.Workbook.Culture);
                    numbers++;
                    most = Math.Max(most, Math.Abs(value.Number));
                    if (format.IsDateTime)
                    {
                        dated++;
                        if (value.Number is >= 0 and < 1)
                            times++;
                        else if (value.Number == Math.Floor(value.Number))
                            days++;
                    }
                    else if (value.Number == Math.Floor(value.Number))
                        whole++;
                    if (format.NumberSections is [{ Kind: SectionKind.Number, Scientific: false, Fraction: false } section, ..])
                        places = Math.Max(places, section.DecimalDigits + 2 * section.Percents);
                }
            }
            var all = texts + numbers + logicals;
            var type = all == 0 || texts > 0 || logicals > 0 && numbers > 0 ? DatabaseType.Text : logicals > 0 ? DatabaseType.Logical
                : dated == numbers ? times == numbers ? DatabaseType.Time : days == numbers ? DatabaseType.Date : DatabaseType.Moment
                : dated == 0 && whole == numbers && most < 1e15 && places == 0 ? DatabaseType.Whole
                : dated == 0 && places is > 0 and <= 15 && Enumerable.Range(0, rows).All(r => sheet[data!.Value.Row + r, place] is not { Kind: ValueKind.Number } v || Fits(v.Number, places)) ? DatabaseType.Decimal : DatabaseType.Real;
            var seen = c == 0 && all == rows && rows > 0 && type is DatabaseType.Whole or DatabaseType.Text ? new HashSet<object>() : null;
            var alone = seen != null;
            for (var r = 0; r < rows; r++)
            {
                var (row, value) = (data!.Value.Row + r, sheet[data.Value.Row + r, place]);
                if (value.IsEmpty || value.Kind == ValueKind.Error)
                    continue;
                object? kept = type switch
                {
                    DatabaseType.Text => value.Kind == ValueKind.Text ? value.Text : sheet.Text(row, place),
                    DatabaseType.Logical => value.Logical,
                    DatabaseType.Whole => (decimal)value.Number,
                    DatabaseType.Decimal => Math.Round((decimal)value.Number, places, MidpointRounding.AwayFromZero),
                    DatabaseType.Date or DatabaseType.Moment => Moment(value.Number, sheet.Workbook),
                    DatabaseType.Time => TimeSpan.FromSeconds(Math.Round(value.Number * 86400, 3)),
                    _ => value.Number,
                };
                if (kept is string text)
                    longest = Math.Max(longest, text.Length);
                table.Rows[r][c] = kept;
                alone = alone && kept != null && seen!.Add(kept);
            }
            var called = names[c].Length > 0 ? names[c] : "Column" + (c + 1).ToString(CultureInfo.InvariantCulture);
            var free = called;
            for (var n = 2; table.Columns.Exists(k => k.Name.Equals(free, StringComparison.OrdinalIgnoreCase)); n++)
                free = called + n.ToString(CultureInfo.InvariantCulture);
            table.Columns.Add(new(free, type, type == DatabaseType.Decimal ? places : 0,
                type == DatabaseType.Text ? longest : most < 1 ? 1 : (int)Math.Floor(Math.Log10(most)) + 1, alone && longest <= 250));
        }
        return table;
    }

    /// <summary>The moment a cell's number means, in the workbook's calendar.</summary>
    static DateTime? Moment(double number, Workbook book)
    {
        if (number is < 0 or >= 2958466)
            return null;
        // Excel's calendar has a 29 February 1900 no other has.
        var days = book.Date1904 ? number + 1462 : number < 60 ? number + 1 : number;
        return new DateTime(1899, 12, 30).AddDays(Math.Floor(days)).AddMilliseconds(Math.Round((days - Math.Floor(days)) * 86_400_000));
    }
}

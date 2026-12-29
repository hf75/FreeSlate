using System.Globalization;
using System.Text;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Databases;

/// <summary>A table of a database as the sheets have it now: a table on a sheet, or a whole sheet.</summary>
sealed class GatheredTable(string name, Worksheet sheet, DatabaseTable? known)
{
    /// <summary>The name it has, or would have, in the database.</summary>
    public string Name { get; set; } = name;

    public Worksheet Sheet => sheet;

    /// <summary>The table of the database's file it is; null for a new one.</summary>
    public DatabaseTable? Known => known;

    /// <summary>The table on the sheet; null where the sheet is one as a whole.</summary>
    public Table? Listed { get; init; }

    /// <summary>What stands above the columns.</summary>
    public IReadOnlyList<string> Headers { get; init; } = [];

    /// <summary>The cells of the rows; null where there are none.</summary>
    public RangeRef? Data { get; init; }

    /// <summary>The sheet's column of the first of its columns.</summary>
    public int First { get; init; }

    /// <summary>For each column the place of the one of the file it is, -1 for a new one.</summary>
    public int[] From { get; private set; } = [];

    DatabaseRows? rows;

    /// <summary>The columns and rows.</summary>
    public DatabaseRows Read()
    {
        if (rows != null)
            return rows;
        From = Matched();
        var count = Data is { } cells ? cells.LastRow - cells.Row + 1 : 0;
        var made = new List<object?[]>(count);
        for (var r = 0; r < count; r++)
            made.Add(new object?[Headers.Count]);
        var columns = new List<DatabaseColumn>();
        // A column that has not got another name keeps the one it has, even in a file that has it twice.
        var kept = From.Select((f, c) => f >= 0 && known!.Headers[f] == Headers[c]).ToArray();
        for (var c = 0; c < Headers.Count; c++)
        {
            var column = From[c] >= 0 ? known!.Fields[From[c]] : null;
            if (column != null)
            {
                // One with another header than it was given has got another name.
                if (!kept[c])
                    column = column with { Name = Headers[c] };
                if (!Fits(c, column, made))
                {
                    // A default is a value of the type the column had.
                    var fresh = Fresh(c, column.Name, made);
                    column = fresh with { Description = column.Description, IsKey = column.IsKey, IsRequired = column.IsRequired, Default = fresh.Type == column.Type ? column.Default : null };
                }
            }
            else
                column = Fresh(c, Headers[c].Length > 0 ? Headers[c] : "Column" + (c + 1).ToString(CultureInfo.InvariantCulture), made);
            if (Shown(c, column) is { } format)
                column = column with { Format = format };
            var free = column.Name;
            for (var n = 2; columns.Where((k, i) => !(kept[c] && kept[i]) && (k.Name.Equals(free, StringComparison.Ordinal) || From[c] < 0 && k.Name.Equals(free, StringComparison.OrdinalIgnoreCase))).Any(); n++)
                free = column.Name + n.ToString(CultureInfo.InvariantCulture);
            columns.Add(free == column.Name ? column : column with { Name = free });
        }
        if (known == null)
        {
            // The first column tells the rows apart where it can.
            var seen = new HashSet<object>();
            if (columns.Count > 0 && columns[0] is { Type: DatabaseType.Whole or DatabaseType.Text, Length: <= 250 } && made.Count > 0 && made.TrueForAll(r => r[0] is { } value && seen.Add(value)))
                columns[0] = columns[0] with { IsKey = true, IsRequired = true };
        }
        if (known is not { HasBare: true })
            made.RemoveAll(r => Array.TrueForAll(r, v => v == null));
        foreach (var row in known?.Beyond ?? [])
            made.Add([.. From.Select(f => f >= 0 ? row[f] : null)]);
        if (columns.Exists(k => k.Formula != null))
            OdfStatement.Reckon(columns, made, OdfDialect.Firebird);
        return rows = new(columns, made);
    }

    /// <summary>The row of the sheet a column has its first value in; -1 for a column without values.</summary>
    public int Filled(int column)
    {
        for (var row = Data?.Row ?? 0; row <= (Data?.LastRow ?? -1); row++)
        {
            if (!sheet[row, First + column].IsEmpty)
                return row;
        }
        return -1;
    }

    /// <summary>The number format of the first value of a column, where it is another than its type has by itself.</summary>
    NumberFormat? Shown(int c, DatabaseColumn column)
    {
        if (Filled(c) is not (>= 0 and var row))
            return null;
        var style = sheet.Style(row, First + c);
        return style.NumberFormatCode is var code && (code is "General" or "@" || code == DatabaseSheets.Format(column, sheet.Workbook.Culture)) ? null : style.NumberFormat(sheet.Workbook.Culture);
    }

    /// <summary>Which column of the file each is: the one of its header; and one with a header of its own that stands where that of one has gone, that one with another name.</summary>
    int[] Matched()
    {
        var from = Headers.Select(h => known?.Headers.IndexOf(h) ?? -1).ToArray();
        if (known == null)
            return from;
        var gone = Enumerable.Range(0, known.Headers.Count).Where(k => !from.Contains(k)).ToList();
        for (var c = 0; c < from.Length && c < known.Headers.Count; c++)
        {
            if (from[c] < 0 && gone.Contains(c) && Headers.Count == known.Headers.Count)
                from[c] = c;
        }
        return from;
    }

    /// <summary>Reads the cells of a column of the file as values of its type.</summary>
    /// <returns>Whether every cell holds one.</returns>
    bool Fits(int c, DatabaseColumn column, List<object?[]> rows)
    {
        var kept = From[c] < known!.Kept.Length ? known.Kept[From[c]] : null;
        Dictionary<CellValue, object>? others = null;
        for (var r = 0; r < rows.Count; r++)
        {
            var cell = sheet[Data!.Value.Row + r, First + c];
            if (cell.IsEmpty)
                continue;
            if (kept != null)
            {
                // What the cell has no room for is what the file has in the same row, or, where rows have moved, in the one with such a cell.
                if (r < kept.Length && kept[r] is { } same && DatabaseSheets.Cell(same) == cell)
                {
                    rows[r][c] = same;
                    continue;
                }
                if (others == null)
                {
                    others = [];
                    foreach (var value in kept)
                    {
                        if (value != null)
                            others.TryAdd(DatabaseSheets.Cell(value), value);
                    }
                }
                if (others.TryGetValue(cell, out var known))
                {
                    rows[r][c] = known;
                    continue;
                }
            }
            if (DatabaseSheets.Value(cell, column, sheet, Data.Value.Row + r, First + c) is not { } made)
            {
                if (cell.IsError)
                    continue;
                return false;
            }
            rows[r][c] = made;
        }
        return true;
    }

    /// <summary>A column whose type is what all its cells hold.</summary>
    DatabaseColumn Fresh(int c, string name, List<object?[]> rows)
    {
        var place = First + c;
        var (texts, numbers, logicals, days, times, dated, whole, places, pictures) = (0, 0, 0, 0, 0, 0, 0, 0, 0);
        var (most, longest) = (0.0, 0);
        static bool Fits(double value, int digits) => Math.Abs(value) < 1e15 && Math.Round(value, digits, MidpointRounding.AwayFromZero) == value;
        for (var r = 0; r < rows.Count; r++)
        {
            var value = sheet[Data!.Value.Row + r, place];
            if (value.Rich?.Picture?.Data != null)
                pictures++;
            else if (value.Kind == ValueKind.Text)
                (texts, longest) = (texts + 1, Math.Max(longest, value.Text.Length));
            else if (value.Kind == ValueKind.Logical)
                logicals++;
            else if (value.Kind == ValueKind.Number)
            {
                var format = sheet.Style(Data.Value.Row + r, place).NumberFormat(sheet.Workbook.Culture);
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
        var type = pictures > 0 && all == 0 ? DatabaseType.Bytes : all == 0 || texts > 0 || logicals > 0 && numbers > 0 ? DatabaseType.Text : logicals > 0 ? DatabaseType.Logical
            : dated == numbers ? times == numbers ? DatabaseType.Time : days == numbers ? DatabaseType.Date : DatabaseType.Moment
            : dated == 0 && whole == numbers && most < 1e15 && places == 0 ? DatabaseType.Whole
            : dated == 0 && places is > 0 and <= 15 && Enumerable.Range(0, rows.Count).All(r => sheet[Data!.Value.Row + r, place] is not { Kind: ValueKind.Number } v || Fits(v.Number, places)) ? DatabaseType.Decimal : DatabaseType.Real;
        var column = new DatabaseColumn(name, type, type == DatabaseType.Decimal ? places : 0);
        for (var r = 0; r < rows.Count; r++)
        {
            var (row, value) = (Data!.Value.Row + r, sheet[Data.Value.Row + r, place]);
            var kept = value.IsEmpty ? null : DatabaseSheets.Value(value, column, sheet, row, place);
            if (kept is string text)
                longest = Math.Max(longest, text.Length);
            rows[r][c] = kept;
        }
        return column with { Length = type == DatabaseType.Text ? longest : most < 1 ? 1 : (int)Math.Floor(Math.Log10(most)) + 1 };
    }
}

/// <summary>The tables of a database as sheets of a workbook, there and back.</summary>
static partial class DatabaseSheets
{
    /// <summary>The names of the sheets for tables: without the signs none may have, not longer than one may be, and no two alike.</summary>
    public static List<string> Names(IEnumerable<string> tables)
    {
        var names = new List<string>();
        foreach (var table in tables)
        {
            var name = string.Concat(table.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? '_' : c)).Trim('\'', ' ');
            name = name.Length == 0 ? "Table" : name.Length > 31 ? name[..31] : name;
            var free = name;
            for (var n = 2; names.Contains(free, StringComparer.OrdinalIgnoreCase); n++)
            {
                var behind = $" ({n})";
                free = name[..Math.Min(name.Length, 31 - behind.Length)] + behind;
            }
            names.Add(free);
        }
        return names;
    }

    /// <summary>Puts the tables onto the sheets of a new workbook, one each, in the order their file has them.</summary>
    public static void Fill(Workbook book, OdfDatabase database)
    {
        var tables = database.Tables.FindAll(t => t.Statement == null);
        var looks = new DatabaseLooks(database);
        for (var i = 0; i < tables.Count; i++)
        {
            var (sheet, table) = (book.Sheets[i], tables[i]);
            (table.On, table.Called) = (sheet, sheet.Name);
            if (table.Fields.Count == 0)
                continue;
            looks.Arrange(table);
            Fill(sheet, table);
            looks.Show(table);
            table.Rows = [];
        }
    }

    /// <summary>The number format the values of a column have by their type, in the words the styles of a workbook keep it in; null for the usual one.</summary>
    public static string? Format(DatabaseColumn column, Culture culture) => column.Type switch
    {
        DatabaseType.Date => SourceCells.Format(SourceType.Date, culture),
        DatabaseType.Moment => SourceCells.Format(SourceType.DateTime, culture),
        DatabaseType.Time => NumberFormat.Filed(SourceCells.Format(SourceType.Time, culture)!),
        DatabaseType.Decimal when column.Digits is > 0 and <= 30 => "0." + new string('0', column.Digits),
        _ => null,
    };

    static void Fill(Worksheet sheet, DatabaseTable table)
    {
        var columns = Math.Min(table.Fields.Count, Grid.Columns);
        var rows = Math.Min(table.Rows.Count, Grid.Rows - 1);
        table.Kept = new object?[]?[table.Fields.Count];
        var pictures = new HashSet<int>();
        for (var c = 0; c < columns; c++)
        {
            var column = table.Fields[c];
            sheet[0, c] = column.Name.Length > 255 ? column.Name[..255] : column.Name;
            var format = Format(column, sheet.Workbook.Culture);
            var exact = true;
            for (var r = 0; r < rows; r++)
            {
                if (table.Rows[r][c] is not { } value)
                    continue;
                var cell = Cell(value);
                sheet[r + 1, c] = cell;
                if (format != null)
                    sheet.PutNumberFormat(r + 1, c, format);
                if (cell.Rich?.Picture != null)
                    pictures.Add(r);
                else
                    exact = exact && Same(Value(cell, column, sheet, r + 1, c), value);
            }
            if (!exact)
                table.Kept[c] = [.. table.Rows.Take(rows).Select(r => r[c])];
        }
        if (columns < table.Fields.Count || rows < table.Rows.Count)
            table.Beyond = table.Rows[rows..];
        table.HasBare = table.Rows.Exists(r => Array.TrueForAll(r, v => v == null));
        var range = new RangeRef(0, 0, Math.Max(1, rows), columns - 1);
        table.Listed = sheet.AddTable(range, Loading.TableName(sheet.Workbook, table.Name));
        table.Headers.AddRange(table.Listed.Columns.Select(c => c.Name));
        sheet.AutoFitColumns(range);
        for (var c = 0; c < columns; c++)
        {
            // A column of long texts leaves room for the others.
            if (sheet.ColumnWidth(c) > 60)
                sheet.SetColumnWidth(c, c, 60);
        }
        foreach (var row in pictures)
            sheet.SetRowHeight(row + 1, row + 1, PictureRow);
    }

    /// <summary>How high rows with pictures are, in points.</summary>
    const double PictureRow = 60;

    /// <summary>
    /// The tables the sheets are for a database: each table of a sheet, named as the sheet where that has no other; a sheet without tables is one
    /// itself, its first row the names of the columns where it holds nothing but texts.
    /// </summary>
    /// <param name="database">The database whose tables stand on the sheets among others.</param>
    public static List<GatheredTable> Tables(Workbook book, Database? database)
    {
        var known = database?.Tables.Where(t => t.On != null).ToList() ?? [];
        var tables = new List<GatheredTable>();
        // A sheet that was made for a table is called as it is; another name is another name for the table.
        string Name(DatabaseTable? table, Worksheet sheet, string other) => table != null && (sheet.Name == table.Called || !ReferenceEquals(sheet, table.On)) ? table.Name : table != null ? sheet.Name : other;
        // What a query of the database gives is no table of it where a sheet shows it.
        var results = book.Queries.Where(q => Asked(q) != null).SelectMany(q => q.Tables).Select(t => t.Table).ToHashSet();
        foreach (var sheet in book.Sheets.Where(s => s.Kind == SheetKind.Worksheet))
        {
            var own = sheet.Tables.Where(t => !results.Contains(t)).ToList();
            if (own.Count == 0 && sheet.Tables.Any())
                continue;
            foreach (var table in own)
            {
                var of = known.Find(k => ReferenceEquals(k.Listed, table));
                tables.Add(new(Name(of, sheet, own.Count == 1 ? sheet.Name : table.Name), sheet, of)
                {
                    Listed = table, Headers = [.. table.Columns.Select(c => c.Name)], Data = table.IsEmpty ? null : table.DataRange, First = table.Range.Column,
                });
            }
            if (own.Count > 0)
                continue;
            var whole = known.Find(k => ReferenceEquals(k.On, sheet));
            if (sheet.UsedRange is not { } used)
            {
                if (whole != null)
                    tables.Add(new(Name(whole, sheet, sheet.Name), sheet, whole) { Headers = [] });
                continue;
            }
            var first = Enumerable.Range(used.Column, used.LastColumn - used.Column + 1).Select(c => sheet[used.Row, c]).ToList();
            if (first.All(v => v.IsEmpty) && used.Row == used.LastRow)
                continue;
            var named = first.All(v => v.Kind == ValueKind.Text && v.Text.Length > 0);
            tables.Add(new(Name(whole, sheet, sheet.Name), sheet, whole)
            {
                Headers = named ? [.. first.Select(v => v.Text)] : [.. first.Select((_, i) => "Column" + (i + 1).ToString(CultureInfo.InvariantCulture))],
                Data = named ? used.Row < used.LastRow ? used with { Row = used.Row + 1 } : null : used, First = used.Column,
            });
        }
        // Two tables of one name are told apart by a number, the later one's; one that has the name it had keeps it, even in a file that has it twice.
        var taken = new HashSet<string>(StringComparer.Ordinal);
        foreach (var table in tables.OrderBy(t => t.Known?.Name != t.Name))
        {
            var free = table.Name;
            for (var n = 2; !taken.Add(free) && table.Known?.Name != free; n++)
                free = table.Name + n.ToString(CultureInfo.InvariantCulture);
            table.Name = free;
        }
        return tables;
    }

    // ---------------------------------------------------------------- queries

    /// <summary>The queries of a workbook that ask by a statement, with their names in the notation of databases.</summary>
    public static List<DatabaseQuery> Queries(Workbook book)
    {
        var queries = new List<DatabaseQuery>();
        foreach (var query in book.Queries)
        {
            if (Asked(query) is { } statement)
                queries.Add(new(query.Name, Named(statement, '[', '"', out _), query.Description is { Length: > 0 } remark ? remark : null));
        }
        return queries;
    }

    /// <summary>The statement a query asks by, with its names in the marks of the language M; null for one that is worked out otherwise.</summary>
    static string? Asked(Query query) => query.Steps["Statement"]?.Formula is { } said && query.Steps["Function"]?.Formula.Contains("SqlExpression.ToExpression", StringComparison.Ordinal) == true
        && MashupFormula.Parse(said).Root is LiteralExpression { Value: MText { Text: { } statement } } ? statement : null;

    /// <summary>
    /// Makes queries of the workbook of statements, each worked out when it is loaded or looked at. They ask the tables on the sheets, and each other,
    /// by the names these have in the database.
    /// </summary>
    /// <returns>Those the workbook has no place for: their names are none a query may have, or are taken.</returns>
    public static List<DatabaseQuery> Ask(Workbook book, IReadOnlyList<DatabaseTable> tables, IReadOnlyList<DatabaseQuery> queries)
    {
        var known = Known(tables, queries.Where(q => book.Queries[q.Name] == null).Select(q => q.Name));
        var left = new List<DatabaseQuery>();
        foreach (var query in queries)
        {
            try
            {
                book.Queries.Add(query.Name, Formula(query, known), query.Description);
            }
            catch (InvalidOperationException)
            {
                left.Add(query);
            }
        }
        return left;
    }

    /// <summary>Adds a query that asks by a statement to the workbook, or has the one of its name ask that.</summary>
    /// <exception cref="InvalidOperationException">The name is none a query may have.</exception>
    public static void Set(Workbook book, IReadOnlyList<DatabaseTable> tables, DatabaseQuery query)
    {
        var formula = Formula(query, Known(tables, Queries(book).Select(q => q.Name)));
        if (book.Queries[query.Name] is not { } old || old.Name != query.Name)
        {
            book.Queries.Add(query.Name, formula, query.Description);
            return;
        }
        old.Formula = formula;
        if (query.Description != null)
            old.Description = query.Description;
    }

    /// <summary>What a statement may ask by the names of a database, and how the language M calls it.</summary>
    static List<(string Name, string Formula)> Known(IReadOnlyList<DatabaseTable> tables, IEnumerable<string> queries)
    {
        var known = new List<(string Name, string Formula)>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var table in tables)
        {
            if (table.Listed is { } listed && names.Add(table.Name))
                known.Add((table.Name, $"Excel.CurrentWorkbook(){{[Name = {MWriter.TextText(listed.Name)}]}}[Content]"));
        }
        foreach (var name in queries.Where(names.Add))
            known.Add((name, MashupNames.Text(name)));
        return known;
    }

    /// <summary>A query of the workbook that asks by a statement.</summary>
    static string Formula(DatabaseQuery query, List<(string Name, string Formula)> known)
    {
        var asked = Named(query.Statement, '"', '[', out var names);
        var record = known.Where(k => k.Name != query.Name && names.Contains(k.Name)).Select(k => $"{MashupNames.FieldText(k.Name)} = {k.Formula}");
        return $"let\n    Tables = [{string.Join(", ", record)}],\n    Statement = {MWriter.TextText(asked)},\n    Function = Expression.Evaluate(SqlExpression.ToExpression(Statement, Tables), #shared),\n    Result = Function(Tables)\nin\n    Result";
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
}

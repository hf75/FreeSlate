using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// HSQLDB 1.8, which LibreOffice Base keeps databases in: a script of statements, a file of rows or its packed copy, and a log of what was done since.
sealed partial class OdfDatabase
{
    /// <summary>A table as the script tells of it: how many indexes its rows are kept by, and where the first row of each lies.</summary>
    sealed class Kept(DatabaseTable table)
    {
        public DatabaseTable Table { get; } = table;
        public long[] Roots { get; set; } = [];

        /// <summary>The types by their names in the statement, those the rows of the file have: how a row's bytes are read follows them.</summary>
        public List<string> Types { get; } = [];

        /// <summary>What is said of its columns together and has a name of its own: a relation, or columns whose values are all different.</summary>
        public Dictionary<string, object> Bonds { get; } = new(StringComparer.Ordinal);
    }

    /// <summary>The statements that define the database, in their order and as they stand in its script and its log.</summary>
    readonly List<string> defining = [];

    void Hsql(OdfPackage package)
    {
        var properties = Encoding.Latin1.GetString(package.TryRead("database/properties") ?? []).Split('\n').Select(l => l.Trim()).ToList();
        string? Property(string name) => properties.FirstOrDefault(l => l.StartsWith(name + "=", StringComparison.Ordinal))?[(name.Length + 1)..];
        var zone = Zone(properties.LastOrDefault(l => l.StartsWith('#') && l.Any(char.IsAsciiDigit) && l.Contains(':', StringComparison.Ordinal)));
        var kept = new Dictionary<string, Kept>(StringComparer.Ordinal);
        if (Property("hsqldb.script_format") is not (null or "0"))
            throw new InvalidDataException("The database's script is not kept as text.");
        var schemas = new Schemas();
        void Said(byte[] statements)
        {
            schemas.IsOther = false;
            foreach (var (_, line) in Lines(statements))
            {
                if (!schemas.Passes(line))
                    Statement(line, kept);
            }
        }
        Said(package.Read("database/script"));
        var rows = package.TryRead("database/data");
        if (rows is not { Length: > 0 } && package.TryRead("database/backup") is { Length: > 2 } packed)
            rows = Unpacked(packed);
        if (rows != null)
        {
            var scale = long.TryParse(Property("hsqldb.cache_file_scale"), NumberStyles.None, CultureInfo.InvariantCulture, out var said) && said is > 0 and <= 64 ? said : 1;
            foreach (var table in kept.Values)
                Rows(rows, scale, table, zone);
        }
        // What was done since the rows were last written out.
        if (package.TryRead("database/log") is { } log)
            Said(log);
    }

    /// <summary>
    /// Which schema the statements of a script are about. LibreOffice opens the tables of the first one only, PUBLIC (measured): what is said of others is passed over, and
    /// stays in the file as it is.
    /// </summary>
    sealed class Schemas
    {
        string? first;

        /// <summary>Whether the statements are about another schema than the first.</summary>
        public bool IsOther { get; set; }

        /// <summary>Takes the next statement, and tells whether it is one of another schema.</summary>
        public bool Passes(string statement)
        {
            if ((statement.StartsWith("SET SCHEMA ", StringComparison.OrdinalIgnoreCase) || statement.StartsWith("CREATE SCHEMA ", StringComparison.OrdinalIgnoreCase)) && Tokens(statement, 3) is [_, _, var name])
                IsOther = name.Text != (first ??= name.Text);
            return IsOther;
        }
    }

    static byte[]? Unpacked(byte[] packed)
    {
        try
        {
            using var stream = new ZLibStream(new MemoryStream(packed), CompressionMode.Decompress);
            using var result = new MemoryStream();
            var buffer = new byte[81920];
            for (int read; (read = stream.Read(buffer)) > 0;)
            {
                if (result.Length + read > 1L << 30)
                    return null;
                result.Write(buffer, 0, read);
            }
            return result.ToArray();
        }
        catch (Exception e) when (e is InvalidDataException or IOException)
        {
            return null;
        }
    }

    /// <summary>
    /// The statements of a script, one on each line, as they stand there and with their letters beyond ASCII, which are written as \uXXXX. In the log the
    /// session's number stands before them; it is left out.
    /// </summary>
    static IEnumerable<(string Raw, string Text)> Lines(byte[] script)
    {
        foreach (var raw in Encoding.Latin1.GetString(script).Split('\n'))
        {
            var line = raw.TrimEnd('\r');
            if (line.StartsWith("/*", StringComparison.Ordinal) && line.IndexOf("*/", StringComparison.Ordinal) is > 0 and var end)
                line = line[(end + 2)..];
            if (line.Length == 0)
                continue;
            if (!line.Contains("\\u", StringComparison.Ordinal))
            {
                yield return (line, line);
                continue;
            }
            var text = new StringBuilder(line.Length);
            for (var i = 0; i < line.Length; i++)
            {
                if (line[i] == '\\' && i + 5 < line.Length && line[i + 1] == 'u' && ushort.TryParse(line.AsSpan(i + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var letter))
                {
                    text.Append((char)letter);
                    i += 5;
                }
                else
                    text.Append(line[i]);
            }
            yield return (line, text.ToString());
        }
    }

    /// <summary>A piece of a statement: a word as it stands (in capitals), a name or a text without its quotation marks, a number, a sign; and its place.</summary>
    readonly record struct Token(char Kind, string Text, int Start = 0, int End = 0)
    {
        public const char Word = 'w', Name = 'n', Text1 = 't', Number = '1', Sign = 's';

        public bool Is(string word) => Kind == Word && Text == word;
        public bool IsSign(string sign) => Kind == Sign && Text == sign;
    }

    /// <summary>The pieces of a statement.</summary>
    /// <param name="most">After how many of them there is enough.</param>
    static List<Token> Tokens(string statement, int most = int.MaxValue)
    {
        var result = new List<Token>();
        for (var i = 0; i < statement.Length && result.Count < most;)
        {
            var c = statement[i];
            if (char.IsWhiteSpace(c))
            {
                i++;
                continue;
            }
            var start = i;
            if (c is '"' or '\'')
            {
                var text = new StringBuilder();
                for (i++; i < statement.Length; i++)
                {
                    if (statement[i] != c)
                        text.Append(statement[i]);
                    else if (i + 1 < statement.Length && statement[i + 1] == c)
                        text.Append(statement[i++]);
                    else
                        break;
                }
                i++;
                result.Add(new(c == '"' ? Token.Name : Token.Text1, text.ToString(), start, Math.Min(i, statement.Length)));
                continue;
            }
            if (char.IsAsciiDigit(c) || c is '-' or '.' && i + 1 < statement.Length && (char.IsAsciiDigit(statement[i + 1]) || statement[i + 1] == '.'))
            {
                for (i++; i < statement.Length && (char.IsAsciiLetterOrDigit(statement[i]) || statement[i] == '.' || statement[i] is '-' or '+' && statement[i - 1] is 'E' or 'e'); i++) { }
                result.Add(new(Token.Number, statement[start..i], start, i));
            }
            else if (char.IsLetter(c) || c == '_')
            {
                for (i++; i < statement.Length && (char.IsLetterOrDigit(statement[i]) || statement[i] is '_' or '$'); i++) { }
                result.Add(new(Token.Word, statement[start..i].ToUpperInvariant(), start, i));
            }
            else
            {
                i++;
                result.Add(new(Token.Sign, c.ToString(), start, i));
            }
        }
        return result;
    }

    /// <summary>Reads the tokens of a statement one after the other.</summary>
    ref struct Reading(List<Token> tokens)
    {
        public int At;

        public readonly bool Over => At >= tokens.Count;

        public bool Take(string word)
        {
            if (Over || !tokens[At].Is(word))
                return false;
            At++;
            return true;
        }

        public bool TakeSign(string sign)
        {
            if (Over || !tokens[At].IsSign(sign))
                return false;
            At++;
            return true;
        }

        /// <summary>A name, the one of a schema before it passed over; null where none stands.</summary>
        public string? Named()
        {
            if (Over || tokens[At].Kind is not (Token.Name or Token.Word))
                return null;
            var name = tokens[At++].Text;
            if (At + 1 < tokens.Count && tokens[At].IsSign(".") && tokens[At + 1].Kind is Token.Name or Token.Word)
            {
                name = tokens[At + 1].Text;
                At += 2;
            }
            return name;
        }

        /// <summary>The names between two brackets.</summary>
        public List<string> Names()
        {
            var names = new List<string>();
            if (!TakeSign("("))
                return names;
            for (; !Over && !tokens[At].IsSign(")"); At++)
            {
                if (tokens[At].Kind is Token.Name or Token.Word)
                    names.Add(tokens[At].Text);
            }
            At++;
            return names;
        }
    }

    void Statement(string line, Dictionary<string, Kept> kept)
    {
        static bool Begins(string line, string word) => line.StartsWith(word, StringComparison.OrdinalIgnoreCase);
        // The rows a script holds are most of its lines, and long: only what begins a statement of use is taken apart.
        if (Begins(line, "COMMIT") || Begins(line, "/*"))
            return;
        var (inserts, deletes, places) = (Begins(line, "INSERT "), Begins(line, "DELETE "), Begins(line, "SET TABLE ") && line.Contains(" INDEX", StringComparison.OrdinalIgnoreCase));
        if (!inserts && !deletes && !places)
            defining.Add(line);
        if (!inserts && !deletes && !places && !Begins(line, "CREATE ") && !Begins(line, "DROP ") && !Begins(line, "ALTER "))
            return;
        var tokens = Tokens(line);
        var reading = new Reading(tokens);
        Kept? Known(string? name) => name != null && kept.TryGetValue(name, out var known) ? known : null;
        if (reading.Take("CREATE"))
        {
            while (reading.Take("CACHED") || reading.Take("MEMORY") || reading.Take("TEXT") || reading.Take("GLOBAL") || reading.Take("LOCAL") || reading.Take("TEMPORARY") || reading.Take("TEMP")) { }
            if (reading.Take("VIEW") && reading.Named() is { } view)
            {
                var names = reading.Names();
                if (reading.Take("AS") && !reading.Over && !kept.ContainsKey(view))
                {
                    var made = new DatabaseTable(view) { Statement = line[tokens[reading.At].Start..].TrimEnd(';', ' ') };
                    made.Fields.AddRange(names.Select(n => new DatabaseColumn(n, DatabaseType.Text)));
                    Tables.Add(made);
                }
            }
            else if (reading.Take("UNIQUE") && reading.Take("INDEX") && reading.Named() != null && reading.Take("ON") && Known(reading.Named()) is { } alone && reading.Names() is { Count: > 0 } columns)
                alone.Table.Uniques.Add(columns);
            else if (reading.Take("TABLE") && reading.Named() is { } name && reading.TakeSign("("))
            {
                var made = new Kept(new DatabaseTable(name));
                Columns(line, tokens, reading.At, made);
                if (made.Table.Fields.Count > 0 && kept.TryAdd(name, made))
                    Tables.Add(made.Table);
            }
        }
        else if (reading.Take("INSERT"))
        {
            if (reading.Take("INTO") && Known(reading.Named()) is { } into && reading.Take("VALUES") && reading.TakeSign("(") && into.Table.Rows.Count < MaxRows)
            {
                var row = new object?[into.Table.Fields.Count];
                var at = reading.At;
                for (var i = 0; i < row.Length && at < tokens.Count; i++, at++)
                {
                    row[i] = Value(tokens, ref at, into.Table.Fields[i]);
                    if (at < tokens.Count && tokens[at].IsSign(")"))
                        break;
                }
                into.Table.Rows.Add(row);
            }
        }
        else if (reading.Take("SET"))
        {
            if (reading.Take("TABLE") && Known(reading.Named()) is { } table && reading.Take("INDEX") && !reading.Over && tokens[reading.At].Kind == Token.Text1)
            {
                // One number for each index and the next number of a column that counts.
                var numbers = tokens[reading.At].Text.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => long.TryParse(n, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : -1).ToArray();
                table.Roots = numbers.Length > 0 ? numbers[..^1] : [];
                if (numbers.Length > 0 && table.Table.Fields.Exists(f => f.IsCounted))
                    table.Table.Next = Math.Max(table.Table.Next, numbers[^1]);
            }
        }
        else if (reading.Take("DELETE"))
        {
            if (reading.Take("FROM") && Known(reading.Named()) is { } from && reading.Take("WHERE"))
                Delete(from.Table, tokens, reading.At);
        }
        else if (reading.Take("DROP"))
        {
            var view = reading.Take("VIEW");
            if ((view || reading.Take("TABLE")) && reading.Named() is { } gone)
            {
                kept.Remove(gone);
                Tables.RemoveAll(t => t.Name == gone && t.Statement != null == view);
            }
        }
        else if (reading.Take("ALTER") && reading.Take("TABLE") && Known(reading.Named()) is { } changed)
            Altered(line, tokens, reading, changed, kept);
    }

    /// <summary>What a statement does to a table that is there: another name, another column, a key or a relation.</summary>
    static void Altered(string line, List<Token> tokens, Reading reading, Kept changed, Dictionary<string, Kept> kept)
    {
        var fields = changed.Table.Fields;
        if (reading.Take("RENAME"))
        {
            if (reading.Take("TO") && reading.Named() is { } called)
            {
                kept.Remove(changed.Table.Name);
                changed.Table.Name = called;
                kept[called] = changed;
            }
        }
        else if (reading.Take("ADD"))
        {
            var column = reading.Take("COLUMN");
            var before = fields.Count;
            Columns(line, tokens, reading.At, changed, column);
            if (fields.Count == before)
                return;
            // The rows that are there get the column's default (measured), and it may stand before another one.
            var (made, at) = (fields[^1], tokens.FindIndex(t => t.Is("BEFORE")) is > 0 and var word && word + 1 < tokens.Count ? fields.FindIndex(f => f.Name == tokens[word + 1].Text) : -1);
            at = at < 0 ? before : at;
            fields.RemoveAt(before);
            fields.Insert(at, made);
            var start = 0;
            var value = made.Default != null && Tokens(made.Default) is { Count: 1 } usual ? Value(usual, ref start, made) : null;
            for (var r = 0; r < changed.Table.Rows.Count; r++)
                changed.Table.Rows[r] = [.. changed.Table.Rows[r].Take(at), value, .. changed.Table.Rows[r].Skip(at)];
        }
        else if (reading.Take("DROP"))
        {
            if (reading.Take("CONSTRAINT"))
            {
                if (reading.Named() is not { } bond || !changed.Bonds.Remove(bond, out var said))
                    return;
                if (said is DatabaseRelation relation)
                    changed.Table.Names.Remove(relation);
                else
                    changed.Table.Uniques.Remove((IReadOnlyList<string>)said);
            }
            else if ((reading.Take("COLUMN") || true) && reading.Named() is { } gone && fields.FindIndex(f => f.Name == gone) is >= 0 and var at)
            {
                fields.RemoveAt(at);
                for (var r = 0; r < changed.Table.Rows.Count; r++)
                    changed.Table.Rows[r] = [.. changed.Table.Rows[r].Where((_, i) => i != at)];
            }
        }
        else if (reading.Take("ALTER") && (reading.Take("COLUMN") || true) && reading.Named() is { } altered && fields.FindIndex(f => f.Name == altered) is >= 0 and var place)
        {
            if (reading.Take("RENAME") && reading.Take("TO") && reading.Named() is { } called)
                fields[place] = fields[place] with { Name = called };
            else if (reading.Take("RESTART"))
            {
                if (reading.Take("WITH") && !reading.Over && Whole(tokens[reading.At]) is { } next)
                    changed.Table.Next = Math.Max(changed.Table.Next, next);
            }
            else if (reading.Take("SET"))
            {
                fields[place] = reading.Take("DEFAULT") && !reading.Over ? fields[place] with { Default = line[tokens[reading.At].Start..] }
                    : reading.Take("NOT") ? fields[place] with { IsRequired = true } : reading.Take("NULL") ? fields[place] with { IsRequired = false } : fields[place];
            }
            else if (reading.Take("DROP"))
                fields[place] = fields[place] with { Default = null };
            else
                Retyped(line, tokens, reading.At - 1, changed.Table, place);
        }
    }

    /// <summary>Gives a column that is there another definition, and its values the type that says.</summary>
    static void Retyped(string line, List<Token> tokens, int at, DatabaseTable table, int place)
    {
        var said = new Kept(new DatabaseTable(table.Name));
        Columns(line, tokens, at, said, true);
        if (said.Table.Fields is not [var made])
            return;
        var (old, name) = (table.Fields[place], Quoted(table.Fields[place].Name));
        made = made with { IsKey = made.IsKey || old.IsKey, IsCounted = made.IsCounted || old.IsCounted };
        // The values are worked out in a column of their own behind the others.
        for (var r = 0; r < table.Rows.Count; r++)
            table.Rows[r] = [.. table.Rows[r], null];
        OdfStatement.Reckon([.. table.Fields, made with { Name = "", Formula = $"CAST({name} AS {TypeOf(made)})" }], table.Rows, OdfDialect.HsqlPlain);
        for (var r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            row[place] = row[^1];
            table.Rows[r] = row[..^1];
        }
        table.Fields[place] = made;
    }

    /// <summary>The columns between the brackets of a table's statement, and what is said of all of them together: its key and the tables its rows name.</summary>
    /// <param name="alone">Whether a single column follows, which a statement adds.</param>
    static void Columns(string line, List<Token> tokens, int at, Kept to, bool alone = false)
    {
        while (at < tokens.Count)
        {
            var end = End(tokens, at);
            var piece = tokens[at..end];
            if (piece.Count > 1 && (alone || !IsConstraint(piece[0])) && piece[1].Kind == Token.Word)
            {
                var type = piece[1].Text;
                int Said(int which) => piece.Count > 3 && piece[2].IsSign("(") && piece.Skip(3).TakeWhile(t => !t.IsSign(")")).Where(t => t.Kind == Token.Number).ElementAtOrDefault(which) is { Text: { } number }
                    && int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : 0;
                bool Has(string first, string second) => Enumerable.Range(0, piece.Count - 1).Any(i => piece[i].Is(first) && piece[i + 1].Is(second));
                var usual = piece.FindIndex(t => t.Is("DEFAULT"));
                if (usual > 0 && piece[usual - 1].Is("BY"))
                    usual = -1;
                var after = usual < 0 ? -1 : piece.FindIndex(usual + 1, t => t.Is("NOT") || t.Is("PRIMARY") || t.Is("UNIQUE") || t.Is("CHECK") || t.Is("CONSTRAINT") || t.Is("GENERATED") || t.Is("BEFORE"));
                if (piece.FindIndex(t => t.Is("START")) is > 0 and var start && start + 2 < piece.Count && piece[start + 1].Is("WITH") && Whole(piece[start + 2]) is { } first)
                    to.Table.Next = first;
                to.Types.Add(type);
                to.Table.Fields.Add(new(piece[0].Text, Kind(type), Kind(type) == DatabaseType.Decimal ? Said(1) : 0, Said(0), Has("PRIMARY", "KEY"))
                {
                    Kind = type, IsRequired = Has("NOT", "NULL"), IsCounted = piece.Exists(t => t.Is("IDENTITY")), IsFree = Kind(type) == DatabaseType.Decimal && Said(0) == 0,
                    Default = usual < 0 || usual + 1 >= piece.Count ? null : line[piece[usual + 1].Start..piece[(after < 0 ? piece.Count : after) - 1].End],
                });
            }
            else if (piece.Count > 1)
                Constraint(tokens, at, to);
            if (alone || end >= tokens.Count || tokens[end].IsSign(")"))
                break;
            at = end + 1;
        }
    }

    static long? Whole(Token token) => token.Kind == Token.Number && long.TryParse(token.Text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : null;

    static bool IsConstraint(Token token) => token.Kind == Token.Word && token.Text is "CONSTRAINT" or "PRIMARY" or "UNIQUE" or "FOREIGN" or "CHECK";

    /// <summary>The place of the comma or the bracket that ends a piece of a list between brackets.</summary>
    static int End(List<Token> tokens, int at)
    {
        for (var depth = 0; at < tokens.Count; at++)
        {
            if (tokens[at].IsSign("("))
                depth++;
            else if (tokens[at].IsSign(")") && depth-- == 0 || depth == 0 && tokens[at].IsSign(","))
                break;
        }
        return at;
    }

    /// <summary>What is said of a table's columns together.</summary>
    static void Constraint(List<Token> tokens, int at, Kept to)
    {
        var reading = new Reading(tokens) { At = at };
        var table = to.Table;
        var called = reading.Take("CONSTRAINT") ? reading.Named() : null;
        if (reading.Take("UNIQUE"))
        {
            if (reading.Names() is { Count: > 0 } alone)
            {
                table.Uniques.Add(alone);
                if (called != null)
                    to.Bonds[called] = alone;
            }
        }
        else if (reading.Take("PRIMARY") && reading.Take("KEY"))
        {
            foreach (var name in reading.Names())
            {
                if (table.Fields.FindIndex(c => c.Name == name) is >= 0 and var index)
                    table.Fields[index] = table.Fields[index] with { IsKey = true };
            }
        }
        else if (reading.Take("FOREIGN") && reading.Take("KEY") && reading.Names() is { Count: > 0 } columns && reading.Take("REFERENCES") && reading.Named() is { } other)
        {
            var named = !reading.Over && tokens[reading.At].IsSign("(") ? reading.Names() : [];
            var (update, delete) = (DatabaseRule.Refuse, DatabaseRule.Refuse);
            while (reading.Take("ON"))
            {
                var deletes = reading.Take("DELETE");
                if (!deletes && !reading.Take("UPDATE"))
                    break;
                var rule = reading.Take("CASCADE") ? DatabaseRule.Cascade : reading.Take("SET") ? reading.Take("NULL") ? DatabaseRule.SetNull : reading.Take("DEFAULT") ? DatabaseRule.SetDefault : DatabaseRule.Refuse : DatabaseRule.Refuse;
                if (reading.Take("NO"))
                    reading.Take("ACTION");
                else
                    reading.Take("RESTRICT");
                (update, delete) = deletes ? (update, rule) : (rule, delete);
            }
            table.Names.Add(new(columns, other, named, update, delete));
            if (called != null)
                to.Bonds[called] = table.Names[^1];
        }
    }

    /// <summary>A value as a statement writes it; goes on to the sign after it.</summary>
    static object? Value(List<Token> tokens, ref int at, DatabaseColumn column)
    {
        if (at >= tokens.Count)
            return null;
        var token = tokens[at++];
        if (token.Kind == Token.Word)
        {
            object? word = token.Text switch { "TRUE" => true, "FALSE" => false, _ => null };
            while (at < tokens.Count && !tokens[at].IsSign(",") && !tokens[at].IsSign(")"))
                at++;
            return word;
        }
        // A number of no finite value is written as a division by zero.
        var isDivided = token.Kind == Token.Number && at < tokens.Count && tokens[at].IsSign("/");
        while (at < tokens.Count && !tokens[at].IsSign(",") && !tokens[at].IsSign(")") && !tokens[at].Is("AND"))
            at++;
        var text = token.Text;
        switch (column.Type)
        {
            case DatabaseType.Text:
                return text;
            case DatabaseType.Whole or DatabaseType.Decimal when decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number):
                return number;
            case DatabaseType.Whole or DatabaseType.Decimal or DatabaseType.Real:
                return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var real) ? isDivided ? real / 0 : real : null;
            case DatabaseType.Logical:
                return text is "1" || text.Equals("true", StringComparison.OrdinalIgnoreCase);
            case DatabaseType.Date or DatabaseType.Moment:
                return DateTime.TryParse(text.Length > 27 ? text[..27] : text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment) ? moment : null;
            case DatabaseType.Time:
                return TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out var time) ? time : null;
            default:
                try
                {
                    return Convert.FromHexString(text);
                }
                catch (FormatException)
                {
                    return null;
                }
        }
    }

    /// <summary>Takes the row away that has the values a statement names ("A"=1 AND "B" IS NULL).</summary>
    static void Delete(DatabaseTable table, List<Token> tokens, int at)
    {
        var wanted = new List<(int Column, object? Value)>();
        while (at < tokens.Count && tokens[at].Kind is Token.Name or Token.Word)
        {
            var column = table.Fields.FindIndex(c => c.Name == tokens[at].Text);
            at++;
            if (column < 0 || at >= tokens.Count)
                return;
            if (tokens[at].Is("IS"))
            {
                wanted.Add((column, null));
                at += 2;
            }
            else if (tokens[at++].IsSign("="))
                wanted.Add((column, Value(tokens, ref at, table.Fields[column])));
            if (at < tokens.Count && !tokens[at++].Is("AND"))
                return;
        }
        if (wanted.Count > 0 && table.Rows.FindIndex(r => wanted.All(w => Equals(r[w.Column], w.Value))) is >= 0 and var row)
            table.Rows.RemoveAt(row);
    }

    // ---------------------------------------------------------------- the file of rows

    /// <summary>
    /// The rows of a table that lie in the file of rows, in the order of its first index: from the row at its root on by the places
    /// of the rows before and after it. A row is its size, sixteen bytes for each index (its balance, the rows to the left and right,
    /// the one above) and the values, each behind a byte that says whether there is one.
    /// </summary>
    static void Rows(byte[] file, long scale, Kept kept, TimeZoneInfo? zone)
    {
        if (kept.Roots is not [> 0 and var root, ..] || kept.Types.Count == 0)
            return;
        var (seen, above, place) = (new HashSet<long>(), new Stack<long>(), root);
        int Number(long at) => at >= 0 && at + 4 <= file.Length ? System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(file.AsSpan((int)at)) : 0;
        while ((place > 0 || above.Count > 0) && kept.Table.Rows.Count < MaxRows)
        {
            while (place > 0 && place * scale + 20 <= file.Length && seen.Add(place))
            {
                above.Push(place);
                place = Number(place * scale + 8);
            }
            if (above.Count == 0)
                break;
            place = above.Pop();
            var start = place * scale;
            if (Row(file, start + 4 + 16L * kept.Roots.Length, start + Number(start), kept, zone) is { } row)
                kept.Table.Rows.Add(row);
            place = Number(start + 12);
        }
    }

    static object?[]? Row(byte[] file, long from, long end, Kept kept, TimeZoneInfo? zone)
    {
        if (from < 0 || end > file.Length || from >= end)
            return null;
        var reader = new Bytes(file, (int)from, (int)end);
        var row = new object?[kept.Types.Count];
        for (var i = 0; i < row.Length && !reader.Over; i++)
        {
            if (reader.Byte() == 0)
                continue;
            switch (kept.Types[i])
            {
                case "TINYINT" or "SMALLINT":
                    row[i] = (decimal)reader.Short();
                    break;
                case "INTEGER" or "INT":
                    row[i] = (decimal)reader.Int();
                    break;
                case "BIGINT":
                    row[i] = (decimal)reader.Long();
                    break;
                case "REAL" or "FLOAT" or "DOUBLE":
                    row[i] = BitConverter.Int64BitsToDouble(reader.Long());
                    break;
                case "NUMERIC" or "DECIMAL":
                    var digits = new System.Numerics.BigInteger(reader.Take(reader.Int()), isBigEndian: true);
                    row[i] = Scaled(digits, reader.Int());
                    break;
                case "BOOLEAN" or "BIT":
                    row[i] = reader.Byte() != 0;
                    break;
                case "DATE":
                    row[i] = Local(reader.Long(), zone) is { } day ? day.AddHours(12).Date : null;
                    break;
                case "TIME":
                    row[i] = Local(reader.Long(), zone)?.TimeOfDay;
                    break;
                case "TIMESTAMP" or "DATETIME":
                    var moment = Local(reader.Long(), zone);
                    // Parts of a second stand beside it, once more what the thousandths say.
                    var parts = reader.Int();
                    row[i] = moment is { } known ? new DateTime(known.Ticks - known.Ticks % TimeSpan.TicksPerSecond + Math.Clamp(parts, 0, 999_999_999) / 100) : null;
                    break;
                case "BINARY" or "VARBINARY" or "LONGVARBINARY" or "OTHER" or "OBJECT":
                    row[i] = reader.Take(reader.Int()).ToArray();
                    break;
                default:
                    row[i] = Letters(reader.Take(reader.Int()));
                    break;
            }
        }
        return row;
    }

    /// <summary>A number as a whole one with so many of its digits behind the point, rounded where it has more.</summary>
    internal static System.Numerics.BigInteger Unscaled(decimal number, int scale)
    {
        Span<int> parts = stackalloc int[4];
        decimal.GetBits(number, parts);
        var digits = (new System.Numerics.BigInteger((uint)parts[2]) << 64) + (new System.Numerics.BigInteger((uint)parts[1]) << 32) + (uint)parts[0];
        var places = parts[3] >> 16 & 0xFF;
        if (places <= scale)
            digits *= System.Numerics.BigInteger.Pow(10, scale - places);
        else
        {
            var size = System.Numerics.BigInteger.Pow(10, places - scale);
            digits = (digits + size / 2) / size;
        }
        return parts[3] < 0 ? -digits : digits;
    }

    /// <summary>A number of so many digits after the point: a decimal one, or a double where that has no room for it.</summary>
    internal static object Scaled(System.Numerics.BigInteger digits, int scale)
    {
        if (scale is >= 0 and <= 28 && System.Numerics.BigInteger.Abs(digits) < System.Numerics.BigInteger.Pow(10, 28))
            return new decimal((int)(uint)(System.Numerics.BigInteger.Abs(digits) & uint.MaxValue), (int)(uint)(System.Numerics.BigInteger.Abs(digits) >> 32 & uint.MaxValue), (int)(uint)(System.Numerics.BigInteger.Abs(digits) >> 64 & uint.MaxValue), digits.Sign < 0, (byte)scale);
        return (double)digits / Math.Pow(10, Math.Clamp(scale, -300, 300));
    }

    /// <summary>Text as Java keeps it: UTF-8 in which letters beyond the first plane are two of three bytes each, and the letter 0 is two bytes.</summary>
    static string Letters(ReadOnlySpan<byte> bytes)
    {
        var text = new StringBuilder(bytes.Length);
        for (var i = 0; i < bytes.Length; i++)
        {
            int c = bytes[i];
            if (c >= 0xE0 && i + 2 < bytes.Length)
            {
                c = (c & 0x0F) << 12 | (bytes[i + 1] & 0x3F) << 6 | bytes[i + 2] & 0x3F;
                i += 2;
            }
            else if (c >= 0xC0 && i + 1 < bytes.Length)
                c = (c & 0x1F) << 6 | bytes[++i] & 0x3F;
            text.Append((char)c);
        }
        return text.ToString();
    }

    /// <summary>A moment the rows keep as thousandths of a second since 1970 in Greenwich, as the clock of the one who wrote it showed it.</summary>
    static DateTime? Local(long milliseconds, TimeZoneInfo? zone)
    {
        if (milliseconds is < -62_135_000_000_000 or > 253_402_000_000_000)
            return null;
        var moment = DateTime.UnixEpoch.AddMilliseconds(milliseconds);
        return zone == null ? moment : TimeZoneInfo.ConvertTimeFromUtc(moment, zone);
    }

    /// <summary>
    /// The time zone of the computer that wrote the database, by the abbreviation in the date of its properties ("#Thu Jan 22 17:20:56
    /// CET 2015"): days and times are kept as moments of Greenwich.
    /// </summary>
    static TimeZoneInfo? Zone(string? date)
    {
        if (date?.Split(' ', StringSplitOptions.RemoveEmptyEntries) is not { Length: >= 6 } words || !words[^3].Contains(':', StringComparison.Ordinal))
            return null;
        var said = words[^2];
        var name = said switch
        {
            "CET" or "CEST" or "MET" or "MEST" => "Europe/Berlin", "EET" or "EEST" => "Europe/Athens", "WET" or "WEST" => "Europe/Lisbon", "GMT" or "BST" => "Europe/London", "MSK" or "MSD" => "Europe/Moscow",
            "EST" or "EDT" => "America/New_York", "CST" or "CDT" => "America/Chicago", "MST" or "MDT" => "America/Denver", "PST" or "PDT" => "America/Los_Angeles", "AKST" or "AKDT" => "America/Anchorage",
            "AST" or "ADT" => "America/Halifax", "NST" or "NDT" => "America/St_Johns", "HST" => "Pacific/Honolulu", "BRT" or "BRST" => "America/Sao_Paulo", "ART" => "America/Argentina/Buenos_Aires",
            "JST" => "Asia/Tokyo", "KST" => "Asia/Seoul", "IST" => "Asia/Kolkata", "SGT" => "Asia/Singapore", "HKT" => "Asia/Hong_Kong", "AEST" or "AEDT" => "Australia/Sydney", "ACST" or "ACDT" => "Australia/Adelaide",
            "AWST" => "Australia/Perth", "NZST" or "NZDT" => "Pacific/Auckland", "SAST" => "Africa/Johannesburg", "UTC" => "UTC", _ => null,
        };
        try
        {
            return name != null ? TimeZoneInfo.FindSystemTimeZoneById(name) : null;
        }
        catch (Exception e) when (e is TimeZoneNotFoundException or InvalidTimeZoneException or System.Security.SecurityException)
        {
            return null;
        }
    }

    /// <summary>Bytes read one after the other; beyond their end there are only zeros.</summary>
    internal sealed class Bytes(byte[] file, int at, int end)
    {
        public int At { get; set; } = at;

        public bool Over => At >= end;

        public byte Byte() => At < end ? file[At++] : (byte)0;

        public short Short() => (short)(Byte() << 8 | Byte());

        public int Int() => Byte() << 24 | Byte() << 16 | Byte() << 8 | Byte();

        public long Long() => (long)(uint)Int() << 32 | (uint)Int();

        public ReadOnlySpan<byte> Take(int count)
        {
            if (count <= 0)
                return [];
            var taken = file.AsSpan(At, Math.Min(count, Math.Max(0, end - At)));
            At += taken.Length;
            return taken;
        }
    }
}

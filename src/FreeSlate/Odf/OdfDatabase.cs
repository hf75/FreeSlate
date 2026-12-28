using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace FreeSlate.Odf;

/// <summary>What the values of a database's column are.</summary>
enum DatabaseType
{
    Text, Whole, Decimal, Real, Logical, Date, Time, Moment, Bytes,
}

/// <param name="Digits">The decimal places of its numbers.</param>
/// <param name="Length">How long its texts may be; how many digits its numbers have.</param>
/// <param name="Key">Whether it tells the rows apart.</param>
sealed record DatabaseColumn(string Name, DatabaseType Type, int Digits = 0, int Length = 0, bool Key = false);

/// <summary>A table of a database: its values are texts, numbers (decimal or double), logical values, dates and times, bytes, or null.</summary>
sealed class DatabaseTable(string name)
{
    public string Name { get; set; } = name;
    public List<DatabaseColumn> Columns { get; } = [];
    public List<object?[]> Rows { get; } = [];
}

/// <summary>A query a database keeps: a statement of the language SQL under a name.</summary>
sealed record DatabaseQuery(string Name, string Statement, string? Remark = null);

/// <summary>
/// The tables of a database of OpenDocument (.odb). The file itself holds forms, reports and queries; its data lie beside them in
/// the files of the database: a script of SQL statements and a file of rows of HSQLDB 1.8, which LibreOffice Base keeps them in, or
/// a backup of Firebird, its other choice. A file may also only name a database that lies elsewhere: nothing is fetched from there.
/// </summary>
sealed partial class OdfDatabase
{
    /// <summary>The most rows and values that are read of one database.</summary>
    const int MaxRows = 5_000_000;

    public List<DatabaseTable> Tables { get; } = [];

    public List<DatabaseQuery> Queries { get; } = [];

    /// <summary>Reads the tables of a database file.</summary>
    /// <exception cref="InvalidDataException">The database lies outside the file.</exception>
    public static OdfDatabase Read(OdfPackage package)
    {
        var result = new OdfDatabase();
        var content = package.TryRead("content.xml") is { } bytes ? OdfPackage.Xml(bytes) : null;
        if (package.Exists("database/script"))
            result.Hsql(package);
        else if (package.TryRead("database/firebird.fbk") is { Length: > 0 } backup)
            result.Firebird(backup);
        else
        {
            // One nobody has put a table into yet has no files at all.
            var said = content?.Descendants().FirstOrDefault(e => e.Name.LocalName is "connection-resource" or "file-based-database" or "server-database");
            if (said == null || (string?)said.Attribute(OdfNs.XLink + "href") is not { } address || !address.StartsWith("sdbc:embedded:", StringComparison.Ordinal))
                throw new InvalidDataException("The database's data lie outside of the file, which only says where: there is nothing in it to open.");
        }
        foreach (var query in content?.Descendants(OdfNs.Database + "query") ?? [])
        {
            if ((string?)query.Attribute(OdfNs.Database + "name") is { Length: > 0 } name && (string?)query.Attribute(OdfNs.Database + "command") is { } command && command.Trim().TrimEnd(';').TrimEnd() is { Length: > 0 } statement)
                result.Queries.Add(new(name, statement, (string?)query.Attribute(OdfNs.Database + "description")));
        }
        return result;
    }

    // ---------------------------------------------------------------- HSQLDB

    /// <summary>A table as the script tells of it: how many indexes its rows are kept by, and where the first row of each lies.</summary>
    sealed class Kept(DatabaseTable table)
    {
        public DatabaseTable Table { get; } = table;
        public long[] Roots { get; set; } = [];

        /// <summary>The types by their names in the statement: how a row's bytes are read follows them.</summary>
        public List<string> Types { get; } = [];
    }

    void Hsql(OdfPackage package)
    {
        var properties = Encoding.Latin1.GetString(package.TryRead("database/properties") ?? []).Split('\n').Select(l => l.Trim()).ToList();
        string? Property(string name) => properties.FirstOrDefault(l => l.StartsWith(name + "=", StringComparison.Ordinal))?[(name.Length + 1)..];
        var zone = Zone(properties.LastOrDefault(l => l.StartsWith('#') && l.Any(char.IsAsciiDigit) && l.Contains(':', StringComparison.Ordinal)));
        var kept = new Dictionary<string, Kept>(StringComparer.Ordinal);
        if (Property("hsqldb.script_format") is not (null or "0"))
            throw new InvalidDataException("The database's script is not kept as text.");
        foreach (var line in Lines(package.Read("database/script")))
            Statement(line, kept);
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
        {
            foreach (var line in Lines(log))
                Statement(line, kept);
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

    /// <summary>The statements of a script: one on each line, letters beyond ASCII written as \uXXXX, the session's number before it in the log.</summary>
    static IEnumerable<string> Lines(byte[] script)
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
                yield return line;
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
            yield return text.ToString();
        }
    }

    /// <summary>A piece of a statement: a word as it stands (in capitals), a name or a text without its quotation marks, a number, a sign.</summary>
    readonly record struct Token(char Kind, string Text)
    {
        public const char Word = 'w', Name = 'n', Text1 = 't', Number = '1', Sign = 's';

        public bool Is(string word) => Kind == Word && Text == word;
        public bool IsSign(string sign) => Kind == Sign && Text == sign;
    }

    static List<Token> Tokens(string statement)
    {
        var result = new List<Token>();
        for (var i = 0; i < statement.Length;)
        {
            var c = statement[i];
            if (char.IsWhiteSpace(c))
            {
                i++;
                continue;
            }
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
                result.Add(new(c == '"' ? Token.Name : Token.Text1, text.ToString()));
                continue;
            }
            var start = i;
            if (char.IsAsciiDigit(c) || c is '-' or '.' && i + 1 < statement.Length && (char.IsAsciiDigit(statement[i + 1]) || statement[i + 1] == '.'))
            {
                for (i++; i < statement.Length && (char.IsAsciiLetterOrDigit(statement[i]) || statement[i] == '.' || statement[i] is '-' or '+' && statement[i - 1] is 'E' or 'e'); i++) { }
                result.Add(new(Token.Number, statement[start..i]));
            }
            else if (char.IsLetter(c) || c == '_')
            {
                for (i++; i < statement.Length && (char.IsLetterOrDigit(statement[i]) || statement[i] is '_' or '$'); i++) { }
                result.Add(new(Token.Word, statement[start..i].ToUpperInvariant()));
            }
            else
            {
                i++;
                result.Add(new(Token.Sign, c.ToString()));
            }
        }
        return result;
    }

    void Statement(string line, Dictionary<string, Kept> kept)
    {
        // The rows a script holds are most of its lines, and long: only what begins a statement of use is taken apart.
        if (!line.StartsWith("CREATE ", StringComparison.OrdinalIgnoreCase) && !line.StartsWith("INSERT ", StringComparison.OrdinalIgnoreCase) && !line.StartsWith("SET TABLE ", StringComparison.OrdinalIgnoreCase)
            && !line.StartsWith("DELETE ", StringComparison.OrdinalIgnoreCase) && !line.StartsWith("DROP ", StringComparison.OrdinalIgnoreCase) && !line.StartsWith("ALTER ", StringComparison.OrdinalIgnoreCase))
            return;
        var tokens = Tokens(line);
        var at = 0;
        bool Take(string word)
        {
            if (at >= tokens.Count || !tokens[at].Is(word))
                return false;
            at++;
            return true;
        }
        string? Named()
        {
            if (at >= tokens.Count || tokens[at].Kind is not (Token.Name or Token.Word))
                return null;
            var name = tokens[at++].Text;
            // The name of a schema may stand before it.
            if (at + 1 < tokens.Count && tokens[at].IsSign(".") && tokens[at + 1].Kind is Token.Name or Token.Word)
            {
                name = tokens[at + 1].Text;
                at += 2;
            }
            return name;
        }
        Kept? Table() => Named() is { } name && kept.TryGetValue(name, out var known) ? known : null;
        if (Take("CREATE"))
        {
            while (Take("CACHED") || Take("MEMORY") || Take("TEXT") || Take("GLOBAL") || Take("LOCAL") || Take("TEMPORARY") || Take("TEMP")) { }
            if (Take("TABLE") && Named() is { } name && at < tokens.Count && tokens[at].IsSign("("))
            {
                var made = new Kept(new DatabaseTable(name));
                Columns(tokens, at + 1, made);
                if (made.Table.Columns.Count > 0 && kept.TryAdd(name, made))
                    Tables.Add(made.Table);
            }
        }
        else if (Take("INSERT"))
        {
            if (Take("INTO") && Table() is { } into && Take("VALUES") && at < tokens.Count && tokens[at].IsSign("(") && into.Table.Rows.Count < MaxRows)
            {
                var row = new object?[into.Table.Columns.Count];
                at++;
                for (var i = 0; i < row.Length && at < tokens.Count; i++, at++)
                {
                    row[i] = Value(tokens, ref at, into.Table.Columns[i]);
                    if (at < tokens.Count && tokens[at].IsSign(")"))
                        break;
                }
                into.Table.Rows.Add(row);
            }
        }
        else if (Take("SET"))
        {
            if (Take("TABLE") && Table() is { } table && Take("INDEX") && at < tokens.Count && tokens[at].Kind == Token.Text1)
            {
                // One number for each index and the next number of a column that counts.
                var numbers = tokens[at].Text.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => long.TryParse(n, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : -1).ToArray();
                table.Roots = numbers.Length > 0 ? numbers[..^1] : [];
            }
        }
        else if (Take("DELETE"))
        {
            if (Take("FROM") && Table() is { } from && Take("WHERE"))
                Delete(from.Table, tokens, at);
        }
        else if (Take("DROP"))
        {
            if (Take("TABLE") && Table() is { } gone)
            {
                kept.Remove(gone.Table.Name);
                Tables.Remove(gone.Table);
            }
        }
        else if (Take("ALTER") && Take("TABLE") && Table() is { } changed && Take("RENAME") && Take("TO") && Named() is { } called)
        {
            kept.Remove(changed.Table.Name);
            changed.Table.Name = called;
            kept[called] = changed;
        }
    }

    /// <summary>The columns between the brackets of a table's statement, and what is said of all of them together.</summary>
    static void Columns(List<Token> tokens, int at, Kept to)
    {
        while (at < tokens.Count)
        {
            var end = at;
            for (var depth = 0; end < tokens.Count; end++)
            {
                if (tokens[end].IsSign("("))
                    depth++;
                else if (tokens[end].IsSign(")") && depth-- == 0 || depth == 0 && tokens[end].IsSign(","))
                    break;
            }
            var piece = tokens[at..end];
            var key = Enumerable.Range(0, Math.Max(0, piece.Count - 1)).FirstOrDefault(i => piece[i].Is("PRIMARY") && piece[i + 1].Is("KEY"), -1);
            if (piece.Count > 1 && !(piece[0].Kind == Token.Word && piece[0].Text is "CONSTRAINT" or "PRIMARY" or "UNIQUE" or "FOREIGN" or "CHECK") && piece[1].Kind == Token.Word)
            {
                var type = piece[1].Text;
                int Said(int which) => piece.Count > 3 && piece[2].IsSign("(") && piece.Skip(3).TakeWhile(t => !t.IsSign(")")).Where(t => t.Kind == Token.Number).ElementAtOrDefault(which) is { Text: { } number }
                    && int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : 0;
                to.Types.Add(type);
                to.Table.Columns.Add(new(piece[0].Text, Kind(type), Kind(type) == DatabaseType.Decimal ? Said(1) : 0, Said(0), key > 0));
            }
            else if (key >= 0)
            {
                foreach (var named in piece.Skip(key + 2).Where(t => t.Kind is Token.Name))
                {
                    if (to.Table.Columns.FindIndex(c => c.Name == named.Text) is >= 0 and var index)
                        to.Table.Columns[index] = to.Table.Columns[index] with { Key = true };
                }
            }
            if (end >= tokens.Count || tokens[end].IsSign(")"))
                break;
            at = end + 1;
        }
    }

    static DatabaseType Kind(string type) => type switch
    {
        "TINYINT" or "SMALLINT" or "INTEGER" or "INT" or "BIGINT" => DatabaseType.Whole,
        "NUMERIC" or "DECIMAL" => DatabaseType.Decimal,
        "REAL" or "FLOAT" or "DOUBLE" => DatabaseType.Real,
        "BOOLEAN" or "BIT" => DatabaseType.Logical,
        "DATE" => DatabaseType.Date,
        "TIME" => DatabaseType.Time,
        "TIMESTAMP" or "DATETIME" => DatabaseType.Moment,
        "BINARY" or "VARBINARY" or "LONGVARBINARY" or "OTHER" or "OBJECT" => DatabaseType.Bytes,
        _ => DatabaseType.Text,
    };

    /// <summary>A value as a statement writes it; goes on to the sign after it.</summary>
    static object? Value(List<Token> tokens, ref int at, DatabaseColumn column)
    {
        if (at >= tokens.Count)
            return null;
        var token = tokens[at++];
        if (token.Kind == Token.Word)
        {
            object? word = token.Text switch { "TRUE" => true, "FALSE" => false, _ => null };
            // A number of no finite value is written as a division.
            while (at < tokens.Count && !tokens[at].IsSign(",") && !tokens[at].IsSign(")"))
                at++;
            return word;
        }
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
                return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var real) ? real : null;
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
            var column = table.Columns.FindIndex(c => c.Name == tokens[at].Text);
            at++;
            if (column < 0 || at >= tokens.Count)
                return;
            if (tokens[at].Is("IS"))
            {
                wanted.Add((column, null));
                at += 2;
            }
            else if (tokens[at++].IsSign("="))
                wanted.Add((column, Value(tokens, ref at, table.Columns[column])));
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

    static object Scaled(System.Numerics.BigInteger digits, int scale)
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
    sealed class Bytes(byte[] file, int at, int end)
    {
        public int At { get; set; } = at;

        public bool Over => At >= end;

        public byte Byte() => At < end ? file[At++] : (byte)0;

        public short Short() => (short)(Byte() << 8 | Byte());

        public int Int() => Byte() << 24 | Byte() << 16 | Byte() << 8 | Byte();

        public long Long() => (long)(uint)Int() << 32 | (uint)Int();

        /// <summary>A number with its least byte first.</summary>
        public int Small() => Byte() | Byte() << 8 | Byte() << 16 | Byte() << 24;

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

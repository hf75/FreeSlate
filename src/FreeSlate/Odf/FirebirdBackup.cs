using System.Text;

namespace FreeSlate.Odf;

/// <summary>
/// A backup of Firebird 3, the form in which LibreOffice Base keeps a database of Firebird in its file: records one after the other, each a
/// byte for its kind and what is said of it - a number, its length, its bytes - up to a 0. Long values (statements, remarks, programs) stand
/// behind their attribute: that says how many bytes follow. The kinds and numbers were found by reading databases of our own to their end.
/// </summary>
sealed partial class FirebirdBackup
{
    /// <summary>The kinds of records that matter here.</summary>
    const int Head = 0, Domain = 2, Table = 3, Field = 4, Index = 5, Row = 6, Long = 7, Rows = 8, End = 9, Finish = 10, Trigger = 13, FunctionEnd = 17, Right = 22, Counter = 26, ProcedureEnd = 29, Constraint = 31, Reference = 32, Link = 33;

    /// <summary>The numbers of a table's records: its name; a column's type, length and so on.</summary>
    const int Named = 1, FieldDomain = 2, FieldType = 8, FieldSubtype = 9, FieldLength = 10, FieldScale = 11, FieldPosition = 13, FieldNumber = 22, FieldComputed = 23, FieldArray = 29, FieldRequired = 38,
        FieldCharacters = 41, FieldCharset = 42, FieldPrecision = 44, FieldCounter = 46, DefaultSaid = 39, FormulaSaid = 37, RemarkSaid = 35;

    /// <summary>The attributes whose four bytes tell how many bytes of a long value follow, by the kind of the record.</summary>
    static ReadOnlySpan<byte> LongOnes(int kind) => kind switch
    {
        1 => [10], Domain => [15, 18, 20, 35, 36, 37, 39], Table => [2, 13, 14], Field => [15, 35, 39], Index => [9, 10, 11], Trigger => [2, 3, 10, 11, 14], 15 => [9, 13, 14, 16], Counter => [4], 27 => [5, 7, 8, 13], 28 => [7, 8], 30 => [4], 35 => [10], _ => [],
    };

    /// <summary>What a record says: the last value of each number, and all of them in their order with the places they stand at in the file.</summary>
    sealed class Said
    {
        public List<(int Number, byte[] Value, int From, int To)> All { get; } = [];

        public byte[]? Find(int number) => All.FindLast(a => a.Number == number).Value;

        public string? Text(int number) => Find(number) is { } bytes ? Read(bytes).TrimEnd('\0').TrimEnd(' ') : null;

        public int Whole(int number) => Find(number) is { Length: 4 } bytes ? BitConverter.ToInt32(bytes) : 0;
    }

    /// <summary>A column of a table, in the order of the records, which is that of a row's values.</summary>
    internal sealed record Column
    {
        public required string Name { get; init; }

        /// <summary>The type by Firebird's number: 7, 8 and 16 whole numbers, 10 and 27 real ones, 12, 13 and 35 days, times and both, 14 and 37 texts, 23 logical, 261 long values.</summary>
        public int Type { get; init; }

        /// <summary>The bytes a value takes at most.</summary>
        public int Length { get; init; }

        /// <summary>Below zero, how many digits of a whole number stand after the point.</summary>
        public int Scale { get; init; }

        /// <summary>How many digits its decimal numbers have; 0 where that is not said.</summary>
        public int Precision { get; init; }

        public int Subtype { get; init; }

        public int Position { get; init; }

        /// <summary>The number long values name their column by.</summary>
        public int Number { get; init; }

        public int Charset { get; init; }

        public bool IsRequired { get; init; }

        public bool IsArray { get; init; }

        public string? Counter { get; init; }

        public string? Default { get; init; }

        public string? Remark { get; init; }

        /// <summary>The expression of a column that is worked out: a row has no value for it.</summary>
        public string? Formula { get; init; }

        /// <summary>Whether its texts are bytes (the character set OCTETS).</summary>
        public bool IsBytes => Type is 14 or 37 && Charset == 1 || Type == 261 && Subtype != 1;

        /// <summary>The letters its texts may have: those of UTF-8 are counted as four bytes.</summary>
        public int Letters => Length / (Charset is 4 ? 4 : Charset is 3 ? 3 : 1);

        /// <summary>The bytes a value takes in the memory of the computer that wrote it.</summary>
        public int Native => Type == 37 ? Length + 2 : Type switch { 261 => 8, _ when IsArray => 8, _ => Length };
    }

    /// <summary>A table or a view, and where its rows lie in the file.</summary>
    internal sealed class Relation(string name)
    {
        public string Name { get; } = name;

        public string? Statement { get; init; }

        public string? Remark { get; init; }

        public List<Column> Columns { get; } = [];

        /// <summary>The place of the first record behind its indexes, and that of its end; 0 where the backup has no rows of it.</summary>
        public int From { get; set; }

        public int To { get; set; }

        /// <summary>The rows as the file has them: where the records of each begin and end, and its values in the order of <see cref="Stored"/>.</summary>
        public List<(int From, int To, object?[] Values)> Rows { get; } = [];

        /// <summary>The columns a row has values for.</summary>
        public Column[] Stored => [.. Columns.Where(c => c.Formula == null)];

        /// <summary>Whether something stands among its rows that is not known: they can not be written anew then.</summary>
        public bool IsStrange { get; set; }
    }

    /// <summary>What is said of the columns of a table together.</summary>
    internal sealed record Bond(string Name, string Kind, string Table, string? Index);

    readonly byte[] file;

    FirebirdBackup(byte[] file) => this.file = file;

    public List<Relation> Relations { get; } = [];

    public List<Bond> Bonds { get; } = [];

    /// <summary>The indexes by their names: the table, its columns, for one of a foreign key the index of the key it names, and whether no two rows may be alike in it.</summary>
    public Dictionary<string, (string Table, List<string> Columns, string? Key, bool IsUnique)> Indexes { get; } = new(StringComparer.Ordinal);

    /// <summary>What becomes of rows that name others, by the name of their foreign key: on a change, on a deletion.</summary>
    public Dictionary<string, (string? OnUpdate, string? OnDelete)> Rules { get; } = new(StringComparer.Ordinal);

    /// <summary>A record that is no row: where it stands, what it says, and the table or view it tells of; null for the end of one.</summary>
    sealed record Part(int Kind, int From, int To, Said? Said, Relation? Of);

    /// <summary>The records in the order of the file, but for those of the rows.</summary>
    readonly List<Part> parts = [];

    /// <summary>Whether the file was read to its end, and all of it is known: else it can not be written anew.</summary>
    bool isWhole;

    /// <summary>The counters by their names: the number they stand at, and where that stands in the file.</summary>
    public Dictionary<string, (long Value, int Place)> Counters { get; } = new(StringComparer.Ordinal);

    /// <summary>Reads a backup.</summary>
    /// <param name="file">The bytes.</param>
    /// <param name="most">The most rows that are read of all its tables.</param>
    /// <exception cref="InvalidDataException">The bytes are no backup, or none made for any computer.</exception>
    public static FirebirdBackup Read(byte[] file, int most)
    {
        var result = new FirebirdBackup(file);
        var at = 1;
        if (file.Length < 8 || file[0] != Head || result.Record(ref at, Head) is not { } head || head.Whole(2) is < 1 or > 1000)
            throw new InvalidDataException("The file's database is no backup of Firebird.");
        // One made for this computer alone has its numbers in the order of its processor.
        if (head.Find(5) == null)
            throw new InvalidDataException("The backup of Firebird in the file is made for one kind of computer only.");
        var packed = head.Whole(4) != 0 || head.Find(4) != null;
        var domains = new Dictionary<string, Said>(StringComparer.Ordinal);
        Relation? defined = null;
        var filled = new HashSet<string>(StringComparer.Ordinal);
        result.parts.Add(new(Head, 0, at, head, null));
        while (at < file.Length)
        {
            var begun = at;
            var kind = file[at++];
            if (kind == Finish)
            {
                // Behind the end stand zeros up to a whole block.
                result.isWhole = file.AsSpan(at).IndexOfAnyExcept((byte)0) < 0;
                break;
            }
            if (kind is End or FunctionEnd or ProcedureEnd)
            {
                result.parts.Add(new(kind, begun, at, null, defined));
                defined = kind == End ? null : defined;
                continue;
            }
            if (result.Record(ref at, kind) is not { } said)
                break;
            var one = result.parts.Count;
            result.parts.Add(new(kind, begun, at, said, defined));
            switch (kind)
            {
                case Domain when said.Text(Named) is { } name:
                    domains[name] = said;
                    break;
                case Table when said.Text(Named) is { } name:
                    defined = new Relation(name) { Statement = said.Text(14), Remark = said.Text(13) };
                    // The tables of the database itself are none of the user's.
                    if (!name.StartsWith("RDB$", StringComparison.Ordinal) && !name.StartsWith("MON$", StringComparison.Ordinal) && !name.StartsWith("SEC$", StringComparison.Ordinal))
                        result.Relations.Add(defined);
                    result.parts[one] = result.parts[one] with { Of = defined };
                    break;
                case Field when defined != null && said.Text(Named) is { } name:
                    defined.Columns.Add(Described(name, said, domains.GetValueOrDefault(said.Text(FieldDomain) ?? "")));
                    break;
                case Rows when said.Text(Named) is { } name && result.Relations.Find(r => r.Name == name) is { } relation:
                    filled.Add(name);
                    result.parts[one] = result.parts[one] with { Of = relation };
                    result.Fill(relation, ref at, packed, ref most);
                    break;
                case Counter when said.Text(Named) is { } name && said.Find(3) is { Length: 8 } number:
                    result.Counters[name] = (BitConverter.ToInt64(number), said.All.FindLast(a => a.Number == 3).To - 8);
                    break;
                case Constraint when said.Text(Named) is { } name && said.Text(2) is { } type && said.Text(3) is { } table:
                    result.Bonds.Add(new(name, type, table, said.Text(6)));
                    break;
                case Reference when said.Text(Named) is { } name:
                    result.Rules[name] = (said.Text(4), said.Text(5));
                    break;
            }
        }
        // Something among the records was not known, and the rows behind it were passed over: they are found by the name of their table.
        foreach (var relation in result.Relations.Where(r => r.Statement == null && !filled.Contains(r.Name)))
        {
            var name = Encoding.UTF8.GetBytes(relation.Name);
            byte[] before = [Rows, Named, (byte)name.Length, .. name, 0];
            if (name.Length > 255 || file.AsSpan().IndexOf(before) is not (> 0 and var place))
                continue;
            at = place + name.Length + 4;
            result.isWhole = false;
            result.Fill(relation, ref at, packed, ref most);
        }
        return result;
    }

    static Column Described(string name, Said said, Said? domain)
    {
        static string? Source(string? text, string word) => text is { Length: > 0 } ? (text.StartsWith(word, StringComparison.OrdinalIgnoreCase) ? text[word.Length..] : text).Trim() : null;
        var computed = said.Whole(FieldComputed) != 0;
        return new Column
        {
            Name = name, Type = said.Whole(FieldType), Length = Math.Max(0, said.Whole(FieldLength)), Subtype = said.Whole(FieldSubtype), Scale = said.Whole(FieldScale), Precision = Math.Max(0, domain?.Whole(FieldPrecision) ?? 0), Position = said.Whole(FieldPosition),
            Number = said.Whole(FieldNumber), Charset = said.Find(FieldCharset) != null ? said.Whole(FieldCharset) : domain?.Whole(FieldCharset) ?? 0,
            IsRequired = said.Whole(FieldRequired) != 0 || domain?.Whole(FieldRequired) is > 0, IsArray = said.Whole(FieldArray) > 0, Counter = said.Text(FieldCounter),
            Default = Source(said.Text(DefaultSaid) ?? domain?.Text(DefaultSaid), "DEFAULT"), Remark = said.Text(RemarkSaid) is { Length: > 0 } remark ? remark : null,
            Formula = computed ? Source(domain?.Text(FormulaSaid), "COMPUTED BY") ?? "" : null,
        };
    }

    /// <summary>What is said of a record; null where the file ends before it does.</summary>
    Said? Record(ref int at, int kind)
    {
        var result = new Said();
        var counted = LongOnes(kind);
        while (at < file.Length && file[at] is > 0 and var number)
        {
            if (at + 2 > file.Length || at + 2 + file[at + 1] > file.Length)
                return null;
            var (from, value) = (at, file[(at + 2)..(at + 2 + file[at + 1])]);
            at += 2 + value.Length;
            if (value.Length == 4 && counted.Contains(number))
            {
                var length = BitConverter.ToInt32(value);
                if (length < 0 || length > file.Length - at)
                    return null;
                value = file[at..(at + length)];
                at += length;
            }
            result.All.Add((number, value, from, at));
        }
        return at++ < file.Length ? result : null;
    }

    /// <summary>Reads a table's rows: its indexes first, then the rows, each with its long values behind it, up to the record that ends them.</summary>
    void Fill(Relation relation, ref int at, bool packed, ref int most)
    {
        relation.From = 0;
        var columns = relation.Stored;
        var begun = -1;
        object?[]? values = null;
        void Done(int end)
        {
            if (values != null)
                relation.Rows.Add((begun, end, values));
            values = null;
        }
        while (at < file.Length)
        {
            var place = at;
            var kind = file[at++];
            if (kind == Index && relation.From == 0)
            {
                if (Record(ref at, Index) is not { } said)
                    return;
                parts.Add(new(Index, place, at, said, relation));
                if (said.Text(Named) is { } name)
                    Indexes[name] = (relation.Name, [.. said.All.Where(a => a.Number == 5).Select(a => Read(a.Value).TrimEnd('\0', ' '))], said.Text(8), said.Whole(4) != 0);
                continue;
            }
            if (relation.From == 0)
                relation.From = place;
            if (kind == Row)
            {
                Done(place);
                if (Unpacked(ref at, packed) is not { } bytes)
                {
                    relation.IsStrange = true;
                    return;
                }
                begun = place;
                values = most-- > 0 ? Decoded(bytes, columns) : null;
                // Rows there is no room for are none that could be written again.
                relation.IsStrange |= values == null;
            }
            else if (kind == Long)
            {
                if (LongValue(ref at) is not var (number, value))
                {
                    relation.IsStrange = true;
                    return;
                }
                if (values != null && Array.FindIndex(columns, c => c.Number == number && c.Type == 261) is >= 0 and var column)
                    values[column] = columns[column].Subtype == 1 ? Read(value) : value;
            }
            else if (kind == End)
            {
                Done(place);
                relation.To = place;
                parts.Add(new(End, place, at, null, relation));
                return;
            }
            else
            {
                relation.IsStrange = true;
                if (Record(ref at, kind) == null)
                    return;
            }
        }
        relation.IsStrange = true;
    }

    /// <summary>
    /// A row's bytes: how long they are here and how long they are written for any computer, then packed - a count of bytes that follow, or
    /// below zero of how often the next one stands.
    /// </summary>
    byte[]? Unpacked(ref int at, bool packed)
    {
        var length = 0;
        while (at < file.Length && file[at++] is > 0 and var number)
        {
            if (number != 2)
            {
                if (at + 1 + (at < file.Length ? file[at] : 0) > file.Length)
                    return null;
                if (number is 1 or 17 && file[at] == 4)
                    length = BitConverter.ToInt32(file, at + 1);
                at += 1 + file[at];
                continue;
            }
            if (length is <= 0 or > 1 << 24)
                return null;
            var result = new byte[length];
            if (!packed)
            {
                if (at + length > file.Length)
                    return null;
                file.AsSpan(at, length).CopyTo(result);
                at += length;
                return result;
            }
            for (var to = 0; to < length;)
            {
                if (at + 1 >= file.Length)
                    return null;
                var count = (sbyte)file[at++];
                var taken = Math.Min(Math.Abs((int)count), length - to);
                if (count > 0)
                {
                    if (at + taken > file.Length)
                        return null;
                    file.AsSpan(at, taken).CopyTo(result.AsSpan(to));
                    at += count;
                }
                else if (count < 0)
                    result.AsSpan(to, taken).Fill(file[at++]);
                to += taken;
            }
            return result;
        }
        return null;
    }

    /// <summary>A long value of the row before: the number of its column, and its pieces, each behind its length.</summary>
    (int Column, byte[] Value)? LongValue(ref int at)
    {
        var (column, pieces) = (0, 0);
        while (at < file.Length && file[at++] is > 0 and var number)
        {
            if (number != 7)
            {
                if (at + 1 + (at < file.Length ? file[at] : 0) > file.Length)
                    return null;
                var value = file[at] == 4 ? BitConverter.ToInt32(file, at + 1) : 0;
                (column, pieces) = number switch { 3 => (value, pieces), 5 => (column, value), _ => (column, pieces) };
                at += 1 + file[at];
                continue;
            }
            using var all = new MemoryStream();
            for (var i = 0; i < pieces; i++)
            {
                if (at + 2 > file.Length || at + 2 + (file[at] | file[at + 1] << 8) > file.Length)
                    return null;
                var length = file[at] | file[at + 1] << 8;
                all.Write(file, at + 2, length);
                at += 2 + length;
            }
            return (column, all.ToArray());
        }
        // One without a single byte ends before its pieces.
        return (column, []);
    }

    /// <summary>The first day days are counted from.</summary>
    static readonly DateTime FirstDay = new(1858, 11, 17);

    /// <summary>The values of a row, each filled up to four bytes, and after them for each whether it is there.</summary>
    static object?[] Decoded(byte[] bytes, Column[] columns)
    {
        var reader = new OdfDatabase.Bytes(bytes, 0, bytes.Length);
        var row = new object?[columns.Length];
        byte[] Taken(int count)
        {
            var taken = reader.Take(count).ToArray();
            reader.Take((4 - count % 4) % 4);
            return taken;
        }
        for (var i = 0; i < row.Length; i++)
        {
            var column = columns[i];
            object Number(System.Numerics.BigInteger value) => OdfDatabase.Scaled(value, Math.Clamp(-column.Scale, -300, 300));
            static DateTime? Day(int days) => days is > -678_000 and < 2_970_000 ? FirstDay.AddDays(days) : null;
            // Times are tenths of a thousandth of a second.
            static TimeSpan Time(int parts) => TimeSpan.FromTicks((uint)parts * (TimeSpan.TicksPerMillisecond / 10));
            if (column.IsArray)
            {
                reader.Take(8);
                continue;
            }
            switch (column.Type)
            {
                case 7 or 8:
                    row[i] = Number(reader.Int());
                    break;
                case 16:
                    row[i] = Number(reader.Long());
                    break;
                case 26:
                    row[i] = Number(new System.Numerics.BigInteger(reader.Take(16), isBigEndian: true));
                    break;
                case 10:
                    // A number of four bytes is meant as the shortest one that is it.
                    var single = BitConverter.Int32BitsToSingle(reader.Int());
                    row[i] = double.TryParse(single.ToString("R", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture, out var real) ? real : single;
                    break;
                case 11 or 27:
                    row[i] = BitConverter.Int64BitsToDouble(reader.Long());
                    break;
                case 12:
                    row[i] = Day(reader.Int());
                    break;
                case 13:
                    row[i] = Time(reader.Int());
                    break;
                case 35:
                    row[i] = Day(reader.Int()) + Time(reader.Int());
                    break;
                case 14:
                    var fixedOne = Taken(column.Length);
                    row[i] = column.IsBytes ? fixedOne : Read(fixedOne).TrimEnd(' ');
                    break;
                case 37:
                    var text = Taken(Math.Clamp(reader.Int(), 0, bytes.Length));
                    row[i] = column.IsBytes ? text : Read(text);
                    break;
                case 23:
                    row[i] = Taken(1) is [not 0];
                    break;
                case 261:
                    // The value itself follows the row in a record of its own; one without a byte has none.
                    row[i] = reader.Take(8).ContainsAnyExcept((byte)0) ? column.Subtype == 1 ? "" : Array.Empty<byte>() : null;
                    break;
            }
        }
        for (var i = 0; i < row.Length; i++)
        {
            if (reader.Int() != 0)
                row[i] = null;
        }
        return row;
    }

    /// <summary>A text: UTF-8, which LibreOffice makes its databases of, or, where the bytes are none, one byte a letter.</summary>
    static string Read(byte[] bytes)
    {
        try
        {
            return Strict.GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            return Encoding.Latin1.GetString(bytes);
        }
    }

    static readonly UTF8Encoding Strict = new(false, true);
}

using System.Buffers.Binary;
using System.Globalization;
using System.Numerics;
using System.Text;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// A backup of Firebird once more, with other rows, columns and tables: every record that has nothing to do with them stays as it is, byte for byte.
sealed partial class FirebirdBackup
{
    /// <summary>The backup with what has changed in its database.</summary>
    /// <param name="changes">What has become of its tables, and new ones.</param>
    /// <param name="views">The views that go.</param>
    /// <exception cref="InvalidOperationException">The backup holds what is not known here, or programs of the database name what is gone.</exception>
    public static byte[] Written(byte[] file, IReadOnlyList<DatabaseChange> changes, IReadOnlyCollection<string> views) => new Writer(Read(file, int.MaxValue), changes, views).Written();

    /// <summary>The longest name a table or a column may have, in bytes (measured).</summary>
    const int MostOfName = 31;

    /// <summary>How many bytes an index has room for (measured): a quarter of the blocks LibreOffice makes a database of, less what the index needs itself.</summary>
    const int MostOfIndex = 2039;

    /// <summary>The number of bytes each of a run of pieces has at most.</summary>
    const int MostOfPiece = 65535;

    /// <summary>What a right to a counter is about, among tables and domains.</summary>
    const int CounterRight = 14;

    sealed class Writer
    {
        /// <summary>A column as the rows are written: what is known of it, and which of the table's columns now it is; -1 for one that is worked out.</summary>
        sealed record Slot(Column Column, int Place);

        readonly FirebirdBackup backup;
        readonly byte[] file;
        readonly IReadOnlyList<DatabaseChange> changes;

        /// <summary>What becomes of the tables of the file.</summary>
        readonly Dictionary<Relation, DatabaseChange> changed = [];

        /// <summary>The tables and views that go.</summary>
        readonly HashSet<Relation> gone = [];

        /// <summary>The names of constraints, indexes, triggers and counters that go.</summary>
        readonly HashSet<string> bonds = new(StringComparer.Ordinal), indexes = new(StringComparer.Ordinal), triggers = new(StringComparer.Ordinal), counters = new(StringComparer.Ordinal);

        /// <summary>The records that come: domains, tables and their columns, rows, constraints, and what these name.</summary>
        readonly MemoryStream domains = new(), tables = new(), rows = new(), constraints = new(), links = new();

        /// <summary>The columns as the rows of a table are written, where its records are made anew.</summary>
        readonly Dictionary<Relation, List<Slot>> slots = [];

        int lastDomain, lastBond, lastKey;

        public Writer(FirebirdBackup backup, IReadOnlyList<DatabaseChange> changes, IReadOnlyCollection<string> views)
        {
            (this.backup, file, this.changes) = (backup, backup.file, changes);
            if (!backup.isWhole)
                throw new InvalidOperationException("The database of Firebird in the file holds something that is not known: it can not be written anew.");
            foreach (var relation in backup.Relations)
            {
                if (relation.Statement != null ? views.Contains(relation.Name) : changes.FirstOrDefault(c => c.Known?.Name == relation.Name) is { IsGone: true })
                    gone.Add(relation);
                else if (changes.FirstOrDefault(c => c.Known?.Name == relation.Name) is { IsChanged: true } change)
                {
                    changed[relation] = change;
                    if (relation.IsStrange || relation.From == 0 || relation.Columns.Exists(c => c.IsArray) && change.Rows != null)
                        throw new InvalidOperationException($"The table \"{relation.Name}\" can not be saved: its rows hold something that is not known.");
                }
            }
            lastDomain = Last(Domain, "RDB$");
            lastBond = Last(Constraint, "INTEG_");
            lastKey = backup.Indexes.Keys.Select(k => Number(k, "RDB$PRIMARY")).DefaultIfEmpty().Max();
        }

        static int Number(string? name, string before) => name != null && name.StartsWith(before, StringComparison.Ordinal) && int.TryParse(name.AsSpan(before.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;

        int Last(int kind, string before) => backup.parts.Where(p => p.Kind == kind).Select(p => Number(p.Said?.Text(Named), before)).DefaultIfEmpty().Max();

        public byte[] Written()
        {
            foreach (var change in changes.Where(c => !c.IsGone))
            {
                foreach (var name in change.Columns.Where((c, i) => change.From[i] < 0 || change.Known!.Fields[change.From[i]].Name != c.Name).Select(c => c.Name).Prepend(change.Name))
                {
                    if (Encoding.UTF8.GetByteCount(name) > MostOfName && name != change.Known?.Name)
                        throw new InvalidOperationException($"The name \"{name}\" is too long: the database takes none of more than {MostOfName} bytes.");
                }
            }
            Bound();
            Programs();
            foreach (var change in changes)
            {
                if (change.Known == null && change.Columns.Count > 0)
                    New(change);
            }
            using var result = new MemoryStream(file.Length + 4096);
            // New domains come before the first table, tables before the first rows, rows and constraints behind the last ones.
            var parts = backup.parts;
            var (firstTable, firstRows) = (parts.FindIndex(p => p.Kind == Table), parts.FindIndex(p => p.Kind is Counter or Rows));
            if (firstRows < 0)
                firstRows = parts.FindIndex(p => p.Kind is Trigger or Right or Constraint or Reference or Link);
            if (firstTable < 0)
                firstTable = firstRows;
            var lastRows = parts.FindLastIndex(p => p.Kind == End && p.Of?.To > 0 && p.From == p.Of.To) + 1;
            if (lastRows == 0)
                lastRows = parts.FindIndex(p => p.Kind is Trigger or Right or Constraint or Reference or Link);
            var lastConstraint = parts.FindLastIndex(p => p.Kind == Constraint) + 1;
            if (lastConstraint == 0)
                lastConstraint = parts.FindIndex(p => p.Kind is Reference or Link);
            // The records of the tables are made before the domains they need are written.
            var made = new byte[parts.Count][];
            for (var i = 0; i < parts.Count; i++)
                made[i] = Again(parts[i]);
            var at = 0;
            for (var i = 0; i <= parts.Count; i++)
            {
                void Put(MemoryStream those, int place)
                {
                    if ((place < 0 ? parts.Count : place) == i)
                        those.WriteTo(result);
                }
                if (i < parts.Count)
                {
                    // What stands between two records are the rows of a table.
                    var of = parts[i] is { Kind: End, Of: { } ended } && parts[i].From == ended.To ? ended : null;
                    if (of != null && changed.TryGetValue(of, out var change) && (change.Rows != null || change.IsShaped))
                        Filled(of, change, result);
                    else if (of == null || !gone.Contains(of))
                        result.Write(file, at, parts[i].From - at);
                    at = parts[i].To;
                }
                Put(domains, firstTable);
                Put(tables, firstRows);
                Put(rows, lastRows);
                Put(constraints, lastConstraint);
                if (i == parts.Count)
                    break;
                result.Write(made[i]);
            }
            links.WriteTo(result);
            // The end and the zeros behind it, up to a whole block.
            result.WriteByte(Finish);
            var block = backup.parts[0].Said!.Whole(6) is > 0 and <= 1 << 20 and var size && file.Length % size == 0 ? size : 512;
            while (result.Length % block != 0)
                result.WriteByte(0);
            return result.ToArray();
        }

        // ---------------------------------------------------------------- what goes with tables and columns

        /// <summary>Finds the constraints and indexes that have lost what they are about, and those that name these.</summary>
        void Bound()
        {
            // The number of a column that is not counted any more is kept by nobody.
            counters.UnionWith(gone.SelectMany(g => g.Columns).Concat(changed.SelectMany(c => c.Key.Columns.Where(k => k.Counter != null && (c.Value.Place(k.Name) is not (>= 0 and var place) || !c.Value.Columns[place].IsCounted)))).Select(c => c.Counter).OfType<string>());
            bool Has(string table, string column) => backup.Relations.Find(r => r.Name == table) is not { } relation || !gone.Contains(relation) && (!changed.TryGetValue(relation, out var change) || change.Place(column) >= 0);
            foreach (var (name, index) in backup.Indexes)
            {
                if (backup.Relations.Find(r => r.Name == index.Table) is { } relation && gone.Contains(relation) || index.Columns.Exists(c => !Has(index.Table, c)))
                    indexes.Add(name);
            }
            foreach (var (name, index) in backup.Indexes)
            {
                // Values of two types can not name each other.
                if (index.Key != null && (indexes.Contains(index.Key) || backup.Indexes.TryGetValue(index.Key, out var key) && index.Columns.Zip(key.Columns).Any(p => Type(index.Table, p.First) != Type(key.Table, p.Second))))
                    indexes.Add(name);
            }
            DatabaseType? Type(string table, string column) => backup.Relations.Find(r => r.Name == table) is { } relation && changed.TryGetValue(relation, out var change) && change.Place(column) is >= 0 and var place ? change.Columns[place].Type
                : changes.FirstOrDefault(c => c.Known?.Name == table)?.Known!.Fields.Find(f => f.Name == column)?.Type;
            var named = backup.parts.Where(p => p.Kind == Link).ToLookup(p => p.Said!.Text(Named), p => p.Said!.Text(2), StringComparer.Ordinal);
            foreach (var bond in backup.Bonds)
            {
                var relation = backup.Relations.Find(r => r.Name == bond.Table);
                if (relation != null && gone.Contains(relation) || bond.Index != null && indexes.Contains(bond.Index) || bond.Kind == "NOT NULL" && named[bond.Name].Any(c => c != null && !Has(bond.Table, c)))
                    bonds.Add(bond.Name);
            }
            foreach (var bond in bonds)
            {
                // What a relation does when a named row goes, and conditions, are programs of their own.
                if (backup.Bonds.Find(b => b.Name == bond)?.Kind != "NOT NULL")
                    triggers.UnionWith(named[bond].OfType<string>());
            }
        }

        /// <summary>Refuses names that go while programs of the database still have them: these can not be written anew.</summary>
        void Programs()
        {
            var lost = new List<(string Table, HashSet<string> Names)>();
            foreach (var relation in gone)
                lost.Add((relation.Name, [relation.Name]));
            foreach (var (relation, change) in changed)
            {
                HashSet<string> names = [.. relation.Columns.Select(c => c.Name).Where(n => change.Called(n) != n)];
                if (change.IsRenamed)
                    names.Add(relation.Name);
                if (names.Count > 0)
                    lost.Add((relation.Name, names));
            }
            if (lost.Count == 0)
                return;
            foreach (var part in backup.parts)
            {
                if (part.Said is not { } said || part.Of != null && gone.Contains(part.Of) || part.Kind == Trigger && (IsGone(said.Text(5)) || triggers.Contains(said.Text(4) ?? "")))
                    continue;
                int[] programs = part.Kind switch { Table => [2], Domain => [18, 20], Trigger => [2], 15 or 16 => [13, 14, 16], 27 => [5, 7, 8], _ => [] };
                foreach (var program in programs.Select(said.Find).OfType<byte[]>())
                {
                    bool Names(string name) => Encoding.UTF8.GetBytes(name) is { Length: < 256 } bytes && program.AsSpan().IndexOf([(byte)bytes.Length, .. bytes]) >= 0;
                    foreach (var (table, names) in lost)
                    {
                        // A program of the table itself names its columns without it; that of a domain is one of a column's.
                        var isOwn = part.Kind == Trigger ? said.Text(5) == table : part.Kind == Domain && backup.parts.Exists(p => p.Kind == Field && p.Of?.Name == table && p.Said!.Text(FieldDomain) == said.Text(Named));
                        if ((isOwn || Names(table)) && names.FirstOrDefault(Names) is { } name)
                            throw new InvalidOperationException($"\"{name}\" of the table \"{table}\" can not go or get another name: the program \"{said.Text(part.Kind == Trigger ? 4 : Named)}\" of the database names it.");
                    }
                }
            }
        }

        bool IsGone(string? table) => gone.Any(g => g.Name == table);

        // ---------------------------------------------------------------- records

        static byte[] Whole(int number, int value) => [(byte)number, 4, .. BitConverter.GetBytes(value)];

        static byte[] Text(int number, string text) => Encoding.UTF8.GetBytes(text) is { Length: <= 255 } bytes ? [(byte)number, (byte)bytes.Length, .. bytes] : throw new InvalidOperationException($"The name \"{text}\" is too long for the database.");

        static void Put(MemoryStream to, int kind, params ReadOnlySpan<byte[]> said)
        {
            to.WriteByte((byte)kind);
            foreach (var one in said)
                to.Write(one);
            to.WriteByte(0);
        }

        /// <summary>A record of the file with other values for some of its numbers; null for a number that goes.</summary>
        byte[] Again(Part part, Dictionary<int, byte[]?> values)
        {
            using var to = new MemoryStream();
            to.WriteByte((byte)part.Kind);
            var left = values.Where(v => v.Value != null).Select(v => v.Key).ToHashSet();
            foreach (var (number, _, from, end) in part.Said!.All)
            {
                if (!values.TryGetValue(number, out var other))
                    to.Write(file, from, end - from);
                else if (other != null && left.Remove(number))
                    to.Write(other);
            }
            foreach (var number in left)
                to.Write(values[number]!);
            to.WriteByte(0);
            return to.ToArray();
        }

        /// <summary>A record of the file as it is written now; nothing for one that goes.</summary>
        byte[] Again(Part part)
        {
            var said = part.Said;
            byte[] Same() => file[part.From..part.To];
            if (part.Of is { } of)
            {
                if (gone.Contains(of))
                    return [];
                if (!changed.TryGetValue(of, out var change))
                {
                    // A view's columns are of the types of those they show.
                    return part.Kind == Index && indexes.Contains(said!.Text(Named)!) ? [] : part.Kind == Field && Retyped(of, said!, 100) is { } other ? Again(part, Types(other)) : Same();
                }
                switch (part.Kind)
                {
                    case Table or Rows:
                        return change.IsRenamed ? Again(part, new() { [Named] = Text(Named, change.Name) }) : Same();
                    case Field when change.IsShaped:
                        return Again(part, of, change);
                    case End when part.From != of.To && change.IsShaped:
                        // Columns that come stand behind the others.
                        using (var to = new MemoryStream())
                        {
                            Columns(change, [.. Enumerable.Range(0, change.Columns.Count).Where(c => change.From[c] < 0)], Slots(of, change), of.Columns.Select(c => c.Number).DefaultIfEmpty().Max(), to);
                            to.WriteByte(End);
                            return to.ToArray();
                        }
                    case Index when indexes.Contains(said!.Text(Named)!):
                        return [];
                    case Index when change.IsShaped && backup.Indexes[said.Text(Named)!].Columns.Exists(c => change.Called(c) != c):
                        return Renamed(part, change);
                    default:
                        return Same();
                }
            }
            switch (part.Kind)
            {
                case Trigger when IsGone(said!.Text(5)) || triggers.Contains(said.Text(4) ?? ""):
                case Right when said!.Whole(8) == CounterRight ? counters.Contains(said.Text(5) ?? "") : IsGone(said.Text(5)):
                case Counter when counters.Contains(said!.Text(Named) ?? ""):
                case Constraint or Reference or Link when bonds.Contains(said!.Text(Named)!):
                    return [];
                case Trigger or Right when Called(said!.Text(5)) is { } called:
                    return Again(part, new() { [5] = Text(5, called) });
                case Constraint when Called(said!.Text(3)) is { } called:
                    return Again(part, new() { [3] = Text(3, called) });
                case Link when backup.Bonds.Find(b => b.Name == said!.Text(Named)) is { Kind: "NOT NULL" } bond && backup.Relations.Find(r => r.Name == bond.Table) is { } relation && changed.TryGetValue(relation, out var change)
                    && said!.Text(2) is { } column && change.Called(column) is { } name && name != column:
                    return Again(part, new() { [2] = Text(2, name) });
                case Counter when changed.Keys.FirstOrDefault(r => r.Columns.Exists(c => c.Counter == said!.Text(Named))) is { } counted && changed[counted].Next - 1 > backup.Counters[said!.Text(Named)!].Value:
                    return Again(part, new() { [3] = [3, 8, .. BitConverter.GetBytes(changed[counted].Next - 1)] });
                default:
                    return Same();
            }
        }

        /// <summary>What a table is called now; null for one that has its name still.</summary>
        string? Called(string? table) => changed.FirstOrDefault(c => c.Key.Name == table && c.Value.IsRenamed).Value?.Name;

        /// <summary>An index with the names its columns have now.</summary>
        byte[] Renamed(Part part, DatabaseChange change)
        {
            using var to = new MemoryStream();
            to.WriteByte((byte)part.Kind);
            foreach (var (number, value, from, end) in part.Said!.All)
            {
                if (number == 5 && Read(value).TrimEnd('\0', ' ') is var column && change.Called(column) is { } name && name != column)
                    to.Write(Text(5, name));
                else
                    to.Write(file, from, end - from);
            }
            to.WriteByte(0);
            return to.ToArray();
        }

        List<Slot> Slots(Relation relation, DatabaseChange change)
        {
            if (!slots.TryGetValue(relation, out var those))
                slots[relation] = those = change.IsShaped ? [] : [.. relation.Stored.Select(c => new Slot(c, change.Place(c.Name)))];
            return those;
        }

        /// <summary>A column of the file as it is now; nothing for one that is gone.</summary>
        byte[] Again(Part part, Relation relation, DatabaseChange change)
        {
            var name = part.Said!.Text(Named)!;
            var known = relation.Columns.Find(c => c.Name == name)!;
            if (change.Place(name) is not (>= 0 and var place))
                return [];
            var column = change.Columns[place];
            var values = new Dictionary<int, byte[]?>();
            if (column.Name != name)
                values[Named] = Text(Named, column.Name);
            if (place != known.Position)
                values[FieldPosition] = Whole(FieldPosition, place);
            var old = change.Known!.Fields[change.From[place]];
            if (known.Formula == null)
            {
                if ((column.Type, column.Kind, column.Length, column.Digits) != (old.Type, old.Kind, old.Length, old.Digits))
                {
                    known = Held(relation, change, place, name) with { Number = known.Number, IsRequired = known.IsRequired };
                    foreach (var (number, value) in Types(known))
                        values[number] = value;
                    if (column.Type != old.Type)
                        (values[FieldCounter], values[47], values[15], values[DefaultSaid]) = (null, null, null, null);
                }
                Slots(relation, change).Add(new(known, place));
            }
            return values.Count > 0 ? Again(part, values) : file[part.From..part.To];
        }

        /// <summary>A column of another type, or a wider one. Where an index holds it, it is only as wide as its values need it if the index has no room for more.</summary>
        /// <param name="name">What it is called in the file.</param>
        Column Held(Relation relation, DatabaseChange change, int place, string name)
        {
            var column = change.Columns[place];
            var holding = backup.Indexes.Where(i => i.Value.Table == relation.Name && i.Value.Columns.Contains(name) && !indexes.Contains(i.Key)).Select(i => i.Value.Columns).ToList();
            // The values of several columns take five bytes for each four of theirs (measured).
            bool Fits(Column made) => holding.TrueForAll(h => made.Type != 261 && (h.Count == 1 ? made.Length : h.Sum(c => ((c == name ? made.Length : relation.Columns.Find(k => k.Name == c)?.Length ?? 0) + 3) / 4 * 5)) <= MostOfIndex);
            var made = Typed(column, column.Name);
            if (!Fits(made) && column.Type == DatabaseType.Text)
                made = Typed(column with { Kind = "VARCHAR", Length = change.Rows!.Max(r => (r.Values[place] as string)?.Length) ?? 0 }, column.Name);
            return Fits(made) ? made : throw new InvalidOperationException($"The table \"{change.Name}\" can not be saved in the database: its index has no room for the values of the column \"{column.Name}\".");
        }

        /// <summary>What a column's record says of another type, whose domain is made for it.</summary>
        Dictionary<int, byte[]?> Types(Column column) => new()
        {
            [FieldDomain] = Text(FieldDomain, Made(column)), [FieldType] = Whole(FieldType, column.Type), [FieldLength] = Whole(FieldLength, column.Length), [FieldSubtype] = Whole(FieldSubtype, column.Subtype), [FieldScale] = Whole(FieldScale, column.Scale),
            [FieldCharset] = column.Charset > 0 ? Whole(FieldCharset, column.Charset) : null,
        };

        /// <summary>What a column of a view is now where the one it shows has got another type; null for one that is as it was.</summary>
        Column? Retyped(Relation view, Said column, int deep)
        {
            if (view.Statement == null || deep == 0 || column.Text(3) is not { } name)
                return null;
            var source = backup.parts.Find(p => p.Kind == 11 && ReferenceEquals(p.Of, view) && p.Said!.Whole(9) == column.Whole(4))?.Said!.Text(8);
            if (backup.Relations.Find(r => r.Name == source) is not { } relation)
                return null;
            if (relation.Statement != null)
                return backup.parts.Find(p => p.Kind == Field && ReferenceEquals(p.Of, relation) && p.Said!.Text(Named) == name)?.Said is { } said ? Retyped(relation, said, deep - 1) : null;
            if (!changed.TryGetValue(relation, out var change) || change.Place(name) is not (>= 0 and var place))
                return null;
            var (now, old) = (change.Columns[place], change.Known!.Fields[change.From[place]]);
            return (now.Type, now.Kind, now.Length, now.Digits) != (old.Type, old.Kind, old.Length, old.Digits) ? Typed(now, now.Name) : null;
        }

        /// <summary>The type Firebird keeps the values of a column in.</summary>
        static Column Typed(DatabaseColumn column, string name)
        {
            Column Of(int type, int length, int subtype = 0, int scale = 0, int charset = 0, int precision = 0) => new() { Name = name, Type = type, Length = length, Subtype = subtype, Scale = scale, Charset = charset, Precision = precision, IsRequired = column.IsRequired || column.IsKey };
            var digits = column.Kind.Length > 0 ? column.Length : column.Length + column.Digits;
            return column.Type switch
            {
                DatabaseType.Whole => column.Kind is "SMALLINT" or "TINYINT" ? Of(7, 2) : column.Kind == "INTEGER" || column.Kind.Length == 0 && column.Length <= 9 ? Of(8, 4) : Of(16, 8),
                DatabaseType.Decimal when Math.Max(digits, column.Digits + 1) <= 18 => Of(16, 8, column.Kind == "NUMERIC" ? 1 : 2, -column.Digits, precision: Math.Max(10, Math.Max(digits, column.Digits + 1))),
                DatabaseType.Decimal => Of(27, 8), DatabaseType.Real => column.Kind == "FLOAT" ? Of(10, 4) : Of(27, 8), DatabaseType.Logical => Of(23, 1), DatabaseType.Date => Of(12, 4), DatabaseType.Time => Of(13, 4), DatabaseType.Moment => Of(35, 8),
                DatabaseType.Bytes => Of(261, 8),
                _ => (column.Kind.Length > 0 || column.Length > 50 ? Math.Max(1, column.Length) : 50) is <= 8191 and var letters && column.Kind != "BLOB"
                    ? Of(column.Kind == "CHAR" ? 14 : 37, (column.Kind.Length > 0 ? letters : Array.Find([50, 100, 250, 1000, 4000, 8191], n => n >= letters)) * 4, charset: 4) : Of(261, 8, 1, charset: 4),
            };
        }

        /// <summary>Makes a domain for a column.</summary>
        string Made(Column column)
        {
            var name = "RDB$" + (++lastDomain).ToString(CultureInfo.InvariantCulture);
            Put(domains, Domain, Text(Named, name), Whole(FieldType, column.Type), Whole(FieldLength, column.Length), Whole(FieldSubtype, column.Subtype), Whole(FieldScale, column.Scale), column.Type == 261 ? Whole(12, 80) : [],
                column.Type is 14 or 37 ? Whole(FieldCharacters, column.Letters) : [], column.Charset > 0 ? [.. Whole(FieldCharset, column.Charset), .. Whole(43, 0)] : [], column.Type is 7 or 8 or 16 ? Whole(FieldPrecision, column.Precision) : []);
            return name;
        }

        /// <summary>The records of columns that come.</summary>
        void Columns(DatabaseChange change, List<int> places, List<Slot> to, int last, MemoryStream records)
        {
            foreach (var place in places)
            {
                var column = Typed(change.Columns[place], change.Columns[place].Name) with { Number = ++last };
                var isRequired = change.Columns[place] is { IsKey: true } or { IsRequired: true };
                Put(records, Field, Text(Named, column.Name), Text(FieldDomain, Made(column)), Whole(FieldPosition, place), Whole(FieldType, column.Type), Whole(FieldLength, column.Length), Whole(FieldSubtype, column.Subtype),
                    Whole(FieldScale, column.Scale), Whole(FieldNumber, column.Number), Whole(24, 0), Whole(34, 1), isRequired ? Whole(FieldRequired, 1) : [], column.Charset > 0 ? Whole(FieldCharset, column.Charset) : []);
                to.Add(new(column, place));
                if (!isRequired)
                    continue;
                var bond = "INTEG_" + (++lastBond).ToString(CultureInfo.InvariantCulture);
                Put(constraints, Constraint, Text(Named, bond), Text(2, "NOT NULL"), Text(3, change.Name), Text(4, "NO"), Text(5, "NO"));
                Put(links, Link, Text(Named, bond), Text(2, column.Name));
            }
        }

        /// <summary>The records of a new table, its key and its rows.</summary>
        void New(DatabaseChange change)
        {
            var columns = new List<Slot>();
            Put(tables, Table, Text(Named, change.Name), Whole(16, 1), Text(12, "SYSDBA"), Whole(18, 0));
            Columns(change, [.. Enumerable.Range(0, change.Columns.Count)], columns, 0, tables);
            tables.WriteByte(End);
            Put(rows, Rows, Text(Named, change.Name));
            var keys = change.Columns.FindAll(c => c.IsKey);
            if (keys.Count > 0)
            {
                var (index, bond) = ("RDB$PRIMARY" + (++lastKey).ToString(CultureInfo.InvariantCulture), "INTEG_" + (++lastBond).ToString(CultureInfo.InvariantCulture));
                Put(rows, Index, Text(Named, index), Whole(2, keys.Count), Whole(3, 0), Whole(4, 1), [.. keys.SelectMany(k => Text(5, k.Name))], Whole(7, 0));
                Put(constraints, Constraint, Text(Named, bond), Text(2, "PRIMARY KEY"), Text(3, change.Name), Text(4, "NO"), Text(5, "NO"), Text(6, index));
            }
            Filled(change.Rows!.Select(r => r.Values), columns, rows);
            rows.WriteByte(End);
        }

        // ---------------------------------------------------------------- rows

        /// <summary>The rows of a table of the file as they are now, each that has not changed as its bytes stand there.</summary>
        void Filled(Relation relation, DatabaseChange change, MemoryStream to)
        {
            var those = Slots(relation, change);
            foreach (var (from, values) in change.Rows ?? [.. change.Known!.Rows.Select((r, i) => (i, r))])
            {
                if (from >= 0 && !change.IsShaped)
                    to.Write(file, relation.Rows[from].From, relation.Rows[from].To - relation.Rows[from].From);
                else
                    Filled([values], those, to);
            }
        }

        int longs;

        void Filled(IEnumerable<object?[]> values, List<Slot> columns, MemoryStream to)
        {
            var native = columns.Sum(c => c.Column.Native + 2);
            ReadOnlySpan<byte> there = [0, 0, 0, 0], none = [255, 255, 255, 255];
            foreach (var row in values)
            {
                using var bytes = new MemoryStream();
                var behind = new List<(int Number, byte[] Value)>();
                foreach (var (column, place) in columns)
                    Encoded(place >= 0 ? row[place] : null, column, bytes, behind);
                foreach (var (_, place) in columns)
                    bytes.Write(place >= 0 && row[place] != null ? there : none);
                to.WriteByte(Row);
                to.Write(Whole(1, native));
                to.Write(Whole(17, (int)bytes.Length));
                to.WriteByte(2);
                Packed(bytes.GetBuffer().AsSpan(0, (int)bytes.Length), to);
                foreach (var (number, value) in behind)
                {
                    to.WriteByte(Long);
                    to.Write(Whole(3, number));
                    to.Write(Whole(6, Math.Min(value.Length, MostOfPiece)));
                    to.Write(Whole(5, (value.Length + MostOfPiece - 1) / MostOfPiece));
                    to.Write(Whole(4, 0));
                    to.WriteByte(7);
                    for (var at = 0; at < value.Length; at += MostOfPiece)
                    {
                        var length = Math.Min(MostOfPiece, value.Length - at);
                        to.Write([(byte)length, (byte)(length >> 8)]);
                        to.Write(value, at, length);
                    }
                }
            }
        }

        /// <summary>A value as it stands in a row, filled up to four bytes; long ones stand behind the row.</summary>
        void Encoded(object? value, Column column, MemoryStream to, List<(int Number, byte[] Value)> behind)
        {
            Span<byte> place = stackalloc byte[16];
            place.Clear();
            void Filling(int count) => to.Write(stackalloc byte[(4 - count % 4) % 4]);
            // A number without its point; what does not fit is none that the columns were made for.
            BigInteger Number(int bytes)
            {
                var number = value switch
                {
                    decimal d => OdfDatabase.Unscaled(d, -column.Scale), double d when double.IsFinite(d) => new BigInteger(Math.Round(d * Math.Pow(10, -column.Scale), MidpointRounding.AwayFromZero)), _ => BigInteger.Zero,
                };
                return number.GetByteCount() <= bytes ? number : throw new InvalidOperationException($"The number {OdfStatement.ValueText(value)} is too great for the column \"{column.Name}\".");
            }
            static double Real(object? value) => value switch { double d => d, decimal d => (double)d, _ => 0 };
            static int Days(object? value) => value is DateTime day ? (int)(day.Date - FirstDay).TotalDays : 0;
            static int Parts(object? value) => (int)((value switch { TimeSpan time => time, DateTime moment => moment.TimeOfDay, _ => TimeSpan.Zero }).Ticks / (TimeSpan.TicksPerMillisecond / 10));
            switch (column.Type)
            {
                case 7 or 8:
                    BinaryPrimitives.WriteInt32BigEndian(place, (int)Number(column.Type == 7 ? 2 : 4));
                    to.Write(place[..4]);
                    break;
                case 16:
                    BinaryPrimitives.WriteInt64BigEndian(place, (long)Number(8));
                    to.Write(place[..8]);
                    break;
                case 26:
                    BinaryPrimitives.WriteInt128BigEndian(place, (Int128)Number(16));
                    to.Write(place);
                    break;
                case 10:
                    BinaryPrimitives.WriteSingleBigEndian(place, (float)Real(value));
                    to.Write(place[..4]);
                    break;
                case 11 or 27:
                    BinaryPrimitives.WriteDoubleBigEndian(place, Real(value));
                    to.Write(place[..8]);
                    break;
                case 12:
                    BinaryPrimitives.WriteInt32BigEndian(place, Days(value));
                    to.Write(place[..4]);
                    break;
                case 13:
                    BinaryPrimitives.WriteInt32BigEndian(place, Parts(value));
                    to.Write(place[..4]);
                    break;
                case 35:
                    BinaryPrimitives.WriteInt32BigEndian(place, Days(value));
                    BinaryPrimitives.WriteInt32BigEndian(place[4..], Parts(value));
                    to.Write(place[..8]);
                    break;
                case 14 or 37:
                    var bytes = Bytes(value, column);
                    if (bytes.Length > column.Length)
                        throw new InvalidOperationException($"A value is too long for the column \"{column.Name}\".");
                    if (column.Type == 37)
                    {
                        BinaryPrimitives.WriteInt32BigEndian(place, bytes.Length);
                        to.Write(place[..4]);
                    }
                    to.Write(bytes);
                    if (column.Type == 14)
                    {
                        var rest = new byte[column.Length - bytes.Length];
                        rest.AsSpan().Fill(value != null && !column.IsBytes ? (byte)' ' : (byte)0);
                        to.Write(rest);
                    }
                    Filling(column.Type == 14 ? column.Length : bytes.Length);
                    break;
                case 23:
                    place[0] = value is true or decimal and not 0 or double and not 0 ? (byte)1 : (byte)0;
                    to.Write(place[..4]);
                    break;
                case 261:
                    if (value != null)
                    {
                        // The number of a long value: none has it twice.
                        place[3] = 0x80;
                        BinaryPrimitives.WriteInt32BigEndian(place[4..], ++longs);
                        behind.Add((column.Number, Bytes(value, column)));
                    }
                    to.Write(place[..8]);
                    break;
                default:
                    if (!column.IsArray)
                        throw new InvalidOperationException($"The column \"{column.Name}\" is of a type that is not known.");
                    to.Write(place[..8]);
                    break;
            }
        }

        static byte[] Bytes(object? value, Column column) => value switch
        {
            null => [], byte[] bytes => bytes, string text when column.Charset is 0 or 3 or 4 || !text.All(c => c < 256) => Encoding.UTF8.GetBytes(text), string text => Encoding.Latin1.GetBytes(text), _ => Encoding.UTF8.GetBytes(Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""),
        };

        /// <summary>Bytes as they are packed: a count of those that follow, or below zero of how often the next one stands.</summary>
        static void Packed(ReadOnlySpan<byte> bytes, MemoryStream to)
        {
            static int Same(ReadOnlySpan<byte> bytes, int at)
            {
                var end = at + 1;
                while (end < bytes.Length && end - at < 127 && bytes[end] == bytes[at])
                    end++;
                return end - at;
            }
            for (var at = 0; at < bytes.Length;)
            {
                if (Same(bytes, at) is >= 3 and var often)
                {
                    to.WriteByte((byte)-often);
                    to.WriteByte(bytes[at]);
                    at += often;
                    continue;
                }
                var end = at + 1;
                while (end < bytes.Length && end - at < 127 && Same(bytes, end) < 3)
                    end++;
                to.WriteByte((byte)(end - at));
                to.Write(bytes[at..end]);
                at = end;
            }
        }
    }
}

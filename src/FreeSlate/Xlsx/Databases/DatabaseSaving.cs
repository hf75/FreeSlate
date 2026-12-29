using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>
/// Saves a database as the file it was opened from with what has changed since: rows, columns and tables, how these are shown, queries. What the file
/// has beside them - forms, reports, scripts, settings - stays as it is, and one in which nothing has changed is the same to the last byte.
/// </summary>
sealed partial class DatabaseSaving
{
    readonly Workbook book;
    readonly Database database;
    readonly OdfPackage package;

    /// <summary>What the file says, read once more: the tables of the workbook have given up their rows to the sheets.</summary>
    readonly OdfDatabase file;

    readonly List<DatabaseChange> changes;

    /// <summary>The names tables have now, by those they had.</summary>
    readonly Dictionary<string, string> names;

    /// <summary>What becomes of the views, by the names the file has for them; null for one that is gone.</summary>
    readonly Dictionary<string, OdfDatabase.View?> views = new(StringComparer.Ordinal);

    readonly Dictionary<string, byte[]?> files = new(StringComparer.Ordinal);
    readonly List<(string Name, string Type, byte[]? Bytes)> added = [];

    /// <summary>The bytes of the file as the workbook has its database now.</summary>
    /// <exception cref="InvalidOperationException">The database would not take what the sheets hold: rows without a key, two with the same, one that names a row there is not.</exception>
    public static byte[] Save(Workbook book, Database database)
    {
        using var package = OdfPackage.Open(database.File);
        return new DatabaseSaving(book, database, package).Made();
    }

    DatabaseSaving(Workbook book, Database database, OdfPackage package)
    {
        (this.book, this.database, this.package, file) = (book, database, package, OdfDatabase.Read(package));
        var now = DatabaseSheets.Tables(book, database);
        changes = [.. file.Tables.Select((t, i) => (Table: t, Opened: database.Said.Tables[i])).Where(p => p.Table.Statement == null)
            .Select(p => new DatabaseChange(p.Table, now.Find(n => ReferenceEquals(n.Known, p.Opened)))), .. now.Where(n => n.Known == null).Select(n => new DatabaseChange(null, n))];
        names = changes.Where(c => c.IsRenamed).ToDictionary(c => c.Known!.Name, c => c.Name, StringComparer.Ordinal);
    }

    /// <summary>A statement with the names tables have now.</summary>
    string Followed(string statement) => names.Count == 0 ? statement : OdfStatement.Renamed(statement, name => names.GetValueOrDefault(name));

    byte[] Made()
    {
        // What a table's rows must be is asked of the rows as they are written: with what the database fills in itself.
        if (changes.Exists(c => c.IsChanged))
        {
            if (!file.IsEmbedded)
                throw new InvalidOperationException($"The data of the database do not lie in the file but in \"{file.Address}\": its tables can not be changed here.");
            Check();
        }
        Queries();
        if (changes.Exists(c => c.IsChanged) || views.Count > 0)
            Data();
        foreach (var change in changes)
            Look(change);
        Documents();
        if (isContentChanged)
            files["content.xml"] = OdfPackageWriter.Bytes(file.Content!.Root!);
        return files.Count == 0 && added.Count == 0 ? database.File : package.Again(files, added);
    }

    /// <summary>Writes what the database's own files hold.</summary>
    void Data()
    {
        Dictionary<string, byte[]?> made;
        if (package.Exists("database/script"))
            made = OdfDatabase.Saved(package, changes, views);
        else if (package.TryRead("database/firebird.fbk") is { Length: > 0 } backup)
            made = new(StringComparer.Ordinal) { ["database/firebird.fbk"] = FirebirdBackup.Written(backup, changes, [.. views.Keys]) };
        else
        {
            // One without any table has no files yet, and is of the kind that is written here.
            made = OdfDatabase.Made([.. changes.Where(c => !c.IsGone).Select(Table)], book.Culture);
            if (Body is { } body)
            {
                foreach (var address in body.Element(Db + "data-source")?.Descendants().Attributes(OdfNs.XLink + "href").Where(a => a.Value.StartsWith("sdbc:embedded:", StringComparison.Ordinal) && a.Value != "sdbc:embedded:hsqldb").ToList() ?? [])
                    (address.Value, isContentChanged) = ("sdbc:embedded:hsqldb", true);
            }
        }
        foreach (var (name, bytes) in made)
        {
            if (package.Exists(name))
                files[name] = bytes;
            else if (bytes != null)
                added.Add((name, "", bytes));
        }
    }

    static DatabaseTable Table(DatabaseChange change)
    {
        var table = new DatabaseTable(change.Name);
        table.Fields.AddRange(change.Columns);
        table.Rows = change.Rows?.ConvertAll(r => r.Values) ?? change.Known!.Rows;
        return table;
    }

    // ---------------------------------------------------------------- what the database takes

    /// <summary>
    /// Refuses what the database would not take, for a file that breaks its own rules can not be opened any more: a row without a value a column must have, two
    /// rows with the same key, one that names a row of another table that is not there. What the file breaks already is no matter.
    /// </summary>
    void Check()
    {
        var asking = database.Asking(null);
        foreach (var change in changes.Where(c => c is { IsGone: false, Rows: not null }))
        {
            change.Fill((said, column) => Usual(said, column, asking));
            var known = change.Known;
            for (var c = 0; c < change.Columns.Count; c++)
            {
                var (column, from) = (change.Columns[c], change.From[c]);
                if ((column.IsRequired || column.IsKey) && column.Formula == null && change.Rows!.Exists(r => r.Values[c] == null && !(r.From >= 0 && from >= 0 && known!.Rows[r.From][from] == null)))
                    throw Refused(change, $"a row has no value in the column \"{column.Name}\", which must have one");
            }
            Differ(change, [.. Enumerable.Range(0, change.Columns.Count).Where(c => change.Columns[c].IsKey)]);
            foreach (var unique in known?.Uniques ?? [])
                Differ(change, [.. unique.Select(change.Place)]);
        }
        foreach (var change in changes.Where(c => c is { IsGone: false, Known: not null }))
        {
            foreach (var relation in change.Known!.Names)
            {
                if (changes.Find(c => c.Known?.Name == relation.Table) is { IsGone: false } other && (change.Rows != null || other.Rows != null))
                    Name(change, other, relation);
            }
        }
    }

    static InvalidOperationException Refused(DatabaseChange change, string why) => new($"The table \"{change.Name}\" can not be saved in the database: {why}.");

    /// <summary>The value a new row has in a column that has none, by what the database says of it.</summary>
    static object? Usual(string said, DatabaseColumn column, OdfAsking asking)
    {
        try
        {
            return OdfStatement.Ask($"SELECT CAST({said} AS {OdfDatabase.TypeOf(column)})", asking).Rows is [[var value, ..], ..] ? value : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>Refuses two rows with the same values in columns that tell them apart, but for as many as the file has already.</summary>
    static void Differ(DatabaseChange change, List<int> places)
    {
        if (places.Count == 0 || places.Contains(-1))
            return;
        Dictionary<object[], int> Counted(IEnumerable<object?[]> rows, List<int> places)
        {
            var counts = new Dictionary<object[], int>(new Alike());
            foreach (var row in rows)
            {
                if (Key(row, places) is var key && key.Length == places.Count)
                    counts[key] = counts.GetValueOrDefault(key) + 1;
            }
            return counts;
        }
        Dictionary<object[], int>? were = null;
        foreach (var (key, count) in Counted(change.Current, places))
        {
            if (count == 1)
                continue;
            were ??= change.Known != null && places.TrueForAll(p => change.From[p] >= 0) ? Counted(change.Known.Rows, places.ConvertAll(p => change.From[p])) : [];
            if (count > were.GetValueOrDefault(key))
                throw Refused(change, $"two rows have the same {Said(key)} in {Named(change, places)}, which tells them apart");
        }
    }

    /// <summary>The values of a row in some columns; fewer where some are empty.</summary>
    static object[] Key(object?[] row, List<int> places) => [.. places.Select(p => row[p]).OfType<object>()];

    /// <summary>Refuses a row that names one of another table that is not there, but for names nobody has in the file either.</summary>
    static void Name(DatabaseChange change, DatabaseChange other, DatabaseRelation relation)
    {
        var known = other.Known!;
        var named = relation.TableColumns.Count > 0 ? relation.TableColumns : [.. known.Fields.Where(f => f.IsKey).Select(f => f.Name)];
        var (own, places) = (relation.Columns.Select(change.Place).ToList(), named.Select(other.Place).ToList());
        // A relation of columns that are gone goes with them.
        if (own.Count != places.Count || own.Count == 0 || own.Contains(-1) || places.Contains(-1) || own.Zip(places).Any(p => change.Columns[p.First].Type != other.Columns[p.Second].Type))
            return;
        var there = new HashSet<object[]>(other.Current.Select(r => Key(r, places)), new Alike());
        static HashSet<object[]> Keys(DatabaseTable table, IEnumerable<string> columns) => new(table.Rows.Select(r => Key(r, [.. columns.Select(c => table.Fields.FindIndex(f => f.Name == c))])), new Alike());
        HashSet<object[]>? loose = null;
        foreach (var values in change.Current)
        {
            var key = Key(values, own);
            if (key.Length < own.Count || there.Contains(key))
                continue;
            if (loose == null)
            {
                loose = Keys(change.Known!, relation.Columns);
                loose.ExceptWith(Keys(known, named));
            }
            if (!loose.Contains(key))
                throw Refused(change, $"the {Said(key)} in {Named(change, own)} {(key.Length == 1 ? "names" : "name")} no row of the table \"{other.Name}\"");
        }
    }

    static string Said(object[] key) => (key.Length == 1 ? "value " : "values ") + string.Join(", ", key.Select(k => k is string text ? $"\"{text}\"" : OdfStatement.ValueText(k)));

    static string Named(DatabaseChange change, List<int> places) => (places.Count == 1 ? "the column " : "the columns ") + string.Join(", ", places.Select(p => $"\"{change.Columns[p].Name}\""));

    /// <summary>Whether two keys are the same, numbers whatever places they are written with.</summary>
    sealed class Alike : IEqualityComparer<object[]>
    {
        public bool Equals(object[]? one, object[]? other) => one!.Length == other!.Length && one.Zip(other).All(p => p is { First: byte[] a, Second: byte[] b } ? a.AsSpan().SequenceEqual(b) : p.First.Equals(p.Second));

        public int GetHashCode(object[] key)
        {
            var hash = new HashCode();
            foreach (var value in key)
            {
                if (value is byte[] bytes)
                    hash.AddBytes(bytes.AsSpan(0, Math.Min(64, bytes.Length)));
                else
                    hash.Add(value);
            }
            return hash.ToHashCode();
        }
    }
}

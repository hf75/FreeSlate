using System.Globalization;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>What has become of a table since its file was opened: its name, its columns and its rows on the sheet held against those of the file; or a table that has come to it.</summary>
sealed class DatabaseChange
{
    /// <param name="known">The table as the file has it, with its rows; null for a new one.</param>
    /// <param name="now">The table as the sheets have it; null for one they have no more.</param>
    public DatabaseChange(DatabaseTable? known, GatheredTable? now)
    {
        (Known, Now, Next) = (known, now, known?.Next ?? 0);
        if (now == null)
        {
            (Columns, From) = ([], []);
            return;
        }
        var read = now.Read();
        var rows = read.Rows.Cast<object?[]>().ToList();
        // A sheet with nothing on it any more is a table without rows.
        var isBare = known != null && read.Columns.Count == 0;
        From = isBare ? [.. Enumerable.Range(0, known!.Fields.Count)] : now.From;
        Columns = isBare ? [.. known!.Fields] : [.. read.Columns.Select((c, i) => Roomy(c, i, rows))];
        IsShaped = known == null || Columns.Count != known.Fields.Count || Columns.Where((c, i) => From[i] != i || Differs(c, known.Fields[i])).Any();
        Rows = known == null ? rows.ConvertAll(r => (-1, r)) : Compared(known, rows);
    }

    /// <summary>The table as the file has it; null for a new one.</summary>
    public DatabaseTable? Known { get; }

    /// <summary>The table as the sheets have it; null for one that is gone.</summary>
    public GatheredTable? Now { get; }

    public string Name => Now?.Name ?? Known!.Name;

    public bool IsGone => Now == null;

    public bool IsRenamed => Known != null && Now != null && Now.Name != Known.Name;

    /// <summary>The columns it has now.</summary>
    public List<DatabaseColumn> Columns { get; }

    /// <summary>For each column the place of the one of the file it is, -1 for a new one.</summary>
    public int[] From { get; }

    /// <summary>Whether its columns are others than in the file, stand in another order, or are of another type.</summary>
    public bool IsShaped { get; }

    /// <summary>The rows as they are written: each with the place of the one of the file it is, -1 for a new one or one with another value. Null where the file has them all, and no others.</summary>
    public List<(int From, object?[] Values)>? Rows { get; private set; }

    /// <summary>The number its next row gets in the column the database counts itself.</summary>
    public long Next { get; private set; }

    /// <summary>The rows it has now.</summary>
    public IEnumerable<object?[]> Current => Rows?.Select(r => r.Values) ?? Known!.Rows;

    /// <summary>Whether the database has to be written otherwise for it.</summary>
    public bool IsChanged => Known == null || IsGone || IsRenamed || IsShaped || Rows != null;

    /// <summary>The place a column of the file has now; -1 for one that is gone.</summary>
    public int Place(string column) => Known!.Fields.FindIndex(f => f.Name == column) is >= 0 and var place ? Array.IndexOf(From, place) : -1;

    /// <summary>What a column of the file is called now; null for one that is gone.</summary>
    public string? Called(string column) => Place(column) is >= 0 and var place ? Columns[place].Name : null;

    static bool Differs(DatabaseColumn one, DatabaseColumn other) => one.Name != other.Name || one.Type != other.Type || one.Kind != other.Kind || one.Length != other.Length || one.Digits != other.Digits;

    /// <summary>A column with room for the values that have come to it. That the file itself has greater ones than its type takes is no reason to change it.</summary>
    DatabaseColumn Roomy(DatabaseColumn column, int place, List<object?[]> rows)
    {
        if (column.Formula != null)
            return column;
        var wide = Widened(column, rows.Select(r => r[place]));
        if (Known == null || From[place] is not (>= 0 and var from) || !Differs(wide, column))
            return wide;
        var there = new HashSet<object>(Known.Rows.Select(r => r[from]).OfType<object>());
        return Widened(column, rows.Select(r => r[place]).Where(v => v != null && !there.Contains(v)));
    }

    /// <summary>A column with room for its values: longer texts and greater numbers than its type takes give it a wider one.</summary>
    static DatabaseColumn Widened(DatabaseColumn column, IEnumerable<object?> values)
    {
        if (column.Kind.Length == 0)
            return column;
        switch (column.Type)
        {
            case DatabaseType.Text when column.Length > 0 && column.Kind.Contains("CHAR", StringComparison.Ordinal):
                var longest = values.Max(v => (v as string)?.Length) ?? 0;
                return longest <= column.Length ? column : column with { Length = Array.Find([50, 100, 250, 1000, 4000, 16000], n => n >= longest) is > 0 and var length ? length : longest };
            case DatabaseType.Whole:
                var greatest = values.OfType<decimal>().Select(v => v < 0 ? -v - 1 : v).DefaultIfEmpty().Max();
                (string Kind, decimal Most)[] kinds = [("TINYINT", sbyte.MaxValue), ("SMALLINT", short.MaxValue), ("INTEGER", int.MaxValue), ("BIGINT", long.MaxValue)];
                return Array.Find(kinds, k => k.Kind == column.Kind) is { Kind: not null, Most: var most } && greatest > most ? column with { Kind = Array.Find(kinds, k => k.Most >= greatest).Kind ?? "BIGINT" } : column;
            case DatabaseType.Decimal when column.Length > 0:
                var before = values.OfType<decimal>().Select(v => decimal.Truncate(Math.Abs(v))).DefaultIfEmpty().Max() is > 0 and var whole ? whole.ToString(CultureInfo.InvariantCulture).Length : 0;
                return before > column.Length - column.Digits ? column with { Length = before + column.Digits } : column;
            default:
                return column;
        }
    }

    /// <summary>The rows against those of the file, by the values of the columns both have.</summary>
    List<(int From, object?[] Values)>? Compared(DatabaseTable known, List<object?[]> rows)
    {
        var both = Enumerable.Range(0, Columns.Count).Where(c => From[c] >= 0 && Columns[c].Formula == null && Columns[c].Type == known.Fields[From[c]].Type).Select(c => (Now: c, File: From[c])).ToList();
        var places = new Dictionary<object?[], Queue<int>>(new Alike());
        for (var r = 0; r < known.Rows.Count; r++)
        {
            var key = both.ConvertAll(b => known.Rows[r][b.File]).ToArray();
            if (!places.TryGetValue(key, out var those))
                places[key] = those = new();
            those.Enqueue(r);
        }
        var made = rows.ConvertAll(r => (From: places.TryGetValue(both.ConvertAll(b => r[b.Now]).ToArray(), out var those) && those.Count > 0 ? those.Dequeue() : -1, Values: r));
        if (!IsShaped && made.Count == known.Rows.Count && made.TrueForAll(m => m.From >= 0))
            return null;
        // Where the sheet shows the rows in the order of the file, new ones stand in it where they do on the sheet; else they come last.
        var kept = made.FindAll(m => m.From >= 0);
        return kept.Zip(kept.Skip(1)).All(p => p.First.From < p.Second.From) ? made : [.. kept.OrderBy(m => m.From), .. made.Where(m => m.From < 0)];
    }

    /// <summary>
    /// Fills in what the database fills in for a new row: the number of a column it counts itself, and the default of one that must have a value.
    /// </summary>
    /// <param name="usual">The value a default means, as the database's statement writes it.</param>
    public void Fill(Func<string, DatabaseColumn, object?> usual)
    {
        if (Rows == null)
            return;
        for (var c = 0; c < Columns.Count; c++)
        {
            var column = Columns[c];
            if (column.IsCounted)
                Next = Math.Max(Next, Rows.Select(r => r.Values[c]).OfType<decimal>().Where(v => v < long.MaxValue).Select(v => (long)v + 1).DefaultIfEmpty(long.MinValue).Max());
            else if (column.Default == null || !column.IsRequired && !column.IsKey)
                continue;
            foreach (var (from, values) in Rows)
            {
                if (from < 0 && values[c] == null)
                    values[c] = column.IsCounted ? Next++ is var number ? (decimal)number : null : usual(column.Default!, column);
            }
        }
    }

    /// <summary>Whether two rows have the same values.</summary>
    sealed class Alike : IEqualityComparer<object?[]>
    {
        public bool Equals(object?[]? one, object?[]? other) => one!.Length == other!.Length && one.Zip(other).All(p => DatabaseSheets.Same(p.First, p.Second));

        public int GetHashCode(object?[] row)
        {
            var hash = new HashCode();
            foreach (var value in row)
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

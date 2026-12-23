using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>
/// Which members stand together in the rows of their tables. A tuple with members of one table that no row has together is in no set, and on the axes
/// of a query only what is there under its WHERE and its inner query is shown, again by the rows of each table alone: a filter on regions hides no
/// product (measured).
/// </summary>
sealed class Existence
{
    readonly Cube cube;

    /// <summary>For each table the rows its own filters leave; null where all are left.</summary>
    readonly bool[]?[] masks;

    /// <summary>The filters whose columns are of several tables.</summary>
    readonly SetFilter[] joint;

    /// <summary>For each kind of question what was found for all rows at once.</summary>
    readonly Dictionary<string, HashSet<int[]>> known = [];

    readonly Dictionary<string, Dictionary<int[], ulong[]>> knownJoint = [];

    public Existence(Cube cube, IEnumerable<SetFilter> filters)
    {
        this.cube = cube;
        masks = new bool[]?[cube.Dimensions.Length];
        var several = new List<SetFilter>();
        foreach (var filter in filters)
        {
            var tables = filter.Places.Select(p => cube.Columns[p].Table).Distinct().ToArray();
            if (tables.Length > 1)
            {
                several.Add(filter);
                // Each table alone has to have what the filter says about it.
                foreach (var table in tables)
                    Mask(table, filter);
            }
            else if (tables.Length == 1)
                Mask(tables[0], filter);
            else if (filter.Rows.Length == 0)
                IsNothing = true;
        }
        joint = [.. several];
    }

    /// <summary>Whether nothing is there: the filter is an empty set.</summary>
    public bool IsNothing { get; }

    void Mask(TableStore table, SetFilter filter)
    {
        var at = Enumerable.Range(0, filter.Places.Length).Where(i => cube.Columns[filter.Places[i]].Table == table).ToArray();
        var allowed = new HashSet<int[]>(filter.Rows.Select(r => Array.ConvertAll(at, i => r[i])), CodesComparer.Instance);
        var columns = Array.ConvertAll(at, i => cube.Columns[filter.Places[i]]);
        var mask = masks[table.Index] ??= All(table);
        var key = new int[at.Length];
        for (var row = 0; row < mask.Length; row++)
        {
            if (!mask[row])
                continue;
            for (var i = 0; i < key.Length; i++)
                key[i] = columns[i].Code(row);
            mask[row] = allowed.Contains(key);
        }
    }

    /// <summary>All rows of a table, with the one behind the last where keys have no partner here.</summary>
    static bool[] All(TableStore table)
    {
        var all = new bool[table.Rows + (table.HasBlankRow ? 1 : 0)];
        Array.Fill(all, true);
        return all;
    }

    /// <summary>The tuples of a set that are there.</summary>
    public TupleSet Of(TupleSet set)
    {
        if (ReferenceEquals(set.SeenBy, this) || set.Count == 0)
            return set;
        // Measures are there also where no member is (measured).
        if (IsNothing)
            return Array.TrueForAll(set.Hierarchies, h => h.IsMeasures) ? set.Seen(this) : set.Slice(0, 0);
        // The tables the tuples have members of, and where in the tuple these stand.
        var parts = set.Hierarchies.Select((h, i) => (h, i)).Where(p => !p.h.IsMeasures).GroupBy(p => p.h.Dimension.Table!).Select(g => (Table: g.Key, At: g.Select(p => p.i).ToArray())).ToArray();
        if (joint.Length == 0 && Array.TrueForAll(parts, p => p.At.Length == 1 && masks[p.Table.Index] == null))
            return set.Seen(this);
        List<int>? kept = null;
        for (var i = 0; i < set.Count; i++)
        {
            if (Has(set[i], parts))
                kept?.Add(i);
            else
                kept ??= [.. Enumerable.Range(0, i)];
        }
        return (kept == null ? set : set.Pick([.. kept])).Seen(this);
    }

    /// <summary>Whether a tuple is there.</summary>
    public bool Has(ReadOnlySpan<Member> tuple)
    {
        var at = new Dictionary<TableStore, List<int>>();
        for (var i = 0; i < tuple.Length; i++)
        {
            if (tuple[i].Hierarchy.IsMeasures)
                continue;
            var table = tuple[i].Hierarchy.Dimension.Table!;
            if (!at.TryGetValue(table, out var places))
                at[table] = places = [];
            places.Add(i);
        }
        return !IsNothing && Has(tuple, [.. at.Select(p => (p.Key, p.Value.ToArray()))]);
    }

    /// <summary>
    /// Whether the values a cell stands for are together in rows of their tables. Where they are not, nothing is in the cell, also of measures that have
    /// nothing to do with the table (measured: a plan by years is empty for [Color].&amp;[Red] and [Product].&amp;[Saw], which is blue).
    /// </summary>
    public bool Has(Context cell)
    {
        for (var i = 0; i < cell.Places.Length;)
        {
            // The columns of a table have places side by side.
            var table = cube.Columns[cell.Places[i]].Table;
            var end = i + 1;
            while (end < cell.Places.Length && cube.Columns[cell.Places[end]].Table == table)
                end++;
            if (end - i > 1 && !Rows(table, cell.Places[i..end].ToArray()).Contains(cell.Codes[i..end].ToArray()))
                return false;
            i = end;
        }
        return true;
    }

    bool Has(ReadOnlySpan<Member> tuple, (TableStore Table, int[] At)[] parts)
    {
        var said = new (int[] Places, int[] Codes)[parts.Length];
        for (var p = 0; p < parts.Length; p++)
        {
            var (table, at) = parts[p];
            if (!Codes(tuple, at, out var places, out var codes))
                return false;
            said[p] = (places, codes);
            if (places.Length == 0 || places.Length == 1 && masks[table.Index] == null && at.Length == 1)
                continue;
            if (at.Length == 1 && masks[table.Index] == null)
                continue;
            if (!Rows(table, places).Contains(codes))
                return false;
            // The branch for keys without a row says the same as that of the blanks there are, and stands for it no second time (measured).
            foreach (var i in at)
            {
                if (tuple[i].IsUnknown && at.Length > 1 && HasOwn(table, places, codes))
                    return false;
            }
        }
        foreach (var filter in joint)
        {
            ulong[]? left = null;
            var fits = true;
            foreach (var table in filter.Places.Select(p => cube.Columns[p].Table).Distinct())
            {
                var part = Array.FindIndex(parts, p => p.Table == table);
                var (places, codes) = part < 0 ? ([], []) : said[part];
                if (!Joint(filter, table, places).TryGetValue(codes, out var rows))
                {
                    fits = false;
                    break;
                }
                if (left == null)
                    left = (ulong[])rows.Clone();
                else
                {
                    for (var i = 0; i < left.Length; i++)
                        left[i] &= rows[i];
                }
            }
            if (!fits || left == null || Array.TrueForAll(left, bits => bits == 0))
                return false;
        }
        return true;
    }

    /// <summary>What some members of one table say about its columns; false where two of them want different values in one.</summary>
    static bool Codes(ReadOnlySpan<Member> tuple, int[] at, out int[] places, out int[] codes)
    {
        var said = new SortedDictionary<int, int>();
        foreach (var i in at)
        {
            if (tuple[i].Calculated != null)
                continue;
            for (var member = tuple[i]; member.Depth > 0; member = member.Parent!)
            {
                if (!said.TryAdd(member.Level.Place, member.Code) && said[member.Level.Place] != member.Code)
                {
                    (places, codes) = ([], []);
                    return false;
                }
            }
        }
        (places, codes) = ([.. said.Keys], [.. said.Values]);
        return true;
    }

    /// <summary>All combinations of values some columns have in the rows that are left.</summary>
    HashSet<int[]> Rows(TableStore table, int[] places)
    {
        var name = string.Join(',', places);
        lock (known)
        {
            if (known.TryGetValue(name, out var found))
                return found;
            found = new HashSet<int[]>(CodesComparer.Instance);
            var columns = Array.ConvertAll(places, p => cube.Columns[p]);
            var mask = masks[table.Index] ?? All(table);
            var key = new int[places.Length];
            for (var row = 0; row < mask.Length; row++)
            {
                if (!mask[row])
                    continue;
                for (var i = 0; i < key.Length; i++)
                    key[i] = columns[i].Code(row);
                if (!found.Contains(key))
                    found.Add([.. key]);
            }
            return known[name] = found;
        }
    }

    /// <summary>Whether a real row has these values, not only the one for keys without a row.</summary>
    static bool HasOwn(TableStore table, int[] places, int[] codes, Cube cube)
    {
        for (var row = 0; row < table.Rows; row++)
        {
            var fits = true;
            for (var i = 0; fits && i < places.Length; i++)
                fits = cube.Columns[places[i]].Codes[row] == codes[i];
            if (fits)
                return true;
        }
        return false;
    }

    bool HasOwn(TableStore table, int[] places, int[] codes) => HasOwn(table, places, codes, cube);

    /// <summary>For all combinations of values some columns of a table have: with which rows of a filter over several tables they stand in a row of this one.</summary>
    Dictionary<int[], ulong[]> Joint(SetFilter filter, TableStore table, int[] places)
    {
        var name = $"{Array.IndexOf(joint, filter)}:{table.Index}:{string.Join(',', places)}";
        lock (known)
        {
            if (knownJoint.TryGetValue(name, out var found))
                return found;
            found = new Dictionary<int[], ulong[]>(CodesComparer.Instance);
            var own = Enumerable.Range(0, filter.Places.Length).Where(i => cube.Columns[filter.Places[i]].Table == table).ToArray();
            var rowsOf = new Dictionary<int[], List<int>>(CodesComparer.Instance);
            for (var r = 0; r < filter.Rows.Length; r++)
            {
                var part = Array.ConvertAll(own, i => filter.Rows[r][i]);
                if (!rowsOf.TryGetValue(part, out var list))
                    rowsOf[part] = list = [];
                list.Add(r);
            }
            var (columns, filtered) = (Array.ConvertAll(places, p => cube.Columns[p]), Array.ConvertAll(own, i => cube.Columns[filter.Places[i]]));
            var mask = masks[table.Index] ?? All(table);
            for (var row = 0; row < mask.Length; row++)
            {
                if (!mask[row] || !rowsOf.TryGetValue(Array.ConvertAll(filtered, c => c.Code(row)), out var with))
                    continue;
                var key = Array.ConvertAll(columns, c => c.Code(row));
                if (!found.TryGetValue(key, out var bits))
                    found[key] = bits = new ulong[(filter.Rows.Length + 63) / 64];
                foreach (var r in with)
                    bits[r >> 6] |= 1UL << (r & 63);
            }
            return knownJoint[name] = found;
        }
    }
}

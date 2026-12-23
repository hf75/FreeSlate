using System.Runtime.CompilerServices;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>Where a filter of several members comes from.</summary>
enum FilterKind
{
    /// <summary>The query in FROM (…): it is what there is to see, and no current member.</summary>
    Query,

    /// <summary>WHERE, and the arguments of a cube function.</summary>
    Slicer,

    /// <summary>A member that stands for several: Aggregate({…}).</summary>
    Members,
}

/// <summary>Several members or tuples as a filter: the values of columns that stand together in one of its rows.</summary>
sealed class SetFilter
{
    readonly Cube cube;
    readonly Dictionary<string, SetFilter?> without = [];
    DaxFilter? filter;

    /// <summary>The columns, by their places in the cube, in rising order.</summary>
    public readonly int[] Places;

    /// <summary>For each row the code in each of the columns; no row twice.</summary>
    public readonly int[][] Rows;

    public readonly FilterKind Kind;

    SetFilter(Cube cube, int[] places, int[][] rows, FilterKind kind) => (this.cube, Places, Rows, Kind) = (cube, places, rows, kind);

    /// <summary>
    /// What the tuples of a set filter. Members of a higher level stand for all below them on the lowest level the set has members of; a set in which
    /// one stands for everything filters nothing.
    /// </summary>
    public static SetFilter? Of(Cube cube, TupleSet set, FilterKind kind, int limit)
    {
        var width = set.Width;
        var depths = new int[width];
        for (var i = 0; i < set.Count; i++)
        {
            var tuple = set[i];
            for (var h = 0; h < width; h++)
            {
                if (tuple[h].Calculated != null)
                    throw new MdxException($"The member {tuple[h].UniqueName} is calculated: a filter cannot have it.");
                depths[h] = Math.Max(depths[h], tuple[h].Depth);
            }
        }
        var places = new SortedSet<int>();
        for (var h = 0; h < width; h++)
        {
            for (var depth = 1; depth <= depths[h] && !set.Hierarchies[h].IsMeasures; depth++)
                places.Add(set.Hierarchies[h].Levels[depth].Place);
        }
        int[] all = [.. places];
        if (all.Length == 0 && set.Count > 0)
            return null;
        var seen = new HashSet<int[]>(CodesComparer.Instance);
        var row = new int[all.Length];
        for (var i = 0; i < set.Count; i++)
        {
            var tuple = set[i].ToArray();
            Array.Fill(row, -1);
            // A tuple of nothing but (All) lets everything through.
            if (Array.TrueForAll(tuple, m => m.IsAll || m.Hierarchy.IsMeasures))
                return null;
            Expand(tuple, 0, row);
        }
        return new SetFilter(cube, all, [.. seen], kind);

        void Expand(Member[] tuple, int at, int[] codes)
        {
            if (at == tuple.Length)
            {
                if (seen.Count >= limit)
                    throw new MdxException($"The filter has more than {limit} rows.");
                seen.Add([.. codes]);
                return;
            }
            var member = tuple[at];
            if (member.Hierarchy.IsMeasures)
            {
                Expand(tuple, at + 1, codes);
                return;
            }
            foreach (var leaf in member.Depth == depths[at] ? [member] : member.Below(depths[at]).ToArray())
            {
                var next = (int[])codes.Clone();
                var fits = true;
                for (var above = leaf; above.Depth > 0 && fits; above = above.Parent!)
                {
                    ref var code = ref next[Array.BinarySearch(all, above.Level.Place)];
                    fits = code < 0 || code == above.Code;
                    code = above.Code;
                }
                if (fits)
                    Expand(tuple, at + 1, next);
            }
        }
    }

    /// <summary>A column's single value as a filter.</summary>
    public static SetFilter Of(Cube cube, int place, int code) => new(cube, [place], [[code]], FilterKind.Members);

    /// <summary>The filter that is left when some columns got values of their own; null where nothing is left.</summary>
    public SetFilter? Without(ReadOnlySpan<int> places)
    {
        List<int>? kept = null;
        for (var i = 0; i < Places.Length; i++)
        {
            if (places.Contains(Places[i]))
                kept ??= [.. Enumerable.Range(0, i)];
            else
                kept?.Add(i);
        }
        if (kept == null)
            return this;
        if (kept.Count == 0)
            return null;
        // Kept, so that cells under the same filter find each other.
        var key = string.Join(',', kept);
        lock (without)
        {
            if (!without.TryGetValue(key, out var left))
            {
                var rows = new HashSet<int[]>(CodesComparer.Instance);
                foreach (var row in Rows)
                    rows.Add([.. kept.Select(i => row[i])]);
                without[key] = left = new SetFilter(cube, [.. kept.Select(i => Places[i])], [.. rows], Kind);
            }
            return left;
        }
    }

    /// <summary>The one code all rows have in a column; -1 where there are several, or none.</summary>
    public int Single(int place)
    {
        var at = Array.BinarySearch(Places, place);
        if (at < 0 || Rows.Length == 0)
            return -1;
        var code = Rows[0][at];
        return Array.TrueForAll(Rows, r => r[at] == code) ? code : -1;
    }

    /// <summary>The same for the formulas of the model.</summary>
    public DaxFilter Filter => filter ??= DaxFilter.Of(Places.Select(p => cube.Columns[p].Model!), Rows.Select(r => (IReadOnlyList<ModelValue>)[.. r.Select((code, i) => cube.Columns[Places[i]].Values[code])]));
}

/// <summary>Compares lists of codes by what is in them.</summary>
sealed class CodesComparer : IEqualityComparer<int[]>
{
    public static readonly CodesComparer Instance = new();

    public bool Equals(int[]? a, int[]? b) => a.AsSpan().SequenceEqual(b);

    public int GetHashCode(int[] codes)
    {
        var hash = 17;
        foreach (var code in codes)
            hash = unchecked(hash * 486187739 + code);
        return hash;
    }
}

/// <summary>
/// What a cell of a cube stands for: a measure, and for columns of the model the value they are fixed to. Members of different hierarchies meet in the
/// columns they share: [Dates].[Year].&amp;[2023] and [Dates].[Calendar].[Year].&amp;[2023] say the same, and a member tells the current one of every hierarchy
/// with its columns (all measured, tests/corpus/xlsx/questions/cube/06).
/// </summary>
sealed class Context : IEquatable<Context>
{
    /// <summary>The code of a column in which two members of one tuple want different values: no row has both.</summary>
    const int Nothing = -2;

    public readonly Cube Cube;

    /// <summary>The columns with a value, by their places in rising order, and the codes of the values.</summary>
    readonly int[] places, codes;

    public readonly SetFilter[] Filters;

    /// <summary>The measure; null where none was named.</summary>
    public readonly Member? Measure;

    /// <summary>Members a query calculates that stand here for their hierarchies.</summary>
    public readonly Member[] Calculated;

    readonly int hash;

    Context(Cube cube, int[] places, int[] codes, SetFilter[] filters, Member? measure, Member[] calculated)
    {
        (Cube, this.places, this.codes, Filters, Measure, Calculated) = (cube, places, codes, filters, measure, calculated);
        var hash = measure == null ? 0 : RuntimeHelpers.GetHashCode(measure);
        for (var i = 0; i < places.Length; i++)
            hash = unchecked((hash * 31 + places[i]) * 486187739 + codes[i]);
        foreach (var filter in filters)
            hash = unchecked(hash * 31 + RuntimeHelpers.GetHashCode(filter));
        foreach (var member in calculated)
            hash = unchecked(hash * 31 + RuntimeHelpers.GetHashCode(member));
        this.hash = hash;
    }

    public Context(Cube cube) : this(cube, [], [], [], null, [])
    {
    }

    public bool Equals(Context? other) => other != null && hash == other.hash && ReferenceEquals(Measure, other.Measure) && places.AsSpan().SequenceEqual(other.places)
        && codes.AsSpan().SequenceEqual(other.codes) && Filters.AsSpan().SequenceEqual(other.Filters) && Calculated.AsSpan().SequenceEqual(other.Calculated);

    public override bool Equals(object? other) => other is Context context && Equals(context);
    public override int GetHashCode() => hash;

    public ReadOnlySpan<int> Places => places;
    public ReadOnlySpan<int> Codes => codes;

    /// <summary>Whether two members that no row has together were asked for, or WHERE is an empty set.</summary>
    public bool IsNothing => Array.IndexOf(codes, Nothing) >= 0 || Array.Exists(Filters, f => f.Rows.Length == 0);

    /// <summary>The code a column is fixed to; -1 where it is not.</summary>
    public int Code(int place) => Array.BinarySearch(places, place) is >= 0 and var at ? codes[at] : -1;

    /// <summary>The same for a measure alone, without members a query calculates.</summary>
    public Context Plain(Member measure) => new(Cube, places, codes, Filters, measure, []);

    /// <summary>The same without a measure and without members a query calculates: what the columns say.</summary>
    public Context Bare => Measure == null && Calculated.Length == 0 ? this : new(Cube, places, codes, Filters, null, []);

    /// <summary>The same without one of the members a query calculates.</summary>
    public Context Without(Member calculated) => new(Cube, places, codes, Filters, Measure, [.. Calculated.Where(m => m != calculated)]);

    public Context With(SetFilter? filter) => filter == null ? this : new(Cube, places, codes, [.. Filters, filter], Measure, Calculated);

    public Context WithoutFilters(FilterKind kind) => Array.Exists(Filters, f => f.Kind == kind) ? new(Cube, places, codes, [.. Filters.Where(f => f.Kind != kind)], Measure, Calculated) : this;

    /// <summary>
    /// Goes to the members of a tuple, as a formula does: each fixes the columns of its level and those above, and frees those of the levels below it;
    /// what was said about these columns before counts no more, not even the filter of WHERE or of an inner query (measured).
    /// </summary>
    public Context To(params ReadOnlySpan<Member> tuple)
    {
        var measure = Measure;
        List<Member>? calculated = null;
        // The columns the tuple says something about, with -1 for those it frees.
        var said = new SortedDictionary<int, int>();
        foreach (var member in tuple)
        {
            var hierarchy = member.Hierarchy;
            if (hierarchy.IsMeasures)
            {
                measure = member;
                continue;
            }
            foreach (var other in Calculated)
            {
                if (other.Hierarchy == hierarchy)
                    (calculated ??= [.. Calculated]).Remove(other);
            }
            if (member.Calculated != null)
                (calculated ??= [.. Calculated]).Add(member);
            for (var depth = 1; depth < hierarchy.Levels.Length; depth++)
            {
                var place = hierarchy.Levels[depth].Place;
                var code = member.Calculated == null && depth <= member.Depth ? member.Above(depth)!.Code : -1;
                if (!said.TryGetValue(place, out var before) || before == -1)
                    said[place] = code;
                else if (code != -1 && before != code)
                    said[place] = Nothing;
            }
        }
        if (said.Count == 0 && calculated == null)
            return ReferenceEquals(measure, Measure) ? this : new(Cube, places, codes, Filters, measure, Calculated);
        var merged = new List<(int Place, int Code)>(places.Length + said.Count);
        for (var i = 0; i < places.Length; i++)
        {
            if (!said.ContainsKey(places[i]))
                merged.Add((places[i], codes[i]));
        }
        foreach (var (place, code) in said)
        {
            if (code != -1)
                merged.Add((place, code));
        }
        merged.Sort();
        var filters = Filters;
        if (filters.Length > 0)
        {
            int[] touched = [.. said.Keys];
            var left = Array.ConvertAll(filters, f => f.Without(touched));
            if (!left.AsSpan().SequenceEqual(filters))
                filters = [.. left.OfType<SetFilter>()];
        }
        return new(Cube, [.. merged.Select(m => m.Place)], [.. merged.Select(m => m.Code)], filters, measure, calculated == null ? Calculated : [.. calculated]);
    }

    /// <summary>
    /// The cell where the members of the axes of a query meet: what they say holds together with what WHERE and an inner query say, and (All) says
    /// nothing.
    /// </summary>
    public Context Meet(params ReadOnlySpan<Member> tuple)
    {
        var measure = Measure;
        var calculated = Calculated;
        List<(int Place, int Code)>? merged = null;
        foreach (var member in tuple)
        {
            if (member.Hierarchy.IsMeasures)
            {
                measure = member;
                continue;
            }
            if (member.Calculated != null)
            {
                calculated = [.. calculated, member];
                continue;
            }
            for (var at = member; at.Depth > 0; at = at.Parent!)
            {
                if (merged == null)
                {
                    merged = new(places.Length + at.Depth);
                    for (var i = 0; i < places.Length; i++)
                        merged.Add((places[i], codes[i]));
                }
                var place = at.Level.Place;
                var known = merged.FindIndex(m => m.Place == place);
                if (known < 0)
                    merged.Add((place, at.Code));
                else if (merged[known].Code != at.Code)
                    merged[known] = (place, Nothing);
            }
        }
        if (merged == null)
            return ReferenceEquals(measure, Measure) && calculated == Calculated ? this : new(Cube, places, codes, Filters, measure, calculated);
        merged.Sort();
        return new(Cube, [.. merged.Select(m => m.Place)], [.. merged.Select(m => m.Code)], Filters, measure, calculated);
    }

    /// <summary>
    /// The current member of a hierarchy, by the values its columns are fixed to, as far down as one level after the other is: with [Year].&amp;[2022] and
    /// [Quarter].&amp;[Q1] that of [Calendar] is the quarter, with [Quarter].&amp;[Q1] alone it is (All) (measured). Null where nothing is there.
    /// </summary>
    /// <exception cref="MdxException">WHERE has several members of it.</exception>
    public Member? Current(Hierarchy hierarchy)
    {
        if (hierarchy.IsMeasures)
            return Measure ?? Cube.NoMeasure;
        foreach (var member in Calculated)
        {
            if (member.Hierarchy == hierarchy)
                return member;
        }
        var codes = new List<int>();
        for (var depth = 1; depth < hierarchy.Levels.Length; depth++)
        {
            var place = hierarchy.Levels[depth].Place;
            var code = Code(place);
            if (code == Nothing)
                return null;
            if (code < 0)
            {
                foreach (var filter in Filters)
                {
                    if (filter.Kind != FilterKind.Slicer || Array.BinarySearch(filter.Places, place) < 0)
                        continue;
                    code = filter.Single(place);
                    if (code < 0)
                        throw new MdxException($"The filter has several members of {hierarchy.UniqueName}, and so there is no current one.");
                }
                if (code < 0)
                    break;
            }
            if (hierarchy.Levels.Length == 2)
                return hierarchy.OfCode(code);
            codes.Add(code);
        }
        return Down(hierarchy.All, 0);

        // Blanks and keys without a row have a branch each: the one that goes on is meant.
        Member? Down(Member from, int depth)
        {
            if (depth == codes.Count)
                return from;
            foreach (var child in from.Children)
            {
                if (child.Code == codes[depth] && Down(child, depth + 1) is { } found)
                    return found;
            }
            return null;
        }
    }
}

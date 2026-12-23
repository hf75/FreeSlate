namespace FreeSlate.Xlsx.Model.Mdx;

// The values of cells: measures are asked of the model, many cells in one go; members of the query are calculated from other cells.
sealed partial class Evaluator
{
    /// <summary>What is known of cells already.</summary>
    readonly Dictionary<Context, Result> known = [];

    /// <summary>How often something was found to need itself, and how much of that is followed: a set of members that all need each other has no end.</summary>
    int circles;

    const int MostCircles = 10_000;

    static readonly MdxException inCircle = new("The calculation needs its own result.");

    /// <summary>The values of cells, each for the formula that asks for it.</summary>
    Result[] Cells(Place[] at)
    {
        var results = new Result[at.Length];
        // Every cell once, by those that ask for it.
        var open = new Dictionary<Context, List<int>>();
        for (var i = 0; i < at.Length; i++)
        {
            var cell = at[i].Cell;
            if (known.TryGetValue(cell, out var result))
                results[i] = result;
            else if (cell.IsNothing || !free.Has(cell))
                results[i] = Result.Blank;
            else if (open.TryGetValue(cell, out var others))
                others.Add(i);
            else
                open[cell] = [i];
        }
        if (open.Count == 0)
            return results;
        var plain = new List<Context>();
        var made = new Dictionary<Member, List<Context>>(ReferenceEqualityComparer.Instance);
        foreach (var cell in open.Keys)
        {
            if (Definition(cell) is not { } definition)
                plain.Add(cell);
            else if (made.TryGetValue(definition, out var cells))
                cells.Add(cell);
            else
                made[definition] = [cell];
        }
        if (plain.Count > 0)
            Ask(plain);
        foreach (var (definition, cells) in made)
        {
            var places = new List<Place>();
            var asked = new List<Context>();
            foreach (var cell in cells)
            {
                // The first that asks speaks for all: where nothing goes in a circle it makes no difference.
                var caller = at[open[cell][0]].Caller;
                if (Circle(definition, cell, caller) is { } circle)
                {
                    foreach (var i in open[cell])
                        results[i] = circle;
                    continue;
                }
                places.Add(new Place(cell, null, new Caller(definition, cell, caller)));
                asked.Add(cell);
            }
            if (places.Count == 0)
                continue;
            var before = circles;
            var values = Formula(definition, [.. places]);
            for (var c = 0; c < places.Count; c++)
            {
                // What came out while something needed itself holds only for whoever asked.
                if (circles == before)
                    known[asked[c]] = values[c];
                foreach (var i in open[asked[c]])
                    results[i] = values[c];
            }
        }
        foreach (var cell in plain)
        {
            foreach (var i in open[cell])
                results[i] = known[cell];
        }
        return results;
    }

    /// <summary>
    /// The value of a formula that needs itself: nothing where it names its own cell, as [Color].&amp;[Red] does in the formula of a measure (measured);
    /// an error where the way back is longer. Null where there is no circle.
    /// </summary>
    Result? Circle(Member definition, Context cell, Caller? caller)
    {
        if (caller != null && caller.Definition == definition && caller.Cell.Equals(cell))
        {
            circles++;
            return Result.Blank;
        }
        for (var at = caller; at != null; at = at.Outer)
        {
            if (at.Definition != definition || !at.Cell.Equals(cell) && circles < MostCircles)
                continue;
            circles++;
            return Result.Of(inCircle);
        }
        return null;
    }

    /// <summary>
    /// The member whose formula gives the value of a cell; null where the model gives it. Where several meet the one with the highest SOLVE_ORDER has the
    /// last word, of equal ones a measure, then that of the hierarchy earlier in the model (measured).
    /// </summary>
    static Member? Definition(Context cell)
    {
        var found = cell.Measure?.Calculated != null ? cell.Measure : null;
        foreach (var member in cell.Calculated)
        {
            if (found == null || Order(member) > Order(found) || Order(member) == Order(found) && member.Hierarchy.Index < found.Hierarchy.Index)
                found = member;
        }
        return found;

        static double Order(Member member) => member.Calculated!.Order ?? 0;
    }

    /// <summary>The value of a member of the query in some cells.</summary>
    Result[] Formula(Member definition, Place[] at)
    {
        // In a formula sets have all their members, whatever the query shows.
        var before = (shown, allowSets);
        (shown, allowSets) = (null, false);
        try
        {
            var values = Values(definition.Calculated!.Formula, at);
            var results = new Result[at.Length];
            for (var i = 0; i < results.Length; i++)
                results[i] = values[i];
            return results;
        }
        finally
        {
            (shown, allowSets) = before;
        }
    }

    // ------------------------------------------------------------------------------------------------- the model

    /// <summary>Asks the model for the values of measures in cells and keeps them.</summary>
    void Ask(List<Context> cells)
    {
        // Cells under the same filters go together, with all of their columns.
        foreach (var group in cells.GroupBy(c => c.Filters, Filtered.Instance))
        {
            var filters = Array.ConvertAll(group.Key, f => f.Filter);
            var places = new SortedSet<int>();
            var coordinates = new Dictionary<int[], int>(CodesComparer.Instance);
            var measures = new Dictionary<Member, List<Context>>(ReferenceEqualityComparer.Instance);
            foreach (var cell in group)
            {
                foreach (var place in cell.Places)
                    places.Add(place);
                var measure = cell.Measure ?? cube.NoMeasure;
                if (!measures.TryGetValue(measure, out var with))
                    measures[measure] = with = [];
                with.Add(cell);
            }
            int[] columns = [.. places];
            foreach (var cell in group)
                coordinates.TryAdd(Coordinate(cell, columns), coordinates.Count);
            // All measures at once where most of the cells are wanted anyway, else each for its own cells.
            if ((long)coordinates.Count * measures.Count <= 2L * group.Count())
                Ask(columns, filters, [.. measures.Keys], [.. group], coordinates);
            else
            {
                foreach (var (measure, with) in measures)
                {
                    var own = new Dictionary<int[], int>(CodesComparer.Instance);
                    foreach (var cell in with)
                        own.TryAdd(Coordinate(cell, columns), own.Count);
                    Ask(columns, filters, [measure], with, own);
                }
            }
        }
    }

    static int[] Coordinate(Context cell, int[] columns) => Array.ConvertAll(columns, cell.Code);

    void Ask(int[] columns, DaxFilter[] filters, Member[] measures, List<Context> cells, Dictionary<int[], int> coordinates)
    {
        var stores = Array.ConvertAll(columns, c => cube.Columns[c]);
        var rows = new IReadOnlyList<ModelValue?>[coordinates.Count];
        foreach (var (codes, row) in coordinates)
        {
            var values = new ModelValue?[codes.Length];
            for (var i = 0; i < codes.Length; i++)
            {
                if (codes[i] >= 0)
                    values[i] = stores[i].Values[codes[i]];
            }
            rows[row] = values;
        }
        DaxTable table;
        try
        {
            table = cube.Store.Model.Cells(stores.Select(s => s.Model!), rows, measures.Select(m => m.Measure!.Formula), filters, options);
        }
        catch (DaxException e) when (e.Error != DaxError.Limit)
        {
            foreach (var cell in cells)
                known[cell] = Result.Of(new MdxException(e.Message, -1, e));
            return;
        }
        catch (DaxException e)
        {
            throw new MdxException(e.Message, -1, e) { IsLimit = true };
        }
        foreach (var cell in cells)
        {
            var (row, column) = (coordinates[Coordinate(cell, columns)], Array.IndexOf(measures, cell.Measure ?? cube.NoMeasure));
            known[cell] = table.Error(row, column) is { } error ? Result.Of(new MdxException(error.Message, -1, error)) : Result.Of(table[row, column]);
        }
    }

    sealed class Filtered : IEqualityComparer<SetFilter[]>
    {
        public static readonly Filtered Instance = new();
        public bool Equals(SetFilter[]? a, SetFilter[]? b) => a.AsSpan().SequenceEqual(b);
        public int GetHashCode(SetFilter[] filters) => filters.Aggregate(17, (hash, f) => unchecked(hash * 31 + System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(f)));
    }
}

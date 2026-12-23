using System.Numerics;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Where blanks stand in an order: where their value has them, or first or last whichever way it goes.</summary>
enum BlankPlace : byte
{
    Usual,
    First,
    Last,
}

/// <summary>A key by which a window function sorts.</summary>
/// <param name="Column">The column of the table it is; below zero for a formula.</param>
sealed record OrderKey(int Column, ScalarNode? Value, bool Descending, BlankPlace Blanks);

/// <summary>A column by which a window function finds the row at hand in its table, or a table of the model taken whole.</summary>
/// <param name="Column">Its place in the table; below zero for a column of one its rows belong to, and for a table taken whole.</param>
/// <param name="Source">Its column in the model; null for one a formula has added, and for a table taken whole.</param>
/// <param name="Whole">The table that is taken whole; null for a column.</param>
/// <param name="Part">Which of the tables taken whole it belongs to, or is.</param>
/// <param name="Place">The place of the rows at hand that have it; below zero where none do: then all counts that the filters leave to see.</param>
/// <param name="Own">Its place in those rows.</param>
sealed record RowMatch(int Column, ColumnStore? Source, TableStore? Whole, int Part, int Place, int Own);

/// <summary>The rows of a table as a window function has put them: part after part, and in each in their order.</summary>
sealed class Arranged(TableValue rows, int[] order, int[] partOf, int[] starts, int[] first, int[] step, FilterContext? under)
{
    public readonly TableValue Rows = rows;

    /// <summary>Which row stands at each place.</summary>
    public readonly int[] Order = order;

    /// <summary>For each row the part it is in.</summary>
    public readonly int[] PartOf = partOf;

    /// <summary>The places at which the parts start, and at last where they end.</summary>
    public readonly int[] Starts = starts;

    /// <summary>For each place the first of those that are the same in all keys.</summary>
    public readonly int[] First = first;

    /// <summary>For each place how many different ones of its part there are up to it.</summary>
    public readonly int[] Step = step;

    /// <summary>The filters the order was worked out under, as far as it depends on them.</summary>
    public readonly FilterContext? Under = under;

    /// <summary>The rows by what the row at hand is found by; made when somebody asks.</summary>
    public RowFinder? Finder;

    public int PartAt(int place) => PartOf[Order[place]];

    /// <summary>The rows at some places.</summary>
    public TableValue Take(IEnumerable<int> places) => Rows.Take([.. places.Select(p => Order[p])]);
}

/// <summary>Finds rows of an arranged table by the values of the row at hand.</summary>
sealed class RowFinder
{
    readonly RowMatch[] matches;
    readonly TupleIndex index;
    readonly int[] starts, places;
    readonly int[][] codes;
    readonly int[] widths;

    /// <summary>For columns that formulas added the number of each value.</summary>
    readonly Dictionary<ModelValue, int>?[] known;

    public RowFinder(RowMatch[] matches, Arranged all, Run run)
    {
        this.matches = matches;
        var rows = all.Rows;
        (codes, widths, known) = (new int[matches.Length][], new int[matches.Length], new Dictionary<ModelValue, int>?[matches.Length]);
        for (var m = 0; m < matches.Length; m++)
        {
            var match = matches[m];
            if (match.Whole is { } whole)
            {
                (codes[m], widths[m]) = (rows.Parts[match.Part].Identities(), whole.Rows + 1);
                continue;
            }
            var vector = Summary.Vector(rows, match.Column, match.Source, match.Part);
            var own = codes[m] = new int[rows.Count];
            if (match.Source is { } source)
            {
                for (var row = 0; row < own.Length; row++)
                    own[row] = Transition.Code(vector, source, row);
                widths[m] = source.Values.Length;
                continue;
            }
            var numbers = known[m] = new Dictionary<ModelValue, int>(run.Collation);
            for (var row = 0; row < own.Length; row++)
            {
                var value = vector[row];
                if (!numbers.TryGetValue(value, out own[row]))
                    numbers[value] = own[row] = numbers.Count;
            }
            widths[m] = numbers.Count;
        }
        index = new TupleIndex(codes, widths, rows.Count);
        // For each different row of codes the places, in order.
        var idAt = Array.ConvertAll(all.Order, row => index.Ids[row]);
        (starts, places) = Tuples.Sorted(idAt, index.Count);
    }

    /// <summary>The places of the rows at hand, in order.</summary>
    public int[] Find(Arranged all, Frame frame, FilterContext filters)
    {
        if (all.Order.Length == 0)
            return [];
        var (id, atHand) = (0, 0);
        for (; atHand < matches.Length && matches[atHand].Place >= 0; atHand++)
            id = index.Next(atHand, id, AtHand(atHand, frame));
        if (id < 0)
            return [];
        var ids = new List<int> { id };
        for (var from = atHand; from < matches.Length;)
        {
            var (to, seen, size) = Seen(from, filters);
            if ((long)ids.Count * size > 4L * all.Order.Length + 64)
                return Among(all, frame, filters, atHand);
            var next = new List<int>();
            foreach (var before in ids)
            {
                for (var i = 0; i < size; i++)
                {
                    var at = before;
                    for (var m = from; m < to; m++)
                        at = index.Next(m, at, seen[m - from][i]);
                    if (at >= 0)
                        next.Add(at);
                }
            }
            (ids, from) = (next, to);
        }
        if (ids.Count == 1)
            return places[starts[ids[0]]..starts[ids[0] + 1]];
        var found = new List<int>();
        foreach (var one in ids)
            found.AddRange(places.AsSpan(starts[one]..starts[one + 1]));
        found.Sort();
        return [.. found];
    }

    /// <summary>The code a row at hand has in a column; below zero where no row of the table has its value.</summary>
    int AtHand(int m, Frame frame)
    {
        var match = matches[m];
        var (table, row) = (frame.Tables[match.Place], frame.Rows[match.Place]);
        if (match.Whole is { } whole)
            return whole.Twins is { } twins && table.Parts[match.Own][row] is var one && one < twins.Length ? twins[one] : table.Parts[match.Own][row];
        return match.Source is { } source ? Transition.Code(table.Columns[match.Own], source, row) : known[m]!.GetValueOrDefault(table.Columns[match.Own][row], -1);
    }

    /// <summary>What the filters leave to see of columns of one table, of which no row is at hand: the values that stand together in one of its rows.</summary>
    /// <returns>Up to which match, the codes of each of them, and how many rows of them there are.</returns>
    (int To, int[][] Codes, int Count) Seen(int from, FilterContext filters)
    {
        if (matches[from].Whole is { } table)
        {
            var rows = filters.Visible(table).ToArray(true);
            if (table.Twins is { } twins)
                rows = [.. rows.Select(r => r < twins.Length ? twins[r] : r).Distinct()];
            return (from + 1, [rows], rows.Length);
        }
        var (to, first) = (from + 1, matches[from].Source!.Table);
        while (to < matches.Length && matches[to].Source is { } next && ReferenceEquals(next.Table, first))
            to++;
        ColumnStore[] columns = [.. matches[from..to].Select(m => m.Source!)];
        var there = AllNode.Distinct(columns, filters.Visible(first), true);
        return (to, [.. columns.Select((c, i) => Enumerable.Range(0, there.Count).Select(row => Transition.Code(there.Columns[i], c, row)).ToArray())], there.Count);
    }

    /// <summary>The same by a look at every row, for where the filters leave more to see than the table has rows.</summary>
    int[] Among(Arranged all, Frame frame, FilterContext filters, int atHand)
    {
        var own = Enumerable.Range(0, atHand).Select(m => AtHand(m, frame)).ToArray();
        var sets = new List<(int From, int To, TupleIndex Index)>();
        for (var from = atHand; from < matches.Length;)
        {
            var (to, seen, size) = Seen(from, filters);
            sets.Add((from, to, new TupleIndex(seen, widths[from..to], size)));
            from = to;
        }
        var found = new List<int>();
        for (var place = 0; place < all.Order.Length; place++)
        {
            var row = all.Order[place];
            var fits = true;
            for (var m = 0; m < atHand && fits; m++)
                fits = codes[m][row] == own[m];
            for (var s = 0; s < sets.Count && fits; s++)
            {
                var (from, to, set) = sets[s];
                var at = set.Count == 0 ? -1 : 0;
                for (var m = from; m < to; m++)
                    at = set.Next(m - from, at, codes[m][row]);
                fits = at >= 0;
            }
            if (fits)
                found.Add(place);
        }
        return [.. found];
    }
}

/// <summary>
/// The table of a window function with what puts it in order: PARTITIONBY splits it into parts, ORDERBY sorts each, and further columns are added
/// where these leave rows that are not told apart. The row at hand is found in it by the columns that rows further out have too, and by what the
/// filters leave to see of the others. All this is written from the documentation; the engine in Excel does not know these functions.
/// </summary>
sealed class Arrangement : Node
{
    readonly TableNode table;
    readonly int place;
    readonly (int Column, ColumnStore? Source, int Part)[] parts;
    readonly OrderKey[] keys;
    readonly RowMatch[] matches;
    readonly Uniqueness uniqueness;
    readonly Transition? outside;

    /// <summary>For each row the part it is in besides, where the table is known beforehand: that of a visual.</summary>
    readonly int[]? split;

    /// <summary>Whether an order that was worked out can serve again, and whether it depends on the filters.</summary>
    readonly bool isKept, isFiltered;

    /// <summary>What is done about rows that the keys do not tell apart.</summary>
    public enum Uniqueness : byte
    {
        /// <summary>They have the same place: RANK.</summary>
        None,

        /// <summary>Further columns tell them apart, as far as they do.</summary>
        Sought,

        /// <summary>Where no further columns tell them apart it is an error.</summary>
        Needed,
    }

    public Schema Schema => table.Schema;

    /// <param name="matches">Those with rows at hand first, and of the others those of one table together.</param>
    /// <param name="outside">What the rows at hand further out become for the measures among the keys.</param>
    /// <param name="isDirect">Whether the keys read those rows, or variables, themselves.</param>
    public Arrangement(TableNode table, int place, (int Column, ColumnStore? Source, int Part)[] parts, OrderKey[] keys, RowMatch[] matches, Uniqueness uniqueness, Transition? outside, bool isDirect,
        int[]? split = null)
    {
        (this.table, this.place, this.parts, this.keys, this.matches, this.uniqueness, this.outside, this.split) = (table, place, parts, keys, matches, uniqueness, outside, split);
        var ordering = new Keys(keys);
        Uses(Order = new Ordered(ordering, place, table));
        foreach (var match in matches)
        {
            if (match.Place >= 0)
                Rows |= Bit(match.Place);
            else
                See(new Sight(Bit((match.Whole ?? match.Source!.Table).Index), ColumnSet.None));
        }
        Follows |= parts.Any(p => p.Column < 0);
        SeesFilters = matches.Any(m => m.Place < 0);
        isFiltered = ordering.UsesFilters;
        // A measure sees the row of the table in the place of what was filtered of its columns: for every cell of a visual the order is the same.
        isKept = !isDirect && !ordering.Changes && !ordering.Selects && ordering.Variables == 0
            && (!isFiltered || Array.TrueForAll(keys, k => k.Value == null || !k.Value.UsesFilters || k.Value is MeasureNode) || outside == null);
    }

    /// <summary>What the table and its order depend on, whichever row is looked for in it.</summary>
    public readonly Node Order;

    /// <summary>Whether some columns have no row at hand: then the filters say which rows are meant.</summary>
    public readonly bool SeesFilters;

    sealed class Ordered : Node
    {
        public Ordered(Keys keys, int place, TableNode table)
        {
            Uses(keys);
            this.WithoutRow(place, table);
            Uses(table);
        }
    }

    /// <summary>What the keys together depend on.</summary>
    sealed class Keys : Node
    {
        public Keys(OrderKey[] keys)
        {
            foreach (var key in keys)
                Uses(key.Value);
        }
    }

    /// <summary>How many orders are kept of one call, and for how many rows.</summary>
    const int Most = 16, MostRows = 1 << 22;

    /// <summary>The table in its order.</summary>
    public Arranged Of(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        if (!isKept || frame.Run.Options.OneByOne)
            return Made(frame, filters, rows, null);
        var under = isFiltered ? Under(frame, filters) : null;
        var known = frame.Run.Orders(this);
        foreach (var one in known)
        {
            if (Same(one.Under, under) && Same(one.Rows, rows))
                return one;
        }
        var made = Made(frame, filters, rows, under);
        if (known.Count == Most || known.Sum(k => (long)k.Order.Length) + rows.Count > MostRows)
            known.Clear();
        known.Add(made);
        return made;
    }

    /// <summary>The orders for the elements of a block, one for all for which it is the same, and for each element which one is its own.</summary>
    public (Arranged[] Orders, int[] Of) All(Block block)
    {
        if (!block.Varies(Order))
            return ([Of(block.Frame, block.Filters)], new int[block.Count]);
        var some = block.Fewer(Order, null, out _, out var of) ?? block;
        if (ReferenceEquals(some, block))
            of = [.. Enumerable.Range(0, block.Count)];
        var (all, orders) = (table.All(some), new Arranged[some.Count]);
        if (Order.Selects && all.Count > 1)
        {
            // ALLSELECTED looks at the rows of one table alone.
            some.Aside(() =>
            {
                for (var i = 0; i < orders.Length; i++)
                {
                    some.MoveTo(i);
                    orders[i] = Of(some.Frame, some.FiltersAt(i));
                }
            });
            return (orders, of);
        }
        some.Fits(all.Of.Sum(table => (long)all.RowsOf(table)));
        foreach (var (from, to, elements, rows) in all.Pieces())
        {
            var part = some.Over(place, all.Table, elements, rows);
            var values = Array.ConvertAll(keys, k => k.Value?.Values(part));
            for (int i = from, at = 0; i < to; i++)
            {
                var count = all.RowsOf(all.Of[i]);
                orders[i] = Made(some.Frame.Run, all.Table.Take(rows[at..(at + count)]), Array.ConvertAll(values, v => v?[at..(at + count)]), null);
                at += count;
            }
        }
        return (orders, of);
    }

    /// <summary>The filters that count for the measures among the keys, whatever row of the table they are calculated for.</summary>
    FilterContext Under(Frame frame, FilterContext filters)
    {
        if (outside != null)
            filters = outside.Apply(frame, filters);
        if (!Array.TrueForAll(keys, k => k.Value == null || !k.Value.UsesFilters || k.Value is MeasureNode))
            return filters;
        var own = new ColumnSet();
        foreach (var part in table.Schema.Parts)
            own.Add(filters.Expand(part));
        foreach (var column in table.Schema.Columns)
        {
            if (column.Source is not { } source)
                continue;
            own.Add(source);
            if (source.IsDateKey)
                own.Add(source.Table);
        }
        return filters.With([], own);
    }

    static bool Same(FilterContext? a, FilterContext? b)
    {
        if (ReferenceEquals(a, b))
            return true;
        if (a == null || b == null || a.Filters.Length != b.Filters.Length || !ReferenceEquals(a.Switches, b.Switches))
            return false;
        for (var i = 0; i < a.Filters.Length; i++)
        {
            if (!ReferenceEquals(a.Filters[i], b.Filters[i])
                && !(a.Filters[i] is CodesFilter one && b.Filters[i] is CodesFilter other && ReferenceEquals(one.Column, other.Column) && one.Codes.Codes.AsSpan().SequenceEqual(other.Codes.Codes)))
                return false;
        }
        return true;
    }

    static bool Same(TableValue a, TableValue b)
    {
        if (ReferenceEquals(a, b))
            return true;
        if (a.Count != b.Count || a.Parts.Length != b.Parts.Length || a.Columns.Length != b.Columns.Length)
            return false;
        for (var i = 0; i < a.Parts.Length; i++)
        {
            var (one, other) = (a.Parts[i], b.Parts[i]);
            if (!ReferenceEquals(one.Expansion, other.Expansion) || (one.Rows == null) != (other.Rows == null) || one.Rows != null && !one.Rows.AsSpan().SequenceEqual(other.Rows))
                return false;
        }
        for (var i = 0; i < a.Columns.Length; i++)
        {
            var (one, other) = (a.Columns[i], b.Columns[i]);
            if (one is BaseVector { Part: var part } && Array.IndexOf(a.Parts, part) >= 0 || ReferenceEquals(one, other))
                continue;
            if (!ReferenceEquals(one.Source, other.Source))
                return false;
            for (var row = 0; row < a.Count; row++)
            {
                if (one.Source != null ? one.Code(row) != other.Code(row) : !one[row].Equals(other[row]))
                    return false;
            }
        }
        return true;
    }

    /// <summary>The places of the rows at hand, in order.</summary>
    public int[] RowsAtHand(Arranged all, Frame frame, FilterContext filters) =>
        (all.Finder ??= new RowFinder(matches, all, frame.Run)).Find(all, frame, filters);

    /// <summary>The parts the rows at hand are in; without anything to find them by all.</summary>
    public IEnumerable<int> PartsAtHand(Arranged all, Frame frame, FilterContext filters)
    {
        if (matches.Length == 0)
            return Enumerable.Range(0, all.Starts.Length - 1);
        // The parts are numbered as their places are.
        return RowsAtHand(all, frame, filters).Select(all.PartAt).Distinct();
    }

    // ---- The order

    Arranged Made(Frame frame, FilterContext filters, TableValue rows, FilterContext? under)
    {
        Block? block = null;
        return Made(frame.Run, rows, Array.ConvertAll(keys, k => k.Value?.Values(block ??= RowBlock.Over(frame, filters, place, rows))), under);
    }

    /// <param name="values">For each key that is a formula its values for the rows.</param>
    Arranged Made(Run run, TableValue rows, ModelValue[]?[] values, FilterContext? under)
    {
        var count = rows.Count;
        run.Step();
        var own = parts.Select(p => Tuples.Risen(Summary.Vector(rows, p.Column, p.Source, p.Part).Codes(count, run.Collation)));
        var partCount = Tuples.Groups([.. split == null ? own : own.Append(split)], count, out var partOf);
        var ranks = new List<int[]>(keys.Length + 1);
        for (var i = 0; i < keys.Length; i++)
            ranks.Add(Ranked(values[i] is { } made ? ValueVector.Of(made, run.Collation) : rows.Columns[keys[i].Column], count, keys[i].Descending, keys[i].Blanks, run));
        var order = Sorted(partOf, ranks, count);
        if (uniqueness != Uniqueness.None && HasTwins())
        {
            foreach (var column in Further(rows, partOf, ranks, run))
                ranks.Add(Ranked(rows.Columns[column], count, false, BlankPlace.Usual, run));
            order = Sorted(partOf, ranks, count);
        }
        var starts = new int[partCount + 1];
        foreach (var part in partOf)
            starts[part + 1]++;
        for (var part = 0; part < partCount; part++)
            starts[part + 1] += starts[part];
        var (first, step) = (new int[count], new int[count]);
        for (var at = 0; at < count; at++)
        {
            var begins = at == 0 || partOf[order[at]] != partOf[order[at - 1]];
            var same = !begins && IsSame(order[at - 1], order[at]);
            first[at] = same ? first[at - 1] : at;
            step[at] = begins ? 1 : same ? step[at - 1] : step[at - 1] + 1;
        }
        return new Arranged(rows, order, partOf, starts, first, step, under);

        bool IsSame(int a, int b)
        {
            foreach (var rank in ranks)
            {
                if (rank[a] != rank[b])
                    return false;
            }
            return true;
        }

        bool HasTwins()
        {
            for (var at = 1; at < count; at++)
            {
                if (partOf[order[at]] == partOf[order[at - 1]] && IsSame(order[at - 1], order[at]))
                    return true;
            }
            return false;
        }
    }

    /// <summary>For each row a number by which it is sorted.</summary>
    static int[] Ranked(Vector vector, int count, bool descending, BlankPlace blanks, Run run)
    {
        var (ranks, blank) = (new int[count], new bool[count]);
        if (vector.Source is { } source)
        {
            var places = source.Ranks;
            for (var row = 0; row < count; row++)
            {
                var code = vector.Code(row);
                (ranks[row], blank[row]) = (code < 0 ? -1 : places[code], code == 0);
            }
        }
        else
        {
            ModelValue[][] values = [new ModelValue[count]];
            vector.Read(null, values[0]);
            var sorting = new Sorting(values, [false], run.Collation);
            var order = sorting.Order(0, count);
            for (var at = 0; at < count; at++)
            {
                ranks[order[at]] = at > 0 && sorting.Compare(order[at - 1], order[at]) == 0 ? ranks[order[at - 1]] : at;
                blank[order[at]] = values[0][order[at]].IsBlank;
            }
        }
        var highest = 0;
        foreach (var rank in ranks)
            highest = Math.Max(highest, rank);
        for (var row = 0; row < count; row++)
            ranks[row] = blank[row] && blanks != BlankPlace.Usual ? blanks == BlankPlace.First ? 0 : highest + 3 : (descending ? highest - ranks[row] : ranks[row]) + 1;
        return ranks;
    }

    /// <summary>The rows part by part, in each by the ranks, and what is the same in all of them as it stands in the table.</summary>
    static int[] Sorted(int[] partOf, List<int[]> ranks, int count)
    {
        var order = new int[count];
        var bits = Bits(partOf) + ranks.Sum(Bits) + BitsOf(count);
        if (bits <= 64)
        {
            // All in one number: the part, the ranks, the row.
            var numbers = new ulong[count];
            for (var row = 0; row < count; row++)
                numbers[row] = (uint)partOf[row];
            foreach (var rank in ranks)
            {
                var width = Bits(rank);
                for (var row = 0; row < count; row++)
                    numbers[row] = numbers[row] << width | (uint)rank[row];
            }
            var own = BitsOf(count);
            for (var row = 0; row < count; row++)
                numbers[row] = numbers[row] << own | (uint)row;
            Array.Sort(numbers);
            for (var at = 0; at < count; at++)
                order[at] = (int)(numbers[at] & ((1UL << own) - 1));
            return order;
        }
        for (var row = 0; row < count; row++)
            order[row] = row;
        Array.Sort(order, (a, b) =>
        {
            var by = partOf[a].CompareTo(partOf[b]);
            for (var i = 0; i < ranks.Count && by == 0; i++)
                by = ranks[i][a].CompareTo(ranks[i][b]);
            return by == 0 ? a.CompareTo(b) : by;
        });
        return order;

        static int Bits(int[] numbers) => BitsOf(numbers.Length == 0 ? 0 : numbers.Max());
        static int BitsOf(int highest) => 32 - BitOperations.LeadingZeroCount((uint)highest);
    }

    /// <summary>
    /// The fewest further columns by which the rows are told apart that the keys leave the same, of as many the first in the table (which ones the
    /// documentation leaves open). Where there are too many to try all are taken: they come to an order as well.
    /// </summary>
    int[] Further(TableValue rows, int[] partOf, List<int[]> ranks, Run run)
    {
        var count = rows.Count;
        int[] others = [.. Enumerable.Range(0, rows.Columns.Length).Where(c => !Array.Exists(keys, k => k.Column == c) && !Array.Exists(parts, p => p.Column == c))];
        var codes = Array.ConvertAll(others, c => Tuples.Risen(rows.Columns[c].Codes(count, run.Collation)));
        Tuples.Groups([partOf, .. ranks], count, out var groupOf);
        if (Tuples.Groups([groupOf, .. codes], count, out _) < count && uniqueness == Uniqueness.Needed)
            throw new DaxException(DaxError.Value, "Some rows of the table are the same in every column: their order is not known.");
        var tries = Math.Max(others.Length, 50_000_000L / count);
        for (var size = 1; size < others.Length; size++)
        {
            var chosen = Enumerable.Range(0, size).ToArray();
            while (true)
            {
                if (tries-- <= 0)
                    return others;
                run.Step();
                if (Tuples.Groups([groupOf, .. chosen.Select(c => codes[c])], count, out _) == count)
                    return Array.ConvertAll(chosen, c => others[c]);
                // The next choice of as many.
                var at = size - 1;
                while (at >= 0 && chosen[at] == others.Length - size + at)
                    at--;
                if (at < 0)
                    break;
                chosen[at]++;
                for (var i = at + 1; i < size; i++)
                    chosen[i] = chosen[i - 1] + 1;
            }
        }
        return others;
    }
}

sealed partial class Run
{
    readonly Dictionary<Arrangement, List<Arranged>> arranged = [];

    /// <summary>The orders a window function has worked out in this run.</summary>
    public List<Arranged> Orders(Arrangement arrangement) => arranged.TryGetValue(arrangement, out var known) ? known : arranged[arrangement] = [];
}

/// <summary>Some rows of an arranged table, chosen by where the row at hand is in it.</summary>
abstract class ArrangedNode : TableNode
{
    protected readonly Arrangement Arrangement;

    protected ArrangedNode(Arrangement arrangement) : base(arrangement.Schema) => Arrangement = Uses(arrangement);

    /// <summary>Adds the places of the rows, each once and in order.</summary>
    protected abstract void Find(Arranged all, Frame frame, FilterContext filters, List<int> found);

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var all = Arrangement.Of(frame, filters);
        var found = new List<int>();
        Find(all, frame, filters, found);
        return all.Take(found);
    }

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this))
            return base.All(block);
        // The rows of all orders one after the other, of which each element has some.
        var (orders, of) = Arrangement.All(block);
        var from = new int[orders.Length + 1];
        for (var i = 0; i < orders.Length; i++)
            from[i + 1] = from[i] + orders[i].Order.Length;
        var (found, rows, starts) = (new List<int>(), new List<int>(), new int[block.Count + 1]);
        for (var i = 0; i < block.Count; i++)
        {
            block.MoveTo(i);
            found.Clear();
            var own = orders[of[i]];
            Find(own, block.Frame, UsesFilters ? block.FiltersAt(i) : block.Filters, found);
            foreach (var at in found)
                rows.Add(from[of[i]] + own.Order[at]);
            starts[i + 1] = block.Fits(rows.Count);
        }
        var all = orders.Length == 1 ? orders[0].Rows : GenerateNode.Joined(Schema, [.. orders.Select(o => o.Rows)], block.Frame.Run.Collation, true);
        return new BlockTable(all.Take([.. rows]), starts, [.. Enumerable.Range(0, block.Count)]);
    }
}

/// <summary>INDEX: of each part the rows at hand are in the row at a place, counted from the first or, below zero, from the last.</summary>
sealed class IndexNode : ArrangedNode
{
    readonly ScalarNode position;

    public IndexNode(ScalarNode position, Arrangement arrangement) : base(arrangement) => this.position = Uses(position);

    protected override void Find(Arranged all, Frame frame, FilterContext filters, List<int> found)
    {
        var at = position.Evaluate(frame, filters);
        if (at.IsBlank || at.Whole == 0)
            return;
        foreach (var part in Arrangement.PartsAtHand(all, frame, filters))
        {
            var (start, end) = (all.Starts[part], all.Starts[part + 1]);
            var place = at.Whole > 0 ? start + Math.Min(at.Whole, int.MaxValue) - 1 : end + Math.Max(at.Whole, int.MinValue);
            if (place >= start && place < end)
                found.Add((int)place);
        }
    }
}

/// <summary>OFFSET: for each row at hand the one some places further on in its part, or back.</summary>
sealed class OffsetNode : ArrangedNode
{
    readonly ScalarNode delta;

    public OffsetNode(ScalarNode delta, Arrangement arrangement) : base(arrangement) => this.delta = Uses(delta);

    protected override void Find(Arranged all, Frame frame, FilterContext filters, List<int> found)
    {
        var by = Math.Clamp(delta.Evaluate(frame, filters).Whole, int.MinValue, int.MaxValue);
        foreach (var row in Arrangement.RowsAtHand(all, frame, filters))
        {
            var (part, place) = (all.PartAt(row), row + by);
            if (place >= all.Starts[part] && place < all.Starts[part + 1])
                found.Add((int)place);
        }
    }
}

/// <summary>WINDOW: for each row at hand all rows of its part from one place to another, each once.</summary>
sealed class WindowNode : ArrangedNode
{
    readonly ScalarNode from, to;
    readonly bool fromRow, toRow;

    /// <param name="fromRow">Whether it is counted from the row at hand, and not from an end of the part.</param>
    public WindowNode(ScalarNode from, bool fromRow, ScalarNode to, bool toRow, Arrangement arrangement) : base(arrangement) =>
        (this.from, this.fromRow, this.to, this.toRow) = (Uses(from), fromRow, Uses(to), toRow);

    protected override void Find(Arranged all, Frame frame, FilterContext filters, List<int> found)
    {
        var low = Math.Clamp(from.Evaluate(frame, filters).Whole, int.MinValue, int.MaxValue);
        var high = Math.Clamp(to.Evaluate(frame, filters).Whole, int.MinValue, int.MaxValue);
        var windows = new List<(int From, int To)>();
        if (!fromRow && !toRow)
        {
            foreach (var part in Arrangement.PartsAtHand(all, frame, filters))
                Add(part, 0);
        }
        else
        {
            foreach (var row in Arrangement.RowsAtHand(all, frame, filters))
                Add(all.PartAt(row), row);
        }
        // Windows of rows that follow one another mostly overlap.
        windows.Sort();
        var next = 0;
        foreach (var (first, last) in windows)
        {
            for (next = Math.Max(next, first); next <= last; next++)
                found.Add(next);
        }

        void Add(int part, int row)
        {
            var (start, end) = (all.Starts[part], all.Starts[part + 1]);
            var first = Math.Max(Place(low, fromRow), start);
            var last = Math.Min(Place(high, toRow), end - 1);
            if (first <= last)
                windows.Add(((int)first, (int)last));

            // From an end of the part: 1 and 0 are the first row, -1 is the last.
            long Place(long at, bool byRow) => byRow ? row + at : at < 0 ? end + at : start + Math.Max(at, 1) - 1;
        }
    }
}

/// <summary>RANK and ROWNUMBER: the place of the row at hand in its part; a blank where there are several with different ones, as in a total.</summary>
sealed class PlaceNode : ScalarNode
{
    readonly Arrangement arrangement;
    readonly bool isDense, isNumber;

    /// <param name="isDense">Whether what comes after several that are the same has the next number.</param>
    /// <param name="isNumber">Whether every row has a number of its own.</param>
    public PlaceNode(Arrangement arrangement, bool isDense, bool isNumber) : base(DaxType.Whole) => (this.arrangement, this.isDense, this.isNumber) = (Uses(arrangement), isDense, isNumber);

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => Place(arrangement.Of(frame, filters), frame, filters);

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        var (orders, of) = arrangement.All(block);
        for (var i = 0; i < block.Count; i++)
        {
            block.MoveTo(i);
            values[i] = Place(orders[of[i]], block.Frame, arrangement.SeesFilters ? block.FiltersAt(i) : block.Filters);
        }
    }

    ModelValue Place(Arranged all, Frame frame, FilterContext filters)
    {
        var rank = 0;
        foreach (var place in arrangement.RowsAtHand(all, frame, filters))
        {
            var own = isDense ? all.Step[place] : (isNumber ? place : all.First[place]) - all.Starts[all.PartAt(place)] + 1;
            if (rank != 0 && rank != own)
                return default;
            rank = own;
        }
        return rank == 0 ? default : ModelValue.Of((long)rank);
    }
}

using System.Text;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

// FILTER, SORT, SORTBY and UNIQUE: arrays filtered, put in order and reduced to their distinct rows. What they give
// are values, never cells, and always an array, of one item too (measured: TYPE(SORT(5)) is 64); an empty cell stays
// empty in it (ISBLANK is TRUE there, &"" gives "").
static partial class Functions
{
    static void RegisterSorting()
    {
        // What FILTER gives where nothing is left is given only then, an error too (measured: FILTER(A1:C4,E1:E4,1/0)
        // filters as if it were not there).
        Set("FILTER", Filter, FunctionFlags.TakesErrors);
        Set("SORT", Sort, FunctionFlags.TakesNothing);
        Set("SORTBY", SortBy, FunctionFlags.TakesNothing);
        Set("UNIQUE", Unique, FunctionFlags.TakesNothing);
    }

    /// <summary>
    /// What is left of an array SORT, SORTBY and UNIQUE were given where they are calculated for several values of an
    /// argument that takes one: the first call that gets as far as the array uses it up, and the ones after it find one empty
    /// value in its place (measured: UNIQUE(A1:B4,{TRUE,FALSE,TRUE}) is 4, empty, empty, UNIQUE(A1:B4,{"x",TRUE}) #VALUE!, 4).
    /// </summary>
    internal static Value Left(Evaluator e, in Value given) => e.Lifting && e.Spent > 0 ? Value.Empty : given;

    /// <summary>What SORT, SORTBY and UNIQUE are given to work on is an error, itself or in a single cell: it is the result, and nothing is used up (measured: UNIQUE(N2,{TRUE,FALSE}) of a cell with #N/A is #N/A twice).</summary>
    static bool IsFailed(Evaluator e, in Value given, out Value failure)
    {
        failure = given.IsReference && given.Reference.IsSingleCell ? e.One(given) : given;
        return failure.IsError;
    }

    /// <summary>Notes that a call has used up its array.</summary>
    static void Spend(Evaluator e)
    {
        if (e.Lifting && e.Spent < int.MaxValue)
            e.Spent++;
    }

    /// <summary>
    /// The rows of an array, or its columns, as lines of items: a range is read as its values, a reference among an
    /// array's items is #VALUE! (what OFFSET gives for several rows at once), a function is an item as it is. Lines
    /// beyond those that may hold something are empty, and so are the items beyond those any line may hold.
    /// </summary>
    readonly struct Lines
    {
        /// <summary>How many lines there are and how many items each has; how many of them may hold something.</summary>
        public readonly int Count, Length, Filled, Breadth;
        readonly ArrayValue array;
        readonly bool byColumn;

        Lines(ArrayValue array, bool byColumn)
        {
            (this.array, this.byColumn) = (array, byColumn);
            var whole = array.IsDense || !array.Rest.IsEmpty;
            var (rows, columns) = whole ? (array.Rows, array.Columns) : (array.HeldRows, array.HeldColumns);
            (Count, Length, Filled, Breadth) = byColumn ? (array.Columns, array.Rows, columns, rows) : (array.Rows, array.Columns, rows, columns);
        }

        /// <summary>The same array's lines the other way: its columns where these are its rows.</summary>
        public Lines Turned() => new(array, !byColumn);

        public Value this[int line, int at]
        {
            get
            {
                var item = byColumn ? array[at, line] : array[line, at];
                return item.Kind switch
                {
                    Kind.Reference => Value.BadValue,
                    Kind.Missing => Value.Empty,
                    _ => item,
                };
            }
        }

        /// <summary>
        /// The lines of what a function was given; false with the error where it is no array (an error, several rectangles).
        /// Nothing at all is one empty item (measured: SORT(,1), UNIQUE(,) and SORTBY({3;1;2},) work, FILTER(,…) does not).
        /// </summary>
        public static bool From(Evaluator e, in Value value, bool byColumn, out Lines lines, out Value failure)
        {
            ArrayValue array;
            if (value.IsLambda)
            {
                (array, failure) = (new ArrayValue(1, 1), default);
                array[0, 0] = value;
            }
            else if (!e.ToArray(value, out array, out failure))
            {
                lines = default;
                return false;
            }
            lines = new Lines(array, byColumn);
            return true;
        }

        /// <summary>
        /// An array of the lines picked, in their order, followed by so many empty ones: the rows (columns) of the
        /// result, each as long as the lines are.
        /// </summary>
        public Value Gather(List<int> picked, int empty)
        {
            var count = picked.Count + empty;
            var breadth = Math.Min(Breadth, Length);
            if ((long)picked.Count * breadth > ArrayValue.Largest)
                return Value.BadNumber;
            var result = byColumn ? new ArrayValue(Length, count, breadth, picked.Count, Value.Empty) : new ArrayValue(count, Length, picked.Count, breadth, Value.Empty);
            for (var i = 0; i < picked.Count; i++)
            {
                var line = picked[i];
                if (line >= Filled)
                    continue;
                for (var at = 0; at < breadth; at++)
                {
                    if (byColumn)
                        result[at, i] = this[line, at];
                    else
                        result[i, at] = this[line, at];
                }
            }
            return Value.Of(result);
        }
    }

    /// <summary>
    /// FILTER(array, include, if empty): the rows of the array whose item in include is TRUE or a number other than 0,
    /// or its columns where include is a row. Include must be one column as long as the array or one row as wide as
    /// it (a single value is both: FILTER(A1:A4,1) keeps the one column); a text in it is #VALUE!, an error that error.
    /// Nothing left is what if empty gives, #CALC! where it is left out or empty (measured). The cells of several
    /// sheets are #VALUE! here, as they are to TAKE, where SORT and UNIQUE find them #REF! (measured).
    /// </summary>
    static Value Filter(ref Args a)
    {
        var e = a.E;
        var source = Ranges(e, a[0]);
        if (source.IsReference && !source.Reference.IsSimple)
            return Value.BadValue;
        if (!Lines.From(e, source, false, out var rows, out var failure))
            return failure;
        ref readonly var given = ref a[1];
        if (given.IsError)
            return given;
        if (given.IsLambda)
            return Value.BadValue;
        if (!e.ToArray(given, out var include, out failure))
            return failure;
        bool byRows;
        if (include.Columns == 1 && include.Rows == rows.Count)
            byRows = true;
        else if (include.Rows == 1 && include.Columns == rows.Length)
            byRows = false;
        else
            return Value.BadValue;
        var lines = byRows ? rows : rows.Turned();
        var count = byRows ? include.Rows : include.Columns;
        var picked = new List<int>();
        var empty = 0;
        for (var k = 0; k < count; k++)
        {
            var item = byRows ? include[k, 0] : include[0, k];
            bool keep;
            switch (item.Kind)
            {
                case Kind.Number:
                case Kind.Logical:
                    keep = item.Number != 0;
                    break;
                case Kind.Empty:
                case Kind.Missing:
                    keep = false;
                    break;
                case Kind.Error:
                    return item;
                default:
                    return Value.BadValue;
            }
            if (!keep)
                continue;
            if (k < lines.Filled)
                picked.Add(k);
            else
                empty++;
        }
        if (picked.Count + empty == 0)
            return a.Has(2) ? e.Spreadable(a[2]) : Value.BadCalculation;
        return lines.Gather(picked, empty);
    }

    /// <summary>
    /// The order of two values that are not empty, upwards, where SORT, SORTBY and the like put them: numbers, then
    /// texts, then links, pictures and entities (see <see cref="RichShown.Compare"/>), then logical values, then errors in the order of their codes (#NULL! first, #N/A last); numbers as they
    /// are, texts as formulas compare them, without regard to case (measured).
    /// </summary>
    static int Sorted(in Value x, in Value y, Culture culture)
    {
        var (a, b) = (Rank(x.Kind), Rank(y.Kind));
        if (a != b)
            return a.CompareTo(b);
        return a switch
        {
            1 => culture.Compare(x.Text, y.Text),
            2 => RichShown.Compare(x.Rich!, y.Rich!, culture),
            4 => ((byte)x.Error).CompareTo((byte)y.Error),
            5 => 0,
            _ => x.Number.CompareTo(y.Number),
        };

        static int Rank(Kind kind) => kind switch
        {
            Kind.Number => 0,
            Kind.Text => 1,
            Kind.Rich => 2,
            Kind.Logical => 3,
            Kind.Error => 4,
            _ => 5,
        };
    }

    /// <summary>
    /// The order of two lines by their keys, each upwards or downwards: an empty item comes last either way (measured:
    /// SORT of 1, empty, 3 is 1, 3, empty and 3, 1, empty); lines alike keep the order they had.
    /// </summary>
    static int Ordered(int x, int y, Value[][] keys, int[] orders, Culture culture)
    {
        for (var k = 0; k < keys.Length; k++)
        {
            ref readonly var a = ref keys[k][x];
            ref readonly var b = ref keys[k][y];
            var (emptyA, emptyB) = (a.Kind is Kind.Empty, b.Kind is Kind.Empty);
            var order = emptyA || emptyB ? emptyA.CompareTo(emptyB) : orders[k] * Sorted(a, b, culture);
            if (order != 0)
                return order;
        }
        return x.CompareTo(y);
    }

    /// <summary>
    /// The lines of an array in the order of the keys, each line's key for each sort given by <paramref name="key"/>;
    /// lines beyond those that may hold something stay empty at the end.
    /// </summary>
    static Value Arranged(Evaluator e, in Lines lines, int keyCount, Func<int, int, Value> key, int[] orders)
    {
        var keys = new Value[keyCount][];
        for (var k = 0; k < keyCount; k++)
        {
            keys[k] = new Value[lines.Filled];
            for (var line = 0; line < lines.Filled; line++)
            {
                var item = key(k, line);
                keys[k][line] = item.Kind switch { Kind.Missing => Value.Empty, Kind.Reference => Value.BadValue, _ => item };
            }
        }
        var culture = e.Culture;
        var order = new int[lines.Filled];
        for (var i = 0; i < order.Length; i++)
            order[i] = i;
        System.Array.Sort(order, (int x, int y) => Ordered(x, y, keys, orders, culture));
        return lines.Gather([.. order], lines.Count - lines.Filled);
    }

    /// <summary>
    /// Numbers for sort indices or orders: a single value, or every item of an array or range in its order, each read
    /// the way the older functions read whole numbers (1.9999999 is 2, -0.5 is -1); left out, 1. What is no number among the
    /// items of an array, an error too, is #VALUE!, an error alone or in a single cell that error (measured:
    /// SORT(A1:B4,{#N/A}) is #VALUE!, SORT(A1:B4,#N/A) #N/A).
    /// </summary>
    static bool Numbers(ref Args a, int index, List<int> numbers, out Value failure)
    {
        failure = default;
        if (!a.Has(index))
        {
            numbers.Add(1);
            return true;
        }
        var value = a[index];
        if (value.IsLambda)
        {
            failure = Value.BadValue;
            return false;
        }
        if (!value.IsArray && !value.IsReference)
        {
            var number = a.Near(index);
            if (a.Failed)
            {
                failure = a.Failure;
                return false;
            }
            numbers.Add(number);
            return true;
        }
        if (!a.E.ToArray(value, out var array, out failure))
            return false;
        for (var k = 0; k < array.Count; k++)
        {
            if (!a.E.ToNumber(array.At(k), out var number, out failure))
            {
                if (value.IsArray || array.Count > 1)
                    failure = Value.BadValue;
                return false;
            }
            numbers.Add(Evaluator.Whole(Arithmetic.Near(number)));
        }
        return true;
    }

    /// <summary>
    /// SORT(array, index, order, by column): the rows (columns) of an array in the order of the column (row) of each
    /// index, upwards (1) or downwards (-1); one order serves every index, or each has its own. Indices beyond the array,
    /// more of them than it has columns, and orders other than 1 and -1 are #VALUE!; every argument is read before any
    /// of this is held against the array (measured: SORT(C1:E6,4,1/0) is #DIV/0!). Given several values for by column,
    /// each call that comes to sort something makes the indices one less for the ones after it besides using up the array
    /// (measured: SORT(D1:F3,1,1,{TRUE,FALSE}) is 1, #VALUE!, and SORT(D1:F3,2,1,{TRUE,FALSE,TRUE}) 1, empty, #VALUE!).
    /// </summary>
    static Value Sort(ref Args a)
    {
        var e = a.E;
        var source = a[0];
        if (IsFailed(e, source, out var bad))
            return bad;
        var indices = new List<int>();
        var orders = new List<int>();
        if (!Numbers(ref a, 1, indices, out var failure) || !Numbers(ref a, 2, orders, out failure))
            return failure;
        var byColumn = a.Has(3) && a.Bool(3);
        if (a.Failed)
            return a.Failure;
        if (!Lines.From(e, Left(e, source), byColumn, out var lines, out failure))
            return failure;
        for (var k = 0; e.Lifting && k < indices.Count; k++)
            indices[k] = (int)Math.Max(indices[k] - (long)e.Spent, 0);
        if (orders.Count != 1 && orders.Count != indices.Count || indices.Count > lines.Length)
            return Value.BadValue;
        foreach (var index in indices)
        {
            if (index < 1 || index > lines.Length)
                return Value.BadValue;
        }
        foreach (var order in orders)
        {
            if (order is not (1 or -1))
                return Value.BadValue;
        }
        Spend(e);
        var each = new int[indices.Count];
        for (var k = 0; k < each.Length; k++)
            each[k] = orders.Count == 1 ? orders[0] : orders[k];
        return Arranged(e, lines, indices.Count, (k, line) => lines[line, indices[k] - 1], each);
    }

    /// <summary>
    /// SORTBY(array, by, order, by, order, …): the rows of an array in the order of the items of each by, a column as
    /// long as the array (its columns, where by is a row as wide as it), upwards (1) or downwards (-1). Of several calls the
    /// first uses up the first by with the array, the other ones stay as long as they are (measured:
    /// SORTBY(A1:B4,I1:I4,{1,-1}) is 4, empty, SORTBY(A1:B4,I1:I4,{1,-1},J1:J4,1) 4, #VALUE!).
    /// </summary>
    static Value SortBy(ref Args a)
    {
        var e = a.E;
        var source = a[0];
        if (IsFailed(e, source, out var bad))
            return bad;
        var bys = new List<ArrayValue>();
        var orders = new List<int>();
        for (var i = 1; i < a.Count; i += 2)
        {
            ref readonly var by = ref a[i];
            if (by.IsError)
                return by;
            if (by.IsLambda)
                return Value.BadValue;
            if (!e.ToArray(i == 1 ? Left(e, by) : by, out var array, out var failure))
                return failure;
            bys.Add(array);
            orders.Add(a.Has(i + 1) ? a.Near(i + 1) : 1);
            if (a.Failed)
                return a.Failure;
        }
        if (!Lines.From(e, Left(e, source), false, out var rows, out var failed))
            return failed;
        // The first by decides whether rows or columns are put in order; every other one must agree, a single item too
        // (measured: SORTBY(A1:A3,B1:B3,-1,5,1) is #VALUE!, and so with an empty cell or nothing given there).
        var byColumn = false;
        for (var k = 0; k < bys.Count; k++)
        {
            var by = bys[k];
            bool columns;
            if (by.Columns == 1 && by.Rows == rows.Count)
                columns = false;
            else if (by.Rows == 1 && by.Columns == rows.Length)
                columns = true;
            else
                return Value.BadValue;
            if (k == 0)
                byColumn = columns;
            else if (columns != byColumn)
                return Value.BadValue;
        }
        foreach (var order in orders)
        {
            if (order is not (1 or -1))
                return Value.BadValue;
        }
        Spend(e);
        var lines = byColumn ? rows.Turned() : rows;
        return Arranged(e, lines, bys.Count, (k, line) => bys[k].Count == 1 ? bys[k][0, 0] : byColumn ? bys[k][0, line] : bys[k][line, 0], [.. orders]);
    }

    /// <summary>
    /// UNIQUE(array, by column, exactly once): the distinct rows (columns) of an array in the order they first come,
    /// or those that come only once; nothing left is #CALC!. Items are alike where they are of one kind and equal:
    /// numbers to the last binary digit, texts as formulas take them for the same ("a" and "A", "ss" and "ß", not
    /// "a " and "a"), entities and pictures of the same content, an empty cell only to an empty cell (measured).
    /// </summary>
    static Value Unique(ref Args a)
    {
        var e = a.E;
        var source = a[0];
        if (IsFailed(e, source, out var bad))
            return bad;
        var byColumn = a.Has(1) && a.Bool(1);
        var once = a.Has(2) && a.Bool(2);
        if (a.Failed)
            return a.Failure;
        if (!Lines.From(e, Left(e, source), byColumn, out var lines, out var failure))
            return failure;
        Spend(e);
        var culture = e.Culture;
        // Lines of texts in ASCII alone are found by a hash of their items; any other is held against every distinct
        // line, since such texts may be the same as others of another length ("ß" and "ss").
        var buckets = new Dictionary<int, List<int>>();
        var others = new List<int>();
        var distinct = new List<int>();
        var counts = new List<int>();
        var breadth = Math.Min(lines.Breadth, lines.Length);
        // The lines beyond the filled ones are one empty line that comes so many times.
        var tail = lines.Count - lines.Filled;
        for (var line = 0; line < lines.Filled + (tail > 0 ? 1 : 0); line++)
        {
            var times = line < lines.Filled ? 1 : tail;
            var (hash, plain) = Hash(lines, line, breadth);
            var found = -1;
            if (plain && buckets.TryGetValue(hash, out var bucket))
                found = Find(bucket, lines, line, breadth, culture, distinct);
            if (found < 0)
                found = Find(others, lines, line, breadth, culture, distinct);
            if (found < 0 && !plain)
            {
                foreach (var list in buckets.Values)
                {
                    if ((found = Find(list, lines, line, breadth, culture, distinct)) >= 0)
                        break;
                }
            }
            if (found >= 0)
            {
                counts[found] += times;
                continue;
            }
            found = distinct.Count;
            distinct.Add(line);
            counts.Add(times);
            if (!plain)
                others.Add(found);
            else if (buckets.TryGetValue(hash, out bucket))
                bucket.Add(found);
            else
                buckets[hash] = [found];
        }
        var picked = new List<int>();
        for (var i = 0; i < distinct.Count; i++)
        {
            if (!once || counts[i] == 1)
                picked.Add(distinct[i]);
        }
        if (picked.Count == 0)
            return Value.BadCalculation;
        return lines.Gather(picked, 0);

        // The place among the distinct lines of the one a line is alike to; -1 where there is none.
        static int Find(List<int> places, in Lines lines, int line, int breadth, Culture culture, List<int> distinct)
        {
            foreach (var place in places)
            {
                if (Alike(lines, distinct[place], line, breadth, culture))
                    return place;
            }
            return -1;
        }
    }

    /// <summary>A hash of a line's items that lines alike share, and whether its texts are in ASCII alone.</summary>
    static (int Hash, bool Plain) Hash(in Lines lines, int line, int breadth)
    {
        var hash = new HashCode();
        var plain = true;
        for (var at = 0; at < breadth; at++)
        {
            var item = lines[line, at];
            hash.Add(item.Kind);
            switch (item.Kind)
            {
                case Kind.Number:
                    hash.Add(item.Number == 0 ? 0 : item.Number);
                    break;
                case Kind.Logical:
                    hash.Add(item.Number);
                    break;
                case Kind.Error:
                    hash.Add((byte)item.Error);
                    break;
                case Kind.Rich:
                    hash.Add(item.Rich);
                    break;
                case Kind.Text:
                    if (Ascii.IsValid(item.Text))
                        hash.Add(item.Text, StringComparer.OrdinalIgnoreCase);
                    else
                        plain = false;
                    break;
            }
        }
        return (hash.ToHashCode(), plain);
    }

    /// <summary>Whether two lines are alike item by item (see <see cref="Unique"/>).</summary>
    static bool Alike(in Lines lines, int x, int y, int breadth, Culture culture)
    {
        for (var at = 0; at < breadth; at++)
        {
            var (a, b) = (lines[x, at], lines[y, at]);
            if (a.Kind != b.Kind)
                return false;
            var same = a.Kind switch
            {
                Kind.Number or Kind.Logical => a.Number == b.Number,
                Kind.Text => culture.Same(a.Text, b.Text),
                Kind.Error => a.Error == b.Error,
                Kind.Rich => a.Rich == b.Rich,
                Kind.Empty => true,
                _ => false,
            };
            if (!same)
                return false;
        }
        return true;
    }
}

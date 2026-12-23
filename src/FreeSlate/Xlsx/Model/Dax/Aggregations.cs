namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// What an aggregation makes of the values of many rows, for one group or for many at once: SUM, MIN, COUNT and all their kin differ in this and
/// in nothing else.
/// </summary>
abstract class Aggregation
{
    /// <summary>The type of the result by that of the values.</summary>
    /// <exception cref="DaxException">Values of the type cannot be taken together so.</exception>
    public abstract DaxType Type(DaxType values);

    /// <summary>The results of the groups.</summary>
    /// <param name="values">For each row its value.</param>
    /// <param name="groups">For each row its group, below zero for none; null for all in the first.</param>
    /// <param name="type">What <see cref="Type"/> gave.</param>
    public abstract void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run);

    /// <summary>The same for the values some rows have in a column of the model.</summary>
    public virtual void Make(ColumnStore column, RowSet rows, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var values = new ModelValue[rows.Count];
        var (codes, distinct, list) = (column.Codes, column.Values, rows.List);
        for (var i = 0; i < values.Length; i++)
            values[i] = distinct[codes[list == null ? i : list[i]]];
        Make(values, groups, results, type, run);
    }

    protected static DaxException Unfit(string name, DaxType type) => new(DaxError.Meaning, $"{name} cannot take values of the type {type.Called()}.");
}

/// <summary>
/// SUM, SUMX, AVERAGE, AVERAGEX: blanks do not count, and of nothing but blanks the result is one. Dates have a sum that is a date and an average
/// that is a number; of values of several types only the numbers count (measured).
/// </summary>
sealed class SumAggregation(bool average) : Aggregation
{
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Text or DaxType.Logical or DaxType.Binary => throw Unfit(average ? "AVERAGE" : "SUM", values),
        DaxType.Currency or DaxType.Variant => values,
        DaxType.Whole or DaxType.Blank when !average => DaxType.Whole,
        DaxType.Date when !average => DaxType.Date,
        _ => DaxType.Decimal,
    };

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        if (type == DaxType.Variant)
        {
            Several(values, groups, results);
            return;
        }
        var (sums, counts) = (new double[results.Length], new long[results.Length]);
        var wholes = new long[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            ref readonly var value = ref values[i];
            var group = groups.IsEmpty ? 0 : groups[i];
            if (value.IsBlank || group < 0)
                continue;
            counts[group]++;
            if (value.Kind is ModelValue.WholeKind or ModelValue.MoneyKind)
                wholes[group] += value.Whole;
            else
                sums[group] += Conversion.Number(value, run);
        }
        for (var group = 0; group < results.Length; group++)
            results[group] = Result(type, sums[group], wholes[group], counts[group]);
    }

    static long Units(in ModelValue value) => value.Kind == ModelValue.MoneyKind ? value.Whole : checked(value.Whole * 10000);

    /// <summary>Of values of several types the numbers: the sum has the type that adding them one after the other gives.</summary>
    void Several(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results)
    {
        var counts = new long[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || values[i].Kind is 0 or ModelValue.TextKind or ModelValue.LogicalKind or ModelValue.BinaryKind)
                continue;
            var sum = results[group];
            var (a, b) = (DaxTypes.Of(sum), DaxTypes.Of(values[i]));
            results[group] = counts[group]++ == 0 ? values[i]
                : a == b && a == DaxType.Whole ? ModelValue.Of(sum.Whole + values[i].Whole)
                // Whole numbers join money (measured: SUMX(T, IF(T[Id]>4, T[Cur], IF(T[Id]>2, T[Int], T[Txt]))) is an amount of money).
                : a is DaxType.Currency or DaxType.Whole && b is DaxType.Currency or DaxType.Whole ? ModelValue.OfMoney(Units(sum) + Units(values[i]))
                : a == DaxType.Date || b == DaxType.Date ? ModelValue.OfDate(sum.Number + values[i].Number)
                : ModelValue.Of(sum.Number + values[i].Number);
        }
        for (var group = 0; group < results.Length && average; group++)
        {
            if (counts[group] > 0)
                results[group] = results[group].Kind == ModelValue.MoneyKind ? Result(DaxType.Currency, 0, results[group].Whole, counts[group]) : ModelValue.Of(results[group].Number / counts[group]);
        }
    }

    public override void Make(ColumnStore column, RowSet rows, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var (codes, list) = (column.Codes, rows.List);
        var counts = new long[results.Length];
        if (column.Type is DaxType.Whole or DaxType.Currency)
        {
            var (numbers, sums) = (column.Wholes, new long[results.Length]);
            if (groups.IsEmpty)
            {
                var (sum, count) = (0L, 0L);
                if (list == null)
                {
                    foreach (var code in codes)
                    {
                        sum += numbers[code];
                        count += code == 0 ? 0 : 1;
                    }
                }
                else
                {
                    foreach (var row in rows.Rows)
                    {
                        var code = codes[row];
                        sum += numbers[code];
                        count += code == 0 ? 0 : 1;
                    }
                }
                results[0] = Result(type, 0, sum, count);
                return;
            }
            for (var i = 0; i < groups.Length; i++)
            {
                var group = groups[i];
                if (group < 0)
                    continue;
                var code = codes[list == null ? i : list[i]];
                sums[group] += numbers[code];
                counts[group] += code == 0 ? 0 : 1;
            }
            for (var group = 0; group < results.Length; group++)
                results[group] = Result(type, 0, sums[group], counts[group]);
            return;
        }
        var values = column.Numbers;
        var totals = new double[results.Length];
        for (var i = 0; i < rows.Count; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0)
                continue;
            var code = codes[list == null ? i : list[i]];
            totals[group] += values[code];
            counts[group] += code == 0 ? 0 : 1;
        }
        for (var group = 0; group < results.Length; group++)
            results[group] = Result(type, totals[group], 0, counts[group]);
    }

    ModelValue Result(DaxType type, double sum, long whole, long count)
    {
        if (count == 0)
            return default;
        if (type == DaxType.Whole)
            return ModelValue.Of(whole);
        if (type == DaxType.Currency)
        {
            if (!average)
                return ModelValue.OfMoney(whole);
            // A ten thousandth is halved away from zero.
            var (part, rest) = Math.DivRem(whole, count);
            return ModelValue.OfMoney(Math.Abs(rest) * 2 >= count ? part + Math.Sign(whole) : part);
        }
        var total = sum + whole;
        if (average)
            total /= count;
        return type == DaxType.Date ? ModelValue.OfDate(total) : ModelValue.Of(total);
    }
}

/// <summary>MIN, MAX and what iterates like them; with <paramref name="logical"/> MINA and MAXA, which count true and false as 1 and 0.</summary>
/// <param name="none">
/// Whether what is no number (0/0) counts. Among the rows of a table of the model it does not; of other tables it takes the place of what came before
/// and leaves it to what comes behind (measured: MAXX({1/0,0/0},[Value]) is none, MAXX({0/0,1},[Value]) is 1).
/// </param>
sealed class ExtremeAggregation(bool highest, bool logical = false, bool none = false) : Aggregation
{
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Binary => throw Unfit(highest ? "MAX" : "MIN", values),
        DaxType.Logical when logical => DaxType.Whole,
        DaxType.Logical => throw Unfit(highest ? "MAX" : "MIN", values),
        DaxType.Text when logical => DaxType.Whole,
        DaxType.Blank => DaxType.Whole,
        _ => values,
    };

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        for (var i = 0; i < values.Length; i++)
        {
            var value = values[i];
            var group = groups.IsEmpty ? 0 : groups[i];
            if (value.IsBlank || group < 0)
                continue;
            if (logical && value.Kind is ModelValue.LogicalKind or ModelValue.TextKind)
                value = ModelValue.Of(value.Kind == ModelValue.TextKind ? 0 : value.Whole);
            // Of values of several types only the numbers count (measured).
            if (type == DaxType.Variant && value.Kind is ModelValue.LogicalKind or ModelValue.TextKind || !none && IsNone(value))
                continue;
            ref var best = ref results[group];
            if (best.IsBlank || none && (IsNone(value) || IsNone(best)) || run.Collation.Compare(value, best) is var order && (highest ? order > 0 : order < 0))
                best = value;
        }
    }

    public static bool IsNone(in ModelValue value) => value.Kind == ModelValue.DecimalKind && double.IsNaN(value.Number);

    public override void Make(ColumnStore column, RowSet rows, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        if (logical && column.Type is DaxType.Logical or DaxType.Text)
        {
            base.Make(column, rows, groups, results, type, run);
            return;
        }
        // The codes compared by where their values stand in their order.
        var (codes, list, ranks) = (column.Codes, rows.List, column.Ranks);
        var best = new int[results.Length];
        for (var i = 0; i < rows.Count; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0)
                continue;
            var code = codes[list == null ? i : list[i]];
            if (code == 0)
                continue;
            ref var place = ref best[group];
            if (place == 0 || (highest ? ranks[code] > ranks[place] : ranks[code] < ranks[place]))
                place = code;
        }
        for (var group = 0; group < results.Length; group++)
            results[group] = column.Values[best[group]];
    }
}

/// <summary>What a count counts.</summary>
enum Counted
{
    /// <summary>Values: COUNTA, and COUNT with fewer types.</summary>
    Values,

    /// <summary>Numbers, dates and texts: COUNT.</summary>
    Numbers,

    /// <summary>Blanks and empty texts: COUNTBLANK.</summary>
    Blanks,

    /// <summary>Different values, a blank being one: DISTINCTCOUNT.</summary>
    Different,

    /// <summary>Different values without the blank: DISTINCTCOUNTNOBLANK.</summary>
    DifferentValues,
}

/// <param name="several">Whether the values are of several types.</param>
sealed class CountAggregation(Counted counted, bool several = false) : Aggregation
{
    public override DaxType Type(DaxType values) => counted == Counted.Numbers && values is DaxType.Logical or DaxType.Binary ? throw Unfit("COUNT", values) : DaxType.Whole;

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var counts = new long[results.Length];
        var known = counted is Counted.Different or Counted.DifferentValues ? new HashSet<(int, ModelValue)>(new InGroup(run.Collation)) : null;
        for (var i = 0; i < values.Length; i++)
        {
            ref readonly var value = ref values[i];
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0)
                continue;
            var counts1 = counted switch
            {
                Counted.Blanks => value.IsBlank || value.Kind == ModelValue.TextKind && value.Text.Length == 0,
                Counted.Different => known!.Add((group, value)),
                Counted.DifferentValues => !value.IsBlank && known!.Add((group, value)),
                // Of values of several types COUNTX counts the numbers (measured).
                Counted.Numbers when several => value.Kind is not (0 or ModelValue.TextKind or ModelValue.LogicalKind or ModelValue.BinaryKind),
                _ => !value.IsBlank,
            };
            if (counts1)
                counts[group]++;
        }
        Results(counts, results);
    }

    sealed class InGroup(Collation collation) : IEqualityComparer<(int Group, ModelValue Value)>
    {
        public bool Equals((int Group, ModelValue Value) a, (int Group, ModelValue Value) b) => a.Group == b.Group && collation.Equals(a.Value, b.Value);
        public int GetHashCode((int Group, ModelValue Value) key) => key.Group * 397 ^ collation.GetHashCode(key.Value);
    }

    public override void Make(ColumnStore column, RowSet rows, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var (codes, list, counts) = (column.Codes, rows.List, new long[results.Length]);
        if (counted is Counted.Different or Counted.DifferentValues)
        {
            Different(column, rows, groups, counts);
            Results(counts, results);
            return;
        }
        var empty = counted == Counted.Blanks && column.Type == DaxType.Text ? column.Find(ModelValue.Of("")) : -1;
        for (var i = 0; i < rows.Count; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0)
                continue;
            var code = codes[list == null ? i : list[i]];
            if (counted == Counted.Blanks ? code == 0 || code == empty : code != 0)
                counts[group]++;
        }
        Results(counts, results);
    }

    void Different(ColumnStore column, RowSet rows, ReadOnlySpan<int> groups, long[] counts)
    {
        var (codes, list, width) = (column.Codes, rows.List, column.Values.Length);
        var first = counted == Counted.DifferentValues ? 1 : 0;
        // The row for keys without partner does not count, as it does in COUNTROWS(VALUES(…)) (measured).
        if (groups.IsEmpty)
        {
            var there = ValuesNode.Codes(column, rows, false);
            counts[0] = there.Length - (first == 1 && there.Contains(0) ? 1 : 0);
            return;
        }
        if ((long)width * counts.Length <= Math.Max(1 << 20, 16L * rows.Count))
        {
            var there = new bool[width * counts.Length];
            for (var i = 0; i < rows.Count; i++)
            {
                var (group, code) = (groups[i], codes[list == null ? i : list[i]]);
                if (group < 0 || code < first)
                    continue;
                ref var mark = ref there[group * width + code];
                if (!mark)
                    (mark, counts[group]) = (true, counts[group] + 1);
            }
            return;
        }
        var known = new HashSet<long>(rows.Count);
        for (var i = 0; i < rows.Count; i++)
        {
            var (group, code) = (groups[i], codes[list == null ? i : list[i]]);
            if (group >= 0 && code >= first && known.Add((long)group * width + code))
                counts[group]++;
        }
    }

    /// <summary>A count of nothing is a blank.</summary>
    static void Results(long[] counts, ModelValue[] results)
    {
        for (var group = 0; group < results.Length; group++)
            results[group] = counts[group] == 0 ? default : ModelValue.Of(counts[group]);
    }
}

/// <summary>
/// PRODUCT and PRODUCTX. Over the rows of a table of the model the logarithms are summed, over others the numbers multiplied (measured by the last
/// digits: the product of T[Dec] is -853124.9999999976, that of {1.5, 2, 4} is 12).
/// </summary>
sealed class ProductAggregation(bool logarithms) : Aggregation
{
    public override DaxType Type(DaxType values) => values is DaxType.Text or DaxType.Logical or DaxType.Binary or DaxType.Date ? throw Unfit("PRODUCT", values) : DaxType.Decimal;

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var products = new (double Of, bool Negative, bool Any)[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || values[i].Kind is 0 or ModelValue.TextKind or ModelValue.LogicalKind)
                continue;
            var number = values[i].Number;
            ref var product = ref products[group];
            product = logarithms ? (product.Of + Math.Log(Math.Abs(number)), product.Negative ^ number < 0, true) : (product.Any ? product.Of * number : number, false, true);
        }
        for (var group = 0; group < results.Length; group++)
        {
            var (product, negative, any) = products[group];
            if (any)
                results[group] = ModelValue.Of(!logarithms ? product : negative ? -Math.Exp(product) : Math.Exp(product));
        }
    }
}

/// <summary>An aggregation that needs all numbers of a group at once: a median, a standard deviation.</summary>
sealed class NumbersAggregation(string name, Func<double[], double?> make, Func<DaxType, DaxType>? type = null) : Aggregation
{
    public override DaxType Type(DaxType values) =>
        values is DaxType.Text or DaxType.Logical or DaxType.Binary or DaxType.Variant ? throw Unfit(name, values) : type?.Invoke(values) ?? DaxType.Decimal;

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var lists = new List<double>?[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (!values[i].IsBlank && group >= 0)
                (lists[group] ??= []).Add(values[i].Number);
        }
        for (var group = 0; group < results.Length; group++)
        {
            var result = make(lists[group]?.ToArray() ?? []);
            results[group] = result is not { } number ? default : type switch
            {
                DaxType.Date => ModelValue.OfDate(number),
                DaxType.Currency => Conversion.Money(number),
                _ => ModelValue.Of(number),
            };
        }
    }
}

/// <summary>An aggregation of a column: SUM(Sales[Amount]).</summary>
sealed class AggregateNode : ScalarNode
{
    readonly Aggregation aggregation;
    readonly ColumnStore column;

    public AggregateNode(Aggregation aggregation, ColumnStore column) : base(aggregation.Type(column.Type)) =>
        (this.aggregation, this.column, Reads, Format) = (aggregation, column, Bit(column.Table.Index), aggregation is CountAggregation ? "" : column.Model?.Format ?? "");

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var results = new ModelValue[1];
        aggregation.Make(column, filters.Visible(column.Table), default, results, Type, frame.Run);
        return results[0];
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (block.Varies(this) && block.GroupingOf(column.Table) is { } grouping)
        {
            var results = new ModelValue[grouping.Count];
            if (grouping.Rows.Blank && aggregation is CountAggregation)
            {
                FillOneByOne(block, values);
                return;
            }
            aggregation.Make(column, grouping.Rows, grouping.GroupOf, results, Type, block.Frame.Run);
            grouping.Spread(results, values);
            return;
        }
        base.Fill(block, values);
    }
}

/// <summary>COUNTROWS.</summary>
sealed class CountRowsNode : ScalarNode
{
    readonly TableNode table;

    public CountRowsNode(TableNode table) : base(DaxType.Whole) => this.table = Uses(table);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var count = table is ModelTableNode { CountsBlank: false } whole ? filters.Visible(whole.Table).Count : table.Evaluate(frame, filters).Count;
        return count == 0 ? default : ModelValue.Of((long)count);
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || Counts(table, block) is not { } counts)
        {
            base.Fill(block, values);
            return;
        }
        for (var i = 0; i < counts.Length; i++)
            values[i] = counts[i] == 0 ? default : ModelValue.Of(counts[i]);
    }

    /// <summary>How many rows a table has for each element of a block; null where that is best looked at for each alone.</summary>
    public static long[]? Counts(TableNode table, Block block)
    {
        var counts = new long[block.Count];
        if (table.RowsFor(block) is { } grouping)
        {
            var groups = new long[grouping.Count];
            foreach (var group in grouping.GroupOf)
            {
                if (group >= 0)
                    groups[group]++;
            }
            for (var i = 0; i < counts.Length; i++)
                counts[i] = grouping.Groups[i] < 0 ? 0 : groups[grouping.Groups[i]];
            return counts;
        }
        if (table is ModelTableNode)
            return null;
        var all = table.All(block);
        for (var i = 0; i < counts.Length; i++)
            counts[i] = all.RowsOf(all.Of[i]);
        return counts;
    }
}

/// <summary>An aggregation of what a formula gives for each row of a table: SUMX(Sales, Sales[Qty] * Sales[Price]).</summary>
sealed class IterateNode : ScalarNode
{
    readonly Aggregation aggregation;
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode value;

    public IterateNode(Aggregation aggregation, TableNode table, int place, ScalarNode value) : base(aggregation.Type(value.Type))
    {
        (this.aggregation, this.table, this.place, this.value) = (aggregation, Uses(table), place, Uses(value));
        Format = aggregation is CountAggregation ? "" : value.Format;
        this.WithoutRow(place, table);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var results = new ModelValue[1];
        aggregation.Make(value.Values(RowBlock.Over(frame, filters, place, rows)), default, results, Type, frame.Run);
        return results[0];
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || value.Changes)
        {
            base.Fill(block, values);
            return;
        }
        // Where the value of a row is the same whatever cell it counts for, each row is calculated once.
        var same = !block.Varies(value);
        if (same && table.RowsFor(block) is { } grouping)
        {
            var rows = TableValue.Of(grouping.Rows.Table, grouping.Rows.ToArray(false), block.Filters);
            var each = value.Values(RowBlock.Over(block.Frame, block.Filters, place, rows));
            var results = new ModelValue[grouping.Count];
            aggregation.Make(each, grouping.GroupOf, results, Type, block.Frame.Run);
            grouping.Spread(results, values);
            return;
        }
        if (value.Selects)
        {
            // ALLSELECTED looks at the rows of one table alone.
            base.Fill(block, values);
            return;
        }
        var all = table.All(block);
        if (same)
        {
            var results = new ModelValue[all.Count];
            aggregation.Make(all.Common(block, place, value), all.Owners(), results, Type, block.Frame.Run);
            for (var i = 0; i < block.Count; i++)
                values[i] = results[all.Of[i]];
            return;
        }
        foreach (var (from, to, elements, _, each) in all.Values(block, place, value))
        {
            var results = new ModelValue[to - from];
            aggregation.Make(each, from == 0 ? elements : Array.ConvertAll(elements, e => e - from), results, Type, block.Frame.Run);
            results.CopyTo(values, from);
        }
    }
}

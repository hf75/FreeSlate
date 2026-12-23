using System.Runtime.CompilerServices;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>What a part of a formula sees of the filters it is calculated under.</summary>
/// <param name="Tables">The tables of the model whose rows left to see it looks at, one bit for each of the first 63; the last stands for all others.</param>
/// <param name="Unseen">
/// The columns whose filters make no difference, as others take their place before it looks at any: a measure calculated for each customer does not see
/// which customer was chosen.
/// </param>
/// <param name="Selected">
/// For ALLSELECTED the columns it speaks of: it sees nothing of filters on others, nor of what tells one cell of a query from another. Null for all
/// else.
/// </param>
readonly record struct Sight(ulong Tables, ColumnSet Unseen, ColumnSet? Selected = null)
{
    /// <summary>Whether what a key filters makes a difference.</summary>
    /// <param name="affected">The tables whose rows left to see it makes others.</param>
    /// <param name="alone">
    /// Whether the part is calculated for single elements, each with all its filters: then ALLSELECTED goes from every row at hand to the same rows.
    /// </param>
    public bool Sees(Key key, ulong affected, bool alone) => (Tables & affected) != 0 && !key.IsIn(Unseen)
        && (Selected == null || key.Groups != null || !(alone && key.Shadow != null) && key.Columns.Any(Selected.Contains));
}

/// <summary>A part of a formula as it is calculated: names are resolved, types known, every function has the arguments it takes.</summary>
abstract class Node
{
    /// <summary>Where the part stands in the text of the formula.</summary>
    public int Start, End;

    Sight[] sights = [];

    /// <summary>What it sees of the filters: for some of its parts something else than for others.</summary>
    public ReadOnlySpan<Sight> Sights => sights;

    /// <summary>The tables of the model whose rows left to see it looks at (<see cref="Sight.Tables"/>).</summary>
    public ulong Reads
    {
        get
        {
            var all = 0UL;
            foreach (var sight in sights)
                all |= sight.Tables;
            return all;
        }
        init => See(new Sight(value, ColumnSet.None));
    }

    /// <summary>How many different sights are told apart; more count as one.</summary>
    const int MostSights = 8;

    /// <summary>Adds to what it sees.</summary>
    protected void See(Sight sight)
    {
        if (sight.Tables == 0)
            return;
        for (var i = 0; i < sights.Length; i++)
        {
            var own = sights[i];
            var last = i == MostSights - 1;
            if (!last && !(own.Unseen.Same(sight.Unseen) && (own.Selected == null ? sight.Selected == null : sight.Selected != null && own.Selected.Same(sight.Selected))))
                continue;
            sights = [.. sights];
            sights[i] = new Sight(own.Tables | sight.Tables, own.Unseen.Common(sight.Unseen), own.Selected == null || sight.Selected == null ? null : own.Selected.And(sight.Selected));
            return;
        }
        sights = [.. sights, sight];
    }

    /// <summary>Whether its value depends on the filters it is calculated under.</summary>
    public bool UsesFilters => sights.Length > 0;

    /// <summary>What a part reads that looks at the filters themselves.</summary>
    public const ulong Everything = ~0UL;

    /// <summary>Whether it goes from one table to another over a relationship: which one that is a formula can say (USERELATIONSHIP).</summary>
    public bool Follows;

    /// <summary>Whether it asks for all rows gone over of which the one at hand is one (ALLSELECTED).</summary>
    public bool Selects;

    /// <summary>Whether it is another one each time (RAND).</summary>
    public bool Changes;

    /// <summary>The rows whose columns it reads, one bit for each of the first 63 places a formula has for rows; the last stands for all others.</summary>
    public ulong Rows;

    /// <summary>The variables it reads, in the same way.</summary>
    public ulong Variables;

    /// <summary>
    /// Whether the value is the same wherever and whenever it is calculated. Excel's engine calculates such parts when it reads the formula, which
    /// shows: an error in one of them does not count where another decides.
    /// </summary>
    public bool IsFixed => Reads == 0 && !Follows && !Changes && Rows == 0 && Variables == 0;

    public static ulong Bit(int place) => 1UL << Math.Min(place, 63);

    /// <summary>What it depends on through a part of its own.</summary>
    protected T Uses<T>(T node) where T : Node?
    {
        if (node != null)
            DependOn(node);
        return node;
    }

    internal void DependOn(Node node)
    {
        DependOn(node, sight => sight);
        Rows |= node.Rows;
        Variables |= node.Variables;
    }

    /// <summary>What it depends on through a part that is calculated under other filters, or in a frame of its own: all but the rows and the variables.</summary>
    /// <param name="seen">What the part sees of the filters there are here, from what it sees of its own.</param>
    protected internal void DependOn(Node node, Func<Sight, Sight> seen)
    {
        foreach (var sight in node.sights)
            See(seen(sight));
        Follows |= node.Follows;
        Selects |= node.Selects;
        Changes |= node.Changes;
    }

    /// <summary>What the part rests on, for cells that differ by what they filter; null where nothing is known of it.</summary>
    public virtual Origin? From(Origins all) => null;

    /// <summary>Says where in the formula something went wrong, for a reason found without a place.</summary>
    protected DaxException Placed(DaxException e) => End > Start ? e.At(Start, End - Start) : e;
}

/// <summary>Several parts, for what they depend on together.</summary>
sealed class PartsNode : Node
{
    public PartsNode(IEnumerable<Node?> parts)
    {
        foreach (var part in parts)
            Uses(part);
    }
}

/// <summary>A part that gives one value.</summary>
abstract class ScalarNode(DaxType type) : Node
{
    public readonly DaxType Type = type;

    /// <summary>How the value is shown where nothing else says so: the format of the column or measure it comes from.</summary>
    public string Format = "";

    public abstract ModelValue Evaluate(Frame frame, FilterContext filters);

    /// <summary>
    /// The values for many rows or cells at once. What can be summed in one pass is; without a better way each is calculated by itself. An error in
    /// one is an error here, even where the formula would never have come to it: who asks then goes from one to the next.
    /// </summary>
    public virtual void Fill(Block block, ModelValue[] values)
    {
        if (block.Count == 0)
            return;
        if (!block.Varies(this))
            Array.Fill(values, Evaluate(block.Frame, block.Filters), 0, block.Count);
        else if (!block.Split(this, (part, elements) =>
        {
            var own = new ModelValue[elements.Length];
            Fill(part, own);
            for (var i = 0; i < own.Length; i++)
                values[elements[i]] = own[i];
        }))
            FillOneByOne(block, values);
    }

    /// <summary>What <see cref="Fill"/> gives, calculated for each element by itself.</summary>
    protected void FillOneByOne(Block block, ModelValue[] values)
    {
        var (frame, filtered) = (block.Frame, UsesFilters);
        for (var i = 0; i < block.Count; i++)
        {
            block.MoveTo(i);
            values[i] = Evaluate(frame, filtered ? block.FiltersAt(i) : block.Filters);
            frame.Run.Step();
        }
    }

    /// <summary>
    /// The values for all of a block, where an error is one of its element alone: that has a blank, and the error stands in its place of a list.
    /// </summary>
    public ModelValue[] Values(Block block, DaxException?[] errors)
    {
        var values = new ModelValue[block.Count];
        if (block.Count > 0)
            Part(block, null);
        return values;

        void Part(Block part, int[]? places)
        {
            var own = places == null ? values : new ModelValue[part.Count];
            try
            {
                if (part.Frame.Run.Options.OneByOne && part.Count > 1)
                    FillOneByOne(part, own);
                else
                    Fill(part, own);
            }
            catch (DaxException e) when (e.IsOfOne || e.IsOfMany && part.Count > 1)
            {
                if (part.Count > 1)
                {
                    // Mostly few cells fail: they are looked for by halves. What is too much for all at once may be enough for fewer.
                    var half = part.Count / 2;
                    Half(Enumerable.Range(0, half));
                    Half(Enumerable.Range(half, part.Count - half));
                    return;
                }
                try
                {
                    FillOneByOne(part, own);
                }
                catch (DaxException one) when (one.IsOfOne)
                {
                    (own[0], errors[places?[0] ?? 0]) = (default, one);
                }
            }
            if (places == null)
                return;
            for (var i = 0; i < own.Length; i++)
                values[places[i]] = own[i];

            void Half(IEnumerable<int> elements)
            {
                int[] some = [.. elements];
                Part(part.Take(some), places == null ? some : Array.ConvertAll(some, e => places[e]));
            }
        }
    }

    /// <summary>
    /// How many rows are calculated in one go where more would win nothing: what is left behind on the way stays small then, and the run can be ended
    /// in between.
    /// </summary>
    const int Most = 1 << 16;

    /// <summary>The values for all of a block; where the quick way meets an error, one after the other, as the formula is written.</summary>
    public ModelValue[] Values(Block block)
    {
        var values = new ModelValue[block.Count];
        if (block.Count == 0)
            return values;
        if (block.Count <= Most || UsesFilters)
        {
            Part(block, values);
            return values;
        }
        var part = new ModelValue[Most];
        for (var from = 0; from < values.Length; from += part.Length)
        {
            block.Frame.Run.Step();
            if (values.Length - from < part.Length)
                part = new ModelValue[values.Length - from];
            Part(block.Take([.. Enumerable.Range(from, part.Length)]), part);
            part.CopyTo(values, from);
        }
        return values;

        void Part(Block some, ModelValue[] into)
        {
            try
            {
                if (!some.Frame.Run.Options.OneByOne)
                {
                    Fill(some, into);
                    return;
                }
            }
            catch (DaxException e) when (e.IsOfOne)
            {
            }
            catch (DaxException e) when (e.IsOfMany && some.Count > 1)
            {
                // Too much for all at once may be enough for fewer.
                for (int from = 0, to = some.Count / 2; from < some.Count; (from, to) = (to, some.Count))
                {
                    var half = new ModelValue[to - from];
                    Part(some.Take([.. Enumerable.Range(from, half.Length)]), half);
                    half.CopyTo(into, from);
                }
                return;
            }
            FillOneByOne(some, into);
        }
    }
}

/// <summary>A part that gives a table.</summary>
abstract class TableNode(Schema schema) : Node
{
    public readonly Schema Schema = schema;

    /// <summary>
    /// Whether the filters its rows become join those there are: KEEPFILTERS around the table a function goes over. FILTER hands it on, and
    /// CALCULATETABLE that filters nothing; every other function gives a table without it (measured: with red chosen outside
    /// SUMX(KEEPFILTERS(ALL(Products[Color])), [Total]) is the total of red, SUMX(ADDCOLUMNS(KEEPFILTERS(ALL(Products[Color])), "a", 1), [Total])
    /// that of all colors).
    /// </summary>
    public bool Keeps;

    public abstract TableValue Evaluate(Frame frame, FilterContext filters);

    /// <summary>
    /// The columns of the model by which the rows of a table taken whole were chosen: those of conditions, of an order of which the first are taken, of
    /// the filters outside, and those that formulas of added columns read. Null where it is the rows themselves, as for a condition with a measure, or
    /// where nothing is known. What a group of them filters goes by these (<see cref="RowGroups.Left"/>).
    /// </summary>
    public virtual ColumnSet? Chosen(Frame frame, FilterContext filters) => null;

    /// <summary>
    /// For cells that differ by their filters which of them each row counts for, where the table is made of rows of one of the model and that can be
    /// told in one pass; null where it cannot.
    /// </summary>
    /// <param name="sets">Whether several groups may make up the rows of a cell (<see cref="Grouping.Unions"/>).</param>
    public virtual Grouping? RowsFor(Block block, bool sets = false) => null;

    /// <summary>
    /// The tables for all elements of a block, so that what is calculated for their rows can be calculated for all of them at once. Without a better
    /// way each table is made once for all elements for which it is the same.
    /// </summary>
    public virtual BlockTable All(Block block)
    {
        var parts = new List<(BlockTable, int[])>();
        if (block.Varies(this) && block.Split(this, (part, elements) => parts.Add((All(part), elements))))
            return BlockTable.Joined(Schema, parts, block);
        var (tables, of, count) = (new List<TableValue>(), new int[block.Count], 0L);
        if (!block.Varies(this))
        {
            if (block.Count > 0)
                tables.Add(Evaluate(block.Frame, block.Filters));
        }
        else if (!block.Each(this, (part, elements) =>
        {
            foreach (var element in elements)
                of[element] = tables.Count;
            Add(Evaluate(part.Frame, part.Filters));
        }))
        {
            for (var i = 0; i < of.Length; i++)
            {
                block.MoveTo(i);
                of[i] = i;
                Add(Evaluate(block.Frame, block.FiltersAt(i)));
                block.Frame.Run.Step();
            }
        }
        var starts = new int[tables.Count + 1];
        for (var i = 0; i < tables.Count; i++)
            starts[i + 1] = starts[i] + tables[i].Count;
        return new BlockTable(GenerateNode.Joined(Schema, tables, block.Frame.Run.Collation, true), starts, of);

        void Add(TableValue table)
        {
            tables.Add(table);
            block.Fits(count += table.Count);
        }
    }
}

/// <summary>
/// The places a formula has while it is calculated: for each part that goes over the rows of a table the table and the row it is at, and the
/// variables. Each such part has a place of its own, so that a variable that is calculated late does not move the row of another.
/// </summary>
sealed class Frame(Run run, int rows, int variables)
{
    public readonly Run Run = run;
    public readonly TableValue[] Tables = rows == 0 ? [] : new TableValue[rows];
    public readonly int[] Rows = rows == 0 ? [] : new int[rows];
    public readonly Variable[] Variables = variables == 0 ? [] : new Variable[variables];
}

/// <summary>A variable: calculated when it is first read, under the filters it was written under.</summary>
sealed class Variable
{
    readonly Node? node;
    readonly FilterContext? filters;
    readonly BlockVariable? all;
    readonly int element;

    ModelValue value;
    TableValue? table;
    bool known;

    public Variable(Node node, FilterContext filters) => (this.node, this.filters) = (node, filters);

    /// <summary>What a variable of a block is for one of its elements.</summary>
    public Variable(BlockVariable all, int element) => (this.all, this.element) = (all, element);

    public ModelValue Value(Frame frame)
    {
        if (!known)
            (value, known) = (all != null ? all.At(element, frame) : ((ScalarNode)node!).Evaluate(frame, filters!), true);
        return value;
    }

    public TableValue Table(Frame frame) => table ??= all != null ? all.TableAt(element, frame) : ((TableNode)node!).Evaluate(frame, filters!);

    /// <summary>By what its rows were chosen.</summary>
    public ColumnSet? Chosen(Frame frame) => all != null ? all.ChosenAt(element, frame) : ((TableNode)node!).Chosen(frame, filters!);
}

/// <summary>A formula of its own, with how many places it needs: a measure's, a query's.</summary>
sealed class Body
{
    public Node Root = null!;
    public int Rows, Variables;

    /// <summary>Of a measure its name, as errors tell it.</summary>
    public string Name = "";

    /// <summary>What each ALLSELECTED in it speaks of, but for those in the values of variables (<see cref="RowScope.Forgotten"/>).</summary>
    public ColumnSet Selected = ColumnSet.None;

    public ScalarNode Scalar => (ScalarNode)Root;
}

/// <summary>What one run of a query or of a formula keeps: the model, the limits, the time that NOW gives.</summary>
sealed partial class Run(ModelStore store, DaxOptions options)
{
    public readonly ModelStore Store = store;
    public readonly DaxOptions Options = options;
    public readonly Collation Collation = store.Collation;
    public readonly Culture Culture = store.Collation.Culture;
    public readonly DateTime Now = options.Now ?? DateTime.Now;

    /// <summary>Filters that are the same for the whole run.</summary>
    public readonly Dictionary<Node, IReadOnlyList<ContextFilter>> Constant = [];

    /// <summary>The variables a query defines.</summary>
    public Frame Shared = null!;

    /// <summary>For two columns of which one names the parents of the other's rows the code of each key's parent; null where they lead nowhere (see <see cref="PathNode"/>).</summary>
    public readonly Dictionary<(ColumnStore, ColumnStore), int[]?> Paths = [];

    Random? random;

    public Random Random => random ??= Options.Seed is { } seed ? new Random(seed) : new Random();

    /// <summary>Looks whether the run is to end: after each piece of work that may be a long one.</summary>
    public void Step() => Options.Cancellation.ThrowIfCancellationRequested();

    /// <summary>Refuses tables beyond the limit of the run.</summary>
    public int Fits(long rows)
    {
        Options.Cancellation.ThrowIfCancellationRequested();
        return rows <= Options.MostRows ? (int)rows : throw new DaxException(DaxError.Limit, $"The formula needs a table of more than {Options.MostRows} rows.");
    }

    /// <summary>Refuses formulas that go too deep, before the stack ends.</summary>
    public static void EnoughStack()
    {
        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
            throw new DaxException(DaxError.Limit, "The formula is nested too deeply.");
    }
}

using System.Runtime.CompilerServices;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A part of a formula as it is calculated: names are resolved, types known, every function has the arguments it takes.</summary>
abstract class Node
{
    /// <summary>Where the part stands in the text of the formula.</summary>
    public int Start, End;

    /// <summary>Whether its value depends on the filters it is calculated under.</summary>
    public bool UsesFilters;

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
    public bool IsFixed => !UsesFilters && !Changes && Rows == 0 && Variables == 0;

    public static ulong Bit(int place) => 1UL << Math.Min(place, 63);

    /// <summary>What it depends on through a part of its own.</summary>
    protected T Uses<T>(T node) where T : Node?
    {
        if (node != null)
        {
            UsesFilters |= node.UsesFilters;
            Changes |= node.Changes;
            Rows |= node.Rows;
            Variables |= node.Variables;
        }
        return node;
    }

    /// <summary>Says where in the formula something went wrong, for a reason found without a place.</summary>
    protected DaxException Placed(DaxException e) => End > Start ? e.At(Start, End - Start) : e;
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
        {
            Array.Fill(values, Evaluate(block.Frame, block.Filters), 0, block.Count);
            return;
        }
        FillOneByOne(block, values);
    }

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
        Part(block, null);
        return values;

        void Part(Block part, int[]? places)
        {
            var own = places == null ? values : new ModelValue[part.Count];
            try
            {
                Fill(part, own);
            }
            catch (DaxException e) when (e.Error == DaxError.Value)
            {
                if (part.Count > 1)
                {
                    // Mostly few cells fail: they are looked for by halves.
                    var half = part.Count / 2;
                    Half(Enumerable.Range(0, half));
                    Half(Enumerable.Range(half, part.Count - half));
                    return;
                }
                try
                {
                    FillOneByOne(part, own);
                }
                catch (DaxException one) when (one.Error == DaxError.Value)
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
                Fill(some, into);
            }
            catch (DaxException e) when (e.Error == DaxError.Value)
            {
                FillOneByOne(some, into);
            }
        }
    }
}

/// <summary>A part that gives a table.</summary>
abstract class TableNode(Schema schema) : Node
{
    public readonly Schema Schema = schema;

    public abstract TableValue Evaluate(Frame frame, FilterContext filters);

    /// <summary>
    /// For cells that differ by their filters which of them each row counts for, where the table is made of rows of one of the model and that can be
    /// told in one pass; null where it cannot.
    /// </summary>
    public virtual Grouping? RowsFor(Block block) => null;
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
sealed class Variable(Node node, FilterContext filters)
{
    ModelValue value;
    TableValue? table;
    bool known;

    public Variable(ModelValue value) : this(null!, null!) => (this.value, known) = (value, true);

    public ModelValue Value(Frame frame)
    {
        if (!known)
            (value, known) = (((ScalarNode)node).Evaluate(frame, filters), true);
        return value;
    }

    public TableValue Table(Frame frame) => table ??= ((TableNode)node).Evaluate(frame, filters);
}

/// <summary>A formula of its own, with how many places it needs: a measure's, a query's.</summary>
sealed class Body
{
    public Node Root = null!;
    public int Rows, Variables;

    /// <summary>Of a measure its name, as errors tell it.</summary>
    public string Name = "";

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

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A table of the model of which a row has to be left to see for something to come about.</summary>
/// <param name="Switches">What the formula has said of relationships on the way to where it looks at the table.</param>
/// <param name="Freed">The columns whose filters outside it may have taken away on this way.</param>
sealed record Ground(TableStore Table, Switches? Switches, ColumnSet Freed)
{
    /// <summary>The table with all its rows belong to, as the formula sees it.</summary>
    public Expansion Expansion => Switches == null ? Table.Model.Expand(Table) : Switches.Expand(Table);

    /// <summary>Whether each of its rows that count for a cell has the cell's value in a column.</summary>
    public bool Binds(ColumnStore column) => !Freed.Contains(column) && Expansion.Reaches(column.Table);
}

/// <summary>
/// What a part of a formula rests on. Where no row of any of the grounds is left to see it is the same everywhere, mostly a blank: of all customers
/// with all products and all days only those have to be calculated that a sale has together. An error of a condition goes unnoticed where none has.
/// </summary>
/// <param name="Grounds">None for what is the same for all cells.</param>
/// <param name="Without">The value without any of their rows; null where it is not known. Of a table a blank says that it is empty then.</param>
/// <param name="IsWithin">Whether a table has nothing in columns of the model but what the filters leave to see.</param>
sealed record Origin(Ground[] Grounds, ModelValue? Without = null, bool IsWithin = false)
{
    public bool IsBlank => Without is { IsBlank: true };
}

/// <summary>Finds out what formulas rest on, for cells that differ by their values in some columns.</summary>
/// <param name="frame">Where the formulas are calculated.</param>
/// <param name="filters">The filters common to all cells.</param>
sealed class Origins(Frame frame, FilterContext filters, ColumnStore[] columns)
{
    /// <summary>How many parts of formulas are looked at: measures that name others may lead to the same ones again and again.</summary>
    const int Most = 20_000;

    int steps;

    /// <summary>The columns whose filters the formula may have taken away.</summary>
    ColumnSet freed = ColumnSet.None;

    /// <summary>What the variables of the formula rest on, and their places as bits.</summary>
    Dictionary<int, Origin?> variables = [];
    ulong own;

    /// <summary>The places of the rows gone over, as bits, and those of tables that are within the filters.</summary>
    ulong rows;
    HashSet<int> within = [];

    public Run Run => frame.Run;

    /// <summary>The filters outside, with the relationships as they are where the formula is looked at.</summary>
    public FilterContext Filters => filters;

    /// <summary>What some formulas rest on that all give a blank without it; null where one does not, or nothing is known.</summary>
    public static Ground[]? Of(Frame frame, FilterContext filters, ColumnStore[] columns, IEnumerable<ScalarNode> formulas)
    {
        var all = new Origins(frame, filters, columns);
        var parts = new List<Origin?>();
        foreach (var formula in formulas)
        {
            if (all.Of(formula) is not { IsBlank: true } origin)
                return null;
            parts.Add(origin);
        }
        return Together([.. parts]);
    }

    /// <summary>What a part of a formula rests on; null where it is not known.</summary>
    public Origin? Of(Node node)
    {
        Run.EnoughStack();
        if (node.Changes || ++steps > Most)
            return null;
        if (node.UsesFilters || (node.Variables & own) != 0)
            return node.From(this);
        // It is the same for every cell. Where rows are gone over there is none at hand here, though it may read one without needing it: CALCULATE(5).
        if (node is ScalarNode value && (rows == 0 || node is ConstantNode))
            return Made([], _ => value.Evaluate(frame, filters));
        return node is ScalarNode ? node.From(this) ?? new Origin([]) : new Origin([]);
    }

    /// <summary>A table as the formula sees it: without a row left to see there is none.</summary>
    public Origin At(TableStore table) => new([new Ground(table, filters.Switches, freed)], default(ModelValue), true);

    /// <summary>What a part rests on that is calculated for each row of a table.</summary>
    public Origin? Over(int place, Origin? table, Node node)
    {
        var before = rows;
        rows |= Node.Bit(place);
        if (table is { IsWithin: true })
            within.Add(place);
        var origin = Of(node);
        rows = before;
        return origin;
    }

    /// <summary>Whether the row at a place filters nothing away that the filters outside leave to see.</summary>
    public bool IsWithin(int place) => within.Contains(place);

    /// <summary>What a part rests on that is calculated under other filters.</summary>
    /// <param name="frees">The columns whose filters may go.</param>
    public Origin? Under(FilterContext changed, ColumnSet frees, Node node)
    {
        var before = (filters, freed);
        (filters, freed) = (changed, freed.And(frees));
        var origin = Of(node);
        (filters, freed) = before;
        return origin is { IsWithin: true } && !frees.IsEmpty ? origin with { IsWithin = false } : origin;
    }

    /// <summary>The same for a measure, which has rows and variables of its own.</summary>
    public Origin? Under(Body measure, ColumnSet frees)
    {
        var before = (frame, variables, own, rows, within);
        (frame, variables, own, rows, within) = (new Frame(Run, measure.Rows, measure.Variables), [], 0, 0, []);
        var origin = Under(filters, frees, measure.Root);
        (frame, variables, own, rows, within) = before;
        return origin;
    }

    public void Define((int Place, Node Value)[] defined)
    {
        foreach (var (place, value) in defined)
        {
            variables[place] = Of(value);
            own |= Node.Bit(place);
        }
    }

    public Origin? Variable(int place) => variables.GetValueOrDefault(place);

    /// <summary>What comes of several parts: known where all of them are, and null where it is an error.</summary>
    public Origin? Made(Origin?[] parts, Func<ModelValue[], ModelValue> make)
    {
        if (Open(parts) is not { } open || !Array.TrueForAll(parts, p => p!.Without != null))
            return Open(parts);
        try
        {
            return open with { Without = make(Array.ConvertAll(parts, p => p!.Without!.Value)) };
        }
        catch (DaxException e) when (e.IsOfOne)
        {
            return null;
        }
    }

    /// <summary>What rests on several parts, and is something nobody knows without them.</summary>
    public static Origin? Open(params Origin?[] parts) => Array.Exists(parts, p => p == null) ? null : new Origin(Together(parts));

    static Ground[] Together(Origin?[] parts)
    {
        var all = new List<Ground>();
        foreach (var ground in parts.SelectMany(p => p!.Grounds))
        {
            if (!all.Exists(g => ReferenceEquals(g.Table, ground.Table) && ReferenceEquals(g.Switches, ground.Switches) && g.Freed.Same(ground.Freed)))
                all.Add(ground);
        }
        return [.. all];
    }

    /// <summary>
    /// Several parts of which one that is a blank makes the whole one: of those that are blanks without their grounds the one that leaves the fewest cells.
    /// </summary>
    public Origin? Least(params Origin?[] parts)
    {
        Origin? least = null;
        foreach (var part in parts)
        {
            if (part is { IsBlank: true } && (least == null || Cells(part) < Cells(least)))
                least = part;
        }
        return least;
    }

    /// <summary>For how many cells there may be a row of the grounds, more or less.</summary>
    double Cells(Origin origin)
    {
        var all = 0.0;
        foreach (var ground in origin.Grounds)
        {
            var (bound, others) = (1.0, 1.0);
            foreach (var column in columns)
            {
                if (ground.Binds(column))
                    bound *= column.Values.Length;
                else
                    others *= column.Values.Length;
            }
            all += Math.Min(bound, ground.Table.Rows) * others;
        }
        return all;
    }
}

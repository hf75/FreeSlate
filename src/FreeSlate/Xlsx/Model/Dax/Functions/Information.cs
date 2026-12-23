namespace FreeSlate.Xlsx.Model.Dax;

// What a value is, what is filtered, who asks.
static partial class DaxFunctions
{
    static void AddInformation(Dictionary<string, DaxFunction> all)
    {
        Is("ISBLANK", (value, _) => value.IsBlank);
        Is("ISTEXT", (value, type) => Kind(value, type) == ModelValue.TextKind);
        Is("ISNONTEXT", (value, type) => Kind(value, type) != ModelValue.TextKind);
        Is("ISNUMBER", (value, type) => Kind(value, type) is ModelValue.WholeKind or ModelValue.DecimalKind or ModelValue.MoneyKind or ModelValue.DateKind);
        Is("ISLOGICAL", (value, type) => Kind(value, type) == ModelValue.LogicalKind);
        Is("ISBOOLEAN", (value, type) => Kind(value, type) == ModelValue.LogicalKind, true);
        Is("ISSTRING", (value, type) => Kind(value, type) == ModelValue.TextKind, true);
        Is("ISDATETIME", (value, type) => Kind(value, type) == ModelValue.DateKind, true);
        Is("ISCURRENCY", (value, type) => Kind(value, type) == ModelValue.MoneyKind, true);
        Is("ISDECIMAL", (value, type) => Kind(value, type) == ModelValue.MoneyKind, true);
        Is("ISDOUBLE", (value, type) => Kind(value, type) == ModelValue.DecimalKind, true);
        Is("ISINTEGER", (value, type) => Kind(value, type) == ModelValue.WholeKind, true);
        Is("ISINT64", (value, type) => Kind(value, type) == ModelValue.WholeKind, true);
        Is("ISNUMERIC", (value, type) => Kind(value, type) is ModelValue.WholeKind or ModelValue.DecimalKind or ModelValue.MoneyKind, true);

        all.Special("HASONEVALUE", "a column", (b, call) => new SeenNode(Seen.OneValue, b.Column(call.Arguments[0], "HASONEVALUE"), null));
        all.Special("HASONEFILTER", "a column", (b, call) => new SeenNode(Seen.OneFilter, b.Column(call.Arguments[0], "HASONEFILTER"), null));
        all.Special("ISFILTERED", "a column", (b, call) => Filtered(b, call, Seen.Filtered));
        all.Special("ISCROSSFILTERED", "a column", (b, call) => Filtered(b, call, Seen.CrossFiltered));
        all.Special("ISINSCOPE", "a column", (b, call) => new SeenNode(Seen.InScope, b.Column(call.Arguments[0], "ISINSCOPE"), null), true);

        // Who asks is said by the program that runs the query.
        all.Plain("USERNAME", "", DaxType.Text, (_, run) => ModelValue.Of(run.Options.UserName ?? ""));
        all.Plain("USERPRINCIPALNAME", "", DaxType.Text, (_, run) => ModelValue.Of(run.Options.UserPrincipalName ?? run.Options.UserName ?? ""));
        all.Plain("USEROBJECTID", "", DaxType.Text, (_, run) => ModelValue.Of(run.Options.UserPrincipalName ?? run.Options.UserName ?? ""), true);
        all.Plain("USERCULTURE", "", DaxType.Text, (_, run) => ModelValue.Of(run.Culture.RegionName), true);
        all.Plain("CUSTOMDATA", "", DaxType.Text, (_, run) => run.Options.CustomData is { } data ? ModelValue.Of(data) : default);

        void Is(string name, Func<ModelValue, DaxType, bool> test, bool newer = false) =>
            all.Special(name, "a value", (b, call) => new IsNode(b.Scalar(call.Arguments[0]!), test), newer);
    }

    /// <summary>The kind of a value; of a blank that of what it could be, by the formula.</summary>
    static byte Kind(in ModelValue value, DaxType type) => value.Kind;

    static SeenNode Filtered(Binder b, CallSyntax call, Seen what)
    {
        // A whole table is asked about by newer engines only.
        b.Program.Newer |= call.Arguments[0] is NameSyntax { Column: null };
        if (call.Arguments[0] is NameSyntax { Column: null } name)
            return b.Table(name) is ModelTableNode table ? new SeenNode(what, null, table.Table) : throw Binder.Wrong($"{call.Name} needs a column or a table of the model.", name);
        return new SeenNode(what, b.Column(call.Arguments[0], call.Name), null);
    }
}

/// <summary>ISBLANK, ISTEXT and their kin.</summary>
sealed class IsNode : ScalarNode
{
    readonly ScalarNode value;
    readonly Func<ModelValue, DaxType, bool> test;

    public IsNode(ScalarNode value, Func<ModelValue, DaxType, bool> test) : base(DaxType.Logical) => (this.value, this.test) = (Uses(value), test);

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => ModelValue.Of(test(value.Evaluate(frame, filters), value.Type));

    public override void Fill(Block block, ModelValue[] values)
    {
        value.Fill(block, values);
        for (var i = 0; i < block.Count; i++)
            values[i] = ModelValue.Of(test(values[i], value.Type));
    }

    public override Origin? From(Origins all) => all.Made([all.Of(value)], v => ModelValue.Of(test(v[0], value.Type)));
}

/// <summary>What is asked of the filters on a column.</summary>
enum Seen
{
    OneValue,
    OneFilter,
    Filtered,
    CrossFiltered,
    InScope,
}

/// <summary>HASONEVALUE, HASONEFILTER, ISFILTERED, ISCROSSFILTERED.</summary>
sealed class SeenNode : ScalarNode
{
    readonly Seen what;
    readonly ColumnStore? column;
    readonly TableStore? table;

    public SeenNode(Seen what, ColumnStore? column, TableStore? table) : base(DaxType.Logical) => (this.what, this.column, this.table, Reads) = (what, column, table, Bit((column?.Table ?? table!).Index));

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => ModelValue.Of(what switch
    {
        Seen.OneValue => ValuesNode.Codes(column!, filters.Visible(column!.Table), true).Length == 1,
        Seen.OneFilter => IsFiltered(filters) && FiltersNode.Codes(column!, filters).Length == 1,
        Seen.Filtered => IsFiltered(filters),
        Seen.CrossFiltered => IsCrossFiltered(filters, column?.Table ?? table!),
        _ => IsFiltered(filters) && ValuesNode.Codes(column!, filters.Visible(column!.Table), true).Length == 1,
    });

    /// <summary>All cells filter the same columns; without a row there is no value.</summary>
    public override Origin? From(Origins all) => what switch
    {
        Seen.OneValue or Seen.InScope => all.At(column!.Table) with { Without = ModelValue.Of(false), IsWithin = false },
        Seen.Filtered or Seen.CrossFiltered => new Origin([]),
        _ => null,
    };

    /// <summary>Whether a filter names the column, or one of the table's.</summary>
    bool IsFiltered(FilterContext filters)
    {
        foreach (var filter in filters.Filters)
        {
            foreach (var filtered in filter.Columns)
            {
                if (column != null ? ReferenceEquals(filtered, column) : ReferenceEquals(filtered.Table, table))
                    return true;
            }
        }
        return false;
    }

    /// <summary>Whether a filter reaches the table: one on its own columns, or on a table its rows belong to.</summary>
    static bool IsCrossFiltered(FilterContext filters, TableStore table)
    {
        var tables = new HashSet<TableStore>(filters.Expand(table).Tables);
        if (filters.Switches != null)
        {
            var more = true;
            while (more)
            {
                more = false;
                foreach (var relation in filters.Switches.Both)
                {
                    if (!tables.Contains(relation.To.Table) || tables.Contains(relation.From.Table))
                        continue;
                    tables.UnionWith(filters.Expand(relation.From.Table).Tables);
                    more = true;
                }
            }
        }
        foreach (var filter in filters.Filters)
        {
            foreach (var column in filter.Columns)
            {
                if (tables.Contains(column.Table))
                    return true;
            }
        }
        return false;
    }
}

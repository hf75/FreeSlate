namespace FreeSlate.Xlsx.Model.Dax;

static partial class DaxFunctions
{
    /// <summary>
    /// What stands only in the calculations of a visual, the columns that a query adds to a table WITH VISUAL SHAPE: written from the documentation, the
    /// engine in Excel does not know them.
    /// </summary>
    static void AddVisuals(Dictionary<string, DaxFunction> all)
    {
        const string rest = ", [a axis], [a order_by], [a blanks], [a reset]";
        foreach (var (name, at) in new[] { ("FIRST", 1L), ("LAST", -1L) })
            all.Special(name, "a column" + rest, (b, call) => b.There(new IndexNode(Constant(at), b.Along(call, 1, WindowKind.Part)), () => b.Cell(call)), true, true);
        foreach (var (name, isBack) in new[] { ("PREVIOUS", true), ("NEXT", false) })
        {
            all.Special(name, "a column, [i steps]" + rest, (b, call) =>
            {
                ScalarNode steps = b.IsValue(call, 1) ? b.Scalar(call.Arguments[1]!, DaxType.Whole) : Constant(1);
                return b.There(new OffsetNode(isBack ? new NegativeNode(steps) : steps, b.Along(call, b.IsValue(call, 1) ? 2 : 1, WindowKind.Row)), () => b.Cell(call));
            }, true, true);
        }
        all.Special("RUNNINGSUM", "a column" + rest, (b, call) =>
            b.There(new WindowNode(Constant(1), false, Constant(0), true, b.Along(call, 1, WindowKind.Row)), () => b.Cell(call, "SUM")), true, true);
        // At the beginning there are fewer: the average is that of the cells there are.
        all.Special("MOVINGAVERAGE", "a column, i window_size, [b include_current]" + rest, (b, call) =>
        {
            var size = Literal(call, 1, 1);
            return b.There(Window(b, call, 2, isWith => (isWith ? 1 - size : -size, isWith ? 0 : -1)), () => b.Cell(call, "AVERAGE"));
        }, true, true);
        all.Table("RANGE", "i step, [b include_current]" + rest, (b, call) =>
        {
            var step = Literal(call, 0, long.MinValue);
            return Window(b, call, 1, isWith => step < 0 ? (step, isWith ? 0 : -1) : (isWith ? 0 : 1, step));
        }, true, true);
        foreach (var (name, isUp, isAll) in new[] { ("COLLAPSE", true, false), ("COLLAPSEALL", true, true), ("EXPAND", false, false), ("EXPANDALL", false, true) })
            all.Table(name, "a expression, [a axis], ...", (b, call) => b.Moved(call, isUp, isAll), true);
        foreach (var isWithTotals in new[] { false, true })
            all.Special(isWithTotals ? "LOOKUPWITHTOTALS" : "LOOKUP", "a expression, a column, a value, ...2", (b, call) => b.LookedUp(call, isWithTotals), true);
        all.Special("ISATLEVEL", "a column", (b, call) => new IsAtLevelNode(b.AtHand(call), b.Visual!, b.OnAxis(call.Arguments[0]!, call)), true);

        static ConstantNode Constant(long number) => new(ModelValue.Of(number));

        // Cells before and behind the one at hand, itself among them or not: what follows the number says so with TRUE or FALSE.
        static WindowNode Window(Binder b, CallSyntax call, int at, Func<bool, (long From, long To)> edges)
        {
            var isSaid = call.Arguments.Length > at && call.Arguments[at] is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.TrueFalse } };
            var (from, to) = edges(!isSaid || ((ConstantSyntax)call.Arguments[at]!).Value.Logical);
            return new WindowNode(Constant(from), true, Constant(to), true, b.Along(call, isSaid ? at + 1 : at, WindowKind.Row));
        }

        static long Literal(CallSyntax call, int at, long least) => WindowCall.Number(call.Arguments[at]) is { } number && number >= least ? Math.Max(number, int.MinValue)
            : throw Binder.Wrong($"{call.Name} needs a whole number here{(least == long.MinValue ? "" : $" from {least} on")}, written out.", call.Arguments[at] ?? call);
    }
}

sealed partial class Binder
{
    /// <summary>The visual whose calculation the formula is; null for all others. Without a row a column has the value of the cell there.</summary>
    public Visual? Visual;

    Visual Needed(CallSyntax call) => Visual ?? throw Wrong($"{call.Name} stands only in the calculations of a visual: in a column that a query adds to a table WITH VISUAL SHAPE.", call);

    /// <summary>Whether an argument is there and is a value, and not what may follow it: an axis, ORDERBY, where blanks stand, a reset.</summary>
    public bool IsValue(CallSyntax call, int at) => at < call.Arguments.Length && call.Arguments[at] switch
    {
        null or NameSyntax { Column: not null } => false,
        NameSyntax name => Variable(name.Table!) is ScalarNode,
        CallSyntax inner => !inner.Name.Equals("ORDERBY", StringComparison.OrdinalIgnoreCase),
        _ => true,
    };

    /// <summary>What a formula gives for other cells than those at hand.</summary>
    public CalculateNode There(TableNode cells, Func<ScalarNode> make) => new(new ContextChange(Transition(), [new TableArgument(cells)]), Inside(make));

    /// <summary>The value of the column that is the first argument, or what a function makes of its values.</summary>
    public ScalarNode Cell(CallSyntax call, string? function = null)
    {
        var column = Column(call.Arguments[0], call.Name);
        return function == null ? Cell(column) : Scalar(new CallSyntax(call.Start, call.End, function, call.NameLength, [call.Arguments[0]]));
    }

    static CellNode Cell(ColumnStore column) => new(column);

    /// <summary>The cells of the visual in the order in which a function goes along its axes.</summary>
    /// <param name="from">Behind which arguments of its own the axis, ORDERBY and the rest follow.</param>
    public Arrangement Along(CallSyntax call, int from, WindowKind kind)
    {
        Needed(call);
        var read = WindowCall.Of(this, call, from);
        if ((read.Table ?? read.PartitionBy ?? read.MatchBy) is { } other)
            throw Wrong($"{call.Name} takes an axis, ORDERBY, where blanks stand and a reset here.", other);
        return Along(read, kind);
    }

    Arrangement Along(WindowCall call, WindowKind kind)
    {
        var (visual, sorted) = (Visual!, call.Keys(this));
        var along = visual.Named(Word(call.Axes));
        // What ORDERBY leaves the same comes in the order of the visual, but has one rank.
        if (kind != WindowKind.Rank || sorted.Count == 0)
            sorted.AddRange(Visual.Order(along).Select(o => (o.Key, o.Descending, call.Blanks)));
        var partition = Array.ConvertAll(call.PartitionBy?.Arguments ?? [], p => Summary.Find(this, visual.Cells.Schema, p ?? call.PartitionBy!, "PARTITIONBY") is var found ? (found.Column, found.Source, found.Part) : default);
        var outside = Transition();
        var keys = Keys(visual.Cells, sorted, out var place, out var isDirect);
        return new Arrangement(visual.Cells, place, partition, [.. keys], CellsAtHand(), kind == WindowKind.Rank ? Arrangement.Uniqueness.None : Arrangement.Uniqueness.Sought, outside, isDirect,
            visual.Parts(along, Reset()));

        int Reset()
        {
            switch (call.Reset)
            {
                case null: return 0;
                case NameSyntax { Column: not null } name:
                    // The number of the column among all of its axis; one of an axis that is not gone along parts the cells anyway.
                    var at = OnAxis(name, call.Call);
                    var before = along.TakeWhile(a => a != visual.Columns[at].Axis).ToArray();
                    return before.Length == along.Length ? 0 : before.Sum(a => a.Levels.Sum(l => l.Length)) + visual.Columns.Take(at + 1).Count(c => c.Axis == visual.Columns[at].Axis);
                default:
                    return Word(call.Reset) switch
                    {
                        "NONE" => 0,
                        "HIGHESTPARENT" => 1,
                        "LOWESTPARENT" => -1,
                        _ => (int)Math.Clamp(WindowCall.Number(call.Reset)!.Value, int.MinValue, int.MaxValue),
                    };
            }
        }
    }

    /// <summary>All cells in the order of the table, to find those at hand among them.</summary>
    public Arrangement AtHand(CallSyntax call)
    {
        var cells = Needed(call).Cells;
        Over(cells, out var place, () => 0);
        return new Arrangement(cells, place, [], [], CellsAtHand(), Arrangement.Uniqueness.None, null, false);
    }

    /// <summary>By what the cells at hand are found: the columns of the axes in the rows gone over, those further in first, and else what the filters leave to see of them.</summary>
    RowMatch[] CellsAtHand()
    {
        var matches = new List<RowMatch>();
        var columns = Visual!.Cells.Schema.Columns;
        for (var i = 0; i < columns.Length; i++)
        {
            if (columns[i].Source is not { } source)
                continue;
            var (place, at) = (-1, -1);
            if (Scopes.FirstOrDefault(s => s is { Hidden: false, Open: null } && s.Schema.Find(source) >= 0) is { } scope)
                (place, at, whole) = (scope.Place, scope.Schema.Find(source), true);
            matches.Add(new RowMatch(i, source, null, -1, place, at));
        }
        return [.. matches.Where(m => m.Place >= 0), .. matches.Where(m => m.Place < 0)];
    }

    /// <summary>A column of the axes, as its place among them.</summary>
    public int OnAxis(Syntax syntax, CallSyntax call) => Needed(call).Find(Column(syntax, call.Name)) is >= 0 and var at ? at : throw Wrong($"{call.Name} needs a column of the axes here.", syntax);

    /// <summary>The call that is wanted as a table: whether COLLAPSE([Month], [Quarter]) gives a value or cells its place says.</summary>
    Syntax? wanted;

    /// <summary>COLLAPSE, EXPAND and their ALL: a formula for cells at other levels, or where a table is wanted these cells.</summary>
    public Node Moved(CallSyntax call, bool isUp, bool isAll)
    {
        var visual = Needed(call);
        var isTable = ReferenceEquals(call, wanted) || WindowCall.IsAxis(Word(call.Arguments[0]));
        var rest = call.Arguments[(isTable ? 0 : 1)..];
        var steps = default(ScalarNode);
        int[] columns = [];
        VisualAxis[]? along = null;
        if (rest.Length > 0 && WindowCall.IsAxis(Word(rest[0])))
        {
            if (rest.Length > (isAll ? 1 : 2))
                throw Wrong($"{call.Name} takes nothing more here.", rest[isAll ? 1 : 2]!);
            along = visual.Named(Word(rest[0]));
            steps = isAll ? null : rest.Length > 1 ? Scalar(rest[1]!, DaxType.Whole) : new ConstantNode(ModelValue.Of(1L));
        }
        else if (rest.Length == 0 || isAll)
            throw Wrong($"{call.Name} needs an axis{(isAll ? "" : " or columns of the axes")}.", call);
        else
            columns = Array.ConvertAll(rest, c => OnAxis(c!, call));
        var cells = new LevelNode(AtHand(call), visual, isUp, along, steps, columns);
        return isTable ? cells : There(cells, () => Scalar(call.Arguments[0]!));
    }

    /// <summary>LOOKUP and LOOKUPWITHTOTALS.</summary>
    public CalculateNode LookedUp(CallSyntax call, bool isWithTotals)
    {
        var (visual, arguments, isInferred) = (Needed(call), call.Arguments, false);
        if (!isWithTotals && Word(arguments[^1]) is "EXPLICIT" or "INFERRED")
            (isInferred, arguments) = (Word(arguments[^1]) == "INFERRED", arguments[..^1]);
        if (arguments.Length < 3 || arguments.Length % 2 == 0)
            throw Wrong($"{call.Name} needs for every column the value to look for.", call);
        var given = new List<(int Column, ScalarNode Value)>();
        for (var i = 1; i < arguments.Length; i += 2)
        {
            var (at, value) = (OnAxis(arguments[i]!, call), Scalar(arguments[i + 1]!));
            var column = visual.Columns[at].Column;
            if (!Comparison.Fits(column.Type, value.Type))
                throw Wrong($"A {value.Type.Called()} is not among the values of {column}.", arguments[i + 1]!);
            if (given.Exists(g => g.Column == at))
                throw Wrong($"The column {column} stands here twice.", arguments[i]!);
            given.Add((at, value));
        }
        return There(new PlacesNode(AtHand(call), visual, [.. given], isWithTotals, isInferred), () => Scalar(arguments[0]!));
    }
}

/// <summary>What the cells at hand have in a column: a blank without any, an error where they have different values.</summary>
sealed class CellNode : ScalarNode
{
    readonly ColumnStore column;

    public CellNode(ColumnStore column) : base(column.Type) => (this.column, Format, Reads) = (column, column.Format, Bit(column.Table.Index));

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var codes = ValuesNode.Codes(column, filters.Visible(column.Table), true);
        return codes.Length < 2 ? codes.Length == 0 ? default : column.Values[codes[0]]
            : throw Placed(new DaxException(DaxError.Value, $"Several cells are at hand, and they have different values in {column}: SUM, say, makes one of them."));
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || block.GroupingOf(column.Table, true) is not { } grouping)
        {
            base.Fill(block, values);
            return;
        }
        // For each group one more than the code that its cells have; below zero for different ones.
        var codes = new int[grouping.Count];
        for (var i = 0; i < grouping.GroupOf.Length; i++)
        {
            if (grouping.GroupOf[i] is >= 0 and var group)
                Join(ref codes[group], column.Codes[grouping.Rows[i]] + 1);
        }
        if (grouping.Unions is { } unions)
        {
            codes = Array.ConvertAll(unions.Of(groups =>
            {
                var one = 0;
                foreach (var group in groups)
                    Join(ref one, codes[group]);
                return ModelValue.Of((long)one);
            }), v => (int)v.Whole);
        }
        for (var i = 0; i < grouping.Groups.Length; i++)
        {
            var code = grouping.Groups[i] < 0 ? 0 : codes[grouping.Groups[i]];
            if (code < 0)
            {
                // The one by one way says of which it is an error.
                base.Fill(block, values);
                return;
            }
            values[i] = code == 0 ? default : column.Values[code - 1];
        }

        static void Join(ref int one, int code) => one = one == 0 || one == code ? code : code == 0 ? one : -1;
    }
}

/// <summary>
/// COLLAPSE and EXPAND: the cells that those at hand become some levels up or down. Up it goes level by level to the top, down to the bottom; with columns
/// so far that none of them is there any more, or all are.
/// </summary>
sealed class LevelNode : ArrangedNode
{
    readonly Visual visual;
    readonly bool isUp;
    readonly ScalarNode? steps;

    /// <summary>The axes gone along by their places in the visual, the outermost first; null where columns say how far it goes.</summary>
    readonly int[]? along;

    readonly int[] columns;

    /// <param name="cells">All cells in the order of the table.</param>
    /// <param name="steps">How many levels; null for all.</param>
    public LevelNode(Arrangement cells, Visual visual, bool isUp, VisualAxis[]? along, ScalarNode? steps, int[] columns) : base(cells) =>
        (this.visual, this.isUp, this.along, this.steps, this.columns) = (visual, isUp, along == null ? null : Array.ConvertAll(along, a => Array.IndexOf(visual.Axes, a)), Uses(steps), columns);

    protected override void Find(Arranged all, Frame frame, FilterContext filters, List<int> found)
    {
        var count = steps == null ? int.MaxValue : (int)Math.Clamp(steps.Evaluate(frame, filters).Whole, 0, int.MaxValue);
        var there = new SortedSet<int>();
        foreach (var cell in Arrangement.RowsAtHand(all, frame, filters))
        {
            foreach (var other in visual.Related(cell, Moved(visual.Depths(cell), count)))
                there.Add(other);
        }
        found.AddRange(there);
    }

    int[] Moved(int[] depths, int count)
    {
        depths = [.. depths];
        if (along == null)
        {
            foreach (var (axis, level, _) in columns.Select(c => visual.Columns[c]))
            {
                ref var depth = ref depths[Array.IndexOf(visual.Axes, axis)];
                depth = isUp ? Math.Min(depth, level) : Math.Max(depth, level + 1);
            }
            return depths;
        }
        // Up the innermost axis goes first, down the outermost.
        foreach (var axis in isUp ? along.Reverse() : along)
        {
            var step = Math.Min(count, isUp ? depths[axis] : visual.Axes[axis].Levels.Length - depths[axis]);
            depths[axis] += isUp ? -step : step;
            count -= step;
        }
        return depths;
    }
}

/// <summary>
/// LOOKUP: the cells at a place of the axes that is said by the values of some columns. The other columns have the values of the cell at hand, or none for
/// a total. With INFERRED those have the value that belongs to the ones given which in the whole visual never have two for the same of these.
/// </summary>
sealed class PlacesNode : ArrangedNode
{
    readonly Visual visual;
    readonly (int Column, ScalarNode Value)[] given;
    readonly bool isWithTotals, isInferred;

    /// <summary>The given values that stand together somewhere, and for them those of the other columns that they decide.</summary>
    (TupleIndex Index, int[]?[] Codes)? decided;

    public PlacesNode(Arrangement cells, Visual visual, (int, ScalarNode)[] given, bool isWithTotals, bool isInferred) : base(cells)
    {
        (this.visual, this.given, this.isWithTotals, this.isInferred) = (visual, given, isWithTotals, isInferred);
        foreach (var (_, value) in given)
            Uses(value);
    }

    protected override void Find(Arranged all, Frame frame, FilterContext filters, List<int> found)
    {
        var codes = new int[given.Length];
        for (var i = 0; i < codes.Length; i++)
        {
            var (column, value) = (visual.Columns[given[i].Column].Column, given[i].Value.Evaluate(frame, filters));
            codes[i] = value.IsBlank ? 1 : column.Find(Conversion.To(value, column.Type, frame.Run)) + 1;
            if (codes[i] == 0)
                return;
        }
        var place = new int[visual.Columns.Length];
        var there = new SortedSet<int>();
        // Of totals it is one place, whatever cell is at hand.
        foreach (var cell in isWithTotals ? [-1] : Arrangement.RowsAtHand(all, frame, filters))
        {
            for (var c = 0; c < place.Length; c++)
                place[c] = cell < 0 ? 0 : visual.Codes[c][cell];
            for (var i = 0; i < codes.Length; i++)
                place[given[i].Column] = codes[i];
            if (isInferred)
                Infer(codes, place);
            foreach (var other in visual.At(place))
                there.Add(other);
        }
        found.AddRange(there);
    }

    void Infer(int[] codes, int[] place)
    {
        decided ??= Decided();
        var (index, others) = decided.Value;
        var id = 0;
        for (var i = 0; i < codes.Length; i++)
            id = index.Next(i, id, codes[i]);
        for (var c = 0; c < place.Length && id >= 0; c++)
        {
            if (others[c] is { } own && own[id] > 0)
                place[c] = own[id];
        }
    }

    (TupleIndex, int[]?[]) Decided()
    {
        var own = Array.ConvertAll(given, g => visual.Codes[g.Column]);
        var index = new TupleIndex(own, Array.ConvertAll(given, g => visual.Columns[g.Column].Column.Values.Length + 1), visual.Table.Rows);
        var others = new int[]?[visual.Columns.Length];
        for (var c = 0; c < others.Length; c++)
        {
            if (Array.Exists(given, g => g.Column == c))
                continue;
            var (codes, of, isOne) = (visual.Codes[c], new int[index.Count], true);
            for (var cell = 0; cell < codes.Length && isOne; cell++)
            {
                if (codes[cell] == 0 || Array.Exists(own, o => o[cell] == 0))
                    continue;
                ref var known = ref of[index.Ids[cell]];
                isOne = known == 0 || known == codes[cell];
                known = codes[cell];
            }
            others[c] = isOne ? of : null;
        }
        return (index, others);
    }
}

/// <summary>ISATLEVEL: whether the cells at hand have a column of the axes, and are no totals of it.</summary>
sealed class IsAtLevelNode : ScalarNode
{
    readonly Arrangement cells;
    readonly int[] codes;

    public IsAtLevelNode(Arrangement cells, Visual visual, int column) : base(DaxType.Logical) => (this.cells, codes) = (Uses(cells), visual.Codes[column]);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var there = cells.RowsAtHand(cells.Of(frame, filters), frame, filters);
        return ModelValue.Of(there.Length > 0 && Array.TrueForAll(there, cell => codes[cell] > 0));
    }
}

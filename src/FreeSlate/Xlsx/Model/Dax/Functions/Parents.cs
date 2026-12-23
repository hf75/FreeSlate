namespace FreeSlate.Xlsx.Model.Dax;

// Rows that belong to others of the same table: the way from the topmost one down, as a text with bars (measured, tests/corpus/xlsx/questions/dax/26).
static partial class DaxFunctions
{
    static void AddParents(Dictionary<string, DaxFunction> all)
    {
        all.Special("PATH", "a id, a parent", (b, call) =>
        {
            var (id, parent) = (b.Column(call.Arguments[0], "PATH"), b.Column(call.Arguments[1], "PATH"));
            if (!ReferenceEquals(id.Table, parent.Table))
                throw new DaxException(DaxError.Meaning, "The columns of PATH are of one table.");
            if (id.Type != parent.Type || id.Type is not (DaxType.Whole or DaxType.Text))
                throw new DaxException(DaxError.Meaning, "PATH needs two columns of whole numbers or two of texts.");
            // Without a row at hand the function is an error that IFERROR catches (measured).
            return new PathNode(id, parent, b.HasRow(id) ? b.Scalar(call.Arguments[0]!) : new OnlyValueNode(new ValuesNode(id, Reach.Seen)));
        });
        all.Plain("PATHLENGTH", "s path", DaxType.Whole, (a, _) => a[0].IsBlank ? default : ModelValue.Of(a[0].Text.AsSpan().Count('|') + 1L));
        all.Plain("PATHCONTAINS", "s path, s item", DaxType.Logical, (a, run) =>
        {
            if (a[0].IsBlank || a[1].IsBlank)
                return ModelValue.Of(false);
            foreach (var item in a[0].Text.Split('|'))
            {
                if (run.Collation.Alike(item, a[1].Text))
                    return ModelValue.Of(true);
            }
            return ModelValue.Of(false);
        });
        Item("PATHITEM", false);
        Item("PATHITEMREVERSE", true);
        void Item(string name, bool fromEnd) => all.Special(name, "s path, i position, [a type]", (b, call) =>
        {
            var whole = call.Arguments.Length > 2 && (b.Word(call.Arguments[2]) switch
            {
                "INTEGER" => true,
                "TEXT" => false,
                _ => call.Arguments[2] is ConstantSyntax { Value: { Kind: ModelValue.WholeKind, Whole: 0 or 1 } value } ? value.Whole == 1
                    : throw Binder.Wrong($"{name} gives a TEXT or an INTEGER.", call.Arguments[2]!),
            });
            return new PathItemNode(b.Scalar(call.Arguments[0]!, DaxType.Text), b.Scalar(call.Arguments[1]!, DaxType.Whole), whole, fromEnd);
        });
    }
}

/// <summary>PATH: the keys from the topmost row down to the one at hand. All rows of the table count, whatever is filtered.</summary>
sealed class PathNode : ScalarNode
{
    readonly ColumnStore id, parent;
    readonly ScalarNode own;

    public PathNode(ColumnStore id, ColumnStore parent, ScalarNode own) : base(DaxType.Text) => (this.id, this.parent, this.own) = (id, parent, Uses(own));

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var key = own.Evaluate(frame, filters);
        if (key.IsBlank)
            return default;
        if (!frame.Run.Paths.TryGetValue((id, parent), out var parents))
            frame.Run.Paths[(id, parent)] = parents = Parents();
        if (parents == null)
            throw Placed(new DaxException(DaxError.Value, $"The rows of {id.Table} do not lead to a topmost one: a key in {parent} is not in {id}, one has two parents, or they go round in a ring."));
        var found = new List<string>();
        for (var code = id.Find(key); code > 0; code = parents[code])
            found.Add(Conversion.Text(id.Values[code], frame.Run.Culture));
        found.Reverse();
        var text = string.Join('|', found);
        return text.Length <= DaxFunctions.LongestText ? ModelValue.Of(text) : throw Placed(new DaxException(DaxError.Limit, "The path is too long."));
    }

    /// <summary>For the code of each key that of its parent, 0 for a topmost one; null where one row of the column is wrong: then PATH fails for all (measured).</summary>
    int[]? Parents()
    {
        var parents = new int[id.Values.Length];
        Array.Fill(parents, -1);
        for (var row = 0; row < id.Codes.Length; row++)
        {
            var (code, above) = (id.Codes[row], parent.Codes[row]);
            if (code == 0)
                continue;
            var to = above == 0 ? 0 : id.Find(parent.Values[above]);
            // Twins may stand with the same parent.
            if (to < 0 || parents[code] >= 0 && parents[code] != to)
                return null;
            parents[code] = to;
        }
        // From every key the way has to end: those that are known to end are marked.
        var ends = new bool[parents.Length];
        ends[0] = true;
        for (var start = 1; start < parents.Length; start++)
        {
            var steps = 0;
            for (var code = start; code >= 0 && !ends[code]; code = parents[code])
            {
                if (++steps > parents.Length)
                    return null;
            }
            for (var code = start; code >= 0 && !ends[code]; code = parents[code])
                ends[code] = true;
        }
        return parents;
    }
}

/// <summary>PATHITEM and PATHITEMREVERSE: a key of a path by its place, counted from 1.</summary>
sealed class PathItemNode : ScalarNode
{
    readonly ScalarNode path, position;
    readonly bool whole, fromEnd;

    public PathItemNode(ScalarNode path, ScalarNode position, bool whole, bool fromEnd) : base(whole ? DaxType.Whole : DaxType.Text) =>
        (this.path, this.position, this.whole, this.fromEnd) = (Uses(path), Uses(position), whole, fromEnd);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var (text, place) = (path.Evaluate(frame, filters), position.Evaluate(frame, filters).Whole);
        if (text.IsBlank)
            return default;
        var items = text.Text.Split('|');
        if (place < 1 || place > items.Length)
            return default;
        var item = ModelValue.Of(items[fromEnd ? items.Length - place : place - 1]);
        try
        {
            return whole ? Conversion.To(item, DaxType.Whole, frame.Run) : item;
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }
}

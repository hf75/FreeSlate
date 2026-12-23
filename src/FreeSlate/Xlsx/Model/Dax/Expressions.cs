namespace FreeSlate.Xlsx.Model.Dax;

sealed class ConstantNode(ModelValue value, DaxType type) : ScalarNode(type)
{
    public readonly ModelValue Value = value;

    public ConstantNode(ModelValue value) : this(value, DaxTypes.Of(value)) { }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => Value;
}

/// <summary>The value of a column in the row a function is at.</summary>
sealed class ColumnNode : ScalarNode
{
    public readonly int Place, Column;
    public readonly ColumnInfo Info;

    public ColumnNode(int place, int column, ColumnInfo info) : base(info.Type)
    {
        (Place, Column, Info, Format) = (place, column, info, info.Format);
        Rows = Bit(place);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => frame.Tables[Place].Columns[Column][frame.Rows[Place]];

    public override void Fill(Block block, ModelValue[] values)
    {
        var vector = block.Frame.Tables[Place].Columns[Column];
        if (block.Has(Place))
            vector.Read(block.RowsOf(Place), values.AsSpan(0, block.Count));
        else
            Array.Fill(values, vector[block.Frame.Rows[Place]], 0, block.Count);
    }
}

/// <summary>A column of the table that the table of the row belongs to: RELATED.</summary>
sealed class RelatedNode : ScalarNode
{
    readonly int place, part;
    readonly ColumnStore column;

    public RelatedNode(int place, int part, ColumnStore column) : base(column.Type)
    {
        (this.place, this.part, this.column, Format) = (place, part, column, column.Model?.Format ?? "");
        (Rows, Follows) = (Bit(place), true);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = frame.Tables[place].Parts[part];
        var expansion = rows.Expansion;
        return expansion.Reaches(column.Table) ? column.Value(expansion.RowIn(column.Table, rows[frame.Rows[place]])) : default;
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Has(place))
        {
            base.Fill(block, values);
            return;
        }
        var rows = block.Frame.Tables[place].Parts[part];
        var expansion = rows.Expansion;
        if (!expansion.Reaches(column.Table))
        {
            Array.Clear(values, 0, block.Count);
            return;
        }
        // For many rows the way is gone once for each key, for few once for each row.
        var (own, reader) = (block.RowsOf(place), block.Count > column.Table.Rows ? new CodeReader(expansion, column) : null);
        for (var i = 0; i < block.Count; i++)
        {
            var row = rows[own == null ? i : own[i]];
            values[i] = reader != null ? column.Values[reader[row]] : column.Value(expansion.RowIn(column.Table, row));
        }
    }
}

sealed class VariableNode : ScalarNode
{
    readonly int place;
    readonly bool shared;

    /// <param name="shared">Whether the query defines it, for all its formulas.</param>
    public VariableNode(int place, ScalarNode value, bool shared) : base(value.Type)
    {
        (this.place, this.shared, Format, Changes) = (place, shared, value.Format, value.Changes);
        if (!shared)
            Variables = Bit(place);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var own = shared ? frame.Run.Shared : frame;
        return own.Variables[place].Value(own);
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (shared || block.Variable(place) is not { } variable)
        {
            Array.Fill(values, Evaluate(block.Frame, block.Filters), 0, block.Count);
            return;
        }
        variable.CopyTo(block, values);
    }

    public override Origin? From(Origins all) => all.Variable(place);
}

sealed class VariableTableNode : TableNode
{
    readonly int place;
    readonly bool shared;

    public VariableTableNode(int place, TableNode value, bool shared) : base(value.Schema)
    {
        (this.place, this.shared, Changes) = (place, shared, value.Changes);
        if (!shared)
            Variables = Bit(place);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var own = shared ? frame.Run.Shared : frame;
        return own.Variables[place].Table(own);
    }

    public override ColumnSet? Chosen(Frame frame, FilterContext filters)
    {
        var own = shared ? frame.Run.Shared : frame;
        return own.Variables[place].Chosen(own);
    }

    public override BlockTable All(Block block) => !shared && block.Variable(place) is { } variable ? variable.For(block) : base.All(block);

    public override Origin? From(Origins all) => all.Variable(place);
}

/// <summary>VAR … RETURN a value.</summary>
sealed class LetNode : ScalarNode
{
    readonly (int Place, Node Value)[] variables;
    readonly ScalarNode body;

    public LetNode((int Place, Node Value)[] variables, ScalarNode body) : base(body.Type)
    {
        (this.variables, this.body, Format) = (variables, body, body.Format);
        LetTableNode.Depend(this, variables, body);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        foreach (var (place, value) in variables)
            frame.Variables[place] = new Variable(value, filters);
        return body.Evaluate(frame, filters);
    }

    public override void Fill(Block block, ModelValue[] values) => body.Fill(Within(block, variables), values);

    public override Origin? From(Origins all)
    {
        all.Define(variables);
        return all.Of(body);
    }

    /// <summary>The block for what stands behind RETURN: one of its own, as the variables are not those of the block outside.</summary>
    public static Block Within(Block block, (int Place, Node Value)[] variables)
    {
        var inner = block.With(block.Frame, block.Filters, block.Keys, true);
        foreach (var (place, value) in variables)
        {
            if (inner.Varies(value))
                inner.Add(place, new BlockVariable(inner, value));
            else
                inner.Frame.Variables[place] = new Variable(value, inner.Filters);
        }
        return inner;
    }
}

/// <summary>VAR … RETURN a table.</summary>
sealed class LetTableNode : TableNode
{
    readonly (int Place, Node Value)[] variables;
    readonly TableNode body;

    public LetTableNode((int Place, Node Value)[] variables, TableNode body) : base(body.Schema)
    {
        (this.variables, this.body) = (variables, body);
        Depend(this, variables, body);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        foreach (var (place, value) in variables)
            frame.Variables[place] = new Variable(value, filters);
        return body.Evaluate(frame, filters);
    }

    public override BlockTable All(Block block) => block.Varies(this) ? body.All(LetNode.Within(block, variables)) : base.All(block);

    public override Origin? From(Origins all)
    {
        all.Define(variables);
        return all.Of(body);
    }

    public override ColumnSet? Chosen(Frame frame, FilterContext filters)
    {
        foreach (var (place, value) in variables)
            frame.Variables[place] = new Variable(value, filters);
        return body.Chosen(frame, filters);
    }

    /// <summary>What a part depends on that defines variables: all they and the body do, but not the variables themselves.</summary>
    internal static void Depend(Node node, (int Place, Node Value)[] variables, Node body)
    {
        var own = 0UL;
        foreach (var (place, value) in variables)
        {
            Add(value);
            // The last bit stands for many.
            if (place < 63)
                own |= Bit(place);
        }
        Add(body);
        node.Variables &= ~own;

        void Add(Node part) => node.DependOn(part);
    }
}

/// <summary>+, -, *, / and ^ in a row, from left to right.</summary>
sealed class ReckonNode : ScalarNode
{
    readonly ScalarNode first;
    readonly (Operator Op, ScalarNode Operand, DaxType Type)[] rest;
    bool cuts;

    /// <summary>
    /// Says of a formula that an aggregation has for the rows of a table of the model, where it does nothing but reckon with their columns, that
    /// money divided loses what is smaller than a ten thousandth: Excel leaves these to the part of its engine that holds the columns, and that does
    /// not round (measured: SUMX(T, T[Cur] / 2) takes 99999.9999 / 2 for 49999.9999, in ADDCOLUMNS it is 50000).
    /// </summary>
    public static void Cut(ScalarNode node)
    {
        if (!Plain(node))
            return;
        Mark(node);

        static bool Plain(ScalarNode node) => node is ColumnNode or RelatedNode or ConstantNode || node is ReckonNode sum && Plain(sum.first) && Array.TrueForAll(sum.rest, r => Plain(r.Operand));

        static void Mark(ScalarNode node)
        {
            if (node is not ReckonNode sum)
                return;
            sum.cuts = true;
            Mark(sum.first);
            foreach (var (_, operand, _) in sum.rest)
                Mark(operand);
        }
    }

    public ReckonNode(ScalarNode first, (Operator Op, ScalarNode Operand)[] rest) : this(first, Typed(first.Type, rest)) { }

    ReckonNode(ScalarNode first, (Operator Op, ScalarNode Operand, DaxType Type)[] rest) : base(rest[^1].Type)
    {
        (this.first, this.rest) = (Uses(first), rest);
        var format = first.Format;
        foreach (var (op, operand, _) in rest)
        {
            Uses(operand);
            format = op is Operator.Add or Operator.Subtract ? format.Length > 0 ? format : operand.Format : "";
        }
        Format = format;
    }

    static (Operator, ScalarNode, DaxType)[] Typed(DaxType type, (Operator Op, ScalarNode Operand)[] rest)
    {
        var typed = new (Operator, ScalarNode, DaxType)[rest.Length];
        for (var i = 0; i < rest.Length; i++)
            typed[i] = (rest[i].Op, rest[i].Operand, type = Reckoning.Type(rest[i].Op, type, rest[i].Operand.Type));
        return typed;
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var value = first.Evaluate(frame, filters);
        foreach (var (op, operand, type) in rest)
        {
            // Nothing times or divided by something is nothing, whatever that is (measured: BLANK() * "a").
            if (value.IsBlank && op is Operator.Multiply or Operator.Divide)
            {
                value = default;
                continue;
            }
            var other = operand.Evaluate(frame, filters);
            try
            {
                value = Reckoning.Calculate(op, value, other, type, frame.Run, cuts);
            }
            catch (DaxException e)
            {
                throw Placed(e);
            }
        }
        return value;
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        first.Fill(block, values);
        var others = new ModelValue[block.Count];
        foreach (var (op, operand, type) in rest)
        {
            operand.Fill(block, others);
            try
            {
                for (var i = 0; i < block.Count; i++)
                    values[i] = Reckoning.Calculate(op, values[i], others[i], type, block.Frame.Run, cuts);
            }
            catch (DaxException e)
            {
                throw Placed(e);
            }
        }
    }

    public override Origin? From(Origins all)
    {
        var whole = all.Of(first);
        foreach (var (op, operand, type) in rest)
        {
            var other = all.Of(operand);
            whole = op switch
            {
                Operator.Multiply when all.Least(whole, other) is { } nothing => nothing,
                Operator.Divide when whole is { IsBlank: true } => whole,
                _ => all.Made([whole, other], v => Reckoning.Calculate(op, v[0], v[1], type, all.Run, cuts)),
            };
        }
        return whole;
    }
}

/// <summary>A sign before a value.</summary>
sealed class NegativeNode : ScalarNode
{
    readonly ScalarNode operand;

    public NegativeNode(ScalarNode operand) : base(Reckoning.NegativeType(operand.Type)) => (this.operand, Format) = (Uses(operand), operand.Format);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        try
        {
            return Reckoning.Negative(operand.Evaluate(frame, filters), Type, frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        operand.Fill(block, values);
        try
        {
            for (var i = 0; i < block.Count; i++)
                values[i] = Reckoning.Negative(values[i], Type, block.Frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override Origin? From(Origins all) => all.Made([all.Of(operand)], v => Reckoning.Negative(v[0], Type, all.Run));
}

/// <summary>Values joined to a text by &amp;.</summary>
sealed class JoinNode : ScalarNode
{
    readonly ScalarNode[] parts;

    public JoinNode(ScalarNode[] parts) : base(DaxType.Text)
    {
        this.parts = parts;
        foreach (var part in parts)
            Uses(part);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var texts = new string[parts.Length];
        var any = false;
        for (var i = 0; i < parts.Length; i++)
        {
            var value = parts[i].Evaluate(frame, filters);
            any |= !value.IsBlank;
            texts[i] = Conversion.Text(value, frame.Run.Culture);
        }
        // Blanks joined are a blank; one with a text is the text (measured).
        return any ? ModelValue.Of(string.Concat(texts)) : default;
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        var columns = Array.ConvertAll(parts, part =>
        {
            var filled = new ModelValue[block.Count];
            part.Fill(block, filled);
            return filled;
        });
        var texts = new string[parts.Length];
        for (var i = 0; i < block.Count; i++)
        {
            var any = false;
            for (var k = 0; k < texts.Length; k++)
            {
                any |= !columns[k][i].IsBlank;
                texts[k] = Conversion.Text(columns[k][i], block.Frame.Run.Culture);
            }
            values[i] = any ? ModelValue.Of(string.Concat(texts)) : default;
        }
    }

    public override Origin? From(Origins all) => all.Made(Array.ConvertAll(parts, all.Of),
        v => Array.TrueForAll(v, one => one.IsBlank) ? default : ModelValue.Of(string.Concat(v.Select(one => Conversion.Text(one, all.Run.Culture)))));
}

/// <summary>=, &lt;&gt;, &lt;, &gt; and the like, and ==, which tells a blank from zero.</summary>
sealed class CompareNode : ScalarNode
{
    readonly Operator op;
    readonly ScalarNode left, right;

    /// <summary>
    /// Whether texts are the same only where they would be one value of a column: so = and &lt;&gt; compare a column of the model with a text that is
    /// the same everywhere (measured: Words[Word] = "Straße" does not find "strasse", Words[Word] &amp; "" = "Straße" does).
    /// </summary>
    readonly bool strict;

    public CompareNode(Operator op, ScalarNode left, ScalarNode right) : base(DaxType.Logical)
    {
        (this.op, this.left, this.right) = (op, Uses(left), Uses(right));
        strict = op is Operator.Equal or Operator.NotEqual && (IsOfModel(left) && right.IsFixed || IsOfModel(right) && left.IsFixed);
    }

    public static bool IsOfModel(ScalarNode node) => node is ColumnNode { Type: DaxType.Text, Info.Source: not null };

    /// <summary>Whether it compares a column of the model with what is the same everywhere: such conditions are looked at first.</summary>
    public bool IsPlain => left is ColumnNode { Info.Source: not null } && right.IsFixed || right is ColumnNode { Info.Source: not null } && left.IsFixed;

    ModelValue Holds(in ModelValue a, in ModelValue b, Collation collation) =>
        ModelValue.Of(strict && a.Kind == ModelValue.TextKind && b.Kind == ModelValue.TextKind ? collation.Equals(a.Text, b.Text) == (op == Operator.Equal) : Comparison.Holds(op, a, b, collation));

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        try
        {
            return Holds(left.Evaluate(frame, filters), right.Evaluate(frame, filters), frame.Run.Collation);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        // A column with few different values against one value: each of them is compared once.
        if (left is ColumnNode column && block.Has(column.Place) && !block.Varies(right) && block.Frame.Tables[column.Place].Columns[column.Column] is { Source: { } source } vector
            && source.Values.Length < block.Count)
        {
            var other = right.Evaluate(block.Frame, block.Filters);
            var known = new ModelValue[source.Values.Length];
            var rows = block.RowsOf(column.Place);
            for (var i = 0; i < block.Count; i++)
            {
                ref var value = ref known[vector.Code(rows == null ? i : rows[i])];
                if (value.IsBlank)
                    value = Holds(vector[rows == null ? i : rows[i]], other, block.Frame.Run.Collation);
                values[i] = value;
            }
            return;
        }
        left.Fill(block, values);
        var others = new ModelValue[block.Count];
        right.Fill(block, others);
        var collation = block.Frame.Run.Collation;
        for (var i = 0; i < block.Count; i++)
            values[i] = Holds(values[i], others[i], collation);
    }

    public override Origin? From(Origins all) => all.Made([all.Of(left), all.Of(right)], v => Holds(v[0], v[1], all.Run.Collation));
}

/// <summary>
/// &amp;&amp; and ||. What is the same everywhere is looked at first, and where one of these parts decides, an error in another does not count (measured:
/// "a" || TRUE() is TRUE, "a" &amp;&amp; BLANK() is FALSE). Of the others all are calculated: an error in one is an error of the whole, whatever the
/// first says (measured: with a W of 3 and an S of "a" both One[W] = 4 &amp;&amp; VALUE(One[S]) = 1 and One[W] = 3 || VALUE(One[S]) = 1 are errors).
/// </summary>
sealed class ConditionsNode : ScalarNode
{
    readonly bool all;
    readonly ScalarNode[] parts;
    Plan? plan;

    public ConditionsNode(bool all, ScalarNode[] parts) : base(DaxType.Logical)
    {
        (this.all, this.parts) = (all, parts);
        foreach (var part in parts)
            Uses(part);
    }

    /// <summary>What is left to calculate once the parts that are the same everywhere are: a value, an error, or the other parts.</summary>
    sealed record Plan(ModelValue Value, DaxException? Error, ScalarNode[]? Open)
    {
        /// <summary>The run it was made for: in another it may be another time, or another user who asks.</summary>
        public Run? Run { get; init; }
    }

    Plan Known(Frame frame, FilterContext filters)
    {
        if (plan is { } made && ReferenceEquals(made.Run, frame.Run))
            return made;
        var known = At(0);
        for (var i = 1; i < parts.Length; i++)
        {
            var next = At(i);
            if (known.Open == null && known.Error == null)
            {
                // The first decides, or it is the second as it is: a blank too, if it comes from a text (measured: TRUE() && "" is a blank,
                // TRUE() && BLANK() is FALSE).
                known = known.Value.Logical != all ? new Plan(ModelValue.Of(!all), null, null)
                    : next.Open == null && next.Error == null && next.Value.IsBlank && parts[i].Type != DaxType.Text ? next with { Value = ModelValue.Of(false) }
                    : next;
            }
            else if (next.Open == null && next.Error == null)
                known = next.Value.Logical != all ? new Plan(ModelValue.Of(!all), null, null) : known;
            else if (known.Open != null)
                known = known with { Open = [.. known.Open, parts[i]] };
        }
        return plan = known with { Run = frame.Run };

        Plan At(int i)
        {
            if (!parts[i].IsFixed)
                return new Plan(default, null, [parts[i]]);
            try
            {
                return new Plan(Conversion.Logical(parts[i].Evaluate(frame, filters), frame.Run), null, null);
            }
            catch (DaxException e) when (e.Error == DaxError.Value)
            {
                return new Plan(default, Placed(e), null);
            }
        }
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var known = Known(frame, filters);
        if (known.Error != null)
            throw known.Error;
        if (known.Open == null)
            return known.Value;
        var holds = all;
        foreach (var part in known.Open)
        {
            ModelValue value;
            try
            {
                value = Conversion.Logical(part.Evaluate(frame, filters), frame.Run);
            }
            catch (DaxException e)
            {
                throw Placed(e);
            }
            // One part alone gives its value as it is, a blank too (measured: TRUE() && T[Log]); of several a blank one is FALSE.
            if (known.Open.Length == 1)
                return value;
            if (value.Logical != all)
                holds = !all;
        }
        return ModelValue.Of(holds);
    }

    /// <summary>
    /// The conditions by which rows are chosen one after the other: those that &amp;&amp; joins, each of which is looked at only for the rows the ones
    /// before have left (measured: FILTER(T, T[Id] = 7 &amp;&amp; VALUE(T[Txt]) = 12) gives a row although other texts are no numbers).
    /// </summary>
    /// <param name="sorted">
    /// Whether the rows are those of a table of the model: then what compares a column with a value comes first, wherever it stands (measured:
    /// VALUE(T[Txt]) = 12 &amp;&amp; T[Id] = 7 is no error, for a table a formula made it is).
    /// </param>
    public static ScalarNode[] InTurn(ScalarNode condition, bool sorted, Frame frame, FilterContext filters)
    {
        if (condition is not ConditionsNode { all: true } conditions || conditions.Known(frame, filters) is not { Error: null, Open: { Length: > 1 } open })
            return [condition];
        var parts = open.SelectMany(part => InTurn(part, sorted, frame, filters));
        return [.. sorted ? parts.OrderBy(p => p is CompareNode { IsPlain: true } ? 0 : 1) : parts];
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || Known(block.Frame, block.Filters) is not { Error: null, Open: { } parts })
        {
            base.Fill(block, values);
            return;
        }
        if (parts.Length == 1)
        {
            parts[0].Fill(block, values);
            for (var i = 0; i < block.Count; i++)
                values[i] = Conversion.Logical(values[i], block.Frame.Run);
            return;
        }
        var holds = new bool[block.Count];
        Array.Fill(holds, all);
        foreach (var part in parts)
        {
            part.Fill(block, values);
            for (var i = 0; i < holds.Length; i++)
            {
                if (Conversion.Logical(values[i], block.Frame.Run).Logical != all)
                    holds[i] = !all;
            }
        }
        for (var i = 0; i < holds.Length; i++)
            values[i] = ModelValue.Of(holds[i]);
    }

    public override Origin? From(Origins all) => all.Made(Array.ConvertAll(parts, all.Of),
        v => ModelValue.Of(this.all ? Array.TrueForAll(v, one => Conversion.Logical(one, all.Run).Logical) : Array.Exists(v, one => Conversion.Logical(one, all.Run).Logical)));
}

sealed class NotNode : ScalarNode
{
    readonly ScalarNode operand;

    public NotNode(ScalarNode operand) : base(DaxType.Logical) => this.operand = Uses(operand);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        try
        {
            return ModelValue.Of(!Conversion.Logical(operand.Evaluate(frame, filters), frame.Run).Logical);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        operand.Fill(block, values);
        try
        {
            for (var i = 0; i < block.Count; i++)
                values[i] = ModelValue.Of(!Conversion.Logical(values[i], block.Frame.Run).Logical);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override Origin? From(Origins all) => all.Made([all.Of(operand)], v => ModelValue.Of(!Conversion.Logical(v[0], all.Run).Logical));
}

/// <summary>A value of another type: what a function or a table's column asks for.</summary>
sealed class ConvertNode : ScalarNode
{
    readonly ScalarNode operand;

    ConvertNode(ScalarNode operand, DaxType type) : base(type) => (this.operand, Format, Start, End) = (Uses(operand), operand.Format, operand.Start, operand.End);

    /// <summary>The part itself where it has the type.</summary>
    public static ScalarNode To(ScalarNode node, DaxType type) =>
        node.Type == type || type == DaxType.Variant ? node
        : node is ConstantNode { Value.IsBlank: true } blank ? new ConstantNode(blank.Value, type) { Start = node.Start, End = node.End }
        : new ConvertNode(node, type);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        try
        {
            return Conversion.To(operand.Evaluate(frame, filters), Type, frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        operand.Fill(block, values);
        try
        {
            for (var i = 0; i < block.Count; i++)
                values[i] = Conversion.To(values[i], Type, block.Frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override Origin? From(Origins all) => all.Made([all.Of(operand)], v => Conversion.To(v[0], Type, all.Run));
}

/// <summary>value IN table: whether a row of the table has the values; a blank is found only as a blank.</summary>
sealed class InNode : ScalarNode
{
    readonly ScalarNode[] values;
    readonly TableNode table;

    /// <summary>For each value whether it is one of a column of the model beside texts that are the same everywhere (see <see cref="CompareNode"/>).</summary>
    readonly bool[] strict;

    public InNode(ScalarNode[] values, TableNode table) : base(DaxType.Logical)
    {
        (this.values, this.table) = (values, Uses(table));
        foreach (var value in values)
            Uses(value);
        strict = Array.ConvertAll(values, v => table.IsFixed && CompareNode.IsOfModel(v));
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var sought = Array.ConvertAll(values, v => v.Evaluate(frame, filters));
        var rows = table.Evaluate(frame, filters);
        for (var row = 0; row < rows.Count; row++)
        {
            var found = true;
            for (var i = 0; i < sought.Length && found; i++)
                found = Comparison.Identical(sought[i], rows.Columns[i][row], frame.Run.Collation, strict[i]);
            if (found)
                return ModelValue.Of(true);
        }
        return ModelValue.Of(false);
    }

    public override void Fill(Block block, ModelValue[] results)
    {
        if (block.Varies(table) || !block.Varies(this))
        {
            base.Fill(block, results);
            return;
        }
        // The same table for all: its rows are looked up, not gone through.
        var rows = table.Evaluate(block.Frame, block.Filters);
        var collation = block.Frame.Run.Collation;
        var known = new HashSet<ModelValue[]>(new RowComparer(collation));
        for (var row = 0; row < rows.Count; row++)
            known.Add(Key(c => rows.Columns[c][row]));
        var columns = Array.ConvertAll(values, v =>
        {
            var filled = new ModelValue[block.Count];
            v.Fill(block, filled);
            return filled;
        });
        for (var i = 0; i < block.Count; i++)
            results[i] = ModelValue.Of(known.Contains(Key(c => columns[c][i])));

        ModelValue[] Key(Func<int, ModelValue> value)
        {
            var key = new ModelValue[strict.Length];
            for (var c = 0; c < key.Length; c++)
                key[c] = strict[c] ? Comparison.Plain(value(c)) : collation.Key(Comparison.Plain(value(c)));
            return key;
        }
    }
}

/// <summary>Rows of values that are the same.</summary>
sealed class RowComparer(Collation collation) : IEqualityComparer<ModelValue[]>
{
    public bool Equals(ModelValue[]? a, ModelValue[]? b)
    {
        for (var i = 0; i < a!.Length; i++)
        {
            if (!collation.Equals(a[i], b![i]))
                return false;
        }
        return true;
    }

    public int GetHashCode(ModelValue[] row)
    {
        var hash = 17;
        foreach (var value in row)
            hash = hash * 31 + collation.GetHashCode(value);
        return hash;
    }
}

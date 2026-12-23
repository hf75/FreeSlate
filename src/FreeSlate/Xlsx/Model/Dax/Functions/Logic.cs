namespace FreeSlate.Xlsx.Model.Dax;

// Choices, errors and what stands for a missing value.
static partial class DaxFunctions
{
    static void AddLogic(Dictionary<string, DaxFunction> all)
    {
        all.Special("IF", "b condition, a then, [a otherwise]", (b, call) => new IfNode(b.Condition(call.Arguments[0]!), b.Scalar(call.Arguments[1]!), call.Arguments.Length > 2 ? b.Scalar(call.Arguments[2]!) : null));
        all.Special("IF.EAGER", "b condition, a then, [a otherwise]", (b, call) => new IfNode(b.Condition(call.Arguments[0]!), b.Scalar(call.Arguments[1]!), call.Arguments.Length > 2 ? b.Scalar(call.Arguments[2]!) : null), true);
        all.Special("SWITCH", "a value, a case, a result, ...2", (b, call) => Switch(b, call));
        all.Special("IFERROR", "a value, a otherwise", (b, call) => new IfErrorNode(b.Scalar(call.Arguments[0]!), b.Scalar(call.Arguments[1]!)));
        all.Special("ISERROR", "a value", (b, call) => new IsErrorNode(b.Scalar(call.Arguments[0]!)));
        all.Special("AND", "b first, b second", (b, call) => new ConditionsNode(true, [b.Condition(call.Arguments[0]!), b.Condition(call.Arguments[1]!)]));
        all.Special("OR", "b first, b second", (b, call) => new ConditionsNode(false, [b.Condition(call.Arguments[0]!), b.Condition(call.Arguments[1]!)]));
        all.Special("NOT", "b condition", (b, call) => new NotNode(b.Condition(call.Arguments[0]!)));
        all.Special("TRUE", "", (_, _) => new ConstantNode(ModelValue.Of(true)));
        all.Special("FALSE", "", (_, _) => new ConstantNode(ModelValue.Of(false)));
        all.Special("BLANK", "", (_, _) => new ConstantNode(default));
        all.Special("COALESCE", "a value, a other, ...", (b, call) => new CoalesceNode(Array.ConvertAll(call.Arguments, a => b.Scalar(a!))), true);
        all.Special("DIVIDE", "n number, n divisor, [a otherwise]", (b, call) =>
            new DivideNode(PlainNode.Argument(b, call.Arguments[0]!, 'n'), PlainNode.Argument(b, call.Arguments[1]!, 'n'), call.Arguments.Length > 2 ? b.Scalar(call.Arguments[2]!) : null));
        all.Plain("ERROR", "s text", DaxType.Variant, (a, _) => throw new DaxException(DaxError.Value, a[0].Text), true);
        all.Special("EVALUATEANDLOG", "a value, [s label], [i rows]", (b, call) => b.Bind(call.Arguments[0]!), true);
    }

    static SwitchNode Switch(Binder b, CallSyntax call)
    {
        var value = b.Scalar(call.Arguments[0]!);
        var (cases, results) = (new List<ScalarNode>(), new List<ScalarNode>());
        var at = 1;
        for (; at + 1 < call.Arguments.Length; at += 2)
        {
            var one = b.Scalar(call.Arguments[at]!);
            if (!Comparison.Fits(value.Type, one.Type))
                throw Binder.Wrong($"A {one.Type.Called()} is never the same as a {value.Type.Called()}.", call.Arguments[at]!);
            cases.Add(one);
            results.Add(b.Scalar(call.Arguments[at + 1]!));
        }
        return new SwitchNode(value, [.. cases], [.. results], at < call.Arguments.Length ? b.Scalar(call.Arguments[at]!) : null);
    }
}

/// <summary>IF: one of two values, and only that one is calculated.</summary>
sealed class IfNode : ScalarNode
{
    readonly ScalarNode condition, then;
    readonly ScalarNode? otherwise;

    public IfNode(ScalarNode condition, ScalarNode then, ScalarNode? otherwise) : base(otherwise == null ? then.Type : DaxTypes.Common(then.Type, otherwise.Type))
    {
        (this.condition, this.then, this.otherwise) = (Uses(condition), Uses(then), Uses(otherwise));
        Format = then.Format.Length > 0 ? then.Format : otherwise?.Format ?? "";
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        bool holds;
        try
        {
            holds = Conversion.Logical(condition.Evaluate(frame, filters), frame.Run).Logical;
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
        return Chosen(holds ? then : otherwise, Type, frame, filters);
    }

    /// <summary>What a missing value gives, and BLANK() in the place of one: a blank, where the others are logical ones FALSE (measured).</summary>
    public static ModelValue Missing(DaxType type) => type == DaxType.Logical ? ModelValue.Of(false) : default;

    /// <summary>One of several values as the type they have together.</summary>
    public static ModelValue Chosen(ScalarNode? node, DaxType type, Frame frame, FilterContext filters) =>
        node == null || node.Type == DaxType.Blank ? Missing(type) : Conversion.To(node.Evaluate(frame, filters), type, frame.Run);

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        var holds = new ModelValue[block.Count];
        condition.Fill(block, holds);
        var (yes, no) = (new List<int>(), new List<int>());
        for (var i = 0; i < block.Count; i++)
            (Conversion.Logical(holds[i], block.Frame.Run).Logical ? yes : no).Add(i);
        Part(then, yes);
        Part(otherwise, no);

        void Part(ScalarNode? node, List<int> places)
        {
            if (places.Count == 0)
                return;
            if (node == null || node.Type == DaxType.Blank)
            {
                foreach (var place in places)
                    values[place] = Missing(Type);
                return;
            }
            var results = places.Count == block.Count ? values : new ModelValue[places.Count];
            node.Fill(places.Count == block.Count ? block : block.Take([.. places]), results);
            for (var i = 0; i < places.Count; i++)
                values[places[i]] = Conversion.To(results[i], Type, block.Frame.Run);
        }
    }

    public override Origin? From(Origins all)
    {
        var asked = all.Of(condition);
        Origin? yes = Chosen(then, Type, all), no = Chosen(otherwise, Type, all);
        return From(all, [asked], asked?.Without is { } known ? Conversion.Logical(known, all.Run).Logical ? yes : no : null, [yes, no]);
    }

    /// <summary>What one of several values rests on, as the type they have together.</summary>
    public static Origin? Chosen(ScalarNode? node, DaxType type, Origins all) =>
        node == null || node.Type == DaxType.Blank ? new Origin([], Missing(type)) : all.Made([all.Of(node)], v => Conversion.To(v[0], type, all.Run));

    /// <summary>What a choice between several values rests on.</summary>
    /// <param name="asked">What says which of them is taken.</param>
    /// <param name="chosen">The one that is taken without the grounds of these; null where that is not known.</param>
    public static Origin? From(Origins all, Origin?[] asked, Origin? chosen, Origin?[] values)
    {
        var known = chosen == null ? null : Origins.Open([.. asked, chosen]) is { } both ? both with { Without = chosen.Without } : null;
        // Where every value is a blank it does not matter which one is taken.
        var blank = Array.TrueForAll(values, v => v is { IsBlank: true }) ? Origins.Open(values)! with { Without = default(ModelValue) } : null;
        return all.Least(known, blank) ?? known ?? Origins.Open([.. asked, .. values]);
    }
}

/// <summary>SWITCH: the result of the first case that is the same as the value; a blank is the same as a blank only (measured).</summary>
sealed class SwitchNode : ScalarNode
{
    readonly ScalarNode value;
    readonly ScalarNode[] cases, results;
    readonly ScalarNode? otherwise;

    /// <summary>Whether the value is one of a column of the model, which is another than a text that only says the same (see <see cref="CompareNode"/>).</summary>
    readonly bool strict;

    public SwitchNode(ScalarNode value, ScalarNode[] cases, ScalarNode[] results, ScalarNode? otherwise) :
        base(results.Select(r => r.Type).Append(otherwise?.Type ?? DaxType.Blank).Aggregate(DaxTypes.Common))
    {
        (this.value, this.cases, this.results, this.otherwise) = (Uses(value), cases, results, Uses(otherwise));
        foreach (var part in cases.Concat(results))
            Uses(part);
        Format = results[0].Format;
        strict = CompareNode.IsOfModel(value);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var sought = value.Evaluate(frame, filters);
        for (var i = 0; i < cases.Length; i++)
        {
            if (Comparison.Identical(sought, cases[i].Evaluate(frame, filters), frame.Run.Collation, strict && cases[i].IsFixed))
                return IfNode.Chosen(results[i], Type, frame, filters);
        }
        return IfNode.Chosen(otherwise, Type, frame, filters);
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        var sought = new ModelValue[block.Count];
        value.Fill(block, sought);
        var (open, places) = (block, Enumerable.Range(0, block.Count).ToArray());
        for (var i = 0; i < cases.Length && places.Length > 0; i++)
        {
            var found = new ModelValue[open.Count];
            cases[i].Fill(open, found);
            var (hit, left) = (new List<int>(), new List<int>());
            for (var k = 0; k < places.Length; k++)
                (Comparison.Identical(sought[places[k]], found[k], block.Frame.Run.Collation, strict && cases[i].IsFixed) ? hit : left).Add(k);
            Give(results[i], hit);
            if (hit.Count == 0)
                continue;
            open = left.Count == 0 ? open : open.Take([.. left]);
            places = [.. left.Select(k => places[k])];
        }
        if (places.Length > 0)
            Give(otherwise, [.. Enumerable.Range(0, places.Length)]);

        void Give(ScalarNode? node, List<int> chosen)
        {
            if (chosen.Count == 0)
                return;
            var given = new ModelValue[chosen.Count];
            if (node == null || node.Type == DaxType.Blank)
                Array.Fill(given, IfNode.Missing(Type));
            else
                node.Fill(chosen.Count == open.Count ? open : open.Take([.. chosen]), given);
            for (var i = 0; i < given.Length; i++)
                values[places[chosen[i]]] = Conversion.To(given[i], Type, block.Frame.Run);
        }
    }

    public override Origin? From(Origins all)
    {
        Origin?[] given = [.. results.Append(otherwise).Select(r => IfNode.Chosen(r, Type, all))];
        var (sought, asked) = (all.Of(value), Array.ConvertAll(cases, all.Of));
        for (var i = 0; i <= cases.Length && sought?.Without is { } known; i++)
        {
            if (i == cases.Length || asked[i]?.Without is { } one && Comparison.Identical(known, one, all.Run.Collation, strict && cases[i].IsFixed))
                return IfNode.From(all, [sought, .. asked.AsSpan(0, Math.Min(i + 1, cases.Length))], given[i], given);
            if (asked[i]?.Without == null)
                break;
        }
        return IfNode.From(all, [sought, .. asked], null, given);
    }
}

/// <summary>IFERROR: a value, or another where calculating it fails; what is infinite or no number counts as failed (measured: IFERROR(1/0, 5) is 5).</summary>
sealed class IfErrorNode : ScalarNode
{
    readonly ScalarNode value, otherwise;

    public IfErrorNode(ScalarNode value, ScalarNode otherwise) : base(DaxTypes.Common(value.Type, otherwise.Type)) =>
        (this.value, this.otherwise, Format) = (Uses(value), Uses(otherwise), value.Format);

    public override ModelValue Evaluate(Frame frame, FilterContext filters) =>
        value.Type == DaxType.Blank ? IfNode.Missing(Type)
        : IsErrorNode.Try(value, frame, filters, out var result) ? Conversion.To(result, Type, frame.Run) : IfNode.Chosen(otherwise, Type, frame, filters);

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        // Mostly there is no error at all.
        try
        {
            value.Fill(block, values);
        }
        catch (DaxException e) when (e.IsOfOne)
        {
            FillOneByOne(block, values);
            return;
        }
        var failed = new List<int>();
        for (var i = 0; i < block.Count; i++)
        {
            if (values[i].Kind is ModelValue.DecimalKind or ModelValue.DateKind && !double.IsFinite(values[i].Number))
                failed.Add(i);
            else
                values[i] = Conversion.To(values[i], Type, block.Frame.Run);
        }
        if (failed.Count == 0)
            return;
        var others = new ModelValue[failed.Count];
        otherwise.Fill(block.Take([.. failed]), others);
        for (var i = 0; i < others.Length; i++)
            values[failed[i]] = Conversion.To(others[i], Type, block.Frame.Run);
    }

    public override Origin? From(Origins all) =>
        all.Of(value) is { Without: { } known } origin && !(known.Kind is ModelValue.DecimalKind or ModelValue.DateKind && !double.IsFinite(known.Number))
            ? all.Made([origin], v => Conversion.To(v[0], Type, all.Run)) : null;
}

/// <summary>ISERROR.</summary>
sealed class IsErrorNode : ScalarNode
{
    readonly ScalarNode value;

    public IsErrorNode(ScalarNode value) : base(DaxType.Logical) => this.value = Uses(value);

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => ModelValue.Of(!Try(value, frame, filters, out _));

    /// <summary>Calculates a value; false where it fails.</summary>
    public static bool Try(ScalarNode node, Frame frame, FilterContext filters, out ModelValue value)
    {
        try
        {
            value = node.Evaluate(frame, filters);
        }
        catch (DaxException e) when (e.Error == DaxError.Value)
        {
            value = default;
            return false;
        }
        return value.Kind is not (ModelValue.DecimalKind or ModelValue.DateKind) || double.IsFinite(value.Number);
    }
}

/// <summary>COALESCE: the first of several values that is no blank.</summary>
sealed class CoalesceNode : ScalarNode
{
    readonly ScalarNode[] values;

    public CoalesceNode(ScalarNode[] values) : base(values.Select(v => v.Type).Aggregate(DaxTypes.Common))
    {
        this.values = values;
        foreach (var value in values)
            Uses(value);
        Format = values[0].Format;
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        foreach (var value in values)
        {
            var result = value.Evaluate(frame, filters);
            if (!result.IsBlank)
                return Conversion.To(result, Type, frame.Run);
        }
        return default;
    }

    public override Origin? From(Origins all) => all.Made(Array.ConvertAll(values, all.Of), v => Conversion.To(Array.Find(v, one => !one.IsBlank), Type, all.Run));
}

/// <summary>DIVIDE: a quotient, and where the divisor is zero or a blank another value, a blank without one; a blank divided by anything is a blank (measured).</summary>
sealed class DivideNode : ScalarNode
{
    readonly ScalarNode number, divisor;
    readonly ScalarNode? otherwise;
    readonly DaxType quotient;

    public DivideNode(ScalarNode number, ScalarNode divisor, ScalarNode? otherwise) : base(TypeOf(number, divisor, otherwise))
    {
        (this.number, this.divisor, this.otherwise) = (Uses(number), Uses(divisor), Uses(otherwise));
        quotient = Reckoning.Type(Operator.Divide, number.Type, divisor.Type);
    }

    /// <summary>The quotient's, which the other value takes on; only a text or a logical value stays one.</summary>
    static DaxType TypeOf(ScalarNode number, ScalarNode divisor, ScalarNode? otherwise)
    {
        var type = Reckoning.Type(Operator.Divide, number.Type, divisor.Type);
        return otherwise == null || otherwise.Type == DaxType.Blank || otherwise.Type.IsNumber() ? type : DaxType.Variant;
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var a = number.Evaluate(frame, filters);
        if (a.IsBlank)
            return default;
        var b = divisor.Evaluate(frame, filters);
        try
        {
            if (Conversion.Number(b, frame.Run) == 0)
                return otherwise == null ? default : Conversion.To(otherwise.Evaluate(frame, filters), Type, frame.Run);
            return Reckoning.Calculate(Operator.Divide, a, b, quotient, frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || otherwise != null && block.Varies(otherwise))
        {
            base.Fill(block, values);
            return;
        }
        number.Fill(block, values);
        var divisors = new ModelValue[block.Count];
        divisor.Fill(block, divisors);
        ModelValue? other = null;
        for (var i = 0; i < block.Count; i++)
        {
            if (values[i].IsBlank)
                continue;
            if (Conversion.Number(divisors[i], block.Frame.Run) == 0)
                values[i] = other ??= otherwise == null ? default : Conversion.To(otherwise.Evaluate(block.Frame, block.Filters), Type, block.Frame.Run);
            else
                values[i] = Reckoning.Calculate(Operator.Divide, values[i], divisors[i], quotient, block.Frame.Run);
        }
    }

    public override Origin? From(Origins all)
    {
        var (a, b) = (all.Of(number), all.Of(divisor));
        return all.Least(a, otherwise == null ? b : null) ?? all.Made([a, b, otherwise == null ? new Origin([], default(ModelValue)) : all.Of(otherwise)], v => v[0].IsBlank ? default
            : Conversion.Number(v[1], all.Run) == 0 ? Conversion.To(v[2], Type, all.Run) : Reckoning.Calculate(Operator.Divide, v[0], v[1], quotient, all.Run));
    }
}

/// <summary>A value the program gives that runs the query.</summary>
sealed class ParameterNode(string name) : ScalarNode(DaxType.Variant)
{
    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        if (frame.Run.Options.Parameters is { } parameters)
        {
            foreach (var (own, value) in parameters)
            {
                if (own.TrimStart('@').Equals(name, StringComparison.OrdinalIgnoreCase))
                    return value;
            }
        }
        throw Placed(new DaxException(DaxError.Name, $"The parameter @{name} has no value."));
    }
}

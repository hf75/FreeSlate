using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>
/// Makes expressions ready to be worked out: looks up every name once, folds what is always the same, and says which
/// names mean nothing before anything is evaluated, as Excel does with a formula in a text. In a member of a section such
/// a name is an error for whoever asks for its value (measured: with a query "let a = nothing in 1" gives 1).
/// </summary>
/// <param name="engine">Whose library the names mean.</param>
/// <param name="text">The text the expressions were read from.</param>
/// <param name="outer">What names mean that the expressions do not define, and whether one stands behind an @; null for one that means nothing.</param>
/// <param name="members">The members of sections by section and name.</param>
/// <param name="isMember">Whether the text is a member of a section.</param>
sealed class Compiler(MashupEngine engine, string text, Func<string, bool, MReference?> outer, Func<string, string, MReference?> members, bool isMember)
{
    readonly List<MashupSyntaxError> unknown = [];
    readonly List<(NameCode Code, Scope From, Scope To)> places = [];
    readonly List<(RecordCode Code, Scope Fields)> records = [];
    int nested;

    /// <summary>Names a function, a let or a record gives to the expressions in it.</summary>
    sealed class Scope(Scope? parent, MKeys names)
    {
        public readonly Scope? Parent = parent;
        public readonly MKeys Names = names;

        /// <summary>The step or field whose own expression is being read: it sees its own name only behind an @.</summary>
        public int Current = -1;

        /// <summary>Whether there is a frame for it: always one for functions, for others if anybody asks for a name.</summary>
        public bool HasFrame;
    }

    /// <summary>The expression made ready; throws where the text has names that mean nothing.</summary>
    public Code Compile(MashupExpression expression)
    {
        var code = Make(expression, null);
        Finish();
        return code;
    }

    /// <summary>A function a text defines, made ready with the names its arguments go under.</summary>
    void Finish()
    {
        if (unknown.Count > 0)
            throw new MashupSyntaxException(text, [.. unknown.OrderBy(e => e.Start)]);
        foreach (var (code, from, to) in places)
        {
            for (var scope = from; !ReferenceEquals(scope, to); scope = scope.Parent!)
            {
                if (scope.HasFrame)
                    code.Depth++;
            }
        }
        foreach (var (code, fields) in records)
            code.SeesItself = fields.HasFrame;
        places.Clear();
        records.Clear();
    }

    /// <summary>How deep expressions are nested before somebody looks at the stack, now and when they are evaluated.</summary>
    const int Look = 64;

    Code Make(MashupExpression expression, Scope? scope)
    {
        if (nested % Look != Look - 1)
        {
            nested++;
            var code = MakeHere(expression, scope);
            nested--;
            return code;
        }
        nested++;
        var deep = DeepStack.IsLow ? DeepStack.Go(() => MakeHere(expression, scope), () => TooDeep(expression)) : MakeHere(expression, scope);
        nested--;
        return deep.Constant != null ? deep : new DeepCode(deep);
    }

    MashupSyntaxException TooDeep(MashupNode node) => new(text, node.Start, node.End, "The expressions are nested too deeply.");

    static ConstantCode Fixed(MValue value) => new(value);

    Code MakeHere(MashupExpression expression, Scope? scope)
    {
        switch (expression)
        {
            case LiteralExpression literal:
                return Fixed(literal.Value);
            case ParenthesizedExpression inner:
                return Make(inner.Value, scope);
            case NameExpression name:
                return Name(name.Name, name.IsInclusive, name.IsInclusive ? name.Start + 1 : name.Start, name.End, scope);
            case SectionNameExpression name:
                if (members(name.Section.Name, name.Member.Name) is { } member)
                    return new GivenCode(member);
                return Unknown(name.Start, name.End, $"There is no \"{name.Section.Name}!{name.Member.Name}\".");
            case ListExpression list:
                return List(list, scope);
            case RecordExpression record:
                return Record(record, scope);
            case FieldExpression field:
                return new FieldCode(Target(field.Target, scope), field.Field.Name, field.IsOptional);
            case FieldsExpression fields:
                return Fields(fields, scope);
            case ItemExpression item:
                return new ItemCode(Make(item.Target, scope), Make(item.Selector, scope), item.IsOptional);
            case CallExpression call:
                return new CallCode(Make(call.Function, scope), [.. call.Arguments.Select(a => Make(a, scope))]);
            case FunctionExpression function:
                return Function(function, scope);
            case EachExpression each:
                return new FunctionCode(engine, EachSignature, Make(each.Body, new Scope(scope, EachSignature.Names) { HasFrame = true }), false);
            case LetExpression let:
                return Let(let, scope);
            case IfExpression choice:
                return new IfCode(Make(choice.Condition, scope), Make(choice.Then, scope), Make(choice.Else, scope));
            case ErrorExpression error:
                return new ErrorCode(Make(error.Value, scope));
            case TryExpression attempt:
                return new TryCode(Make(attempt.Value, scope), attempt.Otherwise == null ? null : Make(attempt.Otherwise, scope), attempt.Catch == null ? null : Function(attempt.Catch, scope));
            case UnaryExpression unary:
                return Unary(unary, scope);
            case BinaryExpression binary:
                return Binary(binary, scope);
            case TypeTestExpression test:
                return new TestCode(engine, Make(test.Value, scope), Simple(test.Type), test.IsClaim);
            case TypeExpression type:
                return Type(type.Type, scope);
            case VerbatimExpression verbatim:
                return new FailingCode(() => Errors.Verbatim(verbatim.Text));
            case MissingExpression:
                return new FailingCode(() => MException.Expression("The value is not written yet."));
            default:
                throw new InvalidOperationException($"No way to evaluate {expression.GetType().Name}.");
        }
    }

    // --- Names ----------------------------------------------------------------------------------------------------

    static readonly MFunctionType EachSignature = new(MKeys.Of("_"), [MType.Any], 1, MType.Any);

    Code Name(string name, bool inclusive, int start, int end, Scope? scope)
    {
        for (var at = scope; at != null; at = at.Parent)
        {
            var slot = at.Names.IndexOf(name);
            if (slot < 0 || slot == at.Current && !inclusive)
                continue;
            at.HasFrame = true;
            var code = new NameCode(name) { Slot = slot };
            places.Add((code, scope!, at));
            return code;
        }
        if (outer(name, inclusive) is { } given)
            return given is MValue value ? Fixed(value) : new GivenCode(given);
        return Unknown(start, end, $"The name \"{name}\" means nothing here.");
    }

    Code Unknown(int start, int end, string message)
    {
        if (isMember)
            return new FailingCode(() => MException.Expression(message));
        unknown.Add(new MashupSyntaxError(start, end, message));
        return Fixed(MNull.Value);
    }

    /// <summary>What has the field in [a]: the expression before it, or the argument of the each around it.</summary>
    Code Target(MashupExpression? target, Scope? scope)
    {
        if (target != null)
            return Make(target, scope);
        for (var at = scope; at != null; at = at.Parent)
        {
            if (at.Names.IndexOf("_") is var slot && slot >= 0 && slot != at.Current)
                return Name("_", false, 0, 0, scope);
        }
        return outer("_", false) is { } given ? new GivenCode(given) : new FailingCode(() => MException.Expression("The name \"_\" means nothing here: a field alone belongs into an each."));
    }

    // --- Structures -----------------------------------------------------------------------------------------------

    Code List(ListExpression list, Scope? scope)
    {
        if (list.Items.Any(i => i.To != null))
            return new RunsCode(engine, [.. list.Items.Select(i => (Make(i.Value, scope), i.To == null ? null : Make(i.To, scope)))]);
        var items = list.Items.Select(i => Make(i.Value, scope)).ToArray();
        // A list of constants is one: long lists of numbers and texts, as queries with data in them have.
        return items.All(i => i.Constant != null) ? Fixed(MList.Of([.. items.Select(i => i.Constant!)])) : new ListCode(items);
    }

    Code Record(RecordExpression record, Scope? scope)
    {
        var names = MKeys.Unique([.. record.Fields.Select(f => f.Name.Name)]);
        var inner = new Scope(scope, names);
        var fields = Members(record.Fields, inner);
        if (!inner.HasFrame && fields.All(f => f.Constant != null))
            return Fixed(new MRecord(names, [.. fields.Select(f => f.Constant!)], null));
        var code = new RecordCode(names, fields);
        records.Add((code, inner));
        return code;
    }

    Code[] Members(IReadOnlyList<NamedExpression> members, Scope scope)
    {
        var codes = new Code[members.Count];
        for (var i = 0; i < codes.Length; i++)
        {
            scope.Current = i;
            codes[i] = Make(members[i].Value, scope);
        }
        scope.Current = -1;
        return codes;
    }

    Code Let(LetExpression let, Scope? scope)
    {
        var inner = new Scope(scope, MKeys.Unique([.. let.Steps.Select(s => s.Name.Name)])) { HasFrame = true };
        var steps = Members(let.Steps, inner);
        return new LetCode(steps, Make(let.Result, inner));
    }

    Code Fields(FieldsExpression fields, Scope? scope)
    {
        var target = Target(fields.Target, scope);
        string[] names = [.. fields.Fields.Select(f => f.Name)];
        for (var i = 1; i < names.Length; i++)
        {
            if (Array.IndexOf(names, names[i]) < i)
                return new FailingCode(() => MException.Twice(names[i - 1]));
        }
        return new FieldsCode(target, MKeys.Unique(names), fields.IsOptional);
    }

    Code Function(FunctionExpression function, Scope? scope)
    {
        var names = MKeys.Unique([.. function.Parameters.Select(p => p.Name.Name)]);
        var types = function.Parameters.Select(p => p.Type == null ? MType.Any : Simple(p.Type)).ToArray();
        var signature = new MFunctionType(names, types, function.Parameters.Count(p => !p.IsOptional), function.Result == null ? MType.Any : Simple(function.Result));
        return new FunctionCode(engine, signature, Make(function.Body, new Scope(scope, names) { HasFrame = true }), function.Result != null);
    }

    /// <summary>The type one of the language's words means, nullable or not.</summary>
    static MType Simple(TypeNode type) => type is NullableTypeNode nullable ? Simple(nullable.Type).Nullable : ((PrimitiveTypeNode)type).Type;

    // --- Operators ------------------------------------------------------------------------------------------------

    Code Unary(UnaryExpression unary, Scope? scope)
    {
        var operand = Make(unary.Operand, scope);
        if (operand.Constant is MNumber number && unary.Operator is MashupOperator.Minus or MashupOperator.Plus && operand.Constant is MNumber)
            return Fixed(unary.Operator == MashupOperator.Minus ? number.Negated : number);
        return unary.Operator switch
        {
            MashupOperator.Minus => new UnaryCode("Negative", MOperators.Negate, operand),
            MashupOperator.Plus => new UnaryCode(null, MOperators.Plus, operand),
            _ => new UnaryCode("Not", MOperators.Not, operand),
        };
    }

    Code Binary(BinaryExpression binary, Scope? scope)
    {
        // Long rows of one operator ("a" & "b" & …) lean to the left: gone through in a loop, not a call within a call.
        var chain = new Stack<BinaryExpression>();
        MashupExpression first = binary;
        while (first is BinaryExpression left)
        {
            chain.Push(left);
            first = left.Left;
        }
        var code = Make(first, scope);
        if (chain.Count == 1)
            return Joined(binary.Operator, code, Make(binary.Right, scope));
        var operators = new List<OperatorCode>(chain.Count);
        while (chain.TryPop(out var next))
            operators.Add(Joined(next.Operator, code, Make(next.Right, scope)));
        return new ChainCode(code, [.. operators]);
    }

    static OperatorCode Joined(MashupOperator op, Code left, Code right) => op switch
    {
        MashupOperator.And => new JunctionCode(left, right, false),
        MashupOperator.Or => new JunctionCode(left, right, true),
        MashupOperator.Coalesce => new CoalesceCode(left, right),
        MashupOperator.Meta => new MetadataCode(left, right),
        MashupOperator.Add => new BinaryCode("Add", MOperators.Add, left, right),
        MashupOperator.Subtract => new BinaryCode("Subtract", MOperators.Subtract, left, right),
        MashupOperator.Multiply => new BinaryCode("Multiply", MOperators.Multiply, left, right),
        MashupOperator.Divide => new BinaryCode("Divide", MOperators.Divide, left, right),
        MashupOperator.Combine => new BinaryCode("Concatenate", MOperators.Combine, left, right),
        MashupOperator.Equal => new BinaryCode("Equals", static (a, b) => MLogical.Of(MOperators.Equal(a, b)), left, right),
        MashupOperator.NotEqual => new BinaryCode("NotEquals", static (a, b) => MLogical.Of(!MOperators.Equal(a, b)), left, right),
        MashupOperator.Less => new BinaryCode("LessThan", MOperators.Less, left, right),
        MashupOperator.LessOrEqual => new BinaryCode("LessThanOrEquals", MOperators.LessOrEqual, left, right),
        MashupOperator.Greater => new BinaryCode("GreaterThan", MOperators.Greater, left, right),
        _ => new BinaryCode("GreaterThanOrEquals", MOperators.GreaterOrEqual, left, right),
    };

    // --- Types ----------------------------------------------------------------------------------------------------

    Code Type(TypeNode type, Scope? scope)
    {
        var code = nested++ % Look == Look - 1 && DeepStack.IsLow ? DeepStack.Go(() => TypeHere(type, scope), () => TooDeep(type)) : TypeHere(type, scope);
        nested--;
        return code;
    }

    Code TypeHere(TypeNode type, Scope? scope)
    {
        switch (type)
        {
            case PrimitiveTypeNode word:
                return Fixed(word.Type);
            case ExpressionTypeNode value:
            {
                var code = Make(value.Value, scope);
                return code.Constant is MType ? code : new TypeOfCode(code);
            }
            case NullableTypeNode nullable:
                return Made([nullable.Type], scope, t => t[0].Nullable);
            case ListTypeNode list:
                return Made([list.Item], scope, t => MListType.Of(t[0]));
            case TableTypeNode table:
                return Made([table.Row], scope, t => t[0] switch
                {
                    MRecordType row when row.IsOpen || row.Fields.Any(f => f.IsOptional) => throw MException.Expression("The rows of a table all have the same columns: none may be optional or left open.", row),
                    MRecordType row => MTableType.Of(row),
                    { Base: MTypeBase.Record } => MType.Table,
                    _ => throw MException.NotOfType(t[0], MType.Record),
                });
            case FunctionTypeNode function:
            {
                var names = MKeys.Unique([.. function.Parameters.Select(p => p.Name.Name)]);
                var required = function.Parameters.Count(p => !p.IsOptional);
                return Made([.. function.Parameters.Select(p => p.Type!), function.Result], scope, t => new MFunctionType(names, t[..^1], required, t[^1]));
            }
            case RecordTypeNode record:
            {
                var names = MKeys.Unique([.. record.Fields.Select(f => f.Name.Name)]);
                bool[] optional = [.. record.Fields.Select(f => f.IsOptional)];
                var parts = record.Fields.Select(f => f.Type == null ? Fixed(MType.Any) : Type(f.Type, scope)).ToArray();
                return Made(parts, t => MRecordType.Of(names, [.. t.Select((of, i) => new MField(of, optional[i]))], record.IsOpen));
            }
            default:
                throw new InvalidOperationException($"No way to make a type of {type.GetType().Name}.");
        }
    }

    Code Made(TypeNode[] parts, Scope? scope, Func<MType[], MType> made) => Made([.. parts.Select(p => Type(p, scope))], made);

    /// <summary>A type made of others: once where these are always the same. Types of one place in the text are one type then.</summary>
    static Code Made(Code[] parts, Func<MType[], MType> made)
    {
        if (!parts.All(p => p.Constant != null))
            return new TypeCode(parts, made);
        return Fixed(made([.. parts.Select(p => (MType)p.Constant!)]));
    }
}

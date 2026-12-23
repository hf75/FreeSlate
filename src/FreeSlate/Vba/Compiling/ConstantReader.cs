using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>What an expression of constants is for.</summary>
enum ConstantUse : byte
{
    Value,

    /// <summary>What a member of an enumeration is: a name there that is no constant is just that, known or not.</summary>
    Member,

    /// <summary>A bound of an array, or what an optional parameter is when it is left out: some functions may stand there.</summary>
    Number,
}

/// <summary>
/// Works out expressions that have to be constant: literals, other constants, members of enumerations, and operators between them.
/// </summary>
/// <param name="program">The program.</param>
/// <param name="module">The module the expression stands in.</param>
/// <param name="local">Finds the names of the procedure it stands in.</param>
/// <param name="use">What it is for.</param>
sealed class ConstantReader(Program program, ProgramModule module, Func<string, Symbol?>? local, ConstantUse use = ConstantUse.Value)
{
    /// <summary>Where the name being looked up stands.</summary>
    int at;

    /// <summary>The value and its type; null where it is no constant, which is noted.</summary>
    public (VbaValue Value, DataType Type)? Read(Expression expression)
    {
        at = expression.Start;
        switch (expression)
        {
            case LiteralExpression literal:
                return Of(literal.Value);
            case ParenthesizedExpression inner:
                return Read(inner.Inner);
            case NameExpression name:
                return Find(name.Name) ?? (use == ConstantUse.Member || !module.IsExplicit || IsKnown(name.Name) ? Wrong(expression) : Wrong(expression, VbaErrorCode.VariableNotDefined, name.Name));
            case MemberExpression { Bang: false } member:
                return Member(member) ?? Wrong(expression);
            case IndexExpression { Target: NameExpression { Name: var function }, Arguments: [{ Name: null, Value: { } given }] } when use != ConstantUse.Value && Syntax.ConstantFunctions.Has(function):
                // "Dim a(Len("ab"))", "Dim a(CInt(3.2))" and "a = Abs(-3)" in an Enum are fine, "Const C = Len("ab")" is not, nor "Dim a(Asc("a"))" or "Dim a(CLngPtr(3))".
                if (VbaWords.Find(function) is VbaWord.CLngLng or VbaWord.CLngPtr)
                    return Wrong(given, VbaErrorCode.TypeMismatch);
                return Read(given) is { } measured ? Work(expression, () => Syntax.ConstantFunctions.Call(function, measured.Value)) : null;
            case UnaryExpression unary:
                if (Read(unary.Operand) is not { } operand)
                    return null;
                return Work(expression, () => unary.Operator switch
                {
                    Operator.Negate => VbaOperators.Negate(operand.Value, true, VbaRegion.English),
                    Operator.Not => VbaOperators.Not(operand.Value, VbaRegion.English),
                    _ => operand.Value,
                });
            case BinaryExpression binary:
                return ReadBinary(binary);
            default:
                return Wrong(expression);
        }
    }

    (VbaValue, DataType)? ReadBinary(BinaryExpression binary)
    {
        // A long sum goes to the left as deep as it has terms: from the innermost outwards, not by calls in each other.
        var chain = new Stack<BinaryExpression>();
        Expression first = binary;
        while (first is BinaryExpression next)
        {
            chain.Push(next);
            first = next.Left;
        }
        var left = Read(first);
        while (chain.TryPop(out var step))
        {
            var right = Read(step.Right);
            if (left is not { } a || right is not { } b)
            {
                left = null;
                continue;
            }
            left = step.Operator == Operator.Is ? Wrong(step, VbaErrorCode.TypeMismatch) : Work(step, () => VbaOperators.Binary(step.Operator, a.Value, b.Value, true, VbaRegion.English, module.ComparesText));
        }
        return left;
    }

    (VbaValue, DataType)? Work(Expression place, Func<VbaValue> work)
    {
        try
        {
            return Of(work());
        }
        catch (VbaException e)
        {
            module.Note(e.Number switch { VbaErrors.Overflow => VbaErrorCode.Overflow, VbaErrors.DivisionByZero => VbaErrorCode.DivisionByZero, _ => VbaErrorCode.TypeMismatch }, place);
            return null;
        }
    }

    static (VbaValue, DataType) Of(VbaValue value) => (value, DataType.Of(value.kind));

    (VbaValue, DataType)? Wrong(Expression expression, VbaErrorCode code = VbaErrorCode.ConstantRequired, string? detail = null)
    {
        module.Note(code, expression, detail);
        return null;
    }

    /// <summary>Whether a name means anything at all.</summary>
    bool IsKnown(string name) => local?.Invoke(name) != null || module.Names.ContainsKey(name) || program.FindGlobal(name, module) != null;

    (VbaValue, DataType)? Of(ConstantSymbol symbol)
    {
        program.Evaluate(symbol, symbol.Module == module ? local : null);
        return (symbol.Value, symbol.Type);
    }

    (VbaValue, DataType)? Find(string name)
    {
        if (local?.Invoke(name) is { } mine)
            return mine is ConstantSymbol own ? Of(own) : null;
        if (module.Names.TryGetValue(name, out var symbol))
            return symbol is ConstantSymbol constant && IsBefore(constant) ? Of(constant) : null;
        return program.FindGlobal(name, module) switch { ConstantSymbol other => Of(other), VbaValue value => Of(value), _ => null };
    }

    /// <summary>Whether a constant stands before the one being worked out: a module's own are known from their declaration on, those of others from the first.</summary>
    bool IsBefore(ConstantSymbol constant) => constant.Module != module || constant.Start < at;

    /// <summary>"Enum.Member", "Module.Constant", "Library.Enum.Member".</summary>
    (VbaValue, DataType)? Member(MemberExpression member)
    {
        switch (member.Target)
        {
            case NameExpression name:
                return Within(module.Names.GetValueOrDefault(name.Name) as EnumSymbol ?? program.FindGlobal(name.Name, module), member.Name);
            case MemberExpression { Target: NameExpression outer } middle:
                return Within(Inside(program.FindGlobal(outer.Name, module), middle.Name), member.Name);
            default:
                return null;
        }
    }

    object? Inside(object? owner, string name) => owner switch
    {
        ProgramModule other => other.Names.GetValueOrDefault(name) as EnumSymbol,
        VbaLibrary library => library.FindType(name),
        VbaProject => program.Find(name),
        _ => null,
    };

    (VbaValue, DataType)? Within(object? owner, string name)
    {
        switch (owner)
        {
            case EnumSymbol own:
                return own.Members.Find(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is { } found && IsBefore(found) ? Of(found) : null;
            case VbaEnumeration enumeration:
                foreach (var (known, value) in enumeration.Members)
                {
                    if (known.Equals(name, StringComparison.OrdinalIgnoreCase))
                        return Of(value);
                }
                return null;
            case ProgramModule other:
                return other.Names.GetValueOrDefault(name) is ConstantSymbol { Access: Access.Public } constant ? Of(constant) : null;
            case VbaLibrary library:
                return library.FindConstant(name, out var known2) ? Of(known2) : null;
            case VbaType { IsModule: true } type:
                return type.FindConstant(name, out var known3) ? Of(known3) : null;
            default:
                return null;
        }
    }
}

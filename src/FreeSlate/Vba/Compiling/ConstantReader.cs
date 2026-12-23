using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>
/// Works out expressions that have to be constant: literals, other constants, members of enumerations, and operators between them.
/// </summary>
sealed class ConstantReader(Program program, ProgramModule module, Func<string, ConstantSymbol?>? local)
{
    /// <summary>The value and its type; null where it is no constant, which is noted.</summary>
    public (VbaValue Value, DataType Type)? Read(Expression expression)
    {
        switch (expression)
        {
            case LiteralExpression literal:
                return Of(literal.Value);
            case ParenthesizedExpression inner:
                return Read(inner.Inner);
            case NameExpression name:
                return Find(name.Name) ?? Wrong(expression);
            case MemberExpression { Bang: false } member:
                return Member(member) ?? Wrong(expression);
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
            left = step.Operator == Operator.Is ? Wrong(step) : Work(step, () => VbaOperators.Binary(step.Operator, a.Value, b.Value, true, VbaRegion.English, module.ComparesText));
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
            module.Note(e.Number switch { VbaErrors.Overflow => VbaErrorCode.Overflow, VbaErrors.DivisionByZero => VbaErrorCode.Overflow, _ => VbaErrorCode.TypeMismatch }, place);
            return null;
        }
    }

    static (VbaValue, DataType) Of(VbaValue value) => (value, DataType.Of(value.kind));

    (VbaValue, DataType)? Wrong(Expression expression)
    {
        module.Note(VbaErrorCode.ConstantRequired, expression);
        return null;
    }

    (VbaValue, DataType)? Of(ConstantSymbol symbol)
    {
        program.Evaluate(symbol, symbol.Module == module ? local : null);
        return (symbol.Value, symbol.Type);
    }

    (VbaValue, DataType)? Find(string name)
    {
        if (local?.Invoke(name) is { } mine)
            return Of(mine);
        if (module.Names.TryGetValue(name, out var symbol))
            return symbol is ConstantSymbol constant ? Of(constant) : null;
        return program.FindGlobal(name, module) switch { ConstantSymbol other => Of(other), VbaValue value => Of(value), _ => null };
    }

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
                return own.Members.Find(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is { } found ? Of(found) : null;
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
            default:
                return null;
        }
    }
}

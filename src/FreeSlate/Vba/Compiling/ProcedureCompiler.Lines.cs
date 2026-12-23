using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

sealed partial class ProcedureCompiler
{
    /// <summary>
    /// Makes code for a line of the immediate window, or for a watch: an expression, with or without "?" before it, whose value is in the first
    /// slot for expressions afterwards, or statements. With a procedure it sees that one's variables, and its slots lie above those in use.
    /// </summary>
    /// <param name="module">The module whose names it sees.</param>
    /// <param name="context">The procedure that stands; null for none.</param>
    /// <param name="line">The line.</param>
    /// <param name="room">The first slot that is free.</param>
    /// <exception cref="VbaCompileException">The line is neither an expression nor a statement.</exception>
    public static Procedure CompileLine(ProgramModule module, Procedure? context, string line, int room)
    {
        var asked = line.TrimStart().StartsWith('?');
        var text = asked ? line.TrimStart()[1..] : line;
        var before = module.Errors.Count;
        var (body, value, syntax) = VbaParser.ReadLine(text, expression: asked);
        // "a = 5" gives a value to a. What is no statement, or only names something, is an expression if it can be.
        if (!asked && (syntax.Errors.Count > 0 || body.Statements is [CallStatement { SaysCall: false }]))
        {
            var other = VbaParser.ReadLine(text, expression: true);
            if (other.Module.Errors.Count == 0 || syntax.Errors.Count > 0 && other.Module.Errors[0].Start > syntax.Errors[0].Start)
                (body, value, syntax) = other;
        }
        if (syntax.Errors.Count > 0)
            throw new VbaCompileException([.. syntax.Errors]);
        var procedure = new Procedure
        {
            Name = context?.Name ?? "Immediate", Module = module, Kind = ProcedureKind.Sub, Access = Access.Private, Parameters = context?.Parameters ?? [],
        };
        room = Math.Max(room, FirstParameter + procedure.Parameters.Length);
        var compiler = new ProcedureCompiler(procedure, room + 1 + LineSlots) { isLine = true, lineBase = room };
        compiler.See(context);
        compiler.Begin(0, text.Length);
        // A line that is a call without a value ("Update 5") is no expression.
        if (value != null && !(value is NameExpression or MemberExpression or IndexExpression && compiler.GivesNothing(value)))
        {
            var read = compiler.Read(value);
            compiler.Emit(Op.Move, context == null ? ResultSlot : room, read.Slot);
        }
        else
        {
            if (value != null)
                (body, _, _) = VbaParser.ReadLine(text, expression: false);
            compiler.CollectLabels(body);
            compiler.CompileBlock(body);
            compiler.PatchLabels();
        }
        compiler.Begin(text.Length, text.Length);
        compiler.Emit(Op.Return);
        compiler.FinishLine(procedure);
        if (module.Errors.Count == before)
            return procedure;
        // What is wrong with the line is not wrong with the module.
        var errors = module.Errors[before..];
        module.Errors.RemoveRange(before, module.Errors.Count - before);
        throw new VbaCompileException(errors);
    }

    /// <summary>
    /// Whether it is a line of its own, not a procedure: what it gives, the variables it makes and what its expressions need lie in this order above the
    /// slots of the procedure it stands in.
    /// </summary>
    bool isLine;
    int lineBase;

    /// <summary>How many variables a line may make, those of its loops counted too.</summary>
    const int LineSlots = 64;

    void CheckLine()
    {
        if (!isLine || locals.Count <= LineSlots)
            return;
        throw new VbaCompileException([VbaParser.Error(module.Syntax, module.Name, VbaErrorCode.TooManyLocals, 0, 0, null)]);
    }

    /// <summary>Whether a name leads to a Sub, which gives no value.</summary>
    bool GivesNothing(Expression expression)
    {
        var target = expression is IndexExpression index ? index.Target : expression;
        var found = target switch
        {
            NameExpression name => Find(name.Name),
            MemberExpression { Target: { } owner } member when Namespace(owner) is { } outer => FindInside(outer, member.Name),
            _ => null,
        };
        return found is ProcedureGroup { Call.IsFunction: false } or VbaTypeMember { GivesNothing: true } or GlobalMember { Member.GivesNothing: true } or DeclareSymbol { Syntax.IsFunction: false };
    }

    void FinishLine(Procedure target)
    {
        foreach (ref var instruction in System.Runtime.InteropServices.CollectionsMarshal.AsSpan(code))
        {
            if (instruction.Op == Op.Sweep)
                (instruction.A, instruction.B) = (firstTemp, highest - firstTemp);
        }
        target.FirstTemp = lineBase;
        target.FrameSize = highest + SpareSlots;
        FinishFrame(target);
        target.IsCompiled = true;
    }
}

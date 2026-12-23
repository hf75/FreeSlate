using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

sealed partial class ProcedureCompiler
{
    /// <summary>For an editor: asks something at a place of a program. The code made on the way runs nowhere, and what is wrong is said to nobody.</summary>
    /// <param name="module">The module.</param>
    /// <param name="context">The procedure around the place, compiled; null for none.</param>
    /// <param name="withs">What the With blocks around it name, the innermost last.</param>
    /// <param name="ask">What is asked.</param>
    public static T? Look<T>(ProgramModule module, Procedure? context, List<Expression> withs, Func<ProcedureCompiler, T?> ask) where T : class
    {
        T? answer = null;
        var probe = new Procedure { Name = context?.Name ?? "", Module = module, Kind = ProcedureKind.Sub, Access = Access.Private, Parameters = context?.Parameters ?? [] };
        module.For(probe, p =>
        {
            var compiler = new ProcedureCompiler(p);
            compiler.See(context);
            try
            {
                foreach (var target in withs)
                    compiler.withs.Add(compiler.ReadTarget(target));
                answer = ask(compiler);
            }
            catch (VbaCompileException)
            {
            }
        });
        return answer;
    }

    /// <summary>The names of a procedure, for a line that stands in it.</summary>
    void See(Procedure? context)
    {
        if (context == null)
            return;
        foreach (var variable in context.Variables)
            variables.TryAdd(variable.Name, variable);
        foreach (var constant in context.LocalConstants)
            localConstants.TryAdd(constant.Name, constant);
        if (context.IsFunction)
            variables.TryAdd(context.Name, new VariableSymbol(context.Name, Access.Private, context.Result, Storage.Local, ResultSlot, 0, 0) { Module = module });
    }

    /// <summary>What stands before a dot: the library, module or enumeration it names, or its type. Null stands for the innermost With block.</summary>
    public object? Owner(Expression? target)
    {
        if (target == null)
            return withs.Count > 0 ? withs[^1].Type : null;
        return Namespace(target) ?? Locate(target).Type;
    }

    /// <summary>What a name before a parenthesis calls: a procedure of the program, one of a DLL, or a member of a library.</summary>
    public object? Target(Expression callee)
    {
        var place = Locate(callee, isCalled: true);
        if (place.Call is not { } call)
            return place.Type.Class is VbaType type ? type.Default : (place.Type.Class as ProgramModule)?.DefaultMember;
        // A property without parameters that gives an object: what is meant is that one's default member.
        if (!call.TakesArguments && place.Type.Class is VbaType { Default: { } member })
            return member;
        return (object?)call.Group ?? (object?)call.Declare ?? call.Member;
    }
}

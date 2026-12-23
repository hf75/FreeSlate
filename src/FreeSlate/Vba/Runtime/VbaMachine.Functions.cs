using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

/// <summary>
/// Asked before a program calls a member of a host's object that may change something, while it is to change nothing: a function a formula calls.
/// </summary>
interface IVbaGuard
{
    /// <summary>Whether the member is called; where not, it gives nothing and the program goes on. It may raise an error instead.</summary>
    bool Allows(VbaTypeMember member, VbaMemberKinds kinds, VbaArguments arguments);
}

// Functions a host calls many times and quickly: for each cell whose formula names one.
public sealed partial class VbaMachine
{
    /// <summary>Who is asked before members of the host's objects are called; null where all may be.</summary>
    internal IVbaGuard? Guard { get; set; }

    /// <summary>Whether the modules still have the text the program was made of; where not, <see cref="Reset"/> reads it again.</summary>
    internal bool IsCurrent => program == null || program.IsCurrent;

    /// <summary>Calls a procedure of a standard module, and gives what it gives, where the host answers at once.</summary>
    /// <param name="procedure">The procedure.</param>
    /// <param name="arguments">One value for each parameter, of the parameter's type.</param>
    internal VbaValue Call(Procedure procedure, ReadOnlySpan<VbaValue> arguments)
    {
        if (active.Count == 0)
        {
            steps = 0;
            stopping = false;
        }
        Compile(procedure);
        var run = new Execution(this) { Below = active.Count > 0 ? active[^1] : null, IsNested = Running != null };
        run.Begin(procedure, null, arguments);
        active.Add(run);
        return Finish(run);
    }
}

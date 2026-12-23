using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

/// <summary>Why a program stands.</summary>
public enum VbaPauseReason
{
    None,

    /// <summary>It came to a line with a breakpoint.</summary>
    Breakpoint,

    /// <summary>The step that was asked for is done.</summary>
    Step,

    /// <summary>The statement Stop.</summary>
    Stop,

    /// <summary>Debug.Assert, and what it says does not hold.</summary>
    Assert,

    /// <summary>An error that no procedure handles.</summary>
    Error,
}

/// <summary>How a program that stands goes on.</summary>
public enum VbaStep
{
    /// <summary>Until the next breakpoint.</summary>
    Continue,

    /// <summary>One statement, into the procedures it calls.</summary>
    Into,

    /// <summary>One statement, with the procedures it calls.</summary>
    Over,

    /// <summary>Until the procedure has ended.</summary>
    Out,

    /// <summary>Not at all: the run is over. An error that made it stand comes out of it.</summary>
    Stop,
}

public sealed partial class VbaMachine
{
    readonly HashSet<(string Module, int Line)> breakpoints = [];
    VbaStep stepping = VbaStep.Continue;
    int stepDepth;

    /// <summary>
    /// Whether the machine stands where an error is that no procedure handles, instead of ending the run: <see cref="IVbaHost.Paused"/> shows the
    /// place, and the statement is done again when the program goes on.
    /// </summary>
    public bool PausesAtErrors { get; set; }

    /// <summary>The error the machine stands at.</summary>
    internal VbaException? Unhandled { get; set; }

    /// <summary>The breakpoints: modules and their lines, from 0.</summary>
    public IReadOnlyCollection<(string Module, int Line)> Breakpoints => breakpoints;

    /// <summary>
    /// Sets or clears a breakpoint: the machine stands before the first statement of the line and asks <see cref="IVbaHost.Paused"/>; the lines that begin and
    /// end a procedure count too. False where no statement begins on the line; nothing is set then.
    /// </summary>
    public bool SetBreakpoint(string module, int line, bool isSet = true)
    {
        if (Program.Find(module) is not { } known)
            return false;
        if (!isSet)
        {
            var was = breakpoints.Remove((known.Name, line));
            Arm(known);
            return was;
        }
        ProcedureCompiler.Compile(known);
        if (!known.Procedures.Exists(p => Array.Exists(p.Statements, s => known.Syntax.LineOf(s.Start) == line)))
            return false;
        breakpoints.Add((known.Name, line));
        Arm(known);
        return true;
    }

    public void ClearBreakpoints()
    {
        breakpoints.Clear();
        ArmAll();
    }

    /// <summary>Lets the next run stand at the line that begins its procedure: what single steps begin with.</summary>
    public void StepInto()
    {
        (stepping, stepDepth) = (VbaStep.Into, 0);
        ArmAll();
    }

    bool IsStepping => stepping is VbaStep.Into or VbaStep.Over or VbaStep.Out;

    void ArmAll()
    {
        if (program == null)
            return;
        foreach (var module in program.Modules)
            Arm(module);
    }

    /// <summary>Marks the statements where the machine has to look whether it stands: those with a breakpoint, all of them while it steps.</summary>
    void Arm(ProgramModule module)
    {
        foreach (var procedure in module.Procedures)
            Arm(procedure);
    }

    void Arm(Procedure procedure)
    {
        if (breakpoints.Count == 0 && !IsStepping && !procedure.IsArmed)
            return;
        var module = procedure.Module;
        var last = -1;
        procedure.IsArmed = false;
        foreach (var statement in procedure.Statements)
        {
            if (statement.Code >= procedure.Code.Length)
                continue;
            ref var op = ref procedure.Code[statement.Code].Op;
            var line = breakpoints.Count > 0 ? module.Syntax.LineOf(statement.Start) : -1;
            var stands = IsStepping || line >= 0 && line != last && breakpoints.Contains((module.Name, line));
            op = stands ? op | Op.Pause : op & ~Op.Pause;
            procedure.IsArmed |= stands;
            last = line;
        }
    }

    /// <summary>How many procedures stand on the stacks of all runs.</summary>
    internal int Depth
    {
        get
        {
            var depth = 0;
            foreach (var run in active)
                depth += run.Depth;
            return depth;
        }
    }

    /// <summary>Whether to stand at a statement that is marked.</summary>
    internal VbaPauseReason StandsAt(Procedure procedure, int pc)
    {
        if (breakpoints.Count > 0)
        {
            var at = procedure.StatementAt(pc);
            var line = procedure.Module.Syntax.LineOf(procedure.Statements[at].Start);
            if (breakpoints.Contains((procedure.Module.Name, line)) && (at == 0 || procedure.Module.Syntax.LineOf(procedure.Statements[at - 1].Start) != line))
                return VbaPauseReason.Breakpoint;
        }
        return stepping switch
        {
            VbaStep.Into => VbaPauseReason.Step,
            VbaStep.Over when Depth <= stepDepth => VbaPauseReason.Step,
            VbaStep.Out when Depth < stepDepth => VbaPauseReason.Step,
            _ => VbaPauseReason.None,
        };
    }

    void GoOn(Execution run, VbaStep step)
    {
        if (step == VbaStep.Stop)
        {
            var error = run.Stands == VbaPauseReason.Error ? Unhandled : null;
            Unhandled = null;
            throw error ?? (Exception)new OperationCanceledException("The program was stopped.");
        }
        Unhandled = null;
        var was = IsStepping;
        (stepping, stepDepth) = (step, Depth);
        if (was != IsStepping)
            ArmAll();
        run.GoOn();
    }

    // ---- The immediate window

    /// <summary>
    /// Carries out a line as the immediate window does: "? 1 + 2" gives 3, "a = 5" is a statement and gives Empty. An expression that is no statement needs no "?"; whether a is 5 only
    /// "? a = 5" asks. The line sees what is public in the project; while a program stands, <see cref="VbaCall.EvaluateAsync"/> sees its variables too.
    /// </summary>
    /// <exception cref="VbaCompileException">The line is no statement.</exception>
    /// <exception cref="VbaException">An error in the line.</exception>
    public ValueTask<VbaValue> EvaluateAsync(string line)
    {
        ArgumentNullException.ThrowIfNull(line);
        var code = ProcedureCompiler.CompileLine(Program.Immediate, null, line, 0);
        return FinishAsync(Begin(code));
    }

    Execution Begin(Procedure code)
    {
        if (active.Count == 0)
        {
            steps = 0;
            stopping = false;
        }
        var run = new Execution(this) { Below = active.Count > 0 ? active[^1] : null, IsNested = Running != null };
        run.Begin(code, null, []);
        active.Add(run);
        return run;
    }

    internal async ValueTask<VbaValue> EvaluateAsync(Execution run, int frame, string line)
    {
        ref readonly var there = ref run.Frames[frame];
        var code = ProcedureCompiler.CompileLine(there.Procedure.Module, there.Procedure, line, run.RoomAbove(frame));
        var before = run.BeginInside(frame, code);
        try
        {
            while (true)
            {
                switch (run.Execute())
                {
                    case Halt.Done:
                        return run.EndInside(before);
                    case Halt.Waiting:
                        VbaValue answer;
                        try
                        {
                            answer = await run.Waiting;
                        }
                        catch (Exception e)
                        {
                            run.Fail(e);
                            break;
                        }
                        run.Answer(answer);
                        break;
                    case Halt.Paused:
                        // A breakpoint in what the line calls does not stand: a program stands already.
                        run.GoOn();
                        break;
                }
            }
        }
        catch
        {
            run.EndInside(before);
            throw;
        }
    }
}

/// <summary>A program that stands, for a debugger: where, why, and what it was doing.</summary>
public sealed class VbaPause
{
    internal VbaPause(VbaMachine machine, Execution run)
    {
        (Machine, Reason, Error) = (machine, run.Stands, machine.Unhandled);
        var calls = new List<VbaCall>();
        for (var i = machine.Active.Count - 1; i >= 0 && calls.Count < 1000; i--)
        {
            var execution = machine.Active[i];
            for (var j = execution.Depth - 1; j >= 0 && calls.Count < 1000; j--)
                calls.Add(new VbaCall(machine, execution, j));
        }
        Calls = calls;
    }

    public VbaMachine Machine { get; }

    public VbaPauseReason Reason { get; }

    /// <summary>The error it stands at, for <see cref="VbaPauseReason.Error"/>.</summary>
    public VbaException? Error { get; }

    /// <summary>The procedures that called each other, the innermost first; at least one.</summary>
    public IReadOnlyList<VbaCall> Calls { get; }
}

/// <summary>A procedure that runs, while the program stands: its place and its variables.</summary>
public sealed class VbaCall
{
    readonly VbaMachine machine;
    readonly Execution run;
    readonly int frame;

    internal VbaCall(VbaMachine machine, Execution run, int frame)
    {
        (this.machine, this.run, this.frame) = (machine, run, frame);
        Place = run.PlaceOf(frame);
        (Start, Length) = run.StatementOf(frame);
    }

    /// <summary>The module, the procedure and the line.</summary>
    public VbaPlace Place { get; }

    /// <summary>Where the statement to be done next (of a caller: the one that calls) begins in the module's text.</summary>
    public int Start { get; }

    public int Length { get; }

    /// <summary>What a function gives, by its name, the parameters and variables of the procedure, then Me with its variables, or those of the module.</summary>
    public IReadOnlyList<VbaVariable> Variables => run.VariablesOf(frame);

    /// <summary>
    /// Works out an expression ("? a + 1", "a + 1") or carries out a statement ("a = 5") where the procedure stands, with its variables.
    /// </summary>
    /// <exception cref="VbaCompileException">The line is neither.</exception>
    /// <exception cref="VbaException">An error in the line.</exception>
    public ValueTask<VbaValue> EvaluateAsync(string line)
    {
        ArgumentNullException.ThrowIfNull(line);
        return machine.EvaluateAsync(run, frame, line);
    }

    /// <summary>
    /// Lets the procedure go on at the first statement of another line of it, which has to be the innermost one: what is between is not done.
    /// </summary>
    /// <returns>False where no statement of the procedure begins on the line.</returns>
    public bool GoTo(int line) => run.GoTo(frame, line);

    public override string ToString() => Place.ToString();
}

/// <summary>A variable of a program that stands, or an element or a field of one, to be looked at and changed.</summary>
public sealed class VbaVariable
{
    readonly Func<VbaValue> get;
    readonly Action<VbaValue>? set;

    internal VbaVariable(string name, string typeName, Func<VbaValue> get, Action<VbaValue>? set) => (Name, TypeName, this.get, this.set) = (name, typeName, get, set);

    /// <summary>Its name; for an element its indices: "(1, 2)".</summary>
    public string Name { get; }

    /// <summary>The type it is declared with.</summary>
    public string TypeName { get; }

    public bool CanChange => set != null;

    /// <summary>What is in it. A value it is given becomes one of its type.</summary>
    /// <exception cref="VbaException">The value does not become one of the type.</exception>
    /// <exception cref="InvalidOperationException">It cannot be changed: an array, an object, a user-defined type.</exception>
    public VbaValue Value
    {
        get => get();
        set => (set ?? throw new InvalidOperationException($"{Name} holds others, and only those can be changed."))(value);
    }

    /// <summary>The elements of an array (the first 1,000), the fields of a user-defined type, the variables of an object of the program; empty for others.</summary>
    public IReadOnlyList<VbaVariable> Parts
    {
        get
        {
            var value = get();
            return value.kind switch
            {
                VbaKind.Array => Elements((VbaArray)value.o!),
                VbaKind.Record => Fields(value.RecordValue),
                VbaKind.Object when value.o is VbaInstance made => Fields(made.Class, made.Fields),
                _ => [],
            };
        }
    }

    internal static List<VbaVariable> Fields(ProgramModule module, VbaValue[] values)
    {
        var fields = new List<VbaVariable>();
        foreach (var variable in module.Variables)
        {
            if (variable.StaticIn == null)
                fields.Add(In(variable.Name, variable.Type, values, variable.Index));
        }
        return fields;
    }

    static List<VbaVariable> Fields(VbaRecord record)
    {
        var fields = new List<VbaVariable>();
        for (var i = 0; i < record.fields.Length; i++)
            fields.Add(In(record.Type.Fields[i].Name, record.Type.Fields[i].Type, record.fields, i));
        return fields;
    }

    internal static VbaVariable In(string name, DataType type, VbaValue[] values, int index) =>
        new(name, type.Name, () => values[index], type.IsArray || type.IsRecord || type.IsObject ? null : value => values[index] = Fitted(type, value));

    internal static VbaValue Fitted(DataType type, VbaValue value) => type.IsVariant ? value : type.FixedLength > 0 ? VbaValue.RawText(type.Fit(value.ToText())) : VbaRegion.Current.Convert(value, type.Kind);

    static List<VbaVariable> Elements(VbaArray array)
    {
        var elements = new List<VbaVariable>();
        var indices = new int[array.Rank];
        for (var i = 0; i < Math.Min(array.Length, 1000); i++)
        {
            var (rest, position) = (i, i);
            for (var j = 0; j < indices.Length; j++)
            {
                indices[j] = array.lower[j] + rest % array.count[j];
                rest /= array.count[j];
            }
            elements.Add(new VbaVariable("(" + string.Join(", ", indices) + ")", array.type.Name, () => position < array.Length ? array.Get(position) : default,
                array.type.IsObject || array.type.IsRecord ? null : value => array.Set(position, value)));
        }
        return elements;
    }

    public override string ToString() => $"{Name} As {TypeName} = {Value}";
}

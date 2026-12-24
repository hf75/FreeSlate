using System.Diagnostics;
using System.Runtime.CompilerServices;
using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

/// <summary>Why the loop of a run gave control back.</summary>
enum Halt : byte
{
    /// <summary>The procedure the run began with has ended.</summary>
    Done,

    /// <summary>A member of the host answers later.</summary>
    Waiting,

    /// <summary>Others should have a turn.</summary>
    Sliced,

    /// <summary>It stands for a debugger.</summary>
    Paused,
}

/// <summary>How far a call got at once.</summary>
enum Step : byte
{
    Done,

    /// <summary>A procedure of the program was entered: its result comes when it ends.</summary>
    Entered,

    /// <summary>The host answers later.</summary>
    Waits,
}

/// <summary>A procedure that runs: where its slots begin, where it goes on, how it handles errors.</summary>
struct Frame
{
    public Procedure Procedure;

    /// <summary>The place of its first slot in the stack.</summary>
    public int Base;

    /// <summary>The next instruction.</summary>
    public int Pc;

    /// <summary>The place in the stack its result goes to; -1 where it stays in the first slot, -2 where nobody wants it.</summary>
    public int ResultTo;

    /// <summary>What On Error says: 0 for nothing, -1 for the next statement, else the instruction where the handler begins.</summary>
    public int Handler;

    /// <summary>The statement an error was in, for Resume.</summary>
    public int ErrorStatement;

    /// <summary>How many GoSub are open.</summary>
    public int GoSubs;

    /// <summary>Whether the handler is at work: another error goes to the caller.</summary>
    public bool Handling;

    /// <summary>Whether it handles an event: an error it does not handle itself ends the run, whatever the procedure that raised the event says of errors.</summary>
    public bool IsEvent;

    /// <summary>Where what it gives stands in the order in which objects nobody takes end, 0 where that is its own place.</summary>
    public int Order;

    /// <summary>The objects nobody holds any more since its statement began.</summary>
    public LetGoList? LetGo;

    /// <summary>An instruction to be done again when the procedure called for its operand has ended.</summary>
    public bool HasPending;
    public Instruction Pending;
}

/// <summary>"End" was met: everything stops, and variables are as at the beginning.</summary>
sealed class ProgramEnded : Exception;

/// <summary>
/// A run of a program: its stack and the procedures on it. A host that calls a procedure of the program while one runs (an event, a
/// function in a cell) begins another run, which stands above: each has a stack of its own, so the one below may go on
/// before the other has ended, where the host lets it.
/// </summary>
sealed partial class Execution
{
    readonly VbaMachine machine;
    readonly VbaRegion region;
    readonly MachineStack stack = new();
    Frame[] frames = new Frame[8];
    int count;

    /// <summary>The number of frames at which the run is done: others below it wait for it in the debugger.</summary>
    int floor;

    /// <summary>The instruction behind the one that is done: where an error came from.</summary>
    int at;

    int[] goSubs = [];
    int goSubCount;

    /// <summary>Rounds of loops and calls until <see cref="Look"/> looks around, and how many it gave out the last time.</summary>
    int budget = Quantum, given = Quantum;
    const int Quantum = 1000;

    /// <summary>With the instruction for "&amp;": what it makes goes back to where the first text came from, see <see cref="GrownText"/>.</summary>
    internal const int Growing = 2048;
    long sliceEnd = long.MaxValue;

    /// <summary>What the host answers later, and where it goes.</summary>
    ValueTask<VbaValue> waiting;
    int waitingSlot;
    DataType waitingType = DataType.Variant;

    VbaPauseReason stands;

    public Execution(VbaMachine machine) => (this.machine, region) = (machine, machine.Region);

    /// <summary>The run that stood on top when this one began.</summary>
    public Execution? Below { get; init; }

    /// <summary>Whether it was begun by what another run called, and stands above that on the stack of .NET.</summary>
    public bool IsNested { get; init; }

    /// <summary>Another run said End while this one waited.</summary>
    public bool IsEnded { get; set; }

    public ValueTask<VbaValue> Waiting => waiting;

    public VbaPauseReason Stands => stands;

    public int Depth => count;

    public ReadOnlySpan<Frame> Frames => frames.AsSpan(0, count);

    /// <summary>What the statement of the innermost procedure lets go.</summary>
    public LetGoList LetGoNow => count > 0 ? frames[count - 1].LetGo ??= new() : machine.Loose;

    /// <summary>What the first procedure gave, when it is done.</summary>
    public VbaValue Result => stack.Slots[0];

    /// <summary>Begins with a procedure; the arguments stand from slot 2 on and are arranged already.</summary>
    public void Begin(Procedure procedure, VbaInstance? me, ReadOnlySpan<VbaValue> arguments)
    {
        given = budget = (int)Math.Min(Quantum, machine.LeftSteps);
        stack.Ensure(ProcedureCompiler.FirstParameter + arguments.Length);
        stack.Slots[ProcedureCompiler.MeSlot] = VbaValue.Object(me);
        arguments.CopyTo(stack.Slots.AsSpan(ProcedureCompiler.FirstParameter));
        Enter(procedure, 0, -1);
    }

    /// <summary>How deep runs may stand in each other: each takes from the stack of .NET.</summary>
    const int MostNested = 200;

    /// <summary>
    /// Goes on until the run ends, has to wait or its slice of time is over (in ticks of the stopwatch; none for 0). Errors nobody handles
    /// come out as exceptions; the run is over then.
    /// </summary>
    public Halt Execute(long slice = 0)
    {
        var (before, below) = (VbaRegion.Current, machine.Running);
        if (machine.Nested >= MostNested)
            throw VbaErrors.Raise(VbaErrors.StackSpace);
        if (IsEnded)
            throw new ProgramEnded();
        VbaRegion.Current = region;
        machine.Running = this;
        machine.Nested++;
        sliceEnd = slice > 0 ? Stopwatch.GetTimestamp() + slice : long.MaxValue;
        try
        {
            while (true)
            {
                try
                {
                    return Loop();
                }
                catch (VbaException e)
                {
                    Handle(e);
                }
                catch (Exception e) when (Translated(e) is { } known)
                {
                    Handle(known);
                }
                if (stands == VbaPauseReason.Error)
                    return Halt.Paused;
            }
        }
        finally
        {
            machine.Nested--;
            machine.Running = below;
            VbaRegion.Current = before;
        }
    }

    /// <summary>
    /// What an exception of the host's is to a program: what Excel refuses is error 1004 with the reason; what a program of C# did
    /// wrong is no error of the macro's and goes on to whoever called it.
    /// </summary>
    internal static VbaException? Translated(Exception e) => e switch
    {
        InvalidOperationException or NotSupportedException or FormatException or InvalidDataException or ArgumentException => new VbaException(VbaErrors.ApplicationDefined, e.Message, inner: e),
        InvalidCastException => new VbaException(VbaErrors.TypeMismatch, inner: e),
        FileNotFoundException => new VbaException(VbaErrors.FileNotFound, inner: e),
        DirectoryNotFoundException => new VbaException(VbaErrors.PathNotFound, inner: e),
        UnauthorizedAccessException => new VbaException(VbaErrors.PermissionDenied, inner: e),
        IOException => new VbaException(VbaErrors.PathAccess, inner: e),
        OutOfMemoryException => new VbaException(VbaErrors.OutOfMemory, inner: e),
        _ => null,
    };

    /// <summary>The host has answered.</summary>
    public void Answer(in VbaValue value)
    {
        stack.Slots[waitingSlot] = Fitted(value, waitingType);
        waiting = default;
    }

    /// <summary>The host has answered with an error: a handler goes on, or the run is over and the error comes out.</summary>
    public void Fail(Exception e)
    {
        waiting = default;
        at = frames[count - 1].Pc;
        frames[count - 1].HasPending = false;
        Handle(e as VbaException ?? Translated(e) ?? throw Over(e));
    }

    Exception Over(Exception e)
    {
        Unwind(floor);
        return e;
    }

    /// <summary>Gives everything up: the run was stopped or an exception of the host's goes through it.</summary>
    public void Abort() => Unwind(floor);

    /// <summary>Whether others are to have a turn now.</summary>
    public bool IsSliceOver => sliceEnd != long.MaxValue && Stopwatch.GetTimestamp() >= sliceEnd;

    /// <summary>Looks around: whether somebody wants it to stop, whether the slice is over.</summary>
    bool Look()
    {
        machine.Count(given - Math.Max(budget, 0));
        given = budget = machine.LeftSteps < Quantum ? (int)machine.LeftSteps : Quantum;
        return IsSliceOver;
    }

    // ---- Frames

    /// <summary>How many procedures may have called each other: beyond that a program is out of stack space (error 28).</summary>
    const int MostFrames = 20_000;

    /// <summary>
    /// Enters a procedure whose slots begin at a place of the stack; its object and its arguments stand there already.
    /// </summary>
    void Enter(Procedure procedure, int start, int resultTo)
    {
        if (!procedure.IsCompiled || procedure.Errors.Count > 0)
            machine.Compile(procedure);
        if (count >= MostFrames)
            throw VbaErrors.Raise(VbaErrors.StackSpace);
        stack.Ensure(start + procedure.FrameSize);
        if (count == frames.Length)
            Array.Resize(ref frames, frames.Length * 2);
        var slots = stack.Slots.AsSpan(start);
        slots[ProcedureCompiler.ResultSlot] = procedure.ResultInitial;
        procedure.Locals.CopyTo(slots[procedure.FirstLocal..]);
        foreach (var (slot, type) in procedure.Made)
            slots[slot] = type.Initial;
        if (machine.Counts)
        {
            foreach (var slot in procedure.Counted)
                machine.Hold(slots[slot]);
            slots[procedure.FirstTemp..procedure.FrameSize].Clear();
        }
        ref var frame = ref frames[count++];
        frame = default;
        (frame.Procedure, frame.Base, frame.ResultTo) = (procedure, start, resultTo);
    }

    /// <summary>Enters a procedure above all slots of the one that runs: for a call the text does not name.</summary>
    void EnterAbove(Procedure procedure, VbaInstance? me, int resultTo, params ReadOnlySpan<VbaValue> arguments)
    {
        ref var now = ref frames[count - 1];
        var start = now.Base + now.Procedure.FrameSize;
        stack.Ensure(start + ProcedureCompiler.FirstParameter + arguments.Length);
        stack.Slots[start + ProcedureCompiler.MeSlot] = VbaValue.Object(me);
        arguments.CopyTo(stack.Slots.AsSpan(start + ProcedureCompiler.FirstParameter));
        Enter(procedure, start, resultTo);
    }

    /// <summary>The innermost procedure ends; true where the run is done with it.</summary>
    bool Leave()
    {
        ref var frame = ref frames[count - 1];
        var procedure = frame.Procedure;
        foreach (var walk in procedure.Walks)
            Release(ref stack.Slots[frame.Base + walk]);
        if (machine.Counts)
        {
            // Objects only this procedure held end before the caller goes on. What it gives stays: the caller has it from now on.
            LetGo(ref frame);
            if (frame.LetGo is { IsEmpty: false })
            {
                frame.Pc--;
                if (Sweep())
                    return false;
            }
        }
        // The end of a handler is the end of its error.
        if (frame.Handling)
            machine.Error.Clear();
        goSubCount -= frame.GoSubs;
        var (start, to, order) = (frame.Base, frame.ResultTo, frame.Order);
        Pop();
        if (to >= 0)
            stack.Slots[to] = stack.Slots[start];
        if (machine.Counts && count > floor && procedure.Result.HoldsObjects)
            machine.Drop(stack.Slots[start], to >= 0 ? to : order != 0 ? order : start);
        return count == floor;
    }

    /// <summary>
    /// The place of an argument in the order in which the objects end that nobody took: those in a ParamArray first, then those for parameters of a class, then those for
    /// Variants, each from the first on.
    /// </summary>
    static int PlaceOf(int slot, int kind) => kind switch { 1 => slot + (1 << 24), 2 => slot - (1 << 24), _ => slot };

    /// <summary>The innermost procedure is over; what it let go and a caller's expression still works with is the caller's.</summary>
    void Pop()
    {
        ref var frame = ref frames[count - 1];
        var rest = frame.LetGo;
        frame = default;
        count--;
        if (rest is { IsEmpty: false })
            LetGoNow.Take(rest);
    }

    void LetGo(ref Frame frame)
    {
        foreach (var slot in frame.Procedure.Counted)
        {
            ref var held = ref stack.Slots[frame.Base + slot];
            var value = held;
            held = default;
            machine.Drop(value);
        }
    }

    /// <summary>Takes procedures off the stack until so many are left.</summary>
    void Unwind(int left)
    {
        while (count > left)
        {
            ref var frame = ref frames[count - 1];
            foreach (var walk in frame.Procedure.Walks)
                Release(ref stack.Slots[frame.Base + walk]);
            if (machine.Counts)
                LetGo(ref frame);
            goSubCount -= frame.GoSubs;
            Pop();
        }
    }

    void PushReturn(ref Frame frame, int pc)
    {
        if (goSubCount == goSubs.Length)
        {
            if (goSubs.Length >= MostFrames)
                throw VbaErrors.Raise(VbaErrors.StackSpace);
            Array.Resize(ref goSubs, Math.Max(8, goSubs.Length * 2));
        }
        goSubs[goSubCount++] = pc;
        frame.GoSubs++;
    }

    // ---- Errors

    /// <summary>
    /// Finds who handles an error: the innermost procedure whose handler is not at work already. Those above it end. Where nobody does,
    /// the error comes out of the run.
    /// </summary>
    void Handle(VbaException error)
    {
        frames[count - 1].HasPending = false;
        if (error.Places.Count == 0)
            error.Places = Places();
        var handler = count - 1;
        while (handler >= floor && (frames[handler].Handler == 0 || frames[handler].Handling))
            handler = frames[handler].IsEvent ? -1 : handler - 1;
        machine.Error.Take(error, machine.Project.Name);
        if (handler < floor)
        {
            if (machine.PausesAtErrors && stands != VbaPauseReason.Error)
            {
                // The debugger shows the statement; the program goes on from there if somebody says so.
                stands = VbaPauseReason.Error;
                machine.Unhandled = error;
                frames[count - 1].Pc = Math.Max(0, at - 1);
                return;
            }
            stands = VbaPauseReason.None;
            Unwind(floor);
            throw error;
        }
        var pc = handler == count - 1 ? at : frames[handler].Pc;
        Unwind(handler + 1);
        ref var frame = ref frames[handler];
        frame.HasPending = false;
        frame.ErrorStatement = frame.Procedure.StatementAt(Math.Max(0, pc - 1));
        machine.Error.Line = frame.Procedure.LineAt(Math.Max(0, pc - 1));
        if (frame.Handler < 0)
        {
            frame.Pc = NextStatement(frame.Procedure, frame.ErrorStatement);
            return;
        }
        frame.Handling = true;
        frame.Pc = frame.Handler;
    }

    static int NextStatement(Procedure procedure, int statement) => statement + 1 < procedure.Statements.Length ? procedure.Statements[statement + 1].Code : procedure.Code.Length - 1;

    /// <summary>Where the program stands, the innermost procedure first, those of the runs below behind.</summary>
    public List<VbaPlace> Places()
    {
        var places = new List<VbaPlace>();
        for (var run = this; run != null && places.Count < 1000; run = run.Below)
        {
            for (var i = run.count - 1; i >= 0 && places.Count < 1000; i--)
                places.Add(run.PlaceOf(i));
        }
        return places;
    }

    public VbaPlace PlaceOf(int frame)
    {
        ref var there = ref frames[frame];
        var procedure = there.Procedure;
        var pc = frame == count - 1 ? Math.Max(at, there.Pc) : there.Pc;
        var statement = procedure.StatementAt(Math.Max(0, pc - 1));
        return new VbaPlace(procedure.Module.Name, procedure.Name, statement < 0 ? 0 : procedure.Module.Syntax.LineOf(procedure.Statements[statement].Start));
    }

    void SetHandler(ref Frame frame, int handler)
    {
        machine.Error.Clear();
        machine.Error.Line = 0;
        if (handler == -2)
            frame.Handling = false;
        else
            frame.Handler = handler;
    }

    int Resume(ref Frame frame, int kind, int target)
    {
        if (!frame.Handling)
            throw VbaErrors.Raise(VbaErrors.ResumeWithoutError);
        frame.Handling = false;
        machine.Error.Clear();
        machine.Error.Line = 0;
        return kind switch { 0 => frame.Procedure.Statements[Math.Max(0, frame.ErrorStatement)].Code, 1 => NextStatement(frame.Procedure, frame.ErrorStatement), _ => target };
    }

    /// <summary>The Error statement: an error by its number, with the text the language has for it.</summary>
    static VbaException RaiseNumber(int number) => number is <= 0 or > 65535 ? VbaErrors.Invalid() : new VbaException(number);

    /// <summary>Whether the module of the running procedure compares texts by language (Option Compare Text).</summary>
    public bool ComparesText => count > 0 && frames[count - 1].Procedure.Module.ComparesText;
}

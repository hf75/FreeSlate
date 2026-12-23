using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

sealed partial class Execution
{
    /// <summary>The instruction it stood at and goes on from: it does not stand there again at once.</summary>
    int passes = -1;

    /// <summary>Whether to stand at a statement: its first instruction is marked.</summary>
    bool StandsHere(int pc)
    {
        if (passes == pc)
        {
            passes = -1;
            return false;
        }
        if (floor > 0)
            return false;
        stands = machine.StandsAt(frames[count - 1].Procedure, pc);
        return stands != VbaPauseReason.None;
    }

    public void GoOn()
    {
        passes = stands is VbaPauseReason.Breakpoint or VbaPauseReason.Step or VbaPauseReason.Error ? frames[count - 1].Pc : -1;
        stands = VbaPauseReason.None;
    }

    /// <summary>The statement a procedure is at.</summary>
    public (int Start, int Length) StatementOf(int frame)
    {
        ref var there = ref frames[frame];
        var pc = frame == count - 1 && stands is VbaPauseReason.Breakpoint or VbaPauseReason.Step or VbaPauseReason.Error ? there.Pc : Math.Max(0, there.Pc - 1);
        var statement = there.Procedure.StatementAt(pc);
        if (statement < 0)
            return (0, 0);
        var place = there.Procedure.Statements[statement];
        return (place.Start, place.End - place.Start);
    }

    /// <summary>The variables of a procedure that runs, and those of its object or its module.</summary>
    public List<VbaVariable> VariablesOf(int frame)
    {
        var there = frames[frame];
        var variables = new List<VbaVariable>();
        var module = there.Procedure.Module;
        var me = stack.Slots[there.Base + Me].AsObject as VbaInstance;
        if (there.Procedure.IsFunction)
            Add(there.Procedure.Name, there.Procedure.Result, 0);
        foreach (var variable in there.Procedure.Variables)
        {
            // What a procedure keeps between its calls lies with the variables of its object or its module.
            if (variable.StaticIn != null)
                variables.Add(VbaVariable.In(variable.Name, variable.Type, module.IsClass && me != null ? me.Fields : module.Values, variable.Index));
            else
                Add(variable.Name, variable.Type, variable.Index);
        }

        void Add(string name, DataType type, int slot)
        {
            var place = there.Base + slot;
            variables.Add(new VbaVariable(name, type.Name, Get, type.IsArray || type.IsRecord || type.IsObject ? null : value =>
            {
                var fitted = VbaVariable.Fitted(type, value);
                if (stack.Slots[place].kind == VbaKind.Reference)
                    ByReference.Store(stack.Slots[place], fitted);
                else
                    stack.Slots[place] = fitted;
            }));

            VbaValue Get()
            {
                ref var value = ref stack.Slots[place];
                return value.kind == VbaKind.Reference ? ByReference.Load(value) : value;
            }
        }

        if (module.IsClass && me != null)
            variables.Add(new VbaVariable("Me", module.Name, () => VbaValue.Object(me), null));
        else
            variables.AddRange(VbaVariable.Fields(module, module.Values));
        return variables;
    }

    /// <summary>Goes on at another line of the innermost procedure.</summary>
    public bool GoTo(int frame, int line)
    {
        if (frame != count - 1 || stands == VbaPauseReason.None)
            return false;
        ref var there = ref frames[frame];
        var syntax = there.Procedure.Module.Syntax;
        foreach (var statement in there.Procedure.Statements)
        {
            if (syntax.LineOf(statement.Start) != line)
                continue;
            there.Pc = statement.Code;
            there.HasPending = false;
            // It stands there now, and goes on from there.
            stands = VbaPauseReason.Step;
            return true;
        }
        return false;
    }

    // ---- A line worked out where a procedure stands

    /// <summary>The first slot, counted from a procedure's own, that no procedure on the stack uses.</summary>
    public int RoomAbove(int frame) => frames[count - 1].Base + frames[count - 1].Procedure.FrameSize - frames[frame].Base;

    /// <summary>What is put aside while a line is worked out.</summary>
    public readonly record struct Outside(int Floor, int At, VbaPauseReason Stands, int Passes, int Result);

    /// <summary>Begins code that shares the slots of a procedure which stands.</summary>
    public Outside BeginInside(int frame, Procedure code)
    {
        var there = frames[frame];
        var before = new Outside(floor, at, stands, passes, there.Base + code.FirstTemp);
        stack.Ensure(there.Base + code.FrameSize);
        stack.Slots.AsSpan(there.Base + code.FirstTemp, code.FrameSize - code.FirstTemp).Clear();
        code.Locals.CopyTo(stack.Slots.AsSpan(there.Base + code.FirstLocal));
        foreach (var (slot, type) in code.Made)
            stack.Slots[there.Base + slot] = type.Initial;
        if (count == frames.Length)
            Array.Resize(ref frames, frames.Length * 2);
        floor = count;
        ref var made = ref frames[count++];
        made = default;
        (made.Procedure, made.Base, made.ResultTo) = (code, there.Base, -2);
        stands = VbaPauseReason.None;
        return before;
    }

    /// <summary>The line is done, or an error ended it: all is as it was before. Gives what stands in its first slot.</summary>
    public VbaValue EndInside(Outside before)
    {
        Unwind(floor);
        var result = stack.Slots[before.Result];
        (floor, at, stands, passes) = (before.Floor, before.At, before.Stands, before.Passes);
        return result;
    }
}

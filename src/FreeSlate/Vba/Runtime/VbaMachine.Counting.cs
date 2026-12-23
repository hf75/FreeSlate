using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

/// <summary>
/// Objects live as long as something holds them, and a class may want to know when nothing does any more (Class_Terminate). So in programs that
/// have such a class, or a variable declared WithEvents in one, the variables that hold an object are counted. What expressions work with
/// is not counted: an object whose count is 0 is a candidate, and ends between two statements where no expression has it. Not
/// noticed is the end of objects that hold each other in a circle, which Office does not notice either, and of those given to an object of the
/// host's.
/// </summary>
public sealed partial class VbaMachine
{
    readonly List<VbaObject> candidates = [];

    internal bool HasCandidates => candidates.Count > 0;

    internal void AddCandidate(VbaObject gone)
    {
        if (gone.isCandidate)
            return;
        gone.isCandidate = true;
        candidates.Add(gone);
    }

    /// <summary>The next object nobody holds; those that expressions still work with stay candidates.</summary>
    internal VbaObject? NextCandidate(Execution run)
    {
        for (var i = 0; i < candidates.Count; i++)
        {
            var gone = candidates[i];
            if (gone.references == 0 && run.Uses(gone))
                continue;
            candidates.RemoveAt(i--);
            gone.isCandidate = false;
            if (gone.references == 0)
                return gone;
        }
        return null;
    }

    /// <summary>A variable holds a value from now on: the objects in it have one holder more.</summary>
    internal void Hold(in VbaValue value)
    {
        switch (value.kind)
        {
            case VbaKind.Object when value.o != null:
                ((VbaObject)value.o).references++;
                break;
            case VbaKind.Array when ((VbaArray)value.o!).type.HoldsObjects:
                var array = (VbaArray)value.o;
                for (var i = 0; i < array.Length; i++)
                    Hold(array.Get(i));
                break;
            case VbaKind.Record when value.RecordValue.Type.HoldsObjects:
                foreach (ref readonly var field in value.RecordValue.fields.AsSpan())
                    Hold(field);
                break;
        }
    }

    /// <summary>A variable holds a value no longer.</summary>
    internal void Drop(in VbaValue value)
    {
        switch (value.kind)
        {
            case VbaKind.Object when value.o != null:
                var held = (VbaObject)value.o;
                if (--held.references > 0)
                    break;
                held.references = 0;
                AddCandidate(held);
                break;
            case VbaKind.Array when ((VbaArray)value.o!).type.HoldsObjects:
                var array = (VbaArray)value.o;
                for (var i = 0; i < array.Length; i++)
                    Drop(array.Get(i));
                break;
            case VbaKind.Record when value.RecordValue.Type.HoldsObjects:
                foreach (ref readonly var field in value.RecordValue.fields.AsSpan())
                    Drop(field);
                break;
        }
    }

    /// <summary>A variable takes another value.</summary>
    internal void Replace(ref VbaValue place, VbaValue value)
    {
        if (place.kind == VbaKind.Reference)
        {
            // What was given for a parameter without being a variable is nobody's.
            if (place.scale != 0)
            {
                ByReference.Store(place, value);
                return;
            }
            var there = ByReference.Load(place);
            Hold(value);
            ByReference.Store(place, value);
            Drop(there);
            return;
        }
        Hold(value);
        var before = place;
        place = value;
        Drop(before);
    }

    /// <summary>An element takes another value; the caller puts it there.</summary>
    internal void Exchange(in VbaValue before, in VbaValue value)
    {
        Hold(value);
        Drop(before);
    }

    /// <summary>An object of the program is over: what its variables hold has one holder less, and it hears no events any more.</summary>
    internal void Terminate(VbaInstance gone)
    {
        for (var i = 0; i < gone.Fields.Length; i++)
        {
            if (gone.Class.Variables[i].WithEvents)
                StopListening(gone.Fields[i].AsObject, gone.Class.Variables[i], gone);
            var value = gone.Fields[i];
            if (!gone.Class.Variables[i].Type.HoldsObjects)
                continue;
            gone.Fields[i] = value.kind == VbaKind.Object ? VbaValue.Nothing : value;
            Drop(value);
        }
        if (gone.Base == null)
            return;
        forms.Remove(gone.Base.Identity);
        (gone.Base as Dialogs.FormControl)?.Dialog?.Drop();
    }

    /// <summary>What a class's default property gives, for a host that needs a plain value at once.</summary>
    internal VbaValue GetDefault(VbaInstance made)
    {
        if (made.Class.DefaultMember is { } group && (group.Get ?? group.Call) is { } procedure)
            return Finish(Begin(procedure, made, []));
        if (made.Class.DefaultVariable is { } variable)
            return made.Fields[variable.Index];
        return made.Base != null ? made.Base.GetDefault() : throw VbaErrors.Raise(VbaErrors.NoSuchMember);
    }

    /// <summary>What a host's object is given it may keep, and nobody hears when it lets go: such an object of the program never ends.</summary>
    internal static void Escape(in VbaArguments arguments)
    {
        for (var i = 0; i < arguments.Count; i++)
        {
            if (arguments[i].AsObject is VbaInstance made)
                made.references++;
        }
    }
}

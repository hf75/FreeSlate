using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

/// <summary>
/// Objects live as long as something holds them, and a class may want to know when nothing does any more (Class_Terminate). So in programs that
/// have such a class, or a variable declared WithEvents in one, the variables that hold an object are counted. What expressions work with
/// is not counted: an object whose count is 0 is a candidate, and ends behind the statement that had it last: "Note "n" &amp; Made().Number"
/// ends what Made gave when Note is done. Not noticed is the end of objects that hold each other in a circle, which Office does not notice either,
/// and of those given to an object of the host's.
/// </summary>
public sealed partial class VbaMachine
{
    /// <summary>Objects nobody holds that were let go while no procedure ran: they end behind the next statement of any.</summary>
    internal LetGoList Loose { get; } = new();

    /// <summary>Nobody holds an object any more: it ends behind the statement that runs, unless somebody takes it until then.</summary>
    /// <param name="gone">The object.</param>
    /// <param name="slot">The place of the stack an expression has it in: they end in the order of these; 0 where a variable let it go, which comes first.</param>
    internal void AddCandidate(VbaObject gone, int slot = 0)
    {
        if (gone.isCandidate)
            return;
        gone.isCandidate = true;
        (Running?.LetGoNow ?? Loose).Add(gone, slot);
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

    /// <summary>A variable holds a value no longer; an expression may still have it in a place of the stack.</summary>
    internal void Drop(in VbaValue value, int slot = 0)
    {
        switch (value.kind)
        {
            case VbaKind.Object when value.o != null:
                var held = (VbaObject)value.o;
                if (--held.references > 0)
                    break;
                held.references = 0;
                AddCandidate(held, slot);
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

/// <summary>Objects nobody holds any more, let go while one statement ran, in the order in which they end behind it.</summary>
sealed class LetGoList
{
    readonly List<(VbaObject Gone, int Slot)> items = [];
    List<(VbaObject Gone, int Slot)>? kept;
    int next;
    bool isSorted = true;

    /// <summary>While one of them ends: where those go that it held, for they end right behind it. Else -1.</summary>
    int inner = -1;

    public bool IsEmpty => items.Count == 0;

    public void Add(VbaObject gone, int slot)
    {
        if (inner >= 0)
        {
            items.Insert(inner++, (gone, 0));
            return;
        }
        items.Add((gone, slot));
        isSorted &= slot == 0;
    }

    public void Clear()
    {
        items.Clear();
        kept?.Clear();
        (next, inner, isSorted) = (0, -1, true);
    }

    /// <summary>Takes over those of a procedure that is over.</summary>
    public void Take(LetGoList other)
    {
        foreach (var (gone, _) in System.Runtime.InteropServices.CollectionsMarshal.AsSpan(other.items)[other.next..])
            Add(gone, 0);
        foreach (var (gone, _) in other.kept ?? [])
            Add(gone, 0);
    }

    /// <summary>The next that ends: nobody took it since, and no expression still works with it; those one does are looked at again behind the next statement.</summary>
    public VbaObject? Next(Execution run)
    {
        if (!isSorted)
        {
            var rest = items[next..].OrderBy(i => i.Slot).ToList();
            items.RemoveRange(next, items.Count - next);
            items.AddRange(rest);
            isSorted = true;
        }
        while (next < items.Count)
        {
            var (gone, slot) = items[next++];
            if (gone.references > 0)
                gone.isCandidate = false;
            else if (run.Uses(gone))
                (kept ??= []).Add((gone, slot));
            else
            {
                gone.isCandidate = false;
                inner = next;
                return gone;
            }
        }
        items.Clear();
        (next, inner) = (0, -1);
        if (kept is { Count: > 0 })
        {
            items.AddRange(kept);
            kept.Clear();
        }
        return null;
    }
}

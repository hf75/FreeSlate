namespace FreeSlate.Vba;

/// <summary>
/// A place given ByRef: a value of the kind Reference names a slot of a machine's stack, a variable of a module, of an object or a
/// type, or an element of an array, and says of which type it is, for what is stored there becomes of that type.
/// </summary>
static class ByReference
{
    /// <summary>A variable of a module or an object, a field of a type.</summary>
    public static VbaValue To(VbaValue[] variables, int index, VbaKind kind) => new() { kind = VbaKind.Reference, o = variables, bits = index, high = (int)kind };

    /// <summary>An element of an array.</summary>
    public static VbaValue To(VbaArray array, int position) => new() { kind = VbaKind.Reference, o = array, bits = position, high = (int)array.Kind };

    /// <summary>A slot of the stack, which may move in memory while the program runs.</summary>
    public static VbaValue To(MachineStack stack, int slot, VbaKind kind) => new() { kind = VbaKind.Reference, o = stack, bits = slot, high = (int)kind };

    /// <summary>What stands at the place.</summary>
    public static VbaValue Load(in VbaValue reference)
    {
        ref readonly var value = ref reference;
        if (value.o is MachineStack stack)
        {
            ref var there = ref stack.Slots[value.bits];
            return there.kind == VbaKind.Reference ? Load(there) : there;
        }
        return value.o is VbaValue[] variables ? variables[value.bits] : ((VbaArray)value.o!).Get((int)value.bits);
    }

    /// <summary>Puts a value at the place, as one of the type the variable there is declared with.</summary>
    public static void Store(in VbaValue reference, in VbaValue value)
    {
        var kind = (VbaKind)reference.high;
        var stored = kind == VbaKind.Variant || kind == value.kind ? value
            : kind is VbaKind.Object or VbaKind.Record or VbaKind.Array ? throw VbaErrors.Mismatch() : VbaRegion.Current.Convert(value, kind);
        switch (reference.o)
        {
            case MachineStack stack:
                ref var there = ref stack.Slots[reference.bits];
                if (there.kind == VbaKind.Reference)
                    Store(there, stored);
                else
                    there = stored;
                break;
            case VbaValue[] variables:
                variables[reference.bits] = stored;
                break;
            case VbaArray array:
                if (reference.bits < array.Length)
                    array.SetRaw((int)reference.bits, stored);
                break;
        }
    }
}

/// <summary>The stack of a machine: the slots of all procedures that run. It grows; whoever holds a place in it holds its number.</summary>
sealed class MachineStack
{
    public VbaValue[] Slots = new VbaValue[256];

    /// <summary>How many slots it may have; beyond them a program is out of stack space.</summary>
    public const int Most = 4_000_000;

    public void Ensure(int slots)
    {
        if (slots <= Slots.Length)
            return;
        if (slots > Most)
            throw VbaErrors.Raise(VbaErrors.StackSpace);
        Array.Resize(ref Slots, Math.Min(Most, Math.Max(slots, Slots.Length * 2)));
    }
}

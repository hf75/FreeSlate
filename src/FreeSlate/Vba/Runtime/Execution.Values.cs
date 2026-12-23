using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

sealed partial class Execution
{
    /// <summary>A condition: Null does not hold, a text is read as a truth value.</summary>
    bool IsTrue(in VbaValue value) => value.kind switch
    {
        VbaKind.Null => false,
        VbaKind.Integer or VbaKind.Long or VbaKind.Byte or VbaKind.LongLong or VbaKind.Boolean => value.bits != 0,
        _ => region.ToBoolean(value),
    };

    static string Fit(in VbaValue text, int length)
    {
        var characters = text.Characters;
        return characters.Length >= length ? characters[..length] : characters.PadRight(length);
    }

    /// <summary>The place of an element in the row of all, by indices that stand in slots.</summary>
    static int PositionOf(VbaArray array, ref VbaValue first, int count)
    {
        var indices = System.Runtime.InteropServices.MemoryMarshal.CreateReadOnlySpan(ref first, count);
        if (count == 2)
            return array.Position((int)indices[0].bits, (int)indices[1].bits);
        Span<int> positions = stackalloc int[Math.Min(count, 61)];
        for (var i = 0; i < positions.Length; i++)
            positions[i] = (int)indices[i].bits;
        return array.Position(positions);
    }

    /// <summary>Whether a loop's variable is beyond its limit, up or down as the step goes.</summary>
    bool IsBeyond(in VbaValue value, in VbaValue limit, in VbaValue step)
    {
        if (step.kind == VbaKind.Empty)
            throw VbaErrors.Raise(VbaErrors.LoopNotReady);
        if (step.kind is VbaKind.Long or VbaKind.Integer && value.kind == limit.kind && value.kind is VbaKind.Long or VbaKind.Integer)
            return step.bits >= 0 ? value.bits > limit.bits : value.bits < limit.bits;
        var up = VbaOperators.Compare(Operator.GreaterOrEqual, step, VbaValue.Integer(0), true, region, false);
        var beyond = VbaOperators.Compare(up.bits != 0 ? Operator.Greater : Operator.Less, value, limit, true, region, false);
        return beyond.bits != 0;
    }

    VbaValue Advance(in VbaValue value, in VbaValue step, bool typed)
    {
        if (step.kind == VbaKind.Empty)
            throw VbaErrors.Raise(VbaErrors.LoopNotReady);
        var next = VbaOperators.Add(value, step, typed, region);
        return typed ? region.Convert(next, value.kind) : next;
    }

    // ---- Arrays and records

    void CopyRecord(VbaRecord target, VbaRecord source)
    {
        if (!machine.Counts || !target.Type.HoldsObjects)
        {
            target.Take(source);
            return;
        }
        machine.Hold(VbaValue.Record(source));
        machine.Drop(VbaValue.Record(target));
        target.Take(source);
    }

    /// <summary>"a = b" for an array without fixed bounds: a copy, or the array itself where nobody else has it.</summary>
    void CopyArray(VbaArray target, in VbaValue source, bool isFresh)
    {
        if (source.kind != VbaKind.Array)
            throw VbaErrors.Mismatch();
        var from = (VbaArray)source.o!;
        if (!from.type.Equals(target.type))
            throw VbaErrors.Mismatch();
        if (target.isFixed || target.locks > 0)
            throw VbaErrors.Raise(VbaErrors.ArrayLocked);
        if (ReferenceEquals(from, target))
            return;
        var counts = machine.Counts && target.type.HoldsObjects;
        if (counts)
        {
            machine.Hold(source);
            machine.Drop(VbaValue.Array(target));
        }
        target.Take(isFresh && !from.isFixed ? from : from.Copy());
    }

    void Dimension(VbaArray array, ref VbaValue bounds, int dimensions, bool keeps)
    {
        if (array.isFixed || array.locks > 0)
            throw VbaErrors.Raise(VbaErrors.ArrayLocked);
        var counts = machine.Counts && array.type.HoldsObjects;
        var (lower, count) = Bounds(ref bounds, dimensions);
        if (counts && !keeps)
            machine.Drop(VbaValue.Array(array));
        var before = counts && keeps ? VbaValue.Array(array.Copy()) : default;
        if (keeps)
            array.Resize(lower, count);
        else
            array.Dimension(lower, count);
        if (counts && keeps)
        {
            machine.Hold(VbaValue.Array(array));
            machine.Drop(before);
        }
    }

    static (int[] Lower, int[] Count) Bounds(ref VbaValue first, int dimensions)
    {
        var values = System.Runtime.InteropServices.MemoryMarshal.CreateReadOnlySpan(ref first, dimensions * 2);
        var (lower, count) = (new int[dimensions], new int[dimensions]);
        for (var i = 0; i < dimensions; i++)
        {
            lower[i] = (int)values[2 * i].bits;
            var elements = values[2 * i + 1].bits - lower[i] + 1;
            // "ReDim a(-1)" with 0 as the lower bound has no element: that is refused.
            if (elements < 1)
                throw VbaErrors.Raise(VbaErrors.Subscript);
            if (elements > int.MaxValue)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            count[i] = (int)elements;
        }
        return (lower, count);
    }

    void DimensionVariant(ref VbaValue variable, VariantBounds wanted, ref VbaValue bounds, int dimensions)
    {
        if (variable.kind == VbaKind.Array)
        {
            var array = (VbaArray)variable.o!;
            var isSame = !wanted.SaysType || wanted.Element.Equals(array.type);
            if (wanted.Preserves)
            {
                if (!isSame)
                    throw VbaErrors.Mismatch();
                Dimension(array, ref bounds, dimensions, true);
                return;
            }
            if (array.locks > 0)
                throw VbaErrors.Raise(VbaErrors.ArrayLocked);
        }
        else if (variable.kind != VbaKind.Empty && wanted.Preserves)
            throw VbaErrors.Mismatch();
        var (lower, count) = Bounds(ref bounds, dimensions);
        variable = VbaValue.Array(new VbaArray(wanted.Element, lower, count));
    }

    void Erase(in VbaValue variable)
    {
        if (variable.kind != VbaKind.Array)
            throw VbaErrors.Mismatch();
        var array = (VbaArray)variable.o!;
        if (array.locks > 0)
            throw VbaErrors.Raise(VbaErrors.ArrayLocked);
        if (machine.Counts && array.type.HoldsObjects)
            machine.Drop(variable);
        array.Erase();
    }

    // ---- Texts

    /// <summary>Mid(text, from, length) = value: as many characters as there are in the value, in the text behind the place, and no more than said.</summary>
    static void StoreMid(ref VbaValue text, in VbaValue value, in VbaValue from, in VbaValue length, bool bytes)
    {
        var start = from.bits - 1;
        if (bytes)
        {
            var target = OddText.Bytes(text.o);
            var source = OddText.Bytes(value.o);
            var most = Most(target.Length, source.Length, length);
            source.AsSpan(0, most).CopyTo(target.AsSpan((int)start));
            text = VbaValue.RawText(OddText.From(target));
            return;
        }
        var (there, put) = (text.Characters, value.Characters);
        var count = Most(there.Length, put.Length, length);
        text = VbaValue.RawText(string.Concat(there.AsSpan(0, (int)start), put.AsSpan(0, count), there.AsSpan((int)start + count)));

        int Most(int there, int given, in VbaValue length)
        {
            if (start < 0 || start >= there && !(start == 0 && there == 0) || !length.IsMissing && length.bits < 0)
                throw VbaErrors.Invalid();
            var most = Math.Min(there - start, given);
            return (int)(length.IsMissing ? most : Math.Min(most, length.bits));
        }
    }

    /// <summary>LSet and RSet: a text filled with blanks to the length another has.</summary>
    static void Align(ref VbaValue text, in VbaValue value, bool right)
    {
        var length = text.Characters.Length;
        var put = value.Characters;
        text = VbaValue.RawText(put.Length >= length ? put[..length] : right ? put.PadLeft(length) : put.PadRight(length));
    }
}

/// <summary>What For Each goes over.</summary>
abstract class Walk : VbaObject
{
    static readonly VbaType Described = VbaType.Of<Walk>("Unknown", _ => { });

    public override VbaType Type => Described;

    public abstract bool Next(out VbaValue item);

    /// <summary>The loop was left.</summary>
    public virtual void End()
    {
    }
}

/// <summary>The elements of an array, the first index the fastest; the array keeps its bounds meanwhile.</summary>
sealed class ArrayWalk : Walk
{
    readonly VbaArray array;
    int next;
    bool ended;

    public ArrayWalk(VbaArray array)
    {
        if (array.Rank == 0)
            throw VbaErrors.Raise(VbaErrors.LoopNotReady);
        this.array = array;
        array.locks++;
    }

    public override bool Next(out VbaValue item)
    {
        if (next < array.Length && !ended)
        {
            item = VbaRecord.CopyOf(array.Get(next++));
            return true;
        }
        item = default;
        return false;
    }

    public override void End()
    {
        if (ended)
            return;
        ended = true;
        array.locks--;
    }
}

/// <summary>What an object of the host's or of a library goes over.</summary>
sealed class ItemWalk(IEnumerator<VbaValue> items) : Walk
{
    public override bool Next(out VbaValue item)
    {
        if (items.MoveNext())
        {
            item = items.Current;
            return true;
        }
        item = default;
        return false;
    }

    public override void End() => items.Dispose();
}

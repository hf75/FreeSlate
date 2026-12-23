using System.Runtime.CompilerServices;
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

    /// <summary>
    /// Begins a loop whose variable is a Variant: where it begins, its limit and its step get one type, that of them which holds most ("1 To 2.5" counts in Doubles, with a
    /// Single, too). Of values nobody can count with it is an error, and Next is error 92 then. Without a step a Decimal to begin with counts as a date, unless the limit is one as
    /// well (all of it measured for all pairs of types: 14-meetings, For_Types).
    /// </summary>
    void StartFor(ref VbaValue first, bool hasStep, ref VbaValue limit)
    {
        ref var last = ref Unsafe.Add(ref first, 1);
        ref var by = ref Unsafe.Add(ref first, 2);
        ref var step = ref Unsafe.Add(ref limit, 1);
        step = VbaValue.Missing;
        var count = hasStep ? 3 : 2;
        for (var i = 0; i < count; i++)
        {
            if (Unsafe.Add(ref first, i).kind == VbaKind.Object)
                throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
        }
        for (var i = 0; i < count; i++)
        {
            if (Unsafe.Add(ref first, i).kind is VbaKind.Error or VbaKind.Array or VbaKind.Record)
                throw VbaErrors.Mismatch();
        }
        var (rank, isText) = (0, false);
        for (var i = 0; i < count; i++)
        {
            var kind = Unsafe.Add(ref first, i).kind;
            if (kind == VbaKind.Null)
                throw VbaErrors.Raise(VbaErrors.InvalidNull);
            isText |= kind == VbaKind.String;
            if (i == 0 && !hasStep && kind == VbaKind.Decimal)
                kind = VbaKind.Date;
            rank = Math.Max(rank, kind switch
            {
                VbaKind.Byte or VbaKind.Empty => 0, VbaKind.Integer or VbaKind.Boolean => 1, VbaKind.Long => 2, VbaKind.LongLong => 3,
                VbaKind.Single or VbaKind.Double or VbaKind.String => 4, VbaKind.Currency => 5, VbaKind.Date => 6, _ => 7,
            });
        }
        var type = rank switch { 0 => VbaKind.Byte, 1 => VbaKind.Integer, 2 => VbaKind.Long, 3 => VbaKind.LongLong, 4 => VbaKind.Double, 5 => VbaKind.Currency, 6 => VbaKind.Date, _ => VbaKind.Decimal };
        for (var i = 0; i < count; i++)
        {
            ref var value = ref Unsafe.Add(ref first, i);
            // Beside a date a text has to be one: "1" is not.
            if (isText && type == VbaKind.Date && value.kind == VbaKind.String && !VbaDates.TryRead(value.Characters, region, out _))
                throw VbaErrors.Mismatch();
            value = region.Convert(value, type);
        }
        limit = last;
        step = hasStep ? by : default;
    }

    /// <summary>The step of a loop that names none.</summary>
    static readonly VbaValue One = VbaValue.Integer(1);

    /// <summary>
    /// Whether a loop's variable is beyond its limit, up or down as the step goes. A program that jumped into the loop, or went on behind an error in
    /// its first line, has a limit and a step of nothing.
    /// </summary>
    bool IsBeyond(in VbaValue value, in VbaValue limit, in VbaValue step)
    {
        if (step.kind is VbaKind.Long or VbaKind.Integer && value.kind == limit.kind && value.kind is VbaKind.Long or VbaKind.Integer)
            return step.bits >= 0 ? value.bits > limit.bits : value.bits < limit.bits;
        var up = VbaOperators.Compare(Operator.GreaterOrEqual, step, VbaValue.Integer(0), Declared.Both, region, false);
        var beyond = VbaOperators.Compare(up.bits != 0 ? Operator.Greater : Operator.Less, value, limit, Declared.Both, region, false);
        return beyond.bits != 0;
    }

    VbaValue Advance(in VbaValue value, in VbaValue step, bool typed)
    {
        var next = VbaOperators.Add(value, step, typed || value.kind == VbaKind.LongLong, region);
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
        // A text gives an array of bytes its own: "b = "ab"" makes four of them.
        if (source.kind != VbaKind.Array && !(source.kind == VbaKind.String && target.type.Kind == VbaKind.Byte))
            throw VbaErrors.Mismatch();
        var from = source.kind == VbaKind.String ? VbaArray.Of(OddText.Bytes(source.o)) : (VbaArray)source.o!;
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
        // What the array held is gone where the new bounds are none, too.
        if (!keeps)
        {
            if (counts)
                machine.Drop(VbaValue.Array(array));
            array.Erase();
        }
        var (lower, count) = Bounds(ref bounds, dimensions);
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
        var element = wanted.Element;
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
            // An array that is there keeps the type of its elements, where nothing else is said.
            if (!wanted.SaysType)
                element = array.type;
        }
        else if (variable.kind != VbaKind.Empty && wanted.Preserves)
            throw VbaErrors.Mismatch();
        var (lower, count) = Bounds(ref bounds, dimensions);
        variable = VbaValue.Array(new VbaArray(element, lower, count));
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

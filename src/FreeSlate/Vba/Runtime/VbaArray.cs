using System.Runtime.CompilerServices;

namespace FreeSlate.Vba;

/// <summary>
/// An array of a program: its elements of one type in one row, the first index the fastest, and the bounds of its dimensions. One
/// that was declared without bounds has none until ReDim gives it some. A variable that holds an array holds the one there is:
/// assigning it to another copies it (<see cref="Copy"/>), giving it ByRef does not.
/// </summary>
public sealed class VbaArray
{
    /// <summary>The elements: byte[], short[] (Integer, Boolean), int[], long[] (LongLong, Currency), float[], double[] (Double, Date), object[] (String, Object, records) or VbaValue[].</summary>
    internal Array data;

    /// <summary>The bounds, the last dimension first in how far its index moves.</summary>
    internal int[] lower, count;

    /// <summary>Whether bounds stand in the declaration: ReDim cannot change them, Erase empties the elements only.</summary>
    internal bool isFixed;

    /// <summary>How many loops go over it: its bounds stay as they are meanwhile.</summary>
    internal int locks;

    /// <summary>The type of the elements where they are records or texts of fixed length.</summary>
    internal readonly DataType type;

    internal VbaArray(DataType type)
    {
        this.type = type;
        (data, lower, count) = (System.Array.Empty<byte>(), [], []);
    }

    internal VbaArray(DataType type, int[] lower, int[] count) : this(type) => Dimension(lower, count);

    /// <summary>An array of one dimension that begins at 0.</summary>
    public VbaArray(VbaKind kind, int length) : this(DataType.Of(kind), [0], [length])
    {
    }

    /// <summary>An array of so many dimensions, each with its lower bound and its number of elements.</summary>
    public VbaArray(VbaKind kind, params (int Lower, int Count)[] dimensions) : this(DataType.Of(kind), [.. dimensions.Select(d => d.Lower)], [.. dimensions.Select(d => d.Count)])
    {
    }

    /// <summary>An array of Variants with the values given, beginning at 0.</summary>
    public static VbaArray Of(params ReadOnlySpan<VbaValue> values)
    {
        var array = new VbaArray(VbaKind.Variant, values.Length);
        values.CopyTo((VbaValue[])array.data);
        return array;
    }

    /// <summary>An array of texts, beginning at 0.</summary>
    public static VbaArray Of(IReadOnlyCollection<string> texts)
    {
        var array = new VbaArray(VbaKind.String, texts.Count);
        var data = (object?[])array.data;
        var i = 0;
        foreach (var text in texts)
            data[i++] = text;
        return array;
    }

    /// <summary>An array of bytes, beginning at 0; the bytes are the array's own from then on.</summary>
    public static VbaArray Of(byte[] bytes) => new(DataType.Of(VbaKind.Byte)) { data = bytes, lower = [0], count = [bytes.Length] };

    /// <summary>The type of its elements.</summary>
    public VbaKind Kind => type.Kind;

    /// <summary>How many dimensions it has; none before it got bounds.</summary>
    public int Rank => count.Length;

    /// <summary>How many elements it has.</summary>
    public int Length => data.Length;

    /// <summary>The lower bound of a dimension, counted from 0.</summary>
    public int Lower(int dimension = 0) => lower[dimension];

    /// <summary>The upper bound of a dimension, counted from 0.</summary>
    public int Upper(int dimension = 0) => lower[dimension] + count[dimension] - 1;

    /// <summary>An element of an array with one dimension.</summary>
    /// <exception cref="VbaException">Error 9: there is no such element.</exception>
    public VbaValue this[int index]
    {
        get => Get(Position(index));
        set => Set(Position(index), value);
    }

    /// <summary>An element of an array with two dimensions.</summary>
    /// <exception cref="VbaException">Error 9: there is no such element.</exception>
    public VbaValue this[int first, int second]
    {
        get => Get(Position(first, second));
        set => Set(Position(first, second), value);
    }

    /// <summary>An element, by its place in the row of all elements (the first index the fastest).</summary>
    public VbaValue ElementAt(int position) => Get(position);

    /// <summary>The bytes of an array of bytes; null for any other.</summary>
    public byte[]? AsBytes => data as byte[];

    internal int Position(int index)
    {
        if (count.Length == 1)
        {
            var position = (uint)(index - lower[0]);
            if (position < (uint)count[0])
                return (int)position;
        }
        throw VbaErrors.Raise(VbaErrors.Subscript);
    }

    internal int Position(int first, int second)
    {
        if (count.Length == 2)
        {
            var (x, y) = ((uint)(first - lower[0]), (uint)(second - lower[1]));
            if (x < (uint)count[0] && y < (uint)count[1])
                return (int)(x + y * (uint)count[0]);
        }
        throw VbaErrors.Raise(VbaErrors.Subscript);
    }

    internal int Position(ReadOnlySpan<int> indices)
    {
        if (count.Length != indices.Length || indices.Length == 0)
            throw VbaErrors.Raise(VbaErrors.Subscript);
        var position = 0;
        for (var i = indices.Length - 1; i >= 0; i--)
        {
            var at = (uint)(indices[i] - lower[i]);
            if (at >= (uint)count[i])
                throw VbaErrors.Raise(VbaErrors.Subscript);
            position = position * count[i] + (int)at;
        }
        return position;
    }

    internal VbaValue Get(int position)
    {
        switch (type.Kind)
        {
            case VbaKind.Variant:
                ref var value = ref Unsafe.As<VbaValue[]>(data)[position];
                return value.kind == VbaKind.Reference ? ByReference.Load(value) : value;
            case VbaKind.Double or VbaKind.Date:
                return VbaValue.OfKind(type.Kind, BitConverter.DoubleToInt64Bits(Unsafe.As<double[]>(data)[position]));
            case VbaKind.Long:
                return VbaValue.Long(Unsafe.As<int[]>(data)[position]);
            case VbaKind.Integer or VbaKind.Boolean:
                return VbaValue.OfKind(type.Kind, Unsafe.As<short[]>(data)[position]);
            case VbaKind.Byte:
                return VbaValue.Byte(Unsafe.As<byte[]>(data)[position]);
            case VbaKind.LongLong or VbaKind.Currency:
                return VbaValue.OfKind(type.Kind, Unsafe.As<long[]>(data)[position]);
            case VbaKind.Single:
                return VbaValue.Single(Unsafe.As<float[]>(data)[position]);
            case VbaKind.String:
                return VbaValue.RawText(Unsafe.As<object?[]>(data)[position]);
            case VbaKind.Record:
                return VbaValue.Record((VbaRecord)Unsafe.As<object[]>(data)[position]);
            default:
                return VbaValue.Object((VbaObject?)Unsafe.As<object?[]>(data)[position]);
        }
    }

    /// <summary>The object that stands for an element of a ParamArray whose argument was a variable declared as one: a value goes to its default member. Null else.</summary>
    internal bool IsObjectsPlace(int position) => type.Kind == VbaKind.Variant && Unsafe.As<VbaValue[]>(data)[position] is { kind: VbaKind.Reference, high: (int)VbaKind.Object };

    /// <summary>Puts a value into an element: one of the elements' type, as the machine converted it before.</summary>
    internal void SetRaw(int position, in VbaValue value)
    {
        switch (type.Kind)
        {
            case VbaKind.Variant:
                ref var place = ref Unsafe.As<VbaValue[]>(data)[position];
                if (place.kind == VbaKind.Reference)
                    ByReference.Store(place, value);
                else
                    place = value;
                break;
            case VbaKind.Double or VbaKind.Date:
                Unsafe.As<double[]>(data)[position] = value.Number;
                break;
            case VbaKind.Long:
                Unsafe.As<int[]>(data)[position] = (int)value.bits;
                break;
            case VbaKind.Integer or VbaKind.Boolean:
                Unsafe.As<short[]>(data)[position] = (short)value.bits;
                break;
            case VbaKind.Byte:
                Unsafe.As<byte[]>(data)[position] = (byte)value.bits;
                break;
            case VbaKind.LongLong or VbaKind.Currency:
                Unsafe.As<long[]>(data)[position] = value.bits;
                break;
            case VbaKind.Single:
                Unsafe.As<float[]>(data)[position] = (float)value.Number;
                break;
            case VbaKind.String:
                Unsafe.As<object?[]>(data)[position] = type.FixedLength > 0 ? type.Fit(value.Characters) : value.o;
                break;
            case VbaKind.Record:
                Unsafe.As<object[]>(data)[position] = ((VbaRecord)value.o!).Copy();
                break;
            default:
                Unsafe.As<object?[]>(data)[position] = value.o;
                break;
        }
    }

    /// <summary>A reference to an element: that of a ParamArray is one to the caller's variable already.</summary>
    internal VbaValue Refer(int position) => data is VbaValue[] values && values[position].kind == VbaKind.Reference ? values[position] : ByReference.To(this, position);

    internal void Set(int position, in VbaValue value) => SetRaw(position, type.Kind switch
    {
        VbaKind.Variant => value,
        VbaKind.Object => value.kind == VbaKind.Object ? value : throw VbaErrors.Raise(VbaErrors.ObjectRequired),
        VbaKind.Record => value.kind == VbaKind.Record && value.RecordValue.Type == type.Record ? value : throw VbaErrors.Mismatch(),
        _ => VbaRegion.Current.Convert(value, type.Kind),
    });

    // ---- Bounds

    /// <summary>How many elements an array may have: a program in a file must not take all of the machine's memory at once.</summary>
    const long MostElements = 400_000_000;

    /// <summary>Gives it bounds; what was in it is gone.</summary>
    internal void Dimension(int[] lower, int[] count)
    {
        var made = Make(count);
        (data, this.lower, this.count) = (made, lower, count);
    }

    Array Make(int[] count)
    {
        long all = 1;
        foreach (var n in count)
        {
            if (n < 0)
                throw VbaErrors.Raise(VbaErrors.Subscript);
            all = checked(all * n);
            if (all > MostElements / type.ElementSize)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
        }
        var length = (int)all;
        switch (type.Kind)
        {
            case VbaKind.Variant:
                return new VbaValue[length];
            case VbaKind.Double or VbaKind.Date:
                return new double[length];
            case VbaKind.Long:
                return new int[length];
            case VbaKind.Integer or VbaKind.Boolean:
                return new short[length];
            case VbaKind.Byte:
                return new byte[length];
            case VbaKind.LongLong or VbaKind.Currency:
                return new long[length];
            case VbaKind.Single:
                return new float[length];
            case VbaKind.Record:
                var records = new object[length];
                for (var i = 0; i < length; i++)
                    records[i] = new VbaRecord(type.Record!);
                return records;
            default:
                var made = new object?[length];
                if (type.FixedLength > 0)
                    System.Array.Fill(made, type.Fit(null));
                return made;
        }
    }

    /// <summary>Changes the upper bound of the last dimension and keeps the elements there is still room for.</summary>
    internal void Resize(int[] lower, int[] count)
    {
        if (this.count.Length == 0)
        {
            Dimension(lower, count);
            return;
        }
        if (count.Length != this.count.Length)
            throw VbaErrors.Raise(VbaErrors.Subscript);
        for (var i = 0; i < count.Length; i++)
        {
            if (lower[i] != this.lower[i] || i < count.Length - 1 && count[i] != this.count[i])
                throw VbaErrors.Raise(VbaErrors.Subscript);
        }
        var made = Make(count);
        System.Array.Copy(data, made, Math.Min(data.Length, made.Length));
        (data, this.lower, this.count) = (made, lower, count);
    }

    /// <summary>What Erase does: an array of fixed bounds has empty elements again, any other no bounds and no elements.</summary>
    internal void Erase()
    {
        if (isFixed)
            data = Make(count);
        else
            (data, lower, count) = (System.Array.Empty<byte>(), [], []);
    }

    /// <summary>An array of the same bounds with the same elements; arrays and records in it are copied too.</summary>
    public VbaArray Copy()
    {
        var copy = new VbaArray(type) { lower = lower, count = count };
        if (type.Kind == VbaKind.Record)
        {
            var from = (object[])data;
            var records = new object[from.Length];
            for (var i = 0; i < records.Length; i++)
                records[i] = ((VbaRecord)from[i]).Copy();
            copy.data = records;
            return copy;
        }
        copy.data = (Array)data.Clone();
        if (copy.data is VbaValue[] values)
        {
            for (var i = 0; i < values.Length; i++)
            {
                if (values[i].kind == VbaKind.Reference)
                    values[i] = ByReference.Load(values[i]);
                if (values[i].kind == VbaKind.Array)
                    values[i] = VbaValue.Array(((VbaArray)values[i].o!).Copy());
            }
        }
        return copy;
    }

    /// <summary>Takes over what another array holds: "a = b" for arrays declared without bounds.</summary>
    internal void Take(VbaArray other) => (data, lower, count) = (other.data, other.lower, other.count);
}

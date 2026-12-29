using System.Buffers;

namespace FreeSlate.Ocr;

/// <summary>Numbers in several dimensions. Those of the last one stand next to each other.</summary>
sealed class Tensor
{
    /// <summary>The numbers. The array can be longer than it has to be.</summary>
    internal float[] Values { get; private init; } = [];
    /// <summary>Whole numbers instead: shapes that a network computes with.</summary>
    internal long[]? Whole { get; private init; }
    internal int[] Shape { get; }
    internal int Count { get; }

    // Whether the array comes from the pool.
    bool rented;

    Tensor(int[] shape)
    {
        Shape = shape;
        long count = 1;
        foreach (int side in shape) count = checked(count*side);
        if (count is < 0 or > 1 << 30) throw new InvalidDataException("A picture is too large for the network.");
        Count = (int)count;
    }

    internal Tensor(int[] shape,float[] values) : this(shape)
    {
        if (values.Length < Count) throw new InvalidDataException("A network has fewer numbers than its shape says.");
        Values = values;
    }

    internal Tensor(int[] shape,long[] whole) : this(shape)
    {
        if (whole.Length != Count) throw new InvalidDataException("A network has other numbers than its shape says.");
        Whole = whole;
    }

    /// <summary>A place for new numbers. Something is in it already.</summary>
    internal static Tensor Rent(params int[] shape)
    {
        long count = 1;
        foreach (int side in shape) count = checked(count*side);
        return new(shape,ArrayPool<float>.Shared.Rent((int)Math.Min(count,1 << 30))) { rented = true };
    }

    internal Span<float> Span => Values.AsSpan(0,Count);

    /// <summary>The same numbers in another shape.</summary>
    internal Tensor As(int[] shape)
    {
        var other = Whole != null ? new Tensor(shape,Whole) : new Tensor(shape,Values) { rented = rented };
        if (other.Count != Count) throw new InvalidDataException("A network gives its numbers a shape that they do not have.");
        return other;
    }

    /// <summary>Nobody needs the numbers any more, also not in another shape.</summary>
    internal void Return()
    {
        if (!rented) return;
        rented = false;
        ArrayPool<float>.Shared.Return(Values);
    }
}

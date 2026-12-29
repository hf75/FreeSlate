using System.Buffers;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace FreeSlate.Ocr;

/// <summary>The left side of a product of matrices, in the order in which the product reads it: six rows side by side.</summary>
sealed class Rows
{
    internal const int Together = 6;

    internal readonly float[] Values;
    internal readonly int Count, Depth;

    /// <param name="count">How many rows there are.</param>
    /// <param name="depth">How long each of them is.</param>
    /// <param name="across">From one number of a row to the next.</param>
    /// <param name="down">From one row to the next.</param>
    internal Rows(ReadOnlySpan<float> values,int count,int depth,int across,int down)
    {
        (Count,Depth) = (count,depth);
        Values = new float[(count+Together-1)/Together*Together*depth];
        for (int row = 0; row < count; row++)
            for (int k = 0, at = row/Together*Together*depth+row%Together, from = row*down; k < depth; k++, at += Together, from += across) Values[at] = values[from];
    }
}

/// <summary>Products of matrices. The right side is read in strips of sixteen columns, which are copied together before, so that the
/// processor finds what it needs next close by.</summary>
static class Matrices
{
    internal const int Strip = 16, Part = 16*Strip;

    /// <summary>Copies some columns of the right side, from <paramref name="from"/> on: for each row of it all columns of a strip.</summary>
    internal delegate void Copy(int from,int count,Span<float> strips);

    /// <param name="columns">How many columns the right side has.</param>
    /// <param name="result">Row by row.</param>
    /// <param name="add">What is added to each number of a row, if anything.</param>
    internal static void Multiply(Rows left,int columns,Copy copy,float[] result,int offset,float[]? add,bool parallel)
    {
        int parts = (columns+Part-1)/Part;
        if (parallel && parts > 1 && (long)left.Count*left.Depth*columns > 200_000) Parallel.For(0,parts,Do);
        else for (int part = 0; part < parts; part++) Do(part);

        void Do(int part)
        {
            int from = part*Part, count = Math.Min(Part,columns-from), strips = (count+Strip-1)/Strip, size = strips*Strip*left.Depth;
            var packed = ArrayPool<float>.Shared.Rent(size);
            copy(from,count,packed.AsSpan(0,size));
            Span<float> edge = stackalloc float[Rows.Together*Strip];
            ref float right = ref MemoryMarshal.GetArrayDataReference(packed), rows = ref MemoryMarshal.GetArrayDataReference(left.Values);
            for (int row = 0; row < left.Count; row += Rows.Together)
            {
                int height = Math.Min(Rows.Together,left.Count-row);
                ref float weights = ref Unsafe.Add(ref rows,row*left.Depth);
                for (int strip = 0; strip < strips; strip++)
                {
                    int width = Math.Min(Strip,count-strip*Strip), to = offset+row*columns+from+strip*Strip;
                    ref float numbers = ref Unsafe.Add(ref right,strip*Strip*left.Depth);
                    if (height == Rows.Together && width == Strip)
                    {
                        // The last row ends within the array.
                        _ = result[to+(Rows.Together-1)*columns+Strip-1];
                        Kernel(ref weights,ref numbers,left.Depth,ref result[to],columns);
                        continue;
                    }
                    Kernel(ref weights,ref numbers,left.Depth,ref edge[0],Strip);
                    for (int r = 0; r < height; r++) edge.Slice(r*Strip,width).CopyTo(result.AsSpan(to+r*columns));
                }
                if (add != null)
                    for (int r = 0; r < height; r++) Elements.Add(result.AsSpan(offset+(row+r)*columns+from,count),add[row+r]);
            }
            ArrayPool<float>.Shared.Return(packed);
        }
    }

    // Six rows times sixteen columns: as many sums as there are registers for.
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    static void Kernel(ref float w,ref float x,int depth,ref float y,int stride)
    {
        Vector256<float> a0 = default, a1 = default, b0 = default, b1 = default, c0 = default, c1 = default,
            d0 = default, d1 = default, e0 = default, e1 = default, f0 = default, f1 = default;
        for (int k = 0; k < depth; k++)
        {
            var x0 = Vector256.LoadUnsafe(ref x);
            var x1 = Vector256.LoadUnsafe(ref x,8);
            var by = Vector256.Create(w);
            a0 = Vector256.MultiplyAddEstimate(by,x0,a0);
            a1 = Vector256.MultiplyAddEstimate(by,x1,a1);
            by = Vector256.Create(Unsafe.Add(ref w,1));
            b0 = Vector256.MultiplyAddEstimate(by,x0,b0);
            b1 = Vector256.MultiplyAddEstimate(by,x1,b1);
            by = Vector256.Create(Unsafe.Add(ref w,2));
            c0 = Vector256.MultiplyAddEstimate(by,x0,c0);
            c1 = Vector256.MultiplyAddEstimate(by,x1,c1);
            by = Vector256.Create(Unsafe.Add(ref w,3));
            d0 = Vector256.MultiplyAddEstimate(by,x0,d0);
            d1 = Vector256.MultiplyAddEstimate(by,x1,d1);
            by = Vector256.Create(Unsafe.Add(ref w,4));
            e0 = Vector256.MultiplyAddEstimate(by,x0,e0);
            e1 = Vector256.MultiplyAddEstimate(by,x1,e1);
            by = Vector256.Create(Unsafe.Add(ref w,5));
            f0 = Vector256.MultiplyAddEstimate(by,x0,f0);
            f1 = Vector256.MultiplyAddEstimate(by,x1,f1);
            x = ref Unsafe.Add(ref x,Strip);
            w = ref Unsafe.Add(ref w,Rows.Together);
        }
        a0.StoreUnsafe(ref y);
        a1.StoreUnsafe(ref y,8);
        y = ref Unsafe.Add(ref y,stride);
        b0.StoreUnsafe(ref y);
        b1.StoreUnsafe(ref y,8);
        y = ref Unsafe.Add(ref y,stride);
        c0.StoreUnsafe(ref y);
        c1.StoreUnsafe(ref y,8);
        y = ref Unsafe.Add(ref y,stride);
        d0.StoreUnsafe(ref y);
        d1.StoreUnsafe(ref y,8);
        y = ref Unsafe.Add(ref y,stride);
        e0.StoreUnsafe(ref y);
        e1.StoreUnsafe(ref y,8);
        y = ref Unsafe.Add(ref y,stride);
        f0.StoreUnsafe(ref y);
        f1.StoreUnsafe(ref y,8);
    }

    /// <summary>Copies columns of a right side whose rows stand one after the other.</summary>
    internal static void CopyRows(float[] values,int offset,int columns,int depth,int from,int count,Span<float> strips)
    {
        for (int k = 0; k < depth; k++)
        {
            var row = values.AsSpan(offset+k*columns+from,count);
            Scatter(row,strips,k,depth);
        }
    }

    // One row of the right side: its first sixteen numbers go to the first strip, and so on.
    internal static void Scatter(ReadOnlySpan<float> row,Span<float> strips,int k,int depth)
    {
        int at = k*Strip, whole = row.Length/Strip*Strip;
        ref float from = ref MemoryMarshal.GetReference(row), to = ref MemoryMarshal.GetReference(strips);
        if (whole != 0) _ = strips[at+(whole/Strip-1)*Strip*depth+Strip-1];
        for (int i = 0; i < whole; i += Strip, at += Strip*depth)
        {
            Vector256.LoadUnsafe(ref from,(nuint)i).StoreUnsafe(ref to,(nuint)at);
            Vector256.LoadUnsafe(ref from,(nuint)i+8).StoreUnsafe(ref to,(nuint)at+8);
        }
        if (whole == row.Length) return;
        row[whole..].CopyTo(strips[at..]);
        strips.Slice(at+row.Length-whole,Strip-row.Length+whole).Clear();
    }

    /// <summary>Two stacks of matrices, one or both of them computed.</summary>
    internal static Tensor Multiply(Tensor a,Tensor b,bool parallel)
    {
        int[] first = a.Shape, second = b.Shape;
        if (first.Length < 2 || second.Length < 2) throw new NotSupportedException("The network multiplies something that is no matrix.");
        int rows = first[^2], depth = first[^1], columns = second[^1];
        if (second[^2] != depth) throw new InvalidDataException("The network multiplies matrices that do not fit together.");
        int stacksA = a.Count/Math.Max(1,rows*depth), stacksB = b.Count/Math.Max(1,depth*columns);
        // The stacks are the same, or there is only one on one side.
        var outer = stacksA >= stacksB ? first[..^2] : second[..^2];
        int stacks = Math.Max(stacksA,stacksB);
        if (stacksA != stacks && stacksA != 1 || stacksB != stacks && stacksB != 1) throw new NotSupportedException("The network multiplies stacks of matrices of different sizes.");
        var result = Tensor.Rent([.. outer,rows,columns]);
        if (stacksB == 1 && stacks > 1)
        {
            // One right side for all of them: as if they were one matrix.
            var all = new Rows(a.Span,stacks*rows,depth,1,depth);
            Multiply(all,columns,(from,count,strips) => CopyRows(b.Values,0,columns,depth,from,count,strips),result.Values,0,null,parallel);
            return result;
        }
        if (parallel && stacks > 1) Parallel.For(0,stacks,Do);
        else for (int i = 0; i < stacks; i++) Do(i);
        return result;

        void Do(int i)
        {
            int offset = stacksB == 1 ? 0 : i*depth*columns;
            var left = new Rows(a.Values.AsSpan(stacksA == 1 ? 0 : i*rows*depth,rows*depth),rows,depth,1,depth);
            Multiply(left,columns,(from,count,strips) => CopyRows(b.Values,offset,columns,depth,from,count,strips),result.Values,i*rows*columns,null,parallel && stacks == 1);
        }
    }
}

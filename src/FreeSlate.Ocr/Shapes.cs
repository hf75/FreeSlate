namespace FreeSlate.Ocr;

/// <summary>What is done with whole sides of a tensor.</summary>
static class Shapes
{
    /// <summary>Whole numbers. One that stands alone counts for all of the others.</summary>
    internal static Tensor Whole(Tensor x,Tensor y,Func<long,long,long> operation)
    {
        long[] a = x.Whole!, b = y.Whole ?? throw new InvalidDataException("The network combines numbers of different kinds.");
        if (a.Length != b.Length && a.Length != 1 && b.Length != 1) throw new InvalidDataException("The network combines numbers that do not fit together.");
        var longer = a.Length >= b.Length ? x : y;
        return new(longer.Shape,Enumerable.Range(0,longer.Count).Select(i => operation(a[a.Length == 1 ? 0 : i],b[b.Length == 1 ? 0 : i])).ToArray());
    }

    static (int Several,int Layers,int Size) Picture(Tensor x) => x.Shape is [int several,int layers,int height,int width] ? (several,layers,height*width) :
        throw new NotSupportedException("The network expects a picture where there is none.");

    internal static Tensor Normalize(Tensor x,Tensor scale,Tensor plus,Tensor mean,Tensor variance,float epsilon)
    {
        var (several,layers,size) = Picture(x);
        var y = Tensor.Rent(x.Shape);
        for (int i = 0; i < several*layers; i++)
        {
            int layer = i%layers;
            float times = scale.Values[layer]/MathF.Sqrt(variance.Values[layer]+epsilon);
            Elements.Each(x.Values.AsSpan(i*size,size),y.Values.AsSpan(i*size,size),new Elements.Line(times,plus.Values[layer]-mean.Values[layer]*times));
        }
        return y;
    }

    /// <param name="rest">Whether all sides from this one on are taken together, as before version 13.</param>
    internal static Tensor Softmax(Tensor x,int axis,bool rest,bool parallel)
    {
        if (axis < 0) axis += x.Shape.Length;
        if (axis < 0 || axis >= x.Shape.Length || !rest && axis != x.Shape.Length-1) throw new NotSupportedException("The network has a softmax over a side that is not supported.");
        int size = x.Shape.Skip(axis).Aggregate(1,(a,b) => a*b), rows = size == 0 ? 0 : x.Count/size;
        var y = Tensor.Rent(x.Shape);
        if (parallel && x.Count > 1 << 14) Parallel.For(0,rows,Row);
        else for (int i = 0; i < rows; i++) Row(i);
        return y;

        void Row(int row)
        {
            var from = x.Values.AsSpan(row*size,size);
            var to = y.Values.AsSpan(row*size,size);
            float most = float.NegativeInfinity, sum = 0;
            foreach (float value in from) most = Math.Max(most,value);
            Elements.Each(from,to,new Elements.Exponential(most));
            foreach (float value in to) sum += value;
            Elements.Each(to,to,new Elements.Line(1/sum,0));
        }
    }

    /// <summary>The mean of each row.</summary>
    internal static Tensor Mean(Tensor x,int side)
    {
        if (side != -1 && side != x.Shape.Length-1) throw new NotSupportedException("The network has a mean over a side that is not supported.");
        var y = Tensor.Rent([.. x.Shape[..^1],1]);
        int size = x.Shape[^1];
        for (int i = 0; i < y.Count; i++) y.Values[i] = Sum(x.Values.AsSpan(i*size,size))/size;
        return y;
    }

    static float Sum(ReadOnlySpan<float> values)
    {
        // The parts first, so that nothing is lost in a large sum.
        if (values.Length > 1024) return Sum(values[..(values.Length/2)])+Sum(values[(values.Length/2)..]);
        var sums = System.Runtime.Intrinsics.Vector256<float>.Zero;
        int i = 0;
        for (; i <= values.Length-8; i += 8) sums += System.Runtime.Intrinsics.Vector256.Create(values.Slice(i,8));
        float sum = System.Runtime.Intrinsics.Vector256.Sum(sums);
        for (; i < values.Length; i++) sum += values[i];
        return sum;
    }

    /// <summary>One number for each layer.</summary>
    internal static Tensor Average(Tensor x)
    {
        var (several,layers,size) = Picture(x);
        var y = Tensor.Rent(several,layers,1,1);
        for (int i = 0; i < y.Count; i++) y.Values[i] = Sum(x.Values.AsSpan(i*size,size))/size;
        return y;
    }

    /// <summary>The mean of each window.</summary>
    internal static Tensor Average(Tensor x,int high,int wide,int down,int across)
    {
        var (several,layers,size) = Picture(x);
        int height = x.Shape[2], width = x.Shape[3];
        var y = Tensor.Rent(several,layers,(height-high)/down+1,(width-wide)/across+1);
        for (int i = 0, to = 0; i < several*layers; i++)
            for (int top = 0; top+high <= height; top += down)
                for (int left = 0; left+wide <= width; left += across)
                {
                    float sum = 0;
                    for (int row = 0; row < high; row++)
                        for (int column = 0, at = i*size+(top+row)*width+left; column < wide; column++) sum += x.Values[at++];
                    y.Values[to++] = sum/(high*wide);
                }
        return y;
    }

    /// <summary>A larger or smaller picture: each place shows the number that lies before it.</summary>
    internal static Tensor Enlarge(Tensor x,Tensor scales,bool parallel)
    {
        var (several,layers,size) = Picture(x);
        if (scales.Count != 4 || scales.Values[0] != 1 || scales.Values[1] != 1) throw new NotSupportedException("The network changes the size of something else than a picture.");
        int height = x.Shape[2], width = x.Shape[3], high = (int)MathF.Floor(height*scales.Values[2]), wide = (int)MathF.Floor(width*scales.Values[3]);
        var y = Tensor.Rent(several,layers,high,wide);
        var from = Enumerable.Range(0,wide).Select(i => Math.Min(width-1,(int)MathF.Floor(i/scales.Values[3]))).ToArray();
        if (parallel) Parallel.For(0,several*layers,Layer);
        else for (int i = 0; i < several*layers; i++) Layer(i);
        return y;

        void Layer(int layer)
        {
            for (int row = 0, before = -1; row < high; row++)
            {
                int source = Math.Min(height-1,(int)MathF.Floor(row/scales.Values[2]));
                var line = y.Values.AsSpan((layer*high+row)*wide,wide);
                if (source == before) y.Values.AsSpan((layer*high+row-1)*wide,wide).CopyTo(line);
                else
                {
                    var numbers = x.Values.AsSpan(layer*size+source*width,width);
                    for (int i = 0; i < line.Length; i++) line[i] = numbers[from[i]];
                }
                before = source;
            }
        }
    }

    internal static Tensor Join(Tensor?[] parts,int axis)
    {
        var first = parts[0]!;
        if (axis < 0) axis += first.Shape.Length;
        if (parts.Any(p => p == null || p.Shape.Length != first.Shape.Length || p.Shape.Where((s,i) => i != axis && s != first.Shape[i]).Any()))
            throw new InvalidDataException("The network joins numbers that do not fit together.");
        int[] shape = [.. first.Shape];
        shape[axis] = parts.Sum(p => p!.Shape[axis]);
        if (first.Whole != null) return first.Shape.Length == 1 ? new(shape,parts.SelectMany(p => p!.Whole!).ToArray()) : throw new NotSupportedException("The network joins tables of whole numbers.");
        var y = Tensor.Rent(shape);
        int rows = shape.Take(axis).Aggregate(1,(a,b) => a*b);
        for (int row = 0, to = 0; row < rows; row++)
            foreach (var part in parts)
            {
                int size = part!.Count/rows;
                part.Values.AsSpan(row*size,size).CopyTo(y.Values.AsSpan(to));
                to += size;
            }
        return y;
    }

    /// <summary>0 stands for the side that is there already, -1 for what is left.</summary>
    internal static Tensor Reshape(Tensor x,long[] sides)
    {
        int[] shape = [.. sides.Select((s,i) => s == 0 ? x.Shape[i] : checked((int)s))];
        int open = Array.IndexOf(shape,-1);
        if (open >= 0)
        {
            int others = shape.Where((_,i) => i != open).Aggregate(1,(a,b) => a*b);
            shape[open] = others == 0 ? 0 : x.Count/others;
        }
        return x.As(shape);
    }

    internal static Tensor Transpose(Tensor x,int[] order)
    {
        int sides = x.Shape.Length;
        if (order.Length != sides || x.Whole != null) throw new NotSupportedException("The network changes the order of sides that are not there.");
        int[] shape = [.. order.Select(o => x.Shape[o])], steps = new int[sides], from = new int[sides];
        for (int i = sides-1, step = 1; i >= 0; step *= x.Shape[i--]) steps[i] = step;
        for (int i = 0; i < sides; i++) from[i] = steps[order[i]];
        var y = Tensor.Rent(shape);
        if (y.Count == 0) return y;
        int inner = shape[^1], move = from[^1];
        for (int row = 0; row < y.Count/inner; row++)
        {
            int at = 0;
            for (int side = sides-2, rest = row; side >= 0; rest /= shape[side--]) at += rest%shape[side]*from[side];
            var line = y.Values.AsSpan(row*inner,inner);
            if (move == 1) x.Values.AsSpan(at,inner).CopyTo(line);
            else for (int i = 0; i < inner; i++, at += move) line[i] = x.Values[at];
        }
        return y;
    }

    internal static Tensor Slice(Tensor x,int[] axes,int[] starts,int[] ends)
    {
        int[] shape = [.. x.Shape], from = new int[shape.Length];
        for (int i = 0; i < axes.Length; i++)
        {
            int axis = axes[i] < 0 ? axes[i]+shape.Length : axes[i], size = x.Shape[axis];
            from[axis] = Math.Clamp(starts[i] < 0 ? starts[i]+size : starts[i],0,size);
            shape[axis] = Math.Max(0,Math.Clamp(ends[i] < 0 ? ends[i]+size : ends[i],0,size)-from[axis]);
        }
        if (x.Whole != null) return shape.Length == 1 ? new(shape,x.Whole[from[0]..(from[0]+shape[0])]) : throw new NotSupportedException("The network takes a part of a table of whole numbers.");
        var y = Tensor.Rent(shape);
        if (y.Count == 0) return y;
        int inner = shape[^1];
        for (int row = 0; row < y.Count/inner; row++)
        {
            int at = from[^1];
            for (int side = shape.Length-2, rest = row, step = x.Shape[^1]; side >= 0; rest /= shape[side],step *= x.Shape[side--]) at += (from[side]+rest%shape[side])*step;
            x.Values.AsSpan(at,inner).CopyTo(y.Values.AsSpan(row*inner));
        }
        return y;
    }

    /// <summary>A shape with more sides, which are one long.</summary>
    /// <param name="added">Their places in the new shape.</param>
    internal static int[] Longer(int[] shape,int[] added)
    {
        var result = new int[shape.Length+added.Length];
        foreach (int place in added) result[place < 0 ? place+result.Length : place] = 1;
        for (int i = 0, from = 0; i < result.Length; i++)
            if (result[i] == 0) result[i] = shape[from++];
        return result;
    }
}

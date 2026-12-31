using System.Buffers;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace FreeSlate.Ocr;

/// <summary>A filter that goes over a picture: each number of the result is a sum of the numbers around its place, in all layers of the
/// picture or in one of them.</summary>
sealed class Filter
{
    internal readonly int High, Wide, StepDown, StepAcross, Top, Left, Bottom, Right;
    /// <summary>The layers of the result.</summary>
    internal readonly int Layers;
    /// <summary>Whether each layer of the picture has a filter of its own.</summary>
    internal readonly bool Single;
    internal float[]? Plus;

    readonly int from;
    float[] weights;
    Rows? rows;

    /// <param name="learned">For each layer of the result the layers of the picture, and for each of them the filter row by row.</param>
    /// <param name="pads">What is added around the picture: above, at the left, below and at the right.</param>
    internal Filter(Tensor learned,int groups,int[] steps,int[] pads)
    {
        if (learned.Shape is not [int layers,int part,int high,int wide]) throw new NotSupportedException("The network has a filter that does not belong to a picture.");
        (Layers,from,High,Wide) = (layers,part*groups,high,wide);
        (StepDown,StepAcross) = steps is [int down,int across] ? (down,across) : (1,1);
        (Top,Left,Bottom,Right) = pads is [int t,int l,int b,int r] ? (t,l,b,r) : (0,0,0,0);
        Single = groups > 1;
        if (Single && (part != 1 || layers != groups)) throw new NotSupportedException("The network has filters in groups that are not supported.");
        weights = learned.Span.ToArray();
    }

    /// <summary>The result is multiplied by something, and something is added to it.</summary>
    internal void Scale(Func<int,float>? times,Func<int,float>? plus)
    {
        int size = weights.Length/Layers;
        if (times != null)
        {
            weights = (float[])weights.Clone();
            for (int i = 0; i < weights.Length; i++) weights[i] *= times(i/size);
            if (Plus != null) for (int i = 0; i < Layers; i++) Plus[i] *= times(i);
            rows = null;
        }
        if (plus == null) return;
        Plus ??= new float[Layers];
        for (int i = 0; i < Layers; i++) Plus[i] += plus(i);
    }

    internal Tensor Run(Tensor picture,bool parallel)
    {
        if (picture.Shape is not [int several,int layers,int height,int width] || layers != from) throw new InvalidDataException("The network has a filter for a picture with other layers.");
        int down = (height+Top+Bottom-High)/StepDown+1, across = (width+Left+Right-Wide)/StepAcross+1;
        if (down <= 0 || across <= 0) throw new InvalidDataException("A picture is too small for the network.");
        var result = Tensor.Rent(several,Layers,down,across);
        for (int i = 0; i < several; i++)
            if (Single) Each(picture.Values,i*layers*height*width,height,width,result.Values,i*Layers*down*across,down,across,parallel);
            else All(picture.Values,i*layers*height*width,height,width,result.Values,i*Layers*down*across,down,across,parallel);
        return result;
    }

    // Every layer of the picture counts: a product of the weights with the numbers that lie below the filter at each place.
    void All(float[] picture,int offset,int height,int width,float[] result,int to,int down,int across,bool parallel)
    {
        int size = High*Wide, depth = from*size;
        rows ??= new Rows(weights,Layers,depth,1,depth);
        Matrices.Multiply(rows,down*across,High == 1 && Wide == 1 && StepDown == 1 && StepAcross == 1 && Top+Left+Bottom+Right == 0 ?
            (first,count,strips) => Matrices.CopyRows(picture,offset,down*across,depth,first,count,strips) : Gather,result,to,Plus,parallel);

        void Gather(int first,int count,Span<float> strips)
        {
            Span<float> line = stackalloc float[Matrices.Part];
            line = line[..count];
            for (int k = 0; k < depth; k++)
            {
                int plane = offset+k/size*height*width, y = k%size/Wide-Top, x = k%size%Wide-Left;
                for (int at = 0; at < count;)
                {
                    int row = (first+at)/across, column = (first+at)%across, many = Math.Min(count-at,across-column);
                    var part = line.Slice(at,many);
                    at += many;
                    int source = row*StepDown+y;
                    if (source < 0 || source >= height)
                    {
                        part.Clear();
                        continue;
                    }
                    // Beyond the edges is nothing.
                    int before = Math.Clamp((-(column*StepAcross+x)+StepAcross-1)/StepAcross,0,many);
                    if (column*StepAcross+x >= 0) before = 0;
                    int last = width-1-(column*StepAcross+x), behind = last < 0 ? 0 : Math.Min(many,last/StepAcross+1);
                    part[..before].Clear();
                    if (behind < many) part[Math.Max(before,behind)..].Clear();
                    if (behind <= before) continue;
                    int start = plane+source*width+column*StepAcross+x;
                    if (StepAcross == 1) picture.AsSpan(start+before,behind-before).CopyTo(part[before..]);
                    else for (int i = before; i < behind; i++) part[i] = picture[start+i*StepAcross];
                }
                Matrices.Scatter(line,strips,k,depth);
            }
        }
    }

    // Each layer by itself.
    void Each(float[] picture,int offset,int height,int width,float[] result,int to,int down,int across,bool parallel)
    {
        if (StepAcross > 2) throw new NotSupportedException("The network has a filter with steps that are not supported.");
        if (parallel && (long)Layers*down*across*High*Wide > 200_000) Parallel.For(0,Layers,Layer);
        else for (int i = 0; i < Layers; i++) Layer(i);

        void Layer(int layer)
        {
            int size = High*Wide, wide = width+Left+Right, high = height+Top+Bottom, half = (wide+1)/2, tail = 32;
            var padded = ArrayPool<float>.Shared.Rent(high*(wide+tail)+tail);
            var numbers = padded.AsSpan(0,high*(wide+tail)+tail);
            // With the steps of two, the numbers at even places stand first, then the others.
            for (int y = 0; y < high; y++)
            {
                var line = numbers.Slice(y*(wide+tail),wide+tail);
                line.Clear();
                if (y < Top || y >= Top+height) continue;
                var source = picture.AsSpan(offset+(layer*height+y-Top)*width,width);
                if (StepAcross == 1) source.CopyTo(line[Left..]);
                else for (int x = 0, at = Left; x < width; x++, at++) line[(at & 1)*(half+tail/2)+at/2] = source[x];
            }
            ref float w = ref weights[layer*size];
            Span<int> places = stackalloc int[size];
            for (int k = 0; k < size; k++) places[k] = k/Wide*(wide+tail)+(StepAcross == 1 ? k%Wide : (k%Wide & 1)*(half+tail/2)+k%Wide/2);
            float plus = Plus?[layer] ?? 0;
            for (int row = 0; row < down; row++)
                Row(ref numbers[row*StepDown*(wide+tail)],ref w,places,result.AsSpan(to+(layer*down+row)*across,across),plus);
            ArrayPool<float>.Shared.Return(padded);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    static void Row(ref float from,ref float weights,ReadOnlySpan<int> places,Span<float> to,float plus)
    {
        ref float result = ref MemoryMarshal.GetReference(to);
        int x = 0;
        for (; x <= to.Length-32; x += 32)
        {
            Vector256<float> a = Vector256.Create(plus), b = a, c = a, d = a;
            for (int k = 0; k < places.Length; k++)
            {
                ref float at = ref Unsafe.Add(ref from,places[k]+x);
                var by = Vector256.Create(Unsafe.Add(ref weights,k));
                a = Vector256.MultiplyAddEstimate(by,Vector256.LoadUnsafe(ref at),a);
                b = Vector256.MultiplyAddEstimate(by,Vector256.LoadUnsafe(ref at,8),b);
                c = Vector256.MultiplyAddEstimate(by,Vector256.LoadUnsafe(ref at,16),c);
                d = Vector256.MultiplyAddEstimate(by,Vector256.LoadUnsafe(ref at,24),d);
            }
            a.StoreUnsafe(ref result,(nuint)x);
            b.StoreUnsafe(ref result,(nuint)x+8);
            c.StoreUnsafe(ref result,(nuint)x+16);
            d.StoreUnsafe(ref result,(nuint)x+24);
        }
        for (; x <= to.Length-8; x += 8)
        {
            var a = Vector256.Create(plus);
            for (int k = 0; k < places.Length; k++) a = Vector256.MultiplyAddEstimate(Vector256.Create(Unsafe.Add(ref weights,k)),Vector256.LoadUnsafe(ref Unsafe.Add(ref from,places[k]+x)),a);
            a.StoreUnsafe(ref result,(nuint)x);
        }
        for (; x < to.Length; x++)
        {
            float a = plus;
            for (int k = 0; k < places.Length; k++) a += Unsafe.Add(ref weights,k)*Unsafe.Add(ref from,places[k]+x);
            to[x] = a;
        }
    }
}

/// <summary>The other way round: each number of a picture is spread over an area of a larger one.</summary>
sealed class Spread
{
    readonly int from, layers, high, wide, stepDown, stepAcross, top, left, bottom, right;
    readonly Rows[] rows;

    /// <param name="learned">For each layer of the picture the layers of the result, and for each of them the filter row by row.</param>
    internal Spread(Tensor learned,int[] steps,int[] pads)
    {
        if (learned.Shape is not [int first,int second,int h,int w]) throw new NotSupportedException("The network has a filter that does not belong to a picture.");
        (from,layers,high,wide) = (first,second,h,w);
        (stepDown,stepAcross) = steps is [int down,int across] ? (down,across) : (1,1);
        (top,left,bottom,right) = pads is [int t,int l,int b,int r] ? (t,l,b,r) : (0,0,0,0);
        rows = [.. Enumerable.Range(0,high*wide).Select(k => new Rows(learned.Span[k..],layers,from,layers*high*wide,high*wide))];
    }

    internal Tensor Run(Tensor picture,bool parallel)
    {
        if (picture.Shape is not [1,int several,int height,int width] || several != from) throw new NotSupportedException("The network has a filter for a picture with other layers.");
        int down = (height-1)*stepDown+high-top-bottom, across = (width-1)*stepAcross+wide-left-right, count = height*width;
        var result = Tensor.Rent(1,layers,down,across);
        result.Span.Clear();
        var part = ArrayPool<float>.Shared.Rent(layers*count);
        for (int k = 0; k < rows.Length; k++)
        {
            Matrices.Multiply(rows[k],count,(first,many,strips) => Matrices.CopyRows(picture.Values,0,count,from,first,many,strips),part,0,null,parallel);
            int dy = k/wide-top, dx = k%wide-left;
            for (int layer = 0; layer < layers; layer++)
                for (int y = 0; y < height; y++)
                {
                    int row = y*stepDown+dy;
                    if (row < 0 || row >= down) continue;
                    var line = result.Values.AsSpan((layer*down+row)*across,across);
                    var source = part.AsSpan((layer*height+y)*width,width);
                    for (int x = 0, at = dx; x < width; x++, at += stepAcross)
                        if (at >= 0 && at < across) line[at] += source[x];
                }
        }
        ArrayPool<float>.Shared.Return(part);
        return result;
    }
}

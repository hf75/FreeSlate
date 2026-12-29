using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace FreeSlate.Ocr;

/// <summary>What is done with each number by itself.</summary>
static class Elements
{
    internal interface IOne
    {
        Vector256<float> Do(Vector256<float> x);
        float Do(float x);
    }

    internal interface ITwo
    {
        static abstract Vector256<float> Do(Vector256<float> x,Vector256<float> y);
        static abstract float Do(float x,float y);
    }

    internal readonly struct Positive : IOne
    {
        public Vector256<float> Do(Vector256<float> x) => Vector256.Max(x,Vector256<float>.Zero);
        public float Do(float x) => Math.Max(x,0);
    }

    /// <summary>A straight line that ends at 0 and at 1.</summary>
    internal readonly struct HardSigmoid(float alpha,float beta) : IOne
    {
        readonly Vector256<float> a = Vector256.Create(alpha), b = Vector256.Create(beta);

        public Vector256<float> Do(Vector256<float> x) => Vector256.Min(Vector256.Max(Vector256.MultiplyAddEstimate(x,a,b),Vector256<float>.Zero),Vector256<float>.One);
        public float Do(float x) => Math.Min(Math.Max(x*alpha+beta,0),1);
    }

    /// <summary>A number times its hard sigmoid, and that times and plus something.</summary>
    internal readonly struct HardSwish(float alpha,float beta,float times,float plus) : IOne
    {
        readonly Vector256<float> a = Vector256.Create(alpha), b = Vector256.Create(beta), t = Vector256.Create(times), p = Vector256.Create(plus);

        public Vector256<float> Do(Vector256<float> x) => Vector256.MultiplyAddEstimate(x*Vector256.Min(Vector256.Max(Vector256.MultiplyAddEstimate(x,a,b),Vector256<float>.Zero),Vector256<float>.One),t,p);
        public float Do(float x) => x*Math.Min(Math.Max(x*alpha+beta,0),1)*times+plus;
    }

    internal readonly struct Sigmoid : IOne
    {
        public Vector256<float> Do(Vector256<float> x) => Vector256<float>.One/(Vector256<float>.One+Vector256.Exp(-x));
        public float Do(float x) => 1/(1+MathF.Exp(-x));
    }

    /// <summary>The power of e, compared with the largest one.</summary>
    internal readonly struct Exponential(float most) : IOne
    {
        readonly Vector256<float> m = Vector256.Create(most);

        public Vector256<float> Do(Vector256<float> x) => Vector256.Exp(x-m);
        public float Do(float x) => MathF.Exp(x-most);
    }

    internal readonly struct Root : IOne
    {
        public Vector256<float> Do(Vector256<float> x) => Vector256.Sqrt(x);
        public float Do(float x) => MathF.Sqrt(x);
    }

    internal readonly struct Line(float times,float plus) : IOne
    {
        readonly Vector256<float> t = Vector256.Create(times), p = Vector256.Create(plus);

        public Vector256<float> Do(Vector256<float> x) => Vector256.MultiplyAddEstimate(x,t,p);
        public float Do(float x) => x*times+plus;
    }

    internal readonly struct Sum : ITwo
    {
        public static Vector256<float> Do(Vector256<float> x,Vector256<float> y) => x+y;
        public static float Do(float x,float y) => x+y;
    }

    internal readonly struct Difference : ITwo
    {
        public static Vector256<float> Do(Vector256<float> x,Vector256<float> y) => x-y;
        public static float Do(float x,float y) => x-y;
    }

    internal readonly struct Product : ITwo
    {
        public static Vector256<float> Do(Vector256<float> x,Vector256<float> y) => x*y;
        public static float Do(float x,float y) => x*y;
    }

    internal readonly struct Quotient : ITwo
    {
        public static Vector256<float> Do(Vector256<float> x,Vector256<float> y) => x/y;
        public static float Do(float x,float y) => x/y;
    }

    internal readonly struct Power : ITwo
    {
        public static Vector256<float> Do(Vector256<float> x,Vector256<float> y) => y == Vector256.Create(2f) ? x*x : Vector256.Create(Do(x[0],y[0]),Do(x[1],y[1]),Do(x[2],y[2]),Do(x[3],y[3]),Do(x[4],y[4]),Do(x[5],y[5]),Do(x[6],y[6]),Do(x[7],y[7]));
        public static float Do(float x,float y) => y == 2 ? x*x : MathF.Pow(x,y);
    }

    internal static void Add(Span<float> values,float add) => Each(values,values,new Line(1,add));

    internal static void Each<T>(ReadOnlySpan<float> x,Span<float> y,T operation) where T : struct,IOne
    {
        y = y[..x.Length];
        ref float from = ref MemoryMarshal.GetReference(x), to = ref MemoryMarshal.GetReference(y);
        int i = 0;
        for (; i <= x.Length-8; i += 8) operation.Do(Vector256.LoadUnsafe(ref from,(nuint)i)).StoreUnsafe(ref to,(nuint)i);
        for (; i < x.Length; i++) y[i] = operation.Do(x[i]);
    }

    internal static Tensor Each<T>(Tensor x,T operation,bool parallel) where T : struct,IOne
    {
        var y = Tensor.Rent(x.Shape);
        const int Part = 1 << 15;
        int parts = (x.Count+Part-1)/Part;
        if (parallel && parts > 2) Parallel.For(0,parts,part => Do(part*Part,Math.Min(Part,x.Count-part*Part)));
        else Do(0,x.Count);
        return y;

        void Do(int from,int count) => Each(x.Values.AsSpan(from,count),y.Values.AsSpan(from,count),operation);
    }

    /// <summary>Two sets of numbers. A side that one of them has only once, or not at all, counts for all of the other one.</summary>
    internal static Tensor Both<T>(Tensor x,Tensor y,bool parallel) where T : struct,ITwo
    {
        int sides = Math.Max(x.Shape.Length,y.Shape.Length);
        int[] a = Longer(x.Shape,sides), b = Longer(y.Shape,sides), shape = new int[sides];
        for (int i = 0; i < sides; i++) shape[i] = a[i] == b[i] || b[i] == 1 ? a[i] : a[i] == 1 ? b[i] : throw new InvalidDataException("The network combines numbers that do not fit together.");
        var result = Tensor.Rent(shape);
        if (result.Count == 0) return result;
        // The last sides that both have, or only one of them, are gone through at once.
        int inner = 1, last = sides;
        bool one = true, other = true;
        while (last > 0 && (inner == 1 || (a[last-1] == shape[last-1]) == one && (b[last-1] == shape[last-1]) == other || shape[last-1] == 1))
        {
            if (shape[last-1] != 1 && inner == 1) (one,other) = (a[last-1] == shape[last-1],b[last-1] == shape[last-1]);
            inner *= shape[--last];
        }
        int outer = result.Count/inner;
        var (stepsA,stepsB) = (Steps(a),Steps(b));
        if (parallel && outer > 1 && result.Count > 1 << 16) Parallel.For(0,outer,Do);
        else for (int i = 0; i < outer; i++) Do(i);
        return result;

        void Do(int index)
        {
            int from = 0, second = 0;
            for (int side = last-1, rest = index; side >= 0; side--)
            {
                int at = rest%shape[side];
                rest /= shape[side];
                if (a[side] != 1) from += at*stepsA[side];
                if (b[side] != 1) second += at*stepsB[side];
            }
            var to = result.Values.AsSpan(index*inner,inner);
            ref float p = ref x.Values[from], q = ref y.Values[second], r = ref MemoryMarshal.GetReference(to);
            int i = 0;
            if (one && other)
            {
                _ = (x.Values[from+inner-1],y.Values[second+inner-1]);
                for (; i <= inner-8; i += 8) T.Do(Vector256.LoadUnsafe(ref p,(nuint)i),Vector256.LoadUnsafe(ref q,(nuint)i)).StoreUnsafe(ref r,(nuint)i);
                for (; i < inner; i++) to[i] = T.Do(x.Values[from+i],y.Values[second+i]);
            }
            else if (one)
            {
                _ = x.Values[from+inner-1];
                var all = Vector256.Create(q);
                for (; i <= inner-8; i += 8) T.Do(Vector256.LoadUnsafe(ref p,(nuint)i),all).StoreUnsafe(ref r,(nuint)i);
                for (; i < inner; i++) to[i] = T.Do(x.Values[from+i],q);
            }
            else
            {
                _ = y.Values[second+(other ? inner-1 : 0)];
                var all = Vector256.Create(p);
                if (other) for (; i <= inner-8; i += 8) T.Do(all,Vector256.LoadUnsafe(ref q,(nuint)i)).StoreUnsafe(ref r,(nuint)i);
                for (; i < inner; i++) to[i] = T.Do(p,y.Values[second+(other ? i : 0)]);
            }
        }

        static int[] Longer(int[] shape,int sides) => shape.Length == sides ? shape : [.. Enumerable.Repeat(1,sides-shape.Length),.. shape];

        static int[] Steps(int[] shape)
        {
            var steps = new int[shape.Length];
            for (int i = shape.Length-1, step = 1; i >= 0; step *= shape[i--]) steps[i] = step;
            return steps;
        }
    }
}

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // One cache and work budget per page, including functions applied per image pixel.
    PdfFunctions? functions;
    double[] Function(object? value, double[] input) => PrepareFunction(value)(input);
    Func<double[], double[]> PrepareFunction(object? value) => (functions ??= new(file)).Prepare(value);

    // Sampled functions and meshes pack arbitrary-width fields most significant bit first.
    internal static uint ReadField(byte[] data, ref long bit, int count)
    {
        if (bit + count > data.LongLength * 8) throw new InvalidDataException("Short PDF sample stream.");
        uint value = 0;
        while (count > 0)
        {
            int left = 8 - (int)(bit & 7), take = Math.Min(left, count);
            value = (value << take) | (uint)((data[bit >> 3] >> (left - take)) & ((1 << take) - 1));
            bit += take;
            count -= take;
        }
        return value;
    }
}

// ISO 32000, 7.10. Validate dimensions when compiling the whole definition,
// including branches not reached by this page. Cached children count towards
// the same depth limit as fresh ones.
sealed class PdfFunctions(PdfFile file)
{
    sealed record Prepared(int Inputs, int Outputs, Func<double[], double[]> Run, int BraceDepth = 0, Stitch? Step = null);
    readonly Dictionary<object, Prepared> cache = [];
    long functionWork = 256_000_000;
    int preparationWork = 2_000_000;

    public Func<double[], double[]> Prepare(object? value) => Compile(value).Run;
    internal int CheckDefinition(Dict definition) => Compile(definition).BraceDepth;

    internal double[][] Sample(Dict definition,IReadOnlyList<double[]> inputs,CancellationToken token)
    {
        int count=inputs.Count;
        if (count is <=0 or >65536) throw new ArgumentOutOfRangeException(nameof(inputs));
        var function=Compile(definition);
        if ((long)count*(function.Inputs+function.Outputs)>2_000_000)
            throw new InvalidDataException("PDF function sample batch limit.");
        var result=new double[count][];
        for (int i=0;i<count;i++)
        {
            token.ThrowIfCancellationRequested();
            result[i]=function.Run(inputs[i] ?? throw new ArgumentException("Missing function input.",nameof(inputs)));
        }
        return result;
    }

    internal bool HasDimensions(Dict definition, int inputs, int outputs)
    {
        var fn = Compile(definition);
        return fn.Inputs == inputs && fn.Outputs == outputs;
    }

    // A chain of indirect stitching functions need not consume a frame
    // of the host call stack per object. Compile each unique child before
    // its parent and retain a cursor, never a copy of the remaining graph.
    Prepared Compile(object? value)
    {
        object root = file.Resolve(value) ?? throw new InvalidDataException("Missing PDF function.");
        if (cache.TryGetValue(root,out var cached)) return cached;
        var path = new Stack<(object Key,object?[] Children,int Position)>();
        var pending = new HashSet<object>();

        void Enter(object key)
        {
            if (--preparationWork < 0 || cache.Count + pending.Count >= 16384)
                throw new InvalidDataException("PDF function count limit.");
            if (!pending.Add(key)) throw new InvalidDataException("Circular PDF function reference.");
            object?[] children = key switch
            {
                Dict fn when file.Resolve(fn.Get("FunctionType")) is 3.0 => file.Array(fn.Get("Functions")),
                Dict => [],
                object?[] { Length: > 0 } a when key == root => a,
                object?[] => throw new InvalidDataException("Nested or empty PDF function array."),
                _ => throw new InvalidDataException("Invalid PDF function.")
            };
            if ((preparationWork -= children.Length) < 0)
                throw new InvalidDataException("PDF function count limit.");
            path.Push((key,children,0));
        }

        Enter(root);
        while (path.TryPop(out var frame))
        {
            if (frame.Position < frame.Children.Length)
            {
                var child = file.Resolve(frame.Children[frame.Position]);
                if (child is not Dict fn) throw new InvalidDataException("Expected a PDF function dictionary.");
                path.Push((frame.Key,frame.Children,frame.Position + 1));
                if (!cache.ContainsKey(fn)) Enter(fn);
                continue;
            }
            pending.Remove(frame.Key);
            if (frame.Key is Dict definition)
                cache[frame.Key] = CompileDictionary(definition);
            else
            {
                var list = frame.Children.Select(Ready).ToArray();
                if (list.Any(p => p.Inputs != list[0].Inputs || p.Outputs != 1))
                    throw new InvalidDataException("Expected single-output functions with matching inputs.");
                cache[frame.Key] = new(list[0].Inputs,list.Length,input =>
                {
                    var result = new double[list.Length];
                    for (int i = 0; i < list.Length; i++) result[i] = list[i].Run(input)[0];
                    return result;
                });
            }
        }
        return cache[root];
    }

    Prepared Ready(object? item) =>
        file.Resolve(item) is Dict fn && cache.TryGetValue(fn,out var compiled) ? compiled :
            throw new InvalidDataException("Missing PDF function child.");

    sealed record Stitch(double[] Edges,double[] Bounds,double[] Encode,bool FirstPoint,
        Prepared[] Pieces,double[] Range);

    // Select a single branch at each level. Clip its input before mapping,
    // then clip the result by each enclosing Range, from inside to outside.
    double[] EvaluateStitch(Stitch current,double x)
    {
        Stack<double[]>? ranges = null;
        while (true)
        {
            x = Math.Clamp(x,current.Edges[0],current.Edges[^1]);
            int i = Array.BinarySearch(current.Bounds,x);
            i = current.FirstPoint && i == 0 ? 0 : i >= 0 ? i + 1 : ~i;
            double f = Fraction(current.Edges[i],current.Edges[i+1],x);
            x = Interpolate(current.Encode[2*i],current.Encode[2*i+1],f);
            if (!double.IsFinite(x)) throw new InvalidDataException("Non-finite encoded function input.");
            var part = current.Pieces[i];
            if (part.Step is not { } next)
            {
                double[] result = part.Run([x]);
                if (ranges != null)
                    foreach (var range in ranges)
                        for (int j = 0; j < result.Length; j++)
                            result[j] = Math.Clamp(result[j],range[2*j],range[2*j+1]);
                return result;
            }
            if ((functionWork -= 1 + (1 + part.Outputs) / 32) < 0)
                throw new InvalidDataException("PDF function evaluation limit.");
            // The outermost wrapper still handles its own Range.
            if (next.Range.Length != 0) (ranges ??= new()).Push(next.Range);
            current = next;
        }
    }

    // Keep an omitted optional entry distinct from an empty or ill-typed one.
    double[] Numbers(Dict fn, string name, int maximum, bool optional = false, bool allowEmpty = false)
    {
        var entry = file.Resolve(fn.Get(name));
        if (entry == null && optional) return [];
        if (entry is not object?[] values || !allowEmpty && values.Length == 0)
            throw new InvalidDataException($"Missing or invalid function /{name} array.");
        if (values.Length > maximum || (preparationWork -= values.Length) < 0)
            throw new InvalidDataException($"PDF function /{name} size limit.");
        var numbers = new double[values.Length];
        for (int i = 0; i < values.Length; i++)
            numbers[i] = file.Resolve(values[i]) is double n && double.IsFinite(n)
                ? n : throw new InvalidDataException($"Non-numeric function /{name} entry.");
        return numbers;
    }

    Prepared CompileDictionary(Dict fn)
    {
        if (file.Resolve(fn.Get("FunctionType")) is not double type || type is not (0 or 2 or 3 or 4))
            throw new InvalidDataException("Missing or invalid /FunctionType.");
        if ((type is 0 or 4) != (fn.Stream != null))
            throw new InvalidDataException("Function types 0 and 4 require streams. Types 2 and 3 require dictionaries.");
        // A sampled function can have arbitrarily many single-sample
        // dimensions. Charge the actual tables to the preparation budget.
        // The calculator has a separate bounded operand stack.
        int pairs = type == 4 ? 2 * PdfCalculator.StackCapacity : int.MaxValue;
        var domain = Numbers(fn, "Domain", pairs);
        var range = Numbers(fn, "Range", pairs, optional: type is 2 or 3);
        foreach (var limits in new[] { domain, range })
        {
            if (limits.Length % 2 != 0) throw new InvalidDataException("Invalid function dimensions.");
            for (int i = 0; i < limits.Length; i += 2)
                if (limits[i] > limits[i+1]) throw new InvalidDataException("Reversed function bounds.");
        }
        int inputs = domain.Length / 2, outputs = range.Length / 2, braceDepth = 0;
        Stitch? stitch = null;
        Func<double[], double[]> evaluate;
        switch (type)
        {
            case 0:
                evaluate = SampledFunction(fn, domain, range);
                break;
            case 2 when inputs == 1:
                var start = Numbers(fn, "C0", int.MaxValue, optional: true);
                var end = Numbers(fn, "C1", int.MaxValue, optional: true);
                if (start.Length == 0) start = [0];
                if (end.Length == 0) end = [1];
                if (start.Length != end.Length) throw new InvalidDataException("Mismatched /C0 and /C1 arrays.");
                if (file.Resolve(fn.Get("N")) is not double exponent ||
                    exponent != Math.Truncate(exponent) && domain[0] < 0 ||
                    exponent < 0 && domain[0] <= 0 && domain[1] >= 0)
                    throw new InvalidDataException("Missing or invalid /N for the exponential function domain.");
                outputs = start.Length;
                evaluate = input =>
                {
                    var result = new double[start.Length];
                    double t = Math.Pow(input[0], exponent);
                    // 7.10.3 computes the whole component before 7.10.1 clips
                    // it. A power outside double precision can still produce
                    // a finite component. Apply it in four smaller factors.
                    bool split = double.IsInfinity(t) || double.IsSubnormal(t) || t == 0 && input[0] != 0;
                    double factor = split ? Math.Pow(Math.Abs(input[0]), exponent * .25) : 0;
                    for (int i = 0; i < result.Length; i++)
                    {
                        double value = split ? ScaledPower(start[i], end[i], factor, t)
                                             : Interpolate(start[i], end[i], t);
                        if (!split && double.IsInfinity(value) && double.IsFinite(end[i] - start[i]))
                            value = Math.FusedMultiplyAdd(t, end[i] - start[i], start[i]);
                        if (range.Length != 0 && double.IsInfinity(value))
                            value = Math.Clamp(value, range[2*i], range[2*i+1]);
                        result[i] = value;
                    }
                    return result;
                };
                break;
            case 3 when inputs == 1:
                var bounds = Numbers(fn, "Bounds", int.MaxValue, allowEmpty: true);
                var items = file.Array(fn.Get("Functions"));
                var enc = Numbers(fn, "Encode", int.MaxValue);
                if (items.Length != bounds.Length + 1 || enc.Length != 2 * items.Length)
                    throw new InvalidDataException("Invalid stitching function dimensions.");
                double[] edges = [domain[0], .. bounds, domain[1]];
                // Both editions allow a final singleton. PDF 2.0 also
                // assigns the lower endpoint to a first singleton, leaving
                // the next interval open there. Interior bounds stay strict.
                bool firstPoint = bounds.Length > 0 && bounds[0] == domain[0];
                if (bounds.Length > 0 && (domain[0] == domain[1] || firstPoint && file.Version != "2.0"))
                    throw new InvalidDataException("Invalid stitching function bounds.");
                for (int i = 0; i < bounds.Length; i++)
                    if (bounds[i] < domain[0] || bounds[i] > domain[1] || i > 0 && bounds[i] <= bounds[i-1])
                        throw new InvalidDataException("Invalid stitching function bounds.");
                var pieces = items.Select(Ready).ToArray();
                if (pieces.Any(p => p.Inputs != 1 || p.Outputs != pieces[0].Outputs))
                    throw new InvalidDataException("Stitching requires one-input functions with matching outputs.");
                outputs = pieces[0].Outputs;
                stitch = new(edges,bounds,enc,firstPoint,pieces,range);
                evaluate = input => EvaluateStitch(stitch,input[0]);
                break;
            case 4:
                var program = new PdfCalculator(file.Decode(fn), outputs);
                braceDepth = program.BraceDepth;
                evaluate = input =>
                {
                    try { return program.Evaluate(input, ref functionWork); }
                    catch (InvalidDataException ex) when (file.Validating && ex.Message.StartsWith("Invalid PDF calculator", StringComparison.Ordinal))
                    {
                        file.Violation("7.10.5", "function.calculator.execution", ex.Message);
                        throw;
                    }
                };
                break;
            default: throw new InvalidDataException("Function types 2 and 3 require one input.");
        }
        if (range.Length != 0 && range.Length != 2 * outputs)
            throw new InvalidDataException("Wrong number of function outputs.");
        return new(inputs, outputs, input =>
        {
            if ((functionWork -= 1 + (inputs + outputs) / 32) < 0) throw new InvalidDataException("PDF function evaluation limit.");
            if (input.Length != inputs) throw new InvalidDataException("Wrong number of function inputs.");
            double[] clipped = input;
            for (int i = 0; i < input.Length; i++)
            {
                if (!double.IsFinite(input[i])) throw new InvalidDataException("Non-finite function input.");
                if (input[i] >= domain[2*i] && input[i] <= domain[2*i+1]) continue;
                if (clipped == input) clipped = (double[])input.Clone();
                clipped[i] = Math.Clamp(input[i], domain[2*i], domain[2*i+1]);
            }
            var output = evaluate(clipped);
            for (int i = 0; i < output.Length; i++)
            {
                if (!double.IsFinite(output[i])) throw new InvalidDataException("Non-finite function result.");
                if (range.Length != 0) output[i] = Math.Clamp(output[i], range[2*i], range[2*i+1]);
            }
            return output;
        }, braceDepth, stitch);
    }

    static double ScaledPower(double start, double end, double factor, double power)
    {
        if (start == end || factor == 0) return start;
        double delta = end - start;
        double product = double.IsFinite(delta) ? delta * factor : (end * .5 - start * .5) * factor * 2;
        // The signed power preserves odd negative bases even after underflow
        // to negative zero. Fuse the final addition to retain cancellation.
        return Math.FusedMultiplyAdd(product * factor * factor, Math.CopySign(factor, power), start);
    }

    static double Fraction(double low, double high, double x)
    {
        if (low == high || x == low) return 0;
        if (x == high) return 1;
        double width = high - low;
        return double.IsFinite(width) ? (x - low) / width : (x * .5 - low * .5) / (high * .5 - low * .5);
    }

    // Preserve both endpoints exactly, even for reversed or very wide intervals.
    static double Interpolate(double start, double end, double f) =>
        f == 0 || start == end ? start : f == 1 ? end :
        double.IsFinite(end - start) ? start + f * (end - start) : (1 - f) * start + f * end;

    readonly record struct Tap(long Offset, double Weight);

    Func<double[], double[]> SampledFunction(Dict fn, double[] domain, double[] range)
    {
        var size = Numbers(fn, "Size", int.MaxValue);
        var encode = Numbers(fn, "Encode", int.MaxValue, optional: true);
        var decode = Numbers(fn, "Decode", int.MaxValue, optional: true);
        if (decode.Length == 0) decode = range;
        if (size.Length != domain.Length / 2 || encode.Length != 0 && encode.Length != domain.Length ||
            decode.Length != range.Length || file.Resolve(fn.Get("BitsPerSample")) is not double width ||
            width is not (1 or 2 or 4 or 8 or 12 or 16 or 24 or 32) ||
            file.Resolve(fn.Get("Order")) is not (null or 1.0 or 3.0))
            throw new InvalidDataException("Invalid sampled function parameters.");
        int bits = (int)width, n = range.Length / 2;
        bool cubic = file.Num(fn.Get("Order")) == 3;
        var bytes = file.Decode(fn);
        double maximum = (1L << bits) - 1;
        long total = (long)n * bits;
        var stride = new long[size.Length];
        for (int i = 0; i < size.Length; i++)
        {
            stride[i] = total;
            if (size[i] < 1 || size[i] != Math.Truncate(size[i]) || size[i] > bytes.LongLength * 8 / total)
                throw new InvalidDataException("Short or invalid sampled function.");
            total *= (long)size[i]; // first input varies fastest, no scanline padding
        }
        if (bytes.LongLength != (total + 7) / 8)
            file.Violation("7.10.2", "function.sampled.length", "Sample table has excess data beyond its final byte.");

        return input =>
        {
            // Compute each axis once. A constant axis, exact grid coordinate or
            // clipped endpoint contributes a fixed offset, not an extra branch.
            // Each varying axis at least doubles the sample count.
            // A byte[] holds fewer than 2^34 bits, so at most 33 axes
            // can vary. Stack usage remains independent of constant axes.
            int varying = Math.Min(33,size.Length);
            Span<Tap> taps = stackalloc Tap[4 * varying];
            Span<byte> counts = stackalloc byte[varying];
            int axes = 0, used = 0, visits = 1;
            long offset = 0;
            for (int i = 0; i < size.Length; i++)
            {
                if (size[i] == 1) continue;
                int j = 2 * i;
                long last = (long)size[i] - 1;
                double from = encode.Length == 0 ? 0 : encode[j];
                double to = encode.Length == 0 ? last : encode[j+1];
                double t = Fraction(domain[j], domain[j+1], input[i]);
                double index = Math.Clamp(Interpolate(from, to, t), 0, last);
                long k = (long)index;
                double f = index - k;
                if (f == 0)
                {
                    offset += k * stride[i];
                    continue;
                }
                int first = used;
                double w0 = 0, w1 = 1 - f, w2 = f, w3 = 0;
                if (cubic && last >= 3)
                {
                    // Interpolating cubic spline with repeated end samples.
                    // Combine coincident taps at either edge.
                    w0 = -0.5 * f * (1-f) * (1-f);
                    w1 = 1 + f * f * (1.5 * f - 2.5);
                    w2 = 0.5 * f * (1 + f * (4 - 3*f));
                    w3 = -0.5 * f * f * (1-f);
                    if (k == 0) { w1 += w0; w0 = 0; }
                    if (k + 1 == last) { w2 += w3; w3 = 0; }
                }
                if (w0 != 0) taps[used++] = new(stride[i] * (k - 1), w0);
                taps[used++] = new(stride[i] * k, w1);
                taps[used++] = new(stride[i] * (k + 1), w2);
                if (w3 != 0) taps[used++] = new(stride[i] * (k + 2), w3);
                counts[axes++] = (byte)(used - first);
                visits *= used - first;
                if (visits > 1_048_576) throw new InvalidDataException("PDF interpolation limit.");
            }
            if ((functionWork -= (long)visits * n) < 0) throw new InvalidDataException("PDF interpolation limit.");
            var result = new double[n];
            SumSamples(taps[..used], counts[..axes], bytes, bits, offset, 1, result);
            for (int i = 0; i < n; i++) result[i] = Interpolate(decode[2*i], decode[2*i+1], result[i] / maximum);
            return result;
        };
    }

    static void SumSamples(ReadOnlySpan<Tap> taps, ReadOnlySpan<byte> counts,
        byte[] bytes, int bits, long offset, double weight, double[] result)
    {
        if (counts.IsEmpty)
        {
            for (int j = 0; j < result.Length; j++) result[j] += weight * Interpreter.ReadField(bytes, ref offset, bits);
            return;
        }
        int start = taps.Length - counts[^1];
        foreach (var tap in taps[start..])
            SumSamples(taps[..start], counts[..^1], bytes, bits, offset + tap.Offset, weight * tap.Weight, result);
    }
}

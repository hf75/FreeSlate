namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Identical functions may occur under different pattern matrices.
    // Share only the encoded function definition. Each matrix, clipping
    // path, domain and painting order remains with its own pattern.
    sealed class ExportFunctionPool(int first, bool share)
    {
        readonly Dictionary<string,int> locations = new(StringComparer.Ordinal);
        internal readonly List<byte[]> Bodies = [];
        long remaining = Limit;

        // 7.10.2. A continuous uniform piecewise linear colour table
        // is already a one-dimensional sampled function. Only convert
        // when every node is exactly representable. 64000 encodes both
        // milli-units from the backend and common binary fractions. A
        // Decode endpoint of 65535 / 64000 restores those exact values.
        static Dict? Uniform(Dict function)
        {
            if (function.Count != 5 || function.Get("Domain") is not object?[] { Length: 2 } domain ||
                domain[0] is not 0.0 || domain[1] is not 1.0 ||
                function.Get("Functions") is not object?[] { Length: >= 16 and <= 4096 } pieces ||
                function.Get("Bounds") is not object?[] bounds || bounds.Length != pieces.Length - 1 ||
                function.Get("Encode") is not object?[] encode || encode.Length != 2 * pieces.Length ||
                pieces[0] is not Dict start || start.Get("C0") is not object?[] { Length: 1 or 3 or 4 } first)
                return null;
            int channels = first.Length;
            const int scale = 64000;
            var samples = new byte[2*channels*(pieces.Length+1)];
            int at = 0;
            bool Add(object?[] row)
            {
                foreach (var value in row)
                {
                    if (value is not double number || number is < 0 or > 1) return false;
                    int encoded = (int)Math.Round(number*scale);
                    if (encoded/(double)scale != number) return false;
                    samples[at++] = (byte)(encoded>>8);
                    samples[at++] = (byte)encoded;
                }
                return true;
            }
            if (!Add(first)) return null;
            var previous = first;
            for (int i = 0; i < pieces.Length; i++)
            {
                if (i != 0 && !Equals(bounds[i-1],i/(double)pieces.Length) ||
                    encode[2*i] is not 0.0 || encode[2*i+1] is not 1.0 ||
                    pieces[i] is not Dict { Count: 5 } part || part.Get("FunctionType") is not 2.0 ||
                    part.Get("N") is not 1.0 || part.Get("Domain") is not object?[] interval ||
                    !interval.SequenceEqual(domain) || part.Get("C0") is not object?[] from ||
                    !from.SequenceEqual(previous) || part.Get("C1") is not object?[] to ||
                    to.Length != channels || !Add(to)) return null;
                previous = to;
            }
            var range = new object?[channels*2];
            var decode = new object?[channels*2];
            for (int i = 0; i < channels; i++)
            {
                range[2*i] = decode[2*i] = 0;
                range[2*i+1] = 1;
                decode[2*i+1] = 65535d/scale;
            }
            return new Dict
            {
                ["FunctionType"] = 0, ["Domain"] = domain, ["Range"] = range, ["Decode"] = decode,
                ["Size"] = new object[] { pieces.Length+1 }, ["BitsPerSample"] = 16,
                ["Filter"] = "FlateDecode", Stream = Deflated(samples)
            };
        }

        internal bool Prepare(Dict shading)
        {
            if (shading.Get("Function") is not Dict function || function.Get("FunctionType") is not 3.0)
                return false;
            if (!share) return PartitionShading(shading);
            var sampled = Uniform(function);
            if (sampled == null) PartitionShading(shading);
            using var buffer = new MemoryStream();
            ObjectPlan.WriteObject(buffer,sampled ?? function);
            var data = buffer.GetBuffer().AsSpan(0,(int)buffer.Length);
            var key = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(data));
            if (!locations.TryGetValue(key,out var index))
            {
                if (first + Bodies.Count >= 2_000_000 || (remaining -= data.Length) < 0)
                    throw new InvalidDataException("PDF export function storage limit.");
                locations.Add(key,index = Bodies.Count);
                Bodies.Add(data.ToArray());
            }
            else if (!data.SequenceEqual(Bodies[index]))
                throw new InvalidDataException("Cannot share different PDF function definitions.");
            shading["Function"] = new Reference(first + index,0);
            return true;
        }
    }

    // 7.10.4. The backend can emit several thousand intervals in a
    // single inline stitching function. Some processors stop at 256.
    // Partition the actual table without sampling it again. Each parent
    // interval uses the identity mapping into the child's original domain.
    // A discontinuity remains closed on the left of the following interval.
    static bool PartitionShading(Dict shading)
    {
        if (shading.Get("Function") is not Dict function || function.Get("FunctionType") is not 3.0 ||
            function.Get("Functions") is not object?[] { Length: > 256 } parts) return false;
        int n = parts.Length;
        if (function.Get("Domain") is not object?[] { Length: 2 } domain ||
            function.Get("Bounds") is not object?[] bounds || bounds.Length != n-1 ||
            function.Get("Encode") is not object?[] scales || scales.Length != 2*n)
            throw new InvalidDataException("Invalid export function intervals.");

        object? Edge(int i) => i == 0 ? domain[0] : i == n ? domain[1] : bounds[i-1];
        const int block = 64;
        int groups = (n+block-1)/block;
        var children = new object?[groups];
        var cuts = new object?[groups-1];
        var encode = new object?[groups*2];
        for (int i = 0; i < groups; i++)
        {
            // Balanced groups also keep an allowed zero-width first or
            // last segment inside a child whose total width is positive.
            int first = (int)((long)i*n/groups), end = (int)((long)(i+1)*n/groups);
            var low = Edge(first);
            var high = Edge(end);
            if (i != 0) cuts[i-1] = low;
            encode[2*i] = low;
            encode[2*i+1] = high;
            children[i] = new Dict
            {
                ["FunctionType"] = 3, ["Domain"] = new object?[] { low, high },
                ["Bounds"] = bounds[first..(end-1)], ["Functions"] = parts[first..end],
                ["Encode"] = scales[(2*first)..(2*end)]
            };
        }
        function["Functions"] = children;
        function["Bounds"] = cuts;
        function["Encode"] = encode;
        return true;
    }
}

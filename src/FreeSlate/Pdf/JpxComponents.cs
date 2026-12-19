namespace FreeSlate.Pdf;

// T.801 Annexes J and K. Only the single irreversible array collection
// and nonlinear point transformations are required by the JPX baseline.
internal static partial class Jpx
{
    sealed record PointCurve(int Format, int Kind, Func<double, double> Inverse);
    sealed record Collection(int[] Inputs, int[] Outputs, int Matrix, int Offset);

    sealed class ComponentTransforms(ComponentTransforms? parent = null)
    {
        readonly Dictionary<int, PointCurve> curves = [];
        readonly Dictionary<int, double[]> arrays = [];
        readonly Dictionary<int, Collection> collections = [];
        readonly Dictionary<int, Parts> segments = [];
        int? order;
        int[]? formats;

        // Zmct and Zmcc index fragments within a header. Concatenate their
        // bytes before interpreting fields, including split IEEE values.
        sealed class Parts
        {
            readonly Dictionary<int, Reader> pieces = [];
            int last = -1, length;

            public Reader? Add(int index, Reader payload)
            {
                if (index == 0) last = payload.Word();
                if (last == 0 && pieces.Count == 0) return payload;
                Require(pieces.TryAdd(index, payload.Take(payload.Left)), "duplicate component transform fragment");
                length = checked(length + pieces[index].Left);
                if (length > 65536 || index > 4096) throw Unsupported("component transformation size limit");
                if (last < 0 || last+1 != pieces.Count) return null;
                int at = 0;
                var joined = new byte[length];
                for (int i = 0; i <= last; i++)
                {
                    if (!pieces.TryGetValue(i, out var item))
                        throw new InvalidDataException("Invalid JPXDecode component transform fragment index.");
                    item.Bytes.AsSpan(item.Pos, item.Left).CopyTo(joined.AsSpan(at));
                    at += item.Left;
                }
                return new Reader(joined, 0, length);
            }
        }

        public void Read(int marker, Reader input)
        {
            switch (marker)
            {
                case 0x78: // CBD
                    Require(parent == null && formats == null, "CBD placement");
                    int field = input.Word(), count = field & 32767;
                    if (count > 32) throw Unsupported("reconstructed component count");
                    Require(count > 0, "CBD count");
                    formats = new int[count];
                    if (field >= 32768) Array.Fill(formats, Format(input));
                    else for (int i = 0; i < count; i++) formats[i] = Format(input);
                    return;
                case 0x77: // MCO
                    Require(order == null, "duplicate MCO");
                    int stages = input.Byte();
                    if (stages > 1) throw Unsupported("transform stages outside JPX baseline");
                    order = stages == 0 ? 0 : input.Byte();
                    Require(stages == 0 || order > 0, "MCO index");
                    return;
                case 0x76: // NLT
                    int channel = input.Word();
                    Require(channel < 32 || channel == 65535, "NLT index");
                    Require(curves.TryAdd(channel, Curve(input)), "duplicate NLT");
                    return;
            }

            int index = input.Word();
            int id = marker == 0x74 ? input.Word() : input.Byte();
            int key = marker << 16 | id;
            Require((id & 255) != 0, "component transform identifier");
            if (!segments.TryGetValue(key, out var item)) segments.Add(key, item = new Parts());
            if (item.Add(index, input) is not { } joined) return;
            segments.Remove(key);
            if (marker == 0x74)
            {
                Require(id < 4096 && (id >> 8 & 3) < 3, "MCT array flags");
                int dataType = id >> 10;
                int size = dataType switch { 0 => 2, 3 => 8, _ => 4 };
                Require(joined.Left > 0 && joined.Left%size == 0, "MCT array size");
                if (joined.Left/size > 1024) throw Unsupported("MCT array dimensions");
                var values = new double[joined.Left/size];
                for (int i = 0; i < values.Length; i++)
                {
                    values[i] = dataType switch
                    {
                        0 => (short)joined.Word(),
                        1 => (int)joined.Long(),
                        2 => BitConverter.Int32BitsToSingle((int)joined.Long()),
                        _ => BitConverter.Int64BitsToDouble((long)joined.Long() << 32 | joined.Long())
                    };
                    Require(double.IsFinite(values[i]), "MCT number");
                }
                Require(arrays.TryAdd(id & 1023, values), "duplicate MCT array");
            }
            else
            {
                if (joined.Word() != 1 || joined.Byte() != 1) throw Unsupported("non-baseline component collection");
                int[] inputs = Indices(joined), outputs = Indices(joined);
                if (joined.Byte() != 0) throw Unsupported("reversible component collection");
                int offset = joined.Byte(), matrix = joined.Byte();
                Require(collections.TryAdd(id, new(inputs, outputs, matrix, offset)), "duplicate MCC");
            }
            Require(joined.Left == 0, "MCC length");
        }

        static int[] Indices(Reader input)
        {
            int field = input.Word(), count = field & 32767;
            Require(count is > 0 and <= 32, "component collection count");
            var list = new int[count];
            for (int i = 0; i < count; i++) list[i] = field < 32768 ? input.Byte() : input.Word();
            Require(list.Distinct().Count() == count, "component collection indices");
            return list;
        }

        static int Format(Reader input)
        {
            int value = input.Byte();
            Require((value & 127) < 38, "reconstructed component precision");
            return value;
        }

        static PointCurve Curve(Reader input)
        {
            int format = Format(input), type = input.Byte();
            if (type == 0) return new(format, type, x => x);
            if (type == 1)
            {
                double Fixed() => input.Byte() + input.Word()/65535.0;
                double e = Fixed(), slope = Fixed(), threshold = Fixed(), a = Fixed(), b = Fixed();
                Require(e > 0 && slope > 0 && a > 0, "gamma parameters");
                return new(format, type, x => Math.Abs(x) <= threshold ? x/slope :
                    Math.CopySign(Math.Pow((Math.Abs(x)+b)/a, 1/e), x));
            }
            if (type != 2) throw Unsupported("non-linear component transform");
            int n = input.Word();
            double min = input.Long()/(double)uint.MaxValue, max = input.Long()/(double)uint.MaxValue;
            int bits = input.Byte();
            Require(n is > 0 and <= 8191 && max > min && bits is > 0 and <= 32, "NLT table");
            double scale = (1L << bits) - 1;
            var values = new double[n+1];
            for (int i = 0; i <= n; i++)
            {
                double value = bits <= 8 ? input.Byte() : bits <= 16 ? input.Word() : input.Long();
                Require(value <= scale, "NLT sample");
                values[i] = value/scale;
            }
            return new(format, type, x =>
            {
                double t = Math.Clamp((x-min)/(max-min), 0, 1)*n;
                int i = Math.Min((int)t, n-1);
                return values[i] + (values[i+1]-values[i])*(t-i);
            });
        }

        PointCurve? Select(int component) =>
            curves.GetValueOrDefault(component) ?? curves.GetValueOrDefault(65535) ?? parent?.Select(component);

        static Component Format(Component source, int field) =>
            new((field & 127) + 1, source.X, source.Y, field >= 128);

        public Component[] Output(Component[] coded, bool beforeCurve = false)
        {
            Require(segments.Count == 0, "incomplete component transform fragments");
            int[]? declared = formats ?? parent?.formats;
            int count = declared?.Length ?? coded.Length;
            Require(curves.Keys.All(k => k == 65535 || k < count), "nonlinear component index");
            var result = new Component[count];
            for (int i = 0; i < count; i++)
            {
                var component = coded[Math.Min(i, coded.Length-1)];
                if (declared != null) component = Format(component, declared[i]);
                if (!beforeCurve && Select(i) is { } curve) component = Format(component, curve.Format);
                result[i] = component;
            }
            return result;
        }

        double[]? ArrayFor(int type, int id, int length)
        {
            if (id == 0) return null;
            int key = type << 8 | id;
            var values = arrays.GetValueOrDefault(key) ?? parent?.arrays.GetValueOrDefault(key);
            Require(values?.Length == length, "MCT matrix or offset dimensions");
            return values;
        }

        public Component[] Reconstruct(ref double[][] planes, Component[] coded, bool matrix, Budget budget)
        {
            var intermediate = Output(coded, true);
            int id = order ?? parent?.order ?? 0;
            if (matrix)
            {
                Require(id > 0 && (formats ?? parent?.formats) != null, "missing component transformation order or depths");
                var collection = collections.GetValueOrDefault(id) ?? parent?.collections.GetValueOrDefault(id)
                    ?? throw new InvalidDataException("Invalid JPXDecode missing MCC.");
                var inputs = collection.Inputs;
                var outputs = collection.Outputs;
                Require(inputs.Length == coded.Length && inputs.All(c => c < coded.Length) &&
                    outputs.Length == intermediate.Length && outputs.All(c => c < intermediate.Length) &&
                    coded.All(c => c.X == coded[0].X && c.Y == coded[0].Y), "component collection geometry");
                int length = planes[0].Length;
                if ((budget.Passes -= (long)inputs.Length * outputs.Length * length) < 0 ||
                    (long)length * outputs.Length > 56_000_000) throw Unsupported("component transformation work limit");
                var factors = ArrayFor(1, collection.Matrix, inputs.Length*outputs.Length);
                var offsets = ArrayFor(2, collection.Offset, outputs.Length);
                var next = new double[outputs.Length][];
                for (int row = 0; row < outputs.Length; row++)
                {
                    int target = outputs[row];
                    var results = next[target] = new double[length];
                    double center = intermediate[target].Signed ? 0 : 1L << (intermediate[target].Precision - 1);
                    Array.Fill(results, (offsets?[row] ?? 0) - center);
                    for (int col = 0; col < inputs.Length; col++)
                    {
                        double factor = factors?[row*inputs.Length + col] ?? (row == col ? 1 : 0);
                        if (factor == 0) continue;
                        var source = planes[inputs[col]];
                        for (int i = 0; i < length; i++) results[i] += factor*source[i];
                    }
                }
                planes = next;
            }
            else Require(id == 0 && intermediate.Length == planes.Length, "unexpected component transformation");
            var final = Output(coded);
            for (int c = 0; c < planes.Length; c++)
            {
                var curve = Select(c);
                if (curve == null || curve.Kind == 0) continue;
                double src = 1L << (intermediate[c].Precision-1), dst = 1L << (final[c].Precision-1);
                bool signedInput = intermediate[c].Signed && curve.Kind != 2;
                bool signedOutput = final[c].Signed && curve.Kind != 2;
                var data = planes[c];
                for (int i = 0; i < data.Length; i++)
                {
                    double y = Math.Clamp(data[i], -src, src-1);
                    double z = curve.Inverse(signedInput ? y/src : (y+src)/(2*src-1));
                    data[i] = signedOutput ? z*dst : z*(2*dst-1)-dst;
                }
            }
            return final;
        }
    }
}

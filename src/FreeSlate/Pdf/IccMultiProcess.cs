using System.Buffers.Binary;

namespace FreeSlate.Pdf;

internal sealed partial class IccProfile
{
    static double Float(ReadOnlySpan<byte> b, int position) => BinaryPrimitives.ReadSingleBigEndian(b[position..]);

    // Validate even tags for intents that this page never selects. A valid
    // fallback can make a broken optional tag invisible in the rendered page.
    internal static void ValidateMultiProcess(ReadOnlyMemory<byte> data, int channels, PdfFile file, int? number)
    {
        void Error(string code, string message) => file.ContentViolation("8.6.5.5", "color.icc." + code, message, number);
        var b = data.Span;
        uint size = BinaryPrimitives.ReadUInt32BigEndian(b);
        uint count = BinaryPrimitives.ReadUInt32BigEndian(b[128..]);
        // CheckDirectory reports directory defects independently of tag type.
        if (size < 132 || size > b.Length || count > (size-132)/12 || count > 4096) return;
        var seen = new HashSet<int>();
        for (int i = 0; i < count; i++)
        {
            var entry = b.Slice(132 + 12*i, 12);
            bool reverse = entry.StartsWith("B2D"u8);
            if ((!reverse && !entry.StartsWith("D2B"u8)) || entry[3] is < (byte)'0' or > (byte)'3') continue;
            string name = System.Text.Encoding.ASCII.GetString(entry[..4]);
            if (!seen.Add(U32(entry, 0))) continue;
            try
            {
                int offset = U32(entry, 4), length = U32(entry, 8);
                if (offset < 132 + count*12 || (offset & 3) != 0 || (long)offset + length > size)
                    throw new InvalidDataException();
                _ = new MultiProcess(data.Slice(offset, length), reverse ? 3 : channels, reverse ? channels : 3);
            }
            catch (NotSupportedException ex)
            {
                file.Warnings.Add($"ICC {name} was not fully checked. {ex.Message}");
            }
            catch (Exception ex) when (ex is ArgumentOutOfRangeException or OverflowException or InvalidDataException)
            {
                Error("mpet", $"Malformed ICC {name} multi-process transform.");
            }
        }
    }

    // ICC.1:2022, 10.16. Position tables define execution order. Multiple
    // positions may point to the same data. The work limits count all uses.
    sealed class MultiProcess
    {
        public const int MaxChannels = 16;
        const int MaxStages = 32;
        int remainingBytes = 64 * 1024 * 1024, remainingSegments = 16384;
        delegate void Element(Span<double> channels);
        readonly (Element Process, int Outputs)[] stages;

        static ReadOnlyMemory<byte> Part(ReadOnlyMemory<byte> data, int start, int count, int i)
        {
            int offset = U32(data.Span, start + 8*i), size = U32(data.Span, start + 8*i + 4);
            if (offset < start + 8*count || size < 12 || ((offset | size) & 3) != 0)
                throw new InvalidDataException();
            return data.Slice(offset, size);
        }

        static void CheckPositions(ReadOnlySpan<byte> table, int start, int count)
        {
            // Physical order can differ from execution order. Shared elements
            // have identical positions, not partially overlapping ranges.
            Span<(int Offset, int Size)> ranges = stackalloc (int, int)[count];
            for (int i = 0; i < count; i++)
                ranges[i] = (U32(table, start + 8*i), U32(table, start + 8*i + 4));
            ranges.Sort();
            if (ranges[0].Offset != start + 8*count) throw new InvalidDataException();
            for (int i = 1; i < count; i++)
                if (ranges[i] != ranges[i-1] && ranges[i].Offset < (long)ranges[i-1].Offset + ranges[i-1].Size)
                    throw new InvalidDataException();
        }

        static void ValidateNumbers(ReadOnlySpan<byte> data)
        {
            for (int i = 0; i < data.Length; i += 4)
            {
                float number = BinaryPrimitives.ReadSingleBigEndian(data[i..]);
                if (!float.IsFinite(number) || float.IsSubnormal(number)) throw new InvalidDataException();
            }
        }

        public MultiProcess(ReadOnlyMemory<byte> tag, int inputs, int outputs)
        {
            var b = tag.Span;
            if (!b.StartsWith("mpet"u8) || U32(b, 4) != 0 || U16(b, 8) != inputs || U16(b, 10) != outputs)
                throw new InvalidDataException();
            int count = U32(b, 12);
            if (count < 1 || count > (b.Length - 16)/8) throw new InvalidDataException();
            if (count > MaxStages) throw new NotSupportedException("Stage count exceeds the processing limit.");
            CheckPositions(b, 16, count);
            stages = new (Element, int)[count];
            int channels = inputs;
            for (int i = 0; i < count; i++)
            {
                var part = Part(tag, 16, count, i);
                var e = part.Span;
                int n = U16(e, 8), m = U16(e, 10);
                if (U32(e, 4) != 0 || n != channels || m < 1) throw new InvalidDataException();
                if (m > MaxChannels || (remainingBytes -= part.Length) < 0)
                    throw new NotSupportedException("Transform exceeds the channel or size limit.");
                if (e.StartsWith("matf"u8))
                {
                    if (part.Length != 12 + 4*m*(n+1)) throw new InvalidDataException();
                    ValidateNumbers(e[12..]);
                    var matrix = new double[m*(n+1)];
                    for (int j = 0; j < matrix.Length; j++) matrix[j] = Float(e, 12 + 4*j);
                    stages[i] = (v =>
                    {
                        Span<double> result = stackalloc double[MaxChannels];
                        for (int j = 0; j < m; j++)
                        {
                            double y = matrix[m*n+j];
                            for (int k = 0; k < n; k++) y += matrix[n*j+k] * v[k];
                            result[j] = y;
                        }
                        result[..m].CopyTo(v);
                    }, m);
                }
                else if (e.StartsWith("cvst"u8))
                {
                    if (n != m) throw new InvalidDataException();
                    CheckPositions(e, 12, n);
                    var curves = new SegmentedCurve[n];
                    for (int j = 0; j < n; j++)
                    {
                        var curve = Part(part, 12, n, j);
                        if ((remainingBytes -= curve.Length) < 0)
                            throw new NotSupportedException("Curve data exceeds the processing limit.");
                        curves[j] = new SegmentedCurve(curve, ref remainingSegments);
                    }
                    stages[i] = (v =>
                    {
                        for (int j = 0; j < n; j++) v[j] = curves[j].Apply(v[j]);
                    }, m);
                }
                else if (e.StartsWith("clut"u8))
                {
                    if (e[(12+n)..28].IndexOfAnyExcept((byte)0) >= 0) throw new InvalidDataException();
                    var table = new Grid(e.Slice(12, n), 4, part[28..], m, floatSamples: true);
                    if (table.Length != part.Length - 28) throw new InvalidDataException();
                    ValidateNumbers(e[28..]);
                    stages[i] = (table.Interpolate, m);
                }
                else if (e.StartsWith("bACS"u8) || e.StartsWith("eACS"u8))
                {
                    if (n != m || e.Length != 16) throw new InvalidDataException();
                    stages[i] = (static _ => { }, m);
                }
                else throw new NotSupportedException("Unknown ICC processing element.");
                channels = m;
            }
            if (channels != outputs) throw new InvalidDataException();
        }

        public bool Transform(Span<double> v)
        {
            foreach (var (process, outputs) in stages)
            {
                process(v);
                // Intermediate values are unbounded by device or PCS ranges.
                for (int i = 0; i < outputs; i++)
                    if (!float.IsFinite((float)v[i])) return false;
            }
            return true;
        }

        sealed class SegmentedCurve
        {
            readonly double[] breaks;
            readonly Segment[] segments;

            public SegmentedCurve(ReadOnlyMemory<byte> data, ref int remaining)
            {
                var b = data.Span;
                int count = U16(b, 8);
                if (!b.StartsWith("curf"u8) || U32(b, 4) != 0 || U16(b, 10) != 0 || count == 0)
                    throw new InvalidDataException();
                if ((remaining -= count) < 0) throw new NotSupportedException("Curve segment limit.");
                int at = 12 + 4*(count-1);
                ValidateNumbers(b[12..at]);
                breaks = new double[count-1];
                for (int i = 0; i < breaks.Length; i++)
                {
                    breaks[i] = Float(b, 12 + 4*i);
                    if (i > 0 && breaks[i] <= breaks[i-1]) throw new InvalidDataException();
                }
                segments = new Segment[count];
                for (int i = 0; i < count; i++)
                {
                    var header = b.Slice(at, 12);
                    if (U32(header, 4) != 0) throw new InvalidDataException();
                    at += 12;
                    int kind, length;
                    double first = 0;
                    if (header.StartsWith("parf"u8))
                    {
                        kind = U16(header, 8);
                        if (U16(header, 10) != 0 || kind > 2) throw new InvalidDataException();
                        length = kind == 0 ? 16 : 20;
                    }
                    else if (header.StartsWith("samf"u8) && i > 0 && i < count-1)
                    {
                        kind = 3;
                        length = checked(4 * U32(header, 8));
                        if (length == 0) throw new InvalidDataException();
                        // The stored samples exclude the left break-point.
                        // Its implicit value is the preceding segment's end.
                        first = segments[i-1].End(breaks[i-1]);
                        if (!float.IsFinite((float)first)) throw new InvalidDataException();
                    }
                    else throw new InvalidDataException();
                    var values = data.Slice(at, length);
                    ValidateNumbers(values.Span);
                    segments[i] = new Segment(kind, values, first);
                    at += length;
                }
                if (at != data.Length) throw new InvalidDataException();
            }

            public double Apply(double x)
            {
                int i = Array.BinarySearch(breaks, x);
                if (i < 0) i = ~i;
                if (segments[i].Sampled)
                    return segments[i].Interpolate((x - breaks[i-1]) / (breaks[i] - breaks[i-1]));
                return segments[i].Formula(x);
            }
        }

        readonly record struct Segment(int Kind, ReadOnlyMemory<byte> Data, double First)
        {
            public bool Sampled => Kind == 3;
            public double End(double x) => Sampled ? Float(Data.Span, Data.Length-4) : Formula(x);

            public double Interpolate(double position)
            {
                int n = Data.Length / 4;
                double f = Unit(position)*n;
                int i = Math.Min((int)f, n-1);
                double a = i == 0 ? First : Float(Data.Span, 4*(i-1));
                return a + (Float(Data.Span, 4*i) - a) * (f - i);
            }

            public double Formula(double x)
            {
                var p = Data.Span;
                double a = Float(p, 0), b = Float(p, 4), c = Float(p, 8), d = Float(p, 12);
                return Kind switch
                {
                    0 => Math.Pow(b*x + c, a) + d,
                    1 => b * Math.Log10(c * Math.Pow(x, a) + d) + Float(p, 16),
                    _ => a * Math.Pow(b, c*x + d) + Float(p, 16)
                };
            }
        }
    }
}

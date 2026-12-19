namespace FreeSlate.Pdf;

internal sealed partial class IccProfile
{
    // ICC.1:2022 §§10.10-10.13. The inverse path is needed for the perceptual
    // PCS-black to local CMYK conversion when estimating a print black point.
    sealed class Pipeline
    {
        public readonly Curve[] Input;
        public readonly bool LegacyLab;
        readonly Curve[] output;
        readonly Curve[]? middle;
        readonly double[]? matrix, legacyMatrix;
        readonly Grid? grid;
        readonly bool reverse;

        public Pipeline(ReadOnlyMemory<byte> tag, int channels, bool reverse = false)
        {
            this.reverse = reverse;
            int sources = reverse ? 3 : channels, targets = reverse ? channels : 3;
            var b = tag.Span;
            if (b.Length < 32 || b[8] != sources || b[9] != targets) throw new InvalidDataException();
            if (b.StartsWith(reverse ? "mBA "u8 : "mAB "u8))
            {
                ReadOnlyMemory<byte> Stage(int index)
                {
                    int offset = U32(tag.Span, index);
                    if (offset == 0) return default;
                    if (offset < 32 || (offset & 3) != 0) throw new InvalidDataException();
                    return tag[offset..];
                }

                var bCurves = ReadCurves(Stage(12), 3);
                var mat = Stage(16);
                var m = Stage(20);
                var clut = Stage(24);
                var a = Stage(28);
                if (mat.IsEmpty != m.IsEmpty || a.IsEmpty != clut.IsEmpty) throw new InvalidDataException();
                if (!mat.IsEmpty)
                {
                    matrix = Numbers(mat.Span, 0, 12);
                    middle = ReadCurves(m, 3);
                }
                Curve[] aCurves;
                if (!clut.IsEmpty)
                {
                    aCurves = ReadCurves(a, channels);
                    grid = new Grid(clut.Span[..sources], clut.Span.Slice(16, 1)[0], clut[20..], targets);
                }
                else if (channels == 3) aCurves = [Curve.Identity, Curve.Identity, Curve.Identity];
                else throw new InvalidDataException();
                (Input, output) = reverse ? (bCurves, aCurves) : (aCurves, bCurves);
                return;
            }

            LegacyLab = b.StartsWith("mft2"u8);
            if (!LegacyLab && !b.StartsWith("mft1"u8)) throw new InvalidDataException();
            // The leading matrix of lut8/lut16 applies only to XYZ input, never to device channels.
            if (reverse) legacyMatrix = Numbers(b, 12, 9);
            int bytes = LegacyLab ? 2 : 1;
            int inCount = LegacyLab ? U16(b, 48) : 256;
            int outCount = LegacyLab ? U16(b, 50) : 256;
            if (inCount is < 2 or > 4096 || outCount is < 2 or > 4096) throw new InvalidDataException();
            int pos = LegacyLab ? 52 : 48;
            Curve[] Tables(int count, int size)
            {
                var curves = new Curve[count];
                for (int i = 0; i < count; i++)
                {
                    curves[i] = new Curve(tag.Slice(pos, size * bytes), bytes);
                    pos += size * bytes;
                }
                return curves;
            }

            Input = Tables(sources, inCount);
            Span<byte> points = stackalloc byte[sources];
            points.Fill(b[10]);
            grid = new Grid(points, bytes, tag[pos..], targets);
            pos += grid.Length;
            output = Tables(targets, outCount);
        }

        static Curve[] ReadCurves(ReadOnlyMemory<byte> data, int count)
        {
            var result = new Curve[count];
            int pos = 0;
            for (int i = 0; i < count; i++)
            {
                result[i] = Curve.Read(data[pos..], out int used);
                pos = checked((pos + used + 3) & ~3);
            }
            return result;
        }

        public void XyzInput(Span<double> values)
        {
            if (legacyMatrix is not { } m) return;
            double x = values[0], y = values[1], z = values[2];
            for (int i = 0; i < 3; i++)
                values[i] = m[3*i]*x + m[3*i+1]*y + m[3*i+2]*z;
        }

        public void Transform(Span<double> v, bool labIndex = false)
        {
            if (!reverse) grid?.Interpolate(v);
            if (matrix != null && middle != null)
            {
                if (!reverse)
                    for (int i = 0; i < 3; i++) v[i] = middle[i].Apply(v[i]);
                double x = v[0], y = v[1], z = v[2];
                for (int i = 0; i < 3; i++)
                    v[i] = matrix[3*i]*x + matrix[3*i+1]*y + matrix[3*i+2]*z + matrix[9+i];
                if (reverse)
                    for (int i = 0; i < 3; i++) v[i] = middle[i].Apply(v[i]);
            }
            if (reverse && grid != null)
            {
                if (labIndex) grid.Trilinear(v);
                else grid.Interpolate(v);
            }
            for (int i = 0; i < output.Length; i++) v[i] = output[i].Apply(v[i]);
        }
    }

    sealed class Grid
    {
        readonly byte[] points;
        readonly int[] stride;
        readonly int bytes, outputs;
        readonly ReadOnlyMemory<byte> data;
        public int Length => data.Length;

        public Grid(ReadOnlySpan<byte> points, int bytes, ReadOnlyMemory<byte> data, int outputs, bool floatSamples = false)
        {
            if (bytes is not (1 or 2) && !(bytes == 4 && floatSamples)) throw new InvalidDataException();
            this.points = points.ToArray();
            this.bytes = bytes;
            this.outputs = outputs;
            stride = new int[points.Length];
            int size = outputs * bytes;
            for (int i = points.Length - 1; i >= 0; i--)
            {
                if (points[i] < 2) throw new InvalidDataException();
                stride[i] = size;
                size = checked(size * points[i]);
            }
            this.data = data[..size];
        }

        double Sample(int offset)
        {
            var b = data.Span;
            return bytes switch
            {
                1 => b[offset] / 255.0,
                2 => U16(b, offset) / 65535.0,
                _ => Float(b, offset)
            };
        }

        // Device lookups indexed by PCS Lab need smooth changes along
        // all three axes, particularly in the shadow of a neutral ramp.
        public void Trilinear(Span<double> v)
        {
            if (points.Length != 3) throw new InvalidDataException("Expected a Lab colour table.");
            int offset = 0;
            Span<double> fraction = stackalloc double[3];
            for (int i = 0; i < 3; i++)
            {
                double position = Unit(v[i]) * (points[i]-1);
                int cell = Math.Min((int)position, points[i]-2);
                fraction[i] = position-cell;
                offset += cell*stride[i];
            }
            double x = fraction[0], y = fraction[1], z = fraction[2];
            double Slice(int at)
            {
                double Row(int first) => (1-z)*Sample(first) + z*Sample(first+stride[2]);
                return (1-y)*Row(at) + y*Row(at+stride[1]);
            }
            for (int i = 0; i < outputs; i++, offset += bytes)
                v[i] = (1-x)*Slice(offset) + x*Slice(offset+stride[0]);
        }

        public void Interpolate(Span<double> v)
        {
            int offset = 0;
            for (int i = 0; i < points.Length; i++)
            {
                double p = Unit(v[i]) * (points[i] - 1);
                int cell = Math.Min((int)p, points[i] - 2);
                offset += cell * stride[i];
                v[i] = p - cell;
            }
            if (points.Length == 1)
            {
                double f = v[0];
                for (int i = 0; i < outputs; i++, offset += bytes)
                    v[i] = (1 - f) * Sample(offset) + f * Sample(offset + stride[0]);
                return;
            }
            if (points.Length == 2)
            {
                double x = v[0], y = v[1];
                int dx = stride[0], dy = stride[1];
                for (int i = 0; i < outputs; i++, offset += bytes)
                    v[i] = (1-x) * ((1-y) * Sample(offset) + y * Sample(offset+dy)) +
                        x * ((1-y) * Sample(offset+dx) + y * Sample(offset+dx+dy));
                return;
            }
            if (points.Length > 4)
            {
                // Multi-process elements can have more intermediate channels
                // than the source. Interpolate on an n-dimensional simplex.
                Span<int> steps = stackalloc int[MultiProcess.MaxChannels];
                Span<double> fractions = stackalloc double[MultiProcess.MaxChannels];
                for (int i = 0; i < points.Length; i++)
                {
                    int k = i;
                    while (k > 0 && fractions[k-1] < v[i])
                    {
                        fractions[k] = fractions[k-1];
                        steps[k] = steps[k-1];
                        k--;
                    }
                    steps[k] = stride[i];
                    fractions[k] = v[i];
                }
                for (int i = 0; i < outputs; i++, offset += bytes)
                {
                    int p = offset;
                    double result = (1-fractions[0]) * Sample(p);
                    for (int j = 0; j < points.Length; j++)
                    {
                        p += steps[j];
                        double next = j + 1 == points.Length ? 0 : fractions[j+1];
                        result += (fractions[j] - next) * Sample(p);
                    }
                    v[i] = result;
                }
                return;
            }

            // Tetrahedral interpolation on the final three axes. For CMYK, blend
            // the two adjacent MYK tetrahedra along the cyan axis.
            int first = points.Length - 3;
            double blend = v[0], a = v[first], b = v[first+1], c = v[first+2];
            int da = stride[first], db = stride[first+1], dc = stride[first+2];
            if (a < b) { (a,b) = (b,a); (da,db) = (db,da); }
            if (b < c) { (b,c) = (c,b); (db,dc) = (dc,db); }
            if (a < b) { (a,b) = (b,a); (da,db) = (db,da); }

            double Tetrahedron(int p) =>
                (1-a) * Sample(p) + (a-b) * Sample(p+da) + (b-c) * Sample(p+da+db) + c * Sample(p+da+db+dc);

            for (int i = 0; i < outputs; i++, offset += bytes)
            {
                double result = Tetrahedron(offset);
                if (first == 1) result += blend * (Tetrahedron(offset + stride[0]) - result);
                v[i] = result;
            }
        }
    }
}

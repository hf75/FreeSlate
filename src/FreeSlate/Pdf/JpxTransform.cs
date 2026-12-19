namespace FreeSlate.Pdf;

internal static partial class Jpx
{
    // T.800 Annex F. Interleave low and high samples according to the origin
    // of this resolution. Both filters use whole-sample symmetric extension.
    static void Synthesize(double[] image, int start, int stride, int origin, int n,
                           double[] line, bool reversible)
    {
        if (n <= 1)
        {
            if (n == 1 && (origin & 1) != 0) image[start] *= 0.5;
            return;
        }
        int even = origin & 1, odd = 1-even;
        const double k = 1.230174104914001;
        int offset = start;
        for (int i = even; i < n; i += 2, offset += stride)
            line[i] = reversible ? image[offset] : image[offset]*k;
        for (int i = odd; i < n; i += 2, offset += stride)
            line[i] = reversible ? image[offset] : image[offset]/k;
        if (reversible)
        {
            for (int i = even; i < n; i += 2) line[i] -= Math.Floor((Sum(i) + 2)/4);
            for (int i = odd; i < n; i += 2) line[i] += Math.Floor(Sum(i)/2);
        }
        else
        {
            Lift(even, 0.443506852043971);
            Lift(odd, 0.882911075530934);
            Lift(even, -0.052980118572961);
            Lift(odd, -1.586134342059924);
        }
        for (int i = 0; i < n; i++) image[start+i*stride] = line[i];

        double Sum(int i) => line[i == 0 ? 1 : i-1] + line[i+1 == n ? n-2 : i+1];
        void Lift(int first, double coefficient)
        {
            for (int i = first; i < n; i += 2) line[i] -= coefficient*Sum(i);
        }
    }

    static void InverseWavelet(double[] image, int left, int top, int right, int bottom, Coding coding)
    {
        int stride = right-left;
        double[] line = new double[Math.Max(stride,bottom-top)];
        for (int r = 1; r <= coding.Levels; r++)
        {
            int scale = 1 << (coding.Levels-r);
            int x = Ceil(left,scale), y = Ceil(top,scale);
            int w = Ceil(right,scale)-x, h = Ceil(bottom,scale)-y;
            if (w == 0 || h == 0) continue;
            for (int i = 0; i < h; i++) Synthesize(image, i*stride, 1, x, w, line, coding.Reversible);
            for (int i = 0; i < w; i++) Synthesize(image, i, stride, y, h, line, coding.Reversible);
        }
    }

    // Annex G. Component values are still level-shifted here.
    static (double, double, double) InverseColor(double y, double cb, double cr, bool reversible)
    {
        if (!reversible) return (y + 1.402*cr, y - 0.34413*cb - 0.71414*cr, y + 1.772*cb);
        double g = y - Math.Floor((cb+cr)/4);
        return (g+cr, g, g+cb);
    }

    static byte Round(double v) => (byte)Math.Clamp(v+0.5, 0, 255);

    sealed partial class Tile
    {
        public void Render(byte[] pixels, int width, int originX, int originY, Channel[] map, int size, PackedRows? native, KeyCheck? keys)
        {
            Require(nextPacket == packets.Count && precincts.All(p => p.NextLayer == header.Layers), "missing packets");
            var planes = new double[components.Length][];
            for (int c = 0; c < components.Length; c++)
            {
                var component = components[c];
                int w = Ceil(x1,component.X)-Ceil(x0,component.X), h = Ceil(y1,component.Y)-Ceil(y0,component.Y);
                if (w == 0 || h == 0) throw Unsupported("empty subsampled tile component");
                planes[c] = new double[w*h];
            }
            foreach (var p in precincts)
            {
                int c = p.C;
                var code = header.Codes[c]!;
                int stride = Ceil(x1,components[c].X)-Ceil(x0,components[c].X);
                foreach (var group in p.Groups)
                foreach (var block in group.Blocks)
                {
                    if (block.Passes == 0) continue;
                    var coefficients = new Coefficients(block.Width, block.Height, group.Band, code.Style);
                    coefficients.Decode(block, planes[c], stride, code.Reversible, header.Roi[c]);
                }
            }
            for (int c = 0; c < components.Length; c++)
            {
                var comp = components[c];
                InverseWavelet(planes[c], Ceil(x0,comp.X), Ceil(y0,comp.Y),
                    Ceil(x1,comp.X), Ceil(y1,comp.Y), header.Codes[c]!);
            }
            if (header.Mct)
            {
                Require(components.Length >= 3 && components[0] == components[1] && components[1] == components[2],
                    "component transform dimensions");
                for (int i = 0; i < planes[0].Length; i++)
                    (planes[0][i], planes[1][i], planes[2][i]) = InverseColor(
                        planes[0][i], planes[1][i], planes[2][i], header.Codes[0]!.Reversible);
            }
            if (header.ArrayTransform && header.Transforms == null)
                throw new InvalidDataException("Invalid JPXDecode missing array transformation.");
            var output = header.Transforms?.Reconstruct(ref planes, components, header.ArrayTransform, budget) ?? components;
            for (int channel = 0; channel < map.Length; channel++)
            {
                var (c, column, index, paletteBits, _) = map[channel];
                Require(c < output.Length, "mapped component index");
                var comp = output[c];
                int left = Ceil(x0,comp.X), top = Ceil(y0,comp.Y), stride = Ceil(x1,comp.X)-left;
                long middle = 1L << (comp.Precision-1);
                int max = size == 1 ? 255 : 65535;
                double factor = (double)max/(2*middle-1);
                long paletteMax = (1L<<paletteBits)-1;
                for (int y = y0; y < y1; y++)
                {
                    int row = Math.Max(0, y/comp.Y-top)*stride;
                    int at = ((y-originY)*width+x0-originX)*map.Length + channel;
                    for (int x = x0; x < x1; x++, at += map.Length)
                    {
                        double sample = Math.Round(planes[c][row + Math.Max(0, x/comp.X-left)]);
                        double raw = comp.Signed ? sample : sample + middle;
                        long entry = column==null ? 0 : column[(int)Math.Clamp(raw,0,column.Length-1)];
                        if (native!=null || keys!=null)
                        {
                            long value = column!=null ? entry : (long)Math.Clamp(sample+middle,0,2*middle-1);
                            if (native!=null)
                            {
                                native.Put(pixels,x-originX,y-originY,channel,value);
                                continue;
                            }
                            keys!.Check(at/map.Length,channel,value);
                        }
                        int result = column != null ? (int)((entry*max+paletteMax/2)/paletteMax) :
                            index ? (int)Math.Clamp(raw, 0, 255) : (int)Math.Clamp((sample + middle) * factor + 0.5, 0, max);
                        WriteValue(pixels, at, size, result);
                    }
                }
            }
        }
    }
}

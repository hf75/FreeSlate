namespace FreeSlate.Pdf;

internal sealed partial class Dct
{
    // T.81 A.3.3, coefficients in scan order to frequency coordinates.
    static ReadOnlySpan<byte> ZigZag =>
    [
         0, 1, 8,16, 9, 2, 3,10,17,24,32,25,18,11, 4, 5,
        12,19,26,33,40,48,41,34,27,20,13, 6, 7,14,21,28,
        35,42,49,56,57,50,43,36,29,22,15,23,30,37,44,51,
        58,59,52,45,38,31,39,46,53,60,61,54,47,55,62,63
    ];

    static readonly double[] Basis = Cosines();

    static double[] Cosines()
    {
        var result = new double[32];
        for (int x = 0; x < 4; x++)
            for (int k = 0; k < 8; k++)
                result[8*x + k] = k == 0 ? Math.Sqrt(0.125) : 0.5 * Math.Cos((2*x+1) * k * Math.PI / 16);
        return result;
    }

    // One separable inverse DCT pass. Transpose the result for the next pass.
    static void Pass(ReadOnlySpan<double> source, Span<double> target)
    {
        for (int row = 0; row < 8; row++)
        {
            var v = source.Slice(8*row, 8);
            for (int x = 0; x < 4; x++)
            {
                var m = Basis.AsSpan(x*8, 8);
                double even = m[0]*v[0] + m[2]*v[2] + m[4]*v[4] + m[6]*v[6];
                double odd = m[1]*v[1] + m[3]*v[3] + m[5]*v[5] + m[7]*v[7];
                target[8*x+row] = even + odd;
                target[8*(7-x)+row] = even - odd;
            }
        }
    }

    static byte Clip(double value) => (byte)Math.Clamp((int)(value + 0.5), 0, 255);

    void Inverse(Component c, ReadOnlySpan<short> block, int x, int y)
    {
        int start = 8 * (y * c.Stride + x);
        var quant = c.Quant!;
        if (!block[1..].ContainsAnyExcept((short)0))
        {
            double dc = block[0] * quant[0] / 8.0;
            if (differential)
            {
                for (int j = 0; j < 8; j++)
                    for (int i = 0; i < 8; i++) StoreDifference(c.Plane, start + j*c.Stride+i, dc);
            }
            else if (precision == 8)
            {
                byte level = Clip(128 + dc);
                for (int j = 0; j < 8; j++) c.Plane.AsSpan(start + j*c.Stride, 8).Fill(level);
            }
            else
            {
                for (int j = 0; j < 8; j++)
                    for (int i = 0; i < 8; i++) Store12(c.Plane, start + j*c.Stride+i, dc);
            }
            return;
        }

        Span<double> coefficients = stackalloc double[64];
        Span<double> intermediate = stackalloc double[64];
        for (int i = 0; i < 64; i++) coefficients[ZigZag[i]] = block[i] * quant[i];
        Pass(coefficients, intermediate);
        Pass(intermediate, coefficients);
        for (int j = 0; j < 8; j++)
            for (int i = 0; i < 8; i++)
            {
                if (differential) StoreDifference(c.Plane, start + j*c.Stride+i, coefficients[8*j+i]);
                else if (precision == 8) c.Plane[start + j*c.Stride+i] = Clip(128 + coefficients[8*j+i]);
                else Store12(c.Plane, start + j*c.Stride+i, coefficients[8*j+i]);
            }
    }

    static void StoreDifference(byte[] plane, int index, double residual)
    {
        int value = (int)Math.Clamp(Math.Floor(residual + 0.5), short.MinValue, short.MaxValue);
        plane[2*index] = (byte)(value >> 8);
        plane[2*index+1] = (byte)value;
    }

    // T.81 F.2.1.5. Keep 12-bit samples until chroma interpolation and
    // colour conversion. Maximum quantizers can exceed the sample range.
    static void Store12(byte[] plane, int index, double residual)
    {
        int value = (int)Math.Clamp(residual + 2048.5, 0, 4095);
        plane[2*index] = (byte)(value >> 8);
        plane[2*index+1] = (byte)value;
    }

    bool TransformColors => (adobe >= 0 ? adobe : colorTransform >= 0 ? colorTransform : frame.Length == 3 ? 1 : 0) != 0;

    void FlushCoefficients()
    {
        // All progressive scans, including 12-bit frames, have now completed.
        foreach (var c in frame)
        {
            if (c.Coefficients is not { } coefficients) continue;
            for (int y = 0; y < Divide(c.Height, 8); y++)
                for (int x = 0; x < Divide(c.Width, 8); x++)
                    Inverse(c, coefficients.AsSpan(y*c.Stride*8 + x*64, 64), x, y);
            c.Coefficients = null;
        }
    }

    byte[] Pixels(int bits)
    {
        FlushCoefficients();
        if (precision > 8) return WidePixels(bits);
        int count = frame.Length;
        var pixels = new byte[width * height * count];
        for (int k = 0; k < count; k++)
        {
            var c = frame[k];
            if (precision < 8)
            {
                int max = (1 << precision) - 1;
                for (int i = 0; i < c.Plane.Length; i++)
                    c.Plane[i] = (byte)((c.Plane[i] * 255 + max / 2) / max);
            }
            if (c.H == maxH && c.V == maxV)
            {
                int pos = k;
                for (int y = 0; y < height; y++)
                    for (int x = 0; x < width; x++, pos += count)
                        pixels[pos] = c.Plane[y*c.Stride+x];
            }
            else Upsample(c, pixels, k);
        }

        // An Adobe APP14 marker takes precedence over PDF /ColorTransform.
        // Leave K and the polarity of all four components for the PDF /Decode array.
        if (TransformColors && count is 3 or 4)
        {
            int center = (int)Math.Round((1 << (precision - 1)) * 255.0 / ((1 << precision) - 1));
            for (int i = 0; i < pixels.Length; i += count)
            {
                int y = pixels[i], cb = pixels[i+1] - center, cr = pixels[i+2] - center;
                int r = Clip(y + 1.402 * cr);
                int g = Clip(y - 0.344136 * cb - 0.714136 * cr);
                int b = Clip(y + 1.772 * cb);
                pixels[i] = (byte)(count == 4 ? 255 - r : r);
                pixels[i+1] = (byte)(count == 4 ? 255 - g : g);
                pixels[i+2] = (byte)(count == 4 ? 255 - b : b);
            }
        }
        return pixels;
    }

    // Centre-aligned bilinear reconstruction, with edge replication for odd-sized frames.
    void Upsample(Component c, byte[] output, int pos)
    {
        double scaleX = (double)c.H / maxH, scaleY = (double)c.V / maxV;
        for (int y = 0; y < height; y++)
        {
            double py = Math.Max(0, (y + 0.5)*scaleY - 0.5);
            int top = (int)py * c.Stride, bottom = Math.Min((int)py + 1, c.Height - 1) * c.Stride;
            double v = py - (int)py;
            for (int x = 0; x < width; x++, pos += frame.Length)
            {
                double px = Math.Max(0, (x + 0.5)*scaleX - 0.5);
                int left = (int)px, right = Math.Min(left + 1, c.Width - 1);
                double u = px - left;
                double a = c.Plane[top+left]*(1-u) + c.Plane[top+right]*u;
                double b = c.Plane[bottom+left]*(1-u) + c.Plane[bottom+right]*u;
                output[pos] = Clip(a*(1-v) + b*v);
            }
        }
    }
}

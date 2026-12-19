namespace FreeSlate.Pdf;

internal sealed partial class Dct
{
    // T.81 H.1–H.2. A lossless data unit contains one sample. Predict in
    // the point-transformed domain and expand only after reconstruction.
    void LosslessScan(ReadOnlySpan<byte> b, int n, int selection, int last, int high, int point)
    {
        if ((differential ? selection != 0 : selection is < 1 or > 7) || last != 0 || high != 0 || point >= precision) throw Invalid();
        var scan = new Component[n];
        for (int i = 0; i < n; i++)
        {
            int id = b[1 + 2*i], selector = b[2 + 2*i];
            var c = scan[i] = Array.Find(frame, c => c.Id == id) ?? throw Invalid();
            if ((selector & ~0x30) != 0 || c.Approximation[0] != -1) throw Invalid();
            if (arithmetic)
            {
                c.DcTable = selector >> 4;
                c.Above = new byte[c.Stride];
                c.Left = new byte[c.V];
            }
            else c.Dc = tables[selector >> 4] ?? throw Invalid();
            c.Approximation[0] = point;
        }
        if (n > 1 && scan.Sum(c => c.H * c.V) > 10) throw Invalid();
        int across = n == 1 ? scan[0].Width : columns;
        int down = n == 1 ? scan[0].Height : rows;
        if (interval % across != 0) throw Invalid();
        int restart = 0, firstLine = 0;
        remaining = 0;
        if (arithmetic) StartArithmetic(scan);
        for (int row = 0; row < down; row++)
        {
            if (row > 0 && interval != 0 && row * across % interval == 0)
            {
                CheckPadding();
                if (Marker() != 0xd0 + (restart++ & 7)) throw Invalid();
                remaining = 0;
                firstLine = row;
                if (arithmetic) StartArithmetic(scan);
            }
            for (int column = 0; column < across; column++)
                foreach (var c in scan)
                {
                    int h = n == 1 ? 1 : c.H, v = n == 1 ? 1 : c.V;
                    for (int dy = 0; dy < v; dy++)
                        for (int dx = 0; dx < h; dx++)
                        {
                            int x = column * h + dx, y = row * v + dy;
                            int index = y * c.Stride + x;
                            int predicted = differential ? 0 : Predict(c, index, x, row == firstLine && dy == 0, selection, point);
                            // Table H.2 assigns category 16 to 32768 with no
                            // following bits. All differences add modulo 2^16.
                            int diff = arithmetic ? LosslessDifference(c, x, dy) : Difference(c.Dc!.Read(this));
                            int sample = (predicted + diff) & 65535;
                            if (!differential && sample >= (1 << (precision - point))) throw Invalid();
                            sample <<= point;
                            if (!differential && precision <= 8) c.Plane[index] = (byte)sample;
                            else
                            {
                                c.Plane[2*index] = (byte)(sample >> 8);
                                c.Plane[2*index+1] = (byte)sample;
                            }
                        }
                }
        }
    }

    int Predict(Component c, int index, int x, bool firstLine, int selection, int point)
    {
        int Previous(int at) => (precision <= 8 ? c.Plane[at] : Word(c.Plane, 2 * at)) >> point;
        if (firstLine) return x == 0 ? 1 << (precision - point - 1) : Previous(index - 1);
        int above = Previous(index - c.Stride);
        if (x == 0) return above;
        int left = Previous(index - 1), diagonal = Previous(index - c.Stride - 1);
        return selection switch
        {
            1 => left,
            2 => above,
            3 => diagonal,
            4 => left + above - diagonal,
            5 => left + ((above - diagonal) >> 1),
            6 => above + ((left - diagonal) >> 1),
            _ => (left + above) >> 1
        };
    }

    // Preserve high precision through interpolation, /Decode and color-key
    // masking. PDF's packed 16-bit samples are big-endian.
    byte[] WidePixels(int bits)
    {
        int count = frame.Length, at = 0;
        var pixels = new byte[width * height * count * (bits / 8)];
        Span<double> sample = stackalloc double[4];
        int maximum = (1 << precision) - 1, center = 1 << (precision - 1);
        bool transform = TransformColors && count is 3 or 4;
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                for (int k = 0; k < count; k++)
                {
                    var c = frame[k];
                    if (c.H == maxH && c.V == maxV)
                    {
                        sample[k] = Word(c.Plane, 2 * (y * c.Stride + x));
                        continue;
                    }
                    double px = Math.Max(0, (x + 0.5) * c.H / maxH - 0.5);
                    double py = Math.Max(0, (y + 0.5) * c.V / maxV - 0.5);
                    int left = (int)px, right = Math.Min(left + 1, c.Width - 1);
                    int top = (int)py * c.Stride, bottom = Math.Min((int)py + 1, c.Height - 1) * c.Stride;
                    double u = px - left, v = py - (int)py;
                    double a = Word(c.Plane, 2*(top+left))*(1-u) + Word(c.Plane, 2*(top+right))*u;
                    double b = Word(c.Plane, 2*(bottom+left))*(1-u) + Word(c.Plane, 2*(bottom+right))*u;
                    sample[k] = a*(1-v) + b*v;
                }
                if (transform)
                {
                    double luma = sample[0], cb = sample[1] - center, cr = sample[2] - center;
                    sample[0] = luma + 1.402 * cr;
                    sample[1] = luma - 0.344136 * cb - 0.714136 * cr;
                    sample[2] = luma + 1.772 * cb;
                    if (count == 4) for (int k = 0; k < 3; k++) sample[k] = maximum - sample[k];
                }
                for (int k = 0; k < count; k++)
                {
                    int value = (int)Math.Round(Math.Clamp(sample[k], 0, maximum) * ((1 << bits) - 1) / maximum);
                    if (bits == 16) pixels[at++] = (byte)(value >> 8);
                    pixels[at++] = (byte)value;
                }
            }
        return pixels;
    }
}

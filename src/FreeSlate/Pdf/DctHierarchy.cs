namespace FreeSlate.Pdf;

// T.81 B.3 and J. Each component has its own chain of reconstructed
// references. Component identifiers in a frame need not be in DHP order.
internal sealed partial class Dct
{
    sealed class Level(Component definition)
    {
        public readonly Component Definition = definition;
        public int Width, Height;
        public ushort[]? Samples;
        public bool Final;
    }

    Level[]? hierarchy;
    int sequencePrecision, targetH, targetV, expansion, frameExpansion;
    bool differential, losslessSequence;
    long hierarchySamples;

    void DefineHierarchy(ReadOnlySpan<byte> b)
    {
        if (hierarchy != null || frame.Length != 0 || b.Length < 9 || Word(b, 3) != width ||
            Word(b, 1) != 0 && Word(b, 1) != height || b[0] is < 2 or > 16 ||
            b[5] is < 1 or > 4 || b.Length != 6 + 3*b[5]) throw Invalid();
        sequencePrecision = b[0];
        hierarchy = new Level[b[5]];
        for (int i = 0; i < hierarchy.Length; i++)
        {
            int id = b[6+3*i], h = b[7+3*i] >> 4, v = b[7+3*i] & 15;
            if (h is < 1 or > 4 || v is < 1 or > 4 || b[8+3*i] != 0) throw Invalid();
            for (int j = 0; j < i; j++) if (hierarchy[j].Definition.Id == id) throw Invalid();
            hierarchy[i] = new(new Component(id, h, v, 0));
            targetH = Math.Max(targetH, h);
            targetV = Math.Max(targetV, v);
        }
        foreach (var level in hierarchy)
        {
            var c = level.Definition;
            c.Width = c.Stride = Divide(width*c.H, targetH);
            c.Height = Divide(height*c.V, targetV);
        }
    }

    // A DNL can redefine the height at the end of the first scan. Earlier
    // resolution levels cannot use the final PDF height as their row count.
    int LevelHeight(int declared)
    {
        int p = position;
        while (p < data.Length && data[p] == 255)
        {
            while (p < data.Length && data[p] == 255) p++;
            if (p + 3 > data.Length) throw Invalid();
            int marker = data[p++], length = Word(data, p);
            if (length < 2 || length > data.Length - p) throw Invalid();
            p += length;
            if (marker != 0xda)
            {
                if (marker is >= 0xc0 and <= 0xcf and not (0xc4 or 0xcc) or 0xd9 or 0xde or 0xdf)
                    throw Invalid();
                continue;
            }
            while (p < data.Length)
            {
                int offset = data.AsSpan(p).IndexOf((byte)255);
                if (offset < 0) throw Invalid();
                p += offset;
                while (p < data.Length && data[p] == 255) p++;
                if (p >= data.Length) throw Invalid();
                int code = data[p++];
                if (code is 0 or >= 0xd0 and <= 0xd7) continue;
                if (code != 0xdc) return declared;
                if (p + 4 > data.Length || Word(data, p) != 4) throw Invalid();
                return Word(data, p + 2);
            }
        }
        throw Invalid();
    }

    void StartLevel(int marker, ReadOnlySpan<byte> b, out int x, out int y)
    {
        if (frame.Length != 0) CompleteLevel();
        differential = (marker & 4) != 0;
        arithmetic = marker >= 0xc9;
        progressive = (marker & 3) == 2;
        lossless = (marker & 3) == 3;
        baseline = marker == 0xc0;
        if (baseline && b[0] != 8 || expansion != 0 && !differential) throw Invalid();
        frameExpansion = expansion;
        expansion = 0;
        if (hierarchy == null)
        {
            if (differential) throw Invalid();
            x = width;
            y = height;
            return;
        }
        if (b[0] != sequencePrecision) throw Invalid();
        x = Word(b, 3);
        y = LevelHeight(Word(b, 1));
        if (x == 0 || x > width || y == 0 || y > height || Word(b, 1) > height) throw Invalid();
        if (frame.Length == 0) losslessSequence = lossless;
        if (losslessSequence ? !lossless : lossless && !differential) throw Invalid();
        frame = [];
        maxH = maxV = 0;
        scans = 0;
    }

    void CompleteLevel()
    {
        if (hierarchy == null || scans == 0 || frame.Any(c => c.Approximation[0] < 0)) throw Invalid();
        FlushCoefficients();
        foreach (var c in frame)
        {
            var level = Array.Find(hierarchy, l => l.Definition.Id == c.Id) ?? throw Invalid();
            if (level.Final || differential != (level.Samples != null) ||
                c.Width > level.Definition.Width || c.Height > level.Definition.Height)
                throw Invalid();
            bool horizontal = (frameExpansion & 16) != 0, vertical = (frameExpansion & 1) != 0;
            if (differential && (c.Width != level.Width * (horizontal ? 2 : 1) ||
                                 c.Height != level.Height * (vertical ? 2 : 1))) throw Invalid();
            var plane = new ushort[checked(c.Width*c.Height)];
            for (int y = 0, i = 0; y < c.Height; y++)
                for (int x = 0; x < c.Width; x++, i++)
                {
                    int at = y*c.Stride + x;
                    int sample = !differential && precision <= 8 ? c.Plane[at] : Word(c.Plane, 2*at);
                    if (differential) sample += Expand(level, x, y, horizontal, vertical);
                    // Both operands are two's complement values modulo 65536.
                    plane[i] = unchecked((ushort)sample);
                }
            level.Width = c.Width;
            level.Height = c.Height;
            level.Samples = plane;
            level.Final = lossless && !losslessSequence;
        }
    }

    // J.1.1.2. Truncate each horizontal interpolation *before* combining
    // the two rows. The last sample is repeated on each expanded axis.
    static int Expand(Level previous, int x, int y, bool horizontal, bool vertical)
    {
        int ix = horizontal ? x / 2 : x, iy = vertical ? y / 2 : y;
        int Row(int row)
        {
            int at = row * previous.Width + ix;
            int a = previous.Samples![at];
            return horizontal && (x & 1) != 0 && ix + 1 < previous.Width ?
                (a + previous.Samples[at+1]) >> 1 : a;
        }
        int top = Row(iy);
        return vertical && (y & 1) != 0 && iy + 1 < previous.Height ? (top + Row(iy+1)) >> 1 : top;
    }

    void FinishHierarchy()
    {
        if (expansion != 0) throw Invalid();
        CompleteLevel();
        frame = new Component[hierarchy!.Length];
        maxH = targetH;
        maxV = targetV;
        for (int k = 0; k < frame.Length; k++)
        {
            var level = hierarchy[k];
            var c = frame[k] = level.Definition;
            if (level.Samples is not { } pixels || level.Width != c.Width || level.Height != c.Height)
                throw Invalid();
            c.Plane = new byte[pixels.Length * (precision > 8 ? 2 : 1)];
            for (int i = 0; i < pixels.Length; i++)
            {
                int value = pixels[i];
                if (value >= 1 << precision)
                {
                    // A final DCT reconstruction can overshoot the sample range.
                    if (level.Final || losslessSequence) throw Invalid();
                    value = Math.Clamp((short)value, 0, (1 << precision) - 1);
                }
                if (precision <= 8) c.Plane[i] = (byte)value;
                else
                {
                    c.Plane[2*i] = (byte)(value >> 8);
                    c.Plane[2*i+1] = (byte)value;
                }
            }
            level.Samples = null;
        }
        differential = false;
    }
}

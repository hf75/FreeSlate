namespace FreeSlate.Pdf;

// ISO 32000 §7.4.8 and ITU-T T.81, Annexes B, C, D, F, G and H.
// Decode to samples before PDF Decode, colour conversion and masks are applied.
internal sealed partial class Dct(byte[] data, int width, int height, int colorTransform)
{
    sealed class Component(int id, int h, int v, int tq)
    {
        public readonly int Id = id, H = h, V = v, Quantizer = tq;
        public readonly int[] Approximation = new int[64];
        public int Width, Height, Stride, Predictor;
        public int[]? Quant;
        public Huffman? Dc, Ac;
        public int DcTable, AcTable, DcContext;
        public byte[] Above = [], Left = [];
        public byte[] Plane = [];
        public short[]? Coefficients;
    }

    sealed class Huffman
    {
        readonly int[] end = new int[17], offset = new int[17];
        readonly byte[] symbols;

        public Huffman(ReadOnlySpan<byte> counts, ReadOnlySpan<byte> values)
        {
            int code = 0, pos = 0;
            for (int length = 1; length <= 16; length++)
            {
                code <<= 1;
                offset[length] = pos - code;
                pos += counts[length-1];
                end[length] = code += counts[length-1];
                if (code >= (1 << length)) throw Invalid();
            }
            symbols = values.ToArray();
        }

        public int Read(Dct jpeg)
        {
            int code = 0;
            for (int length = 1; length <= 16; length++)
            {
                code = (code << 1) | jpeg.Bits(1);
                if (code < end[length]) return symbols[code + offset[length]];
            }
            throw Invalid();
        }
    }

    readonly Huffman?[] tables = new Huffman[20];
    readonly int[]?[] quantizers = new int[4][];
    Component[] frame = [];
    int position, buffer, remaining, interval, eob, maxH, maxV, columns, rows, scans;
    int adobe = -1;
    readonly bool[] wideQuantizers = new bool[4];
    bool progressive, lossless, arithmetic, baseline;
    int precision;

    static InvalidDataException Invalid() => new("Invalid JPEG stream.");
    static int Divide(int value, int unit) => (value + unit - 1) / unit;
    static int Word(ReadOnlySpan<byte> b, int pos) => (b[pos] << 8) | b[pos+1];

    internal readonly record struct Header(int Marker, int Precision, int Width, int Height, int Count);

    // Walk segment lengths so a thumbnail inside APP1 cannot select the
    // decoder for the enclosing image. No entropy data need be scanned here.
    internal static Header? Describe(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 2 || Word(bytes, 0) != 0xffd8) return null;
        int pos = 2;
        for (int i = 0; i < 65536 && pos < bytes.Length && bytes[pos] == 0xff; i++)
        {
            while (pos < bytes.Length && bytes[pos] == 0xff) pos++;
            if (pos >= bytes.Length) break;
            int code = bytes[pos++];
            if (code is 0xda or 0xd9 || bytes.Length - pos < 2) break;
            int length = Word(bytes, pos);
            if (length < 2 || length > bytes.Length - pos) break;
            if (code is 0xde or 0xf7 or (>= 0xc0 and <= 0xcf) and not (0xc4 or 0xc8 or 0xcc))
            {
                if (length < 8 || length != 8 + 3*bytes[pos+7]) break;
                return new(code, bytes[pos+2], Word(bytes, pos+5), Word(bytes, pos+3), bytes[pos+7]);
            }
            pos += length;
        }
        return null;
    }

    public static bool RequiresSampleDecoding(ReadOnlySpan<byte> bytes) =>
        Describe(bytes) is not { Marker: 0xc0 or 0xc1 or 0xc2, Precision: 8, Height: > 0 };

    public static byte[] Decode(byte[] bytes, int width, int height, int colorTransform,
        out int components, out int bits, int declaredBits = 8)
    {
        if (width <= 0 || height <= 0) throw Invalid();
        if ((long)width * height > 40_000_000) throw new NotSupportedException("JPEG image size limit.");
        if (Describe(bytes) is { Marker: 0xf7 })
            throw new NotSupportedException("JPEG-LS is not a DCTDecode coding process.");
        var jpeg = new Dct(bytes, width, height, colorTransform);
        try
        {
            jpeg.Read();
            components = jpeg.frame.Length;
            bits = jpeg.precision > 8 && declaredBits == 16 ? 16 : 8;
            return jpeg.Pixels(bits);
        }
        catch (InvalidDataException ex) when (jpeg.arithmetic)
        {
            throw new InvalidDataException("Invalid arithmetic JPEG stream.", ex);
        }
        catch (InvalidDataException ex) when (jpeg.lossless)
        {
            throw new InvalidDataException("Invalid lossless JPEG stream.", ex);
        }
        catch (Exception ex) when (ex is OverflowException or ArgumentOutOfRangeException or IndexOutOfRangeException)
        {
            if (jpeg.arithmetic) throw new InvalidDataException("Truncated arithmetic JPEG stream.", ex);
            if (jpeg.lossless) throw new InvalidDataException("Truncated lossless JPEG stream.", ex);
            throw Invalid();
        }
    }

    int Marker()
    {
        if (data[position++] != 0xff) throw Invalid();
        while (data[position] == 0xff) position++;
        return data[position++];
    }

    void Read()
    {
        if (Marker() != 0xd8) throw Invalid();
        int markers = 0, previous = -1, lines = 0;
        bool needLines = false, ended = false;
        while (position < data.Length)
        {
            if (++markers > 65536) throw new NotSupportedException("JPEG marker limit.");
            int marker = Marker();
            if (marker == 0xd9) { ended = true; break; }
            int length = Word(data, position);
            var b = data.AsSpan(position + 2, length - 2);
            position += length;
            switch (marker)
            {
                case 0xde:
                    DefineHierarchy(b);
                    break;
                case 0xdf:
                    if (hierarchy == null || expansion != 0 || b.Length != 1 || b[0] is not (1 or 16 or 17))
                        throw Invalid();
                    expansion = b[0];
                    break;
                case >= 0xc0 and <= 0xcf and not (0xc4 or 0xc8 or 0xcc):
                    if (needLines) throw Invalid();
                    StartLevel(marker, b, out int samples, out lines);
                    needLines = Word(b, 1) != lines;
                    Frame(b, samples, lines);
                    break;
                case 0xc8 or >= 0xf0 and <= 0xfd:
                    throw new NotSupportedException($"Unsupported JPEG extension FF{marker:X2}.");
                case 0xdb:
                    if (b.IsEmpty) throw Invalid();
                    while (!b.IsEmpty)
                    {
                        int id = b[0] & 15, bytes = 1 + (b[0] >> 4);
                        if (id > 3 || bytes > 2) throw Invalid();
                        var q = new int[64];
                        for (int i = 0; i < 64; i++)
                        {
                            q[i] = bytes == 1 ? b[i+1] : Word(b, 2*i+1);
                            if (q[i] == 0) throw Invalid();
                        }
                        wideQuantizers[id] = bytes == 2;
                        quantizers[id] = q;
                        b = b[(1 + 64 * bytes)..];
                    }
                    break;
                case 0xc4:
                    if (b.IsEmpty) throw Invalid();
                    while (!b.IsEmpty)
                    {
                        int id = b[0], count = 0;
                        if ((id & ~0x13) != 0) throw Invalid();
                        for (int i = 1; i <= 16; i++) count += b[i];
                        if (count is < 1 or > 256) throw Invalid();
                        tables[id] = new Huffman(b[1..17], b.Slice(17, count));
                        b = b[(17 + count)..];
                    }
                    break;
                case 0xdc:
                    // T.81 B.2.5. The PDF supplies the expected final height,
                    // so no unbounded image buffer is needed before DNL.
                    if (previous != 0xda || scans != 1 || b.Length != 2 || Word(b, 0) != lines) throw Invalid();
                    needLines = false;
                    break;
                case 0xcc:
                    if (!ReadConditioning(b, conditioning)) throw Invalid();
                    break;
                case 0xdd:
                    if (b.Length != 2) throw Invalid();
                    interval = Word(b, 0);
                    break;
                case 0xda:
                    if (expansion != 0) throw Invalid();
                    Scan(b);
                    CheckPadding();
                    break;
                case 0xee when b.Length >= 12 && b.StartsWith("Adobe"u8): adobe = b[11]; break;
                case >= 0xe0 and <= 0xef or 0xfe: break;
                default: throw Invalid();
            }
            previous = marker;
        }
        if (!ended || needLines || frame.Length == 0 || frame.Any(c => c.Approximation[0] < 0)) throw Invalid();
        if (hierarchy != null) FinishHierarchy();
    }

    // T.81 F.1.2.3. Huffman-coded intervals end with one bits up
    // to the next byte boundary. Arithmetic coders may elide zeroes.
    void CheckPadding()
    {
        if (!arithmetic && (~buffer & ((1 << remaining) - 1)) != 0) throw Invalid();
    }

    void Frame(ReadOnlySpan<byte> b, int frameWidth, int frameHeight)
    {
        int count = b[5];
        precision = b[0];
        if (frame.Length != 0 || (lossless ? precision is < 2 or > 16 : precision is not (8 or 12)) ||
            Word(b, 3) != frameWidth || count is < 1 or > 4 || b.Length != 6 + 3*count)
            throw Invalid();
        frame = new Component[count];
        for (int i = 0; i < count; i++)
        {
            int id = b[6+3*i], h = b[7+3*i] >> 4, v = b[7+3*i] & 15, tq = b[8+3*i];
            if (h is < 1 or > 4 || v is < 1 or > 4 || tq > (lossless ? 0 : 3)) throw Invalid();
            for (int j = 0; j < i; j++) if (frame[j].Id == id) throw Invalid();
            frame[i] = new Component(id, h, v, tq);
            maxH = Math.Max(maxH, h);
            maxV = Math.Max(maxV, v);
        }

        int side = lossless ? 1 : 8, bytes = precision > 8 || differential ? 2 : 1;
        columns = Divide(frameWidth, side * maxH);
        rows = Divide(frameHeight, side * maxV);
        long storage = (long)frameWidth * frameHeight * count * bytes;
        if (hierarchy != null)
        {
            hierarchySamples += (long)frameWidth * frameHeight * count;
            if (hierarchySamples > 192_000_000)
                throw new NotSupportedException("JPEG hierarchical sample limit.");
            storage += hierarchy.Sum(level => 2L * level.Width * level.Height);
        }
        foreach (var c in frame)
        {
            Array.Fill(c.Approximation, -1);
            c.Width = Divide(frameWidth * c.H, maxH);
            c.Height = Divide(frameHeight * c.V, maxV);
            c.Stride = columns * c.H * side;
            int length = checked(c.Stride * rows * c.V * side * bytes);
            int samples = length / bytes;
            storage += length + (progressive || keep ? 2L * samples : 0);
            if (storage > 384L * 1024 * 1024) throw new NotSupportedException("JPEG working memory limit.");
            c.Plane = new byte[length];
            if (progressive || keep) c.Coefficients = new short[samples];
        }
    }

    int Bits(int count)
    {
        while (remaining < count)
        {
            byte value = data[position++];
            if (value == 0xff && data[position++] != 0) throw Invalid();
            buffer = (buffer << 8) | value;
            remaining += 8;
        }
        remaining -= count;
        return (buffer >> remaining) & ((1 << count) - 1);
    }

    int Difference(int size)
    {
        if (size == 0) return 0;
        if (lossless && size == 16) return 32768;
        if (size > (lossless ? 15 : precision + 3)) throw Invalid();
        int bits = Bits(size);
        return bits < (1 << (size - 1)) ? bits + 1 - (1 << size) : bits;
    }

    void Scan(ReadOnlySpan<byte> b)
    {
        int n = b[0];
        if (++scans > 512) throw new NotSupportedException("JPEG scan limit.");
        if (n < 1 || n > frame.Length || b.Length != 4 + 2*n) throw Invalid();
        int first = b[^3], last = b[^2], high = b[^1] >> 4, low = b[^1] & 15;
        if (lossless) { LosslessScan(b, n, first, last, high, low); return; }
        if (progressive)
        {
            if (first > last || last > 63 || (first == 0 ? last != 0 : n != 1) ||
                low > 13 || (high != 0 && high != low + 1)) throw Invalid();
        }
        else if (first != 0 || last != 63 || high != 0 || low != 0) throw Invalid();

        var scan = new Component[n];
        for (int i = 0; i < n; i++)
        {
            int id = b[1+2*i], dc = b[2+2*i] >> 4, ac = b[2+2*i] & 15;
            var c = scan[i] = Array.Find(frame, c => c.Id == id) ?? throw Invalid();
            if (dc > 3 || ac > 3 || (first != 0 && c.Approximation[0] < 0) ||
                baseline && (dc > 1 || ac > 1 || wideQuantizers[c.Quantizer])) throw Invalid();
            c.Quant ??= quantizers[c.Quantizer] ?? throw Invalid();
            if (arithmetic)
            {
                if ((first > 0 && dc != 0) || (last == 0 && ac != 0)) throw Invalid();
                c.DcTable = dc;
                c.AcTable = ac;
            }
            else
            {
                c.Dc = tables[dc];
                c.Ac = tables[16+ac];
                if ((first == 0 && high == 0 && c.Dc == null) || (last != 0 && c.Ac == null)) throw Invalid();
            }
            c.Predictor = 0;
            for (int k = first; k <= last; k++)
            {
                if (c.Approximation[k] != (high == 0 ? -1 : high)) throw Invalid();
                c.Approximation[k] = low;
            }
        }

        int across = n == 1 ? Divide(scan[0].Width, 8) : columns;
        int down = n == 1 ? Divide(scan[0].Height, 8) : rows;
        if (n > 1 && scan.Sum(c => c.H * c.V) > 10) throw Invalid();
        int restart = 0;
        remaining = eob = 0;
        if (arithmetic) StartArithmetic(scan);
        Span<short> scratch = stackalloc short[64];
        for (int unit = 0; unit < across * down; unit++)
        {
            if (unit != 0 && interval != 0 && unit % interval == 0)
            {
                CheckPadding();
                if (eob != 0 || Marker() != 0xd0 + (restart++ & 7)) throw Invalid();
                remaining = 0;
                foreach (var c in scan) c.Predictor = 0;
                if (arithmetic) StartArithmetic(scan);
            }
            foreach (var c in scan)
            {
                int h = n == 1 ? 1 : c.H, v = n == 1 ? 1 : c.V;
                for (int dy = 0; dy < v; dy++)
                    for (int dx = 0; dx < h; dx++)
                    {
                        int x = (unit % across) * h + dx, y = (unit / across) * v + dy;
                        if (c.Coefficients == null)
                        {
                            scratch.Clear();
                            Block(c, scratch, first, last, high, low);
                            Inverse(c, scratch, x, y);
                        }
                        else Block(c, c.Coefficients.AsSpan(y*c.Stride*8 + x*64, 64), first, last, high, low);
                    }
            }
        }
        if (eob != 0) throw Invalid();
    }

    // Coefficients stay in zig-zag order until the inverse transform. DC refinement
    // appends a bit to the signed value, AC refinement increases its magnitude.
    void Block(Component c, Span<short> block, int first, int last, int high, int low)
    {
        if (arithmetic)
        {
            ArithmeticBlock(c, block, first, last, high, low);
            return;
        }
        if (first == 0)
        {
            if (high == 0)
            {
                int value = Difference(c.Dc!.Read(this));
                c.Predictor = differential ? value : c.Predictor + value;
                block[0] = checked((short)(c.Predictor << low));
            }
            else block[0] |= (short)(Bits(1) << low);
            if (last == 0) return;
            first = 1;
        }
        int k = first;
        if (eob == 0)
        {
            while (k <= last)
            {
                int symbol = c.Ac!.Read(this), run = symbol >> 4, size = symbol & 15;
                if (size == 0 && run != 15)
                {
                    if (!progressive && run != 0) throw Invalid();
                    eob = (1 << run) + Bits(run);
                    break;
                }
                if (size > precision + (differential ? 3 : 2) || (high != 0 && size > 1)) throw Invalid();
                int value = Difference(size) << low;
                // Skip only zero coefficients. Nonzeros in a refinement scan
                // have a correction bit even while a zero run is in progress.
                while (k <= last)
                {
                    if (block[k] == 0)
                    {
                        if (run-- == 0) break;
                    }
                    else Refine(block, k, low);
                    k++;
                }
                if (k > last) throw Invalid();
                block[k++] = checked((short)value);
            }
        }
        if (eob > 0)
        {
            if (high != 0)
                for (; k <= last; k++)
                    if (block[k] != 0) Refine(block, k, low);
            eob--;
        }
    }

    void Refine(Span<short> block, int k, int low)
    {
        if (Bits(1) != 0) block[k] = checked((short)(block[k] + (block[k] > 0 ? 1 << low : -(1 << low))));
    }
}

using System.Buffers.Binary;

namespace FreeSlate.Pdf;

// ITU-T T.88. PDF uses the embedded, sequential organization. Global segments may
// supply dictionaries, tables and intermediate regions to the single image page.
internal static partial class Jbig2
{
    static InvalidDataException Invalid() => new("Invalid JBIG2 data.");

    public static byte[] Decode(byte[] encoded, byte[] globals, int width, int height)
    {
        try
        {
            var decoder = new Decoder(width, height);
            decoder.Read(new Input(globals));
            decoder.Read(new Input(encoded));
            return decoder.Samples();
        }
        catch (OverflowException e)
        {
            throw new InvalidDataException("JBIG2 value out of range.", e);
        }
    }

    sealed class Input(ReadOnlyMemory<byte> data)
    {
        int position, pending;
        public ReadOnlySpan<byte> Rest => data.Span[position..];
        public bool BadRetention { get; set; }
        public Input Fork() => new(data[position..]);
        public int Byte() => position < data.Length ? data.Span[position++] : throw Invalid();
        public int Signed() => (sbyte)Byte();
        public int Word() => Byte() << 8 | Byte();
        public int Int() => Word() << 16 | Word();
        public Input Take(int bytes)
        {
            if ((uint)bytes > (uint)Rest.Length) throw Invalid();
            var slice = data.Slice(position, bytes);
            position += bytes;
            return new Input(slice);
        }

        public int Bits(int count)
        {
            int value = 0;
            while (count > 0)
            {
                if (pending == 0) { Byte(); pending = 8; }
                int n = Math.Min(pending, count);
                pending -= n;
                count -= n;
                value = value << n | (data.Span[position - 1] >> pending & ((1 << n) - 1));
            }
            return value;
        }

        public void Align() => pending = 0;
    }

    // JBIG2 uses 1 for black. Keep one byte per pixel while composing bitmaps.
    sealed class Bitmap(int width, int height)
    {
        public readonly int Width = width, Height = height;
        public readonly byte[] Pixels = new byte[width * height];
        public int At(int x, int y) => (uint)x < (uint)Width && (uint)y < (uint)Height ? Pixels[y * Width + x] : 0;
    }

    // T.88 7.2. Both the renderer and the structural validator must
    // use exactly the same segment boundaries, including streamed regions.
    readonly record struct Segment(int Number, int Kind, int[] References, int Page, Input Data, int Rows);

    static Segment ReadSegment(Input input)
    {
        uint number = (uint)input.Int();
        int flags = input.Byte(), type = flags & 63;
        int count = input.Rest.Length > 0 ? input.Rest[0] >> 5 : throw Invalid();
        if (count == 7)
        {
            count = input.Int() & 0x1fffffff;
            if (count > 65536) throw Invalid();
            var retain = input.Take((count + 8) / 8);
            input.BadRetention = count < 5 || retain.Rest[^1] >> ((count & 7) + 1) != 0;
        }
        else if (count > 4) throw Invalid();
        else input.BadRetention = ((input.Byte() & 31) >> (count + 1)) != 0;
        int[] refs = new int[count];
        for (int i = 0; i < count; i++)
        {
            int id = number <= 256 ? input.Byte() : number <= 65536 ? input.Word() : input.Int();
            refs[i] = id;
        }
        int page = (flags & 64) == 0 ? input.Byte() : input.Int();
        int size = input.Int(), rows = -1;
        if (size == -1 && type == 38)
        {
            // §7.2.7. Unknown-length generic regions end with a marker and actual row count.
            var rest = input.Rest;
            if (rest.Length < 24) throw Invalid();
            int coding = rest[17];
            bool mmr = (coding & 1) != 0;
            int start = 18 + AdaptiveCount(coding) * 2;
            if (start > rest.Length) throw Invalid();
            int end = rest[start..].IndexOf(mmr ? (ReadOnlySpan<byte>)[0, 0] : [255, 172]);
            if (end < 0 || end + start > rest.Length - 6) throw Invalid();
            size = start + end + 2;
            rows = BinaryPrimitives.ReadInt32BigEndian(rest[size..]);
            if (rows < 1) throw Invalid();
        }
        var data = input.Take(size);
        if (rows > 0) input.Take(4);
        return new((int)number, type, refs, page, data, rows);
    }

    sealed partial class Decoder
    {
        static readonly object NoBitmap = new();
        readonly Dictionary<int, object> segments = [];
        readonly Bitmap page;
        int pageFlags;
        bool hasPage, memoryProfile, multipleAggregation;

        static NotSupportedException Color() =>
            new("JBIG2 colour extensions are not permitted in PDF images.");
        long remaining = 320_000_000, operations = 640_000_000;

        public Decoder(int width, int height) => page = Allocate(width, height);

        void Charge(long bytes, long work = 0)
        {
            remaining -= bytes;
            operations -= work;
            if (remaining < 0 || operations < 0)
                throw new InvalidDataException("JBIG2 resource limit exceeded.");
        }

        Bitmap Allocate(int width, int height)
        {
            if (width is <= 0 or > 100_000 || height is <= 0 or > 100_000 || (long)width * height > 100_000_000)
                throw Invalid();
            Charge((long)width * height + 80);
            return new Bitmap(width, height);
        }

        public byte[] Samples()
        {
            if (!hasPage || memoryProfile && multipleAggregation) throw Invalid();
            int stride = (page.Width + 7) / 8;
            var bytes = new byte[stride * page.Height];
            Array.Fill(bytes, (byte)255);
            for (int y = 0; y < page.Height; y++)
                for (int x = 0; x < page.Width; x++)
                    if (page.Pixels[y * page.Width + x] != 0)
                        bytes[y * stride + (x >> 3)] ^= (byte)(128 >> (x & 7));
            return bytes;
        }

        public void Read(Input input)
        {
            while (input.Rest.Length > 0)
            {
                var (number, type, ids, _, data, rows) = ReadSegment(input);
                Charge(256 + ids.Length * 20);
                object[] refs = new object[ids.Length];
                for (int i = 0; i < ids.Length; i++)
                    refs[i] = segments.GetValueOrDefault(ids[i]) ?? throw Invalid();
                object? result = null;
                switch (type)
                {
                    case 0: result = Dictionary(data, refs); break;
                    case 16: result = Patterns(data); break;
                    case 4 or 6 or 7 or 20 or 22 or 23 or 36 or 38 or 39 or 40 or 42 or 43:
                        int w = data.Int(), h = data.Int(), x = data.Int(), y = data.Int(), op = data.Byte();
                        if ((op & 8) != 0) throw Color();
                        if (op > 4) throw Invalid();
                        if (rows > 0)
                        {
                            if (rows > h) throw Invalid();
                            h = rows;
                        }
                        var region = Allocate(w, h);
                        switch (type & ~3)
                        {
                            case 4: TextRegion(data, refs, region); break;
                            case 20: Halftone(data, refs, region); break;
                            case 36: GenericRegion(data, region); break;
                            case 40: RefinementRegion(data, refs, region, x, y); break;
                        }
                        if ((type & 3) == 0) result = region;
                        else
                        {
                            if (!hasPage) throw Invalid();
                            Paste(page, region, x, y, (pageFlags & 64) != 0 || type >= 40 ? op : pageFlags >> 3 & 3);
                        }
                        break;
                    case 48:
                        int width = data.Int(), height = data.Int();
                        if (hasPage || width != page.Width || (height != -1 && height != page.Height)) throw Invalid();
                        hasPage = true;
                        data.Take(8);
                        pageFlags = data.Byte();
                        if ((pageFlags & 128) != 0) throw Color();
                        data.Word();
                        if ((pageFlags & 4) != 0) Array.Fill(page.Pixels, (byte)1);
                        break;
                    case 49 or 51: break;
                    case 52:
                        int count = data.Int();
                        if (count < 0 || data.Rest.Length != 4L * count) throw Invalid();
                        for (int i = 0; i < count; i++) memoryProfile |= data.Int() is 6 or 7;
                        break;
                    case 54: throw Color();
                    case 50: data.Int(); break; // Region coordinates are absolute, even on striped pages.
                    case 53: result = CustomTable(data); break;
                    case 62:
                        int extension = data.Int();
                        if (extension < 0)
                            throw new NotSupportedException($"Unknown necessary JBIG2 extension {extension:X8}.");
                        break;
                    default: throw new NotSupportedException($"Unsupported JBIG2 segment {type}.");
                }
                // A comment extension can refer to an already painted region,
                // a page information segment or another metadata-only segment.
                if (!segments.TryAdd(number, result ?? NoBitmap)) throw Invalid();
            }
        }

        void Paste(Bitmap dest, Bitmap source, int x, int y, int op)
        {
            if (op > 4) throw Invalid();
            if (x <= -source.Width || y <= -source.Height || x >= dest.Width || y >= dest.Height) return;
            int left = Math.Max(0, -x), right = Math.Min(source.Width, dest.Width - x);
            int top = Math.Max(0, -y), bottom = Math.Min(source.Height, dest.Height - y);
            Charge(0, (long)(bottom - top) * (right - left));
            for (int row = top; row < bottom; row++)
            {
                int s = row * source.Width + left, d = (row + y) * dest.Width + x + left;
                for (int col = left; col < right; col++, s++, d++)
                {
                    int a = dest.Pixels[d], b = source.Pixels[s];
                    dest.Pixels[d] = (byte)(op switch
                    {
                        0 => a | b,
                        1 => a & b,
                        2 => a ^ b,
                        3 => a ^ b ^ 1,
                        _ => b
                    });
                }
            }
        }

        Bitmap Slice(Bitmap image, int start, int width)
        {
            var part = Allocate(width, image.Height);
            for (int row = 0; row < image.Height; row++)
                Array.Copy(image.Pixels, row * image.Width + start, part.Pixels, row * width, width);
            return part;
        }
    }
}

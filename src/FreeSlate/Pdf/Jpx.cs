namespace FreeSlate.Pdf;

// JPEG 2000 Part 1 (ITU-T T.800). Accept both a JP2 file and a bare codestream.
// The PDF interpreter supplies the expected raster size before any allocation.
internal static partial class Jpx
{
    static void Require(bool ok, string detail)
    {
        if (!ok) throw new InvalidDataException($"Invalid JPXDecode {detail}.");
    }

    static NotSupportedException Unsupported(string feature) => new($"JPXDecode: {feature} unsupported.");

    sealed class Reader(byte[] bytes, int pos, int end)
    {
        public readonly byte[] Bytes = bytes;
        public int Pos = pos;
        public int Left => end - Pos;
        public Reader Copy() => new(Bytes, Pos, end);
        public Reader Skip(int bytes)
        {
            Require(bytes >= 0 && bytes <= Left, "skip length");
            Pos += bytes;
            return this;
        }
        public int Byte() => Pos < end ? Bytes[Pos++] : throw new InvalidDataException("Short JPXDecode stream.");
        public int Word() => Byte() << 8 | Byte();
        public uint Long() => (uint)Word() << 16 | (uint)Word();
        public int Size()
        {
            uint n = Long();
            Require(n <= int.MaxValue, "size");
            return (int)n;
        }
        public Reader Take(int n)
        {
            Require(n >= 0 && n <= Left, "length");
            int p = Pos;
            Pos += n;
            return new(Bytes, p, Pos);
        }
        public Reader Segment() => Take(Word() - 2);
        public int Marker()
        {
            Require(Byte() == 255, "marker");
            int n;
            do n = Byte(); while (n == 255);
            Require(n > 0, "marker");
            return n;
        }
        public bool At(int marker) => Left >= 2 && Bytes[Pos] == 255 && Bytes[Pos+1] == marker;
    }

    // Annex I. Box lengths include the header and may extend to the end of the file.
    static Reader Box(Reader r, out uint kind)
    {
        int n = r.Size();
        kind = r.Long();
        if (n == 0) return r.Take(r.Left);
        if (n != 1) return r.Take(n - 8);
        Require(r.Long() == 0, "extended box length");
        return r.Take(r.Size() - 16);
    }

    internal sealed record Samples(byte[] Pixels, int Channels, bool Alpha, byte[]? Profile, int[] Depths,
        int Bits, bool Unlabelled = false)
    {
        public System.Collections.BitArray? KeyMiss { get; init; }
        public System.Collections.BitArray? ChromaMiss { get; init; }
        public bool HasOpacity(int ordinary, bool requested) =>
            Alpha || Unlabelled && requested && ordinary > 0 && Channels == ordinary + 1;
    }

    public static Samples Decode(byte[] encoded, int width, int height, bool indexed = false,
        bool embeddedColor = true, bool useOpacity = false, bool modern = false, bool premultiply = false,
        double[]? keys = null)
    {
        Require(width is > 0 and <= 100000 && height is > 0 and <= 100000 &&
                (long)width*height <= 40_000_000, "image dimensions");
        return new Container(encoded).Decode(width, height, indexed, embeddedColor, useOpacity, modern, premultiply, keys:keys);
    }

    internal static (int Width,int Height) EncodedGrid(byte[] encoded,int width,int height) =>
        new Container(encoded).ImageGrid(width,height);

    internal static (int Width,int Height) Inspect(byte[] encoded, int width, int height, bool embedded, bool stencil,
        PdfDiagnostics report)
    {
        var container = new Container(encoded, report);
        var (w,h) = container.ImageGrid(width,height);
        if (w != width || h != height)
            report.Add("7.4.9", "JpxDimensions", "JPEG 2000 dimensions disagree with the image dictionary.");
        container.Inspect(w,h,embedded,stencil);
        return (w,h);
    }

    // Compare the PDF colour key with native channel samples before
    // display scaling or embedded colour conversion. Keep just a bit
    // recording a miss per pixel, even for 38-bit component values.
    sealed class KeyCheck
    {
        readonly int[] index;
        readonly double[] limits;
        public readonly System.Collections.BitArray Miss;
        public KeyCheck? Additional { get; set; }

        public KeyCheck(int count,int[] ordinary,double[] key,int pixels)
        {
            index=new int[count];
            Array.Fill(index,-1);
            for (int i=0;i<ordinary.Length;i++) index[ordinary[i]]=2*i;
            limits=key;
            Miss=new(pixels);
        }

        public void Check(int pixel,int channel,long sample)
        {
            Additional?.Check(pixel,channel,sample);
            int pair=index[channel];
            if (pair>=0 && (sample<limits[pair] || sample>limits[pair+1])) Miss[pixel]=true;
        }
    }

    readonly record struct Channel(int Component, long[]? Column = null, bool Index = false, int PaletteBits = 0, bool PaletteSigned = false);
    static int ReadValue(byte[] bytes, int index, int size) =>
        size == 1 ? bytes[index] : bytes[2*index] << 8 | bytes[2*index + 1];

    static void WriteValue(byte[] bytes, int index, int size, int value)
    {
        if (size == 1) bytes[index] = (byte)value;
        else
        {
            bytes[2*index] = (byte)(value >> 8);
            bytes[2*index+1] = (byte)value;
        }
    }

    static Channel[] ReadChannels(Component[] components, Reader? mapping, Reader? palette, bool indexed)
    {
        if (indexed || mapping == null)
        {
            Require(indexed || palette == null, "palette without component mapping");
            return Enumerable.Range(0, components.Length).Select(i => new Channel(i, Index: indexed && i == 0)).ToArray();
        }
        int count = mapping.Left/4;
        Require(mapping.Left%4 == 0 && count is > 0 and <= 32, "component mapping length");
        long[][] columns = [];
        int[] formats = [];
        if (palette != null)
        {
            int rows = palette.Word(), n = palette.Byte();
            Require(rows is > 0 and <= 1024 && n > 0, "palette dimensions");
            columns = new long[n][];
            formats = new int[n];
            for (int i = 0; i < n; i++)
            {
                formats[i] = palette.Byte();
                Require((formats[i] & 127) < 38, "palette precision");
                columns[i] = new long[rows];
            }
            // T.800 I.5.3.4: each 1..38-bit value occupies a whole number
            // of bytes, right aligned, with zero padding in the high bits.
            for (int row = 0; row < rows; row++)
            for (int i = 0; i < n; i++)
            {
                int bits = (formats[i] & 127) + 1;
                long sample = 0;
                for (int j = 0; j < bits; j += 8) sample = (sample << 8) | (byte)palette.Byte();
                Require(sample < (1L << bits), "palette padding");
                if ((formats[i] & 128) != 0) sample ^= 1L << (bits - 1);
                columns[i][row] = sample;
            }
            Require(palette.Left == 0, "palette length");
        }
        var result = new Channel[count];
        for (int channel = 0; channel < count; channel++)
        {
            int component = mapping.Word(), method = mapping.Byte(), index = mapping.Byte();
            Require(component < components.Length && (method == 0 && index == 0 || method == 1 && index < columns.Length),
                "component mapping");
            result[channel] = method == 1 ? new(component, columns[index], false, (formats[index] & 127) + 1, (formats[index]&128)!=0) :
                new(component);
        }
        return result;
    }

    // Store opacity last even when the file lists its channels in another order.
    static int[] ChannelOrder(int count, Reader? definitions, bool useOpacity, out bool alpha)
    {
        alpha = false;
        if (definitions == null) return Enumerable.Range(0,count).ToArray();
        int[] ordinary = new int[count], opacity = new int[count];
        Array.Fill(ordinary, -1);
        Array.Fill(opacity, -1);
        int whole = -1;
        var kinds = new int[count];
        Array.Fill(kinds, -1);
        for (int i = definitions.Word(); i > 0; i--)
        {
            int channel = definitions.Word(), type = definitions.Word(), association = definitions.Word();
            Require(channel < count, "channel index");
            Require(kinds[channel] < 0 || kinds[channel] == type, "conflicting channel types");
            kinds[channel] = type;
            if (type is 1 or 2)
            {
                if (association == 0)
                {
                    Require(whole < 0, "duplicate whole-image opacity");
                    whole = channel;
                }
                else if (association != 65535)
                {
                    Require(association <= count && opacity[association - 1] < 0, "duplicate component opacity");
                    opacity[association - 1] = channel;
                }
            }
            else if (type == 0 && association is > 0 and < 65535)
            {
                Require(association <= count && ordinary[association - 1] < 0, "channel association");
                ordinary[association - 1] = channel;
            }
        }
        int colors = kinds.Count(t => t is not (1 or 2));
        Require(definitions.Left == 0 && colors > 0 && ordinary.Skip(colors).All(c => c < 0) &&
            opacity.Skip(colors).All(c => c < 0) && (whole < 0 || opacity.All(c => c < 0)), "channel definitions");
        // 7.4.9. Ignore separate opacity channels when SMaskInData is zero.
        // If requested, one channel must cover every ordinary colour channel.
        alpha = useOpacity && colors != count;
        if (alpha)
        {
            Require(count == colors + 1 && (whole >= 0 ||
                opacity[0] >= 0 && opacity.Take(colors).All(c => c == opacity[0])), "component opacity with SMaskInData");
            ordinary[colors] = whole >= 0 ? whole : opacity[0];
        }
        int next = 0;
        for (int i = 0; i < colors; i++)
            if (ordinary[i] < 0)
            {
                while (next < count && (kinds[next] is 1 or 2 || ordinary.Contains(next))) next++;
                Require(next < count, "missing colour channel");
                ordinary[i] = next++;
            }
        int output = colors + (alpha ? 1 : 0);
        Require(ordinary.Take(output).Distinct().Count() == output, "duplicate channel definition");
        return ordinary[..output];
    }

    static bool DefineChannels(ref byte[] pixels, ref int[] depths, int size, Reader? definitions, bool useOpacity)
    {
        int count = depths.Length;
        var ordinary = ChannelOrder(count,definitions,useOpacity,out bool alpha);
        int output = ordinary.Length;
        if (output == count && !ordinary.Where((v,i) => v != i).Any()) return alpha;
        var result = new byte[pixels.Length / count * output];
        int at = 0;
        for (int i = 0; i < pixels.Length; i += count*size)
            for (int c = 0; c < output; c++)
            {
                int from = i + ordinary[c]*size;
                result[at++] = pixels[from];
                if (size == 2) result[at++] = pixels[from+1];
            }
        var original = depths;
        depths = ordinary.Take(output).Select(channel => original[channel]).ToArray();
        pixels = result;
        return alpha;
    }

    readonly record struct Component(int Precision, int X, int Y, bool Signed);
    sealed record Coding(int Levels, int LogX, int LogY, int Style, bool Reversible, byte[] Precincts)
    {
        public static Coding Read(Reader r, int flags)
        {
            int levels = r.Byte(), x = 2+r.Byte(), y = 2+r.Byte(), style = r.Byte(), transform = r.Byte();
            if (levels > 24 || style > 63 || transform > 1) throw Unsupported("coding style or transform");
            Require(x <= 10 && y <= 10 && x+y <= 12, "code-block size");
            byte[] grids = new byte[levels+1];
            for (int i = 0; i <= levels; i++)
            {
                int grid = (flags & 1) == 0 ? 255 : r.Byte();
                Require(i == 0 || (grid & 15) > 0 && grid >= 16, "precinct dimensions");
                grids[i] = (byte)grid;
            }
            return new(levels, x, y, style, transform == 1, grids);
        }
    }

    sealed record Quantization(int Guard, int Type, int[] Values)
    {
        public static Quantization Read(Reader r)
        {
            int sq = r.Byte(), type = sq & 31;
            if (type > 2) throw Unsupported("quantization");
            Require(r.Left is > 0 and <= 194 && (type != 1 || r.Left == 2), "quantization length");
            int[] values = new int[r.Left / (type == 0 ? 1 : 2)];
            for (int i = 0; i < values.Length; i++)
                values[i] = type == 0 ? (r.Byte() >> 3) << 11 : r.Word();
            return new(sq >> 5, type, values);
        }

        public (int Planes, double Step) Band(int resolution, int band, int precision)
        {
            int index = Type == 1 || band == 0 ? 0 : (resolution-1)*3 + band;
            Require(index < Values.Length, "subband quantization");
            int value = Values[index], exponent = value >> 11;
            if (Type == 1) exponent = Math.Max(0, exponent - Math.Max(resolution-1, 0));
            int gain = band == 3 ? 2 : band == 0 ? 0 : 1;
            return (Guard + exponent - 1, Math.ScaleB(1 + (value & 2047)/2048.0, precision + gain - exponent));
        }
    }

    sealed class Header(int count)
    {
        public int Order, Layers;
        public bool Mct, Eph, ArrayTransform, ExtendedCapabilities;
        public ComponentTransforms? Transforms;
        public int Capabilities;
        public Coding?[] Codes = new Coding?[count];
        public Quantization?[] Quants = new Quantization?[count];
        public int[] Roi = new int[count];
        public Progression[]? Progressions;

        public Header Copy() => new(count)
        {
            Order = Order, Layers = Layers, Mct = Mct, Eph = Eph, ArrayTransform = ArrayTransform,
            Capabilities = Capabilities, Transforms = Transforms == null ? null : new(Transforms),
            Codes = [..Codes], Quants = [..Quants], Roi = [..Roi], Progressions = Progressions
        };

        public void Read(int marker, Reader r, bool first)
        {
            if (marker is 0x55 or 0x57 or 0x58 or 0x63 or 0x64) return; // optional length, registration and comment markers
            if (!first && marker != 0x5f) throw Unsupported("coding changes between tile-parts");
            int c = marker is 0x53 or 0x5d or 0x5e ? r.Byte() : 0;
            Require(c < count, "component index");
            switch (marker)
            {
                case 0x50:
                    Require(!ExtendedCapabilities && (Capabilities & 0x4000) != 0, "CAP placement or capabilities");
                    uint mask = r.Long();
                    Require(r.Left == 2*System.Numerics.BitOperations.PopCount(mask), "CAP length");
                    ExtendedCapabilities = true;
                    if ((mask & 0x20000) != 0) throw Unsupported("HTJ2K Part 15 block coding");
                    if (mask != 0) throw Unsupported("extended codestream capability");
                    break;
                case >= 0x74 and <= 0x78:
                    int required = marker == 0x76 ? 0x8200 : 0x8100;
                    Require((Capabilities & required) == required, "missing Part 2 capability flag");
                    (Transforms ??= new()).Read(marker, r);
                    break;
                case 0x52: // COD
                    int flags = r.Byte();
                    Eph = (flags & 4) != 0;
                    Order = r.Byte();
                    Layers = r.Word();
                    int transform = r.Byte();
                    if (Order > 4 || Layers is 0 or > 4096 || transform > 2 || flags > 7)
                        throw Unsupported("progression, layer count or multiple component transform");
                    Mct = transform == 1;
                    ArrayTransform = transform == 2;
                    if (ArrayTransform) Require((Capabilities & 0x8100) == 0x8100, "missing array transform capability");
                    Array.Fill(Codes, Coding.Read(r, flags));
                    break;
                case 0x53: Codes[c] = Coding.Read(r, r.Byte()); break; // COC
                case 0x5c: Array.Fill(Quants, Quantization.Read(r)); break; // QCD
                case 0x5d: Quants[c] = Quantization.Read(r); break; // QCC
                case 0x5e: // RGN
                    if (r.Byte() != 0) throw Unsupported("region of interest coding");
                    Roi[c] = r.Byte();
                    if (Roi[c] > 60) throw Unsupported("region of interest shift");
                    break;
                case 0x5f: // POC, one or more progression ranges
                    Require(r.Left > 0 && r.Left%7 == 0, "progression length");
                    Progressions = new Progression[r.Left/7];
                    for (int i = 0; i < Progressions.Length; i++)
                    {
                        int r0 = r.Byte(), c0 = r.Byte(), layers = r.Word(), r1 = r.Byte(), c1 = r.Byte(), order = r.Byte();
                        if (c1 == 0) c1 = 256;
                        Require(r1 > r0 && c1 > c0 && order <= 4 && layers > 0, "progression range");
                        Progressions[i] = new(r0,c0,layers,r1,c1,order);
                    }
                    break;
                default: throw Unsupported($"marker FF{marker:X2}");
            }
            Require(r.Left == 0, "marker length");
        }
    }

    static int Ceil(int n, int d) => n/d + (n%d == 0 ? 0 : 1);

    sealed class Budget
    {
        public int Blocks = 300_000, Packets = 1_000_000, Segments = 600_000;
        public int ProgressionVisits = 8_000_000, BlockVisits = 32_000_000;
        public long Passes = 1_500_000_000;
    }

    sealed class Decoder
    {
        public Component[] Components { get; private set; }
        readonly Header defaults;
        readonly PackedHeaders packed = new();
        readonly Component[] coded;
        readonly int x0, y0, x1, y1, tileX, tileY, tw, th, across, down;
        readonly Budget budget = new();

        public Decoder(Reader r, int width, int height)
        {
            int capabilities = r.Word();
            x1 = r.Size(); y1 = r.Size(); x0 = r.Size(); y0 = r.Size();
            tw = r.Size(); th = r.Size(); tileX = r.Size(); tileY = r.Size();
            int n = r.Word();
            Require(x1-x0 == width && y1-y0 == height && x1 <= 1<<28 && y1 <= 1<<28 &&
                    tw is > 0 and <= 1<<28 && th is > 0 and <= 1<<28 && tileX <= x0 && tileY <= y0 &&
                    x0 - tileX < tw && y0 - tileY < th, "reference grid");
            across = Ceil(x1-tileX, tw);
            down = Ceil(y1-tileY, th);
            if ((long)across*down > 65535 || n is < 1 or > 32 || (long)n*width*height > 56_000_000)
                throw Unsupported("image complexity");
            defaults = new(n) { Capabilities = capabilities };
            Components = coded = new Component[n];
            for (int c = 0; c < n; c++)
            {
                int format = r.Byte(), precision = (format & 127) + 1, x = r.Byte(), y = r.Byte();
                Require(precision <= 38, "component precision");
                Require(x != 0 && y != 0, "subsampling");
                Components[c] = new(precision, x, y, (format & 128) != 0);
            }
            Require(r.Left == 0, "SIZ length");
        }

        public void ReadMain(Reader r)
        {
            while (!r.At(0x90))
            {
                int marker = r.Marker();
                if (marker == 0x60) packed.Add(r.Segment());
                else defaults.Read(marker, r.Segment(), true);
            }
            Require((defaults.Capabilities & 0x4000) == 0 || defaults.ExtendedCapabilities, "missing CAP");
            Require(defaults.Layers > 0, "missing COD");
            if (defaults.Transforms != null) Components = defaults.Transforms.Output(coded);
        }

        public byte[] Run(Reader r, Channel[] map, int size, PackedRows? native = null, KeyCheck? keys = null)
        {
            var ppm = packed.Join();
            var tiles = new Tile?[across*down];
            var completed = new bool[tiles.Length];
            var totals = new byte[tiles.Length];
            int width = x1-x0;
            var pixels = new byte[native?.Length ?? map.Length*width*(y1-y0)*size];
            int tileParts = 0;
            while (r.At(0x90))
            {
                Require(++tileParts <= 262144, "tile-part count");
                int start = r.Pos;
                r.Marker();
                var sot = r.Segment();
                int index = sot.Word(), length = sot.Size(), part = sot.Byte(), parts = sot.Byte();
                Require(sot.Left == 0 && index < tiles.Length && !completed[index] && (parts == 0 || part < parts), "SOT");
                if (parts != 0)
                {
                    Require(totals[index] == 0 || totals[index] == parts, "inconsistent tile-part count");
                    totals[index] = (byte)parts;
                }
                var body = r.Take(length == 0 ? r.Left - 2 : length - (r.Pos - start));
                int x = tileX + index%across*tw, y = tileY + index/across*th;
                var tile = tiles[index] ??= new Tile(defaults.Copy(), coded, budget,
                    Math.Max(x0,x), Math.Max(y0,y), Math.Min(x1,x+tw), Math.Min(y1,y+th));
                tile.Read(body, part, ppm?.Take(ppm.Size()));
                if (part+1 == totals[index])
                {
                    tile.Render(pixels, width, x0, y0, map, size, native, keys);
                    tiles[index] = null;
                    completed[index] = true;
                }
            }
            Require(r.At(0xd9) && r.Left == 2 && (ppm == null || ppm.Left == 0), "codestream end");
            for (int i = 0; i < tiles.Length; i++)
            {
                if (completed[i]) continue;
                Require(totals[i] == 0, "missing tile-parts");
                if (tiles[i] is not { } tile) throw new InvalidDataException("Missing JPXDecode tile.");
                tile.Render(pixels, width, x0, y0, map, size, native, keys);
            }
            return pixels;
        }
    }
}

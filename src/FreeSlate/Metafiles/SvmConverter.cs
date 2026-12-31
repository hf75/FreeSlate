using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace FreeSlate.Metafiles;

/// <summary>
/// The metafiles of StarOffice, OpenOffice and LibreOffice ("VCLMTF", .svm), in which their files keep the pictures of
/// embedded objects, as enhanced metafiles ([MS-EMF]), which Office and this engine draw. Both are lists of drawing
/// commands with a pen, a brush, a font and a clipping region: lines stay lines and texts stay texts. What is seen through
/// is drawn in the color it has over white, a gradient in steps.
/// </summary>
static class SvmConverter
{
    /// <summary>Whether bytes begin as such a metafile.</summary>
    public static bool Is(ReadOnlySpan<byte> bytes) => bytes.StartsWith("VCLMTF"u8);

    /// <summary>The metafile as an enhanced one; null where its beginning cannot be read. What is damaged further on ends the picture there.</summary>
    public static byte[]? ToEmf(byte[] bytes)
    {
        if (!Is(bytes))
            return null;
        try
        {
            var reader = new Reader(bytes) { At = 6 };
            var (map, width, height, count) = Head(reader);
            // Whole pictures without a size say nothing of how large they are.
            var (w, h) = (width * map.ScaleX * map.UnitX, height * map.ScaleY * map.UnitY);
            if (!(w > 0) || !(h > 0) || w > 1e7 || h > 1e7)
                return null;
            var player = new Player(map, new Emf());
            player.Play(reader, count);
            return player.Output.Finished(w, h);
        }
        catch (Exception e) when (e is ArgumentOutOfRangeException or InvalidDataException or IndexOutOfRangeException or OverflowException)
        {
            return null;
        }
    }

    /// <summary>
    /// A bitmap as StarOffice keeps those it shows for objects, with a mask behind its data or packed in its own way, as
    /// PNG; null for one that any reader of bitmaps knows.
    /// </summary>
    public static byte[]? ToPng(byte[] bytes)
    {
        if (!bytes.AsSpan().StartsWith("BM"u8))
            return null;
        try
        {
            var reader = new Reader(bytes);
            if (reader.Masked() is not { } picture || picture.Mask == null && (bytes.Length < 34 || BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(30)) != 0x01004453) || Emf.Pixels(picture) is not { } pixels)
                return null;
            pixels = [.. pixels];
            if (picture.Mask is { } mask && mask.Width == picture.Width && mask.Height == picture.Height && Emf.Pixels(mask) is { } open)
            {
                for (var i = 0; i < pixels.Length; i += 4)
                    pixels[i + 3] = (byte)(255 - open[i]);
            }
            return Png.Encode(picture.Width, picture.Height, pixels);
        }
        catch (Exception e) when (e is ArgumentOutOfRangeException or InvalidDataException or IndexOutOfRangeException or OverflowException)
        {
            return null;
        }
    }

    /// <summary>What stands before the commands: the units, the picture's size in them, and how many commands follow.</summary>
    static (Map Map, double Width, double Height, uint Count) Head(Reader reader)
    {
        var (_, end) = reader.Block();
        reader.UInt32();
        var map = reader.Map();
        var (width, height) = (reader.Int32(), reader.Int32());
        var count = reader.UInt32();
        reader.At = end;
        return (map, width, height, count);
    }

    /// <summary>How places in units of the picture become hundredths of a millimeter: moved, then scaled.</summary>
    readonly record struct Map(double OriginX, double OriginY, double ScaleX, double ScaleY, double UnitX, double UnitY, bool Relative)
    {
        public (double X, double Y) Apply(double x, double y) => ((x + OriginX) * ScaleX * UnitX, (y + OriginY) * ScaleY * UnitY);
    }

    sealed class Reader(byte[] bytes)
    {
        public int At { get; set; }
        public bool Ended => At >= bytes.Length;

        ReadOnlySpan<byte> Take(int count)
        {
            if (count < 0 || At > bytes.Length - count)
                throw new InvalidDataException("The metafile ends too early.");
            var result = bytes.AsSpan(At, count);
            At += count;
            return result;
        }

        public byte Byte() => Take(1)[0];
        public ushort UInt16() => BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
        public short Int16() => BinaryPrimitives.ReadInt16LittleEndian(Take(2));
        public uint UInt32() => BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        public int Int32() => BinaryPrimitives.ReadInt32LittleEndian(Take(4));
        public byte[] Bytes(int count) => Take(count).ToArray();
        public (double X, double Y) Point() => (Int32(), Int32());

        /// <summary>The head of a versioned block: its version and where it ends.</summary>
        public (int Version, int End) Block()
        {
            var version = UInt16();
            var length = UInt32();
            return (version, (int)Math.Min(bytes.Length, At + (long)length));
        }

        public Map Map()
        {
            var (_, end) = Block();
            var unit = UInt16();
            var (x, y) = Point();
            double Ratio()
            {
                var (above, below) = (Int32(), Int32());
                return below == 0 ? 1 : (double)above / below;
            }
            var (sx, sy) = (Ratio(), Ratio());
            At = end;
            // Hundredths of a millimeter in one unit; a pixel of the screen the picture was made on is taken as a 96th of an inch.
            var size = unit switch
            {
                0 => 1.0, 1 => 10, 2 => 100, 3 => 1000, 4 => 2.54, 5 => 25.4, 6 => 254, 7 => 2540, 8 => 2540 / 72.0, 9 => 2540 / 1440.0, 10 => 2540 / 96.0, _ => 1,
            };
            return new Map(x, y, sx == 0 ? 1 : sx, sy == 0 ? 1 : sy, size, size, unit == 13);
        }

        /// <summary>A rectangle's sides; null for an empty one.</summary>
        public (double Left, double Top, double Right, double Bottom)? Box()
        {
            var (left, top, right, bottom) = (Int32(), Int32(), Int32(), Int32());
            return right == -32767 || bottom == -32767 ? null : (left, top, right + 1.0, bottom + 1.0);
        }

        public uint Color() => UInt32();

        /// <summary>A color of the older kind: a number of the usual sixteen, or three parts of 16 bits.</summary>
        public uint OldColor()
        {
            var name = UInt16();
            if ((name & 0x8000) != 0)
                return (uint)(UInt16() >> 8) << 16 | (uint)(UInt16() >> 8) << 8 | (uint)(UInt16() >> 8);
            uint[] usual = [0x000000, 0x000080, 0x008000, 0x008080, 0x800000, 0x800080, 0x808000, 0x808080, 0xC0C0C0, 0x0000FF, 0x00FF00, 0x00FFFF, 0xFF0000, 0xFF00FF, 0xFFFF00, 0xFFFFFF];
            return name < usual.Length ? usual[name] : 0;
        }

        /// <summary>A text with its length before it, in the letters of its time, or in two bytes each where the font was for all of them.</summary>
        public string Letters(bool wide = false)
        {
            if (wide)
                return Encoding.Unicode.GetString(Take((int)Math.Min(UInt32(), 1 << 24) * 2));
            var data = Bytes(UInt16());
            try
            {
                return new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(data);
            }
            catch (DecoderFallbackException)
            {
                return Encoding.Latin1.GetString(data);
            }
        }

        public string Unicode() => Encoding.Unicode.GetString(Take(UInt16() * 2));

        /// <summary>Points, some of which bend the line between their neighbors (flags of 2).</summary>
        public Figure Points() => new() { Points = [.. Enumerable.Range(0, UInt16()).Select(_ => Point())] };

        public Figure Bent()
        {
            var figure = Points();
            if (Byte() != 0)
                figure.Flags = Bytes(figure.Points.Count);
            return figure;
        }

        public List<Figure> Several()
        {
            var result = new List<Figure>();
            for (var count = UInt16(); count > 0; count--)
                result.Add(Points());
            return result;
        }

        public Line Line()
        {
            var (version, end) = Block();
            var line = new Line { Style = UInt16(), Width = Int32() };
            if (version >= 2)
                (line.Dashes, line.DashLength, line.Dots, line.DotLength, line.Distance) = (UInt16(), Int32(), UInt16(), Int32(), Int32());
            if (version >= 3)
                line.Join = UInt16();
            if (version >= 4)
                line.Cap = UInt16();
            At = end;
            return line;
        }

        public Shade Shade()
        {
            var (_, end) = Block();
            var shade = new Shade { Style = UInt16(), Start = OldColor(), End = OldColor(), Angle = UInt16(), Border = UInt16(), X = UInt16(), Y = UInt16() };
            var (first, last) = (UInt16(), UInt16());
            shade.Start = Blend(shade.Start, 0, 1 - Math.Min(first, (ushort)100) / 100.0);
            shade.End = Blend(shade.End, 0, 1 - Math.Min(last, (ushort)100) / 100.0);
            At = end;
            return shade;
        }

        /// <summary>A region as its bands of rectangles, or as figures; null for one that holds everything.</summary>
        public List<Figure>? Region()
        {
            var (version, end) = Block();
            UInt16();
            var kind = UInt16();
            var result = new List<Figure>();
            if (kind == 0)
            {
                At = end;
                return null;
            }
            if (kind > 1)
            {
                var (top, bottom) = (0, 0);
                for (var entry = UInt16(); entry != 2; entry = UInt16())
                {
                    var (a, b) = (Int32(), Int32());
                    if (entry == 0)
                        (top, bottom) = (a, b);
                    else
                        result.Add(Rectangle(a, top, b + 1.0, bottom + 1.0));
                }
                if (version >= 2 && At < end && Byte() != 0)
                {
                    // Outlines, in a block of their own that ends with the region, or just so.
                    result.Clear();
                    var start = At;
                    if (Block() is var (_, inner) && inner <= end && inner >= end - 2 && inner > start + 6)
                    {
                        for (var count = UInt16(); count > 0; count--)
                            result.Add(Bent());
                    }
                    else
                    {
                        At = start;
                        result.AddRange(Several());
                    }
                }
            }
            At = end;
            return result;
        }

        /// <summary>A bitmap file within the metafile, its data often packed; as a plain device-independent bitmap.</summary>
        public Picture? Bitmap()
        {
            if (UInt16() != 0x4D42)
                throw new InvalidDataException("The metafile holds a bitmap of a kind it does not have.");
            At += 8;
            var offset = UInt32();
            var start = At;
            var size = Int32();
            if (size is < 12 or > 1024)
                throw new InvalidDataException("The metafile holds a bitmap without a head.");
            At = start;
            var head = Bytes(size);
            int Field(int at) => size >= at + 4 ? BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(at)) : 0;
            var core = size == 12;
            var (width, height) = core ? (BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(4)), BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(6))) : (Field(4), Field(8));
            var bits = BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(core ? 10 : 14));
            var compression = core ? 0 : Field(16);
            var colors = core ? 0 : Field(32);
            if (width <= 0 || height == 0 || width > 30000 || Math.Abs((long)height) > 30000)
                throw new InvalidDataException("The metafile holds a bitmap without a size.");
            byte[] rest;
            if (compression == 0x01004453)
            {
                // Packed, with the kind the data has once it is unpacked.
                var (coded, plain) = (Int32(), Int32());
                compression = Int32();
                if (plain is < 0 or > 1 << 29)
                    throw new InvalidDataException("The metafile holds a bitmap beyond reason.");
                using var unpacking = new ZLibStream(new MemoryStream(Bytes(coded)), CompressionMode.Decompress);
                rest = new byte[plain];
                unpacking.ReadAtLeast(rest, rest.Length, throwOnEndOfStream: false);
                if (!core)
                    BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(16), compression);
            }
            else
            {
                var palette = bits <= 8 ? (colors > 0 ? Math.Min(colors, 256) : 1 << bits) * (core ? 3 : 4) : compression == 3 && size == 40 ? 12 : 0;
                var data = compression is 1 or 2 && Field(20) > 0 ? Field(20) : (int)(((long)width * bits + 31) / 32 * 4 * Math.Abs((long)height));
                rest = Bytes(palette + data);
                _ = offset;
            }
            return new Picture([.. head, .. rest], width, Math.Abs(height));
        }

        /// <summary>A bitmap with what it leaves open.</summary>
        public Picture? Masked()
        {
            var picture = Bitmap();
            var start = At;
            if (At <= bytes.Length - 9 && UInt32() == 0x25091962 && UInt32() == 0xACB20201)
            {
                switch (Byte())
                {
                    case 2:
                        if (picture != null)
                            picture.Mask = Bitmap();
                        break;
                    case 1:
                        OldColor();
                        break;
                }
            }
            else
                At = start;
            return picture;
        }

        public Letter Font()
        {
            var (_, end) = Block();
            var letter = new Letter { Family = Letters() };
            Letters();
            (letter.Width, letter.Height) = (Int32(), Int32());
            letter.Wide = UInt16() == 0xFFFF;
            At += 4;
            letter.Weight = UInt16() switch { 0 => 400, var w => Math.Min(w * 100 - (w > 5 ? 100 : w > 3 ? 100 : 0), 900) };
            letter.Underline = UInt16() is > 0 and < 32767;
            letter.Struck = UInt16() is > 0 and < 32767;
            letter.Italic = UInt16() is 1 or 2;
            At += 4;
            letter.Turn = Int16();
            At = end;
            return letter;
        }
    }

    /// <summary>One closed or open line of points.</summary>
    sealed class Figure
    {
        public required List<(double X, double Y)> Points { get; init; }
        public byte[]? Flags { get; set; }
    }

    static Figure Rectangle(double left, double top, double right, double bottom) => new() { Points = [(left, top), (right, top), (right, bottom), (left, bottom)] };

    sealed class Line
    {
        public int Style { get; init; } = 1;
        public int Width { get; init; }
        public int Dashes { get; set; }
        public int DashLength { get; set; }
        public int Dots { get; set; }
        public int DotLength { get; set; }
        public int Distance { get; set; }
        public int Join { get; set; } = 1;
        public int Cap { get; set; }
    }

    sealed class Shade
    {
        public int Style { get; init; }
        public uint Start { get; set; }
        public uint End { get; set; }
        public int Angle { get; init; }
        public int Border { get; init; }
        public int X { get; init; }
        public int Y { get; init; }
    }

    sealed class Letter
    {
        public string Family { get; init; } = "Arial";
        public double Width { get; set; }
        public double Height { get; set; }
        public int Weight { get; set; } = 400;
        public bool Italic { get; set; }
        public bool Underline { get; set; }
        public bool Struck { get; set; }
        public int Turn { get; set; }

        /// <summary>Whether the font is for all letters there are, so that its texts are written in two bytes each.</summary>
        public bool Wide { get; set; }
    }

    sealed class Picture(byte[] dib, int width, int height)
    {
        public byte[] Dib => dib;
        public int Width => width;
        public int Height => height;
        public Picture? Mask { get; set; }
    }

    /// <summary>A color between two: the share of the second.</summary>
    static uint Blend(uint color, uint other, double share)
    {
        uint Part(int shift) => (uint)Math.Round((color >> shift & 255) * (1 - share) + (other >> shift & 255) * share) << shift;
        return Part(16) | Part(8) | Part(0);
    }

    /// <summary>Plays the commands into an enhanced metafile.</summary>
    sealed class Player(Map map, Emf output)
    {
        sealed record State
        {
            public Map Map { get; init; }
            public uint? Line { get; init; } = 0;
            public uint? Fill { get; init; } = 0xFFFFFF;
            public uint Text { get; init; }
            public Letter Letter { get; init; } = new();
            public int Align { get; init; } = 1;
        }

        public Emf Output => output;

        State now = new() { Map = map };
        readonly Stack<State> kept = new();

        /// <summary>Whether what follows is the plain drawing of a gradient that was given as such before it.</summary>
        bool stepped;

        (double X, double Y) At((double X, double Y) point) => now.Map.Apply(point.X, point.Y);
        double Long(double length) => Math.Abs(length * now.Map.ScaleX * now.Map.UnitX);

        public void Play(Reader reader, uint count)
        {
            for (var i = 0u; i < count && !reader.Ended; i++)
            {
                var type = reader.UInt16();
                var (version, end) = reader.Block();
                try
                {
                    One(type, version, end, reader);
                }
                catch (InvalidDataException) when (end < int.MaxValue)
                {
                    // One command that cannot be read is left out: the next begins where this one ends.
                }
                reader.At = end;
            }
        }

        void One(int type, int version, int end, Reader reader)
        {
            switch (type)
            {
                case 100:
                    var dot = reader.Point();
                    output.Shape([Mapped(Rectangle(dot.X, dot.Y, dot.X + 1, dot.Y + 1))], closed: true, reader.Color(), null, 0);
                    break;
                case 102:
                    var (from, to) = (reader.Point(), reader.Point());
                    Draw([new Figure { Points = [from, to] }], closed: false, version >= 2 ? reader.Line() : null);
                    break;
                case 103:
                    if (reader.Box() is var (l, t, r, b))
                        Draw([Rectangle(l, t, r - 1, b - 1)], closed: true, null);
                    break;
                case 104:
                    if (reader.Box() is { } rounded)
                        Draw([Round(rounded, reader.UInt32(), reader.UInt32())], closed: true, null);
                    break;
                case 105:
                    if (reader.Box() is { } oval)
                        Draw([Round(oval, (oval.Right - oval.Left) / 2, (oval.Bottom - oval.Top) / 2)], closed: true, null);
                    break;
                case 106 or 107 or 108:
                    if (reader.Box() is { } whole)
                        Draw([Piece(whole, reader.Point(), reader.Point(), type)], closed: type != 106, null);
                    break;
                case 109:
                    var line = reader.Points();
                    var info = version >= 2 ? reader.Line() : null;
                    if (version >= 3 && reader.At < end && reader.Byte() != 0)
                    {
                        reader.Block();
                        line = reader.Bent();
                    }
                    Draw([line], closed: false, info);
                    break;
                case 110:
                    var polygon = reader.Points();
                    if (version >= 2 && reader.At < end && reader.Byte() != 0)
                    {
                        reader.Block();
                        polygon = reader.Bent();
                    }
                    Draw([polygon], closed: true, null);
                    break;
                case 111:
                    Draw(Complex(version, end, reader), closed: true, null);
                    break;
                case 112:
                    var place = reader.Point();
                    var said = reader.Letters(now.Letter.Wide);
                    var (first, length) = (reader.UInt16(), reader.UInt16());
                    Write(place, Part(version >= 2 && reader.At < end ? reader.Unicode() : said, first, length), null);
                    break;
                case 113:
                    place = reader.Point();
                    said = reader.Letters(now.Letter.Wide);
                    (first, length) = (reader.UInt16(), reader.UInt16());
                    var steps = new int[Math.Clamp(reader.Int32(), 0, 65536)];
                    for (var i = 0; i < steps.Length; i++)
                        steps[i] = reader.Int32();
                    Write(place, Part(version >= 2 && reader.At < end ? reader.Unicode() : said, first, length), steps);
                    break;
                case 114:
                    place = reader.Point();
                    said = reader.Letters(now.Letter.Wide);
                    var wide = reader.UInt32();
                    (first, length) = (reader.UInt16(), reader.UInt16());
                    var stretched = Part(version >= 2 && reader.At < end ? reader.Unicode() : said, first, length);
                    Write(place, stretched, [.. Enumerable.Range(1, stretched.Length).Select(i => (int)(wide * i / stretched.Length))]);
                    break;
                case 115:
                    if (reader.Box() is { } room)
                    {
                        said = reader.Letters(now.Letter.Wide);
                        reader.UInt16();
                        now = now with { Align = 0 };
                        Write((room.Left, room.Top), version >= 2 && reader.At < end ? reader.Unicode() : said, null);
                    }
                    break;
                case 116 or 119:
                    var picture = type == 116 ? reader.Bitmap() : reader.Masked();
                    place = reader.Point();
                    if (picture != null)
                        Show(picture, place, (picture.Width * 2540 / 96.0 / now.Map.UnitX / now.Map.ScaleX, picture.Height * 2540 / 96.0 / now.Map.UnitY / now.Map.ScaleY));
                    break;
                case 117 or 120:
                    picture = type == 117 ? reader.Bitmap() : reader.Masked();
                    if (picture != null)
                        Show(picture, reader.Point(), reader.Point());
                    break;
                case 118 or 121:
                    picture = type == 118 ? reader.Bitmap() : reader.Masked();
                    if (picture != null)
                        Show(picture, reader.Point(), reader.Point(), reader.Point(), reader.Point());
                    break;
                case 125:
                    if (reader.Box() is { } shaded)
                        Shaded([Rectangle(shaded.Left, shaded.Top, shaded.Right, shaded.Bottom)], reader.Shade());
                    break;
                case 126:
                    Hatched(reader.Several(), reader);
                    break;
                case 128:
                    var region = reader.Region();
                    output.Unclip();
                    if (reader.At < end && reader.Byte() != 0 && region != null)
                        output.Clip([.. region.Select(Mapped)]);
                    break;
                case 129:
                    if (reader.Box() is var (x1, y1, x2, y2))
                        output.Clip([Mapped(Rectangle(x1, y1, x2, y2))]);
                    break;
                case 130:
                    if (reader.Region() is { } more)
                        output.Clip([.. more.Select(Mapped)]);
                    break;
                case 132:
                    var color = reader.Color() & 0xFFFFFF;
                    now = now with { Line = reader.Byte() != 0 ? color : null };
                    break;
                case 133:
                    color = reader.Color() & 0xFFFFFF;
                    now = now with { Fill = reader.Byte() != 0 ? color : null };
                    break;
                case 134:
                    now = now with { Text = reader.Color() & 0xFFFFFF };
                    break;
                case 136:
                    now = now with { Align = reader.UInt16() };
                    break;
                case 137:
                    var next = reader.Map();
                    var last = now.Map;
                    // Units within the ones before: moved and scaled first by the new ones.
                    now = now with
                    {
                        Map = next.Relative ? last with { OriginX = next.OriginX + last.OriginX / next.ScaleX, OriginY = next.OriginY + last.OriginY / next.ScaleY, ScaleX = last.ScaleX * next.ScaleX, ScaleY = last.ScaleY * next.ScaleY } : next,
                    };
                    break;
                case 138:
                    now = now with { Letter = reader.Font() };
                    break;
                case 139:
                    kept.Push(now);
                    output.Save();
                    break;
                case 140:
                    if (kept.Count > 0)
                    {
                        now = kept.Pop();
                        output.Restore();
                    }
                    break;
                case 142:
                    var seen = reader.Several();
                    var through = Math.Min((int)reader.UInt16(), 100) / 100.0;
                    if (through < 1)
                        output.Shape([.. seen.Select(Mapped)], closed: true, now.Fill is { } filled ? Blend(filled, 0xFFFFFF, through) : null, now.Line is { } edge ? (Blend(edge, 0xFFFFFF, through), null) : null, 0);
                    break;
                case 146:
                    // A line under a text that was written without one.
                    place = reader.Point();
                    var under = reader.UInt32();
                    var (struck, lined) = (reader.UInt32(), reader.UInt32());
                    var height = now.Letter.Height;
                    foreach (var (on, off) in new[] { (lined is > 0 and < 32767, 0.12), (struck is > 0 and < 32767, -0.26) })
                    {
                        if (on)
                            output.Shape([Mapped(new Figure { Points = [(place.X, place.Y + off * height), (place.X + under, place.Y + off * height)] })], closed: false, null, (now.Text, new Line { Width = (int)(height * 0.06) }), Long(height * 0.06));
                    }
                    break;
                case 147:
                    // A picture of its own that is seen through by a gradient of greys: drawn whole where it is seen by more than half.
                    Within(reader, null);
                    break;
                case 143:
                    // PostScript with the picture that stands for it.
                    Postscript(reader);
                    break;
                case 148:
                    var figures = Complex(version, end, reader, plain: true);
                    if (!stepped)
                        Shaded(figures, reader.Shade());
                    break;
                case 512:
                    var remark = reader.Letters();
                    stepped = remark == "XGRAD_SEQ_BEGIN" || stepped && remark != "XGRAD_SEQ_END";
                    break;
            }
        }

        static string Part(string text, int first, int length) => first >= text.Length ? "" : length >= text.Length - first ? text[first..] : text.Substring(first, length);

        static List<Figure> Complex(int version, int end, Reader reader, bool plain = false)
        {
            if (plain)
            {
                // Kept as a block of its own, with the points that bend lines.
                var start = reader.At;
                var (inner, stop) = reader.Block();
                if (inner is 1 or 2 && stop > reader.At && stop < end)
                {
                    var several = new List<Figure>();
                    for (var count = reader.UInt16(); count > 0; count--)
                        several.Add(reader.Bent());
                    reader.At = stop;
                    return several;
                }
                reader.At = start;
                return reader.Several();
            }
            var figures = reader.Several();
            if (version >= 2 && reader.At < end)
            {
                for (var count = reader.UInt16(); count > 0; count--)
                {
                    var index = reader.UInt16();
                    reader.Block();
                    var bent = reader.Bent();
                    if (index < figures.Count)
                        figures[index] = bent;
                }
            }
            return figures;
        }

        /// <summary>A metafile within this one, drawn into a box.</summary>
        void Within(Reader reader, (double X, double Y)? size)
        {
            if (!reader.Bytes(6).AsSpan().SequenceEqual("VCLMTF"u8))
                throw new InvalidDataException("The metafile holds another that is none.");
            var (inner, width, height, count) = Head(reader);
            // Its commands come before the place it is drawn at: they are read twice.
            var start = reader.At;
            Skip(reader, count);
            var (x, y) = size is { } known ? known : reader.Point();
            var (w, h) = reader.Point();
            var end = reader.At;
            var (left, top) = At((x, y));
            var (right, bottom) = At((x + w, y + h));
            if (width > 0 && height > 0)
            {
                var (sx, sy) = ((right - left) / (width * inner.ScaleX * inner.UnitX), (bottom - top) / (height * inner.ScaleY * inner.UnitY));
                var (before, depth) = (now, kept.Count);
                output.Save();
                // The picture's own origin is taken to its corner.
                var (ox, oy) = (inner.ScaleX * inner.UnitX * sx, inner.ScaleY * inner.UnitY * sy);
                now = new State { Map = new Map(left / ox, top / oy, inner.ScaleX, inner.ScaleY, inner.UnitX * sx, inner.UnitY * sy, false) };
                reader.At = start;
                Play(reader, count);
                while (kept.Count > depth)
                {
                    kept.Pop();
                    output.Restore();
                }
                output.Restore();
                now = before;
            }
            reader.At = end;
        }

        static void Skip(Reader reader, uint count)
        {
            for (var i = 0u; i < count && !reader.Ended; i++)
            {
                reader.UInt16();
                var (_, end) = reader.Block();
                reader.At = end;
            }
        }

        void Postscript(Reader reader)
        {
            // The PostScript itself: its block, then its data.
            var (_, end) = reader.Block();
            reader.UInt16();
            var size = reader.UInt32();
            reader.At = end;
            reader.Bytes((int)Math.Min(size, int.MaxValue));
            var corner = reader.Point();
            var extent = reader.Point();
            var start = reader.At;
            if (!reader.Bytes(6).AsSpan().SequenceEqual("VCLMTF"u8))
                return;
            reader.At = start;
            var (left, top) = At(corner);
            var (right, bottom) = At((corner.X + extent.X, corner.Y + extent.Y));
            reader.At += 6;
            var (inner, width, height, count) = Head(reader);
            if (width <= 0 || height <= 0)
                return;
            var before = now;
            var (sx, sy) = ((right - left) / (width * inner.ScaleX * inner.UnitX), (bottom - top) / (height * inner.ScaleY * inner.UnitY));
            output.Save();
            now = new State { Map = new Map(left / (inner.ScaleX * inner.UnitX * sx), top / (inner.ScaleY * inner.UnitY * sy), inner.ScaleX, inner.ScaleY, inner.UnitX * sx, inner.UnitY * sy, false) };
            Play(reader, count);
            output.Restore();
            now = before;
        }

        Figure Mapped(Figure figure) => new() { Points = [.. figure.Points.Select(At)], Flags = figure.Flags };

        void Draw(List<Figure> figures, bool closed, Line? line)
        {
            var width = line is { Width: > 0 } ? Long(line.Width) : 0;
            var stroke = now.Line is { } color && line?.Style != 0 ? (color, line) : ((uint, Line?)?)null;
            var fill = closed ? now.Fill : null;
            if (fill == null && stroke == null)
                return;
            output.Shape([.. figures.Where(f => f.Points.Count > 0).Select(Mapped)], closed, fill, stroke, width, now.Map.ScaleX * now.Map.UnitX);
        }

        void Write((double X, double Y) place, string text, int[]? steps)
        {
            if (text.Length == 0)
                return;
            var letter = now.Letter;
            var height = letter.Height * Math.Abs(now.Map.ScaleY * now.Map.UnitY);
            if (height <= 0)
                height = 353;
            int[]? advances = null;
            if (steps is { Length: > 0 })
            {
                advances = new int[text.Length];
                var before = 0.0;
                for (var i = 0; i < text.Length; i++)
                {
                    var at = i < steps.Length ? Long(steps[i]) * Emf.Fine : before;
                    advances[i] = (int)Math.Max(0, Math.Round(at - before));
                    before = Math.Max(before, at);
                }
            }
            output.Text(At(place), text, advances, letter, height, Long(letter.Width), now.Text, now.Align);
        }

        void Show(Picture picture, (double X, double Y) place, (double X, double Y) size, (double X, double Y)? source = null, (double X, double Y)? part = null)
        {
            var (from, to) = (At(place), At((place.X + size.X, place.Y + size.Y)));
            output.Image(picture, from, to, source ?? (0, 0), part ?? (picture.Width, picture.Height));
        }

        /// <summary>Figures filled with the lines of a hatch: thin lines so far apart, turned.</summary>
        void Hatched(List<Figure> figures, Reader reader)
        {
            var (_, end) = reader.Block();
            var (style, color, distance, angle) = (reader.UInt16(), reader.OldColor(), reader.Int32(), reader.UInt16());
            reader.At = end;
            var mapped = figures.Select(Mapped).ToList();
            if (mapped.Count == 0 || distance <= 0 || Long(distance) < 1)
                return;
            var (left, top, right, bottom) = Bounds(mapped);
            var (cx, cy, reach, step) = ((left + right) / 2, (top + bottom) / 2, Math.Sqrt((right - left) * (right - left) + (bottom - top) * (bottom - top)) / 2, Long(distance));
            if (reach / step > 5000)
                return;
            output.Save();
            output.Clip(mapped);
            foreach (var turn in style switch { 1 => new[] { 0.0, 90 }, 2 => [0, 90, 45], _ => [0.0] })
            {
                var radians = (angle / 10.0 + turn) * Math.PI / 180;
                var (dx, dy) = (Math.Cos(radians), -Math.Sin(radians));
                for (var off = -Math.Floor(reach / step) * step; off <= reach; off += step)
                    output.Shape([new Figure { Points = [(cx - dx * reach - dy * off, cy - dy * reach + dx * off), (cx + dx * reach - dy * off, cy + dy * reach + dx * off)] }], closed: false, null, (color, null), 0);
            }
            output.Restore();
        }

        /// <summary>Figures filled with a gradient: in steps from the outside in.</summary>
        void Shaded(List<Figure> figures, Shade shade)
        {
            var mapped = figures.Select(Mapped).ToList();
            if (mapped.All(f => f.Points.Count == 0))
                return;
            var (left, top, right, bottom) = Bounds(mapped);
            var (width, height) = (right - left, bottom - top);
            if (width <= 0 || height <= 0)
                return;
            const int Steps = 48;
            output.Save();
            output.Clip(mapped);
            output.Shape([Rectangle(left, top, right, bottom)], closed: true, shade.Start, null, 0);
            var radians = shade.Angle / 10.0 * Math.PI / 180;
            var (cos, sin) = (Math.Cos(radians), Math.Sin(radians));
            var border = Math.Min(shade.Border, 100) / 100.0;
            if (shade.Style is 0 or 1)
            {
                // Bands across the turned box: from the start's color above to the end's below; or from both edges to the middle.
                var (cx, cy) = (left + width / 2, top + height / 2);
                var (across, down) = (Math.Abs(width * cos) + Math.Abs(height * sin), Math.Abs(width * sin) + Math.Abs(height * cos));
                (double, double) Turned(double x, double y) => (cx + x * cos + y * sin, cy - x * sin + y * cos);
                for (var i = 0; i < Steps; i++)
                {
                    var share = border + (1 - border) * i / Steps;
                    var (from, to) = shade.Style == 0 ? (-down / 2 + down * share, down / 2) : (-down / 2 * (1 - share), down / 2 * (1 - share));
                    output.Shape([new Figure { Points = [Turned(-across / 2, from), Turned(across / 2, from), Turned(across / 2, to), Turned(-across / 2, to)] }], closed: true, Blend(shade.Start, shade.End, i / (Steps - 1.0)), null, 0);
                }
            }
            else
            {
                var (cx, cy) = (left + width * Math.Min(shade.X, 100) / 100, top + height * Math.Min(shade.Y, 100) / 100);
                var diagonal = Math.Sqrt(width * width + height * height);
                var (rx, ry) = shade.Style switch { 2 => (diagonal / 2, diagonal / 2), 3 => (width * 0.7072, height * 0.7072), 4 => (Math.Max(width, height) / 2, Math.Max(width, height) / 2), _ => (width / 2, height / 2) };
                for (var i = 0; i < Steps; i++)
                {
                    var share = (1 - border) * (1 - (double)i / Steps);
                    var (w, h) = (rx * share, ry * share);
                    var figure = shade.Style is 2 or 3 ? Round((cx - w, cy - h, cx + w, cy + h), w, h) : Rectangle(cx - w, cy - h, cx + w, cy + h);
                    output.Shape([new Figure { Points = [.. figure.Points.Select(p => (cx + (p.X - cx) * cos + (p.Y - cy) * sin, cy - (p.X - cx) * sin + (p.Y - cy) * cos))], Flags = figure.Flags }],
                        closed: true, Blend(shade.Start, shade.End, i / (Steps - 1.0)), null, 0);
                }
            }
            output.Restore();
        }

        static (double Left, double Top, double Right, double Bottom) Bounds(List<Figure> figures)
        {
            var points = figures.SelectMany(f => f.Points).ToList();
            return points.Count == 0 ? default : (points.Min(p => p.X), points.Min(p => p.Y), points.Max(p => p.X), points.Max(p => p.Y));
        }

        /// <summary>A rectangle with round corners, or an ellipse where they meet.</summary>
        static Figure Round((double Left, double Top, double Right, double Bottom) box, double rx, double ry)
        {
            var (l, t, r, b) = box;
            (rx, ry) = (Math.Min(rx, (r - l) / 2), Math.Min(ry, (b - t) / 2));
            if (rx <= 0 || ry <= 0)
                return Rectangle(l, t, r, b);
            const double Bow = 0.5522847498;
            var (kx, ky) = (rx * (1 - Bow), ry * (1 - Bow));
            return new Figure
            {
                Points = [(l + rx, t), (r - rx, t), (r - kx, t), (r, t + ky), (r, t + ry), (r, b - ry), (r, b - ky), (r - kx, b), (r - rx, b), (l + rx, b), (l + kx, b), (l, b - ky), (l, b - ry), (l, t + ry), (l, t + ky), (l + kx, t), (l + rx, t)],
                Flags = [0, 0, 2, 2, 0, 0, 2, 2, 0, 0, 2, 2, 0, 0, 2, 2, 0],
            };
        }

        /// <summary>The piece of an ellipse from one direction to another, against the clock.</summary>
        static Figure Piece((double Left, double Top, double Right, double Bottom) box, (double X, double Y) from, (double X, double Y) to, int type)
        {
            var (cx, cy, rx, ry) = ((box.Left + box.Right) / 2, (box.Top + box.Bottom) / 2, (box.Right - box.Left) / 2, (box.Bottom - box.Top) / 2);
            double Angle((double X, double Y) p) => Math.Atan2(-(p.Y - cy) / Math.Max(ry, 1e-9), (p.X - cx) / Math.Max(rx, 1e-9));
            var start = Angle(from);
            var sweep = Angle(to) - start;
            if (sweep <= 0)
                sweep += 2 * Math.PI;
            var count = Math.Max(2, (int)Math.Ceiling(sweep / (Math.PI / 36)));
            var points = Enumerable.Range(0, count + 1).Select(i => start + sweep * i / count).Select(a => (cx + rx * Math.Cos(a), cy - ry * Math.Sin(a))).ToList();
            if (type == 107)
                points.Add((cx, cy));
            return new Figure { Points = points };
        }
    }

    /// <summary>The records of an enhanced metafile in hundredths of a millimeter, kept to a tenth of one.</summary>
    sealed class Emf
    {
        /// <summary>The units to a hundredth of a millimeter.</summary>
        public const int Fine = 10;

        readonly MemoryStream bytes = new();
        readonly BinaryWriter output;
        readonly Dictionary<string, int> objects = new(StringComparer.Ordinal);
        int records = 1;

        public Emf()
        {
            output = new BinaryWriter(bytes, Encoding.Unicode);
            output.Write(new byte[108]);
            Record(17, 8);        // SETMAPMODE: units of its own
            Record(10, 0, 0);     // SETWINDOWORGEX
            extents = (int)bytes.Length;
            Record(9, 1, 1);      // SETWINDOWEXTEX, known at the end
            Record(12, 0, 0);     // SETVIEWPORTORGEX
            Record(11, 1, 1);     // SETVIEWPORTEXTEX
            Record(18, 1);        // SETBKMODE: nothing behind letters
            Record(19, 1);        // SETPOLYFILLMODE: by turns
            Record(58, 0x41200000);   // SETMITERLIMIT
        }

        readonly int extents;

        void Record(int type, params ReadOnlySpan<int> values)
        {
            output.Write(type);
            output.Write(8 + 4 * values.Length);
            foreach (var value in values)
                output.Write(value);
            records++;
        }

        static int Unit(double value) => (int)Math.Clamp(Math.Round(value * Fine), -(1 << 27), 1 << 27);

        static int Color(uint rgb) => (int)((rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF);

        int Object(string what, Action<int> make)
        {
            if (!objects.TryGetValue(what, out var number))
            {
                objects[what] = number = objects.Count + 1;
                make(number);
            }
            return number;
        }

        public void Save() => Record(33);
        public void Restore() => Record(34, -1);

        int clipped;

        /// <summary>Lets everything be drawn again.</summary>
        public void Unclip()
        {
            // EXTSELECTCLIPRGN with no region, which a copy takes away.
            if (clipped > 0)
                Record(75, 0, 5);
        }

        public void Clip(List<Figure> figures)
        {
            clipped++;
            if (figures.Count == 0)
            {
                Record(30, 0, 0, 0, 0);
                return;
            }
            Path(figures, closed: true);
            Record(67, 1);        // SELECTCLIPPATH: what both hold
        }

        void Path(List<Figure> figures, bool closed)
        {
            Record(59);           // BEGINPATH
            foreach (var figure in figures)
            {
                var points = figure.Points;
                if (points.Count == 0)
                    continue;
                Record(27, Unit(points[0].X), Unit(points[0].Y));
                for (var i = 1; i < points.Count;)
                {
                    bool Bends(int at) => figure.Flags is { } flags && at < flags.Length && flags[at] == 2;
                    if (Bends(i) && i + 1 < points.Count)
                    {
                        var last = i + 2 < points.Count ? points[i + 2] : points[0];
                        Record(5, 0, 0, -1, -1, 3, Unit(points[i].X), Unit(points[i].Y), Unit(points[i + 1].X), Unit(points[i + 1].Y), Unit(last.X), Unit(last.Y));
                        i += 3;
                    }
                    else
                    {
                        Record(54, Unit(points[i].X), Unit(points[i].Y));
                        i++;
                    }
                }
                if (closed)
                    Record(61);
            }
            Record(60);           // ENDPATH
        }

        /// <summary>Figures filled and drawn around.</summary>
        /// <param name="width">The line's width in hundredths of a millimeter, 0 for the thinnest.</param>
        public void Shape(List<Figure> figures, bool closed, uint? fill, (uint Color, Line? Line)? stroke, double width, double scale = 1)
        {
            if (figures.Count == 0 || fill == null && stroke == null)
                return;
            Record(37, fill is { } filled ? Object($"brush {filled}", n => Record(39, n, 0, Color(filled), 0)) : unchecked((int)0x80000005));
            if (stroke is var (color, line))
            {
                var dashes = line is { Style: 2 } ? Dashes(line, scale) : [];
                var wide = Math.Max(1, Unit(width));
                var style = 0x10000 | (line?.Cap switch { 1 => 0, 2 => 0x100, _ => 0x200 }) | (line?.Join switch { 2 => 0x2000, 3 => 0x1000, 4 => 0, _ => width > 0 ? 0 : 0x2000 }) | (dashes.Length > 0 ? 7 : 0);
                Record(37, Object($"pen {color} {style} {wide} {string.Join(' ', dashes)}", n => Record(95, [n, 0, 0, 0, 0, style, wide, 0, Color(color), 0, dashes.Length, .. dashes.Length > 0 ? dashes : [0]])));
            }
            else
                Record(37, unchecked((int)0x80000008));
            Path(figures, closed);
            Record(fill == null ? 64 : stroke == null ? 62 : 63, 0, 0, -1, -1);
        }

        static int[] Dashes(Line line, double scale)
        {
            var result = new List<int>();
            void Add(int count, int length)
            {
                for (var i = 0; i < Math.Min(count, 8); i++)
                {
                    result.Add(Math.Max(1, Unit(length * scale)));
                    result.Add(Math.Max(1, Unit(line.Distance * scale)));
                }
            }
            Add(line.Dashes, line.DashLength);
            Add(line.Dots, line.DotLength);
            return [.. result];
        }

        public void Text((double X, double Y) place, string text, int[]? advances, Letter letter, double height, double width, uint color, int align)
        {
            var (high, wide) = (-Math.Max(1, Unit(height)), Unit(width));
            var name = letter.Family.Split(';')[0].Trim();
            if (name.Length == 0)
                name = "Arial";
            Record(37, Object($"font {high} {wide} {letter.Turn} {letter.Weight} {letter.Italic} {letter.Underline} {letter.Struck} {name}", n =>
            {
                // EXTCREATEFONTINDIRECTW with a LOGFONTW.
                Span<byte> face = stackalloc byte[64];
                Encoding.Unicode.GetBytes(name.AsSpan(0, Math.Min(name.Length, 31)), face);
                output.Write(82);
                output.Write(8 + 4 + 92);
                output.Write(n);
                foreach (var value in (int[])[high, wide, letter.Turn, letter.Turn, letter.Weight])
                    output.Write(value);
                output.Write((byte)(letter.Italic ? 1 : 0));
                output.Write((byte)(letter.Underline ? 1 : 0));
                output.Write((byte)(letter.Struck ? 1 : 0));
                output.Write((byte)1);
                output.Write(0);
                output.Write(face);
                records++;
            }));
            Record(24, Color(color));
            Record(22, align switch { 0 => 0, 2 => 8, _ => 24 });   // SETTEXTALIGN: the top, the bottom or the line of the letters
            var letters = Encoding.Unicode.GetBytes(text);
            var padded = (letters.Length + 3) / 4 * 4;
            var spaced = advances is { Length: > 0 };
            output.Write(84);     // EXTTEXTOUTW
            output.Write(76 + padded + (spaced ? 4 * text.Length : 0));
            foreach (var value in (int[])[0, 0, -1, -1, 2, 0x3F800000, 0x3F800000, Unit(place.X), Unit(place.Y), text.Length, 76, 0, 0, 0, -1, -1, spaced ? 76 + padded : 0])
                output.Write(value);
            output.Write(letters);
            output.Write(new byte[padded - letters.Length]);
            if (spaced)
            {
                foreach (var advance in advances!)
                    output.Write(advance);
            }
            records++;
        }

        public void Image(Picture picture, (double X, double Y) from, (double X, double Y) to, (double X, double Y) source, (double X, double Y) part)
        {
            var (head, data) = Parted(picture.Dib);
            if (head.Length == 0)
                return;
            if (picture.Mask is { } mask && Masked(picture, mask, from, to, source, part))
                return;
            int Up(int length) => (length + 3) / 4 * 4;
            var length = 80 + Up(head.Length) + Up(data.Length);
            output.Write(81);     // STRETCHDIBITS
            output.Write(length);
            var top = picture.Height - source.Y - part.Y;   // counted from below
            foreach (var value in (int[])[0, 0, -1, -1, Unit(from.X), Unit(from.Y), (int)source.X, (int)Math.Max(0, top), (int)part.X, (int)part.Y, 80, head.Length, 80 + Up(head.Length), data.Length, 0, 0x00CC0020, Unit(to.X) - Unit(from.X), Unit(to.Y) - Unit(from.Y)])
                output.Write(value);
            output.Write(head);
            output.Write(new byte[Up(head.Length) - head.Length]);
            output.Write(data);
            output.Write(new byte[Up(data.Length) - data.Length]);
            records++;
        }

        /// <summary>A bitmap's head with its colors, and its data.</summary>
        static (byte[] Head, byte[] Data) Parted(byte[] dib)
        {
            var size = BinaryPrimitives.ReadInt32LittleEndian(dib);
            if (size < 40)
                return ([], []);
            var bits = BinaryPrimitives.ReadUInt16LittleEndian(dib.AsSpan(14));
            var (compression, colors) = (BinaryPrimitives.ReadInt32LittleEndian(dib.AsSpan(16)), BinaryPrimitives.ReadInt32LittleEndian(dib.AsSpan(32)));
            var palette = bits <= 8 ? (colors > 0 ? Math.Min(colors, 256) : 1 << bits) * 4 : compression == 3 && size == 40 ? 12 : 0;
            var head = Math.Min(dib.Length, size + palette);
            return (dib[..head], dib[head..]);
        }

        /// <summary>
        /// Draws a bitmap that its mask leaves open in places; false where one of the two is of a kind that is not read.
        /// </summary>
        bool Masked(Picture picture, Picture mask, (double X, double Y) from, (double X, double Y) to, (double X, double Y) source, (double X, double Y) part)
        {
            var (width, height) = (picture.Width, picture.Height);
            if (Pixels(picture) is not { } colors || Pixels(mask) is not { } open || width != mask.Width || height != mask.Height)
                return false;
            var top = height - source.Y - part.Y;   // counted from below
            output.Write(114);    // ALPHABLEND
            output.Write(108 + 40 + width * height * 4);
            foreach (var value in (int[])[0, 0, -1, -1, Unit(from.X), Unit(from.Y), Unit(to.X) - Unit(from.X), Unit(to.Y) - Unit(from.Y), 0x01FF0000, (int)source.X, (int)Math.Max(0, top)])
                output.Write(value);
            foreach (var value in (float[])[1, 0, 0, 1, 0, 0])
                output.Write(value);
            foreach (var value in (int[])[0xFFFFFF, 0, 108, 40, 148, width * height * 4, (int)part.X, (int)part.Y, 40, width, height, 32 << 16 | 1, 0, width * height * 4, 0, 0, 0, 0])
                output.Write(value);
            for (var y = height - 1; y >= 0; y--)
            {
                for (var x = 0; x < width; x++)
                {
                    var at = (y * width + x) * 4;
                    // The colors as much as the pixel covers.
                    var cover = 255 - open[at];
                    foreach (var side in (int[])[2, 1, 0])
                        output.Write((byte)((colors[at + side] * cover + 127) / 255));
                    output.Write((byte)cover);
                }
            }
            records++;
            return true;
        }

        /// <summary>A bitmap's pixels from its upper left corner on: red, green, blue and alpha of each.</summary>
        public static byte[]? Pixels(Picture picture)
        {
            var (head, data) = Parted(picture.Dib);
            return Dib.Decode(head, data) is { } drawn && drawn.Width == picture.Width && drawn.Height == picture.Height ? drawn.Rgba : null;
        }

        /// <summary>The metafile of a size in hundredths of a millimeter.</summary>
        public byte[] Finished(double width, double height)
        {
            Record(14, 0, 16, 20);   // EOF
            output.Flush();
            var size = (int)bytes.Length;
            // A device of 96 pixels to the inch.
            static int Pixels(double hundredths) => Math.Max(1, (int)Math.Round(hundredths * 96 / 2540));
            var (wide, high) = (Pixels(width), Pixels(height));
            bytes.Position = extents + 8;
            output.Write(Unit(width));
            output.Write(Unit(height));
            output.Flush();
            bytes.Position = extents + 16 + 16 + 8;
            output.Write(wide);
            output.Write(high);
            output.Flush();
            bytes.Position = 0;
            foreach (var value in (int[])[1, 108, 0, 0, wide - 1, high - 1, 0, 0, (int)Math.Round(width), (int)Math.Round(height), 0x464D4520, 0x10000, size, records, objects.Count + 1, 0, 0, 0, 1920, 960, 508, 254, 0, 0, 0, 508000, 254000])
                output.Write(value);
            output.Flush();
            return bytes.ToArray();
        }
    }
}

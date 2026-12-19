using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>
/// Compact Font Format 1.0 (Adobe TN 5176). PDF chooses glyphs by name or CID, so no Unicode cmap is needed.
/// The CharStrings, private dictionaries and subroutines stay in their original form for HarfBuzz to draw.
/// </summary>
sealed partial class PdfCff
{
    readonly Dictionary<string, uint> glyphs = [];
    readonly Dictionary<int, uint> cids = [];
    readonly int count, em;
    public readonly string[] EncodingNames = Enumerable.Repeat(".notdef", 256).ToArray();
    public readonly bool IsCid;

    public uint Glyph(string name) => glyphs.GetValueOrDefault(name);
    public uint Cid(int cid) => IsCid ? cids.GetValueOrDefault(cid) : (uint)cid < count ? (uint)cid : 0;

    // An OpenType font may contain name-keyed or CID-keyed CFF outlines too.
    public static PdfCff? OpenType(byte[] source, out byte[] prepared)
    {
        prepared = source;
        ReadOnlySpan<byte> font = source;
        if (!font.StartsWith("OTTO"u8)) return null;
        int n = BinaryPrimitives.ReadUInt16BigEndian(font[4..]);
        bool head = false, hhea = false, hmtx = false, maxp = false;
        ReadOnlySpan<byte> program = default;
        for (int i = 0; i < n; i++)
        {
            var record = font.Slice(12 + i * 16, 16);
            if (record.StartsWith("CFF "u8))
                program = font.Slice(BinaryPrimitives.ReadInt32BigEndian(record[8..]),
                    BinaryPrimitives.ReadInt32BigEndian(record[12..]));
            head |= record.StartsWith("head"u8);
            hhea |= record.StartsWith("hhea"u8);
            hmtx |= record.StartsWith("hmtx"u8);
            maxp |= record.StartsWith("maxp"u8);
        }
        if (program.IsEmpty) return null;
        var decoder = new PdfCff(program);
        // Table 124 permits a compact OpenType subset retaining CFF and
        // cmap without all the tables needed by a general system font.
        if (!head || !hhea || !hmtx || !maxp) prepared = decoder.AsOpenType(program.ToArray());
        return decoder;
    }

    ref struct Reader(ReadOnlySpan<byte> data, int position)
    {
        readonly ReadOnlySpan<byte> bytes = data;
        public int Position = position;
        public byte Byte() => bytes[Position++];
        public int U16() => Byte() * 256 + Byte();

        public int[] Index()
        {
            int n = U16();
            if (n == 0) return [];
            int size = Byte();
            if (size is < 1 or > 4) throw new InvalidDataException("CFF INDEX offset size.");
            int start = Position + (n + 1) * size - 1;
            var offsets = new int[n + 1];
            for (int i = 0; i <= n; i++)
            {
                int offset = 0;
                for (int j = 0; j < size; j++) offset = checked(offset * 256 + Byte());
                if (offset > bytes.Length - start || (i == 0 ? offset != 1 : start + offset < offsets[i - 1]))
                    throw new InvalidDataException("CFF INDEX bounds.");
                offsets[i] = start + offset;
            }
            Position = offsets[n];
            return offsets;
        }

        public double Number(int op)
        {
            if (op == 28) return (short)U16();
            if (op == 29) return U16() << 16 | U16();
            if (op is >= 32 and <= 246) return op - 139;
            if (op is >= 247 and <= 250) return (op - 247) * 256 + Byte() + 108;
            if (op is >= 251 and <= 254) return -(op - 251) * 256 - Byte() - 108;
            if (op != 30) throw new InvalidDataException("CFF number.");
            var text = new StringBuilder();
            while (text.Length < 64)
            {
                byte b = Byte();
                for (int shift = 4; shift >= 0; shift -= 4)
                {
                    int digit = b >> shift & 15;
                    if (digit == 15)
                        return double.TryParse(text.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out double result)
                            && double.IsFinite(result) ? result : throw new InvalidDataException("CFF real.");
                    if (digit == 12) text.Append("E-");
                    else text.Append("0123456789.E??-"[digit]);
                }
            }
            throw new InvalidDataException("CFF real length.");
        }
    }

    // CFF DICT offsets are relative to the beginning of the program,
    // except for Subrs, which is relative to its Private DICT.
    sealed class Fields
    {
        public int Charset, Encoding, CharStrings, Private = -1, Size, FdSelect, FdArray, Subrs = -1;
        public int Registry = -1, Ordering, Supplement;
        public double Default, Nominal, Scale = 1;
    }

    static Fields Dictionary(ReadOnlySpan<byte> data, int start, int end)
    {
        var reader = new Reader(data[..end], start);
        var result = new Fields();
        Span<double> args = stackalloc double[48];
        int top = 0;
        static int Offset(double value) => value is >= 0 and <= int.MaxValue && value == (int)value
            ? (int)value : throw new InvalidDataException("CFF DICT index.");
        while (reader.Position < end)
        {
            int op = reader.Byte();
            if (op >= 28) { args[top++] = reader.Number(op); continue; }
            if (op == 12) op = 1200 + reader.Byte();
            switch (op)
            {
                case 15 when top == 1: result.Charset = Offset(args[0]); break;
                case 16 when top == 1: result.Encoding = Offset(args[0]); break;
                case 17 when top == 1: result.CharStrings = Offset(args[0]); break;
                case 18 when top == 2:
                    result.Size = Offset(args[0]);
                    result.Private = Offset(args[1]);
                    break;
                case 19 when top == 1: result.Subrs = Offset(args[0]); break;
                case 20 when top == 1: result.Default = args[0]; break;
                case 21 when top == 1: result.Nominal = args[0]; break;
                case 1206 when top == 1 && args[0] == 2: break;
                case 1207 when top == 6: result.Scale = args[0]; break;
                case 1230 when top == 3:
                    result.Registry = Offset(args[0]);
                    result.Ordering = Offset(args[1]);
                    result.Supplement = Offset(args[2]);
                    break;
                case 1236 when top == 1: result.FdArray = Offset(args[0]); break;
                case 1237 when top == 1: result.FdSelect = Offset(args[0]); break;
                case 15 or 16 or 17 or 18 or 19 or 20 or 21 or 1206 or 1207 or 1230 or 1236 or 1237:
                    throw new InvalidDataException("CFF DICT operands.");
            }
            top = 0;
        }
        if (top != 0) throw new InvalidDataException("Unterminated CFF DICT item.");
        return result;
    }

    readonly record struct PrivateData(double Default, double Nominal, int[] Subrs, double Scale);

    static PrivateData Private(ReadOnlySpan<byte> data, Fields source, double scale, ref int indexWork)
    {
        if (source.Private < 0) throw new InvalidDataException("CFF missing Private DICT.");
        Fields values = Dictionary(data, source.Private, checked(source.Private + source.Size));
        int[] subrs = [];
        if (values.Subrs != -1)
        {
            if (values.Subrs < source.Size) throw new InvalidDataException("CFF local subroutine offset.");
            var reader = new Reader(data, checked(source.Private + values.Subrs));
            subrs = reader.Index();
            if ((indexWork -= subrs.Length) < 0) throw new InvalidDataException("CFF subroutine index limit.");
        }
        return new(values.Default,values.Nominal,subrs,scale);
    }

    static byte[] Select(ReadOnlySpan<byte> data, int position, int count, int size)
    {
        var reader = new Reader(data, position);
        var selected = new byte[count];
        int format = reader.Byte();
        if (format == 0) data.Slice(reader.Position, count).CopyTo(selected);
        else if (format == 3)
        {
            int n = reader.U16(), start = reader.U16();
            if (n == 0 || start != 0) throw new InvalidDataException("CFF FDSelect starting index.");
            for (int i = 0; i < n; i++)
            {
                byte fd = reader.Byte();
                int last = reader.U16();
                if (last <= start || last > count) throw new InvalidDataException("CFF FDSelect range.");
                Array.Fill(selected,fd,start,last-start);
                start = last;
            }
            if (start != count) throw new InvalidDataException("CFF FDSelect sentinel.");
        }
        else throw new InvalidDataException("CFF FDSelect format.");
        if (selected.Any(fd => fd >= size)) throw new InvalidDataException("CFF FDArray index.");
        return selected;
    }

    public int GlyphCount => count;
    public IEnumerable<string> Names => glyphs.Keys;
    public int UnitsPerEm => em;
    public string? Registry { get; }
    public string? Ordering { get; }
    public int Supplement { get; }
    public int BadGlyph { get; } = -1;
    public double[] Advances { get; }
    public IEnumerable<KeyValuePair<int,uint>> Cids => cids;

    public PdfCff(ReadOnlySpan<byte> data, CancellationToken token = default)
    {
        if (data.Length < 4 || data[0] != 1 || data[1] != 0 || data[2] < 4 || data[3] is < 1 or > 4)
            throw new InvalidDataException("CFF header.");
        var reader = new Reader(data, data[2]);
        int[] faceNames = reader.Index(), dictionaries = reader.Index(), strings = reader.Index(), global = reader.Index();
        if (faceNames.Length != 2 || dictionaries.Length != 2 || faceNames[1] == faceNames[0])
            throw new InvalidDataException("Expected a single embedded CFF font.");
        Fields top = Dictionary(data,dictionaries[0],dictionaries[1]);
        int charset = top.Charset, encoding = top.Encoding;
        double units = Math.Round(1 / top.Scale);
        em = units is >= 16 and <= 16384 ? (int)units : 1000;
        if (top.CharStrings <= 0) throw new InvalidDataException("CFF CharStrings.");
        reader.Position = top.CharStrings;
        int[] entries = reader.Index();
        count = entries.Length - 1;
        if (count < 1) throw new InvalidDataException("Empty CFF font.");
        IsCid = top.Registry >= 0;
        int indexWork = 2_000_000;
        byte[]? selected = null;
        PrivateData[] locals;
        if (IsCid)
        {
            Registry = Name(data,strings,top.Registry);
            Ordering = Name(data,strings,top.Ordering);
            Supplement = top.Supplement;
            if (top.FdArray == 0 || top.FdSelect == 0 || charset < 3 || encoding != 0)
                throw new InvalidDataException("CFF CIDFont dictionary.");
            reader.Position = top.FdArray;
            int[] fds = reader.Index();
            if (fds.Length is < 2 or > 257) throw new InvalidDataException("CFF FDArray size.");
            selected = Select(data,top.FdSelect,count,fds.Length-1);
            locals = new PrivateData[fds.Length-1];
            for (int i = 0; i < locals.Length; i++)
            {
                Fields fd = Dictionary(data,fds[i],fds[i+1]);
                locals[i] = Private(data,fd,fd.Scale,ref indexWork);
            }
        }
        else locals = [Private(data,top,1,ref indexWork)];

        Advances = new double[count];
        int budget = 32_000_000;
        for (int i = 0; i < count; i++)
        {
            if ((i & 255) == 0) token.ThrowIfCancellationRequested();
            PrivateData fd = locals[selected?[i] ?? 0];
            try
            {
                Advances[i] = TypeTwo.Measure(data,entries[i],entries[i+1],global,fd,IsCid,ref budget);
            }
            catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException or
                                       InvalidDataException && budget >= 0)
            {
                // A faulty glyph must not prevent use of the remaining
                // outlines. Retain the first bad index for validation.
                if (BadGlyph < 0) BadGlyph = i;
                Advances[i] = double.NaN;
            }
        }

        int[] identifiers = new int[count];
        if (charset is 0 or 1 or 2)
        {
            for (int i = 1; i < count; i++) identifiers[i] = charset switch
            {
                1 => PdfFontTables.ExpertCharset[i],
                2 => PdfFontTables.ExpertSubsetCharset[i],
                _ => i
            };
        }
        else
        {
            reader.Position = charset;
            int format = reader.Byte();
            for (int i = 1; i < count;)
            {
                int first = reader.U16();
                int left = format switch { 0 => 0, 1 => reader.Byte(), 2 => reader.U16(), _ => throw new InvalidDataException("CFF charset.") };
                if (first + left > 65535 || i + left >= count) throw new InvalidDataException("CFF charset range.");
                for (int j = 0; j <= left; j++) identifiers[i++] = first + j;
            }
        }
        if (IsCid)
        {
            for (uint i = 1; i < count; i++)
                if (identifiers[i] == 0 || !cids.TryAdd(identifiers[i], i))
                    throw new InvalidDataException("CFF duplicate CID.");
            return;
        }
        var names = new string[count];
        for (uint i = 0; i < count; i++)
        {
            string name = Name(data, strings, identifiers[i]);
            names[i] = name;
            if (name.Length == 0 || !glyphs.TryAdd(name, i)) throw new InvalidDataException("CFF duplicate or empty glyph name.");
        }
        if (encoding is 0 or 1)
        {
            EncodingNames = encoding == 0 ? PdfFontTables.Standard : PdfFontTables.Expert;
            return;
        }
        reader.Position = encoding;
        int type = reader.Byte(), n = reader.Byte(), gid = 1;
        void Assign(int code,string name)
        {
            if (code > 255 || EncodingNames[code] != ".notdef" || !glyphs.ContainsKey(name))
                throw new InvalidDataException("CFF encoding assignment.");
            EncodingNames[code] = name;
        }
        for (int i = 0; i < n; i++)
        {
            int code = reader.Byte();
            int left = (type & 127) switch { 0 => 0, 1 => reader.Byte(), _ => throw new InvalidDataException("CFF encoding.") };
            for (int j = 0; j <= left; j++) Assign(code + j,names[gid++]);
        }
        if ((type & 128) != 0)
            for (int i = reader.Byte(); i > 0; i--) Assign(reader.Byte(),Name(data, strings, reader.U16()));
    }

    static string Name(ReadOnlySpan<byte> bytes, int[] offsets, int sid)
    {
        if (sid < PdfFontTables.StandardStrings.Length) return PdfFontTables.StandardStrings[sid];
        int index = sid - PdfFontTables.StandardStrings.Length;
        int start = offsets[index], size = offsets[index + 1] - start;
        if (size > 255) throw new InvalidDataException("CFF glyph name.");
        return Encoding.Latin1.GetString(bytes.Slice(start, size));
    }

    /// <summary>Use the parsed advances as a fallback for missing PDF metrics.</summary>
    public byte[] AsOpenType(byte[] program)
    {
        int hmtx = 184, maxp = hmtx + count * 4, cff = maxp + 8;
        var font = new byte[checked((cff + program.Length + 3) & ~3)];
        void U16(int position, int value) => BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(position), (ushort)value);
        void I32(int position, int value) => BinaryPrimitives.WriteInt32BigEndian(font.AsSpan(position), value);
        void Table(int index, string tag, int start, int length)
        {
            int position = 12 + index * 16;
            Encoding.ASCII.GetBytes(tag, font.AsSpan(position));
            I32(position + 8, start);
            I32(position + 12, length);
        }
        "OTTO"u8.CopyTo(font);
        U16(4, 5); U16(6, 64); U16(8, 2); U16(10, 16);
        Table(0, "CFF ", cff, program.Length);
        Table(1, "head", 92, 54);
        Table(2, "hhea", 148, 36);
        Table(3, "hmtx", hmtx, count * 4);
        Table(4, "maxp", maxp, 6);
        I32(92, 0x10000); I32(104, 0x5F0F3CF5); U16(110, em);
        I32(148, 0x10000); U16(152, em * 4 / 5); U16(154, -em / 5); U16(182, count);
        for (int i = 0; i < count; i++)
            U16(hmtx+4*i, double.IsFinite(Advances[i]) ? (int)Math.Clamp(Math.Round(Advances[i]),0,65535) : em);
        I32(maxp, 0x5000); U16(maxp + 4, count);
        program.CopyTo(font, cff);
        return font;
    }
}

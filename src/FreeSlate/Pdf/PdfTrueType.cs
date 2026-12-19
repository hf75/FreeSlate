using System.Buffers.Binary;
using System.Text;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>Optional sfnt information for PDF font encodings not covered by a direct Unicode lookup.</summary>
static class PdfTrueType
{
    static int U16(ReadOnlySpan<byte> table, int offset) => BinaryPrimitives.ReadUInt16BigEndian(table[offset..]);
    static int I32(ReadOnlySpan<byte> table, int offset) => BinaryPrimitives.ReadInt32BigEndian(table[offset..]);

    // Macintosh glyph order (Apple TrueType Reference Manual, 'post' format 1).
    // Most indices follow MacRoman, with a handful of holes in PDF's version
    // of that encoding. Slot 189 retains currency, not the later Roman Euro.
    static readonly string[] extraNames = """
        Lslash lslash Scaron scaron Zcaron zcaron brokenbar Eth eth Yacute yacute Thorn thorn minus multiply
        onesuperior twosuperior threesuperior onehalf onequarter threequarters franc Gbreve gbreve Idotaccent
        Scedilla scedilla Cacute cacute Ccaron ccaron dcroat
        """.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

    static string StandardName(int i) => i switch
    {
        0 => ".notdef", 1 => ".null", 2 => "nonmarkingreturn",
        <= 97 => PdfFontTables.MacRoman[i + 29],
        143 => "notequal", 146 => "infinity", 148 => "lessequal", 149 => "greaterequal",
        152 => "partialdiff", 153 => "summation", 154 => "product", 155 => "pi",
        156 => "integral", 159 => "Omega", 165 => "radical", 167 => "approxequal", 168 => "Delta",
        172 => "nonbreakingspace", 185 => "lozenge", 210 => "apple",
        <= 225 => PdfFontTables.MacRoman[i + 30],
        _ => extraNames[i - 226]
    };

    // ISO 32000-1, 9.6.6.4. A missing cmap entry may still have a glyph
    // identified by its standard Macintosh index or a font-specific name.
    public static Dictionary<string, uint> PostNames(FontData face)
    {
        Dictionary<string, uint> glyphs = [];
        try
        {
            if (face.Table("post") is not { Length: >= 32 } post ||
                face.Table("maxp") is not { Length: >= 6 } maxp) return glyphs;
            int version = I32(post, 0), limit = U16(maxp, 4);
            if (version == 0x10000 && limit == 258)
                for (uint gid = 0; gid < 258; gid++) glyphs.TryAdd(StandardName((int)gid), gid);
            if (version is not (0x20000 or 0x25000) || post.Length < 34) return glyphs;
            int count = U16(post, 32);
            if (count > limit) return glyphs;
            if (version == 0x25000)
            {
                if (34 + count > post.Length) return glyphs;
                for (int glyph = 0; glyph < count; glyph++)
                {
                    int slot = glyph + unchecked((sbyte)post[34 + glyph]);
                    if ((uint)slot < 258) glyphs.TryAdd(StandardName(slot), (uint)glyph);
                }
                return glyphs;
            }
            int position = 34 + count * 2;
            if (position > post.Length) return glyphs;
            var custom = new List<string>();
            while (position < post.Length && custom.Count < count)
            {
                int length = post[position++];
                if (length > post.Length - position) break;
                custom.Add(Encoding.Latin1.GetString(post, position, length));
                position += length;
            }
            for (int glyph = 0; glyph < count; glyph++)
            {
                int index = U16(post, 34 + glyph * 2);
                if (index < 258) glyphs.TryAdd(StandardName(index), (uint)glyph);
                else if (index - 258 < custom.Count) glyphs.TryAdd(custom[index - 258], (uint)glyph);
            }
        }
        catch (ArgumentException) { /* optional table truncated */ }
        return glyphs;
    }

    // ISO 32000-1, 9.6.6.4 and Table 115. A Unicode charmap selected by the
    // shaping engine can coexist with a different Microsoft Symbol mapping.
    public static uint[]? ByteGlyphs(FontData face, bool direct, Func<int, string> nameOf)
    {
        try
        {
            if (face.Table("cmap") is not { Length: >= 4 } table) return null;
            int count = U16(table, 2), symbol = 0, roman = 0, unicode = 0;
            for (int i = 0; i < count; i++)
            {
                int entry = 4 + i * 8;
                int platform = U16(table, entry), encoding = U16(table, entry + 2);
                int offset = I32(table, entry + 4);
                if (offset <= 0 || offset > table.Length - 2) continue;
                if (platform == 3 && encoding == 0) symbol = offset;
                if (platform == 1 && encoding == 0) roman = offset;
                if (platform == 3 && encoding == 1) unicode = offset;
            }
            if (!direct && unicode != 0)
            {
                // A shaping engine may prefer (3,10) or (0,4). The named
                // simple-font algorithm specifically looks up (3,1) first.
                var needed = new Dictionary<int, uint>();
                int[] scalars = new int[256];
                for (int i = 0; i < scalars.Length; i++)
                {
                    var value = PdfFontTables.Unicode(nameOf(i));
                    scalars[i] = value.Length == 1 ? value[0] : -1;
                    if (scalars[i] >= 0) needed.TryAdd(scalars[i], 0);
                }
                ReadMappings(table.AsSpan(unicode), (code, glyph) =>
                {
                    if (needed.ContainsKey(code)) needed[code] = (uint)glyph;
                });
                return scalars.Select(code => needed.GetValueOrDefault(code)).ToArray();
            }
            // The font can have only Unicode subtables. Prefer a direct BMP
            // mapping to an unrelated, incomplete full-Unicode subtable.
            int selected = direct && symbol != 0 ? symbol : direct && roman == 0 ? unicode : roman;
            if (selected == 0) return null;
            var glyphs = new uint[256];
            ReadMappings(table.AsSpan(selected), (code, glyph) =>
            {
                if (selected == symbol && code is >= 0xf000 and <= 0xf2ff) code &= 255;
                if ((uint)code <= 255) glyphs[code] = (uint)glyph;
            });
            if (direct) return glyphs;
            var mapped = new uint[256];
            for (int code = 0; code < mapped.Length; code++)
            {
                int index = nameOf(code) switch
                {
                    "notequal" => 173, "infinity" => 176, "lessequal" => 178, "greaterequal" => 179,
                    "partialdiff" => 182, "summation" => 183, "product" => 184, "pi" => 185,
                    "integral" => 186, "Omega" => 189, "radical" => 195, "approxequal" => 197,
                    "Delta" => 198, "lozenge" => 215, "Euro" => 219, "apple" => 240,
                    "currency" or ".notdef" => -1,
                    var name => Array.IndexOf(PdfFontTables.Encoding("MacRomanEncoding"), name)
                };
                if (index >= 0) mapped[code] = glyphs[index];
            }
            return mapped;
        }
        catch (ArgumentException) { return null; }
    }

    // Some Identity-H/V PDFs have neither ToUnicode nor a registered character collection.
    // Invert the Unicode subtables only for extraction. PDF still supplies the glyph and width.
    public static Dictionary<uint, int> ReverseMap(FontData face)
    {
        Dictionary<uint, int> codes = [];
        try
        {
            if (face.Table("cmap") is not { Length: >= 4 } table) return codes;
            int count = U16(table, 2);
            Span<int> offsets = stackalloc int[14];
            offsets.Clear();
            for (int i = 0; i < count; i++)
            {
                int entry = 4 + i * 8;
                int platform = U16(table, entry), encoding = U16(table, entry + 2);
                if (platform != 0 && !(platform == 3 && encoding is 1 or 10)) continue;
                int offset = I32(table, entry + 4);
                if (offset <= 0 || offset > table.Length - 2) continue;
                int format = U16(table, offset);
                if (format < offsets.Length) offsets[format] = offset;
            }
            foreach (int format in new[] { 12, 10, 8, 4, 6, 2, 0, 13 })
                if (offsets[format] != 0)
                    ReadMappings(table.AsSpan(offsets[format]), (scalar, glyph) =>
                    {
                        if (glyph is > 0 and <= 65535 && scalar >= 32 && Rune.IsValid(scalar) && scalar is not (>= 127 and < 160))
                            codes.TryAdd((uint)glyph, scalar);
                    });
        }
        catch (ArgumentException) { /* optional table truncated */ }
        return codes;
    }

    internal static void ReadMappings(ReadOnlySpan<byte> table, Action<int, int> add)
    {
        int format = U16(table, 0);
        int length = format < 8 ? U16(table, 2) : I32(table, 4);
        table = table[..length];
        switch (format)
        {
            case 0:
                if (table.Length < 262) return;
                for (int i = 0; i < 256; i++) add(i, table[6 + i]);
                break;
            case 2: HighBytes(table,add); break;
            case 4: Segments(table, add); break;
            case 8: MixedWords(table,add); break;
            case 6: case 10:
                int start = format == 6 ? U16(table, 6) : I32(table, 12);
                int count = format == 6 ? U16(table, 8) : I32(table, 16);
                if (start < 0 || count < 0 || count > 0x110000 - start) return;
                for (int i = 0; i < count; i++) add(start + i, U16(table, (format == 6 ? 10 : 20) + i * 2));
                break;
            case 12: case 13: Groups(table, add, format == 13); break;
        }
    }

    // OpenType cmap formats 2 and 8 use different tests for lead units.
    // In format 2, key zero selects the single-byte subheader and the
    // complete byte, not the next byte, is the index into that subarray.
    static void HighBytes(ReadOnlySpan<byte> table, Action<int,int> add)
    {
        const int start = 6+256*2;
        if (table.Length < start+8) return;
        int maximum = 0;
        for (int i = 0; i < 256; i++)
        {
            int offset = U16(table,6+2*i);
            if ((offset&7) != 0 || offset > table.Length-start-8) return;
            maximum = Math.Max(maximum,offset);
        }
        for (int high = 0; high < 256; high++)
        {
            int key = U16(table,6+2*high), record = start+key;
            int first = U16(table,record), count = U16(table,record+2);
            int delta = U16(table,record+4), index = record+6+U16(table,record+6);
            if (count == 0) continue;
            if (first+count > 256 || index < start+maximum+8 || index > table.Length-2*count) return;
            int lo = key == 0 ? high : first, end = key == 0 ? high+1 : first+count;
            for (int low = lo; low < end; low++)
            {
                if (low < first || low >= first+count) continue;
                int glyph = U16(table,index+2*(low-first));
                if (glyph != 0) add(key == 0 ? high : (high<<8)+low,(glyph+delta)&65535);
            }
        }
    }

    static void MixedWords(ReadOnlySpan<byte> table, Action<int,int> add)
    {
        const int at = 12+8192;
        if (table.Length < at+4) return;
        int count = I32(table,at);
        if (count < 0 || count > 65536 || count > (table.Length-at-4)/12) return;
        int previous = -1;
        for (int i = 0, pos = at+4; i < count; i++,pos+=12)
        {
            int start = I32(table,pos), last = I32(table,pos+4), glyph = I32(table,pos+8);
            if (start <= previous || last < start || last > 0x10ffff || glyph < 0 ||
                glyph > 65535-(last-start)) return;
            previous = last;
            for (int code = start; code <= last; code++)
            {
                int word = code > 65535 ? code>>16 : code;
                bool lead = (table[12+(word>>3)] & (128>>(word&7))) != 0;
                if (lead == (code > 65535)) add(code,glyph+code-start);
            }
        }
    }

    static void Groups(ReadOnlySpan<byte> table, Action<int, int> add, bool constant)
    {
        int count = I32(table, 12), previous = -1;
        if (count > 65536) return;
        for (int i = 0, p = 16; i < count; i++, p += 12)
        {
            int start = I32(table, p), last = I32(table, p + 4), glyph = I32(table, p + 8);
            if (start <= previous || last < start || last > 0x10ffff || glyph < 0 || glyph > 65535 - (constant ? 0 : last - start)) return;
            previous = last;
            for (int code = start; code <= last; code++) add(code, constant ? glyph : glyph + code - start);
        }
    }

    static void Segments(ReadOnlySpan<byte> table, Action<int, int> add)
    {
        int count = U16(table, 6) / 2, previous = -1;
        for (int i = 0; i < count; i++)
        {
            int last = U16(table, 14 + i * 2), start = U16(table, 16 + (count + i) * 2);
            if (start <= previous || last < start) return;
            if (start == 65535 && last == 65535) break;
            previous = last;
            int delta = U16(table, 16 + (2 * count + i) * 2);
            int range = 16 + (3 * count + i) * 2, distance = U16(table, range);
            for (int code = start; code <= last; code++)
            {
                int glyph = distance == 0 ? code : U16(table, range + distance + 2 * (code - start));
                if (distance == 0 || glyph != 0) add(code, (glyph + delta) & 65535);
            }
        }
    }
}

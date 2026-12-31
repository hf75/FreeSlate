using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>9.9. A TrueType program with only what is needed to show the letters of a document. Every glyph keeps its number and
/// its width, so nothing that refers to them changes.</summary>
static class TrueTypeCutting
{
    // OpenType 1.9, 5. They set new text, serve screens of old, or sign a font that is not the same any more.
    static readonly HashSet<string> Idle = new(StringComparer.Ordinal)
    {
        "BASE","DSIG","EBDT","EBLC","EBSC","GDEF","GPOS","GSUB","JSTF","LTSH","MATH","PCLT","VDMX","bdat","bloc","feat","hdmx","kern","kerx","mort","morx"
    };

    /// <param name="glyphs">Those that keep their outline. All of them without a list.</param>
    /// <param name="kept">The glyphs that are still there, with the parts of others.</param>
    /// <returns>None if the program is not one that this can be done to, or already is as small.</returns>
    internal static byte[]? Cut(byte[] data,IReadOnlySet<int>? glyphs,out IReadOnlySet<int>? kept)
    {
        kept = null;
        if (data.Length < 12 || PdfSfnt.I32(data,0) != 0x10000 && !data.AsSpan().StartsWith("true"u8)) return null;
        int count = PdfSfnt.U16(data,4);
        if (count == 0 || 12+16*count > data.Length) return null;
        var tables = new List<(string Tag,int Start,byte[] Data)>(count);
        for (int i = 0; i < count; i++)
        {
            var entry = data.AsSpan(12+16*i,16);
            string tag = Encoding.Latin1.GetString(entry[..4]);
            int start = PdfSfnt.I32(entry,8), length = PdfSfnt.I32(entry,12);
            if (start < 0 || length < 0 || start > data.Length-length || tables.Any(t => t.Tag == tag)) return null;
            tables.Add((tag,start,data.AsSpan(start,length).ToArray()));
        }
        byte[]? Table(string tag) => tables.FirstOrDefault(t => t.Tag == tag).Data;
        // Some fonts do not allow to be taken apart.
        if (FontGrant.Read(Table("OS/2")) is { NoSubset:true }) return null;
        // The glyphs of a variable font are changed by another table.
        if (glyphs != null && Table("gvar") == null && Outlines(Table("head"),Table("maxp"),Table("loca"),Table("glyf"),glyphs) is var (outlines,places,all))
        {
            tables = tables.Select(t => t.Tag switch { "glyf" => t with { Data = outlines }, "loca" => t with { Data = places }, _ => t }).ToList();
            kept = all;
        }
        int before = tables.Count;
        tables.RemoveAll(t => Idle.Contains(t.Tag));
        return kept == null && tables.Count == before ? null : Written(data.AsSpan(0,4),tables);
    }

    // The glyphs that are not wanted become empty, like those of a space.
    static (byte[] Outlines,byte[] Places,HashSet<int> All)? Outlines(byte[]? head,byte[]? profile,byte[]? places,byte[]? outlines,IReadOnlySet<int> glyphs)
    {
        if (head is not { Length:>=54 } || profile is not { Length:>=6 } || places == null || outlines == null) return null;
        int count = PdfSfnt.U16(profile,4);
        bool wide = PdfSfnt.U16(head,50) != 0;
        if (places.Length < (count+1)*(wide ? 4 : 2)) return null;
        var starts = new int[count+1];
        for (int i = 0; i <= count; i++)
        {
            starts[i] = wide ? PdfSfnt.I32(places,4*i) : 2*PdfSfnt.U16(places,2*i);
            if (starts[i] < 0 || starts[i] > outlines.Length || i > 0 && starts[i] < starts[i-1]) return null;
        }
        // The first one stands for letters that are missing.
        var all = new HashSet<int> { 0 };
        var open = new Stack<int>(all);
        foreach (int glyph in glyphs)
            if (glyph >= 0 && glyph < count && all.Add(glyph)) open.Push(glyph);
        while (open.TryPop(out int glyph))
            foreach (int part in Parts(outlines.AsSpan(starts[glyph]..starts[glyph+1])))
                if (part < count && all.Add(part)) open.Push(part);
        var rest = new MemoryStream();
        var now = new byte[(count+1)*(wide ? 4 : 2)];
        for (int i = 0; i <= count; i++)
        {
            if (wide) BinaryPrimitives.WriteInt32BigEndian(now.AsSpan(4*i),(int)rest.Length);
            else BinaryPrimitives.WriteUInt16BigEndian(now.AsSpan(2*i),(ushort)(rest.Length/2));
            if (i == count || !all.Contains(i)) continue;
            rest.Write(outlines,starts[i],starts[i+1]-starts[i]);
            while (rest.Length%(wide ? 4 : 2) != 0) rest.WriteByte(0);
        }
        // Glyphs that were packed closer than they are now can need more room than their places can say.
        if (!wide && rest.Length > 2*65535) return null;
        return (rest.ToArray(),now,all);
    }

    // OpenType 1.9, glyf. The glyphs that one is composed of.
    static List<int> Parts(ReadOnlySpan<byte> glyph)
    {
        var parts = new List<int>();
        if (glyph.Length < 10 || BinaryPrimitives.ReadInt16BigEndian(glyph) >= 0) return parts;
        for (int at = 10; at+4 <= glyph.Length;)
        {
            int flags = PdfSfnt.U16(glyph,at);
            parts.Add(PdfSfnt.U16(glyph,at+2));
            at += 4+((flags & 1) != 0 ? 4 : 2)+((flags & 8) != 0 ? 2 : (flags & 0x40) != 0 ? 4 : (flags & 0x80) != 0 ? 8 : 0);
            if ((flags & 0x20) == 0) break;
        }
        return parts;
    }

    /// <summary>A font file. The tables come in the order of their beginnings.</summary>
    internal static byte[] Written(ReadOnlySpan<byte> version,List<(string Tag,int Start,byte[] Data)> tables)
    {
        int count = tables.Count, power = 1, exponent = 0;
        while (2*power <= count) (power,exponent) = (2*power,exponent+1);
        int at = 12+16*count;
        var result = new byte[at+tables.Sum(t => (t.Data.Length+3)/4*4)];
        version.CopyTo(result);
        BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(4),(ushort)count);
        BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(6),(ushort)(16*power));
        BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(8),(ushort)exponent);
        BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(10),(ushort)(16*(count-power)));
        int entry = 12, head = -1;
        var places = new Dictionary<string,int>(StringComparer.Ordinal);
        foreach (var (tag,_,data) in tables.OrderBy(t => t.Start))
        {
            data.CopyTo(result,at);
            // The sum of the whole font is put into it at the end.
            if (tag == "head" && data.Length >= 12) result.AsSpan((head = at)+8,4).Clear();
            places[tag] = at;
            at += (data.Length+3)/4*4;
        }
        foreach (var (tag,_,data) in tables.OrderBy(t => t.Tag,StringComparer.Ordinal))
        {
            Encoding.Latin1.GetBytes(tag,result.AsSpan(entry));
            BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(entry+4),Sum(result.AsSpan(places[tag],(data.Length+3)/4*4)));
            BinaryPrimitives.WriteInt32BigEndian(result.AsSpan(entry+8),places[tag]);
            BinaryPrimitives.WriteInt32BigEndian(result.AsSpan(entry+12),data.Length);
            entry += 16;
        }
        if (head >= 0) BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(head+8),unchecked(0xB1B0AFBA-Sum(result)));
        return result;
    }

    static uint Sum(ReadOnlySpan<byte> data)
    {
        uint sum = 0;
        for (int i = 0; i+4 <= data.Length; i += 4) sum = unchecked(sum+BinaryPrimitives.ReadUInt32BigEndian(data[i..]));
        return sum;
    }
}

sealed partial class PdfFont
{
    internal bool Composite => composite;
    // The glyphs that any table of the program has for a code.
    Dictionary<int,List<int>>? charmaps;

    /// <summary>9.6.5.4. Which table of a program leads to the glyph for a code is something that readers do not agree on. These are
    /// all glyphs that one of them can draw.</summary>
    internal void Candidates(uint glyph,int code,string text,HashSet<int> glyphs)
    {
        glyphs.Add((int)glyph);
        if (composite || face == null) return;
        if (charmaps == null)
        {
            charmaps = [];
            try
            {
                if (face.Table("cmap") is { Length:>=4 } table)
                    for (int i = 0; i < PdfSfnt.U16(table,2); i++)
                        if (PdfSfnt.I32(table,8+8*i) is > 0 and var offset && offset <= table.Length-2)
                            PdfTrueType.ReadMappings(table.AsSpan(offset),(character,id) =>
                            {
                                if (!charmaps.TryGetValue(character,out var several)) charmaps[character] = several = [];
                                if (id != 0 && !several.Contains(id)) several.Add(id);
                            });
            }
            catch (ArgumentException) { /* What cannot be read leads nowhere. */ }
        }
        void Add(int character)
        {
            if (charmaps.TryGetValue(character,out var several)) glyphs.UnionWith(several);
        }
        foreach (int page in new[] { 0,0xf000,0xf100,0xf200 }) Add(page+code);
        postNames ??= PdfTrueType.PostNames(face);
        foreach (string name in new[] { NameOf(code),PdfFontTables.WinAnsi[code],PdfFontTables.MacRoman[code],PdfFontTables.Standard[code] })
        {
            if (name is null or "" or ".notdef") continue;
            if (PdfFontTables.Unicode(name) is { Length:>0 } scalar) Add(char.ConvertToUtf32(scalar,0));
            if (Array.IndexOf(PdfFontTables.MacRoman,name) is >= 0 and var roman) Add(roman);
            if (postNames.TryGetValue(name,out uint id)) glyphs.Add((int)id);
        }
        foreach (string other in new[] { text,toldNames?.GetValueOrDefault(code) ?? "" })
            if (other.Length != 0 && !char.IsLowSurrogate(other[0]) && (!char.IsHighSurrogate(other[0]) || other.Length > 1 && char.IsLowSurrogate(other[1]))) Add(char.ConvertToUtf32(other,0));
    }
}

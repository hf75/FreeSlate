using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>Inspect the font tables needed by ISO 32000, 9.9. The renderer
/// remains usable independently of these checks on the producer.</summary>
sealed partial class PdfSfnt
{
    readonly Dictionary<string,(int Start,int Length)> records;
    internal PdfTrueTypeName.Names? PostScriptNames { get; }
    public readonly PdfCff? Compact;
    public readonly bool HasCmap, Latin, MissingNotdef;
    public bool HasMacRoman { get; private set; }
    public readonly int Units;
    public readonly double[] Advances;
    public readonly bool[]? Empty;
    public readonly byte[]? Panose;
    internal readonly FontGrant? Grant;
    public bool InconsistentWidths { get; }

    internal static int U16(ReadOnlySpan<byte> table, int offset) =>
        BinaryPrimitives.ReadUInt16BigEndian(table[offset..]);
    internal static int I32(ReadOnlySpan<byte> table, int offset) =>
        BinaryPrimitives.ReadInt32BigEndian(table[offset..]);

    static void Check(bool ok,string reason)
    {
        if (!ok) throw new InvalidDataException(reason);
    }

    private ReadOnlySpan<byte> Read(ReadOnlySpan<byte> data,string tag,int min)
    {
        if (!records.TryGetValue(tag,out var record) || record.Length < min)
            throw new InvalidDataException($"Missing or truncated {tag} table.");
        return data.Slice(record.Start,record.Length);
    }

    internal static Dictionary<string,(int Start,int Length)> DirectoryOf(ReadOnlySpan<byte> data)
    {
        var records = new Dictionary<string,(int Start,int Length)>(StringComparer.Ordinal);
        Check(data.Length >= 12,"Truncated sfnt directory.");
        bool cff = data.StartsWith("OTTO"u8);
        Check(cff || data.StartsWith("true"u8) || I32(data,0) == 0x10000,"Unknown sfnt version.");
        int n = U16(data,4), end = 12+16*n;
        Check(n is > 0 and <= 4095 && end <= data.Length, "Invalid sfnt directory size.");
        for (int i = 12; i < end; i += 16)
        {
            string tag = Encoding.ASCII.GetString(data.Slice(i,4));
            int start = I32(data,i+8), length = I32(data,i+12);
            Check(start >= end && start%4 == 0 && length >= 0 && start <= data.Length-length &&
                  records.TryAdd(tag,(start,length)), "Repeated, misaligned or out-of-range font table.");
        }
        foreach (var record in records.Values.OrderBy(r => r.Start))
        {
            if (record.Length == 0) continue;
            Check(record.Start >= end,"Overlapping font tables.");
            end = record.Start+record.Length;
        }

        return records;
    }

    public PdfSfnt(ReadOnlySpan<byte> data, CancellationToken token)
    {
        records = DirectoryOf(data);
        bool cff = data.StartsWith("OTTO"u8);
        if (records.TryGetValue("name",out var entry))
            PostScriptNames = PdfTrueTypeName.Read(data.Slice(entry.Start,entry.Length));

        // The CIDFont Style value is sFamilyClass (2 bytes) followed
        // by the ten PANOSE bytes at OS/2 offsets 32-41 in all versions.
        if (records.TryGetValue("OS/2",out var os2) && os2.Length>=42)
        {
            Panose = data.Slice(os2.Start+30,12).ToArray();
            Grant = FontGrant.Read(data.Slice(os2.Start,os2.Length));
        }

        if (cff)
        {
            Check(!records.ContainsKey("glyf"),"Mixed glyf and compact outlines.");
            if (!records.ContainsKey("CFF ") && records.ContainsKey("CFF2"))
                throw new NotSupportedException("PDF embedded font validation requires CFF version 1.");
            Compact = new PdfCff(Read(data,"CFF ",4),token);
        }
        else Check(!records.ContainsKey("CFF ") && !records.ContainsKey("CFF2"),"Inconsistent sfnt type.");

        int count;
        if (cff && !records.ContainsKey("maxp")) count = Compact!.GlyphCount;
        else
        {
            var profile = Read(data,"maxp",cff ? 6 : 32);
            count = U16(profile,4);
            Check(count != 0 && I32(profile,0) == (cff ? 0x5000 : 0x10000),"Invalid maxp version or glyph count.");
            if (cff) Check(count == Compact!.GlyphCount,"Different maxp and CharStrings glyph counts.");
        }
        int format = 0;
        if (cff && !records.ContainsKey("head")) Units = Compact!.UnitsPerEm;
        else
        {
            var head = Read(data,"head",54);
            Units = U16(head,18);
            format = U16(head,50);
            Check(Units is >= 16 and <= 16384 && I32(head,12) == 0x5f0f3cf5 &&
                  format <= 1 && U16(head,52) == 0,"Invalid head metrics or loca format.");
        }

        HasCmap = records.ContainsKey("cmap");
        if (HasCmap) Latin = CheckMappings(Read(data,"cmap",4),count,token);
        if (!cff)
        {
            if (records.TryGetValue("post",out var post))
                MissingNotdef = ConflictingNotdef(data.Slice(post.Start,post.Length));
            var locations = Read(data,"loca",(count+1)*(format == 0 ? 2 : 4));
            var outlines = Read(data,"glyf",0);
            var hints=new HintReferences(token);
            if (records.ContainsKey("fpgm")) hints.Inspect(Read(data,"fpgm",0),true);
            if (records.ContainsKey("prep")) hints.Inspect(Read(data,"prep",0),true);
            if (records.TryGetValue("cvt ",out var cvt)) Check(cvt.Length%2==0,"Odd TrueType control value table size.");
            Empty = Glyphs(outlines,locations,count,format,token,hints);
            hints.Finish(this,cvt.Length>0);
        }
        if (cff && !records.ContainsKey("hhea") && !records.ContainsKey("hmtx"))
        {
            Advances = Compact!.Advances;
            return;
        }
        var horizontal = Read(data,"hhea",36);
        int metrics = U16(horizontal,34);
        Check(metrics > 0 && metrics <= count && U16(horizontal,32) == 0,"Invalid hhea metric count or format.");
        var hmtx = Read(data,"hmtx",(count+metrics)*2);
        Advances = new double[count];
        for (int gid = 0; gid < count; gid++)
        {
            // Trailing side bearings reuse the last full advance.
            double width = U16(hmtx,4*Math.Min(gid,metrics-1));
            Advances[gid] = width;
            if (Compact != null && Math.Abs(Compact.Advances[gid]*Units/Compact.UnitsPerEm-width) > .5)
                InconsistentWidths = true;
        }
    }

    static bool[] Glyphs(ReadOnlySpan<byte> glyf, ReadOnlySpan<byte> loca, int count,
                         int format, CancellationToken token,HintReferences hints)
    {
        var offsets = new int[count+1];
        var empty = new bool[count];
        for (int i = 0; i <= count; i++)
        {
            int p = offsets[i] = format == 0 ? 2*U16(loca,2*i) : I32(loca,4*i);
            Check(p >= 0 && p <= glyf.Length && (i == 0 ? p == 0 : p >= offsets[i-1]),
                "Invalid glyph offset in loca.");
            if (i > 0) empty[i-1] = p == offsets[i-1];
        }
        var info = new Glyph[count];
        for (int i = 0; i < count; i++)
        {
            if ((i&255) == 0) token.ThrowIfCancellationRequested();
            _ = ReadGlyph(glyf,offsets,info,i,0,hints);
        }
        return empty;
    }

    // Depth is one-based. -1 marks an active path, allowing shared
    // subcomponents to be checked once without hiding dependency cycles.
    readonly record struct Glyph(int Points,int Depth);

    static Glyph ReadGlyph(ReadOnlySpan<byte> glyf,int[] offsets,Glyph[] info,int gid,int depth,HintReferences hints)
    {
        Check(depth <= 16 && gid < info.Length && info[gid].Depth >= 0,"Cyclic, deep or missing glyph component.");
        if (info[gid].Depth > 0) return info[gid];
        var shape = glyf[offsets[gid]..offsets[gid+1]];
        if (shape.Length == 0) return info[gid] = new(0,1);
        Check(shape.Length >= 10 && (short)U16(shape,2) <= (short)U16(shape,6) &&
            (short)U16(shape,4) <= (short)U16(shape,8),"Invalid TrueType glyph header.");
        int contours = (short)U16(shape,0);
        if (contours >= 0) return info[gid] = new(Simple(shape,contours,hints),1);

        info[gid] = new(0,-1);
        int p = 10, flags, points = 0, levels = 1;
        bool instructions = false;
        do
        {
            flags = U16(shape,p);
            Glyph child = ReadGlyph(glyf,offsets,info,U16(shape,p+2),depth+1,hints);
            p += 4;
            int args = (flags&1) != 0 ? 4 : 2;
            if ((flags&2) == 0)
            {
                int a = args == 4 ? U16(shape,p) : shape[p];
                int b = args == 4 ? U16(shape,p+2) : shape[p+1];
                Check(a < points && b < child.Points,"Invalid matching points in composite glyph.");
            }
            points = checked(points+child.Points);
            levels = Math.Max(levels,child.Depth+1);
            Check(points <= 65535 && levels <= 17 && (flags&0x1800) != 0x1800,
                "Invalid composite glyph extent or offset flags.");
            int transform = (flags&0xc8) switch
            {
                0 => 0, 8 => 2, 0x40 => 4, 0x80 => 8,
                _ => throw new InvalidDataException("Conflicting composite glyph transforms.")
            };
            p += args+transform;
            instructions |= (flags&0x100) != 0;
        } while ((flags&32) != 0);
        if (instructions) p=hints.Glyph(shape,p);
        Check(p <= shape.Length,"Truncated composite glyph.");
        return info[gid] = new(points,levels);
    }

    static int Simple(ReadOnlySpan<byte> shape,int contours,HintReferences hints)
    {
        if (contours == 0 && shape.Length == 10) return 0;
        int p = 10, points = 0;
        for (int i = 0; i < contours; i++, p += 2)
        {
            int next = U16(shape,p)+1;
            Check(next > points,"Non-increasing contour endpoint.");
            points = next;
        }
        p=hints.Glyph(shape,p);
        int coordinates = 0;
        for (int i = 0; i < points;)
        {
            int flags = shape[p++];
            int n = (flags&8) != 0 ? shape[p++]+1 : 1;
            i += n;
            Check(i <= points && (flags&128) == 0,"Invalid TrueType point flags.");
            int x = (flags&2) != 0 ? 1 : (flags&16) != 0 ? 0 : 2;
            int y = (flags&4) != 0 ? 1 : (flags&32) != 0 ? 0 : 2;
            coordinates += (x+y)*n;
        }
        Check(p+coordinates <= shape.Length,"Truncated point coordinates or glyph instructions.");
        return points;
    }
}

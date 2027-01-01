using System.Buffers.Binary;
using FreeSlate.Html;
using FreeSlate.Metafiles;

namespace FreeSlate.Pdf;

/// <summary>OpenType 1.9, 5. A TrueType font made of outlines, wherever they come from: another font, a program of Type 1 or one that
/// has the wrong widths. Each glyph gets the width that the document counts with.</summary>
sealed class OutlineFont
{
    /// <summary>How many units an em has. Fonts of this kind nearly always have as many, so their points stay as they are.</summary>
    internal const int Units = 2048;
    // Half a unit, which nobody can see.
    const double Tolerance = .5;

    readonly List<(byte[] Data,int Advance,int Left,int Right)> glyphs = [];
    int left = int.MaxValue, bottom = int.MaxValue, right = int.MinValue, top = int.MinValue, mostPoints, mostContours;

    internal int Count => glyphs.Count;
    /// <summary>The box around all glyphs, in thousandths of an em.</summary>
    internal double[] Box => left > right ? [0,0,0,0] : [Thousandths(left),Thousandths(bottom),Thousandths(right),Thousandths(top)];

    static double Thousandths(int value) => Math.Round(value*1000d/Units);

    /// <summary>Add a glyph. The first one stands for letters that are missing.</summary>
    /// <param name="place">Where a point of the outline is, in units and with a positive direction upwards.</param>
    /// <param name="advance">In ems.</param>
    internal int Add(string outline,Matrix place,double advance)
    {
        var contours = new List<List<(int X,int Y,bool On)>>();
        List<(int X,int Y,bool On)>? open = null;
        (double X,double Y) at = default;
        foreach (var piece in PathData.Read(outline,place))
            switch (piece.Kind)
            {
                case 'M': contours.Add(open = [Point(at = piece.First,true)]); break;
                case 'L': open?.Add(Point(at = piece.First,true)); break;
                case 'C' when open != null: Curve(open,at,piece); at = piece.End; break;
            }
        foreach (var contour in contours)
        {
            // It is closed without coming back to its beginning.
            while (contour.Count > 1 && contour[^1] == contour[0]) contour.RemoveAt(contour.Count-1);
        }
        contours.RemoveAll(c => c.Count < 3);
        int width = Math.Clamp((int)Math.Round(advance*Units),0,65535);
        if (contours.Count == 0)
        {
            glyphs.Add(([],width,0,0));
            return glyphs.Count-1;
        }
        int x = contours.Min(c => c.Min(p => p.X)), y = contours.Min(c => c.Min(p => p.Y)), r = contours.Max(c => c.Max(p => p.X)), t = contours.Max(c => c.Max(p => p.Y));
        (left,bottom,right,top) = (Math.Min(left,x),Math.Min(bottom,y),Math.Max(right,r),Math.Max(top,t));
        int points = contours.Sum(c => c.Count);
        if (points > 65535) throw new InvalidDataException("Font outline limit.");
        (mostPoints,mostContours) = (Math.Max(mostPoints,points),Math.Max(mostContours,contours.Count));
        glyphs.Add((Glyph(contours,x,y,r,t),width,x,r));
        return glyphs.Count-1;
    }

    static (int X,int Y,bool On) Point((double X,double Y) p,bool on) =>
        ((int)Math.Round(Math.Clamp(p.X,-16000,16000)),(int)Math.Round(Math.Clamp(p.Y,-16000,16000)),on);

    // The curves of TrueType have one control point, those of other fonts two. A curve of the one kind is off one of the other by at most
    // the difference of their third derivatives times the root of three over thirty-six, and by an eighth of that for each half.
    static void Curve(List<(int X,int Y,bool On)> contour,(double X,double Y) start,PathData.Piece c)
    {
        var (a,b,end) = (c.First,c.Second,c.End);
        double off = Math.Sqrt(3)/36*Math.Sqrt(Math.Pow(end.X-3*b.X+3*a.X-start.X,2)+Math.Pow(end.Y-3*b.Y+3*a.Y-start.Y,2));
        int parts = Math.Clamp((int)Math.Ceiling(Math.Cbrt(off/Tolerance)),1,16);
        (double X,double Y) At(double t)
        {
            double s = 1-t;
            return (s*s*s*start.X+3*s*s*t*a.X+3*s*t*t*b.X+t*t*t*end.X,s*s*s*start.Y+3*s*s*t*a.Y+3*s*t*t*b.Y+t*t*t*end.Y);
        }
        (double X,double Y) Slope(double t)
        {
            double s = 1-t;
            return (3*(s*s*(a.X-start.X)+2*s*t*(b.X-a.X)+t*t*(end.X-b.X)),3*(s*s*(a.Y-start.Y)+2*s*t*(b.Y-a.Y)+t*t*(end.Y-b.Y)));
        }
        for (int i = 0; i < parts; i++)
        {
            double from = i/(double)parts, to = (i+1)/(double)parts;
            var (p,q,u,v) = (At(from),At(to),Slope(from),Slope(to));
            // The middle between where the two ends of the part point to.
            contour.Add(Point(((p.X+q.X)/2+(u.X-v.X)*(to-from)/4,(p.Y+q.Y)/2+(u.Y-v.Y)*(to-from)/4),false));
            contour.Add(Point(q,true));
        }
    }

    static byte[] Glyph(List<List<(int X,int Y,bool On)>> contours,int x,int y,int r,int t)
    {
        using var output = new MemoryStream();
        foreach (int value in new[] { contours.Count,x,y,r,t }) Short(output,value);
        int last = -1;
        foreach (var contour in contours) Short(output,last += contour.Count);
        Short(output,0);
        var (flags,across,upright) = (new List<byte>(),new MemoryStream(),new MemoryStream());
        int px = 0, py = 0;
        foreach (var (nx,ny,on) in contours.SelectMany(c => c))
        {
            int flag = (on ? 1 : 0)|Coordinate(across,nx-px,2,16)|Coordinate(upright,ny-py,4,32);
            flags.Add((byte)flag);
            (px,py) = (nx,ny);
        }
        for (int i = 0; i < flags.Count;)
        {
            int same = 1;
            while (i+same < flags.Count && same < 256 && flags[i+same] == flags[i]) same++;
            output.WriteByte((byte)(flags[i]|(same > 1 ? 8 : 0)));
            if (same > 1) output.WriteByte((byte)(same-1));
            i += same;
        }
        output.Write(across.ToArray());
        output.Write(upright.ToArray());
        while (output.Length%4 != 0) output.WriteByte(0);
        return output.ToArray();

        // A byte with its sign in the flag, two bytes, or nothing if it is the same as before.
        static int Coordinate(MemoryStream output,int way,int brief,int same)
        {
            if (way == 0) return same;
            if (Math.Abs(way) > 255)
            {
                Short(output,way);
                return 0;
            }
            output.WriteByte((byte)Math.Abs(way));
            return brief|(way > 0 ? same : 0);
        }
    }

    static void Short(Stream output,int value)
    {
        output.WriteByte((byte)(value>>8));
        output.WriteByte((byte)value);
    }

    static void Long(Stream output,uint value)
    {
        Short(output,(int)(value>>16));
        Short(output,(int)(value & 65535));
    }

    /// <summary>The font file.</summary>
    /// <param name="ascent">In ems, as the descent, which is negative.</param>
    /// <param name="maps">Which glyphs characters or codes lead to, by platform and encoding.</param>
    internal byte[] Write(double ascent,double descent,params ReadOnlySpan<(int Platform,int Encoding,IReadOnlyDictionary<int,int> Glyphs)> maps)
    {
        var (outlines,places,metrics) = (new MemoryStream(),new MemoryStream(),new MemoryStream());
        foreach (var (data,advance,side,_) in glyphs)
        {
            Long(places,(uint)outlines.Length);
            outlines.Write(data);
            Short(metrics,advance);
            Short(metrics,side);
        }
        Long(places,(uint)outlines.Length);
        if (left > right) left = bottom = right = top = 0;
        byte[] Table(Action<MemoryStream> write)
        {
            var output = new MemoryStream();
            write(output);
            return output.ToArray();
        }
        var tables = new List<(string,int,byte[])>
        {
            ("head",1,Table(o =>
            {
                foreach (uint value in new uint[] { 0x10000,0x10000,0,0x5F0F3CF5 }) Long(o,value);
                Short(o,3);
                Short(o,Units);
                for (int i = 0; i < 4; i++) Long(o,0);
                foreach (int value in new[] { left,bottom,right,top,0,8,2,1,0 }) Short(o,value);
            })),
            ("hhea",2,Table(o =>
            {
                Long(o,0x10000);
                int narrowest = glyphs.Min(g => g.Left), rest = glyphs.Min(g => g.Advance-g.Right);
                foreach (int value in new[] { (int)Math.Round(ascent*Units),(int)Math.Round(descent*Units),0,glyphs.Max(g => g.Advance),narrowest,rest,right,1,0,0,0,0,0,0,0,glyphs.Count })
                    Short(o,value);
            })),
            ("maxp",3,Table(o =>
            {
                Long(o,0x10000);
                foreach (int value in new[] { glyphs.Count,mostPoints,mostContours,0,0,1,0,0,0,0,0,0,0,0 }) Short(o,value);
            })),
            ("hmtx",4,metrics.ToArray()),
            ("loca",5,places.ToArray()),
            ("glyf",6,outlines.Length == 0 ? [0,0,0,0] : outlines.ToArray()),
            ("post",7,Table(o =>
            {
                Long(o,0x30000);
                for (int i = 0; i < 7; i++) Long(o,0);
            }))
        };
        if (maps.Length != 0) tables.Add(("cmap",8,Maps(maps)));
        return TrueTypeCutting.Written([0,1,0,0],tables);
    }

    /// <summary>OpenType 1.9, cmap. The tables that lead from characters to glyphs, all in format 4.</summary>
    internal static byte[] Maps(params ReadOnlySpan<(int Platform,int Encoding,IReadOnlyDictionary<int,int> Glyphs)> maps)
    {
        var (output,rest) = (new MemoryStream(),new MemoryStream());
        Short(output,0);
        Short(output,maps.Length);
        foreach (var (platform,encoding,glyphs) in maps)
        {
            Short(output,platform);
            Short(output,encoding);
            Long(output,(uint)(4+8*maps.Length+rest.Length));
            rest.Write(Map(glyphs));
        }
        rest.WriteTo(output);
        return output.ToArray();
    }

    static byte[] Map(IReadOnlyDictionary<int,int> glyphs)
    {
        // Neighbouring characters with neighbouring glyphs share a segment.
        var segments = new List<(int First,int Last,int Shift)>();
        foreach (var (character,glyph) in glyphs.Where(g => g.Key is >= 0 and < 65535).OrderBy(g => g.Key))
            if (segments.Count != 0 && segments[^1] is var (first,last,shift) && last+1 == character && (ushort)(character+shift) == glyph) segments[^1] = (first,character,shift);
            else segments.Add((character,character,glyph-character));
        segments.Add((65535,65535,1));
        int power = 1, exponent = 0;
        while (2*power <= segments.Count) (power,exponent) = (2*power,exponent+1);
        var output = new MemoryStream();
        foreach (int value in new[] { 4,16+8*segments.Count,0,2*segments.Count,2*power,exponent,2*(segments.Count-power) }) Short(output,value);
        foreach (var s in segments) Short(output,s.Last);
        Short(output,0);
        foreach (var s in segments) Short(output,s.First);
        foreach (var s in segments) Short(output,s.Shift);
        foreach (var _ in segments) Short(output,0);
        return output.ToArray();
    }

    /// <summary>A TrueType program with other widths, more letters or another way from codes to glyphs. Everything else stays as it is.</summary>
    /// <param name="advances">New widths by glyph, in thousandths of an em.</param>
    /// <param name="more">Glyphs to be added at the end: copies of others with widths of their own.</param>
    /// <returns>None if the program cannot be read.</returns>
    internal static byte[]? Changed(byte[] data,IReadOnlyDictionary<int,double>? advances,byte[]? maps,IReadOnlyList<(int Glyph,double Advance)>? more = null)
    {
        if (data.Length < 12) return null;
        int count = PdfSfnt.U16(data,4);
        if (count == 0 || 12+16*count > data.Length) return null;
        var tables = new List<(string Tag,int Start,byte[] Data)>(count);
        for (int i = 0; i < count; i++)
        {
            var entry = data.AsSpan(12+16*i,16);
            string tag = System.Text.Encoding.Latin1.GetString(entry[..4]);
            int start = PdfSfnt.I32(entry,8), length = PdfSfnt.I32(entry,12);
            if (start < 0 || length < 0 || start > data.Length-length || tables.Any(t => t.Tag == tag)) return null;
            // The signature of the font does not hold any more.
            if (tag != "DSIG") tables.Add((tag,start,data.AsSpan(start,length).ToArray()));
        }
        byte[]? Table(string tag) => tables.FirstOrDefault(t => t.Tag == tag).Data;
        int added = more?.Count ?? 0;
        if (advances != null || added != 0)
        {
            if (Table("head") is not { Length:>=54 } head || Table("hhea") is not { Length:>=36 } header || Table("maxp") is not { Length:>=6 } profile || Table("hmtx") is not { } metrics) return null;
            int glyphs = PdfSfnt.U16(profile,4), wide = PdfSfnt.U16(header,34), units = PdfSfnt.U16(head,18), most = 0;
            if (wide == 0 || units == 0 || metrics.Length < 4*wide || glyphs+added > 65535) return null;
            var next = new byte[4*(glyphs+added)];
            for (int i = 0; i < glyphs+added; i++)
            {
                int source = i < glyphs ? i : more![i-glyphs].Glyph;
                if (source >= glyphs) return null;
                int width = PdfSfnt.U16(metrics,4*Math.Min(source,wide-1)), at = source < wide ? 4*source+2 : 4*wide+2*(source-wide);
                double wanted = 0;
                if (i >= glyphs) wanted = more![i-glyphs].Advance;
                if (i >= glyphs || advances?.TryGetValue(i,out wanted) == true) width = Math.Clamp((int)Math.Round(wanted*units/1000),0,65535);
                BinaryPrimitives.WriteUInt16BigEndian(next.AsSpan(4*i),(ushort)width);
                if (at+2 <= metrics.Length) metrics.AsSpan(at,2).CopyTo(next.AsSpan(4*i+2));
                most = Math.Max(most,width);
            }
            BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(34),(ushort)(glyphs+added));
            BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(10),(ushort)most);
            // These tell the widths for single sizes.
            tables.RemoveAll(t => t.Tag is "hdmx" or "LTSH");
            Put("hmtx",next);
            if (added != 0)
            {
                if (Table("loca") is not { } places || Table("glyf") is not { } outlines) return null;
                bool large = PdfSfnt.U16(head,50) != 0;
                long Place(int i) => (large ? 4*i+4 : 2*i+2) > places.Length ? -1 : large ? BinaryPrimitives.ReadUInt32BigEndian(places.AsSpan(4*i)) : 2L*PdfSfnt.U16(places,2*i);
                var (moved,all) = (new MemoryStream(),new MemoryStream());
                for (int i = 0; i <= glyphs; i++) Long(moved,(uint)Math.Clamp(Place(i),0,outlines.Length));
                all.Write(outlines);
                while (all.Length%4 != 0) all.WriteByte(0);
                // The place where the last glyph ends is the one where the first new one begins.
                moved.Position = 4L*glyphs;
                foreach (var (glyph,_) in more!)
                {
                    long from = Place(glyph), to = Place(glyph+1);
                    Long(moved,(uint)all.Length);
                    if (from >= 0 && to > from && to <= outlines.Length) all.Write(outlines.AsSpan((int)from,(int)(to-from)));
                    while (all.Length%4 != 0) all.WriteByte(0);
                }
                Long(moved,(uint)all.Length);
                Put("loca",moved.ToArray());
                Put("glyf",all.ToArray());
                BinaryPrimitives.WriteUInt16BigEndian(head.AsSpan(50),1);
                BinaryPrimitives.WriteUInt16BigEndian(profile.AsSpan(4),(ushort)(glyphs+added));
                // Names and lists for all glyphs would have to be longer.
                tables.RemoveAll(t => t.Tag is "post" or "VDMX");
                var post = new byte[32];
                BinaryPrimitives.WriteUInt32BigEndian(post,0x30000);
                Put("post",post);
            }
        }
        if (maps != null) Put("cmap",maps);
        return TrueTypeCutting.Written(data.AsSpan(0,4),tables);

        void Put(string tag,byte[] content)
        {
            int at = tables.FindIndex(t => t.Tag == tag);
            if (at < 0) tables.Add((tag,int.MaxValue,content));
            else tables[at] = tables[at] with { Data = content };
        }
    }
}

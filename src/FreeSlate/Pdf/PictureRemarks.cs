using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>What cameras and programs have written into the data of a picture besides its pixels.</summary>
static class PictureRemarks
{
    /// <param name="wavelets">Whether it is JPEG 2000 and not JPEG.</param>
    /// <param name="said">Is told what each of the remarks is.</param>
    /// <returns>The data without them, which gives the same pixels. Null if there are none, or the data is not in order.</returns>
    internal static byte[]? Without(byte[] data,bool wavelets,Action<string> said)
    {
        var names = new List<string>();
        var cuts = new List<(int From,int To)>();
        // Lengths that say less than before.
        var lengths = new List<(int At,int Size,long Value)>();
        if (!(wavelets ? Boxes(data,names,cuts,lengths) : Segments(data,names,cuts)) || cuts.Count == 0) return null;
        names.ForEach(said);
        var rest = (byte[])data.Clone();
        foreach (var (at,size,value) in lengths)
            if (size == 4) BinaryPrimitives.WriteUInt32BigEndian(rest.AsSpan(at),(uint)value);
            else BinaryPrimitives.WriteInt64BigEndian(rest.AsSpan(at),value);
        int to = 0, from = 0;
        foreach (var cut in cuts.Append((From:data.Length,To:data.Length)))
        {
            rest.AsSpan(from..cut.From).CopyTo(rest.AsSpan(to));
            to += cut.From-from;
            from = cut.To;
        }
        return rest[..to];
    }

    // T.81, B.1.1. False if the data does not follow its own lengths.
    static bool Segments(byte[] data,List<string> names,List<(int,int)> cuts)
    {
        if (data is not [0xff,0xd8,..]) return false;
        for (int at = 2; at+2 <= data.Length;)
        {
            if (data[at] != 0xff) return false;
            int marker = data[at+1];
            // B.1.1.2. Any number of these bytes can stand before a marker.
            if (marker == 0xff) { at++; continue; }
            if (marker == 0xd9)
            {
                // Some cameras put further pictures behind the end.
                if (data.AsSpan(at+2).IndexOfAnyExcept("\0\t\n\r "u8) >= 0)
                {
                    names.Add("Data behind the end of a picture");
                    cuts.Add((at+2,data.Length));
                }
                return true;
            }
            if (marker is 1 or >= 0xd0 and <= 0xd7) { at += 2; continue; }
            if (at+4 > data.Length) return false;
            int end = at+2+BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(at+2));
            if (end < at+4 || end > data.Length) return false;
            if (Remark(marker,data.AsSpan((at+4)..end)) is { } name)
            {
                names.Add(name);
                cuts.Add((at,end));
            }
            at = end;
            if (marker != 0xda) continue;
            // B.1.1.5. In the pixels themselves a zero follows such a byte.
            while (true)
            {
                int next = data.AsSpan(at).IndexOf((byte)0xff);
                if (next < 0 || at+next+1 >= data.Length) return true;
                at += next;
                if (data[at+1] is 0 or >= 0xd0 and <= 0xd7) at += 2;
                else if (data[at+1] == 0xff) at++;
                else break;
            }
        }
        return true;
    }

    // What a segment says that has nothing to do with the pixels. Null if they need it.
    static string? Remark(int marker,ReadOnlySpan<byte> segment)
    {
        static bool Begins(ReadOnlySpan<byte> segment,ReadOnlySpan<byte> name) => segment.StartsWith(name);
        if (marker == 0xfe) return "Remark in a picture: "+Text(segment);
        if (marker is < 0xe0 or > 0xef) return null;
        if (marker == 0xe0) return Begins(segment,"JFXX\0"u8) ? "Small form of a picture" : null;
        if (marker == 0xe2 && Begins(segment,"ICC_PROFILE\0"u8) || marker == 0xee && Begins(segment,"Adobe"u8)) return null;
        if (marker == 0xe1 && Begins(segment,"Exif\0"u8)) return segment.Length > 6 ? "Exif: "+Camera(segment[6..]) : "Exif";
        if (Begins(segment,"http://ns.adobe.com/x"u8)) return "XMP metadata of a picture";
        if (marker == 0xe2 && Begins(segment,"MPF\0"u8)) return "Places of further pictures";
        int end = segment.IndexOf((byte)0);
        return "Data of a program in a picture: "+Text(segment[..Math.Min(end < 0 ? segment.Length : end,40)]);
    }

    static string Text(ReadOnlySpan<byte> bytes)
    {
        var text = new StringBuilder();
        foreach (char c in Encoding.Latin1.GetString(bytes[..Math.Min(bytes.Length,500)]))
            if (!char.IsControl(c)) text.Append(c);
            else if (text.Length != 0 && text[^1] != ' ') text.Append(' ');
        return text.ToString().Trim();
    }

    // Exif 2.3, 4.6. The camera, the time, the names of people and programs, and whether it says where the picture was taken.
    static string Camera(ReadOnlySpan<byte> data)
    {
        if (data.Length < 8 || data[0] != data[1]) return "";
        bool little = data[0] == 'I';
        var said = new SortedDictionary<int,string>();
        long first = Long(data,4);
        int count = Math.Min(Word(data,first),200);
        for (int i = 0; i < count; i++)
        {
            long at = first+2+12L*i;
            int tag = Word(data,at);
            if (tag == 0x8825) said[int.MaxValue] = "GPS position";
            if (tag is not (0x10f or 0x110 or 0x131 or 0x132 or 0x13b or 0x8298) || Word(data,at+2) != 2) continue;
            long length = Long(data,at+4), place = length <= 4 ? at+8 : Long(data,at+8);
            if (place >= 0 && place+length <= data.Length && length < 1000 && Text(data.Slice((int)place,(int)length)) is { Length:>0 } text) said[tag] = text;
        }
        return string.Join(", ",said.Values);

        int Word(ReadOnlySpan<byte> d,long i) => i < 0 || i+2 > d.Length ? 0 : little ? BinaryPrimitives.ReadUInt16LittleEndian(d[(int)i..]) : BinaryPrimitives.ReadUInt16BigEndian(d[(int)i..]);
        long Long(ReadOnlySpan<byte> d,long i) => i < 0 || i+4 > d.Length ? 0 : little ? BinaryPrimitives.ReadUInt32LittleEndian(d[(int)i..]) : BinaryPrimitives.ReadUInt32BigEndian(d[(int)i..]);
    }

    // T.800, I.4. A file consists of boxes, each with its length and its kind. One of them holds the pixels.
    static bool Boxes(byte[] data,List<string> names,List<(int,int)> cuts,List<(int,int,long)> lengths)
    {
        if (data is [0xff,0x4f,0xff,..]) return Marks(data,0,data.Length,names,cuts,out _);
        for (int at = 0; at+8 <= data.Length;)
        {
            long length = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at));
            int head = 8;
            if (length == 1)
            {
                if (at+16 > data.Length) return false;
                length = BinaryPrimitives.ReadInt64BigEndian(data.AsSpan(at+8));
                head = 16;
            }
            bool last = length == 0;
            if (last) length = data.Length-at;
            if (length < head || at+length > data.Length) return false;
            int end = at+(int)length;
            var kind = data.AsSpan(at+4,4);
            if (kind.SequenceEqual("xml "u8) || kind.SequenceEqual("uuid"u8) || kind.SequenceEqual("uinf"u8))
            {
                names.Add(kind[0] == 'x' ? "XMP metadata of a picture" : "Data of a program in a picture");
                cuts.Add((at,end));
            }
            else if (kind.SequenceEqual("jp2c"u8))
            {
                if (!Marks(data,at+head,end,names,cuts,out int less)) return false;
                if (less != 0 && !last) lengths.Add(head == 16 ? (at+8,8,length-less) : (at,4,length-less));
            }
            at = end;
        }
        return true;
    }

    // T.800, A.9.2. Remarks stand before the first tile.
    static bool Marks(byte[] data,int at,int end,List<string> names,List<(int,int)> cuts,out int less)
    {
        less = 0;
        if (at+2 > end || data[at] != 0xff || data[at+1] != 0x4f) return false;
        for (at += 2; at+4 <= end && data[at] == 0xff && data[at+1] != 0x90;)
        {
            int next = at+2+BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(at+2));
            if (next < at+4 || next > end) return false;
            if (data[at+1] == 0x64)
            {
                names.Add("Remark in a picture: "+(next-at > 6 ? Text(data.AsSpan((at+6)..next)) : ""));
                cuts.Add((at,next));
                less += next-at;
            }
            at = next;
        }
        return true;
    }
}

using System.Buffers.Binary;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

internal sealed partial class IccProfile
{
    // ISO 32000 8.6.5.5, ICC.1:2001-04 (6.1 to 6.3) and ICC.1:2010
    // (7 and 8). Inspect the directory separately from constructing a
    // transform. A bad tag for an unused intent is still a file defect.
    internal static void CheckDirectory(ReadOnlySpan<byte> b, Action<string,string> error,
        CancellationToken token = default)
    {
        if (b.Length < 132 || !b[36..40].SequenceEqual("acsp"u8))
        {
            error("header","Missing ICC header, signature or tag count.");
            return;
        }
        // Later / unsupported profile formats retain their PDF Alternate.
        if (b[8] is not (2 or 4)) return;
        bool v4 = b[8] == 4;
        uint size = BinaryPrimitives.ReadUInt32BigEndian(b);
        uint count = BinaryPrimitives.ReadUInt32BigEndian(b[128..]);
        if (size != b.Length)
            error("size","ICC profile length differs from the decoded stream length.");
        if (size < 132 || size > b.Length || count > (size-132)/12)
        {
            error("table","The ICC tag table does not fit in the declared profile size.");
            return;
        }
        b = b[..(int)size];
        if (count > 4096) throw new NotSupportedException("ICC profile tag count exceeds the checking limit.");
        if (BinaryPrimitives.ReadUInt32BigEndian(b[64..]) > 3)
            error("intent","Invalid ICC rendering intent field.");
        int year = U16(b,24), month = U16(b,26), day = U16(b,28);
        if (year is < 1 or > 9999 || month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year,month) ||
            U16(b,30) > 23 || U16(b,32) > 59 || U16(b,34) > 60)
            error("date","Invalid ICC creation date or time.");
        if (v4)
        {
            // ICC.1, 7.2.4. Minor and bug-fix levels occupy one decimal digit each.
            if ((b[9] >> 4) > 9 || (b[9] & 15) > 9 || U16(b,10) != 0)
                error("version","Invalid ICC version digits or reserved version bytes.");
            if (b[100..128].ContainsAnyExcept((byte)0))
                error("reserved","Nonzero reserved bytes in the ICC header.");
            if (!b[68..80].SequenceEqual((ReadOnlySpan<byte>)[0,0,246,214, 0,1,0,0, 0,0,211,45]))
                error("illuminant","Expected the encoded D50 PCS illuminant.");
            if (b[84..100].ContainsAnyExcept((byte)0) && !IdMatches(b,token))
                error("id","The stored ICC profile ID disagrees with the profile data.");
        }

        int start = 132 + 12*(int)count;
        var entries = new List<(int Start,int End)>((int)count);
        var names = new HashSet<uint>();
        var noted = new HashSet<string>();
        void Once(string key, string reason)
        {
            if (noted.Add(key)) error(key, reason);
        }

        for (int i = 0; i < count; i++)
        {
            token.ThrowIfCancellationRequested();
            var tag = b[(132+12*i)..];
            if (!names.Add(BinaryPrimitives.ReadUInt32BigEndian(tag)))
                Once("duplicate","Repeated ICC tag signature.");
            uint offset = BinaryPrimitives.ReadUInt32BigEndian(tag[4..]);
            uint length = BinaryPrimitives.ReadUInt32BigEndian(tag[8..]);
            if (offset < start || offset > size || length < 8 || length > size-offset)
            {
                Once("bounds","ICC tag data must fit after the tag directory.");
                continue;
            }
            if ((offset & 3) != 0)
                Once("alignment","ICC tag data must begin at a four-byte boundary.");
            entries.Add(((int)offset,(int)(offset+length)));
        }

        // Entries may be out of order or share the very same data block.
        // Partial overlaps (including different lengths) are not aliases.
        entries.Sort();
        (int Start,int End) previous = (-1,start);
        int next = start;
        foreach (var item in entries)
        {
            if (item == previous) continue;
            if (item.Start < previous.End)
            {
                Once("overlap","Partially overlapping ICC tag data.");
                continue;
            }
            if (v4 && item.Start != next)
                Once("padding","Invalid gap between ICC data elements.");
            previous = item;
            next = item.End;
            if (!v4) continue;
            int padding = (-next)&3;
            if (padding > b.Length-next || b.Slice(next,padding).ContainsAnyExcept((byte)0))
                Once("padding","ICC tag padding must be zero and end at a four-byte boundary.");
            else next += padding;
        }
        if (v4 && next != b.Length)
            Once("padding","Unexpected bytes at the end of the ICC profile.");

        bool Has(ReadOnlySpan<byte> tag) => names.Contains(BinaryPrimitives.ReadUInt32BigEndian(tag));
        if (!Has("desc"u8) || !Has("cprt"u8) || !Has("wtpt"u8))
            error("common","An ICC source profile requires description, copyright and media white point tags.");

        var kind = b[12..16];
        bool gray = b[16..20].SequenceEqual("GRAY"u8) && Has("kTRC"u8);
        bool matrix = b[16..20].SequenceEqual("RGB "u8) && b[20..24].SequenceEqual("XYZ "u8) &&
            Has("rXYZ"u8) && Has("gXYZ"u8) && Has("bXYZ"u8) &&
            Has("rTRC"u8) && Has("gTRC"u8) && Has("bTRC"u8);
        bool input = Has("A2B0"u8), pair = input && Has("B2A0"u8);
        if (kind.SequenceEqual("scnr"u8) && !(gray || matrix || input) ||
            kind.SequenceEqual("mntr"u8) && !(gray || matrix || v4 && pair) ||
            kind.SequenceEqual("spac"u8) && !pair ||
            kind.SequenceEqual("prtr"u8) && !(gray || pair && Has("A2B1"u8) && Has("A2B2"u8) &&
                Has("B2A1"u8) && Has("B2A2"u8) && Has("gamt"u8)))
            error("required","The ICC profile lacks required transform tags for its device class.");
    }

    // ICC.1:2010 7.2.18. This is the format's optional checksum. Only
    // change a local copy of the header, never the cached stream bytes.
    static bool IdMatches(ReadOnlySpan<byte> profile, CancellationToken token)
    {
        Span<byte> header = stackalloc byte[128];
        profile[..128].CopyTo(header);
        header[44..48].Clear();
        header[64..68].Clear();
        header[84..100].Clear();
        using var id = IncrementalHash.CreateHash(HashAlgorithmName.MD5);
        id.AppendData(header);
        var tail = profile[128..];
        while (!tail.IsEmpty)
        {
            token.ThrowIfCancellationRequested();
            int length = Math.Min(1 << 20,tail.Length);
            id.AppendData(tail[..length]);
            tail = tail[length..];
        }
        return profile[84..100].SequenceEqual(id.GetHashAndReset());
    }
}

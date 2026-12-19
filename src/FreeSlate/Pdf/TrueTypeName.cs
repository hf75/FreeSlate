using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Derive a simple TrueType BaseFont name for ISO 32000, 9.6.3.</summary>
public static class PdfTrueTypeName
{
    /// <summary>
    /// Read PostScript name ID 6 from one standalone TrueType or OpenType face.
    /// When it is absent, supply the original host face name (for instance the
    /// Windows LOGFONT lfFaceName or Macintosh FOND name). No host font lookup
    /// is performed. The result is a name, before PDF name escaping or tagging.
    /// </summary>
    public static string Choose(ReadOnlySpan<byte> face, string? hostFaceName = null)
    {
        var tables = PdfSfnt.DirectoryOf(face);
        if (tables.TryGetValue("name",out var entry))
        {
            var names = Read(face.Slice(entry.Start,entry.Length));
            if (names.Preferred != null) return names.Preferred;
        }
        var host = hostFaceName?.Replace(" ","",StringComparison.Ordinal);
        if (string.IsNullOrEmpty(host) || host.Contains('\0'))
            throw new ArgumentException("Supply the original system face name for a font without a PostScript name.",
                nameof(hostFaceName));
        return host;
    }

    // Some faces retain several platform records. A PDF may match any
    // valid spelling, even if a different one is preferred for new output.
    internal sealed class Names
    {
        internal string? Preferred;
        internal readonly HashSet<string> Values = new(StringComparer.Ordinal);

        internal bool Matches(string name) =>
            Values.Count == 0 || Values.Contains(name) ||
            name.Length > 7 && name[6] == '+' && name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z') < 0 &&
            Values.GetAlternateLookup<ReadOnlySpan<char>>().Contains(name.AsSpan(7));
    }

    internal static Names Read(ReadOnlySpan<byte> table)
    {
        static void Check(bool ok)
        {
            if (!ok) throw new InvalidDataException("Malformed sfnt naming table.");
        }
        Check(table.Length >= 6);
        int version = PdfSfnt.U16(table,0), count = PdfSfnt.U16(table,2);
        int storage = PdfSfnt.U16(table,4), end = 6+12*count;
        Check(version is 0 or 1 && end <= storage && storage <= table.Length);
        if (version == 1)
        {
            Check(end+2 <= storage);
            int languages = PdfSfnt.U16(table,end);
            Check(end+2+4*languages <= storage);
        }
        int best = int.MaxValue;
        var choices = new Names();
        Span<char> buffer = stackalloc char[63];
        for (int p=6; p<end; p+=12)
        {
            if (PdfSfnt.U16(table,p+6) != 6) continue;
            int platform = PdfSfnt.U16(table,p), encoding = PdfSfnt.U16(table,p+2);
            int language = PdfSfnt.U16(table,p+4), length = PdfSfnt.U16(table,p+8);
            int start = storage+PdfSfnt.U16(table,p+10);
            Check(start <= table.Length-length);
            // OpenType name ID 6 has only printable PostScript ASCII.
            // Macintosh and ISO ASCII records therefore need no code page.
            int step = (platform,encoding) switch
            {
                (0,_) or (3,0 or 1 or 10) or (2,1) => 2,
                (1,_) or (2,0 or 2) => 1,
                _ => 0
            };
            if (step==0 || length==0 || length%step!=0 || length>step*buffer.Length) continue;
            int n=0;
            for (int i=start; i<start+length; i+=step)
            {
                char c = (char)(step==2 ? PdfSfnt.U16(table,i) : table[i]);
                if (c is < '!' or > '~' || "[](){}<>/%".Contains(c)) break;
                buffer[n++]=c;
            }
            if (n*step!=length) continue;
            string value = new(buffer[..n]);
            choices.Values.Add(value);
            int rank = platform switch { 3 when language==0x409 => 0, 0 => 1, 3 => 2, _ => 3 };
            if (rank < best) { best=rank; choices.Preferred=value; }
        }
        return choices;
    }
}

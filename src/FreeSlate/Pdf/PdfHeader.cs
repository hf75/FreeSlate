namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000-2, 7.5.2. The enclosing stream need not begin at the PDF
    // header. Keep the enclosing bytes for faithful copies. All PDF address
    // arithmetic, revision boundaries, hashes and byte ranges use 'data'.
    readonly byte[]? enclosing;
    readonly int headerPosition;
    byte[] OriginalBytes => enclosing ?? data;
    internal ReadOnlyMemory<byte> Original => OriginalBytes;
    internal int HeaderByteOffset => OriginalBytes.Length - data.Length + headerPosition;

    static bool IndexStart(ReadOnlySpan<byte> bytes)
    {
        if (bytes.StartsWith("xref"u8)) return bytes.Length == 4 || Lexer.Delimiter(bytes[4]);
        // A decimal digit alone might be the tail of an unrelated operand.
        // Look for both fields of the object header and the obj keyword.
        for (int field = 0; field < 2; field++)
        {
            if (bytes.IsEmpty || bytes[0] is < 48 or > 57) return false;
            int end = bytes.IndexOfAnyExceptInRange((byte)48,(byte)57);
            if (end < 0 || !Lexer.Delimiter(bytes[end])) return false;
            bytes = bytes[end..];
            while (!bytes.IsEmpty)
            {
                if (Lexer.Space(bytes[0])) bytes = bytes[1..];
                else if (bytes[0]=='%')
                {
                    int eol = bytes.IndexOfAny((byte)10,(byte)13);
                    if (eol < 0) return false;
                    bytes = bytes[eol..];
                }
                else break;
            }
        }
        return bytes.StartsWith("obj"u8) && (bytes.Length == 3 || Lexer.Delimiter(bytes[3]));
    }

    static int FindHeader(byte[] bytes, int last, out bool absolute)
    {
        absolute = false;
        int first = bytes.AsSpan().IndexOf("%PDF-"u8);
        if (first < 0 || first > bytes.Length - 8) throw new InvalidDataException("Missing PDF header.");
        if (last <= 0) return first;
        int offset;
        try { offset = new Lexer(bytes,last+9).Integer(); }
        catch (InvalidDataException) { return first; }
        if ((uint)offset >= last) return first;
        // A wrapper can itself contain a header-like substring. Bound the work
        // per candidate. An unusually long object header can still be read
        // normally when the first marker is the only one.
        for (int at = first; at <= last-offset && at <= last-8;)
        {
            int target = at + offset;
            if (IndexStart(bytes.AsSpan(target, Math.Min(512,last-target)))) return at;
            int next = bytes.AsSpan(at+5, last-at-5).IndexOf("%PDF-"u8);
            if (next < 0) break;
            at += next+5;
        }
        // Tolerate old generators that count an accidental preamble in every
        // address. Report that error and never append to an ambiguous base.
        absolute = first > 0 && IndexStart(bytes.AsSpan(offset));
        return first;
    }
}

namespace FreeSlate.Pdf;

sealed partial class PdfSfnt
{
    // Do not assume one encoding record per subtable. Multiple platforms
    // often share the same bytes. Validate that span only once.
    bool CheckMappings(ReadOnlySpan<byte> table, int glyphs, CancellationToken token)
    {
        int n = U16(table,2);
        Check(U16(table,0) == 0 && n > 0 && n <= (table.Length-4)/8,"Invalid cmap directory.");
        bool latin = false;
        int budget = 8_000_000;
        var seen = new HashSet<int>();
        for (int i = 0; i < n; i++)
        {
            token.ThrowIfCancellationRequested();
            if (U16(table,4+8*i)==1 && U16(table,6+8*i)==0) HasMacRoman = true;
            int offset = I32(table,8+8*i);
            Check(offset >= 4+8*n && offset <= table.Length-4,"Invalid cmap subtable offset.");
            if (!seen.Add(offset)) continue;
            var t = table[offset..];
            int format = U16(t,0);
            int length = format < 8 ? U16(t,2) : I32(t,format == 14 ? 2 : 4);
            Check(length >= 6 && length <= t.Length,"Invalid cmap subtable length.");
            t = t[..length];
            if (format == 14) { Variants(t,glyphs,ref budget); continue; }
            switch (format)
            {
                case 0:
                    Check(length >= 262,"Truncated byte cmap.");
                    break;
                case 2:
                    for (int k = 0; k < 256; k++)
                    {
                        int key = U16(t,6+2*k), at = 518+key;
                        Check(key%8 == 0 && at <= length-8,"Invalid cmap high-byte key.");
                        int number = U16(t,at+2);
                        Check(U16(t,at)+number <= 256 && (number == 0 ||
                            at+6+U16(t,at+6)+2*number <= length),"Invalid cmap subheader range.");
                    }
                    break;
                case 4:
                    int segments = U16(t,6)/2, previous = -1;
                    Check(segments != 0 && U16(t,6)%2 == 0 && length >= 16+8*segments &&
                          U16(t,12+2*segments) == 65535,"Invalid segmented cmap size or sentinel.");
                    for (int j = 0; j < segments; j++)
                    {
                        int first = U16(t,16+2*(segments+j)), end = U16(t,14+2*j);
                        int location = 16+2*(3*segments+j), delta = U16(t,location);
                        Check(first > previous && end >= first,"Overlapping or reversed cmap segments.");
                        if (first != 65535 && delta != 0)
                            Check(delta%2 == 0 && location+delta+2*(end-first+1) <= length,"Invalid cmap segment offset.");
                        previous = end;
                    }
                    break;
                case 6:
                    Check(10+2*U16(t,8) <= length && U16(t,6)+U16(t,8) <= 65536,"Invalid trimmed cmap.");
                    break;
                case 10:
                    int start = I32(t,12), entries = I32(t,16);
                    Check(start >= 0 && entries >= 0 && entries <= (length-20)/2 && start <= 0x110000-entries,
                        "Invalid 32-bit trimmed cmap.");
                    break;
                case 8: case 12: case 13:
                    int groupAt = format == 8 ? 8204 : 12, groups = I32(t,groupAt);
                    groupAt += 4;
                    Check(groups >= 0 && groups <= (length-groupAt)/12,"Invalid cmap group count.");
                    if ((budget -= groups) < 0) throw new InvalidDataException("Font map work limit.");
                    int last = -1;
                    for (int j = 0; j < groups; j++, groupAt += 12)
                    {
                        int from = I32(t,groupAt), to = I32(t,groupAt+4), gid = I32(t,groupAt+8);
                        Check(from > last && to >= from && to <= 0x10ffff && gid >= 0 &&
                              gid < glyphs-(format == 13 ? 0 : to-from),"Invalid cmap group or glyph index.");
                        if (from <= 'z' && to >= 'A' && (gid > 0 || format != 13 && to > from)) latin = true;
                        last = to;
                    }
                    continue;
                default: throw new InvalidDataException("Unknown cmap subtable format.");
            }
            PdfTrueType.ReadMappings(t,(code,glyph) =>
            {
                if (--budget < 0) throw new InvalidDataException("Font map work limit.");
                Check((uint)glyph < glyphs,"Out-of-range cmap glyph index.");
                if (glyph != 0 && code is >= 'A' and <= 'Z' or >= 'a' and <= 'z') latin = true;
            });
        }
        return latin;
    }

    static int U24(ReadOnlySpan<byte> bytes,int at) => bytes[at]*65536+U16(bytes,at+1);

    static void Variants(ReadOnlySpan<byte> t,int count,ref int budget)
    {
        int n = I32(t,6), previous = -1;
        Check(n >= 0 && n <= (t.Length-10)/11,"Invalid variation selector count.");
        for (int i = 0, pos = 10; i < n; i++,pos+=11)
        {
            int selector = U24(t,pos);
            Check(selector > previous && selector <= 0x10ffff,"Invalid variation selector order.");
            previous = selector;
            for (int field = 0; field < 2; field++)
            {
                int offset = I32(t,pos+3+4*field);
                if (offset == 0) continue;
                Check(offset >= 10+11*n && offset <= t.Length-4,"Invalid variant map offset.");
                int size = I32(t,offset), step = field+4, last = -1;
                Check(size >= 0 && size <= (t.Length-offset-4)/step,"Invalid variant map count.");
                if ((budget -= size+1) < 0) throw new InvalidDataException("Font variation map work limit.");
                for (int j = 0, p = offset+4; j < size; j++,p+=step)
                {
                    int from = U24(t,p);
                    Check(from > last && (field == 0 || U16(t,p+3) < count),"Invalid variant mapping or glyph index.");
                    last = from+(field == 0 ? t[p+3] : 0);
                    Check(last <= 0x10ffff,"Out-of-range variant mapping.");
                }
            }
        }
    }
}

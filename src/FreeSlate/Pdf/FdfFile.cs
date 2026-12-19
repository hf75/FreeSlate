namespace FreeSlate.Pdf;

// 12.7.7.2 (Part 1), 12.7.8.2 (Part 2). An FDF body can omit the
// cross-reference table. Scan actual objects and streams, never search for
// object headers in binary data. This entry point does not repair input.
sealed partial class PdfFile
{
    internal static PdfFile OpenFdf(Stream input)
    {
        ArgumentNullException.ThrowIfNull(input);
        using var buffer = new MemoryStream();
        var chunk = new byte[32768];
        int n;
        while ((n = input.Read(chunk)) > 0)
        {
            if (buffer.Length + n > 64*1024*1024) throw new InvalidDataException("FDF input limit.");
            buffer.Write(chunk,0,n);
        }
        return new PdfFile(buffer.ToArray());
    }

    PdfFile(byte[] source)
    {
        if (!source.AsSpan().StartsWith("%FDF-1.2"u8) || source.Length <= 8 || source[8] is not (10 or 13))
            throw new InvalidDataException("Expected an FDF 1.2 header.");
        int end = source.Length;
        while (end > 0 && Lexer.Space(source[end-1])) end--;
        if (end < 14 || !source.AsSpan(0,end).EndsWith("%%EOF"u8) || source[end-6] is not (10 or 13))
            throw new InvalidDataException("Expected FDF end marker.");
        data = source;
        Version = "1.2";
        VersionCompatibility = new("Supported",Version,null);
        remaining = 128L*1024*1024;
        var lex = Lex(data,8);
        lex.IsFdf = true;
        int xref = -1;
        Dictionary<int,(int Offset,int Generation)>? entries = null;
        while (true)
        {
            lex.Skip();
            int offset = lex.Position;
            if (lex.Take("trailer"u8))
            {
                if (lex.Read() is not Dict result || result.Get("Root") is not Reference)
                    throw lex.Error("Missing FDF root reference");
                if (result.Get("Prev") != null || result.Get("XRefStm") != null)
                    throw lex.Error("FDF has no incremental history or hybrid index");
                trailer = result;
                if (lex.Take("startxref"u8) && lex.Integer() != xref)
                    throw lex.Error("Invalid FDF startxref");
                lex.Skip();
                if (lex.Position != data.Length) throw lex.Error("Unexpected FDF trailer contents");
                break;
            }
            if (lex.Peek == -1) break;
            if (xref != -1) throw lex.Error("Missing FDF trailer");
            if (lex.Take("xref"u8))
            {
                xref = offset;
                entries = [];
                int lines = 0;
                HashSet<int> described = [];
                lex.Skip();
                while (lex.Peek is >= '0' and <= '9')
                {
                    int start = lex.Integer(),count = lex.Integer();
                    if (count < 1 || count > 100001-lines || start > int.MaxValue-count)
                        throw lex.Error("Invalid FDF cross-reference section");
                    lines += count;
                    for (int i = 0; i < count; i++)
                    {
                        int at = lex.Integer(),gen = lex.Integer();
                        if (!described.Add(start+i) || gen > 65535)
                            throw lex.Error("Invalid FDF cross-reference entry");
                        if (lex.Take("f"u8)) continue;
                        if (gen != 0 || !lex.Take("n"u8) || !entries.TryAdd(start+i,(at,gen)))
                            throw lex.Error("Invalid FDF cross-reference entry");
                    }
                    lex.Skip();
                }
                continue;
            }

            var r = new Reference(lex.Identifier(),lex.Identifier());
            if (r.Generation != 0) throw lex.Error("FDF objects require generation zero");
            if (index.Count >= 100000 || r.Id == 0 || index.ContainsKey(r.Id))
                throw lex.Error("Invalid or repeated FDF object number");
            lex.Position = offset;
            var obj = Indirect(lex,r);
            if (obj is Keyword or Reference || !lex.Take("endobj"u8)) throw lex.Error("Invalid FDF indirect object");
            index.Add(r.Id,new(offset,r.Generation));
            if (obj is Dict dict) dict.Number = r.Id;
            cache.Add(r.Id,obj);
        }

        if (entries != null && (entries.Count != index.Count || entries.Any(e => !index.TryGetValue(e.Key,out var a) ||
            e.Value != (a.Offset,a.Generation)))) throw new InvalidDataException("Inconsistent FDF cross-reference table.");
        if (trailer.Get("Encrypt") != null) throw new InvalidDataException("FDF cannot use a PDF encryption dictionary.");
        if (trailer.Get("Root") == null)
        {
            // An unambiguous single FDF catalog suffices without a trailer.
            var roots = cache.Values.OfType<Dict>().Where(d => d.ContainsKey("FDF")).Take(2).ToArray();
            if (roots.Length != 1) throw new InvalidDataException("Missing or ambiguous FDF catalog.");
            Catalog = roots[0];
        }
        else Catalog = Dictionary(trailer.Get("Root")) ?? throw new InvalidDataException("Missing FDF catalog.");
        if (Catalog.Stream != null || Dictionary(Catalog.Get("FDF")) is not { Stream:null })
            throw new InvalidDataException("Expected FDF dictionary.");
        if (Resolve(Catalog.Get("Version")) is { } declared)
        {
            if (declared is not string v || !IsVersion(v)) throw new InvalidDataException("Invalid FDF catalog version.");
            if (string.CompareOrdinal(v,Version) > 0) Version = v;
        }
        VersionCompatibility = new("Supported",Version,null);
    }
}

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Build intervals as a by-product of parsing. Searching for "obj",
    // "endstream" or "xref" in arbitrary data cannot distinguish a real
    // top-level token from a string, comment or an embedded file.
    readonly record struct PhysicalItem(int End, Reference? Object, bool Section, bool Unreadable);
    Dictionary<int,PhysicalItem>? physical;
    readonly Dictionary<int,Dict> sectionDictionaries = [];

    void NoteIndexRange(int begin, int end, Dict dictionary)
    {
        if (preview || diagnostics == null) return;
        sectionDictionaries[begin] = dictionary;
        physical ??= [];
        var existent = physical.GetValueOrDefault(begin);
        physical[begin] = new(Math.Max(end,existent.End), existent.Object, true, false);
    }

    void NoteObjectRange(int begin, int end, Reference reference)
    {
        if (preview || diagnostics == null) return;
        physical ??= [];
        var old = physical.GetValueOrDefault(begin);
        physical[begin] = new(Math.Max(end,old.End), reference, old.Section, false);
    }

    void NoteUnreadObject(int begin)
    {
        physical ??= [];
        physical.TryAdd(begin, new(begin, null, false, true));
    }

    void CheckFileBody(CancellationToken token)
    {
        var report = diagnostics!;
        if (report.Recovered || inconsistentHistory || cyclicHistory || physical == null ||
            Revisions.Count == 0 || Revisions[^1].ByteLength is not int stop) return;
        // An older prefix is checked with the index and decryption keys
        // effective in that save. It may contain superseded definitions.
        int start = Revisions.Count == 1
            ? headerPosition
            : Revisions[^2].ByteLength ?? -1;
        if (start < 0 || start >= stop || stop > data.Length) return;
        int cursor = start;
        bool unread = false;
        foreach (var (begin, item) in physical.OrderBy(e=>e.Key))
        {
            token.ThrowIfCancellationRequested();
            if (begin < start)
            {
                if (item.End > start)
                    report.Add("7.5.6", "RevisionOverlap", "An object crosses the verified end of an earlier revision.", offset:begin);
                continue;
            }
            if (begin >= stop) break;
            report.ObjectNumber = item.Object?.Id;
            if (begin < cursor)
                report.Add("7.5.3", "ObjectOverlap", "An indirect object or cross-reference section starts inside another one.",offset:begin);
            else if (!unread) CheckBodySpace(cursor, begin);
            if (item is { Section:true, Object: { } reference } &&
                (!index.TryGetValue(reference.Id, out var address) || address != new Address(begin, reference.Generation)))
                report.Add("7.5.8.3","MissingCrossReferenceStream",
                    "An xref stream needs its own matching indirect object entry.",offset:begin);
            if (item is { Section:false, Object: { } obj } && cache.GetValueOrDefault(obj.Id) is Dict { Stream:not null } d &&
                Name(d.Get("Type")) == "XRef" && !sectionDictionaries.ContainsKey(begin))
                CheckSection(d, true);
            cursor = Math.Max(cursor, item.End);
            unread = item.Unreadable;
            report.ObjectNumber = null;
        }
        if (!unread && cursor < stop) CheckBodySpace(cursor, stop);
        if (cursor > stop)
            report.Add("7.5.6","RevisionOverlap","A PDF object crosses the revision boundary.",offset:stop);
    }

    void CheckBodySpace(int start, int end)
    {
        int p = start;
        while (p < end)
        {
            if (Lexer.Space(data[p])) { p++; continue; }
            if (data[p] == '%')
            {
                int eol = data.AsSpan(p, end - p).IndexOfAny((byte)10, (byte)13);
                if (eol < 0)
                {
                    if (end < data.Length && data[end] is not (10 or 13))
                        diagnostics!.Add(Version == "2.0" ? "7.2.4" : "7.2.3", "CommentOverlap",
                            "The next indexed token is hidden by a comment.",offset:p);
                    return;
                }
                p += eol + 1;
                continue;
            }
            bool indirect = false;
            if (data[p] is >= 48 and <= 57)
            {
                var lex = new Lexer(data,p) { End=end };
                try { indirect = lex.Integer() > 0 && lex.Integer() >= 0 && lex.Take("obj"u8); }
                catch (InvalidDataException) { }
            }
            diagnostics!.Add(indirect ? "7.5.4" : "7.5.3",indirect ? "UnindexedObject" : "FileBodyData",
                indirect ? "An object definition has no matching entry in this revision." :
                "Unexpected tokens between PDF file objects.", offset:p);
            return;
        }
    }
}

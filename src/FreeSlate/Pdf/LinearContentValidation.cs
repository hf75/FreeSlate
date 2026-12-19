namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Table F.4, items 6 and 7 refer to the indirect stream object, not
    // the encoded bytes after "stream". Match parser intervals. Delimiters
    // inside payloads and object-like text inside strings are irrelevant.
    void CheckLinearContent(PdfPageHint hint,Dict page,ref int remaining)
    {
        if (physical==null || page.Number!=hint.Group.FirstObject) return;
        var group=hint.Group;
        int start=int.MaxValue, end=-1;
        string clause=Version=="2.0" ? "F.4.2" : "F.4.1";
        bool Include(object? value)
        {
            if (value is not Dict { Number:int id, Stream:not null } ||
                !index.TryGetValue(id,out var record) || record.Container!=0 ||
                !physical.TryGetValue(record.Offset,out var boundary) || boundary.Unreadable ||
                boundary.Object?.Id!=id || record.Offset<group.Offset || boundary.End>group.Offset+group.Length)
                return false;
            start=Math.Min(start,record.Offset);
            end=Math.Max(end,boundary.End);
            return true;
        }

        // A shared program can lie outside this page's group. An incomplete
        // physical interval or an unreadable object cannot prove a mismatch.
        var raw=Resolve(page.Get("Contents"));
        if (raw is object?[] items)
        {
            foreach (var item in items)
            {
                if (--remaining<0) throw new NotSupportedException("Linearized contents visit limit.");
                if ((remaining & 4095)==0) diagnostics!.Cancellation.ThrowIfCancellationRequested();
                if (!Include(Resolve(item))) return;
            }
        }
        else if (!Include(raw)) return;
        if (end<0) return;

        int indicated=group.Offset+hint.ContentOffset;
        if (indicated!=start)
        {
            if (hint.ContentOffset==0 && hint.ContentLength==group.Length)
                LinearIssue(clause,"LinearWholePageContent",
                    "The hint overfetches the entire page group. Use the actual stream-object offset and length.",
                    page.Number);
            else LinearIssue(clause,"LinearContentOffset",
                "The page hint must start at the first page content stream object.",page.Number);
            return;
        }
        // The delimiter following endobj may be included in the length.
        // An array spans the first through the last content stream, with
        // any interleaved local resources between them.
        int until=indicated+hint.ContentLength;
        if (until>=end)
        {
            var gap=new Lexer(data,end) { End=until };
            gap.Skip();
            if (gap.Position==until) return;
        }
        LinearIssue(clause,"LinearContentLength",
            "The content hint must cover the complete stream objects including their object delimiters.",page.Number);
    }
}

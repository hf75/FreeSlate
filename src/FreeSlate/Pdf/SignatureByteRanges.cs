using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // A processor can split the covered data into more than two adjacent
    // ranges. Recognise full coverage by the union, with no byte counted
    // twice and the physical Contents token entirely outside that union.
    bool SignatureBytes(Dict d, bool requireWhole, ref long budget, ref PdfSignature record,
        out byte[] value, out ReadOnlyMemory<byte> first, out ReadOnlyMemory<byte> second)
    {
        first = second = default;
        value = [];
        var source = file.Source;
        int start = d.ContentsStart, end = d.ContentsEnd;
        if (d.Get("Contents") is not byte[] { Length: > 0 and <= 16_777_216 } contents ||
            d.Get("ByteRange") is not object?[] ranges || ranges.Length < 2 || (ranges.Length & 1) != 0 ||
            start <= 0 || end <= start + 1 || end > source.Length ||
            source.Span[start] != '<' || source.Span[end - 1] != '>' ||
            !Lexer.Unhex(source.Span[(start + 1)..(end - 1)]).AsSpan().SequenceEqual(contents)) return false;
        if (ranges.Length > 131_072)
        {
            record = record with { Integrity = "Limit" };
            return false;
        }
        int prior = 0, last = 0, covered = 0;
        for (int i = 0; i < ranges.Length; i += 2)
        {
            if (!file.IntegerValue(ranges[i]) || !file.IntegerValue(ranges[i + 1])) return false;
            int at = (int)(double)ranges[i]!, count = (int)(double)ranges[i + 1]!;
            if (at < prior || count > source.Length - at) return false;
            prior = at + count;
            if (count == 0) continue;
            if (at < end && prior > start) return false;
            last = prior;
            covered += count;
        }
        if (covered == 0) return false;
        bool whole = last > end && covered == last - (end - start);
        if (!whole && requireWhole) return false;
        if ((budget -= covered + (long)contents.Length) < 0 || !whole && covered > PdfFile.Limit)
        {
            record = record with { Integrity = "Limit" };
            return false;
        }
        value = contents;
        if (whole)
        {
            record = record with { SignedLength = last, CoversCurrentFile = last == source.Length,
                CoveredRevision = file.RevisionAt(last) };
            first = source[..start];
            second = source[end..last];
        }
        else
        {
            // Other ranges may be encountered in older files. Their integrity
            // cannot establish a trusted signer or authorize a revision.
            var selected = new byte[covered];
            int cursor = 0;
            for (int i = 0; i < ranges.Length; i += 2)
            {
                int at = (int)(double)ranges[i]!, count = (int)(double)ranges[i + 1]!;
                source.Span.Slice(at, count).CopyTo(selected.AsSpan(cursor));
                cursor += count;
            }
            record = record with { PartialByteCount = covered };
            first = selected;
        }
        return true;
    }
}

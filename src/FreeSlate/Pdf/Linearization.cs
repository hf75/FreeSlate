using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfHintRange(int Offset, int Length);
public sealed record PdfLinearization(int FileLength, int PageCount, int FirstPage, int FirstPageObject,
    int FirstPageEnd, int MainIndex, IReadOnlyList<PdfHintRange> HintStreams)
{
    /// <summary>Bytes preceding the PDF in the supplied stream. Hint addresses are PDF-relative.</summary>
    public int HeaderByteOffset { get; init; }
}
public sealed record PdfPagePreview(PdfLinearization Header, int BytesRead, PdfPageResult Page, IReadOnlyList<string> Warnings);

public sealed partial class PdfDocument
{
    /// <summary>Annex F parameters, only when consistent with file length and page tree.</summary>
    public PdfLinearization? Linearization
    {
        get
        {
            if (!file.CurrentLinearization) return null;
            var header = Parameters(file.Source.Span[..Math.Min(file.Source.Length, 1024)].ToArray(), file.Source.Length, out _);
            return header != null && file.LinearPointerPlausible(header) && header.PageCount == pages.Count &&
                file.Dictionary(new Reference(header.FirstPageObject, 0)) == pages[header.FirstPage - 1].Page ? header with { HeaderByteOffset=file.HeaderByteOffset } : null;
        }
    }

    // Search the enclosing input once, keeping the four bytes which can
    // straddle the signature. The Annex F first kilobyte begins at '%'.
    static PdfLinearization? LinearPrefix(Stream stream,long length,CancellationToken token,
        out byte[] prefix,out int index,out int requests,bool revised=false)
    {
        index = requests = 0;
        int skip = 0, kept = 0;
        prefix = new byte[Math.Min(length,1024)];
        while (true)
        {
            token.ThrowIfCancellationRequested();
            if (kept < prefix.Length)
            {
                stream.ReadExactly(prefix.AsSpan(kept));
                requests++;
            }
            int at = prefix.AsSpan().IndexOf("%PDF-"u8);
            if (at == 0)
            {
                var header = Parameters(prefix,length-skip,out index,revised);
                return header == null ? null : header with { HeaderByteOffset=skip };
            }
            if (prefix.Length < 5 || at < 0 && length-skip <= prefix.Length) return null;
            int consume = at < 0 ? prefix.Length-4 : at;
            if (consume > PdfFile.Limit-skip) return null;
            skip += consume;
            kept = prefix.Length-consume;
            prefix.AsSpan(consume).CopyTo(prefix);
            if (length-skip < prefix.Length) Array.Resize(ref prefix,(int)(length-skip));
        }
    }

    // Only the first indirect object in the first 1024 bytes can supply these offsets.
    static PdfLinearization? Parameters(byte[] data, long length, out int index,bool revised=false)
    {
        index = 0;
        if (!data.AsSpan().StartsWith("%PDF-"u8)) return null;
        try
        {
            var real = new HashSet<object>(ReferenceEqualityComparer.Instance);
            var lexer = new Lexer(data) { IntegralRealRead = n => real.Add(n) };
            if (lexer.Integer() <= 0 || lexer.Integer() != 0 || !lexer.Take("obj"u8) || lexer.Read() is not Dict dict ||
                dict.Get("Linearized") is not (>= 1.0 and < 2.0) || !PdfFile.DirectLinearValues(dict, hint: false) ||
                !lexer.Take("endobj"u8)) return null;
            index = lexer.Position;
            int Integer(object? o) => o is double d && d >= 0 && d <= int.MaxValue &&
                d == Math.Truncate(d) && !real.Contains(o) ? (int)d : -1;
            int size = Integer(dict.Get("L")), count = Integer(dict.Get("N")), first = Integer(dict.Get("P") ?? 0d);
            int obj = Integer(dict.Get("O")), end = Integer(dict.Get("E")), main = Integer(dict.Get("T"));
            if ((revised ? size >= length : size != length) || count < 1 || first < 0 || first >= count || obj < 1 || end <= index ||
                end >= size || main < 0 || main >= size || dict.Get("H") is not object?[] hints ||
                hints.Length is not (2 or 4)) return null;
            // Some one-page writers put T on the white space just
            // before a main xref stream that immediately follows the
            // first page. Prev remains authoritative for reading it.
            if (main < end && !(count == 1 && main == end-1)) return null;
            var ranges = new List<PdfHintRange>();
            for (int i = 0; i < hints.Length; i += 2)
            {
                int start = Integer(hints[i]), n = Integer(hints[i + 1]);
                if (start < index || n <= 0 || n > size - start) return null;
                ranges.Add(new(start, n));
            }
            if (ranges.Count == 2 && ranges[1].Offset < ranges[0].Offset + ranges[0].Length) return null;
            return new(size, count, first + 1, obj, end, main, ranges);
        }
        catch (InvalidDataException) { return null; }
    }

    PdfLinearizationHints? hints;

    /// <summary>Decode standard Annex F tables and check group positions against the active index.
    /// Returns null without a current linearization header. Invalid tables raise InvalidDataException.</summary>
    public PdfLinearizationHints? ReadLinearizationHints()
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (hints != null) return hints;
        if (Linearization is not { } header) return null;
        PdfLinearizationHints result;
        try { result = new LinearizationHints(file, header).Read(); }
        catch (OverflowException ex) { throw new InvalidDataException("Linearized hint value overflow.", ex); }
        foreach (var page in result.Pages)
            if (pages[page.Page - 1].Page.Number != page.Group.FirstObject)
                throw new InvalidDataException("Page hints disagree with page tree order.");
        return hints = result;
    }

    void CheckLinearization(PdfDiagnostics diagnostics)
    {
        var parameter = Linearization;
        file.CheckLinearHeader(parameter);
        if (parameter is not { } header) return;
        if (OpenAction?.Destination is { } target && target.Page != header.FirstPage)
            diagnostics.Add("F.3.7", "LinearOpenPage", "The opening destination disagrees with the designated first page.");
        try
        {
            var tables = ReadLinearizationHints()!;
            file.CheckLinearGroups(header, tables, pages.Select(p => p.Page).ToArray());
            if (tables.Pages[header.FirstPage - 1].Group.SharedIds.Count != 0)
                diagnostics.Add(file.Version == "2.0" ? "F.4.2" : "F.4.1", "FirstPageSharedReferences",
                    "The first page entry shall have zero shared object references.");
        }
        catch (InvalidDataException ex)
        {
            diagnostics.Add("F.4", "LinearizationHintTable", ex.Message, offset: header.HintStreams[0].Offset);
        }
    }

    /// <summary>Render the designated first page from the leading section, leaving the stream position
    /// unchanged. Returns null for a non-seekable stream, stale hints or missing local resources. Use Open
    /// for the entire document, including navigation, signatures and all incremental revisions.</summary>
    public static PdfPagePreview? TryReadLinearizedPage(Stream stream, string? password = null)
        => Preview(stream, null, password);

    /// <summary>Render one page by one-based document number from a seekable input. Read the
    /// leading section, indexes, hints, requested page, shared resources and indexed dependencies.</summary>
    public static PdfPagePreview? TryReadLinearizedPage(Stream stream, int pageNumber, string? password = null)
        => Preview(stream, pageNumber, password);

    static PdfPagePreview? Preview(Stream stream, int? pageNumber, string? password)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanSeek) return null;
        long start = stream.Position;
        try
        {
            long length = stream.Length - start;
            if (length <= 0) return null;
            var header = LinearPrefix(stream,length,default,out var prefix,out int index,out _);
            if (header == null || header.FirstPageEnd > PdfFile.Limit) return null;
            var bytes = new byte[header.FirstPageEnd];
            int copied = Math.Min(prefix.Length, bytes.Length);
            prefix.AsSpan(0, copied).CopyTo(bytes);
            stream.ReadExactly(bytes.AsSpan(copied));
            int number = pageNumber ?? header.FirstPage, obj = header.FirstPageObject;
            if (number < 1 || number > header.PageCount) return null;
            int read = header.HeaderByteOffset + Math.Max(prefix.Length, bytes.Length);
            // The unnumbered overload promises prefix-only access. An explicit
            // page request can follow dependencies outside part 6 even for
            // the display page (for example annotations in object streams).
            var ranges = new LinearizedInput(stream, start+header.HeaderByteOffset, header.FileLength, bytes.Length, !pageNumber.HasValue);
            var source = new PdfFile(bytes, password, null, index, ranges: ranges);
            if (!source.LinearPointerPlausible(header)) return null;
            if (pageNumber.HasValue) source.ReadMainIndex(header);
            if (number != header.FirstPage)
            {
                var tables = new LinearizationHints(source, header).Read();
                var selected = tables.Pages[number - 1].Group;
                obj = selected.FirstObject;
                source.FetchHintGroup(selected);
                foreach (int id in selected.SharedIds.Distinct())
                    source.FetchHintGroup(tables.SharedGroups[id]);
            }
            using var doc = new PdfDocument(source, obj);
            doc.CheckExtraction();
            var result = doc.RenderPage(doc.Page(1), number, true);
            return new(header, read + ranges.AdditionalBytes, result, source.Warnings.ToArray());
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or EndOfStreamException or OverflowException)
        {
            return null;
        }
        finally { stream.Position = start; }
    }
}

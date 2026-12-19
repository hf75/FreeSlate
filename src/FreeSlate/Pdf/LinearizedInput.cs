namespace FreeSlate.Pdf;

// Sparse byte cache. Each lexer sees only a contiguous interval that has
// actually arrived. Reads that overlap a previous request fill just the
// gaps. Never expose a partly filled buffer after cancellation or failure.
sealed partial class LinearizedInput
{
    readonly Stream input;
    readonly long start;
    readonly int initialBytes;
    readonly bool prefixOnly;
    readonly SortedList<int, byte[]> fetched = [];
    public int Length { get; private set; }
    public int AdditionalBytes { get; private set; }
    internal int Requests { get; private set; }
    internal CancellationToken Cancellation { get; set; }
    internal int FirstPageEnd { get; }
    internal bool Unchanged => input.Length - start == Length;

    internal LinearizedInput(Stream input,long start,int length,int initialBytes,bool prefixOnly,
        int firstPageEnd = 0, byte[]? readAhead = null)
    {
        (this.input,this.start,Length,this.initialBytes,this.prefixOnly,FirstPageEnd) =
            (input,start,length,initialBytes,prefixOnly,firstPageEnd);
        if (readAhead is { Length: > 0 })
        {
            fetched.Add(initialBytes,readAhead);
            AdditionalBytes = readAhead.Length;
        }
    }

    int UpperBound(int at)
    {
        int lo = 0, hi = fetched.Count;
        while (lo < hi)
        {
            int mid = (lo + hi) / 2;
            if (fetched.Keys[mid] <= at) lo = mid + 1;
            else hi = mid;
        }
        return lo;
    }

    internal IEnumerable<PdfHintRange> Missing(int at, int count)
    {
        if (at < 0 || count < 0 || count > Length-at)
            throw new InvalidDataException("Invalid linearized range.");
        int end = at + count;
        at = Math.Max(at,initialBytes);
        for (int i=Math.Max(0,UpperBound(at)-1); i<fetched.Count && at<end; i++)
        {
            int pos = fetched.Keys[i];
            if (pos >= end) break;
            if (at < pos) yield return new(at,pos-at);
            at = Math.Max(at,pos+fetched.Values[i].Length);
        }
        if (at < end) yield return new(at,end-at);
    }

    public void Fetch(int at, int count)
    {
        Cancellation.ThrowIfCancellationRequested();
        if (at < 0 || count <= 0 || count > Length - at)
            throw new InvalidDataException("Invalid linearized range.");
        int end = at + count;
        if (end <= initialBytes) return;
        at = Math.Max(at,initialBytes);
        if (Find(at,end-at) != null) return;
        if (prefixOnly) throw new NotSupportedException("Prefix-only preview.");
        int lo = UpperBound(at);
        if (lo > 0 && fetched.Keys[lo-1] + fetched.Values[lo-1].Length > at)
            at = fetched.Keys[--lo];
        int hi = lo, reused = 0;
        while (hi < fetched.Count && fetched.Keys[hi] < end)
        {
            reused += fetched.Values[hi].Length;
            end = Math.Max(end,fetched.Keys[hi]+fetched.Values[hi].Length);
            hi++;
        }
        if (end-at-reused > PdfFile.Limit-initialBytes-AdditionalBytes ||
            fetched.Count-(hi-lo)>=8192 || Requests>=65536)
            throw new NotSupportedException("Linearized range budget exceeded.");
        var bytes = new byte[end-at];
        int cursor = at;
        void Fill(int until)
        {
            if (cursor >= until) return;
            Cancellation.ThrowIfCancellationRequested();
            input.Position = start + cursor;
            input.ReadExactly(bytes.AsSpan(cursor-at,until-cursor));
            Requests++;
            AdditionalBytes += until-cursor;
        }
        for (int j=lo; j<hi; j++)
        {
            int position = fetched.Keys[j];
            Fill(position);
            fetched.Values[j].CopyTo(bytes,position-at);
            cursor = position + fetched.Values[j].Length;
        }
        Fill(end);
        for (int j=hi-1;j>=lo;j--) fetched.RemoveAt(j);
        fetched.Add(at,bytes);
    }

    public Lexer? Find(int at, int count = 1)
    {
        int i = UpperBound(at) - 1;
        if (i < 0) return null;
        int offset = at - fetched.Keys[i];
        var bytes = fetched.Values[i];
        return count <= bytes.Length - offset ? new Lexer(bytes, offset) : null;
    }
}

sealed partial class PdfFile
{
    Lexer ObjectLexer(int offset)
    {
        if (ranges == null || offset < data.Length) return Lex(data, offset);
        if ((ranges.FirstPageEnd == 0 || ranges.PriorLength>0 && offset>=ranges.PriorLength) &&
            ranges.Find(offset) is { } available)
        {
            available.Owner=this;
            return available;
        }
        if (!PhysicalEnds().Contains(offset) || offset >= FileLength)
            throw new InvalidDataException("Unindexed preview dependency.");
        int length = NextKnown(offset)-offset;
        ranges.Fetch(offset,length);
        var fresh=ranges.Find(offset,length) ?? throw new InvalidDataException("Unavailable preview dependency.");
        fresh.Owner=this;
        return fresh;
    }

    internal void ReadMainIndex(PdfLinearization header)
    {
        if (ranges == null || trailer.Get("Prev") is not double previous || !IntegerValue(trailer.Get("Prev")) ||
            previous < header.FirstPageEnd || previous >= FileLength)
            throw new InvalidDataException("Missing main cross-reference section.");
        ranges.Fetch((int)previous, FileLength - (int)previous);
        ReadIndex((int)previous);
        physicalEnds = null;
    }

    internal (Dict Dictionary, byte[] Bytes) ReadHint(PdfHintRange range)
    {
        if (ranges != null) PhysicalEnds().Add(range.Offset + range.Length);
        ranges?.Fetch(range.Offset, range.Length);
        var lex = ranges?.Find(range.Offset,range.Length) ?? ObjectLexer(range.Offset);
        lex.Owner = this;
        int start = lex.Position;
        int number = lex.Integer();
        if (!index.TryGetValue(number, out var address) || address != new Address(range.Offset, 0))
            throw new InvalidDataException("Hint offset does not match the cross-reference entry.");
        lex.Position = start;
        if (Indirect(lex, new(number, 0)) is not Dict { Stream: not null } dict ||
            !Validating && !lex.Take("endobj"u8) || lex.Position - start > range.Length)
            throw new InvalidDataException("Hint stream exceeds its declared range.");
        return (dict, Decode(dict));
    }

    internal void CheckHintGroup(int firstObject, int count, int offset, int length)
    {
        if (firstObject <= 0 || count <= 0 || count > 2_000_000 || firstObject > int.MaxValue - count ||
            offset < 0 || length <= 0 || length > FileLength - offset)
            throw new InvalidDataException("Invalid linearization group bounds.");
        if (firstObject < mainRows && count <= mainRows-firstObject && !index.ContainsKey(firstObject)) return;
        if (!index.TryGetValue(firstObject, out var entry) ||
            entry.Container > 0 && !index.TryGetValue(entry.Container, out entry) ||
            entry.Offset < offset || entry.Offset - offset >= length)
            throw new InvalidDataException("Hinted object is outside its indexed range.");
    }

    internal void FetchHintGroup(PdfHintGroup group)
    {
        ranges!.Fetch(group.Offset, group.Length);
    }
}

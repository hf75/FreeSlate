using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfLinearRequest(int Offset, int Length, string Purpose, int? SharedGroup = null);
public sealed record PdfLinearLink(IReadOnlyList<double> Rect, int Page);
public sealed record PdfLinearBead(int ObjectNumber, IReadOnlyList<double> Rect, int? Next, int? Previous,
    int? NextPage, int? PreviousPage);
public sealed record PdfLinearProgress(int Page, string Stage, int BytesRead,
    IReadOnlyList<PdfLinearLink> Links, IReadOnlyList<PdfLinearBead> Beads, PdfPageResult? Drawing);

public sealed partial class PdfDocument
{
    /// <summary>Open a reusable seekable view over an immutable linearized input.
    /// The caller retains the stream. A null result requests an ordinary full open.</summary>
    public static PdfLinearizedSession? TryOpenLinearized(Stream input, string? password = null,
        CancellationToken cancellationToken = default) => OpenLinearized(input,password,cancellationToken,false);

    static PdfLinearizedSession? OpenLinearized(Stream input,string? password,CancellationToken cancellationToken,bool revised)
    {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead || !input.CanSeek) return null;
        long start = input.Position;
        try
        {
            long length = input.Length-start;
            if (length is <= 0 or > int.MaxValue) return null;
            cancellationToken.ThrowIfCancellationRequested();
            var header = LinearPrefix(input,length,cancellationToken,out var prefix,out int index,out int requestCount,revised);
            if (header == null) return null;
            int extra=Math.Max(0,prefix.Length-header.FileLength);
            if (extra!=0) Array.Resize(ref prefix,header.FileLength);
            void Extend(int n)
            {
                if (n <= prefix.Length) return;
                if (n > header.FirstPageEnd || n > PdfFile.Limit)
                    throw new InvalidDataException("Linearized prefix limit.");
                int old = prefix.Length;
                Array.Resize(ref prefix,n);
                cancellationToken.ThrowIfCancellationRequested();
                input.ReadExactly(prefix.AsSpan(old));
                requestCount++;
            }

            // The first table identifies the byte just after its own
            // trailer. Stop there so a jump to page N need not fetch the
            // (potentially large) content streams of the initial page.
            int boundary = header.FirstPageEnd;
            var front = new Lexer(prefix,index);
            front.Skip();
            int frontIndex=front.Position;
            if (front.Take("xref"u8))
            {
                front.Integer();
                int count = front.Integer();
                if (count < 2 || count > 2000000) return null;
                front.Skip();
                int rows = front.Position;
                Extend(rows+20*count);
                var fields = new Lexer(prefix,rows);
                for (int i=0;i<count;i++)
                {
                    fields.Position = rows+20*i;
                    int at = fields.Integer();
                    if (at > rows && at < boundary) boundary = at;
                }
            }
            Extend(boundary);
            byte[] leading = boundary == prefix.Length ? prefix : prefix[..boundary];
            var ranges = new LinearizedInput(input,start+header.HeaderByteOffset,header.FileLength,boundary,false,
                header.FirstPageEnd, boundary < prefix.Length ? prefix[boundary..] : null) { Cancellation=cancellationToken };
            var source = new PdfFile(leading,password,null,index,ranges:ranges);
            if (!source.LinearPointerPlausible(header)) return null;
            if (!source.AccessRights.CanCopy) throw new UnauthorizedAccessException("PDF permissions prohibit content extraction.");
            source.PrepareLinearIndex(header);
            var hints = new LinearizationHints(source,header).Read();
            return new(input,source,ranges,header,hints,header.HeaderByteOffset+boundary+extra,requestCount) {FrontIndex=frontIndex};
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or EndOfStreamException or OverflowException)
        {
            return null;
        }
        finally { input.Position = start; }
    }

    internal static PdfPageResult DrawLinearPage(PdfFile source,int obj,int number,int? fragments=null)
    {
        using var doc = new PdfDocument(source,obj);
        doc.CheckExtraction();
        var page = doc.Page(1);
        if (fragments is not int count) return doc.RenderPage(page,number,true);
        // Keep the original dictionaries intact. Each frame gets its own
        // text state, clip stack and font cache so the full pass can use
        // newly arrived font programs and repaint in PDF order.
        var copy = new Dict { Number=page.Page.Number };
        foreach (var (key,value) in page.Page)
            if (key!="Annots") copy[key]=value;
        if (source.Resolve(copy.Get("Contents")) is object?[] items)
            copy["Contents"]=items.Take(count).ToArray();
        return doc.RenderPage(page with { Page=copy },number,true,progressive:true);
    }
}

/// <summary>Annex G access for a single immutable seekable input. Calls are
/// synchronous and non-reentrant. Coordinates of early links and beads use
/// PDF default user space. Page numbers are one-based. Does not open URLs.</summary>
public sealed partial class PdfLinearizedSession : IDisposable
{
    readonly Stream input;
    readonly PdfFile source;
    readonly LinearizedInput ranges;
    readonly PdfLinearizationHints hints;
    readonly int initial, initialRequests;
    readonly PdfPageHint[] groups;
    bool disposed, busy;
    public PdfLinearization Header { get; }
    public int BytesRead => initial+ranges.AdditionalBytes;
    public int RangeRequests => initialRequests+ranges.Requests;

    internal PdfLinearizedSession(Stream input,PdfFile source,LinearizedInput ranges,
        PdfLinearization header,PdfLinearizationHints hints,int initial,int requests)
    {
        (this.input,this.source,this.ranges,Header,this.hints,this.initial,initialRequests) =
            (input,source,ranges,header,hints,initial,requests);
        groups = hints.Pages.OrderBy(p=>p.Group.FirstObject).ToArray();
    }

    PdfPageHint Page(int number)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (number<1 || number>hints.Pages.Count) throw new ArgumentOutOfRangeException(nameof(number));
        return hints.Pages[number-1];
    }

    T Access<T>(Func<T> action,CancellationToken token)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (busy) throw new InvalidOperationException("A linearized read is already in progress.");
        if (!ranges.Unchanged) throw new InvalidDataException("Linearized input length changed. Reopen the document.");
        long pos = input.Position;
        busy = true;
        try
        {
            ranges.Cancellation=token;
            token.ThrowIfCancellationRequested();
            return action();
        }
        finally
        {
            ranges.Cancellation=default;
            busy=false;
            input.Position=pos;
        }
    }

    /// <summary>Uncached ranges from the original stream position, including
    /// any enclosing bytes. Untabled dependencies can cause further reads.</summary>
    public IReadOnlyList<PdfLinearRequest> Plan(int pageNumber) => PlanRanges(pageNumber,Header.HeaderByteOffset);

    IReadOnlyList<PdfLinearRequest> PlanRanges(int pageNumber,int origin)
    {
        var page = Page(pageNumber);
        var group = page.Group;
        var result = new List<PdfLinearRequest>();
        void Add(int pos,int length,string purpose,int? id=null)
        {
            foreach (var r in ranges.Missing(pos,length))
                result.Add(new(origin+r.Offset,r.Length,purpose,id));
        }
        void Index(PdfHintGroup g,int? id=null)
        {
            if (source.LinearIndexRange(g) is { } rows) Add(rows.Offset,rows.Length,"Index",id);
        }
        Index(group);
        var resources = group.SharedIds.Select((id,i)=>(Id:id,N:page.Numerators[i])).OrderBy(t=>t.N).DistinctBy(t=>t.Id).ToArray();
        foreach (var t in resources) Index(hints.SharedGroups[t.Id],t.Id);
        long denominator = hints.Denominator;
        int next = group.Offset, end = group.Offset+group.Length;
        foreach (var t in resources)
        {
            // d means after content and before trailing images. d+1 and
            // above identify dependencies needed after those objects.
            int position = t.N > denominator ? end :
                group.Offset+page.ContentOffset+(int)(t.N* (long)page.ContentLength/Math.Max(1L,denominator));
            if (position>next) Add(next,position-next,"Page");
            next = Math.Max(next,position);
            var shared = hints.SharedGroups[t.Id];
            Add(shared.Offset,shared.Length,"Shared",t.Id);
        }
        if (next<end) Add(next,end-next,"Page");
        return result;
    }

    /// <summary>Read the page, with optional early navigation and partial
    /// drawings. Only the return value represents the final paint order.</summary>
    public PdfPagePreview ReadPage(int pageNumber, Action<PdfLinearProgress>? progress=null,
        CancellationToken cancellationToken=default) => Access(() =>
    {
        var page = Page(pageNumber);
        var group = page.Group;
        source.PrepareLinearGroup(group);
        foreach (int id in group.SharedIds.Distinct())
            source.PrepareLinearGroup(hints.SharedGroups[id]);
        if (progress != null)
            Progress(pageNumber,group,progress,cancellationToken);
        foreach (var request in PlanRanges(pageNumber,0)) ranges.Fetch(request.Offset,request.Length);
        // Reunite split portions before lexing. Bytes already fetched are
        // copied from the sparse cache, never requested again.
        source.FetchHintGroup(group);
        foreach (int id in group.SharedIds.Distinct())
            source.FetchHintGroup(hints.SharedGroups[id]);
        cancellationToken.ThrowIfCancellationRequested();
        var result = PdfDocument.DrawLinearPage(source,group.FirstObject,pageNumber);
        return new PdfPagePreview(Header,BytesRead,result,source.Warnings.ToArray());
    },cancellationToken);

    public void Dispose()
    {
        if (busy) throw new InvalidOperationException("Cannot dispose during a linearized read.");
        disposed=true;
    }
}

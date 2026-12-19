using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Impact on the original Annex F hint groups. Affected pages are
/// original one-based page numbers. Changes to a page tree or other objects
/// outside these groups can affect more pages. All drawing uses the new tree.</summary>
public sealed record PdfLinearizedUpdate(int AppendedLength, int Revisions, IReadOnlyList<int> ChangedObjects,
    IReadOnlyList<int> ChangedHintPages, bool FirstPageAffected, bool PageOrderChanged,
    IReadOnlyList<string> ChangedDocumentGroups, IReadOnlyList<int> ChangedThumbnailPages,
    IReadOnlyList<int> ChangedEmbeddedFiles, bool HintStreamsChanged);

public sealed partial class PdfDocument
{
    /// <summary>Annex G.7. Read the appended bytes as a unit and re-index
    /// the current pages of a previously linearized, unprotected document.
    /// Null requests ordinary full input. Keep the underlying bytes immutable.</summary>
    public static PdfRevisedLinearizedSession? TryOpenRevisedLinearized(Stream input, string? password=null,
        CancellationToken cancellationToken=default)
    {
        var original=OpenLinearized(input,password,cancellationToken,true);
        if (original==null) return null;
        long pos=input.Position;
        try
        {
            return original.OpenRevision();
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or EndOfStreamException or OverflowException)
        {
            original.Dispose();
            return null;
        }
        finally { input.Position=pos; }
    }

    internal static PdfDocument OpenUpdatedTree(PdfFile file) => new(file);

    internal bool SamePageOrder(PdfLinearizationHints hints) =>
        pages.Select(p=>p.Page.Number).SequenceEqual(hints.Pages.Select(p=>(int?)p.Group.FirstObject));
}

public sealed partial class PdfLinearizedSession
{
    internal int FrontIndex { get; init; }

    internal PdfRevisedLinearizedSession OpenRevision()
    {
        var (updated,revisions,changes,offsets)=source.ApplyLinearUpdate(Header,FrontIndex);
        bool InRange(int at,int length)
        {
            int i=Array.BinarySearch(offsets,at);
            return i>=0 || ~i<offsets.Length && offsets[~i]<at+length;
        }
        bool Changed(PdfHintGroup g) => InRange(g.Offset,g.Length);
        var shared=hints.SharedGroups.Select(Changed).ToArray();
        bool Affected(PdfHintGroup g) => Changed(g) || g.SharedIds.Any(id=>shared[id]);
        int[] affected=hints.Pages.Where(p=>Affected(p.Group)).Select(p=>p.Page).ToArray();
        string[] groups=hints.DocumentGroups.Where(pair=>Affected(pair.Value)).Select(pair=>pair.Key).ToArray();
        bool thumbnailGroup=groups.Contains("T");
        int[] thumbs=hints.Thumbnails.Where(t=>thumbnailGroup || Affected(t.Group)).Select(t=>t.Page).ToArray();
        int[] files=hints.EmbeddedFiles.Where(f=>f.Group!=null && Changed(f.Group) ||
            f.SharedIds.Any(id=>shared[id]) || Array.BinarySearch(changes,f.StreamObject)>=0)
            .Select(f=>f.StreamObject).ToArray();
        bool streams=Header.HintStreams.Any(h=>InRange(h.Offset,h.Length));
        ranges.Cancellation.ThrowIfCancellationRequested();
        var doc=PdfDocument.OpenUpdatedTree(updated);
        var update=new PdfLinearizedUpdate(ranges.Length-Header.FileLength,revisions,changes,affected,
            affected.Contains(Header.FirstPage),!doc.SamePageOrder(hints),groups,thumbs,files,streams);
        return new(this,doc,update);
    }

    internal PdfPageResult ReadUpdated(PdfDocument active,int page,CancellationToken token) =>
        Access(()=>active.ReadPage(page),token);
}

/// <summary>Current page access after an incremental update. Synchronous,
/// non-reentrant. Disposing this view leaves the caller's stream open.</summary>
public sealed class PdfRevisedLinearizedSession : IDisposable
{
    readonly PdfLinearizedSession original;
    readonly PdfDocument active;

    internal PdfRevisedLinearizedSession(PdfLinearizedSession original,PdfDocument active,PdfLinearizedUpdate update) =>
        (this.original,this.active,Update)=(original,active,update);

    public PdfLinearization OriginalHeader => original.Header;
    public PdfLinearizedUpdate Update { get; }
    public int PageCount => active.PageCount;
    public int BytesRead => original.BytesRead;
    public int RangeRequests => original.RangeRequests;
    public IReadOnlyCollection<string> Warnings => active.Warnings;

    public PdfPageResult ReadPage(int page, CancellationToken cancellationToken=default) =>
        original.ReadUpdated(active,page,cancellationToken);

    public void Dispose()
    {
        original.Dispose();
        active.Dispose();
    }
}

namespace FreeSlate;

/// <summary>Local host for a user-triggered slideshow. Only Allow sees an
/// action before the script is decoded. The host is responsible for sandboxing
/// untrusted input. The PDF reader does not interpret, launch or fetch it.</summary>
public interface IPdfSlideShowHost
{
    bool Allow(PdfActionNotice action);
    string? Select(PdfActionRequest script,IReadOnlyList<PdfAlternatePresentation> presentations);
    bool Start(PdfSlideShowContent content);
}

/// <summary>During Start, read resources in one presentation by their exact
/// virtual names. A host that needs them later can keep the returned copies.</summary>
public sealed class PdfSlideShowContent
{
    readonly PdfDocument document;
    readonly int index;
    readonly CancellationToken token;
    long remaining=64L*1024*1024;
    int calls=0;
    bool closed;

    public PdfAlternatePresentation Presentation { get; }
    public ReadOnlyMemory<byte> Root { get; }
    public Rendering.PageScene? RootScene { get; }

    internal PdfSlideShowContent(PdfDocument source,int presentation,CancellationToken cancel)
    {
        (document,index,token)=(source,presentation,cancel);
        Presentation=source.AlternatePresentations[presentation];
        if (Presentation.Root is { Type:"XObject",Format:"Image" or "Form" })
            RootScene=Scene(Presentation.StartResource);
        else Root=Read(Presentation.StartResource);
    }

    void Check(string name)
    {
        ObjectDisposedException.ThrowIf(closed,this);
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(name);
        if (++calls>1024) throw new InvalidDataException("Slideshow resource count limit.");
        if (Presentation.Find(name)<0) throw new KeyNotFoundException("Missing slideshow resource.");
    }

    public ReadOnlyMemory<byte> Read(string name)
    {
        Check(name);
        return document.ReadSlidePayload(index,name,ref remaining);
    }

    public Rendering.PageScene Scene(string name)
    {
        Check(name);
        return document.ReadSlideScene(index,name);
    }

    internal void Close() => closed=true;
}

public sealed partial class PdfDocument
{
    /// <summary>Run the standard action chain for a user activation, down or up
    /// event on a widget. A slideshow host can accept JavaScript actions only.
    /// No document-open action or page event invokes this API automatically.</summary>
    public PdfActionResult DispatchSlideShow(int page,int annotationIndex,string trigger,
        IPdfSlideShowHost host,CancellationToken token=default)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(host);
        token.ThrowIfCancellationRequested();
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (trigger is not ("A" or "D" or "U")) throw new ArgumentException("Expected a user activation.",nameof(trigger));
        var entries=file.Array(Page(page).Page.Get("Annots"));
        if ((uint)annotationIndex>=entries.Length || file.Dictionary(entries[annotationIndex]) is not { } target ||
            file.Name(target.Get("Subtype"))!="Widget")
            throw new ArgumentException("Expected an interactive widget.",nameof(annotationIndex));
        // Suppress the request before a script is offered or decoded, even
        // when a caller supplies a widget index directly.
        if (file.IgnoreLegacyFormsAndMedia) return new(null,[],["SlideShow"],[]);
        return DispatchAction(page,annotationIndex,trigger,new SlideActions(this,host,token),token);
    }

    internal Rendering.PageScene ReadSlideScene(int index,string name)
    {
        var stream=SlideResource(index,name);
        if (file.ExternalData(stream)) throw new NotSupportedException("A local slideshow image is required.");
        return MediaArtwork(stream,1);
    }

    internal ReadOnlyMemory<byte> ReadSlidePayload(int index,string name,ref long remaining)
    {
        var stream=SlideResource(index,name);
        if (file.ExternalData(stream)) throw new NotSupportedException("A local slideshow resource is required.");
        var bytes=DecodeMedia(stream);
        if ((remaining-=bytes.Length)<0) throw new InvalidDataException("Slideshow resource size limit.");
        return bytes.ToArray();
    }

    sealed class SlideActions(PdfDocument document,IPdfSlideShowHost host,CancellationToken token) : IPdfActionHost
    {
        public bool Allow(PdfActionNotice action) => action.Type=="JavaScript" && host.Allow(action);
        public bool Handle(PdfActionRequest request)
        {
            if (request.Action.Type!="JavaScript" || request.Script==null) return false;
            token.ThrowIfCancellationRequested();
            var items=document.AlternatePresentations;
            var name=host.Select(request,items);
            if (name==null) return false;
            int index=-1;
            for (int i=0;i<items.Count;i++)
            {
                if (items[i].Name!=name) continue;
                if (index>=0) return false;
                index=i;
            }
            if (index<0 || items[index].Root is not { Local:true }) return false;
            var content=new PdfSlideShowContent(document,index,token);
            try { return host.Start(content); }
            finally { content.Close(); }
        }
    }
}

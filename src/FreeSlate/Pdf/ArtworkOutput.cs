namespace FreeSlate;

public sealed partial class PdfDocument
{
    HashSet<PdfArtworkSession>? outputArtwork;

    /// <summary>Report a single current page and the full set of pages visible
    /// in this document's viewport. Use null when no page is open. Presentation
    /// still requires the page-activation grant on each individual session.</summary>
    public void NotifyArtworkPages(int? currentPage, IReadOnlyCollection<int> visiblePages)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(visiblePages);
        if (currentPage is int page && (page<1 || page>PageCount))
            throw new ArgumentOutOfRangeException(nameof(currentPage));
        var visible=new HashSet<int>();
        foreach (int i in visiblePages)
        {
            if (i<1 || i>PageCount) throw new ArgumentOutOfRangeException(nameof(visiblePages));
            visible.Add(i);
        }
        // Notify the old page first so a PC request takes effect before PO.
        foreach (var session in artworkSessions.OrderBy(s=>Media[s.Artwork.MediaIndex].Page==currentPage).ToArray())
        {
            if (!artworkSessions.Contains(session)) continue;
            int number=Media[session.Artwork.MediaIndex].Page;
            session.NotifyPage(number==currentPage,visible.Contains(number));
        }
        foreach (var session in richSessions.OrderBy(s=>Media[s.MediaIndex].Page==currentPage).ToArray())
        {
            if (!richSessions.Contains(session)) continue;
            int number=Media[session.MediaIndex].Page;
            session.NotifyPage(number==currentPage,visible.Contains(number));
        }
    }

    /// <summary>Read a 3D or RichMedia annotation's registration in model
    /// coordinates. Direct annotation dictionaries do not need an object number.</summary>
    public PdfMapRegistration? ArtworkMap(int mediaIndex)
    {
        CheckExtraction();
        if (Media[mediaIndex].Type is not ("3D" or "RichMedia"))
            throw new ArgumentException("Expected 3D or RichMedia.",nameof(mediaIndex));
        return file.ReadMap(MediaOwner(mediaIndex),true);
    }

    /// <summary>Explicitly allow non-interactive 3D activation on a printed
    /// page. PO and PV use the initial view at the first keyframe. XA uses the
    /// normal appearance. No running instance, script or custom decoder is used.</summary>
    public PdfPageResult ReadArtworkOutputPage(int number)
    {
        CheckExtraction();
        if (!AccessRights.CanPrint) throw new UnauthorizedAccessException("PDF permissions prohibit printing.");
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (number<1 || number>PageCount) throw new ArgumentOutOfRangeException(nameof(number));
        if (outputArtwork!=null) throw new InvalidOperationException("Nested 3D output.");
        outputArtwork=[];
        try
        {
            long remaining=512L*1024*1024;
            int count=0;
            for (int i=0;i<Media.Count;i++)
            {
                var item=Media[i];
                if (item.Page!=number || item.Type!="3D") continue;
                var owner=MediaOwner(i);
                if (((int)file.Num(owner.Get("F")) & 6)!=4 ||
                    file.Name(file.Dictionary(owner.Get("3DA"))?.Get("A")) is not ("PO" or "PV")) continue;
                if (++count>64) throw new InvalidDataException("3D output annotation limit.");
                try
                {
                    var art=Artwork(i) with { OnActivate="I" };
                    var state=new ArtworkInstance();
                    var session=new PdfArtworkSession(this,art,state,false,null) { StaticOutput=true };
                    state.Sessions.Add(session);
                    outputArtwork.Add(session);
                    session.Activate();
                    foreach (var part in session.Model!.Parts)
                    {
                        remaining-=512L+128L*part.Frames.Count;
                        foreach (var mesh in part.Meshes)
                        {
                            remaining-=128L*mesh.Positions.Count+4L*mesh.Indices.Count+(mesh.Texture?.Rgba.Length??0);
                            foreach (var layer in mesh.Layers)
                                remaining-=24L*layer.Coordinates.Count+layer.Texture.Rgba.Length;
                        }
                    }
                }
                catch (Exception ex) when (ex is NotSupportedException or InvalidDataException)
                {
                    file.Warnings.Add("3D output uses the normal appearance because the model could not be loaded.");
                }
                if (remaining<0) throw new InvalidDataException("3D output model limit.");
            }
            ArtworkComments();
            return DisplayPageForUsage(number,"Print");
        }
        finally
        {
            foreach (var session in outputArtwork.ToArray()) session.Dispose();
            outputArtwork=null;
            ArtworkComments();
        }
    }
}

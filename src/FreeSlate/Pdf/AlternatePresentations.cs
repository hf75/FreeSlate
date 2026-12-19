using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

/// <summary>One key in the flat, case-sensitive resource namespace of a 13.5 slideshow.
/// Names are UTF-8. An unavailable external resource is still listed.</summary>
public sealed record PdfSlideResource(string Name, string Type, string Format, int? ObjectNumber, bool Local);
public sealed record PdfAlternatePresentation(string Name, int? ObjectNumber, string StartResource,
    IReadOnlyList<PdfSlideResource> Resources)
{
    internal IReadOnlyList<Dict?> Sources { get; init; } = [];
    /// <summary>The exact resource designated as the presentation root.</summary>
    public PdfSlideResource? Root => Find(StartResource) is var i and >=0 ? Resources[i] : null;

    public int Find(string name)
    {
        for (int i = 0; i < Resources.Count; i++)
            if (Resources[i].Name == name) return i;
        return -1;
    }
}

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfAlternatePresentation>? alternatePresentations;
    static readonly UTF8Encoding SlideNames = new(false,true);

    /// <summary>Describe embedded slideshows. No presentation, host application or script starts.</summary>
    public IReadOnlyList<PdfAlternatePresentation> AlternatePresentations
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            if (file.IgnoreLegacyFormsAndMedia) return [];
            return alternatePresentations ??= ReadPresentations();
        }
    }

    Dict? LocalMediaFile(Dict? filespec)
    {
        var ef = file.Dictionary(filespec?.Get("EF"));
        foreach (string key in file.FileKeys(media: true))
            if (file.Dictionary(ef?.Get(key)) is { Stream:not null } d && file.DataAvailable(d))
                return d;
        return null;
    }

    IReadOnlyList<PdfAlternatePresentation> ReadPresentations()
    {
        int work = 250000;
        long bytes = 16 * 1024 * 1024;
        string ReadName(object? value)
        {
            if (value is not byte[] data || (bytes -= data.Length) < 0)
                throw new InvalidDataException("Invalid slideshow resource name or name size limit.");
            try { return SlideNames.GetString(data); }
            catch (DecoderFallbackException ex) { throw new InvalidDataException("Invalid slideshow resource UTF-8.",ex); }
        }
        var result = new List<PdfAlternatePresentation>();
        var names = file.Dictionary(file.Catalog.Get("Names"));
        foreach (var (key, value) in Pairs(names?.Get("AlternatePresentations"), "Names"))
        {
            if (value is not Dict { Stream:null } slide || file.Name(slide.Get("Type")) != "SlideShow" ||
                file.Name(slide.Get("Subtype")) != "Embedded")
                throw new InvalidDataException("Expected an embedded slideshow.");
            if (--work < 0) throw new InvalidDataException("Slideshow count limit.");
            var start = ReadName(file.Resolve(slide.Get("StartResource")));
            var used = new HashSet<string>(StringComparer.Ordinal);
            var resources = new List<PdfSlideResource>();
            var sources = new List<Dict?>();
            foreach (var (resource,entry) in Pairs(slide.Get("Resources"),"Names"))
            {
                if (--work < 0) throw new InvalidDataException("Slideshow resource count limit.");
                string label = ReadName(resource);
                if (!used.Add(label)) throw new InvalidDataException("Duplicate slideshow resource name.");
                if (entry is not Dict d || file.Name(d.Get("Type")) is not { Length:>0 } kind)
                    throw new InvalidDataException("Slideshow resource has no type.");
                var source = kind == "Filespec" ? LocalMediaFile(d) :
                    d.Stream != null && file.DataAvailable(d) ? d : null;
                string format = file.Name(source?.Get("Subtype"),file.Name(d.Get("Subtype")));
                sources.Add(source);
                resources.Add(new(label,kind,format,d.Number,source != null));
            }
            if (!used.Contains(start)) throw new InvalidDataException("Missing slideshow start resource.");
            result.Add(new(file.Text(key),slide.Number,start,resources.AsReadOnly()) { Sources = sources.AsReadOnly() });
        }
        return result.AsReadOnly();
    }

    Dict SlideResource(int presentation, string name)
    {
        CheckExtraction();
        var slide = AlternatePresentations[presentation];
        int i = slide.Find(name);
        if (i < 0) throw new KeyNotFoundException("Missing slideshow resource.");
        var stream = slide.Sources[i] ?? throw new NotSupportedException("Unavailable external slideshow resource.");
        CheckMediaGrant(stream);
        return stream;
    }

    /// <summary>Retrieve bytes from the slideshow by its exact virtual name. Even a name
    /// that resembles a relative path is an opaque key. No filesystem lookup is attempted.</summary>
    public byte[] ReadSlideResource(int presentation, string name) =>
        DecodeMedia(SlideResource(presentation,name)).ToArray();

    public PageScene SlideResourceScene(int presentation, string name) =>
        MediaArtwork(SlideResource(presentation,name),1);

    /// <summary>Render a media form XObject independently of ordinary page content.</summary>
    public PageScene MediaFormScene(int index, int asset = 0)
    {
        CheckExtraction();
        var stream = MediaStream(index,asset);
        if (Media[index].Type != "Screen" || file.Name(stream.Get("Subtype")) != "Form")
            throw new ArgumentException("Expected a PDF media form.");
        CheckMediaGrant(stream);
        return MediaArtwork(stream,Media[index].Page);
    }

    PageScene MediaArtwork(Dict stream, int pageNumber)
    {
        if (file.Resolve(stream.Get("Type")) is not (null or "XObject") || stream.Stream == null || !file.DataAvailable(stream))
            throw new InvalidDataException("Expected a local media XObject.");
        double width, height;
        if (file.Name(stream.Get("Subtype")) == "Image")
        {
            width = file.Num(stream.Get("Width"));
            height = file.Num(stream.Get("Height"));
        }
        else if (file.Name(stream.Get("Subtype")) == "Form" &&
            file.Rectangle(stream.Get("BBox")) is [var x, var y, var r, var t])
        {
            width = r-x;
            height = t-y;
            if (file.Numbers(stream.Get("Matrix")) is [var a,var b,var c,var d,_,_])
                (width,height) = (Math.Abs(a*width)+Math.Abs(c*height),Math.Abs(b*width)+Math.Abs(d*height));
        }
        else throw new NotSupportedException("Unsupported media XObject.");
        if (!(width is > 0 and <= 1e6 && height is > 0 and <= 1e6))
            throw new InvalidDataException("Invalid media bounds.");
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        double[] crop = [0,0,width,height];
        var page = new PdfPage(new(), Page(pageNumber).Resources,width,height,new Matrix(1,0,0,-1,0,height),
            crop,crop,0);
        return new Interpreter(file,fonts,hidden,page,_ => null)
        {
            Artwork = stream, ShadingDpi = ShadingDpi, SelectedOutputIntent = OutputIntentIndex, ProofProfile = ProofProfile,
            LayerUsage = activeLayerUsage, ViewZoom = viewZoom, UseInkMixingHints = UseInkMixingHints
        }.Render(pageNumber).Scene;
    }
}

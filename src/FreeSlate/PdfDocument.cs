using System.Text;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed class PdfPasswordException() : UnauthorizedAccessException("A valid PDF password is required.");

/// <summary>A static PDF import. Pages are one-based. A scene owns its vector data and outlives the document.
/// Use one document per thread. Opening a document never dispatches actions, scripts or external content.</summary>
public sealed partial class PdfDocument : IDisposable
{
    readonly PdfFile file;
    readonly List<PdfPage> pages = [];
    readonly Dictionary<Dict, int> numbers = [];
    readonly Dictionary<Dict, PdfFont> fonts = [];
    readonly Dictionary<(string Key, bool Name), object?> destinations = [];
    readonly LayerVisibility hidden = new();
    readonly List<PdfBookmark> bookmarks = [];
    bool disposed;
    public string Version => file.Version;
    public int PageCount => pages.Count;
    public string Title => InfoOrXmp("Title");
    public string Author => InfoOrXmp("Author");
    public int? Permissions => file.Permissions;
    /// <summary>Requested resolution for complex shading rasters. Large surfaces are capped per page.</summary>
    public int ShadingDpi
    {
        get;
        set => field = value is >= 1 and <= 2400 ? value : throw new ArgumentOutOfRangeException(nameof(value));
    } = 144;
    /// <summary>Simulate DeviceN colourants on white paper using the declared mixing
    /// hints when each contributing ink has an individual definition.</summary>
    public bool UseInkMixingHints { get; set; }
    /// <summary>Optional local ICC device used for soft proofing page colours on the sRGB display.</summary>
    public PdfColorProfile? ProofProfile { get; set; }
    public IReadOnlyCollection<string> Warnings => file.Warnings;
    public IReadOnlyList<PdfBookmark> Bookmarks => bookmarks;

    public static PdfDocument Open(string path, string? password = null)
    {
        using var stream = File.OpenRead(path);
        return Open(stream, password);
    }

    /// <summary>Reads from the current position. The caller retains the stream.</summary>
    public static PdfDocument Open(Stream stream, string? password = null)
        => OpenCore(stream, password, null);

    /// <summary>Open a file encrypted for the supplied recipient. The caller owns the certificate
    /// and its RSA private key. The importer never searches a certificate store for identities.</summary>
    public static PdfDocument OpenWithCertificate(string path, X509Certificate2 certificate)
    {
        using var stream = File.OpenRead(path);
        return OpenWithCertificate(stream, certificate);
    }

    public static PdfDocument OpenWithCertificate(Stream stream, X509Certificate2 certificate)
    {
        ArgumentNullException.ThrowIfNull(certificate);
        return OpenCore(stream, null, certificate);
    }

    static PdfDocument OpenCore(Stream stream, string? password, X509Certificate2? certificate)
        => new PdfDocument(ReadSource(stream, password, certificate, null)).PrepareSignedHistory(password, certificate);

    static PdfFile ReadSource(Stream stream, string? password, X509Certificate2? certificate, PdfDiagnostics? diagnostics,
        Dictionary<Reference,ExternalInput>? external = null, PdfPrivateSecurityHandler? handler=null)
    {
        const int max = 256 * 1024 * 1024;
        if (stream.CanSeek)
        {
            long length = stream.Length - stream.Position;
            if (length > max && diagnostics != null) PdfFile.CheckClassicLength(stream,length,diagnostics);
            if (length is < 0 or > max) throw new InvalidDataException("PDF file size limit.");
            var bytes = new byte[(int)length];
            stream.ReadExactly(bytes);
            return new PdfFile(bytes, password, certificate, diagnostics: diagnostics, external: external,handler:handler);
        }
        using var buffer = new MemoryStream();
        var block = new byte[65536];
        int n;
        while ((n = stream.Read(block)) != 0)
        {
            if (buffer.Length + n > max) throw new InvalidDataException("PDF file size limit.");
            buffer.Write(block, 0, n);
        }
        return new PdfFile(buffer.ToArray(), password, certificate, diagnostics: diagnostics, external: external,handler:handler);
    }

    readonly record struct InheritedPage(Dict Resources, double[] Media, double[] Crop, int Rotation);

    PdfDocument(PdfFile source, int? previewObject = null, bool initializeXfa = true)
    {
        file = source;
        if (file.Validating) file.CheckPageTree();
        var seen = new HashSet<Dict>();
        InheritedPage Enter(object? node, Dict d, Dict? parent, object?[]? kids, InheritedPage from)
        {
            var (resources, media, crop, rotation) = from;
            resources = file.Dictionary(d.Get("Resources")) ?? resources;
            if (file.Rectangle(d.Get("MediaBox")) is { Length: 4 } m) media = m;
            if (file.Rectangle(d.Get("CropBox")) is { Length: 4 } c) crop = c;
            rotation = (int)file.Num(d.Get("Rotate"), rotation);
            if (kids != null) return new(resources, media, crop, rotation);
            if (file.Name(d.Get("Type")) != "Page" && !d.ContainsKey("Contents")) throw new InvalidDataException("Expected PDF page.");
            if (media.Length != 4) throw new InvalidDataException("Missing MediaBox.");
            bool hasCrop=crop.Length==4;
            if (!hasCrop) crop=media;
            int angle = (rotation % 360 + 360) % 360;
            var bounds=new PdfPageRectangle(Math.Max(media[0],crop[0]),Math.Max(media[1],crop[1]),
                Math.Min(media[2],crop[2]),Math.Min(media[3],crop[3]));
            var (w,h,map)=PageFrame(bounds,file.Num(d.Get("UserUnit"),1),angle);
            numbers[d] = pages.Count + 1;
            pages.Add(new(d, resources, w, h, map, media, crop, angle, HasCrop:hasCrop));
            return default;
        }
        object? root = previewObject is int first ? new Reference(first, 0) : file.Catalog.Get("Pages");
        file.WalkPageTree(root, new InheritedPage(new(), [], [], 0), Enter, seen:seen);
        if (previewObject != null)
        {
            if (pages.Count != 1) throw new InvalidDataException("Invalid first-page reference.");
            InitializeLayerConfigurations();
            return;
        }
        if (pages.Count == 0) throw new InvalidDataException("PDF contains no pages.");
        LoadDestinations();
        LoadOutline(seen);
        InitializeLayerConfigurations();
        if (initializeXfa && HasXfa) InitializeXfaLayout();
    }

    int? Destination(Dict d, int? number = null) => LinkDestination(d, number)?.Page;

    PdfPage Page(int number) => viewerFrame is { } frame ? PresentedPage(number,frame) : SourcePage(number);

    PdfPage SourcePage(int number)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (number < 1 || number > pages.Count) throw new ArgumentOutOfRangeException(nameof(number));
        return pages[number - 1];
    }

    public (double Width, double Height) Size(int number) => (Page(number).Width, Page(number).Height);
    public PageScene Scene(int number) => ReadPage(number).Scene;
    public string Text(int number) => ReadPage(number).Text;

    /// <summary>Render and extract in one pass. Text is in content stream order, without layout analysis.</summary>
    public PdfPageResult ReadPage(int number)
    {
        CheckExtraction();
        return DisplayPage(number);
    }

    // Only the native viewer, the permission-aware print path and the
    // renderer tests consume protected scenes. They contain reusable data.
    internal PdfPageResult DisplayPage(int number) => RenderPage(Page(number), number, false);

    internal PageScene HtmlPage(int number)
    {
        CheckExtraction();
        var scene = DisplayPage(number).Scene;
        // CSS implements the PDF 2.0 endpoint rule. Only pages with the
        // earlier active modes need a second, component-preserving replay.
        return scene.Items.OfType<VectorCanvas>().Any(x => x.ModernBlendEndpoints == false)
            ? RenderPage(Page(number),number,false,forHtml:true).Scene : scene;
    }

    /// <summary>A page as the picture it is in another document: without the annotations, which are for who reads the file itself.</summary>
    internal PageScene PagePicture(int number)
    {
        CheckExtraction();
        return RenderPage(Page(number), number, false, forHtml: true, annotated: false).Scene;
    }

    PdfPageResult RenderPage(PdfPage page, int number, bool preview, PrintDevice? device = null, PaintSelection? selection = null,
        TextRangeMap? textAreas = null, bool progressive = false,
        List<PdfGroupBlendingSpace>? groupTrace = null, CancellationToken traceToken = default, ReferenceView? references = null,
        LayerVisibility? initialLayers = null,string? layerEvent = null, bool forHtml = false, bool annotated = true)
    {
        if (!file.Validating) RequirePresentation();
        return new Interpreter(file, references == null ? fonts : [], initialLayers ?? hidden, page, d => preview ? null : ViewTarget(LinkDestination(d,number)))
        {
            ReferenceView=references, Progressive=progressive, GroupTrace=groupTrace, TraceToken=traceToken, SuppressAnnotations = !annotated,
            TextAreas = textAreas, Selection = selection, Device = device, SelectedOutputIntent = OutputIntentIndex, ProofProfile = device == null ? ProofProfile : null, UseInkMixingHints = UseInkMixingHints, XfaLookup = HasXfa ? XfaValue : null,
            WidgetOverrides = widgetOverrides,
            ShadingDpi = ShadingDpi,
            LayerUsage = layerEvent ?? activeLayerUsage,
            ViewZoom = viewZoom
        }.Render(number,forHtml);
    }

    public void Dispose()
    {
        if (disposed) return;
        disposed = true;
        CloseMedia();
        widgetOverrides.Clear();
        fieldChanges.Clear();
        foreach (var font in fonts.Values) font.Dispose();
        fonts.Clear();
    }
}

public sealed record PdfAnnotation(string Type, string Contents, string? Target, string? Field, string? Value);
/// <summary>Origin of a glyph's character data before span replacements.
/// EmbeddedMap and Recovery are best-effort readings outside the explicit
/// mapping methods of 9.10.2. Generated labels have no PDF character code.</summary>
public enum PdfUnicodeSource { Generated, Unresolved, ToUnicode, GlyphName, CharacterCollection, EmbeddedMap, Recovery }

public sealed record PdfGlyph(string Text, uint Id, double X, double Y)
{
    public PdfFontCharacteristics? Font { get; init; }
    /// <summary>Transformed em height in page points. Zero for a collapsed em.</summary>
    public double FontSize { get; init; }
    /// <summary>How far the glyph itself takes the pen, in page points: along the line and, where that is turned, down the
    /// page. The room a document adds between characters and words is not in it.</summary>
    public double AdvanceX { get; init; }
    /// <inheritdoc cref="AdvanceX"/>
    public double AdvanceY { get; init; }
    public PdfUnicodeSource UnicodeSource { get; init; }
    public uint CharacterCode { get; init; }
    public int CodeLength { get; init; }
}
public sealed record PdfPageResult(PageScene Scene, string Text, IReadOnlyList<PdfGlyph> Glyphs, IReadOnlyList<PdfAnnotation> Annotations)
{
    internal IReadOnlyList<PdfTextLanguageRange>? SemanticLanguages { get; init; }
    internal IReadOnlyList<PdfTextLanguageRange>? ExpandedLanguages { get; init; }
    internal string? SemanticText { get; init; }
    internal string? ExpandedText { get; init; }
    internal IReadOnlyDictionary<(Dict? Stream,int Id),(MarkedText Normal,MarkedText Expanded)> AlternateSpans { get; init; }
        = new Dictionary<(Dict?,int),(MarkedText,MarkedText)>();
    public IReadOnlyDictionary<int, string> MarkedContent { get; init; } = new Dictionary<int, string>();
    internal IReadOnlyDictionary<(Dict Stream, int Id), string> FormContent { get; init; } = new Dictionary<(Dict, int), string>();
}

public static class PdfConverter
{
    public static IReadOnlyList<PageScene> ToScenes(string path, string? password = null)
    {
        using var pdf = PdfDocument.Open(path, password);
        return ToScenes(pdf);
    }

    public static IReadOnlyList<PageScene> ToScenes(PdfDocument pdf) =>
        Enumerable.Range(1, pdf.PageCount).Select(pdf.Scene).ToArray();

    public static string ToHtml(string path, string? password = null)
    {
        using var pdf = PdfDocument.Open(path, password);
        return ToHtml(pdf);
    }

    public static string ToHtml(PdfDocument pdf, int? page = null) => ToHtml(pdf,page,null);

    internal static string ToHtml(PdfDocument pdf,int? page,Func<PageScene,PdfViewBox>? measure)
    {
        pdf.CheckExtraction();
        var html = new StringBuilder("<!doctype html><html><head><meta charset=\"utf-8\"><title>")
            .Append(System.Net.WebUtility.HtmlEncode(pdf.Title))
            .Append("""
                </title><style>
                *{box-sizing:border-box}html,body{margin:0;padding:0;background:#eee}
                .page{position:relative;overflow:hidden;background:white;margin:16px auto}
                .page:only-child{margin:0}a{cursor:pointer}
                @media print{body{background:white}.page{margin:0;break-after:page}.page:last-child{break-after:auto}}
                """);
        int first = page ?? 1, last = page ?? pdf.PageCount;
        for (int n = first; n <= last; n++)
        {
            var (width, height) = pdf.Size(n);
            html.Append(FormattableString.Invariant($"@page pdf{n}{{size:{width}pt {height}pt;margin:0}}.pdf{n}{{page:pdf{n}}}"));
        }
        html.Append("</style></head><body><main class=\"document\">");
        for (int n = first; n <= last; n++)
        {
            var scene = pdf.HtmlPage(n);
            html.Append(HtmlScene.Page(scene,measure?.Invoke(scene)));
        }
        return html.Append("</main></body></html>").ToString();
    }

    public static void ToFile(string input, string output, string? password = null)
    {
        if (Path.GetFullPath(input).Equals(Path.GetFullPath(output),
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            throw new IOException("The HTML output must differ from the source PDF.");
        File.WriteAllText(output, ToHtml(input, password), new UTF8Encoding(false));
    }
}

using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>What a scene held that the Skia backend did not draw, or drew more simply, counted while drawing.</summary>
public sealed class SkiaStatistics
{
    /// <summary>Items still held as their HTML (MarkupItem), not drawn; their SVG is drawn as SvgDrawing reads it.</summary>
    public int Markup { get; set; }

    /// <summary>Effects drawn without them: a picture's recoloring.</summary>
    public int Effects { get; set; }

    /// <summary>Pictures not drawn: formats neither Skia nor SvgDrawing reads.</summary>
    public int Pictures { get; set; }

    /// <summary>Paints drawn in one color: gradients and outlines of text.</summary>
    public int Paints { get; set; }

    /// <summary>Links and bookmarks a PDF was written without, because it is larger than 512 MiB.</summary>
    public int Links { get; set; }

    /// <summary>PDF files written without tags, for the same reason or because their documents have too many parts.</summary>
    public int Tags { get; set; }

    public void Add(SkiaStatistics other)
    {
        Markup += other.Markup;
        Effects += other.Effects;
        Pictures += other.Pictures;
        Paints += other.Paints;
        Links += other.Links;
        Tags += other.Tags;
    }
}

/// <summary>
/// Draws scenes (see PageScene) with Skia (catalog: engine.output): a page on a canvas in CSS pixels (96 an inch), as
/// the HTML backend's page is, the Word engine's items in points and the DrawingML renderer's in pixels; text from its
/// glyphs' outlines, as the HTML draws glyphs of outlines; effects through image filters as SVG's filters draw them.
/// What the scene still holds as markup is not drawn, and some paints are drawn more simply (see SkiaStatistics).
/// </summary>
public static partial class SkiaScene
{
    const double PxPerPt = 96.0 / 72.0;

    static float Px(double points) => (float)(points * PxPerPt);

    /// <summary>
    /// A page drawn on a canvas whose units are CSS pixels from the page's top left, its paper white; with
    /// <paramref name="links"/>, where the page's links stand in those units and what they lead to (LinkItem.Target);
    /// with <paramref name="places"/>, the places of its lines with what maps their points onto the page (see TextPlaces).
    /// </summary>
    /// <param name="vector">Whether the canvas keeps vectors and pictures as they are (a PDF's): its pictures are then
    /// not evened for pixels (see SvgDrawing.Evened).</param>
    /// <param name="pictureScale">For a screen (a recording a viewer plays at a zoom of its own): the pixels a unit of the
    /// canvas its raster pictures are decoded for, each decoded once at about that size (at most its own) and kept among
    /// the pictures shown (see ShownPictures); by default a picture is drawn from its own pixels, which Skia decodes
    /// whenever it draws it and its cache does not hold them.</param>
    public static void Draw(PageScene scene, SKCanvas canvas, SkiaStatistics? statistics = null, List<(SKRect Area, string Target)>? links = null,
        bool vector = false, List<(SKMatrix ToPage, PlacesItem Line)>? places = null, double? pictureScale = null) =>
        Draw(scene, canvas, statistics, links, vector, null, places, vector ? null : pictureScale);

    /// <param name="fonts">Into a PDF, the fonts cut down to the glyphs its pages draw (see PdfFonts).</param>
    /// <param name="leads">Takes the areas of the page that lead somewhere, and places in it (see LeadItem).</param>
    /// <param name="marks">Into a PDF, what says which part of the document each piece of the page belongs to.</param>
    static void Draw(PageScene scene, SKCanvas canvas, SkiaStatistics? statistics, List<(SKRect Area, string Target)>? links, bool vector, PdfFonts? fonts,
        List<(SKMatrix ToPage, PlacesItem Line)>? places = null, double? pictureScale = null, global::FreeSlate.Pdf.PageLeads? leads = null, TagMarks? marks = null)
    {
        using var paper = new SKPaint { Color = SKColors.White, Style = SKPaintStyle.Fill };
        canvas.DrawRect(0, 0, Px(scene.Width), Px(scene.Height), paper);
        var drawer = new Drawer(canvas, statistics ?? new SkiaStatistics(), glyphs: scene.Glyphs, exactDashes: scene.ExactDashes, links: links,
            pixels: vector ? null : SKMatrix.Identity, subsets: fonts, places: places, shown: pictureScale, located: scene.Fonts,
            filtered: canvas is not SKNoDrawCanvas && (vector || canvas.Surface != null) ? SKMatrix.Identity : null, leads: leads, pixel: vector ? null : scene.Pixel) { Marks = marks };
        try
        {
            drawer.Predefine(scene.Items);
            drawer.Draw(scene.Items);
        }
        finally
        {
            drawer.Dispose();
        }
        // Nobody else may hold the scene, whose pictures would then go with it before they are read.
        GC.KeepAlive(scene);
    }

    /// <summary>
    /// A page as a PNG image of <paramref name="width"/> by <paramref name="height"/> pixels (by default its size in CSS
    /// pixels, rounded up), <paramref name="scale"/> pixels a CSS pixel (<paramref name="scaleY"/> down where it differs,
    /// as on a PixelGrid of its own).
    /// </summary>
    public static byte[] Png(PageScene scene, double scale = 1, int? width = null, int? height = null, SkiaStatistics? statistics = null,
        double? scaleY = null)
    {
        var w = width ?? (int)Math.Ceiling(Px(scene.Width) * scale);
        var h = height ?? (int)Math.Ceiling(Px(scene.Height) * (scaleY ?? scale));
        using var surface = SKSurface.Create(new SKImageInfo(Math.Max(1, w), Math.Max(1, h), SKColorType.Rgba8888, SKAlphaType.Premul));
        var canvas = surface.Canvas;
        canvas.Clear(SKColors.White);
        canvas.Scale((float)scale, (float)(scaleY ?? scale));
        Draw(scene, canvas, statistics);
        using var image = surface.Snapshot();
        using var data = image.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    /// <summary>
    /// Pages as a PDF document (catalog: engine.output): every page of its size, its text in the fonts it is set in
    /// (their subsets embedded), the rest as vectors and pictures; its links, and its headings, slides or sheets as bookmarks.
    /// </summary>
    /// <param name="metadata">The document's title, author and other properties. The default producer is FreeSlate.
    /// For imported static pages, supply XML-compatible text and times with a known kind. Timestamps are
    /// stored as UTC to whole seconds. A time with no specified kind is treated as UTC.</param>
    /// <param name="pdfVersion">For static PDF imports, "1.7" (default) or "2.0".
    /// Leave unset for Office documents and for the backend's PDF/A path.</param>
    /// <param name="navigation">Optional open source of these imported pages. Rebuild local
    /// bookmarks and links for the selected pages, without copying actions or scripts.</param>
    /// <param name="bookmarks">Whether the outline of Office pages (see PageScene.Outline) is written as bookmarks.</param>
    /// <param name="tagged">Whether the file says what its pages consist of, where that is known, as it is of Office pages: headings,
    /// paragraphs, lists, tables, pictures with their descriptions and links in their reading order.</param>
    public static void Pdf(IEnumerable<PageScene> scenes, Stream output, SkiaStatistics? statistics = null, SKDocumentPdfMetadata? metadata = null,
        string? pdfVersion = null, PdfDocument? navigation = null, bool bookmarks = true, bool tagged = true)
    {
        var pages = scenes as IReadOnlyList<PageScene> ?? scenes.ToList();
        if (pages.Count == 0) throw new ArgumentException("Cannot export a PDF without pages.", nameof(scenes));
        bool imported = pages.Any(p => p.Items.Any(i => i is VectorCanvas));
        var options = metadata ?? (imported ? StaticMetadata() : PdfMetadata());
        if (navigation != null && (options.PdfA || !pages.All(p => p.Items is [VectorCanvas])))
            throw new ArgumentException("Local navigation requires imported PDF scenes and no PDF/A option.", nameof(navigation));
        if (pdfVersion != null && (pdfVersion is not ("1.7" or "2.0") || options.PdfA ||
            !pages.All(p => p.Items is [VectorCanvas])))
            throw new ArgumentException("An explicit PDF version requires static PDF pages and no PDF/A option.", nameof(pdfVersion));
        if (imported && !options.PdfA) pdfVersion ??= "1.7";
        if (imported && pages.All(p => p.Items is [VectorCanvas]))
        {
            PdfPages(pages,output,options,true,pdfVersion,navigation,statistics);
            return;
        }
        // The glyphs each font draws, gathered by drawing the pages on no canvas first; the fonts then cut down to them,
        // which Skia's PDF embeds whole (it subsets none, and embeds a collection's every face).
        using var fonts = new PdfFonts();
        var leads = pages.Select(_ => new global::FreeSlate.Pdf.PageLeads()).ToArray();
        for (var i = 0; i < pages.Count; i++)
        {
            var scene = pages[i];
            using var none = new SKNoDrawCanvas(Math.Max(1, (int)Math.Ceiling(Px(scene.Width))), Math.Max(1, (int)Math.Ceiling(Px(scene.Height))));
            Draw(scene, none, new SkiaStatistics(), null, vector: true, fonts, leads: leads[i]);
        }
        fonts.Subset();
        var count = leads.Sum(l => l.Links.Count) + (bookmarks ? pages.Sum(p => p.Outline.Count) : 0);
        if (tagged && !imported && pages.Any(p => p.Tagged != null))
        {
            // The tags are made of the complete file. One too large for that, or of more parts than a file can say, is written again without them.
            using var whole = new HeldStream(output, whole: true);
            var (marks, met) = (pages.Select(_ => new TagMarks()).ToArray(), new SkiaStatistics());
            PdfPages(pages, whole, options, imported, pdfVersion, navigation, met, fonts, marks: marks);
            if (whole.Take() is { } complete
                && global::FreeSlate.Pdf.PdfFile.WriteNavigation(complete, pages, leads, bookmarks, output, new(marks.Select(m => m.Keys).ToArray(), options.Title)))
            {
                statistics?.Add(met);
                return;
            }
            if (statistics != null)
                statistics.Tags++;
        }
        if (count == 0)
        {
            PdfPages(pages, output, options, imported, pdfVersion, navigation, statistics, fonts);
            return;
        }
        // Skia writes neither an outline nor what a link is described by: both are added to the file it has written.
        CheckEmpty(output, imported);
        using var held = new HeldStream(output);
        PdfPages(pages, held, options, imported, pdfVersion, navigation, statistics, fonts);
        if (held.Take() is { } bytes)
            global::FreeSlate.Pdf.PdfFile.WriteNavigation(bytes, pages, leads, bookmarks, output);
        else if (statistics != null)
            statistics.Links += count;
    }

    static void CheckEmpty(Stream output, bool imported)
    {
        if (!imported)
            return;
        ArgumentNullException.ThrowIfNull(output);
        if (!output.CanWrite || output.CanSeek && (output.Length != 0 || output.Position != 0))
            throw new ArgumentException("Expected an empty writable PDF destination.", nameof(output));
    }

    /// <summary>
    /// What is written, held back until it is complete so that something can be added to it. A file too large for that goes on to where it
    /// is to be written, as it comes, or nowhere where it is of no use as it is.
    /// </summary>
    /// <param name="whole">Whether only the complete file is of use.</param>
    sealed class HeldStream(Stream output, bool whole = false) : Stream
    {
        const int Most = 512 << 20;

        MemoryStream? held = new();
        long written;

        /// <summary>The complete file, or null where it has been written already.</summary>
        public byte[]? Take()
        {
            if (held == null)
                return null;
            held.Capacity = (int)held.Length;
            var bytes = held.GetBuffer();
            held = null;
            return bytes;
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            if (held != null && held.Length + buffer.Length > Most)
            {
                if (!whole)
                    held.WriteTo(output);
                held = null;
            }
            if (held != null || !whole)
                (held ?? output).Write(buffer);
            written += buffer.Length;
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Flush()
        {
            if (held != null || !whole)
                (held ?? output).Flush();
        }

        public override bool CanWrite => true;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override long Length => written;

        // Skia asks how much it has written, also of a stream that cannot tell.
        public override long Position { get => written; set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    // Only the compact page placements survive the draw loop. Imported
    // text arrives as painted contours and needs no Office font prepass.
    static void PdfPages(IEnumerable<PageScene> pages, Stream output, SKDocumentPdfMetadata options,
        bool imported, string? pdfVersion, PdfDocument? navigation, SkiaStatistics? statistics = null,
        PdfFonts? fonts = null, CancellationToken token = default, global::FreeSlate.Pdf.Dict? print = null, TagMarks[]? marks = null)
    {
        CheckEmpty(output, imported);
        if (imported)
            navigation?.CheckExtraction();
        byte[]? properties = null;
        if (pdfVersion != null)
        {
            properties = PdfDocument.VisualProperties(pdfVersion == "2.0",options.Title,options.Subject,
                options.Author,options.Keywords,options.Creator,options.Producer,options.Creation,options.Modified);
            // Do not hand the backend a second, independently encoded set of properties.
            options.Title = options.Subject = options.Author = options.Keywords = options.Creator = null;
            options.Creation = options.Modified = null;
            options.Producer = "FreeSlate";
        }
        using var buffer = imported ? new MemoryStream() : null;
        var placements = imported ? new List<global::FreeSlate.Pdf.PdfExportPage>() : null;
        using var stream = new SKManagedWStream(buffer ?? output);
        using var document = SKDocument.CreatePdf(stream, options) ??
            throw new InvalidDataException("Unable to initialize the PDF writer.");
        var at = 0;
        foreach (var scene in pages)
        {
            token.ThrowIfCancellationRequested();
            // The PDF backend rounds paper sizes to its raster grid. Round
            // out first. The exact requested rectangle is restored below.
            float Paper(double pt) => !imported || options.RasterDpi <= 0 ? (float)pt :
                (float)(Math.Max(1,Math.Ceiling(pt * options.RasterDpi / 72 - 1e-7)) * 72 / options.RasterDpi);
            double unit = 1;
            if (placements != null)
            {
                if (!double.IsFinite(scene.Width) || !double.IsFinite(scene.Height) ||
                    scene.Width <= 0 || scene.Height <= 0)
                    throw new InvalidDataException("Invalid imported page dimensions.");
                var placement = global::FreeSlate.Pdf.PdfExportPage.From(scene);
                placements.Add(placement);
                if (pdfVersion != null) unit = global::FreeSlate.Pdf.PdfFile.ExportUnit(placement);
            }
            var canvas = document.BeginPage(Paper(scene.Width / unit), Paper(scene.Height / unit)) ??
                throw new InvalidDataException("Unable to create the requested PDF page.");
            canvas.Scale((float)(1 / (PxPerPt * unit)));
            if (imported && PdfBlendEndpoints.Project(scene,pdfVersion))
                PdfBlendEndpoints.Draw(scene,canvas,options.RasterDpi,statistics,token);
            else Draw(scene, canvas, statistics, null, vector: true, fonts, marks: marks?[at++]);
            document.EndPage();
        }
        if (placements is { Count: 0 }) throw new ArgumentException("Cannot export a PDF without pages.", nameof(pages));
        token.ThrowIfCancellationRequested();
        document.Close();
        if (buffer == null) return;
        // Parse and finalize the backend file before committing any data
        // to the caller. A bad range, late cancellation, malformed metadata
        // or unsupported navigation cannot leave an unfinished PDF behind.
        using var ready = new MemoryStream();
        global::FreeSlate.Pdf.PdfFile.WriteSkiaPages(buffer.ToArray(),placements!,ready,pdfVersion,navigation,properties,token,print);
        token.ThrowIfCancellationRequested();
        ready.WriteTo(output);
    }

    /// <summary>
    /// A PDF's fonts cut down to the glyphs its pages draw (see FontSubset): noted while the pages are drawn once on no
    /// canvas, then each typeface's subset as a typeface of its own, every glyph at its id, the characters drawn mapped to
    /// theirs (the PDF's text stays searchable), a face of a collection a font of its own; a typeface's own where it
    /// cannot be cut down.
    /// </summary>
    sealed class PdfFonts : IDisposable
    {
        readonly Dictionary<SKTypeface, (HashSet<uint> Glyphs, HashSet<uint> Characters)> used = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<SKTypeface, SKTypeface> subsets = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<SKTypeface, IReadOnlyDictionary<char, char>?> signs = new(ReferenceEqualityComparer.Instance);
        bool gathering = true;

        /// <summary>What some codes of a font of signs are besides (see PdfSigns); null for other fonts.</summary>
        IReadOnlyDictionary<char, char>? Signs(SKTypeface typeface)
        {
            if (!signs.TryGetValue(typeface, out var found))
                signs[typeface] = found = PdfSigns.Of(typeface.FamilyName);
            return found;
        }

        /// <summary>The text that letters of a typeface are in the file.</summary>
        public string Read(SKTypeface typeface, string text) => Signs(typeface) is { } found ? PdfSigns.Read(text, found) : text;

        /// <summary>The typeface glyphs of <paramref name="typeface"/> are drawn in, noting them and the text's characters while gathering.</summary>
        public SKTypeface Typeface(SKTypeface typeface, IEnumerable<uint> glyphs, string? text)
        {
            if (!gathering)
                return subsets.GetValueOrDefault(typeface) ?? typeface;
            if (!used.TryGetValue(typeface, out var noted))
                used[typeface] = noted = ([], []);
            noted.Glyphs.UnionWith(glyphs);
            foreach (var rune in (text ?? "").EnumerateRunes())
                noted.Characters.Add((uint)rune.Value);
            if (text != null && Signs(typeface) != null)
                noted.Characters.UnionWith(Read(typeface, text).Select(c => (uint)c));
            return typeface;
        }

        /// <summary>Cuts the typefaces down to what was noted; from then on their subsets are drawn.</summary>
        public void Subset()
        {
            gathering = false;
            foreach (var (typeface, (glyphs, characters)) in used)
            {
                using var stream = typeface.OpenStream(out var index);
                if (stream == null)
                    continue;
                var data = new byte[stream.Length];
                if (stream.Read(data, data.Length) != data.Length)
                    continue;
                if (FontSubset.Subset(data, index, glyphs, characters, Signs(typeface)) is { } subset && SKTypeface.FromData(SKData.CreateCopy(subset)) is { } cut)
                    subsets[typeface] = cut;
            }
        }

        public void Dispose()
        {
            foreach (var typeface in subsets.Values)
                typeface.Dispose();
        }
    }

    /// <summary>
    /// A PDF's settings: produced by FreeSlate, what Skia rasterizes in 300 dots an inch, pictures not already JPEG kept
    /// lossless (the metadata's own default of 0 makes them JPEG of the lowest quality).
    /// </summary>
    public static SKDocumentPdfMetadata PdfMetadata() =>
        new() { Producer = "FreeSlate", RasterDpi = 300, EncodingQuality = SKDocumentPdfMetadata.DefaultEncodingQuality };

    /// <summary>
    /// The fonts as Skia's typefaces, made once; null where Skia cannot read one (its glyphs are drawn from outlines). Of a variable
    /// font Skia sets the file's default instance, so another one (its bold, its condensed letters) is made a font of its own.
    /// </summary>
    static readonly ConditionalWeakTable<FontData, SKTypeface?[]> typefaces = [];

    internal static SKTypeface? Typeface(FontData font) => typefaces.GetValue(font, f => [f.Axes.Count > 0
        ? FontSubset.Instance(f.Memory?.ToArray() ?? File.ReadAllBytes(f.Path), f.Index, f.Axes) is { } instance ? SKTypeface.FromData(SKData.CreateCopy(instance)) : null
        : f.Memory is { } bytes ? SKTypeface.FromData(SKData.CreateCopy(bytes.Span), f.Index) : SKTypeface.FromFile(f.Path, f.Index)])[0];

    /// <summary>The outlines of a font's glyphs as paths in font units (see FontData.Outline), made once.</summary>
    static readonly ConditionalWeakTable<FontData, Dictionary<(uint Glyph, bool Bold, bool Italic), SKPath?>> outlines = [];

    static SKPath? Outline(FontData font, uint glyph, bool bold = false, bool italic = false)
    {
        var paths = outlines.GetValue(font, _ => []);
        lock (paths)
        {
            if (!paths.TryGetValue((glyph, bold, italic), out var path))
            {
                var data = font.Outline(glyph, bold, italic);
                paths[(glyph, bold, italic)] = path = data.Length == 0 ? null : SKPath.ParseSvgPathData(data);
            }
            return path;
        }
    }

    static SKColor Color(RgbColor c) =>
        new((byte)Math.Round(Math.Clamp(c.R, 0, 1) * 255), (byte)Math.Round(Math.Clamp(c.G, 0, 1) * 255),
            (byte)Math.Round(Math.Clamp(c.B, 0, 1) * 255), (byte)Math.Round(Math.Clamp(c.A, 0, 1) * 255));

    static SKMatrix Matrix(Html.Matrix m) => new()
    {
        ScaleX = (float)m.A, SkewY = (float)m.B, SkewX = (float)m.C, ScaleY = (float)m.D, TransX = (float)m.E, TransY = (float)m.F, Persp2 = 1,
    };

    /// <param name="onPage">Where the canvas's origin lies on the page (a recording's, see Record); by default the canvas
    /// stands at the page's origin when the drawing begins.</param>
    /// <param name="cache">The pictures decoded so far, shared with the drawer of the page.</param>
    /// <param name="glyphs">The glyph outlines markup names by id (see PageScene.Glyphs).</param>
    /// <param name="defined">The page's definitions so far, shared with the drawer of the page.</param>
    /// <param name="exactDashes">Whether dash patterns repeat in the outline's exact width (see PageScene.ExactDashes).</param>
    /// <param name="links">Where the links drawn on the page itself stand on it (not those within recordings), or null.</param>
    /// <param name="pixels">The matrix under which what the canvas draws lands on pixels (a recording's, its parent's;
    /// the identity for a canvas of pixels), or null where it lands in a PDF.</param>
    /// <param name="subsets">Into a PDF, its fonts cut down to the glyphs its pages draw (see PdfFonts).</param>
    /// <param name="places">The places of the lines drawn on the page itself, with what maps them onto it, or null.</param>
    /// <param name="shown">For a screen, the pixels a unit of the page's canvas its raster pictures are decoded for (see
    /// ShownPictures), or null.</param>
    /// <param name="filtered">The matrix under which what the canvas draws lands on the pixels image filters work in (in a
    /// PDF those of its pictures; a recording's, its parent's), or null for a recording that is drawn later at any size.</param>
    /// <param name="located">Where the fonts are that markup names (see PageScene.Fonts).</param>
    /// <param name="leads">Takes the areas of the page that lead somewhere and the places in it, in recordings too; null where nobody asks.</param>
    sealed class Drawer(SKCanvas canvas, SkiaStatistics statistics, SKMatrix? onPage = null, Dictionary<string, Drawer.Decoded>? cache = null,
        GlyphCache? glyphs = null, Dictionary<string, System.Xml.Linq.XElement>? defined = null, bool exactDashes = false,
        List<(SKRect Area, string Target)>? links = null, SKMatrix? pixels = null, PdfFonts? subsets = null,
        List<(SKMatrix ToPage, PlacesItem Line)>? places = null, double? shown = null, SKMatrix? filtered = null, Fonts.FontLocator? located = null,
        global::FreeSlate.Pdf.PageLeads? leads = null, double? pixel = null)
    {
        /// <summary>Says which part of the document what is drawn on the page itself belongs to, or null; recordings do not.</summary>
        public TagMarks? Marks { get; init; }

        /// <summary>The typeface a font's glyphs are drawn in: into a PDF its subset (see PdfFonts), else its own.</summary>
        SKTypeface? TypefaceFor(FontData font, IEnumerable<uint> drawn, string? text) =>
            Typeface(font) is { } typeface && subsets != null ? subsets.Typeface(typeface, drawn, text) : Typeface(font);

        /// <summary>The typeface SVG text is drawn in (see SvgDrawing.Fragment): into a PDF its subset, else none chosen.</summary>
        Func<SKTypeface, IEnumerable<uint>, string, SKTypeface>? Typefaces => subsets != null ? subsets.Typeface : null;

        /// <summary>The matrix under which what the canvas draws now lands on pixels, or null (see pixels).</summary>
        SKMatrix? OnPixels => pixels?.PreConcat(canvas.TotalMatrix);

        /// <summary>The matrix under which what the canvas draws now lands on the pixels image filters work in, or null (see filtered).</summary>
        SKMatrix? OnFiltered => filtered?.PreConcat(canvas.TotalMatrix);

        /// <summary>The elements the page's definitions (DefsItem) hold by id, which markup refers to.</summary>
        readonly Dictionary<string, System.Xml.Linq.XElement> definitions = defined ?? [];

        static readonly System.Xml.Linq.XNamespace Svg = "http://www.w3.org/2000/svg";

        /// <summary>What markup names by id: the page's definitions, else a glyph's outline.</summary>
        System.Xml.Linq.XElement? Definition(string id) =>
            definitions.GetValueOrDefault(id) ?? (glyphs?.Outline(id) is { } outline
                ? new System.Xml.Linq.XElement(Svg + "path", new System.Xml.Linq.XAttribute("id", id), new System.Xml.Linq.XAttribute("d", outline))
                : null);

        /// <summary>Markup drawn as the SVG it is (a chart's, a table's), where it is SVG that SvgDrawing reads.</summary>
        bool Markup(string html)
        {
            var start = html.AsSpan().TrimStart();
            if (start.Length == 0)
                return true;
            // Boxes, also where a 3D body's sides (an svg of class sp) come before its faces.
            if (start.StartsWith("<div class=\"sp\"") || start.StartsWith("<svg class=\"sp\""))
                return Boxes(html);
            if (!start.StartsWith("<") || start.StartsWith("<div") || start.StartsWith("<section") || start.StartsWith("<span"))
                return false;
            using var picture = SvgDrawing.Fragment(html, Definition, OnPixels, Typefaces, OnFiltered, located);
            if (picture == null)
                return false;
            canvas.DrawPicture(picture);
            return true;
        }

        static readonly Regex CssTransform = new(@"transform:\s*(matrix3d|matrix)\(([^)]*)\)", RegexOptions.Compiled);

        readonly Dictionary<string, int> markupCounts = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<string, SKPicture> markupPictures = new(ReferenceEqualityComparer.Instance);

        public void Dispose()
        {
            foreach (var pic in markupPictures.Values)
                pic.Dispose();
            markupPictures.Clear();
        }

        /// <summary>
        /// Markup of boxes (a 3D body's: divs of class sp, placed by CSS transforms, 3D ones projected by matrix3d) with
        /// SVG in them: every box's transform taken onto the canvas as the homography it gives its plane (whose points
        /// have z 0), its SVG drawn through SvgDrawing, a box with backface-visibility hidden not where it shows its back
        /// (see <see cref="ShowsBack"/>); false where the markup is not such boxes.
        /// </summary>
        bool Boxes(string html)
        {
            if (markupCounts.TryGetValue(html, out var count) && count >= 2)
            {
                if (!markupPictures.TryGetValue(html, out var cached))
                {
                    using var recorder = new SKPictureRecorder();
                    var recording = recorder.BeginRecording(SKRect.Create(-1e6f, -1e6f, 2e6f, 2e6f), useRTree: true);
                    var child = new Drawer(recording, statistics, SKMatrix.Identity, pictures, glyphs, definitions, exactDashes, pixels: OnPixels, subsets: subsets, shown: shown, filtered: OnFiltered, located: located);
                    if (!child.BoxesDirect(html))
                        return false;
                    cached = recorder.EndRecording();
                    markupPictures[html] = cached;
                }
                canvas.DrawPicture(cached);
                return true;
            }
            return BoxesDirect(html);
        }

        bool BoxesDirect(string html)
        {
            System.Xml.Linq.XElement holder;
            try
            {
                holder = System.Xml.Linq.XElement.Parse($"<boxes>{html}</boxes>");
            }
            catch (System.Xml.XmlException)
            {
                return false;
            }
            // Its drawings name each other's definitions, the later ones' too (a reflection behind a body the gradient of its face).
            foreach (var element in holder.Descendants("defs").SelectMany(d => d.Elements()))
            {
                if (element.Attribute("id")?.Value is { Length: > 0 } id)
                    definitions.TryAdd(id, element);
            }
            void Box(System.Xml.Linq.XElement element)
            {
                switch (element.Name.LocalName)
                {
                    case "div":
                        var style = element.Attribute("style")?.Value;
                        var match = style != null ? CssTransform.Match(style) : null;
                        var values = match is { Success: true }
                            ? match.Groups[2].Value.Split(',').Select(v => double.Parse(v.Trim(), System.Globalization.CultureInfo.InvariantCulture)).ToArray()
                            : null;
                        // A solid body's front face seen from behind (LibreOffice's oox/Scene3d_material_highlight: rings
                        // turned 135 degrees, their fronts were drawn over their backs).
                        if (values is { Length: 16 } && style!.Contains("backface-visibility:hidden", StringComparison.Ordinal) && ShowsBack(values))
                            break;
                        canvas.Save();
                        if (match is { Success: true } && values != null)
                        {
                            if (match.Groups[1].Value == "matrix" && values.Length == 6)
                                Concat(Matrix(new Html.Matrix(values[0], values[1], values[2], values[3], values[4], values[5])));
                            else if (values.Length == 16)
                            {
                                // Column-major: a point (x, y, 0, 1) of the box's plane goes to columns 0, 1 and 3.
                                Concat(new SKMatrix((float)values[0], (float)values[4], (float)values[12], (float)values[1], (float)values[5], (float)values[13],
                                    (float)values[3], (float)values[7], (float)values[15]));
                            }
                        }
                        foreach (var child in element.Elements())
                            Box(child);
                        canvas.Restore();
                        break;
                    case "svg":
                        // The style sheet shows what a box's SVG draws beyond it (.sp>svg, overflow visible).
                        if (element.Parent is { Name.LocalName: "div" } box && (box.Attribute("class")?.Value.Split(' ').Contains("sp") ?? false))
                            element.SetAttributeValue("overflow", "visible");
                        using (var picture = SvgDrawing.Fragment(element.ToString(System.Xml.Linq.SaveOptions.DisableFormatting), Definition, OnPixels, Typefaces, OnFiltered, located))
                        {
                            if (picture != null)
                                canvas.DrawPicture(picture);
                        }
                        break;
                }
            }
            foreach (var element in holder.Elements())
                Box(element);
            return true;
        }

        /// <summary>
        /// Whether a box turned by a CSS matrix3d (column-major <paramref name="v"/>) shows its back, as browsers decide
        /// it: the normal (0, 0, 1) through the inverse transpose points away from the viewer, that is the third diagonal
        /// element of the inverse (cofactor over determinant) is negative.
        /// </summary>
        static bool ShowsBack(double[] v)
        {
            double M(int row, int column) => v[column * 4 + row];
            double Minor(int r0, int r1, int r2, int c0, int c1, int c2) =>
                M(r0, c0) * (M(r1, c1) * M(r2, c2) - M(r1, c2) * M(r2, c1))
                - M(r0, c1) * (M(r1, c0) * M(r2, c2) - M(r1, c2) * M(r2, c0))
                + M(r0, c2) * (M(r1, c0) * M(r2, c1) - M(r1, c1) * M(r2, c0));
            var determinant = M(0, 0) * Minor(1, 2, 3, 1, 2, 3) - M(0, 1) * Minor(1, 2, 3, 0, 2, 3)
                + M(0, 2) * Minor(1, 2, 3, 0, 1, 3) - M(0, 3) * Minor(1, 2, 3, 0, 1, 2);
            return determinant != 0 && Minor(0, 1, 3, 0, 1, 3) * determinant < -1e-9;
        }

        /// <summary>Keeps a definitions item's elements by id for markup to refer to (those of an id already kept, with <paramref name="first"/> not).</summary>
        void Define(string markup, bool first = false)
        {
            try
            {
                var holder = System.Xml.Linq.XElement.Parse($"<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\">{markup}</svg>");
                foreach (var element in holder.Descendants())
                {
                    if (element.Attribute("id")?.Value is { Length: > 0 } id && !(first && definitions.ContainsKey(id)))
                        definitions[id] = element;
                }
            }
            catch (System.Xml.XmlException)
            {
            }
        }

        /// <summary>
        /// Keeps the definitions of a page's items before they are drawn, the first of an id: the HTML's references find
        /// definitions anywhere in the document, those of text's paints after the text, at the page's end.
        /// </summary>
        public void Predefine(IEnumerable<SceneItem> items)
        {
            foreach (var item in items)
            {
                if (item is DefsItem defined)
                    Define(defined.Markup, first: true);
                else if (item is MarkupItem markup && markup.Html.Length > 0)
                    markupCounts[markup.Html] = markupCounts.GetValueOrDefault(markup.Html) + 1;
                else if (item is IHoldsItems holder)
                    Predefine(holder.Items);
            }
        }

        static readonly SKSamplingOptions Sampling = new(SKFilterMode.Linear, SKMipmapMode.Linear);

        /// <summary>
        /// How a picture decoded for a screen is drawn (see ShownPictures): from the mipmap level nearest its size, which it
        /// stands within a factor of 1.4 of; blending two levels cost a raster canvas (Avalonia's software rendering) some
        /// 7 ms a photo every frame.
        /// </summary>
        static readonly SKSamplingOptions Fitted = new(SKFilterMode.Linear, SKMipmapMode.Nearest);

        /// <summary>The pictures of the page, decoded once (a picture may stand on a page many times).</summary>
        readonly Dictionary<string, Decoded> pictures = cache ?? [];

        /// <summary>The page's own transform: where the canvas stood when the drawing began (patterns align to the page).</summary>
        readonly SKMatrix page = onPage ?? canvas.TotalMatrix;

        public void Draw(IEnumerable<SceneItem> items)
        {
            foreach (var item in items)
                Draw(item);
        }

        void Concat(SKMatrix matrix) => canvas.SetMatrix(canvas.TotalMatrix.PreConcat(matrix));

        static (double X, double Y, double Width, double Height) OnPage(SKRect area) =>
            (area.Left / PxPerPt, area.Top / PxPerPt, area.Width / PxPerPt, area.Height / PxPerPt);

        void Draw(SceneItem item)
        {
            if (Marks != null && item is not (IHoldsItems or LeadItem))
                Marks.Settle(canvas);
            switch (item)
            {
                case TagItem tag:
                    Marks?.Meet(tag);
                    if (leads != null && page.TryInvert(out var tagToPage))
                        leads.Meet(tag, tag.Area is var (tagX, tagY, tagWidth, tagHeight)
                            ? OnPage(tagToPage.PreConcat(canvas.TotalMatrix).MapRect(SKRect.Create((float)tagX, (float)tagY, (float)tagWidth, (float)tagHeight))) : null);
                    break;
                case VectorCanvas vectors:
                    VectorDrawing.Draw(canvas, vectors, statistics, links, pixels.HasValue);
                    break;
                case MarkupItem markup:
                    if (!Markup(markup.Html))
                        statistics.Markup++;
                    break;
                case CanvasItem surface:
                    Draw(surface.Items);
                    break;
                case TurnedItem turned:
                    canvas.Save();
                    canvas.Translate(Px(turned.Width), 0);
                    canvas.RotateDegrees(90);
                    Draw(turned.Items);
                    canvas.Restore();
                    break;
                case RectItem rect:
                    FillRect(SKRect.Create(Px(rect.X), Px(rect.Y), Px(rect.Width), Px(rect.Height)), rect.Color);
                    break;
                case RuleItem rule:
                    FillRect(SKRect.Create(Px(rule.X), Px(rule.Y), Px(rule.Width), Px(rule.Height)), RgbColor.Black);
                    break;
                case RotatedItem rotated:
                    canvas.Save();
                    canvas.RotateDegrees((float)rotated.Angle, Px(rotated.PivotX), Px(rotated.PivotY));
                    Draw(rotated.Items);
                    canvas.Restore();
                    break;
                case ProjectedItem projected:
                {
                    // The homography of points in pixels: S·H·S⁻¹ for the scale S of points to pixels.
                    var (h, s) = (projected.Homography, PxPerPt);
                    canvas.Save();
                    Concat(new SKMatrix((float)h[0], (float)h[1], (float)(h[2] * s), (float)h[3], (float)h[4], (float)(h[5] * s), (float)(h[6] / s), (float)(h[7] / s), (float)h[8]));
                    Draw(projected.Items);
                    canvas.Restore();
                    break;
                }
                case LinkItem link:
                    if (links == null)
                    {
                        Draw(link.Items);
                        break;
                    }
                    // Recorded once, the link's text gives where it stands on the page.
                    using (var drawn = Record(link.Items))
                    {
                        if (!drawn.CullRect.IsEmpty && page.TryInvert(out var toPage))
                            links.Add((toPage.PreConcat(canvas.TotalMatrix).MapRect(drawn.CullRect), link.Target));
                        canvas.DrawPicture(drawn);
                    }
                    break;
                case CheckBoxItem box:
                {
                    using var pen = Pen(RgbColor.Black, Px(0.48));
                    canvas.DrawRect(SKRect.Create(Px(box.X), Px(box.Y), Px(box.Side), Px(box.Side)), pen);
                    if (box.Checked)
                    {
                        canvas.DrawLine(Px(box.X), Px(box.Y), Px(box.X + box.Side), Px(box.Bottom), pen);
                        canvas.DrawLine(Px(box.X + box.Side), Px(box.Y), Px(box.X), Px(box.Bottom), pen);
                    }
                    break;
                }
                case LineItem line:
                {
                    using var pen = Pen(line.Color, Px(line.Width));
                    canvas.DrawLine(Px(line.X1), Px(line.Y1), Px(line.X2), Px(line.Y2), pen);
                    break;
                }
                case DashesItem dashed:
                {
                    using var pen = Pen(dashed.Color, Px(dashed.Width));
                    foreach (var (x1, y1, x2, y2) in dashed.Dashes)
                        canvas.DrawLine(Px(x1), Px(y1), Px(x2), Px(y2), pen);
                    break;
                }
                case PathsItem paths:
                    canvas.Save();
                    canvas.Scale((float)PxPerPt);
                    foreach (var path in paths.Paths)
                    {
                        using var shape = SKPath.ParseSvgPathData(path.Data);
                        if (shape == null)
                            continue;
                        if (path.EvenOdd)
                            shape.FillType = SKPathFillType.EvenOdd;
                        // A motif's tint, drawn see-through as a whole (its fill and its stroke together, as SVG's opacity).
                        if (path.Opacity < 1)
                        {
                            using var layer = new SKPaint { Color = SKColors.Black.WithAlpha((byte)Math.Round(Math.Clamp(path.Opacity, 0, 1) * 255)) };
                            canvas.SaveLayer(layer);
                        }
                        if (path.Fill is { } fill)
                        {
                            using var brush = Brush(fill);
                            canvas.DrawPath(shape, brush);
                        }
                        if (path.Stroke is { } stroke)
                        {
                            using var pen = Pen(stroke, (float)path.StrokeWidth);
                            if (path.Round)
                                (pen.StrokeJoin, pen.StrokeCap) = (SKStrokeJoin.Round, SKStrokeCap.Round);
                            using var dashes = path.Dashes.Length > 0 && path.Dashes.Length % 2 == 0 ? SKPathEffect.CreateDash(Array.ConvertAll(path.Dashes, d => (float)d), 0) : null;
                            pen.PathEffect = dashes;
                            canvas.DrawPath(shape, pen);
                        }
                        if (path.Opacity < 1)
                            canvas.Restore();
                    }
                    canvas.Restore();
                    break;
                case TilesItem tiles:
                    foreach (var group in tiles.Groups)
                    {
                        using var image = SKImage.FromEncodedData(group.Png);
                        if (image == null)
                            continue;
                        using var edges = new SKPaint { IsAntialias = true };
                        foreach (var (x, y, w, h) in group.Places)
                            canvas.DrawImage(image, SKRect.Create(Px(x), Px(y), Px(w), Px(h)), Sampling, edges);
                    }
                    break;
                case AltTextItem or BookmarkItem or HiddenTextItem or HiddenSpanItem or SvgTextItem { Hidden: true } or TableRowItem:
                    break;
                case PlacesItem line:
                    if (places != null && page.TryInvert(out var linesToPage))
                        places.Add((linesToPage.PreConcat(canvas.TotalMatrix), line));
                    break;
                case LinkAreaItem area:
                    if (leads != null && page.TryInvert(out var areaToPage))
                    {
                        var at = areaToPage.PreConcat(canvas.TotalMatrix).MapRect(SKRect.Create((float)area.X, (float)area.Y, (float)area.Width, (float)area.Height));
                        // What the page or a cell cuts off leads nowhere.
                        if (onPage == null)
                            at.Intersect(areaToPage.MapRect(canvas.DeviceClipBounds));
                        if (at.Width >= 1 && at.Height >= 1)
                            leads.Links.Add(new(area.Link, at.Left / PxPerPt, at.Top / PxPerPt, at.Width / PxPerPt, at.Height / PxPerPt) { Key = leads.Key, Says = area.Says });
                    }
                    break;
                case PlaceItem place:
                    if (leads != null && page.TryInvert(out var placeToPage))
                    {
                        var at = placeToPage.PreConcat(canvas.TotalMatrix).MapPoint((float)place.X, (float)place.Y);
                        leads.Places.Add(new(place.Name, at.X / PxPerPt, at.Y / PxPerPt));
                    }
                    break;
                case TextItem text:
                    Text(text);
                    break;
                case MathGlyphItem math:
                    MathGlyph(math);
                    break;
                case GlyphsItem glyphs:
                    Glyphs(glyphs);
                    break;
                case LabelItem label:
                    Label(label);
                    break;
                case AcrossItem across:
                    canvas.Save();
                    canvas.Translate(Px(across.X), Px(across.Y));
                    canvas.RotateDegrees(-90);
                    Draw(across.Items);
                    canvas.Restore();
                    break;
                case DecorationItem decoration:
                    Draw(decoration.Items);
                    break;
                case FilterItem filtered:
                    Effected(filtered.Effects, filtered.Items);
                    break;
                case FilterCopyItem copied:
                {
                    using var picture = Record(copied.Items);
                    Effects(copied.Effects, picture, copied.Items);
                    Plain(picture, copied.Items);
                    break;
                }
                case ReflectionItem reflected:
                {
                    using var picture = Record(reflected.Reflected ?? reflected.Items);
                    Reflection(reflected.Reflection, picture);
                    if (reflected.Reflected != null)
                        Draw(reflected.Items);
                    else
                        Plain(picture, reflected.Items);
                    break;
                }
                case CurveItem curve:
                {
                    using var path = new SKPath();
                    path.MoveTo(Px(curve.Start.X), Px(curve.Start.Y));
                    foreach (var (first, second, end) in curve.Curves)
                        path.CubicTo(Px(first.X), Px(first.Y), Px(second.X), Px(second.Y), Px(end.X), Px(end.Y));
                    using var pen = Pen(curve.Color, Px(curve.Width));
                    canvas.DrawPath(path, pen);
                    break;
                }
                case ClipItem clip:
                    canvas.Save();
                    canvas.ClipRect(SKRect.Create(Px(clip.X), Px(clip.Y), Px(clip.Width), Px(clip.Height)));
                    Draw(clip.Items);
                    canvas.Restore();
                    break;
                case BitmapItem bitmap:
                {
                    var info = new SKImageInfo(bitmap.PixelWidth, bitmap.PixelHeight, SKColorType.Rgba8888, SKAlphaType.Unpremul);
                    using var image = SKImage.FromPixelCopy(info, bitmap.Rgba);
                    using var edges = new SKPaint { IsAntialias = true };
                    if (image != null)
                        canvas.DrawImage(image, SKRect.Create(Px(bitmap.X), Px(bitmap.Y), Px(bitmap.Width), Px(bitmap.Height)), Sampling, edges);
                    break;
                }
                case BoxItem box:
                    canvas.Save();
                    if (box.Transform is { } transform)
                        Concat(Matrix(transform));
                    Draw(box.Items);
                    canvas.Restore();
                    break;
                case SvgItem svg:
                    Draw(svg.Items);
                    break;
                case MirroredBoxItem mirrored:
                {
                    using var picture = Record(mirrored.Items, leading: false);
                    Reflection(mirrored.Reflection, picture);
                    break;
                }
                case GroupBoxItem group:
                    // A group's effects on all of it (a glow from the union of its shapes).
                    canvas.Save();
                    if (group.Transform is { } standing)
                        Concat(Matrix(standing));
                    Effected(group.Effects, group.Items);
                    canvas.Restore();
                    break;
                case ShapePathItem { Transform: null, Effects: null } shapePath:
                    ShapePath(shapePath);
                    break;
                case ShapePathItem shapePath:
                    canvas.Save();
                    if (shapePath.Transform is { } pathTransform)
                        Concat(Matrix(pathTransform));
                    Effected(shapePath.Effects, [shapePath with { Transform = null, Effects = null }]);
                    canvas.Restore();
                    break;
                case ShapeRectItem shapeRect:
                {
                    using var path = new SKPath();
                    path.AddRect(SKRect.Create((float)shapeRect.X, (float)shapeRect.Y, (float)shapeRect.Width, (float)shapeRect.Height));
                    Shape(path, shapeRect.Fill, shapeRect.Outline, shapeRect.Attributes, dashesClosed: false);
                    break;
                }
                case BackgroundItem background:
                {
                    var bounds = SKRect.Create((float)background.Width, (float)background.Height);
                    // A picture stretched over the slide as over a shape: its fill rectangle, crop and recoloring.
                    if (background.Fill is PictureFill { Tiling: null } stretched)
                    {
                        using var slide = new SKPath();
                        slide.AddRect(bounds);
                        Stretched(stretched, slide);
                        break;
                    }
                    if (background.Fill is PatternFill { Hatch: { } lines } ruled)
                    {
                        using var slide = new SKPath();
                        slide.AddRect(bounds);
                        Ruled(slide, ruled, lines, background.Width, background.Height, (1, 0, 0, 1, 0, 0));
                        break;
                    }
                    // A gradient as the HTML's definitions of it paint it (see Served).
                    if (background.Fill is GradientFill && background.Defs.Length > 0)
                        Define(background.Defs);
                    if (((background.Fill is GradientFill ? Served(background.Paint, "fill", bounds) : null) ?? Paint(background.Fill, bounds)) is { } fill)
                    {
                        canvas.DrawRect(bounds, fill);
                        fill.Dispose();
                    }
                    break;
                }
                case ImageItem image:
                    Picture(image.Source, SKRect.Create((float)image.X, (float)image.Y, (float)image.Width, (float)image.Height), null);
                    break;
                case GlyphRunItem glyphRun:
                    GlyphRun(glyphRun);
                    break;
                case SvgTextItem { Effects: null } svgText:
                    SvgText(svgText);
                    break;
                case SvgTextItem svgText:
                    Effected(svgText.Effects, [svgText with { Effects = null }]);
                    break;
                case ShapeEllipseItem ellipse:
                    ShapeEllipse(ellipse);
                    break;
                case DefsItem defined:
                    Define(defined.Markup);
                    break;
                case TransformItem transformed:
                    canvas.Save();
                    Concat(Matrix(transformed.Transform));
                    Draw(transformed.Items);
                    canvas.Restore();
                    break;
                case SvgGroupItem grouped:
                    Group(grouped);
                    break;
                case WrappedItem wrapped:
                    Draw(wrapped.Items);
                    break;
                case PictureItem picture:
                    Picture(picture);
                    break;
                case MissingPictureItem missing:
                    MissingPicture(missing);
                    break;
            }
        }

        static readonly SKTypeface Tahoma = SKTypeface.FromFamilyName("Tahoma") ?? SKTypeface.FromFamilyName("Segoe UI") ?? SKTypeface.Default;

        /// <summary>PowerPoint's broken-picture icon, 14 × 16 pixels: a raised grey box with a red cross (rectangles of a color).</summary>
        static readonly (SKColor Color, int X, int Y, int Width, int Height)[] PowerPointIcon =
        [
            (new SKColor(0x80, 0x80, 0x80), 0, 0, 14, 1), (new SKColor(0x80, 0x80, 0x80), 0, 1, 1, 14),
            (SKColors.Black, 13, 1, 1, 15), (SKColors.Black, 0, 15, 13, 1),
            (new SKColor(0xc0, 0xc0, 0xc0), 12, 1, 1, 14), (new SKColor(0xc0, 0xc0, 0xc0), 1, 14, 11, 1),
            (SKColors.White, 1, 1, 11, 13),
            (SKColors.Red, 4, 5, 2, 1), (SKColors.Red, 8, 5, 2, 1), (SKColors.Red, 5, 6, 4, 1), (SKColors.Red, 6, 7, 2, 1),
            (SKColors.Red, 5, 8, 4, 1), (SKColors.Red, 4, 9, 2, 1), (SKColors.Red, 8, 9, 2, 1),
        ];

        /// <summary>The text, or as much of it as fits into the room with an ellipsis after it (as text-overflow cuts it).</summary>
        static string Ellipsized(string text, SKFont font, float room)
        {
            if (font.MeasureText(text) <= room)
                return text;
            var length = text.Length - 1;
            while (length > 0 && font.MeasureText(text[..length] + "…") > room)
                length--;
            return text[..length] + "…";
        }

        /// <summary>
        /// Office's sign for a picture it cannot show, as the HTML draws it (see HtmlScene): Word's on white in four
        /// 0.14 pt black lines, its icon and the message wrapped in 1.2 pt Tahoma 1.45 pt apart within its padding;
        /// PowerPoint's on white in a 1-pixel grey frame on its box (on the slide's pixels where it has one), in a clip
        /// 7 pixels in its 14 × 16 icon and the message on one line in 1-bit 10.16-pixel Tahoma, its baseline 17 pixels
        /// down, cut with an ellipsis 11 pixels before the right edge.
        /// </summary>
        void MissingPicture(MissingPictureItem missing)
        {
            var (w, h) = ((float)missing.Width, (float)missing.Height);
            using var black = new SKPaint { Color = SKColors.Black, IsAntialias = true };
            using var grey = new SKPaint { Color = new SKColor(0x80, 0x80, 0x80), Style = SKPaintStyle.Stroke, StrokeWidth = 1, IsAntialias = true };
            using var red = new SKPaint { Color = new SKColor(0xe0, 0, 0), IsAntialias = true };
            using var white = new SKPaint { Color = SKColors.White };
            canvas.Save();
            if (missing.Message is { } message)
            {
                canvas.DrawRect(SKRect.Create(w, h), white);
                using var font = new SKFont(Tahoma, Px(1.2)) { Subpixel = true, Edging = SKFontEdging.Antialias };
                var (left, right, top) = (Px(3.44), w - Px(3.5), Px(0.79));
                canvas.Save();
                canvas.ClipRect(SKRect.Create(w, h));
                var line = "";
                var baseline = top + (Px(1.45) - (font.Metrics.Descent - font.Metrics.Ascent)) / 2 - font.Metrics.Ascent;
                foreach (var word in message.Split(' ', StringSplitOptions.RemoveEmptyEntries))
                {
                    var longer = line.Length == 0 ? word : line + " " + word;
                    if (line.Length > 0 && font.MeasureText(longer) > right - left)
                    {
                        canvas.DrawText(line, left, baseline, font, black);
                        (line, baseline) = (word, baseline + Px(1.45));
                    }
                    else
                        line = longer;
                }
                if (line.Length > 0)
                    canvas.DrawText(line, left, baseline, font, black);
                canvas.Restore();
                using var frame = new SKPaint { Color = SKColors.Black, Style = SKPaintStyle.Stroke, StrokeWidth = Px(0.14), IsAntialias = true };
                canvas.DrawLine(0, Px(0.06), w, Px(0.06), frame);
                canvas.DrawLine(0, h - 0.08f, w, h - 0.08f, frame);
                canvas.DrawLine(Px(0.06), 0, Px(0.06), h, frame);
                canvas.DrawLine(w - 0.08f, 0, w - 0.08f, h, frame);
                // The icon's viewBox of 4 × 5 met in its box of 1.68 × 1.92 pt, centred.
                var scale = Math.Min(Px(1.68) / 4, Px(1.92) / 5);
                canvas.Translate(Px(0.84) + (Px(1.68) - 4 * scale) / 2, Px(0.84) + (Px(1.92) - 5 * scale) / 2);
                canvas.Scale(scale);
                canvas.DrawRect(SKRect.Create(0.5f, 0.5f, 3, 4), white);
                canvas.DrawRect(SKRect.Create(0.5f, 0.5f, 3, 4), grey);
                canvas.DrawRect(SKRect.Create(1.5f, 1.5f, 1, 1), red);
            }
            else
            {
                if (missing.Box is var (boxX, boxY, boxWidth, boxHeight))
                {
                    canvas.Translate((float)boxX, (float)boxY);
                    (w, h) = ((float)boxWidth, (float)boxHeight);
                }
                canvas.DrawRect(SKRect.Create(w, h), white);
                using var frame = new SKPaint { Color = new SKColor(0x6d, 0x6d, 0x6d), Style = SKPaintStyle.Stroke, StrokeWidth = 1 };
                canvas.DrawRect(SKRect.Create(0.5f, 0.5f, w - 1, h - 1), frame);
                canvas.ClipRect(SKRect.Create(7, 7, Math.Max(0, w - 14), Math.Max(0, h - 14)));
                foreach (var (color, x, y, width, height) in PowerPointIcon)
                {
                    using var pixels = new SKPaint { Color = color };
                    canvas.DrawRect(SKRect.Create(7 + x, 7 + y, width, height), pixels);
                }
                // Worded in the viewer's language, as the player words the HTML's.
                using var font = new SKFont(Tahoma, 10.16f) { Edging = SKFontEdging.Alias, Hinting = SKFontHinting.Full };
                var text = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName == "de"
                    ? "Das Bild kann nicht angezeigt werden." : "The picture can't be displayed.";
                var left = (float)missing.TextLeft;
                canvas.DrawText(Ellipsized(text, font, w - 11 - left), left, 17, font, black);
            }
            canvas.Restore();
        }

        void FillRect(SKRect rect, RgbColor color)
        {
            using var brush = Brush(color);
            canvas.DrawRect(rect, brush);
        }

        static SKPaint Brush(RgbColor color) => new() { Color = SkiaScene.Color(color), Style = SKPaintStyle.Fill, IsAntialias = true };

        static SKPaint Pen(RgbColor color, float width) =>
            new() { Color = SkiaScene.Color(color), Style = SKPaintStyle.Stroke, StrokeWidth = width, IsAntialias = true };

        /// <summary>
        /// Whether letters of a size are drawn on just the pixels their scene was made for (see PageScene.Pixel), so many of them
        /// high and neither larger nor smaller, so that they belong on whole ones, and whether Windows hints them there: those that
        /// lie and those of a quarter turn. (Of 59 workbooks at four zooms 25,500 of 269,000 tiles were off Excel's pixels without,
        /// 21,900 with lying letters hinted.)
        /// </summary>
        (bool Whole, bool Hinted) OnScreen(double size)
        {
            if (pixel is not { } point || OnPixels is not { } to || Math.Abs(size / point - Math.Round(size / point)) > 1e-3)
                return default;
            var unit = PxPerPt * point;
            var (a, b, c, d) = (to.ScaleX * unit, to.SkewY * unit, to.SkewX * unit, to.ScaleY * unit);
            if (Math.Abs(a * a + b * b - 1) > 1e-3 || Math.Abs(c * c + d * d - 1) > 1e-3 || Math.Abs(a * c + b * d) > 1e-3)
                return default;
            return (true, Math.Abs(b) < 1e-6 && Math.Abs(c) < 1e-6 || Math.Abs(a) < 1e-6 && Math.Abs(d) < 1e-6);
        }

        /// <summary>
        /// By how much a slanted letter stands beside its place on the screen: Windows' ClearType rounds the pixel its picture begins
        /// at where it should cut it off, so that a letter whose left edge lies in the right half of a pixel comes to stand a whole one
        /// further right (measured with 11 letters of three fonts at 17 angles and 10 sizes: from 0.42 to 0.92 of a pixel; nine letters
        /// of ten follow it, fewer of fonts whose slanted letters it hints). Where the font is smoothed from top to bottom too, the
        /// same goes for its top edge: one further down from 0.54 to 0.94 (1,224 letters of Calibri from 24 pixels on).
        /// </summary>
        SKPoint Aside(SKFont face, uint glyph, bool smooth)
        {
            if (OnPixels is not { } to || glyph > ushort.MaxValue || face.GetGlyphPath((ushort)glyph) is not { } path)
                return default;
            using (path)
            {
                var (left, top) = (double.PositiveInfinity, double.PositiveInfinity);
                foreach (var point in path.Points)
                    (left, top) = (Math.Min(left, point.X * to.ScaleX + point.Y * to.SkewX), Math.Min(top, point.X * to.SkewY + point.Y * to.ScaleY));
                var (right, down) = (left - Math.Floor(left) is >= 0.42 and < 0.92 ? 1 : 0, smooth && top - Math.Floor(top) is >= 0.54 and < 0.94 ? 1 : 0);
                var turn = to.ScaleX * to.ScaleY - to.SkewX * to.SkewY;
                return new SKPoint((right * to.ScaleY - down * to.SkewX) / turn, (down * to.ScaleX - right * to.SkewY) / turn);
            }
        }

        /// <summary>
        /// Text the HTML gives the browser: shaped with its features, every cluster at its place on the baseline, the
        /// glyphs of a cluster after each other; right-to-left text from its right end, its spaces wider by WordSpacing.
        /// </summary>
        void Text(TextItem text)
        {
            var font = text.Font;
            var glyphs = font.GlyphsWithFeatures(text.Text, text.Features, text.RightToLeft, text.Language);
            // Signs that only say where lines may end, and soft hyphens within a line, are no glyphs: fonts show them as a space without width, which
            // readers of a PDF would take for one, so that words fall apart for whoever reads or searches it.
            if (text.Text.AsSpan().ContainsAny("\u00AD\u200B\u2060\uFEFF"))
                glyphs = Array.FindAll(glyphs, g => g.Advance != 0 || text.Text[Math.Min(g.Cluster, text.Text.Length - 1)] is not ('\u00AD' or '\u200B' or '\u2060' or '\uFEFF'));
            if (glyphs.Length == 0)
                return;
            // The glyphs' places before the run's scale (w:w) applies about its start: the positions hold the scale
            // already, the glyphs' own advances do not.
            var places = new double[glyphs.Length];
            if (!text.RightToLeft || text.Placed)
            {
                var (cluster, x, inCluster) = (-1, 0.0, 0.0);
                for (var i = 0; i < glyphs.Length; i++)
                {
                    if (glyphs[i].Cluster != cluster)
                    {
                        cluster = glyphs[i].Cluster;
                        (x, inCluster) = (text.Positions[Math.Min(cluster, text.Positions.Length - 1)] / text.Scale, 0);
                    }
                    places[i] = x + inCluster + glyphs[i].OffsetX * text.Size;
                    inCluster += glyphs[i].Advance * text.Size;
                }
            }
            else
            {
                bool Space(int g) => glyphs[g].Cluster < text.Text.Length && text.Text[glyphs[g].Cluster] == ' ';
                var total = glyphs.Select((g, i) => g.Advance * text.Size + (Space(i) ? text.WordSpacing / text.Scale : 0)).Sum();
                var x = text.Width / text.Scale - total;
                for (var i = 0; i < glyphs.Length; i++)
                {
                    places[i] = x + glyphs[i].OffsetX * text.Size;
                    x += glyphs[i].Advance * text.Size + (Space(i) ? text.WordSpacing / text.Scale : 0);
                }
            }
            // A paint of its own (Word's text fills and outlines): the fill and the stroke its SVG attributes give over the
            // letters' box, as the HTML paints them.
            SKPaint? painted = null, outlined = null;
            var own = text.Paint != null && !text.Hollow && SvgDrawing.Paints(text.Paint,
                SKRect.Create(Px(text.X), Px(text.Y - font.Ascent * text.Size), Px(text.Width), Px((font.Ascent + font.Descent) * text.Size)), Definition, out painted, out outlined);
            if (text.Paint != null && !text.Hollow && !own)
                statistics.Paints++;
            using var fill = own ? painted : text.Hollow ? (text.Shadow ? Brush(RgbColor.White) : null) : Brush(text.Color);
            // Outlined letters 0.14 pt wide, bold of a font without a bold face stroked a 35th of the size wide (in the
            // fill's paint where the text has a paint of its own without an outline).
            using var stroke = own && outlined != null ? outlined
                : text.StrokedBold ? (own ? painted?.Clone() : Pen(text.Color, Px(text.Size / 35)))
                : text.Hollow ? Pen(text.Color, Px(0.14)) : null;
            if (stroke != null && stroke != outlined)
            {
                (stroke.Style, stroke.StrokeWidth) = (SKPaintStyle.Stroke, text.Hollow ? Px(0.14) : Px(text.Size / 35));
                stroke.StrokeMiter = 10;
                stroke.StrokeJoin = text.Hollow ? SKStrokeJoin.Round : SKStrokeJoin.Miter;
            }
            // Bold stroked onto the fill is one shape, filled and stroked at once as Word draws it (text render mode 2):
            // drawn apart, the antialiased edges of the two add up in pixels. Skia's PDF writes it as one path, filled and
            // stroked, under the text set invisibly for search and copy.
            using var bold = fill != null && stroke != null && stroke != outlined && text.StrokedBold ? Bolded(fill, stroke) : null;
            if (TypefaceFor(font, glyphs.Select(g => g.Id), text.Text) is { } typeface)
            {
                var (whole, hinted) = OnScreen(text.Size);
                using var face = new SKFont(typeface, Px(text.Size), (float)text.Scale)
                {
                    Subpixel = !whole, LinearMetrics = true, Hinting = hinted ? SKFontHinting.Normal : SKFontHinting.None, Edging = SKFontEdging.Antialias,
                    SkewX = text.Leaned ? -(float)TextItem.Lean : 0,
                };
                var smooth = whole && !hinted && font.Smooths((int)Math.Round(text.Size / pixel!.Value));
                using var blob = Letters(face, text.Text, glyphs.Length, i =>
                {
                    var at = new SKPoint(Px(text.X + places[i] * text.Scale), Px(text.Y - glyphs[i].OffsetY * text.Size));
                    return (glyphs[i].Id, glyphs[i].Cluster, whole && !hinted ? at + Aside(face, glyphs[i].Id, smooth) : at);
                });
                if (blob == null)
                    return;
                if (bold != null)
                    canvas.DrawText(blob, 0, 0, bold);
                else
                {
                    if (fill != null)
                        canvas.DrawText(blob, 0, 0, fill);
                    if (stroke != null)
                        canvas.DrawText(blob, 0, 0, stroke);
                }
                return;
            }
            var scale = text.Size * PxPerPt / font.UnitsPerEm;
            if (stroke != null)
                stroke.StrokeWidth /= (float)scale;
            if (bold != null)
                bold.StrokeWidth /= (float)scale;
            for (var i = 0; i < glyphs.Length; i++)
            {
                if (Outline(font, glyphs[i].Id) is not { } path)
                    continue;
                canvas.Save();
                canvas.Translate(Px(text.X + places[i] * text.Scale), Px(text.Y - glyphs[i].OffsetY * text.Size));
                canvas.Scale((float)(scale * text.Scale), (float)scale);
                if (bold != null)
                    canvas.DrawPath(path, bold);
                else
                {
                    if (fill != null)
                        canvas.DrawPath(path, fill);
                    if (stroke != null)
                        canvas.DrawPath(path, stroke);
                }
                canvas.Restore();
            }
        }

        /// <summary>
        /// Letters at their places. Into a PDF they go with the text they stand for, each with the place in it where its characters begin
        /// (Cluster): what the font does not say itself (one letter for the "tti" of Formatting, the forms letters take in Arabic, a
        /// letter two characters share, a space left out) its readers search and copy as it was written.
        /// </summary>
        SKTextBlob? Letters(SKFont face, string? text, int count, Func<int, (uint Glyph, int Cluster, SKPoint Place)> letter)
        {
            using var builder = new SKTextBlobBuilder();
            if (subsets == null || string.IsNullOrEmpty(text) || count == 0)
            {
                var drawn = builder.AllocatePositionedRun(face, count);
                var ids = drawn.Glyphs;
                var places = drawn.Positions;
                for (var i = 0; i < count; i++)
                {
                    var (glyph, _, place) = letter(i);
                    (ids[i], places[i]) = ((ushort)glyph, place);
                }
                return builder.Build();
            }
            text = subsets.Read(face.Typeface, text);
            var letters = new (uint Glyph, int Cluster, SKPoint Place)[count];
            for (var i = 0; i < count; i++)
                letters[i] = letter(i);
            var begins = Array.ConvertAll(letters, l => Math.Clamp(l.Cluster, 0, text.Length - 1));
            if (begins[0] > begins[^1] || begins[0] == begins[^1] && text.AsSpan().ContainsAnyInRange('\u0590', '\u08FF'))
                text = Drawn(text, begins);
            else
            {
                // What stands before the first letter (a space without one) goes with it, as what follows a letter goes with that.
                var first = begins.Min();
                begins = Array.ConvertAll(begins, b => b == first ? 0 : b);
            }
            // Where every UTF-16 unit of the text begins in its bytes; halves of characters stand as U+FFFD. What only keeps a line from
            // breaking (U+2060 behind a hyphen of Word's that does not break) is nothing to those who search and copy.
            var bytes = new byte[Encoding.UTF8.GetMaxByteCount(text.Length)];
            var starts = new uint[text.Length];
            var length = 0;
            for (var i = 0; i < text.Length;)
            {
                Rune.DecodeFromUtf16(text.AsSpan(i), out var rune, out var units);
                starts.AsSpan(i, units).Fill((uint)length);
                if (rune.Value != 0x2060 || length == 0)
                    length += rune.EncodeToUtf8(bytes.AsSpan(length));
                i += units;
            }
            var run = builder.AllocatePositionedTextRun(face, count, length);
            bytes.AsSpan(0, length).CopyTo(run.Text);
            var glyphs = run.Glyphs;
            var points = run.Positions;
            var clusters = run.Clusters;
            for (var i = 0; i < count; i++)
                (glyphs[i], points[i], clusters[i]) = ((ushort)letters[i].Glyph, letters[i].Place, starts[begins[i]]);
            return builder.Build();
        }

        /// <summary>
        /// The characters of letters that are read from the right in the order these are drawn, from the left, as Word writes them: marked as
        /// reversed, readers would turn each letter's by itself. A space without a letter of its own is left out: it goes with the letter before
        /// it and would stand on the other side of that; readers find such gaps by the letters' places.
        /// </summary>
        /// <param name="begins">Where each letter's characters begin, in the text and then in what is returned.</param>
        static string Drawn(string text, int[] begins)
        {
            var all = begins.Distinct().Order().ToList();
            var drawn = new StringBuilder(text.Length);
            for (int i = 0, last = -1; i < begins.Length; i++)
            {
                var at = begins[i];
                if (at == last)
                {
                    begins[i] = begins[i - 1];
                    continue;
                }
                var next = all.BinarySearch(at) + 1;
                var own = text[at..(next < all.Count ? all[next] : text.Length)];
                (begins[i], last) = (drawn.Length, at);
                drawn.Append(own.AsSpan().TrimEnd() is { Length: > 0 } letter ? letter : own);
            }
            return drawn.ToString();
        }

        /// <summary>A fill and the stroke that emboldens it as one paint, filling and stroking at once (see Text).</summary>
        static SKPaint Bolded(SKPaint fill, SKPaint stroke)
        {
            var bold = fill.Clone();
            (bold.Style, bold.StrokeWidth, bold.StrokeMiter, bold.StrokeJoin) = (SKPaintStyle.StrokeAndFill, stroke.StrokeWidth, stroke.StrokeMiter, stroke.StrokeJoin);
            return bold;
        }

        /// <summary>Glyphs from their outlines, as the HTML's glyph paths stand (see HtmlScene).</summary>
        void Glyphs(GlyphsItem item)
        {
            var data = item.Font;
            var scale = item.Size * PxPerPt / data.UnitsPerEm;
            canvas.Save();
            canvas.Translate(Px(item.X), Px(item.Y));
            canvas.Scale((float)scale);
            if (item.SyntheticItalic)
                canvas.Skew(-(float)TextItem.Lean, 0);
            using var fill = item.Hollow ? (item.Shadow ? Brush(RgbColor.White) : null) : Brush(item.Color);
            using var stroke = item.Hollow ? Pen(item.Color, (float)(0.14 * PxPerPt / scale))
                : item.SyntheticBold ? Pen(item.Color, (float)(data.UnitsPerEm / 35.0)) : null;
            if (stroke != null)
                stroke.StrokeJoin = item.Hollow ? SKStrokeJoin.Round : SKStrokeJoin.Miter;
            // Synthetic bold as one shape, filled and stroked at once (see Text).
            using var bold = fill != null && stroke != null && !item.Hollow ? Bolded(fill, stroke) : null;
            foreach (var glyph in item.Glyphs)
            {
                if (Outline(data, glyph.Id) is not { } path)
                    continue;
                canvas.Save();
                if (glyph.TurnX is { } middle)
                    canvas.RotateDegrees(-90, (float)middle, (float)(-data.EmMiddle * data.UnitsPerEm));
                canvas.Translate((float)glyph.X, (float)glyph.Y);
                if (Math.Abs(item.Scale - 1) > 1e-6)
                    canvas.Scale((float)item.Scale, 1);
                if (bold != null)
                    canvas.DrawPath(path, bold);
                else
                {
                    if (fill != null)
                        canvas.DrawPath(path, fill);
                    if (stroke != null)
                        canvas.DrawPath(path, stroke);
                }
                canvas.Restore();
            }
            canvas.Restore();
        }

        /// <summary>A glyph of an equation, the one its layout chose (a script form, a stretched variant).</summary>
        void MathGlyph(MathGlyphItem item)
        {
            using var fill = Brush(item.Color);
            // In a PDF the parts of a stretched sign after its first are drawn: as letters they would be text of their own.
            var text = item.Character ?? item.Text;
            if ((subsets == null || text != null) && TypefaceFor(item.Font, [item.Glyph], text) is { } typeface)
            {
                using var face = new SKFont(typeface, Px(item.Size)) { Subpixel = true, LinearMetrics = true, Hinting = SKFontHinting.None, Edging = SKFontEdging.Antialias };
                using var blob = Letters(face, text, 1, _ => (item.Glyph, 0, new SKPoint(Px(item.X), Px(item.Y))));
                if (blob != null)
                    canvas.DrawText(blob, 0, 0, fill);
                return;
            }
            if (Outline(item.Font, item.Glyph) is not { } path)
                return;
            canvas.Save();
            canvas.Translate(Px(item.X), Px(item.Y));
            canvas.Scale((float)(item.Size * PxPerPt / item.Font.UnitsPerEm));
            canvas.DrawPath(path, fill);
            canvas.Restore();
        }

        /// <summary>A label ending at its point: its glyphs at their advances.</summary>
        void Label(LabelItem label)
        {
            var glyphs = label.Font.GlyphsWithFeatures(label.Text, []);
            var x = label.X - glyphs.Sum(g => g.Advance * label.Size);
            var scale = label.Size * PxPerPt / label.Font.UnitsPerEm;
            using var fill = Brush(label.Color);
            if (glyphs.Length > 0 && TypefaceFor(label.Font, glyphs.Select(g => g.Id), label.Text) is { } typeface)
            {
                using var face = new SKFont(typeface, Px(label.Size)) { Subpixel = true, LinearMetrics = true, Hinting = SKFontHinting.None, Edging = SKFontEdging.Antialias };
                using var blob = Letters(face, label.Text, glyphs.Length, i =>
                {
                    var place = new SKPoint(Px(x + glyphs[i].OffsetX * label.Size), Px(label.Y - glyphs[i].OffsetY * label.Size));
                    x += glyphs[i].Advance * label.Size;
                    return (glyphs[i].Id, glyphs[i].Cluster, place);
                });
                if (blob != null)
                    canvas.DrawText(blob, 0, 0, fill);
                return;
            }
            foreach (var glyph in glyphs)
            {
                if (Outline(label.Font, glyph.Id) is { } path)
                {
                    canvas.Save();
                    canvas.Translate(Px(x + glyph.OffsetX * label.Size), Px(label.Y - glyph.OffsetY * label.Size));
                    canvas.Scale((float)scale);
                    canvas.DrawPath(path, fill);
                    canvas.Restore();
                }
                x += glyph.Advance * label.Size;
            }
        }

        static readonly Regex Blending = new(@"mix-blend-mode:\s*([\w-]+)", RegexOptions.Compiled);

        void ShapePath(ShapePathItem item)
        {
            // Its blending with what lies behind it (a fill overlay's, see SlideRenderer): the path drawn on a layer that
            // blends so.
            if (Blending.Match(item.Attributes) is { Success: true } blending && SvgDrawing.BlendMode(blending.Groups[1].Value) is { } mode && mode != SKBlendMode.SrcOver)
            {
                using var layer = new SKPaint { BlendMode = mode };
                canvas.SaveLayer(layer);
                ShapePath(item with { Attributes = Blending.Replace(item.Attributes, "") });
                canvas.Restore();
                return;
            }
            using var path = SKPath.ParseSvgPathData(item.Data);
            if (path == null)
                return;
            // Subpaths of a geometry overlap as PowerPoint fills them (alternate), where the attributes say so.
            if (item.Attributes.Contains("fill-rule=\"evenodd\"", StringComparison.Ordinal))
                path.FillType = SKPathFillType.EvenOdd;
            Shape(path, item.Fill, item.Outline, item.Attributes, item.DashesClosed);
        }

        static readonly Regex StrokeWidth = new("(?<![\\w-])stroke-width=\"([^\"]+)\"", RegexOptions.Compiled);

        /// <summary>
        /// An outline filled and stroked as DrawingML gives it: a picture stretched over it, a gradient as the SVG
        /// attributes paint it (see Served), else its own paint; the outline's gradient or pattern over its bounds.
        /// Without antialiasing where the attributes ask for crisp edges (PowerPoint's axis-aligned rectangles and lines,
        /// every edge on the nearest pixel, see SlideRenderer; a thinner outline as SvgDrawing.Crisp draws it).
        /// </summary>
        void Shape(SKPath path, Fill fill, Outline? outline, string attributes, bool dashesClosed)
        {
            var smooth = !attributes.Contains("shape-rendering=\"crispEdges\"", StringComparison.Ordinal);
            if (fill is PictureFill { Tiling: null } picture)
                Stretched(picture, path, smooth);
            else if (fill is SlideFill { Fill: PictureFill behind } slide)
                Behind(path, slide, behind, smooth);
            else if (fill is SlideFill { Fill: PatternFill { Hatch: { } lines } ruled } level)
                Ruled(path, ruled, lines, level.Width, level.Height, level.ToShape, smooth);
            else if (((fill is GradientFill or SlideFill { Fill: GradientFill } ? Served(attributes, "fill", path.Bounds) : null) ?? Paint(fill, path.Bounds)) is { } brush)
            {
                brush.IsAntialias = smooth;
                canvas.DrawPath(path, brush);
                brush.Dispose();
            }
            if (outline is { Visible: true })
            {
                using var pen = Pen(outline, dashesClosed);
                // The width the attributes draw it with, where SlideRenderer puts it on whole pixels as PowerPoint does
                // (the dashes keep the outline's own).
                if (!outline.Hair && StrokeWidth.Match(attributes) is { Success: true } drawn
                    && float.TryParse(drawn.Groups[1].Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var drawnWidth))
                    pen.StrokeWidth = drawnWidth;
                // Dashes keep their antialiasing: the browser smooths their ends (LibreOffice's sd/tdf126741: a 1 px
                // lgDashDotDot line beginning half a pixel in, its dashes' ends half covered as in PowerPoint's picture).
                if (!smooth && pen.PathEffect == null)
                    SvgDrawing.Crisp(pen, OnPixels);
                // A gradient or a pattern along the outline, over the path's bounds as its fill would lie.
                using var paint = outline.Fill is GradientFill or PatternFill
                    ? (outline.Fill is GradientFill ? Served(attributes, "stroke", path.Bounds) : null) ?? Paint(outline.Fill, path.Bounds)
                    : null;
                if (paint?.Shader is { } shader)
                    pen.Shader = shader;
                canvas.DrawPath(path, pen);
            }
        }

        /// <summary>
        /// A gradient as the item's SVG attributes paint it with a server among the page's definitions (as SvgPaint
        /// writes it: PowerPoint's blends, angles in the unit square, path gradients as trapezoids), or null; over
        /// bounds in a user space whose origin lies at <paramref name="origin"/>.
        /// </summary>
        SKPaint? Served(string attributes, string property, SKRect bounds, SKPoint origin = default)
        {
            if (Regex.Match(attributes, "(?<![\\w-])" + property + "=\"url\\(#([^)\"]+)\\)\"") is not { Success: true } named
                || Definition(named.Groups[1].Value) is not { } server)
                return null;
            var opacity = Regex.Match(attributes, "(?<![\\w-])" + property + "-opacity=\"([^\"]+)\"") is { Success: true } given
                && double.TryParse(given.Groups[1].Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var o) ? o : 1;
            return SvgDrawing.Shader(server, bounds, opacity, Definition, located) is { } shader
                ? new SKPaint { Shader = origin.IsEmpty ? shader : shader.WithLocalMatrix(SKMatrix.CreateTranslation(origin.X, origin.Y)), Style = SKPaintStyle.Fill, IsAntialias = true }
                : null;
        }

        /// <summary>
        /// A picture stretched over what a path fills (a slide's picture, its fill rectangle within the path's box, its
        /// crop beyond), cut at the path (with its edges antialiased where <paramref name="smooth"/>), as SvgPaint's
        /// pattern of it draws it.
        /// </summary>
        void Stretched(PictureFill fill, SKPath path, bool smooth = true)
        {
            var bounds = fill.Boxed ? Whole(path.Bounds) : path.Bounds;
            var (w, h) = (bounds.Width, bounds.Height);
            var (fl, ft, fr, fb) = fill.FillRect;
            var (sl, st, sr, sb) = fill.SourceRect;
            var (innerW, innerH) = (w * (1 - fl - fr), h * (1 - ft - fb));
            var (fullW, fullH) = (innerW / Math.Max(1e-6, 1 - sl - sr), innerH / Math.Max(1e-6, 1 - st - sb));
            var (x, y) = (bounds.Left + w * fl - sl * fullW, bounds.Top + h * ft - st * fullH);
            // Its recoloring (see BlipEffects) through the filter its primitives make, as the HTML's filter of them.
            using var recolored = fill.Filter != null ? Recoloring(fill.Filter) : null;
            if (fill.Filter != null && recolored == null)
                statistics.Effects++;
            canvas.Save();
            canvas.ClipPath(path, antialias: smooth);
            var whole = SKRect.Create((float)x, (float)y, (float)fullW, (float)fullH);
            // The layer no larger than the filter's region (the picture and a tenth round it, as SVG's) where the path cuts it: a PDF's is a
            // picture of its own, else as large as the page.
            if (recolored != null)
                canvas.SaveLayer(SKRect.Intersect(FilterRegion(whole), bounds) is { IsEmpty: false } part ? part : FilterRegion(whole), recolored);
            Picture(fill.Image, whole, null);
            if (recolored != null)
                canvas.Restore();
            canvas.Restore();
        }

        /// <summary>
        /// The whole pixels of the bitmap a rectangle takes, each of its edges rounded, which a picture in it fills as PowerPoint draws it (see FramePlace.Boxed);
        /// the rectangle itself where it is turned or in perspective, or drawn on no pixels.
        /// </summary>
        SKRect Whole(SKRect r)
        {
            if (OnPixels is not { } matrix || matrix.SkewX != 0 || matrix.SkewY != 0 || matrix.Persp0 != 0 || matrix.Persp1 != 0 || !matrix.TryInvert(out var back))
                return r;
            // A hair below the half is as far as single numbers tell places on a slide apart.
            static (float From, float To) Side(float from, float to)
            {
                var start = MathF.Floor(from + 0.4999f);
                return (start, Math.Max(start + 1, MathF.Floor(to + 0.4999f)));
            }
            var seen = matrix.MapRect(r);
            var (across, down) = (Side(seen.Left, seen.Right), Side(seen.Top, seen.Bottom));
            return back.MapRect(new SKRect(across.From, down.From, across.To, down.To));
        }

        /// <summary>
        /// A shape filled with the slide's picture background: the part of the background behind it, the picture drawn over
        /// the slide (stretched with its fill rectangle, crop and recoloring, or tiled) in the shape's coordinates, cut at
        /// the path (see Stretched), as SvgPaint's pattern of the slide draws it.
        /// </summary>
        void Behind(SKPath path, SlideFill slide, PictureFill picture, bool smooth = true)
        {
            var (a, b, c, d, e, f) = slide.ToShape;
            var area = SKRect.Create((float)slide.Width, (float)slide.Height);
            canvas.Save();
            canvas.ClipPath(path, antialias: smooth);
            canvas.Concat(new SKMatrix { ScaleX = (float)a, SkewY = (float)b, SkewX = (float)c, ScaleY = (float)d, TransX = (float)e, TransY = (float)f, Persp2 = 1 });
            if (picture.Tiling == null)
            {
                using var whole = new SKPath();
                whole.AddRect(area);
                Stretched(picture, whole);
            }
            else if (Paint(picture, area) is { } tiles)
            {
                canvas.DrawRect(area, tiles);
                tiles.Dispose();
            }
            canvas.Restore();
        }

        /// <summary>A hatch as the lines it is, cut at the path: as thin as LibreOffice prints them, in a picture of pixels one of these wide.</summary>
        void Ruled(SKPath path, PatternFill pattern, HatchLines lines, double width, double height, (double A, double B, double C, double D, double E, double F) placed, bool smooth = true)
        {
            canvas.Save();
            canvas.ClipPath(path, antialias: smooth);
            if (pattern.Background.A > 0)
            {
                using var ground = Brush(pattern.Background);
                canvas.DrawPath(path, ground);
            }
            var (a, b, c, d, e, f) = placed;
            canvas.Concat(new SKMatrix { ScaleX = (float)a, SkewY = (float)b, SkewX = (float)c, ScaleY = (float)d, TransX = (float)e, TransY = (float)f, Persp2 = 1 });
            using var all = new SKPath();
            foreach (var (from, to) in lines.Through(width, height))
            {
                all.MoveTo((float)from.X, (float)from.Y);
                all.LineTo((float)to.X, (float)to.Y);
            }
            using var pen = new SKPaint { Color = SkiaScene.Color(pattern.Foreground), Style = SKPaintStyle.Stroke, StrokeWidth = OnPixels != null ? 0 : (float)(HatchLines.Width * PxPerPt), IsAntialias = true };
            canvas.DrawPath(all, pen);
            canvas.Restore();
        }

        /// <summary>Where a picture's recoloring reaches at most: the picture and a tenth of it round it, an SVG filter's region by default.</summary>
        static SKRect FilterRegion(SKRect picture) => SKRect.Inflate(picture, picture.Width * 0.1f, picture.Height * 0.1f);

        /// <summary>The pictures recolored so far, by picture and filter primitives.</summary>
        readonly Dictionary<(SKImage, string), SKImage?> recolorings = [];

        /// <summary>A picture through its recoloring (its filter primitives, see BlipEffects), made once; null where they do not draw.</summary>
        SKImage? Recolored(SKImage image, string primitives)
        {
            if (recolorings.TryGetValue((image, primitives), out var made))
                return made;
            using var paint = Recoloring(primitives);
            using var surface = paint != null ? SKSurface.Create(new SKImageInfo(image.Width, image.Height, SKColorType.Rgba8888, SKAlphaType.Premul)) : null;
            if (surface != null)
            {
                surface.Canvas.SaveLayer(paint);
                surface.Canvas.DrawImage(image, 0, 0);
                surface.Canvas.Restore();
                made = surface.Snapshot();
            }
            return recolorings[(image, primitives)] = made;
        }

        /// <summary>A layer's paint drawing a picture's recoloring, from its filter primitives (see BlipEffects), or null.</summary>
        static SKPaint? Recoloring(string primitives)
        {
            try
            {
                return SvgDrawing.Filter(System.Xml.Linq.XElement.Parse($"<filter xmlns=\"http://www.w3.org/2000/svg\">{primitives}</filter>")) is { } filter
                    ? new SKPaint { ImageFilter = filter } : null;
            }
            catch (System.Xml.XmlException)
            {
                return null;
            }
        }

        /// <summary>
        /// A run of slide text from its glyphs' outlines in pixels (see GlyphRunItem), filled with its paint over the paint's box. A
        /// PDF holds it as text, which its readers search and copy: plain letters are set in their font, those with a paint or an
        /// outline of their own or an imitated bold lie over letters nobody sees.
        /// </summary>
        void GlyphRun(GlyphRunItem run)
        {
            var plain = run.Paint == null && run.Outline is not { Visible: true } && !run.Bold;
            if (subsets != null && run.Glyphs.Count > 0 && run.Glyphs.TrueForAll(g => g.Stretch == null) && TypefaceFor(run.Font, run.Glyphs.Select(g => g.Glyph), run.Text) is { } typeface)
            {
                using var face = new SKFont(typeface, (float)(run.Scale * run.Font.UnitsPerEm))
                {
                    Subpixel = true, LinearMetrics = true, Hinting = SKFontHinting.None, Edging = SKFontEdging.Antialias,
                    SkewX = run.Italic ? -(float)GlyphOutlines.ImitatedItalic : 0,
                };
                using var blob = Letters(face, run.Text, run.Glyphs.Count, i => (run.Glyphs[i].Glyph, run.Glyphs[i].Cluster,
                    new SKPoint((float)(run.X + run.Glyphs[i].X * run.Scale), (float)(run.Y + run.Glyphs[i].Y * run.Scale))));
                using var letters = Brush(plain ? run.Color : run.Color with { A = 1 / 255.0 });
                if (blob != null)
                    canvas.DrawText(blob, 0, 0, letters);
                if (plain)
                    return;
            }
            using var path = new SKPath();
            var origin = SKMatrix.CreateTranslation((float)run.X, (float)run.Y).PreConcat(SKMatrix.CreateScale((float)run.Scale, (float)run.Scale));
            foreach (var glyph in run.Glyphs)
            {
                if (Outline(run.Font, glyph.Glyph, run.Bold, run.Italic) is not { } outline)
                    continue;
                var placed = origin.PreConcat(SKMatrix.CreateTranslation((float)glyph.X, (float)glyph.Y));
                if (glyph.Stretch is { } k)
                    placed = placed.PreConcat(SKMatrix.CreateScale(1, (float)k));
                path.AddPath(outline, in placed);
            }
            var (bx, by, bw, bh) = run.PaintBox;
            var box = SKRect.Create((float)bx, (float)by, (float)bw, (float)bh);
            if (run.Paint is PictureFill { Tiling: null } picture)
            {
                // A picture stretched over the line box, cut at the glyphs.
                canvas.Save();
                canvas.ClipPath(path, antialias: true);
                using var area = new SKPath();
                area.AddRect(box);
                Stretched(picture, area);
                canvas.Restore();
            }
            // A gradient as the HTML paints it (PowerPoint's blends): a rectangle three boxes wide and high around the
            // line box, in a user space at the box's corner, masked by the glyphs.
            else if (((run.Paint is GradientFill ? Served(run.PaintAttributes, "fill", SKRect.Create((float)-bw, (float)-bh, (float)(3 * bw), (float)(3 * bh)), box.Location) : null)
                ?? (run.Paint is { } paint ? Paint(paint, box) : Brush(run.Color))) is { } fill)
            {
                canvas.DrawPath(path, fill);
                fill.Dispose();
            }
            if (run.Outline is { Visible: true } line)
            {
                using var pen = Pen(line);
                canvas.DrawPath(path, pen);
            }
        }

        /// <summary>
        /// Slide text the browser sets (see SvgTextItem): its glyphs shaped as the browser shapes them, every cluster at
        /// its place, right-to-left text from its right end; a plain underline and strikethrough from the font's metrics.
        /// </summary>
        void SvgText(SvgTextItem item)
        {
            var font = item.Font;
            var glyphs = font.Glyphs(item.Text, item.Kerning, item.RightToLeft);
            if (glyphs.Length == 0 || item.Positions.Length == 0)
                return;
            var size = item.Size;
            var places = new double[glyphs.Length];
            if (!item.RightToLeft)
            {
                var (cluster, x, inCluster) = (-1, 0.0, 0.0);
                for (var i = 0; i < glyphs.Length; i++)
                {
                    if (glyphs[i].Cluster != cluster)
                    {
                        cluster = glyphs[i].Cluster;
                        (x, inCluster) = (item.Positions[Math.Min(cluster, item.Positions.Length - 1)], 0);
                    }
                    places[i] = x + inCluster + glyphs[i].OffsetX * size;
                    inCluster += glyphs[i].Advance * size;
                }
            }
            else
            {
                // Right-to-left text goes whole to the left of its right end, the x the HTML gives the browser (Positions
                // hold its characters' places, the first character's at the right).
                var rightEnd = Regex.Match(item.Placement, "x=\"([^\"]+)\"") is { Success: true } end
                    && double.TryParse(end.Groups[1].Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var given)
                    ? given : item.Positions.Min() + item.Width;
                var x = rightEnd - glyphs.Sum(g => (g.Advance + g.Kerning) * size);
                for (var i = 0; i < glyphs.Length; i++)
                {
                    places[i] = x + glyphs[i].OffsetX * size;
                    x += (glyphs[i].Advance + glyphs[i].Kerning) * size;
                }
            }
            using var fill = Brush(item.Color);
            if (TypefaceFor(font, glyphs.Select(g => g.Id), item.Text) is { } typeface)
            {
                // Small text, which PowerPoint hints onto the pixel grid (see TextRenderer.HintedBelow), hinted and its
                // glyphs on whole pixels as the browser draws it (measured over all decks: other projects' 94.3 → 94.8 %,
                // the generated 98.2 → 98.5 %; the three strengths of hinting alike).
                using var face = new SKFont(typeface, (float)size)
                {
                    Subpixel = false, LinearMetrics = true, Hinting = SKFontHinting.Normal, Edging = SKFontEdging.Antialias,
                    // Italic of a font without an italic face leans, bold of one without a bold face is imitated as the browser does.
                    SkewX = item.Leaned ? -(float)GlyphOutlines.ImitatedItalic : 0, Embolden = item.Bold && !typeface.IsBold,
                };
                using var blob = Letters(face, item.Text, glyphs.Length,
                    i => (glyphs[i].Id, glyphs[i].Cluster, new SKPoint((float)places[i], (float)(item.Y - glyphs[i].OffsetY * size))));
                if (blob != null)
                    canvas.DrawText(blob, 0, 0, fill);
            }
            else
            {
                var scale = size / font.UnitsPerEm;
                for (var i = 0; i < glyphs.Length; i++)
                {
                    if (Outline(font, glyphs[i].Id) is not { } path)
                        continue;
                    canvas.Save();
                    canvas.Translate((float)places[i], (float)(item.Y - glyphs[i].OffsetY * size));
                    canvas.Scale((float)scale);
                    canvas.DrawPath(path, fill);
                    canvas.Restore();
                }
            }
        }

        /// <summary>
        /// Items recorded as a picture in this canvas's coordinates (bounded by what they draw), for drawing them through
        /// an image filter or more than once.
        /// </summary>
        /// <param name="shaped">
        /// Whether it only goes through filters, which make pictures of it in a PDF too: large letters are drawn from their outlines then. Set as text they would
        /// stand at whole dots of the picture, and their shadows up to half a dot beside them.
        /// </param>
        /// <param name="leading">Whether links lead on where the items stand: not where they are only drawn elsewhere, or once more.</param>
        SKPicture Record(List<SceneItem> items, bool shaped = false, bool leading = true)
        {
            using var recorder = new SKPictureRecorder();
            // With a bounding box hierarchy the picture's bounds shrink to what it draws.
            var recording = recorder.BeginRecording(SKRect.Create(-1e6f, -1e6f, 2e6f, 2e6f), useRTree: true);
            // The recording starts at this canvas's origin; patterns still align to the page.
            var at = page.TryInvert(out var inverse) ? inverse.PreConcat(canvas.TotalMatrix) : canvas.TotalMatrix;
            var origin = at.TryInvert(out var back) ? back : SKMatrix.Identity;
            new Drawer(recording, statistics, origin, pictures, glyphs, definitions, exactDashes, pixels: OnPixels, subsets: shaped ? null : subsets, shown: shown, filtered: OnFiltered, located: located,
                leads: leading ? leads : null).Draw(items);
            return recorder.EndRecording();
        }

        /// <summary>Items drawn through what an effect list draws (see Effects), as they are without one.</summary>
        void Effected(EffectModel? effects, List<SceneItem> items)
        {
            if (effects == null)
            {
                Draw(items);
                return;
            }
            using var picture = Record(items);
            Effects(effects, picture, items);
        }

        /// <summary>
        /// Items as they are, by the picture recorded of them, or one by one where the page's links or places are asked for,
        /// which a recording does not give.
        /// </summary>
        void Plain(SKPicture picture, List<SceneItem> items)
        {
            if (links != null || places != null || Marks != null)
                Draw(items);
            else
                canvas.DrawPicture(picture);
        }

        /// <summary>
        /// A picture drawn with an effect list (see EffectModel), as SVG's filter primitives draw it (see SvgEffects.Filter):
        /// its shadow and glow behind it, the picture itself, its inner shadow on it. The picture goes through a filter
        /// only where it is blurred or its edges are softened, so that its text and pictures stay what they are.
        /// </summary>
        void Effects(EffectModel model, SKPicture picture, List<SceneItem> items)
        {
            // Skia draws nothing of a filter where what it takes lies outside the layer's bounds: with the glow in them the
            // outermost of it shows alone too.
            var around = model.Glow is { } round ? (float)(round.Dilate + 3 * round.Sigma) : 0;
            var bounds = SKRect.Inflate(picture.CullRect, around, around);
            using var outlined = subsets == null ? null : Record(items, shaped: true, leading: false);
            void Through(SKImageFilter? filter)
            {
                if (filter == null)
                    return;
                using var paint = new SKPaint { ImageFilter = filter };
                canvas.SaveLayer(bounds, paint);
                canvas.DrawPicture(outlined ?? picture);
                canvas.Restore();
            }
            Marks?.Settle(canvas);
            Silhouette? Whole(double reach) => Silhouette.Of(picture, OnFiltered, canvas.LocalClipBounds, reach)?.Solid();
            var own = Own(model, model.SoftEdge is { } soft ? Whole(soft.Erode + 3 * soft.Sigma) : null);
            Through(Outer(model, own, model.Glow is { } glow && own == null ? Whole(glow.Dilate + 3 * glow.Sigma) : null));
            if (model.Source)
            {
                if (own != null)
                {
                    Marks?.Enter(items, canvas);
                    Through(own);
                    Marks?.Leave();
                }
                else
                    Plain(picture, items);
            }
            // On a blurred or softened drawing it is part of what is blurred.
            if (own == null)
                Through(Inner(model));
        }

        /// <summary>
        /// The filter of an effect list's shadow and glow, merged in this order, of the drawing as its own effects leave it
        /// (<paramref name="own"/>, null for as it is); null without them.
        /// </summary>
        static SKImageFilter? Outer(EffectModel model, SKImageFilter? own, Silhouette? silhouette)
        {
            var layers = new List<SKImageFilter>();
            if (model.Glow is { } glow)
            {
                var halves = Html.SvgEffects.Disc(glow.Dilate);
                var grown = silhouette?.Grown(halves) ?? SKImageFilter.CreateMerge([.. halves.Select(h => SKImageFilter.CreateDilate((float)h.X, (float)h.Y, Solid(own)))]);
                layers.Add(Colored(glow.Color, SKImageFilter.CreateBlur((float)glow.Sigma, (float)glow.Sigma, grown)));
            }
            if (model.Shadow is { } shadow)
            {
                // The drawing casts it with its glow.
                var cast = layers.Count > 0 ? SKImageFilter.CreateMerge([layers[0], own ?? SKImageFilter.CreateOffset(0, 0)]) : own;
                var dropped = SKImageFilter.CreateDropShadowOnly((float)shadow.Dx, (float)shadow.Dy, (float)shadow.Sigma, (float)shadow.Sigma, SkiaScene.Color(shadow.Color), cast);
                if (!model.GlowDrawn)
                    layers.Clear();
                layers.Insert(0, dropped);
            }
            return layers.Count switch { 0 => null, 1 => layers[0], _ => SKImageFilter.CreateMerge([.. layers]) };
        }

        /// <summary>The filter of an effect list's blur and soft edges on the drawing itself (with its inner shadow); null without them.</summary>
        static SKImageFilter? Own(EffectModel model, Silhouette? silhouette)
        {
            if (model.Blur == null && model.SoftEdge == null)
                return null;
            // The drawing with its inner shadow on it.
            var own = SKImageFilter.CreateOffset(0, 0);
            if (Inner(model) is { } inner)
                own = SKImageFilter.CreateMerge([own, inner]);
            if (model.SoftEdge is { } soft)
            {
                var halves = Html.SvgEffects.Disc(soft.Erode);
                var shrunk = silhouette?.Shrunk(halves) ?? halves.Select(h => SKImageFilter.CreateErode((float)h.X, (float)h.Y, Solid()))
                    .Aggregate((one, two) => SKImageFilter.CreateBlendMode(SKBlendMode.SrcIn, one, two));
                own = SKImageFilter.CreateBlendMode(SKBlendMode.SrcIn, SKImageFilter.CreateBlur((float)soft.Sigma, (float)soft.Sigma, shrunk), own);
            }
            if (model.Blur is { } blur)
                own = model.BlurWithin is var (x, y, w, h)
                    ? SKImageFilter.CreateBlur((float)blur, (float)blur, own, SKRect.Create((float)x, (float)y, (float)w, (float)h))
                    : SKImageFilter.CreateBlur((float)blur, (float)blur, own);
            return own;
        }

        /// <summary>The filter of an effect list's inner shadow: what lies outside the silhouette, blurred, moved and colored, kept within it.</summary>
        static SKImageFilter? Inner(EffectModel model)
        {
            if (model.InnerShadow is not { } inner)
                return null;
            var outside = SKImageFilter.CreateBlendMode(SKBlendMode.SrcOut, Alpha(), SKImageFilter.CreateShader(SKShader.CreateColor(SKColors.Black)));
            var moved = SKImageFilter.CreateOffset((float)inner.Dx, (float)inner.Dy, SKImageFilter.CreateBlur((float)inner.Sigma, (float)inner.Sigma, outside));
            return SKImageFilter.CreateBlendMode(SKBlendMode.SrcIn, Alpha(), Colored(inner.Color, moved));
        }

        /// <summary>The drawing's alpha alone, in black (SVG's SourceAlpha).</summary>
        static SKImageFilter Alpha() =>
            SKImageFilter.CreateColorFilter(SKColorFilter.CreateColorMatrix([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0]));

        /// <summary>The drawing's silhouette, or that of what is given: black and opaque wherever it is not clear.</summary>
        static SKImageFilter Solid(SKImageFilter? input = null) =>
            SKImageFilter.CreateColorFilter(SKColorFilter.CreateColorMatrix([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 0]), input);

        /// <summary>A color where the input is, as opaque as it is.</summary>
        static SKImageFilter Colored(RgbColor color, SKImageFilter input) =>
            SKImageFilter.CreateColorFilter(SKColorFilter.CreateBlendMode(SkiaScene.Color(color), SKBlendMode.SrcIn), input);

        /// <summary>
        /// A reflection of what a picture holds: its copy under the reflection's transform, blurred, faded by a white
        /// gradient's alpha along the fade (see SvgEffects.ReflectionOf).
        /// </summary>
        void Reflection(ReflectionModel reflection, SKPicture picture)
        {
            Marks?.Settle(canvas);
            var transform = Matrix(reflection.Transform);
            var bounds = transform.MapRect(picture.CullRect);
            bounds.Inflate((float)(3 * reflection.Sigma + 1), (float)(3 * reflection.Sigma + 1));
            canvas.SaveLayer(bounds, null);
            using (var blur = reflection.Blurred ? new SKPaint { ImageFilter = SKImageFilter.CreateBlur((float)reflection.Sigma, (float)reflection.Sigma) } : null)
            {
                canvas.Save();
                if (reflection.Cut is var (x, y, w, h))
                    canvas.ClipRect(transform.MapRect(SKRect.Create((float)x, (float)y, (float)w, (float)h)));
                canvas.DrawPicture(picture, in transform, blur);
                canvas.Restore();
            }
            // The fade on a layer of its own that goes on the reflection DstIn: drawn with DstIn itself, Skia's PDF
            // loses it (the reflection stood whole there).
            using var fading = new SKPaint { BlendMode = SKBlendMode.DstIn };
            canvas.SaveLayer(bounds, fading);
            using var fade = new SKPaint
            {
                Shader = SKShader.CreateLinearGradient(new SKPoint((float)reflection.From.X, (float)reflection.From.Y), new SKPoint((float)reflection.To.X, (float)reflection.To.Y),
                    [SKColors.White.WithAlpha((byte)Math.Round(Math.Clamp(reflection.FromAlpha, 0, 1) * 255)), SKColors.White.WithAlpha((byte)Math.Round(Math.Clamp(reflection.ToAlpha, 0, 1) * 255))],
                    SKShaderTileMode.Clamp),
            };
            canvas.DrawRect(bounds, fade);
            canvas.Restore();
            canvas.Restore();
        }

        /// <summary>A decoded picture: an image, or an SVG picture's drawing.</summary>
        internal readonly record struct Decoded(SKImage? Image, SvgDrawing? Drawing);

        void ShapeEllipse(ShapeEllipseItem item)
        {
            using var path = new SKPath();
            path.AddOval(SKRect.Create((float)(item.X - item.RadiusX), (float)(item.Y - item.RadiusY), (float)(2 * item.RadiusX), (float)(2 * item.RadiusY)));
            path.Transform(SKMatrix.CreateRotationDegrees((float)item.Angle, (float)item.X, (float)item.Y));
            if (Paint(item.Fill, path.Bounds) is { } fill)
            {
                canvas.DrawPath(path, fill);
                fill.Dispose();
            }
        }

        /// <summary>A DrawingML fill as a paint over the bounds of what it fills; null for none (and pictures, see Picture).</summary>
        SKPaint? Paint(Fill fill, SKRect bounds)
        {
            switch (fill)
            {
                case SolidFill solid:
                    return Brush(solid.Color);
                case GradientFill { Stops.Count: > 0 } gradient:
                {
                    var colors = gradient.Stops.Select(s => SkiaScene.Color(s.Color)).ToArray();
                    var positions = gradient.Stops.Select(s => (float)Math.Clamp(s.Position, 0, 1)).ToArray();
                    SKShader shader;
                    if (gradient.Path == null)
                    {
                        var angle = (gradient.Angle ?? 0) * Math.PI / 180;
                        var (dx, dy) = (Math.Cos(angle), Math.Sin(angle));
                        var half = (Math.Abs(bounds.Width * dx) + Math.Abs(bounds.Height * dy)) / 2;
                        var (cx, cy) = (bounds.MidX, bounds.MidY);
                        shader = SKShader.CreateLinearGradient(new SKPoint((float)(cx - dx * half), (float)(cy - dy * half)),
                            new SKPoint((float)(cx + dx * half), (float)(cy + dy * half)), colors, positions, SKShaderTileMode.Clamp);
                    }
                    else
                    {
                        // A path gradient from the middle of its focus rectangle (fillToRect, insets from the sides) out.
                        var (l, t, r, b) = gradient.FocusRect;
                        var focus = new SKPoint(bounds.Left + bounds.Width * (float)((l + 1 - r) / 2), bounds.Top + bounds.Height * (float)((t + 1 - b) / 2));
                        var radius = new[] { (bounds.Left, bounds.Top), (bounds.Right, bounds.Top), (bounds.Left, bounds.Bottom), (bounds.Right, bounds.Bottom) }
                            .Max(c => Math.Sqrt((c.Item1 - focus.X) * (c.Item1 - focus.X) + (c.Item2 - focus.Y) * (c.Item2 - focus.Y)));
                        shader = SKShader.CreateRadialGradient(focus, (float)Math.Max(radius, 1), colors, positions, SKShaderTileMode.Clamp);
                    }
                    return new SKPaint { Shader = shader, Style = SKPaintStyle.Fill, IsAntialias = true };
                }
                case PatternFill pattern:
                    return Pattern(pattern);
                case SlideFill slide:
                    return Paint(slide.Fill, bounds);
                case PictureFill { Tiling: { } tile, NaturalSize: { W: > 0, H: > 0 } size } picture when Picture(picture.Image).Image is { } image:
                {
                    // Tiles of the picture's own size times the scale, aligned to a corner, an edge or the middle of
                    // what is filled and offset; flips mirror every other tile (see SvgPaint.Tiled).
                    var (tw, th) = (size.W * tile.Sx, size.H * tile.Sy);
                    var (w, h) = (bounds.Width, bounds.Height);
                    var ax = tile.Align switch { "t" or "ctr" or "b" => (w - tw) / 2, "tr" or "r" or "br" => w - tw, _ => 0 };
                    var ay = tile.Align switch { "l" or "ctr" or "r" => (h - th) / 2, "bl" or "b" or "br" => h - th, _ => 0 };
                    var placed = SKMatrix.CreateScale((float)(tw / image.Width), (float)(th / image.Height))
                        .PostConcat(SKMatrix.CreateTranslation((float)(bounds.Left + ax + tile.Tx * PxPerPt), (float)(bounds.Top + ay + tile.Ty * PxPerPt)));
                    // Its recoloring (see BlipEffects) on the picture itself, every tile alike.
                    var recolored = picture.Filter != null ? Recolored(image, picture.Filter) : null;
                    if (picture.Filter != null && recolored == null)
                        statistics.Effects++;
                    return new SKPaint
                    {
                        Shader = (recolored ?? image).ToShader(tile.Flip is "x" or "xy" ? SKShaderTileMode.Mirror : SKShaderTileMode.Repeat,
                            tile.Flip is "y" or "xy" ? SKShaderTileMode.Mirror : SKShaderTileMode.Repeat, Sampling, placed),
                        Style = SKPaintStyle.Fill, IsAntialias = true,
                    };
                }
                case PictureFill:
                    statistics.Pictures++;
                    return null;
                default:
                    return null;
            }
        }

        /// <summary>
        /// A DrawingML outline as a pen, as SvgPaint.Stroke strokes it: its width, at least half a pixel, caps (none on
        /// the dashes of a square-capped line, whose ends get theirs apart, see Dashes.SquareEnds), joins, and dashes in
        /// units of its width (whole pixels unless exactDashes), round caps within them, on a closed figure from where
        /// its pattern starts.
        /// </summary>
        SKPaint Pen(Outline outline, bool closed = false)
        {
            // A pen of no width draws as thin a line as the device can.
            var width = outline.Hair ? 0 : Math.Max(Units.ToPx(outline.WidthEmu), 0.5);
            var pen = Pen(Fill.MainColor(outline.Fill) ?? RgbColor.Black, (float)width);
            var dash = Dashes.Pattern(outline);
            pen.StrokeCap = outline.Cap switch { "rnd" => SKStrokeCap.Round, "sq" when dash is not { Length: > 0 } => SKStrokeCap.Square, _ => SKStrokeCap.Butt };
            pen.StrokeJoin = outline.Join switch { "round" => SKStrokeJoin.Round, "bevel" => SKStrokeJoin.Bevel, _ => SKStrokeJoin.Miter };
            pen.StrokeMiter = (float)Math.Max(1, outline.MiterLimit);
            if (dash is { Length: > 0 })
            {
                var round = outline.Cap == "rnd";
                var unit = outline.Hair ? Html.SvgPaint.HairUnit : exactDashes && outline.WidthEmu > 0 ? Units.ToPx(outline.WidthEmu) : Dashes.Unit(width);
                var lengths = new float[dash.Length + dash.Length % 2];
                for (var i = 0; i < dash.Length; i += 2)
                {
                    var (d, space) = (dash[i], i + 1 < dash.Length ? dash[i + 1] : 0);
                    (lengths[i], lengths[i + 1]) = round ? ((float)(Math.Max(0, d - 1) * unit), (float)((space + 1) * unit)) : ((float)(d * unit), (float)(space * unit));
                }
                var period = lengths.Sum();
                if (period > 0)
                {
                    var offset = round && closed ? -unit / 2 : 0;
                    pen.PathEffect = SKPathEffect.CreateDash(lengths, (float)(((offset % period) + period) % period));
                }
            }
            return pen;
        }

        static readonly Regex Opacity = new(" opacity=\"([0-9.]+)\"", RegexOptions.Compiled);

        /// <summary>A group: its opacity where it has one (a 3D face's) and its isolation (a fill overlay's), its other attributes not.</summary>
        void Group(SvgGroupItem group)
        {
            if (group.ColorMatrix is { Length: 20 } matrix)
            {
                // A face's light: the group drawn on a layer its color matrix colors.
                using var light = new SKPaint { ColorFilter = SKColorFilter.CreateColorMatrix([.. matrix.Select(v => (float)v)]) };
                Marks?.Enter(group.Items, canvas);
                canvas.SaveLayer(light);
                Group(group with { ColorMatrix = null });
                canvas.Restore();
                Marks?.Leave();
                return;
            }
            if (group.Transform != null || group.Effects != null)
            {
                canvas.Save();
                if (group.Transform is { } transform)
                    Concat(Matrix(transform));
                Effected(group.Effects, [group with { Transform = null, Effects = null }]);
                canvas.Restore();
                return;
            }
            // A group of its own, which what blends within it blends with.
            if (group.Attributes.Contains("isolation:isolate", StringComparison.Ordinal))
            {
                Marks?.Enter(group.Items, canvas);
                canvas.SaveLayer();
                Group(group with { Attributes = group.Attributes.Replace("isolation:isolate", "", StringComparison.Ordinal) });
                canvas.Restore();
                Marks?.Leave();
                return;
            }
            if (Opacity.Match(group.Attributes) is { Success: true } match
                && double.TryParse(match.Groups[1].Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var opacity))
            {
                Marks?.Enter(group.Items, canvas);
                canvas.SaveLayer(new SKPaint { Color = SKColors.White.WithAlpha((byte)Math.Round(Math.Clamp(opacity, 0, 1) * 255)) });
                Draw(group.Items);
                canvas.Restore();
                Marks?.Leave();
                return;
            }
            Draw(group.Items);
        }

        /// <summary>
        /// A preset pattern (or a pattern of its own bits) as tiles of 8 × 8 bits, a bit a pixel (Cell pixels for Word's
        /// VML patterns), in the foreground where set, aligned to the page as PowerPoint aligns them to the slide (see
        /// SvgPaint.Pattern).
        /// </summary>
        SKPaint Pattern(PatternFill pattern)
        {
            var tile = pattern.Bits ?? PatternPresets.Tiles.GetValueOrDefault(pattern.Preset) ?? PatternPresets.Tiles["pct50"];
            using var bitmap = new SKBitmap(new SKImageInfo(8, 8, SKColorType.Rgba8888, SKAlphaType.Premul));
            var (fore, back) = (SkiaScene.Color(pattern.Foreground), SkiaScene.Color(pattern.Background));
            for (var row = 0; row < 8; row++)
                for (var column = 0; column < 8; column++)
                    bitmap.SetPixel(column, row, (tile[row] & (0x80 >> column)) != 0 ? fore : back);
            // Where the drawing's origin lies on the page gives the tiles' phase; PowerPoint's tiles lie on the page's
            // pixels, not turned with the shape (PatternFill.ToShape).
            var onPage = page.Invert().PreConcat(canvas.TotalMatrix);
            var period = 8 * pattern.Cell;
            double Phase(double v) => ((-v % period) + period) % period;
            var placed = SKMatrix.CreateScale((float)pattern.Cell, (float)pattern.Cell).PostConcat(
                pattern is { Placed: true, ToShape: var (a, b, c, d, e, f) } ? new SKMatrix((float)a, (float)c, (float)e, (float)b, (float)d, (float)f, 0, 0, 1)
                : pattern.ToShape != null && onPage.TryInvert(out var fromPage) ? fromPage : SKMatrix.CreateTranslation((float)Phase(onPage.TransX), (float)Phase(onPage.TransY)));
            using var image = SKImage.FromBitmap(bitmap);
            return new SKPaint
            {
                Shader = image.ToShader(SKShaderTileMode.Repeat, SKShaderTileMode.Repeat, new SKSamplingOptions(SKFilterMode.Nearest), placed),
                Style = SKPaintStyle.Fill, IsAntialias = true,
            };
        }

        void Picture(PictureItem item)
        {
            // Its recoloring through the filter its attribute names among the page's definitions.
            using var recolored = item.Filter.Length > 0 && Regex.Match(item.Filter, @"url\(#([^)]+)\)") is { Success: true } named
                && Definition(named.Groups[1].Value) is { Name.LocalName: "filter" } element && SvgDrawing.Filter(element) is { } filter
                ? new SKPaint { ImageFilter = filter } : null;
            if (item.Filter.Length > 0 && recolored == null)
                statistics.Effects++;
            var rect = SKRect.Create((float)item.X, (float)item.Y, (float)item.Width, (float)item.Height);
            // The layer no larger than the filter's region (see FilterRegion): a PDF's is a picture of its own, else as large as the page.
            if (recolored != null)
                canvas.SaveLayer(FilterRegion(rect), recolored);
            Picture(item.Source, rect, item.ClipPath);
            if (recolored != null)
                canvas.Restore();
        }

        /// <summary>A picture stretched over a rectangle, cut at a path where it has one (SVG path data).</summary>
        void Picture(string source, SKRect rect, string? clipPath)
        {
            // For a screen, a raster picture as it is shown there: decoded once at about that size (see ShownPictures).
            var fitted = shown is { } scale && OnPixels is { } toPixels
                ? ShownPictures.Image(source, toPixels.MapVector(rect.Width, 0).Length * scale, toPixels.MapVector(0, rect.Height).Length * scale)
                : null;
            var decoded = fitted != null ? new Decoded(fitted, null) : Picture(source);
            if (decoded is { Image: null, Drawing: null })
            {
                statistics.Pictures++;
                return;
            }
            canvas.Save();
            using (var clip = clipPath != null ? SKPath.ParseSvgPathData(clipPath) : null)
            {
                if (clip != null)
                    canvas.ClipPath(clip, antialias: true);
            }
            if (decoded.Image is { } image)
            {
                // On pixels, squeezed far more along one axis than along the other, evened first (see SvgDrawing.Evened).
                using var evened = OnPixels is { } onPixels
                    ? SvgDrawing.Evened(image, onPixels.PreConcat(SKMatrix.CreateScaleTranslation(rect.Width / image.Width, rect.Height / image.Height, rect.Left, rect.Top)))
                    : null;
                // Its edges antialiased where they fall between pixels, as the browser draws a picture.
                using var edges = new SKPaint { IsAntialias = true };
                canvas.DrawImage(evened ?? image, rect, fitted != null ? Fitted : Sampling, edges);
            }
            else if (decoded.Drawing is { Size: { Width: > 0, Height: > 0 } size } drawing)
            {
                // An SVG picture of a size (a viewBox, or a width and a height) stretched over the rectangle, as the
                // HTML's image with preserveAspectRatio none; one without a size in its own pixels from the rectangle's
                // corner, cut at it (as the browser draws it: LibreOffice's extras-uiwriter/tdf157131).
                canvas.Translate(rect.Left, rect.Top);
                if (drawing.Sized)
                    canvas.Scale(rect.Width / size.Width, rect.Height / size.Height);
                else
                    canvas.ClipRect(SKRect.Create(rect.Width, rect.Height));
                canvas.DrawPicture(drawing.Picture);
            }
            canvas.Restore();
        }

        Decoded Picture(string uri)
        {
            if (!pictures.TryGetValue(uri, out var decoded))
                pictures[uri] = decoded = Decode(uri, Typefaces, located);
            return decoded;
        }

        /// <summary>
        /// A picture of its token or a data URI (see Rendering.Pictures): an image in a format Skia decodes, or an SVG
        /// picture (a document's own, a metafile as the converter writes it, see SvgDrawing); neither for other formats.
        /// </summary>
        static Decoded Decode(string uri, Func<SKTypeface, IEnumerable<uint>, string, SKTypeface>? typefaces, Fonts.FontLocator? located)
        {
            if (Rendering.Pictures.Get(uri) is not var (type, data))
                return default;
            if (type != "image/svg+xml")
                return new Decoded(SKImage.FromEncodedData(data), null);
            return SvgDrawing.Load(data, typefaces, located) is { } drawing ? new Decoded(null, drawing) : default;
        }
    }
}

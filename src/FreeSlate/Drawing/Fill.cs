using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Drawing;

/// <summary>A resolved DrawingML fill (ECMA-376 Part 1, §20.1.8).</summary>
public abstract record Fill
{
    public static readonly Fill None = new NoFill();

    /// <summary>The one color standing for a fill (3D sides and backs): its color, first stop or foreground.</summary>
    public static RgbColor? MainColor(Fill fill) => fill switch
    {
        SolidFill solid => solid.Color,
        GradientFill gradient when gradient.Stops.Count > 0 => gradient.Stops[0].Color,
        PatternFill pattern => pattern.Foreground,
        SlideFill slide => MainColor(slide.Fill),
        _ => null,
    };

    /// <summary>The mean of a fill's colors, null for a picture.</summary>
    public static RgbColor? MeanColor(Fill fill) => fill switch
    {
        GradientFill gradient when gradient.Stops.Count > 0 => new RgbColor(gradient.Stops.Average(s => s.Color.R), gradient.Stops.Average(s => s.Color.G), gradient.Stops.Average(s => s.Color.B)),
        PatternFill pattern => new RgbColor((pattern.Foreground.R + pattern.Background.R) / 2, (pattern.Foreground.G + pattern.Background.G) / 2, (pattern.Foreground.B + pattern.Background.B) / 2),
        SlideFill slide => MeanColor(slide.Fill),
        _ => MainColor(fill),
    };

    /// <summary>
    /// The mean opacity of a fill that lets something of what lies behind it through, null for one that does not. A picture whose
    /// file may leave parts of it transparent counts as such.
    /// </summary>
    public static double? Share(Fill fill) => fill switch
    {
        SolidFill { Color.A: < 0.999 and var alpha } => alpha,
        GradientFill gradient when gradient.Stops.Exists(s => s.Color.A < 0.999) => gradient.Stops.Average(s => s.Color.A),
        PatternFill pattern when Math.Min(pattern.Foreground.A, pattern.Background.A) < 0.999 => (pattern.Foreground.A + pattern.Background.A) / 2,
        PictureFill picture when picture.Opacity < 0.999 || Rendering.Pictures.Transparent(picture.Image) => picture.Opacity,
        SlideFill slide => Share(slide.Fill),
        _ => null,
    };

    /// <summary>The fill with opaque colors.</summary>
    public static Fill Opaque(Fill fill) => fill switch
    {
        SolidFill solid => new SolidFill(solid.Color.WithAlpha(1)),
        GradientFill gradient => gradient with { Stops = gradient.Stops.ConvertAll(s => s with { Color = s.Color.WithAlpha(1) }) },
        PatternFill pattern => pattern with { Foreground = pattern.Foreground.WithAlpha(1), Background = pattern.Background.WithAlpha(1) },
        _ => fill,
    };
}

public sealed record NoFill : Fill;

public sealed record SolidFill(RgbColor Color) : Fill;

public sealed record GradientStop(double Position, RgbColor Color);

/// <summary>A gradient; either linear (Angle in degrees) or a path gradient (circle, rect, shape) towards FocusRect.</summary>
public sealed record GradientFill(
    List<GradientStop> Stops,
    double? Angle,
    bool Scaled,
    string? Path,
    (double L, double T, double R, double B) FocusRect,
    (double L, double T, double R, double B) TileRect,
    bool RotateWithShape) : Fill
{
    /// <summary>
    /// PowerPoint draws this gradient with a bell-shaped blend in linear light: two stops at 0 and 1, or three
    /// stops A, B, A at 0, f, 1 (measured; other gradients interpolate linearly in sRGB).
    /// </summary>
    public bool Bell { get; init; }

    /// <summary>Whether the shape stands in a 3D scene, where such a gradient runs differently (see <c>SvgPaint.PowerPointStops</c>).</summary>
    public bool Lit { get; init; }

    /// <summary>
    /// For a gradient that does not turn with its shape (rotWithShape="0"): the slide's directions in the shape's
    /// coordinates, the turns and flips of the shape and its groups undone (the linear part of the slide-to-shape
    /// transform); null where only the shape's own turn is undone.
    /// </summary>
    public (double A, double B, double C, double D)? Unturn { get; init; }

    /// <summary>What the colors run round, by the file's own words; null for what DrawingML's say.</summary>
    public GradientFigure? Figure { get; init; }
}

/// <summary>
/// What the colors of a gradient run round, as OpenDocument says it and DrawingML can say only in part: a circle, an ellipse, a square or
/// a rectangle about a point, which may be turned (measured with LibreOffice).
/// </summary>
/// <param name="Kind">The figure: radial, ellipsoid, square or rectangular.</param>
/// <param name="X">Where its middle lies, a share of the width.</param>
/// <param name="Y">The same down, a share of the height.</param>
/// <param name="Turn">How far a square or a rectangle is turned, in degrees against the clock.</param>
/// <param name="Border">How much of the way in keeps the first color. The gradient's stops count it already.</param>
/// <param name="Scale">Where on the way from the middle, which the gradient's stops count, the figure is as large as it says.</param>
public sealed record GradientFigure(string Kind, double X, double Y, double Turn, double Border, double Scale = 1)
{
    /// <summary>Whether the figure has sides.</summary>
    public bool Sided => Kind is "square" or "rectangular";

    /// <summary>The figure in a box: its middle, and half its width and height at the last stop and at the first.</summary>
    public ((double X, double Y) Middle, (double X, double Y) Outer, (double X, double Y) Inner) In(double width, double height)
    {
        var (a, b) = (width / 2, height / 2);
        switch (Kind)
        {
            case "ellipsoid":
                (a, b) = (a * Math.Sqrt(2), b * Math.Sqrt(2));
                break;
            case "square":
                a = b = Math.Max(a, b);
                break;
            case "rectangular":
                break;
            default:
                a = b = Math.Sqrt(a * a + b * b);
                break;
        }
        // Turned, a figure with sides is as large as the box round it was.
        if (Sided)
        {
            var (sin, cos) = Math.SinCos(Turn * Math.PI / 180);
            (a, b) = (a * Math.Abs(cos) + b * Math.Abs(sin), b * Math.Abs(cos) + a * Math.Abs(sin));
        }
        // Both ways it comes in by as much, until the shorter is used up.
        var less = Math.Min(a, b);
        var (x, y) = ((a - less) * (1 - Border), (b - less) * (1 - Border));
        return ((X * width, Y * height), (x + less / Scale, y + less / Scale), (x, y));
    }

    /// <summary>What a gradient (a:gradFill) says of its figure in the engine's own words.</summary>
    internal string Said => string.Create(CultureInfo.InvariantCulture, $"{Kind} {X:0.#####} {Y:0.#####} {Turn:0.###} {Border:0.#####} {Scale:0.######}");

    internal static GradientFigure? Read(string? said) =>
        said?.Split(' ') is [var kind and ("radial" or "ellipsoid" or "square" or "rectangular"), .. var rest] && FillReader.Numbers(rest) is [var x, var y, var turn, var border, > 0 and var scale]
            ? new GradientFigure(kind, x, y, turn, border, scale) : null;
}

public sealed record PatternFill(string Preset, RgbColor Foreground, RgbColor Background) : Fill
{
    /// <summary>
    /// The pattern's own 8 × 8 bitmap instead of the preset's, a byte a row, the leftmost bit highest (a VML pattern
    /// fill's picture, catalog: vml.shapes); null for the preset.
    /// </summary>
    public byte[]? Bits { get; init; }

    /// <summary>The size of a bit in pixels: 1 for the presets, 4/3 (a point) for Word's VML patterns.</summary>
    public double Cell { get; init; } = 1;

    /// <summary>
    /// Where the slide lies in the shape's coordinates (pixels): PowerPoint draws the tiles on the slide's pixels, not
    /// turned with the shape (measured: LibreOffice's tdf107608, a downward diagonal in a shape turned by 270° stays
    /// downward); null where the tiles are only shifted by the shape's position.
    /// </summary>
    public (double A, double B, double C, double D, double E, double F)? ToShape { get; init; }

    /// <summary>Whether <see cref="ToShape"/> says where the bits themselves lie, as Excel lays them on the paper or the screen, and not where the slide does.</summary>
    internal bool Placed { get; init; }

    /// <summary>The lines the file itself says, to which the preset only comes near; null for a pattern.</summary>
    public HatchLines? Hatch { get; init; }
}

/// <summary>The lines of a hatch, which OpenDocument has and DrawingML has only patterns for.</summary>
/// <param name="Ways">Whether they run one way (1), also across (2), or also between both (3).</param>
/// <param name="Turn">Their direction in degrees, against the clock from the level.</param>
/// <param name="Apart">How far they lie apart, in points, as the file says it.</param>
public sealed record HatchLines(int Ways, double Turn, double Apart)
{
    /// <summary>Whether they fill something of a text, and a page or a frame of it.</summary>
    public bool OfText { get; init; }
    public bool OfFrame { get; init; }

    /// <summary>
    /// How far apart LibreOffice draws them (measured): whole tenths of a point, but in texts nearly twice as far as the file says, since it takes the hundredths of a millimeter there for
    /// twentieths of a point. So their authors have always seen them.
    /// </summary>
    public double Step => Math.Max(0.2, OfText ? Math.Round(Apart * 2540 / 72) / 20 : Math.Round(Apart * 10) / 10);

    /// <summary>How wide they are in print, in points (measured with LibreOffice).</summary>
    public const double Width = 0.1;

    /// <summary>The directions they run in.</summary>
    public IReadOnlyList<double> Turns => Ways switch { > 2 => [Turn, Turn + 90, Turn + 45], 2 => [Turn, Turn + 90], _ => [Turn] };

    /// <summary>
    /// Where the place lies that they are counted from: a tenth of a point beyond the top left corner of a shape, that corner itself of a page or a frame of a text (measured with LibreOffice).
    /// </summary>
    internal double Start => OfFrame ? 0 : -0.1 * 96 / 72;

    /// <summary>The lines through a box, in pixels.</summary>
    public IEnumerable<((double X, double Y) From, (double X, double Y) To)> Through(double width, double height)
    {
        var apart = Step * 96 / 72;
        foreach (var turn in Turns)
        {
            var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
            (double Along, double Across) Of(double x, double y) => ((x - Start) * cos - (y - Start) * sin, (x - Start) * sin + (y - Start) * cos);
            var corners = new[] { Of(0, 0), Of(width, 0), Of(0, height), Of(width, height) };
            var (from, to) = (corners.Min(c => c.Along), corners.Max(c => c.Along));
            for (var n = Math.Ceiling(corners.Min(c => c.Across) / apart); n * apart <= corners.Max(c => c.Across); n++)
            {
                var (x, y) = (Start + n * apart * sin, Start + n * apart * cos);
                yield return ((x + from * cos, y - from * sin), (x + to * cos, y - to * sin));
            }
        }
    }

    /// <summary>What a pattern (a:pattFill) says of its lines in the engine's own words.</summary>
    internal string Said => string.Create(CultureInfo.InvariantCulture, $"{Ways} {Turn:0.###} {Apart:0.####}{(OfFrame ? " 2" : OfText ? " 1" : "")}");

    internal static HatchLines? Read(string? said) =>
        FillReader.Numbers(said?.Split(' ') ?? []) is [>= 1 and <= 3 and var ways, var turn, > 0 and var apart, .. var place] ? new HatchLines((int)ways, turn, apart) { OfText = place is [1 or 2], OfFrame = place is [2] } : null;
}

/// <summary>
/// The slide's background fill on a shape (p:sp/@useBgFill): painted over the whole slide (width × height pixels) and
/// mapped into the shape's coordinates, so the shape shows the background behind it.
/// </summary>
public sealed record SlideFill(Fill Fill, double Width, double Height, (double A, double B, double C, double D, double E, double F) ToShape) : Fill;

/// <summary>A picture fill; Image is a data URI, SourceRect the crop in fractions (negative values pad).</summary>
public sealed record PictureFill(string Image, (double L, double T, double R, double B) SourceRect, (double L, double T, double R, double B) FillRect, bool Tile) : Fill
{
    /// <summary>SVG filter primitives for the blip's color effects (catalog: picture.effects), or null.</summary>
    public string? Filter { get; init; }

    /// <summary>How opaque the blip's effects leave the whole picture (a:alphaModFix).</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>Tile placement (a:tile): offset in points, scale, flip and alignment; null when stretched.</summary>
    public TileSpec? Tiling { get; init; }

    /// <summary>The picture's own size in pixels at its resolution (tiles are sized from it).</summary>
    public (double W, double H) NaturalSize { get; init; }

    /// <summary>
    /// Whether the picture is drawn as it is, an image clipped to its path, rather than as a pattern tile, which the
    /// browser resamples where the picture lies between pixels: a metafile whose brushes lie on the slide's pixels
    /// (Metafiles.PixelBox) keeps them crisp so.
    /// </summary>
    public bool Direct { get; init; }

    /// <summary>Whether it is a metafile made for where it lies on the slide's pixels (Metafiles.PixelBox), to be drawn there and not on the whole pixels its box takes.</summary>
    public bool Placed { get; init; }

    /// <summary>Whether it fills the whole pixels of the box it is stretched over, as PowerPoint draws pictures on slides (see Rendering.FramePlace.Boxed).</summary>
    public bool Boxed { get; init; }

    /// <summary>Whether the picture turns with the shape it fills; else it lies level over the room the shape takes (rotWithShape="0").</summary>
    public bool RotateWithShape { get; init; } = true;
}

/// <summary>a:tile: offsets in points, scales as factors, flip x/y/xy/none and alignment (tl, ctr, br …).</summary>
public sealed record TileSpec(double Tx, double Ty, double Sx, double Sy, string Flip, string Align);

/// <summary>Use the fill of the parent group.</summary>
public sealed record GroupFill : Fill;

public static class FillReader
{
    /// <summary>What a fill keeps of the lines of a hatch and the figure of a gradient that DrawingML has no words for (see <see cref="HatchLines"/>, <see cref="GradientFigure"/>).</summary>
    internal static readonly XName Lines = Docx.Wml.Own + "lines", Figure = Docx.Wml.Own + "figure";

    /// <summary>The extension of a shape's properties that keeps the same where the fill itself has no room for it.</summary>
    const string Extension = "{8E0C5B0A-37B9-4B0E-A7C4-6B8A3F0E51D2}";

    static string Kind(XElement fill) => fill.Name.LocalName + " " + (fill.Str("prst") ?? fill.Element(Ns.A + "path").Str("path"));

    /// <summary>Moves what fills say in the engine's own words into extensions beside them, which every program keeps.</summary>
    internal static void Extend(XElement shape)
    {
        foreach (var fill in shape.DescendantsAndSelf().Where(e => e.Attribute(Lines) != null || e.Attribute(Figure) != null).ToList())
        {
            if (fill.Parent is not { } holder)
                continue;
            if (holder.Element(Ns.A + "extLst") is not { } list)
                holder.Add(list = new XElement(Ns.A + "extLst"));
            list.Add(new XElement(Ns.A + "ext", new XAttribute("uri", Extension), new XElement(Docx.Wml.Own + "fill", new XAttribute(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName),
                new XAttribute("of", Kind(fill)), new[] { fill.Attribute(Lines), fill.Attribute(Figure) }.OfType<XAttribute>().Select(a => new XAttribute(a.Name.LocalName, a.Value)))));
        }
    }

    /// <summary>What a fill says in the engine's own words, on itself or in the extension beside it that is still about it.</summary>
    static string? Own(XElement fill, XName name) => (string?)fill.Attribute(name)
        ?? (fill.Parent?.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Extension)?.Element(Docx.Wml.Own + "fill") is { } kept
            && (string?)kept.Attribute("of") == Kind(fill) ? (string?)kept.Attribute(name.LocalName) : null);

    /// <summary>Texts as numbers; none where one of them is none.</summary>
    internal static double[] Numbers(IReadOnlyList<string> texts)
    {
        var numbers = new double[texts.Count];
        for (var i = 0; i < numbers.Length; i++)
        {
            if (!double.TryParse(texts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[i]) || !double.IsFinite(numbers[i]))
                return [];
        }
        return numbers;
    }

    /// <summary>
    /// A pattern fill's own picture (a relationship id) and the size of its bits in pixels, as the VML conversion
    /// writes them on a:pattFill (catalog: vml.shapes).
    /// </summary>
    public static readonly XName PatternPicture = XNamespace.Get("urn:freeslate:vml") + "picture", PatternCell = XNamespace.Get("urn:freeslate:vml") + "cell";

    /// <summary>An 8 × 8 picture (its token, see Rendering.Pictures) as pattern bits: its light pixels set; null for other pictures.</summary>
    static byte[]? PatternBits(string? uri)
    {
        if (Rendering.Pictures.Get(uri) is not var (_, data) || Metafiles.PicturePixels.Decode(data) is not var (width, height, rgba) || width != 8 || height != 8)
            return null;
        var bits = new byte[8];
        for (var y = 0; y < 8; y++)
            for (var x = 0; x < 8; x++)
                if (rgba[(y * 8 + x) * 4] + rgba[(y * 8 + x) * 4 + 1] + rgba[(y * 8 + x) * 4 + 2] >= 3 * 128)
                    bits[y] |= (byte)(0x80 >> x);
        return bits;
    }

    static readonly HashSet<string> FillElements = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    /// <summary>The fill element among the children of a property container (spPr, bgPr, ln, rPr, tcPr …).</summary>
    public static XElement? FindFill(XElement? container) =>
        container?.Elements().FirstOrDefault(e => FillElements.Contains(e.Name.LocalName) && e.Name.Namespace == Ns.A);

    /// <param name="images">Resolves an r:embed id to a data URI.</param>
    /// <param name="sizes">A picture's size in pixels by relationship id, at its own resolution or the given dpi (when positive).</param>
    public static Fill Read(XElement fill, ColorContext colors, Func<string, string?>? images = null, Func<string, double, (double W, double H)>? sizes = null)
    {
        switch (fill.Name.LocalName)
        {
            case "noFill":
                return Fill.None;
            case "solidFill":
                return colors.ResolveChild(fill) is { } c ? new SolidFill(c) : Fill.None;
            case "gradFill":
                var fileOrder = fill.Element(Ns.A + "gsLst")?.Elements(Ns.A + "gs")
                    .Select(gs => new GradientStop((gs.Long("pos") ?? 0) / 100000.0, colors.ResolveChild(gs) ?? RgbColor.Black))
                    .ToList() ?? [];
                var stops = fileOrder.OrderBy(s => s.Position).ToList();
                var bell = (stops.Count == 2 && stops[0].Position <= 1e-6 && stops[1].Position >= 1 - 1e-6)
                           || (stops.Count == 3 && stops[0].Position <= 1e-6 && stops[2].Position >= 1 - 1e-6
                               && stops[1].Position > 1e-6 && stops[1].Position < 1 - 1e-6 && stops[0].Color == stops[2].Color);
                if (stops.Count == 0)
                    return Fill.None;
                var lin = fill.Element(Ns.A + "lin");
                var path = fill.Element(Ns.A + "path");
                return new GradientFill(
                    stops,
                    lin != null ? (lin.Long("ang") ?? 0) / 60000.0 : path == null ? 90 : null,
                    lin.Bool("scaled") ?? false,
                    path?.Str("path"),
                    Rect(path?.Element(Ns.A + "fillToRect")),
                    Rect(fill.Element(Ns.A + "tileRect")),
                    fill.Bool("rotWithShape") ?? true) { Bell = bell, Figure = path == null ? null : GradientFigure.Read(Own(fill, Figure)) };
            case "pattFill":
                return new PatternFill(
                    fill.Str("prst") ?? "pct5",
                    colors.ResolveChild(fill.Element(Ns.A + "fgClr")) ?? RgbColor.Black,
                    colors.ResolveChild(fill.Element(Ns.A + "bgClr")) ?? RgbColor.White)
                {
                    Bits = (string?)fill.Attribute(PatternPicture) is { } picture ? PatternBits(images?.Invoke(picture)) : null,
                    Cell = double.TryParse((string?)fill.Attribute(PatternCell), NumberStyles.Float, CultureInfo.InvariantCulture, out var cell) && cell > 0 ? cell : 1,
                    Hatch = HatchLines.Read(Own(fill, Lines)),
                };
            case "blipFill":
                var blip = fill.Element(Ns.A + "blip");
                // SVG pictures keep the SVG in an extension and may have no bitmap fallback at all.
                var reference = blip?.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed") ?? blip?.Attribute(Ns.R + "embed");
                var image = reference != null ? images?.Invoke(reference.Value) : null;
                if (image == null)
                    return Fill.None;
                var stretch = fill.Element(Ns.A + "stretch");
                var tile = fill.Element(Ns.A + "tile");
                // A shape's picture fill without a fill mode is tiled at the picture's own size (measured: a check
                // mark repeated over a shape, LibreOffice's tdf128596); pictures (p:blipFill) keep stretching.
                if (stretch == null && tile == null && fill.Name.Namespace == Ns.A)
                    tile = new XElement(Ns.A + "tile");
                return new PictureFill(image, Rect(fill.Element(Ns.A + "srcRect")), Rect(stretch?.Element(Ns.A + "fillRect")), tile != null)
                {
                    Filter = Html.BlipEffects.Filter(blip, colors),
                    Opacity = (blip?.Element(Ns.A + "alphaModFix").Long("amt") ?? 100000) / 100000.0,
                    RotateWithShape = fill.Bool("rotWithShape") ?? true,
                    Tiling = tile == null ? null : new TileSpec(
                        (tile.Long("tx") ?? 0) / Units.EmuPerPoint, (tile.Long("ty") ?? 0) / Units.EmuPerPoint,
                        (tile.Long("sx") ?? 100000) / 100000.0, (tile.Long("sy") ?? 100000) / 100000.0,
                        tile.Str("flip") ?? "none", tile.Str("algn") ?? "tl"),
                    // Tiles are sized from the picture's own resolution; PowerPoint ignores blipFill dpi (measured).
                    NaturalSize = blip?.Attribute(Ns.R + "embed") is { } embed && sizes != null ? sizes(embed.Value, 0) : default,
                };
            case "grpFill":
                return new GroupFill();
            default:
                return Fill.None;
        }
    }

    /// <summary>Reads l/t/r/b in thousandths of a percent as fractions.</summary>
    public static (double L, double T, double R, double B) Rect(XElement? rect) =>
        ((rect.Long("l") ?? 0) / 100000.0, (rect.Long("t") ?? 0) / 100000.0, (rect.Long("r") ?? 0) / 100000.0, (rect.Long("b") ?? 0) / 100000.0);
}

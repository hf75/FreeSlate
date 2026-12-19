using System.Globalization;
using System.Net;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Rendering;

/// <summary>A retained vector surface in points, with affine paths and explicit glyph positions.
/// Commands retain no file handles or native font objects.</summary>
public sealed record VectorCanvas(double Width, double Height, int Page, List<VectorMark> Marks) : SceneItem
{
    // Opaque origin only. Keeping a scene alive must not keep its
    // file, password, font cache or stream bytes alive.
    internal object? PdfOrigin { get; init; }
    // Null when no active group uses the edition-specific Dodge/Burn corners.
    internal bool? ModernBlendEndpoints { get; set; }
    internal void Write(StringBuilder html) => new VectorSvg(html, Page).Write(this);
}

public abstract record VectorMark
{
    // In a PDF knockout group an alpha constant can denote shape rather than opacity.
    internal bool AlphaIsShape { get; init; }
    internal (int Fill, int Stroke)? DeviceRegion { get; init; }
}
public sealed record VectorGeometry(string Data, Matrix Transform, bool EvenOdd = false)
{
    internal double Flatness { get; init; }
    internal bool GlyphStencil { get; init; }
    internal bool RoundPoints { get; init; }
    // ISO 32000, 8.5.3.3. A point in a fill or a clip encloses one pixel.
    // Its footprint is unknown until replay, including the tile and viewport transforms.
    internal (double X, double Y)[]? PixelPoints { get; init; }

    // A zero-size pattern boundary is a device-width clip, even on a
    // highly scaled or oblique grid. Keep the inner edge in positive space.
    internal (double X, double Y, double W, double H)? PatternBoundary { get; init; }

    internal string PathData(Matrix viewport)
    {
        if (PatternBoundary is { } box)
        {
            var device = viewport.Then(Transform);
            double area = Math.Abs(device.A*device.D-device.B*device.C);
            if (area == 0 || !double.IsFinite(area)) return Data;
            double width = box.W != 0 ? box.W : Math.Sqrt(device.C*device.C + device.D*device.D) / area;
            double height = box.H != 0 ? box.H : Math.Sqrt(device.A*device.A + device.B*device.B) / area;
            return FormattableString.Invariant($"M{box.X:R} {box.Y:R}h{width:R}v{height:R}h{-width:R}Z");
        }
        if (PixelPoints == null) return Data;
        var m = viewport.Then(Transform);
        double det = m.A * m.D - m.B * m.C;
        if (det == 0 || !double.IsFinite(det)) return Data;
        var path = new StringBuilder(Data);
        foreach (var (x, y) in PixelPoints)
        {
            double left = Math.Floor(m.A * x + m.C * y + m.E) - m.E;
            double top = Math.Floor(m.B * x + m.D * y + m.F) - m.F;
            int before = path.Length;
            if (Corner('M', left, top) && Corner('L', left + 1, top) &&
                Corner('L', left + 1, top + 1) && Corner('L', left, top + 1)) path.Append('Z');
            else path.Length = before;
        }
        return path.ToString();

        bool Corner(char op, double dx, double dy)
        {
            double x = (dx * m.D - dy * m.C) / det;
            double y = (dy * m.A - dx * m.B) / det;
            if (!double.IsFinite(x) || !double.IsFinite(y)) return false;
            path.Append(CultureInfo.InvariantCulture, $"{op}{x:R} {y:R}");
            return true;
        }
    }
}
public sealed record VectorPen(uint Color, double Width, int Cap, int Join, double Miter, double[] Dash, double Offset)
{
    internal bool AdjustStroke { get; init; }
}
public sealed record VectorGradient(double[] Coordinates, uint[] Colors, bool ExtendStart, bool ExtendEnd)
{
    internal double[]? Offsets { get; init; }
}
public sealed record VectorPath(VectorGeometry Shape, uint? Fill, VectorPen? Stroke = null,
    VectorGradient? Gradient = null, string? Text = null) : VectorMark
{
    public double UnitsPerEm { get; init; }
    internal bool ForceBold { get; init; }
}
public sealed record VectorImage(Matrix Transform, byte[] Bytes, bool Jpeg, bool Interpolate, double Opacity) : VectorMark
{
    internal bool SoftMaskInPixels { get; init; }
    internal byte RetainedPlates { get; init; }
}
public sealed record VectorTransfer(byte[] Red, byte[] Green, byte[] Blue)
{
    // Applied after the channel curves. A PDF transparency group's values
    // are converted to its parent's space only once, after compositing.
    internal float[]? Matrix { get; init; }
}
public sealed record VectorGroup(List<VectorMark> Children, List<VectorGeometry>? Clip = null, double Opacity = 1,
    string Blend = "normal", List<VectorMark>? Mask = null, bool Luminosity = false, bool Isolate = false) : VectorMark
{
    /// <summary>Optional 8-bit lookup applied to the derived soft-mask value.</summary>
    public byte[]? MaskTransfer { get; init; }
    public VectorTransfer? Transfer { get; init; }
    internal bool ClipOnly { get; init; }
    // Preserve the enclosing PDF group's knockout choice for the selector
    // pass after the painting tree has been reduced to masks.
    internal bool DeviceKnockout { get; init; }
    internal bool InvertMask { get; init; }
    internal bool MaskIsShape { get; init; }
    // Initial backdrop for non-isolated groups with both dependent blends and group effects.
    internal List<VectorMark>? Backdrop { get; init; }
}
public sealed record VectorLink(VectorGeometry Area, string Target) : VectorMark
{
    public PdfViewTarget? View { get; init; }
}
public sealed record VectorTile(Matrix Transform, double X, double Y, double Width, double Height, List<VectorMark> Cell) : VectorMark
{
    // Keep the constructor compatible with callers providing a complete period.
    public int TilingType { get; init; } = 2;
    public double? CellWidth { get; init; }
    public double? CellHeight { get; init; }
    internal bool ReverseX { get; init; }
    internal bool ReverseY { get; init; }
}

sealed class VectorSvg(StringBuilder html, int page)
{
    readonly VectorFlatness flatness = new();
    readonly VectorStrokeAdjustment strokes = new();
    Matrix viewport = Matrix.Scale(96d / 72, 96d / 72);
    readonly Dictionary<string, string> outlines = new(StringComparer.Ordinal);
    readonly Dictionary<VectorTransfer, string> transfers = [];
    readonly Dictionary<(List<VectorMark>, bool, byte[]?, bool), string> masks = [];
    int serial;
    string Id() => $"v{page}-{++serial}";
    static string N(double x) => x.ToString("0.########", CultureInfo.InvariantCulture);
    static string Transform(Matrix m) => $"matrix({N(m.A)} {N(m.B)} {N(m.C)} {N(m.D)} {N(m.E)} {N(m.F)})";
    static string Color(uint color) => $"#{color & 0xFFFFFF:X6}";
    static string Alpha(uint color) => N((color >> 24) / 255.0);
    static string Attribute(string value)
    {
        if (value.Any(c => c is < ' ' and not ('\t' or '\r' or '\n') or '\ufffe' or '\uffff'))
            value = new string(value.Select(c => c is < ' ' and not ('\t' or '\r' or '\n') or '\ufffe' or '\uffff' ? '\ufffd' : c).ToArray());
        return WebUtility.HtmlEncode(value);
    }

    string DeviceFilter(VectorTransfer transfer)
    {
        if (transfers.TryGetValue(transfer, out var cached)) return cached;
        var id = Id();
        html.Append($"<defs><filter id=\"{id}\" color-interpolation-filters=\"sRGB\" filterUnits=\"userSpaceOnUse\" x=\"0\" y=\"0\" width=\"100%\" height=\"100%\"><feComponentTransfer>");
        void Channel(string letter, byte[] samples) => html.Append($"<feFunc{letter} type=\"table\" tableValues=\"")
            .AppendJoin(' ', samples.Select(v => N(v / 255.0))).Append("\"/>");
        Channel("R", transfer.Red);
        Channel("G", transfer.Green);
        Channel("B", transfer.Blue);
        html.Append("</feComponentTransfer>");
        if (transfer.Matrix != null)
            html.Append("<feColorMatrix values=\"").AppendJoin(' ', transfer.Matrix.Select(v => N(v))).Append("\"/>");
        html.Append("</filter></defs>");
        return transfers[transfer] = id;
    }

    public void Write(VectorCanvas surface)
    {
        html.Append($"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"100%\" height=\"100%\" viewBox=\"0 0 {N(surface.Width)} {N(surface.Height)}\" style=\"display:block;overflow:hidden;isolation:isolate\">");
        Write(surface.Marks);
        html.Append("</svg>");
    }

    void Write(List<VectorMark> marks)
    {
        foreach (var mark in marks)
            switch (mark)
            {
                case VectorPath path:
                    Path(path);
                    break;
                case VectorImage image:
                    html.Append($"<image width=\"1\" height=\"1\" preserveAspectRatio=\"none\" transform=\"{Transform(image.Transform)}\" opacity=\"{N(image.Opacity)}\"");
                    if (!image.Interpolate) html.Append(" image-rendering=\"pixelated\"");
                    html.Append($" href=\"data:image/{(image.Jpeg ? "jpeg" : "png")};base64,").Append(Convert.ToBase64String(image.Bytes)).Append("\"/>");
                    break;
                case VectorTile tile:
                    var pattern = Pattern(tile, Matrix.Identity);
                    html.Append($"<rect width=\"100%\" height=\"100%\" fill=\"url(#{pattern})\"/>");
                    break;
                case VectorLink link:
                    html.Append($"<a href=\"{WebUtility.HtmlEncode(link.Target)}\"");
                    if (link.View != null)
                        html.Append($" data-pdf-view=\"{Attribute(link.View.ToJson())}\"");
                    html.Append($"><path d=\"{link.Area.Data}\" transform=\"{Transform(link.Area.Transform)}\" fill=\"transparent\"/></a>");
                    break;
                case VectorGroup group:
                    if (TiledFill(group)) break;
                    var id = Id();
                    if (group.Clip != null)
                    {
                        html.Append($"<defs><clipPath id=\"{id}c\">");
                        foreach (var g in group.Clip)
                            html.Append($"<path d=\"{flatness.Apply(g, viewport)}\" transform=\"{Transform(g.Transform)}\" clip-rule=\"{(g.EvenOdd ? "evenodd" : "nonzero")}\"/>");
                        html.Append("</clipPath></defs>");
                    }
                    string? maskId = null;
                    if (group.Mask != null && !masks.TryGetValue((group.Mask, group.Luminosity, group.MaskTransfer, group.InvertMask), out maskId))
                    {
                        masks[(group.Mask, group.Luminosity, group.MaskTransfer, group.InvertMask)] = maskId = id;
                        bool filter = group.Luminosity || group.MaskTransfer is { Length: 256 } || group.InvertMask;
                        html.Append("<defs>");
                        if (filter)
                        {
                            html.Append($"<filter id=\"{id}f\" filterUnits=\"userSpaceOnUse\" x=\"0\" y=\"0\" width=\"100%\" height=\"100%\" color-interpolation-filters=\"sRGB\">");
                            if (group.Luminosity)
                                html.Append("<feColorMatrix values=\"0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  .30 .59 .11 0 0\"/>");
                            if (group.MaskTransfer is { Length: 256 } table)
                                html.Append("<feComponentTransfer><feFuncA type=\"table\" tableValues=\"")
                                    .AppendJoin(' ', table.Select(v => N(v / 255.0))).Append("\"/></feComponentTransfer>");
                            if (group.InvertMask)
                                html.Append("<feComponentTransfer><feFuncA type=\"linear\" slope=\"-1\" intercept=\"1\"/></feComponentTransfer>");
                            html.Append("</filter>");
                        }
                        html.Append($"<mask id=\"{id}m\" maskUnits=\"userSpaceOnUse\" x=\"0\" y=\"0\" width=\"100%\" height=\"100%\" style=\"mask-type:alpha\">");
                        if (filter) html.Append($"<g filter=\"url(#{id}f)\">");
                        Write(group.Mask);
                        if (filter) html.Append("</g>");
                        html.Append("</mask></defs>");
                    }
                    var device = group.Transfer != null ? DeviceFilter(group.Transfer) : null;
                    html.Append($"<g opacity=\"{N(group.Opacity)}\" style=\"mix-blend-mode:{group.Blend};isolation:{(group.Isolate ? "isolate" : "auto")}\"");
                    if (device != null) html.Append($" filter=\"url(#{device})\"");
                    if (group.Clip != null) html.Append($" clip-path=\"url(#{id}c)\"");
                    if (maskId != null) html.Append($" mask=\"url(#{maskId}m)\"");
                    html.Append('>');
                    if (group.Backdrop != null) WithBackdrop(group, id);
                    else Write(group.Children);
                    html.Append("</g>");
                    break;
            }
    }

    string Pattern(VectorTile tile, Matrix ownerInverse)
    {
        var grid = VectorTileGrid.Fit(tile, viewport, true);
        var transform = ownerInverse.Then(grid.Transform);
        var id = Id();
        html.Append($"<defs><pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" x=\"{N(tile.X)}\" y=\"{N(tile.Y)}\" width=\"{N(tile.Width)}\" height=\"{N(tile.Height)}\" patternTransform=\"{Transform(transform)}\">");
        html.Append($"<g transform=\"translate({N(-tile.X)} {N(-tile.Y)})\">");
        var old = viewport;
        viewport = viewport.Then(grid.Transform).Then(grid.Cells[0]);
        bool reuse = grid.Cells.Length > 1 || !grid.Cells[0].IsIdentity;
        if (reuse) html.Append($"<defs><g id=\"{id}cell\">");
        Write(tile.Cell);
        if (reuse)
        {
            html.Append("</g></defs>");
            foreach (var m in grid.Cells)
                html.Append($"<use href=\"#{id}cell\" transform=\"{Transform(m)}\"/>");
        }
        viewport = old;
        html.Append("</g></pattern></defs>");
        return id;
    }

    // A single clipped pattern is a native SVG path fill. Keep complex
    // composite groups on the general clip/mask path.
    bool TiledFill(VectorGroup group)
    {
        static bool Plain(VectorGroup g) => g is { Blend: "normal", Mask: null, Transfer: null, Backdrop: null, Isolate: false };
        if (!group.ClipOnly || group.Opacity != 1 || !Plain(group) || group.Clip is not [var area] ||
            group.Children is not [VectorGroup layer] || !Plain(layer) || layer.Clip != null ||
            layer.Children is not [VectorTile tile]) return false;
        var m = area.Transform;
        if (Math.Abs(m.A * m.D - m.B * m.C) < 1e-12) return false;
        var id = Pattern(tile, m.Invert());
        html.Append($"<path d=\"{flatness.Apply(area, viewport)}\" transform=\"{Transform(m)}\" fill=\"url(#{id})\" fill-opacity=\"{N(layer.Opacity)}\"");
        if (area.EvenOdd) html.Append(" fill-rule=\"evenodd\"");
        html.Append("/>");
        return true;
    }

    void WithBackdrop(VectorGroup group, string id)
    {
        // Keep both inputs as reusable vectors. Subtract the backdrop's surviving
        // premultiplied contribution before the outer group applies its own effects.
        html.Append($"<defs><g id=\"{id}b\">");
        Write(group.Backdrop!);
        html.Append($"</g><g id=\"{id}a\">");
        Write(group.Children);
        html.Append($"</g><filter id=\"{id}r\" filterUnits=\"userSpaceOnUse\" x=\"0\" y=\"0\" width=\"100%\" height=\"100%\" color-interpolation-filters=\"sRGB\">")
            .Append($"<feImage href=\"#{id}b\" result=\"backdrop\"/><feImage href=\"#{id}a\" result=\"members\"/>")
            .Append("<feComposite in=\"backdrop\" in2=\"members\" operator=\"out\" result=\"remainder\"/>")
            .Append("<feComposite in=\"SourceGraphic\" in2=\"remainder\" operator=\"arithmetic\" k2=\"1\" k3=\"-1\"/>")
            .Append($"</filter></defs><g filter=\"url(#{id}r)\"><use href=\"#{id}b\"/><use href=\"#{id}a\"/></g>");
    }

    void Path(VectorPath p)
    {
        var adjusted = strokes.Apply(p, viewport, out bool crisp);
        if (adjusted != null)
        {
            if (p.Fill != null || p.Gradient != null) Path(p with { Stroke = null });
            p = adjusted;
        }
        var shape = p.Shape;
        string fill = p.Fill is uint color ? Color(color) : "none";
        if (p.Gradient is { } gradient)
        {
            var id = Id();
            var c = gradient.Coordinates;
            string tag = c.Length == 4 ? "linearGradient" : "radialGradient";
            html.Append($"<defs><{tag} id=\"{id}\" gradientUnits=\"userSpaceOnUse\" ");
            html.Append(c.Length == 4 ? $"x1=\"{N(c[0])}\" y1=\"{N(c[1])}\" x2=\"{N(c[2])}\" y2=\"{N(c[3])}\">" :
                $"fx=\"{N(c[0])}\" fy=\"{N(c[1])}\" fr=\"{N(c[2])}\" cx=\"{N(c[3])}\" cy=\"{N(c[4])}\" r=\"{N(c[5])}\">");
            for (int i = 0; i < gradient.Colors.Length; i++)
            {
                var value = gradient.Colors[i];
                html.Append($"<stop offset=\"{N(gradient.Offsets?[i] ?? i / (gradient.Colors.Length - 1.0))}\" stop-color=\"{Color(value)}\" stop-opacity=\"{Alpha(value)}\"/>");
            }
            html.Append($"</{tag}></defs>");
            fill = $"url(#{id})";
        }
        if (p.Text != null)
        {
            if (!outlines.TryGetValue(shape.Data, out var glyph))
            {
                glyph = outlines[shape.Data] = Id();
                html.Append($"<defs><path id=\"{glyph}\" d=\"{shape.Data}\"/></defs>");
            }
            html.Append($"<use href=\"#{glyph}\" aria-label=\"{Attribute(p.Text)}\"");
        }
        else html.Append($"<path d=\"{flatness.Apply(shape, viewport)}\"");
        html.Append($" transform=\"{Transform(shape.Transform)}\" fill=\"{fill}\"");
        if (shape.EvenOdd) html.Append(" fill-rule=\"evenodd\"");
        if (p.Fill is uint f && f >> 24 != 255) html.Append($" fill-opacity=\"{Alpha(f)}\"");
        if (p.Stroke is { } s)
        {
            var cap = s.Cap switch { 1 => "round", 2 => "square", _ => "butt" };
            var join = s.Join switch { 1 => "round", 2 => "bevel", _ => "miter" };
            html.Append($" stroke=\"{Color(s.Color)}\" stroke-opacity=\"{Alpha(s.Color)}\" stroke-width=\"{N(s.Width == 0 ? 1 : s.Width)}\" stroke-linecap=\"{cap}\" stroke-linejoin=\"{join}\" stroke-miterlimit=\"{N(s.Miter)}\"");
            if (s.Width == 0) html.Append(" vector-effect=\"non-scaling-stroke\"");
            if (crisp && adjusted != null)
                html.Append(" shape-rendering=\"crispEdges\"");
            if (s.Dash.Length != 0) html.Append($" stroke-dasharray=\"{string.Join(" ", s.Dash.Select(N))}\" stroke-dashoffset=\"{N(s.Offset)}\"");
        }
        html.Append("/>");
    }
}

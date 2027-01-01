using System.Globalization;
using System.Net;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pptx;

/// <summary>Where a shape's text properties come from, in priority order after the paragraph/run itself.</summary>
/// <summary>
/// How text fits its shape anew (see TextRenderer.Refit): the scale and line spacing reduction of text that shrinks to
/// fit (normAutofit), or the height in points of a shape that grows to its text (spAutoFit) and where the text is
/// anchored (t, ctr, b), which edge or middle of the shape stays; of vertical text (<see cref="Vertical"/>, its bodyPr
/// vert) the height is the shape's width, across its lines. <see cref="Transform"/> is the a:xfrm the shape was drawn
/// with, its own or its placeholder's on the layout or master.
/// </summary>
public sealed record TextFit(double Scale, double Reduction, double? Height, string Anchor = "t", string? Vertical = null)
{
    public XElement? Transform { get; init; }

    /// <summary>How high the text's area must be for the text and its insets, whatever least height the shape has.</summary>
    public double Needed { get; init; }

    /// <summary>How wide the text's area must be for lines that do not break, with its insets; null where lines break at its sides.</summary>
    public double? Width { get; init; }

    /// <summary>The size of the shape's area for text as it is, in points: only that part of a shape has to become as large as the text.</summary>
    public (double Width, double Height) Area { get; init; }
}

public sealed class TextChain
{
    /// <summary>The shape, then the layout and master placeholders it inherits from.</summary>
    public required List<PartElement> Shapes { get; init; }

    /// <summary>"title", "body" or "other": which master text style applies.</summary>
    public required string StyleKind { get; init; }

    /// <summary>Text defaults ahead of the master's styles: a chart's for the shapes drawn on it.</summary>
    public XElement? Defaults { get; init; }

    /// <summary>The shape's p:style/a:fontRef (default text color and theme font).</summary>
    public XElement? FontRef { get; init; }

    /// <summary>
    /// Every character drawn on its own and marked with its place in the text and its word (data-c, data-w): the
    /// slide show builds the text letter by letter or word by word (p:iterate, catalog: animation.timing).
    /// </summary>
    public bool Units { get; init; }

    /// <summary>Character formatting that overrides the text's own: the text as an animation restyles it.</summary>
    public TextOverride? Override { get; init; }

    /// <summary>The same text in another formatting.</summary>
    public TextChain With(TextOverride formatting) =>
        new() { Shapes = Shapes, StyleKind = StyleKind, Defaults = Defaults, FontRef = FontRef, Units = Units, Override = formatting };
}

/// <summary>
/// Character formatting an animation gives text (catalog: animation.behaviors: style.fontWeight, style.fontStyle,
/// style.textDecorationUnderline, style.fontFamily, style.fontSize); null keeps the text's own.
/// </summary>
public sealed record TextOverride(bool? Bold, bool? Italic, bool? Underline, string? Family, double Size = 1)
{
    /// <summary>The player's name for the formatting: weight|style|underline|family|size.</summary>
    public string Key =>
        $"{(Bold is { } b ? b ? "bold" : "normal" : "")}|{(Italic is { } i ? i ? "italic" : "normal" : "")}|" +
        $"{(Underline is { } u ? u ? "true" : "false" : "")}|{Family}|{(Size == 1 ? "" : Size.ToString("0.####", CultureInfo.InvariantCulture))}";
}

/// <summary>
/// Renders a text body: resolves the text style cascade (catalog: text.styles), lays the text out with our own
/// engine (catalog: engine.textLayout) and emits every line as SVG text on its exact baseline.
/// </summary>
public sealed partial class TextRenderer(SlideContext slide, FontResolver fonts)
{
    /// <summary>The part whose relationships the runs' hyperlinks refer to.</summary>
    string? linkPart;

    /// <summary>The document's paint servers (gradients, patterns and pictures share their ids).</summary>
    public SvgPaint Paint { get; init; } = new();

    /// <summary>
    /// The colors and theme (theme fonts too) the text resolves against: the slide's, or <see cref="ColorOverride"/>
    /// (measured: a chart's theme override brings its own fonts, Calibri in a Lucida Sans deck).
    /// </summary>
    ColorContext Colors => ColorOverride ?? slide.Colors;

    /// <summary>A chart's own color mapping and theme while the chart is drawn.</summary>
    public ColorContext? ColorOverride { get; set; }

    /// <summary>
    /// Whether the text being rendered fits itself to its shape anew, as PowerPoint fits it when the text is edited (see
    /// Fit), instead of taking the scale stored (set by the slide's renderer for a shape whose text changed); how it
    /// fitted is <see cref="Fitted"/>, null where it neither shrinks to fit nor grows its shape, or keeps its size and scale
    /// as PowerPoint keeps them (warped text, vertical text that shrinks, text in columns that grows its shape).
    /// </summary>
    public bool Refit { get; set; }
    public TextFit? Fitted { get; set; }

    /// <summary>Whether text shrinks in LibreOffice's steps instead of PowerPoint's (see FineSteps).</summary>
    public bool Finely { get; set; }

    int nextClip;

    static readonly XNamespace HyperlinkColor = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor";

    const double PxPerPt = 96.0 / 72;
    static readonly string[] FillNames = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    abstract record Source;
    sealed record ListStyleSource(XElement ListStyle) : Source;
    sealed record FontRefSource(XElement FontRef) : Source;
    /// <summary>A list style that gives only the text's fill (see <see cref="BuildSources"/>).</summary>
    sealed record FillSource(XElement ListStyle) : Source;

    /// <summary>a:tcTxStyle of a table style part: b/i as on/off, a font or font reference and a color.</summary>
    sealed record TableTextSource(XElement Style) : Source;

    /// <summary>SVG markup for the text of a shape (shape-local pixel coordinates), or "".</summary>
    /// <summary>
    /// When set, the outlines of the glyphs drawn (pixels, one entry per glyph) with their color are collected: 3D text
    /// (catalog: text.threeD) gives them a body.
    /// </summary>
    public List<(List<List<(double X, double Y)>> Contours, RgbColor Color, bool Textured, EdgeColors? Edges)>? Outlines { get; set; }

    /// <summary>Whether the text being rendered is drawn character by character (see <see cref="TextChain.Units"/>).</summary>
    bool units;

    /// <summary>
    /// Where the frame the text is laid out in (the shape's box, a table's frame) stands on the slide in CSS pixels, where it
    /// is only moved, turned by quarters or mirrored: small letters, underlines and strikethroughs land on the slide's pixels, as
    /// PowerPoint draws them (see Emit, HintedShift and Decorations; measured with text turned by the shape and by vert); null: on the frame's own.
    /// </summary>
    public FramePlace? Grid { get; set; }

    /// <summary>The device pixels the frame's text stands on (PixelGrid.OfText).</summary>
    public PixelGrid Pixels { get; set; } = PixelGrid.Css;

    /// <summary>How much further down text stands than the rest of its frame: in a table, which is drawn as its borders are (PixelGrid.Letters).</summary>
    public double Lowered { get; set; } = 1;

    /// <summary>
    /// The pixels text snaps to: the device's (Pixels) where it stands on the slide's (Grid), else its frame's own; none on the slides of
    /// an OpenDocument file, whose letters stand where their advances and lines put them (measured in LibreOffice's PDF files).
    /// </summary>
    PixelGrid Device => slide.Presentation.Told || OpenDocument ? PixelGrid.Fine : Grid is { } place ? place.OnSide ? Pixels.Turned : Pixels : PixelGrid.Css;

    /// <summary>
    /// Whether letters stand where their advances put them instead of on whole pixels: on the pages Excel prints (measured in
    /// its PDF files: letters of shapes and charts a font's own advances apart), and in the files of LibreOffice, which knows no pixels.
    /// </summary>
    bool OnPaper => slide.Presentation is { Excel: true, Exact: true } || OpenDocument;

    /// <summary>The same along the line: in Excel's window, too (measured in pictures of it with letters of shapes and charts at four zooms: to an eighth of a pixel).</summary>
    bool Between => OnPaper || slide.Presentation is { Excel: true, Screen: > 0 };

    /// <summary>The underline the run being drawn shares with the runs beside it (see Shared); null: its own.</summary>
    Underlining? sharedUnderline;

    /// <summary>How much of the run drawn next are the spaces its line ends with (points), which no line goes under or through.</summary>
    double bare;

    /// <summary>
    /// An underline runs share (see Shared): how far below its baseline's row it starts and how thick it is in whole
    /// pixels, its thickness before rounding, where its first run starts (points, from which its dashes count), and the
    /// baseline it hangs from where that is not the run's own (points; a raised run's is its line's).
    /// </summary>
    readonly record struct Underlining(double Position, double Thickness, double Exact, double Start, double? Baseline);

    /// <summary>The formatting the text being rendered takes instead of its own (see <see cref="TextChain.Override"/>).</summary>
    TextOverride? runOverride;

    /// <summary>Whether the runs being rendered advance as their fonts give them: a Word document's WordArt and the texts of charts (see TextStyle.Unrounded).</summary>
    bool unrounded;

    /// <summary>
    /// How the block of a text stands across the shape of an OpenDocument file: the share of the free width that is left of it, null where
    /// it is as wide as the shape. Office has a word for its middle alone (see TextLayout.PlaceBlock).
    /// </summary>
    internal static double? Across(XElement? body) => (string?)body?.Attribute(Docx.Wml.Own + "block") switch
    {
        "l" => 0,
        "r" => 1,
        _ => (string?)body?.Attribute("anchorCtr") is "1" or "true" ? 0.5 : null,
    };

    /// <summary>
    /// The same of lines that do not break where they are wider than the shape of an OpenDocument file: from its left on, or in its middle;
    /// null where the file says something else.
    /// </summary>
    internal static double? Wide(XElement? body) => (string?)body?.Attribute(Docx.Wml.Own + "wide") switch { "l" => 0, "ctr" => 0.5, _ => null };

    /// <summary>
    /// Whether lines higher than the shape of an OpenDocument file stand out above it where they are aligned to its middle or its bottom (true)
    /// or begin at its top (false); null where nothing is said of it.
    /// </summary>
    internal static bool? Beyond(XElement? body) => (string?)body?.Attribute(Docx.Wml.Own + "beyond") switch { "1" => true, "0" => false, _ => null };

    /// <summary>Whether the texts are those of an OpenDocument file (see TextStyle.OpenDocument).</summary>
    bool OpenDocument => slide.Presentation.OpenDocument;

    /// <summary>See <see cref="TextStyle.Raster"/>.</summary>
    int Raster => slide.Presentation.Excel ? TextStyle.Sheets : TextStyle.Slides;

    /// <summary>Whether the lines of the text being laid out are as high whatever their fonts are (see TextStyle.Even).</summary>
    bool even;

    /// <summary>Whether the lines of the text being laid out run through the middle of their letters (see TextStyle.Central).</summary>
    bool central;

    /// <summary>Lays out text of a direction (bodyPr vert): PowerPoint's East Asian vertical text about the middle of its letters (see TextStyle.Central).</summary>
    public LaidOutText Along(string? mode, Func<LaidOutText> layout)
    {
        central = mode is "eaVert" or "mongolianVert" && !slide.Presentation.Word && !OpenDocument;
        try
        {
            return layout();
        }
        finally
        {
            central = false;
        }
    }

    /// <summary>Whether the text may shrink to fit the shape of an OpenDocument file, whether it has to or not (see TextStyle.Breadth).</summary>
    bool fitting;

    /// <summary>How large raised and lowered letters of an OpenDocument file are, in thousandths of a percent of the size around them.</summary>
    internal static readonly string RaisedSize = (Docx.Wml.Own + "raised").ToString();

    /// <summary>"1": how far they are raised or lowered comes from their font, which makes them reach as high or deep as the letters around them.</summary>
    internal static readonly string RaisedEvenly = (Docx.Wml.Own + "evenly").ToString();

    /// <summary>Whose font the blanks, digits and signs of a run have in another program's file, whatever letters stand beside them: "latin", "ea" or "cs".</summary>
    internal static readonly string Signs = (Docx.Wml.Own + "signs").ToString();

    /// <summary>The extension of a text's properties (a:bodyPr) that says so: its element "even" of the engine's own namespace.</summary>
    internal const string EvenLines = "{0E5C1A7F-3B6D-4E0A-8C55-7A1D3F2B9C40}";

    /// <summary>The extension of a paragraph's properties (a:pPr) that holds the label its list has for it but does not show: its room is left free.</summary>
    internal const string UnseenLabel = "{5B0B6E0D-6E0C-4B5B-9A36-0D7C1B7F2E11}";

    /// <summary>Whether the lines of the text being rendered are as high as their fonts say (see TextStyle.Natural).</summary>
    bool natural;

    /// <summary>
    /// Whether the shapes being drawn are those of a SmartArt diagram, whose text PowerPoint sets as Excel does that of all shapes, in lines
    /// as high as their fonts say (measured with fifteen fonts: at 90 % and 20 pt Lucida Sans Unicode's lines are 27.7 pt apart, Calibri's
    /// 21.8, where those of a slide's other shapes are 21.6 in any font).
    /// </summary>
    internal bool InDiagram { get; set; }

    public List<SceneItem> Render(TextChain chain, EvaluatedGeometry geometry, double boxWidth, bool unflip)
    {
        units = chain.Units;
        runOverride = chain.Override;
        var grid = Grid;
        try
        {
            // a:bodyPr rot turns the laid-out text about the middle of the text rectangle (LibreOffice's tdf149551).
            var rotation = chain.Shapes.Select(s => TxBody(s.Element)?.Element(Ns.A + "bodyPr")?.Attribute("rot")?.Value)
                .FirstOrDefault(v => v != null) is { } rot && long.TryParse(rot, out var angle) ? angle / 60000.0 : 0;
            if (Math.Abs(rotation) > 1e-9)
                Grid = Grid?.Of(Matrix.Rotate(rotation, (geometry.TextLeft + geometry.TextRight) / 2, (geometry.TextTop + geometry.TextBottom) / 2));
            if (unflip)
                Grid = Grid?.Of(new Matrix(-1, 0, 0, 1, boxWidth, 0));
            var items = RenderText(chain, geometry, boxWidth, unflip);
            if (items.Count > 0 && Math.Abs(rotation) > 1e-9)
                items = [TransformItem.Rotation(rotation, (geometry.TextLeft + geometry.TextRight) / 2, (geometry.TextTop + geometry.TextBottom) / 2, items)];
            return items;
        }
        finally
        {
            units = false;
            runOverride = null;
            (unrounded, natural, fitting) = (false, false, false);
            Grid = grid;
        }
    }

    List<SceneItem> RenderText(TextChain chain, EvaluatedGeometry geometry, double boxWidth, bool unflip)
    {
        var txBody = TxBody(chain.Shapes[0].Element);
        // A body without text draws nothing (one with a line break alone draws the label before it, as measured); where its paragraphs have places, they are laid
        // out for them alone.
        if (txBody == null || !txBody.Elements(Ns.A + "p").Any(p => p.Elements().Any(e => e.Name.LocalName is "r" or "fld" or "br" || e.Name == Equations.Equation.A14 + "m"))
            && !(slide.Presentation.Paragraphs is { } ids && txBody.Elements(Ns.A + "p").Any(ids.ContainsKey)))
            return [];

        var bodies = chain.Shapes.Select(s => TxBody(s.Element)?.Element(Ns.A + "bodyPr")).ToList();
        string? Body(string attribute) => bodies.Select(b => b?.Attribute(attribute)?.Value).FirstOrDefault(v => v != null);
        double Inset(string attribute, long fallback) => (long.TryParse(Body(attribute), out var v) ? v : fallback) / Units.EmuPerPoint;

        var autofit = bodies.Select(b => b?.Elements().FirstOrDefault(e => e.Name.LocalName is "noAutofit" or "normAutofit" or "spAutoFit"))
            .FirstOrDefault(e => e != null);
        var fontScale = autofit?.Name.LocalName == "normAutofit" ? (autofit.Long("fontScale") ?? 100000) / 100000.0 : 1;
        var spacingReduction = autofit?.Name.LocalName == "normAutofit" ? (autofit.Long("lnSpcReduction") ?? 0) / 100000.0 : 0;

        var sources = BuildSources(chain);
        linkPart = chain.Shapes[0].Part;
        var left = geometry.TextLeft / PxPerPt + Inset("lIns", 91440);
        var top = geometry.TextTop / PxPerPt + Inset("tIns", 45720);
        var width = (geometry.TextRight - geometry.TextLeft) / PxPerPt - Inset("lIns", 91440) - Inset("rIns", 91440);
        var height = (geometry.TextBottom - geometry.TextTop) / PxPerPt - Inset("tIns", 45720) - Inset("bIns", 45720);
        // A text area narrower or lower than its insets collapses to its middle (measured with the object model: a
        // box 5 pt wide with insets of 10 and 2 pt sets its lines at 6.5 pt, a box 1 pt high 0.5 pt below its top).
        if (width < 0)
            (left, width) = (left + width / 2, 0);
        if (height < 0)
            (top, height) = (top + height / 2, 0);
        // A placeholder without width does not wrap its text (measured: one line in footer, body and title
        // placeholders 0 wide; text boxes and shapes 0 wide, and placeholders 1 pt wide, wrap every character).
        var wraps = Body("wrap") != "none" && !(boxWidth == 0 && Placeholders.Ph(chain.Shapes[0].Element) != null);
        // Excel lays all text of its shapes out on the font's own advances (TextStyle.Unrounded), in lines as high as the fonts say.
        natural = (slide.Presentation.Excel || InDiagram) && !OpenDocument;
        unrounded = natural || OpenDocument;
        var bending = bodies.Select(b => b?.Element(Ns.A + "prstTxWarp")).FirstOrDefault(e => e != null);
        var bends = bending != null ? TextWarp.Definition(bending) : null;
        if (bends != null && Body("vert") is "vert" or "vert270" or "eaVert" or "mongolianVert" or "wordArtVert" or "wordArtVertRtl"
            && !slide.Presentation.Word && !OpenDocument)
            return EmitWarped(BeforeWarp(txBody, sources, Body("vert")!, height, wraps, fontScale, spacingReduction, TextWarp.FollowsPaths(bends)), left, top, height, "t",
                bending!, bends, (geometry.TextLeft, geometry.TextTop, geometry.TextRight - geometry.TextLeft, geometry.TextBottom - geometry.TextTop),
                Body("fromWordArt") is "1" or "true", width, Body("vert") == "vert270" && !TextWarp.FollowsPaths(bends));
        // Vertical text (catalog: text.vertical); the insets stay with the shape's sides. A shape that grows to it grows
        // across its lines, as wide as the text's height turned and its left and right insets (measured with PowerPoint
        // 365's object model: text boxes of vertical text 29.08 and 58.16 pt wide take 14.54 pt more for a line of
        // "Zeile neu" more, their right edges staying).
        if (Body("vert") is "vert" or "vert270" or "eaVert" or "mongolianVert")
        {
            if (Refit && autofit?.Name.LocalName == "spAutoFit"
                && Layout(txBody, sources, Math.Max(0, height), wraps, fontScale, spacingReduction) is var turned)
                Fitted = new TextFit(1, 0, (turned.Bound + Inset("lIns", 91440) + Inset("rIns", 91440)) * (OpenDocument ? 1 : 517.0 / 512), Body("anchor") ?? "t", Body("vert"));
            return Unflipped(() => RenderTurned(txBody, sources, Body("vert")!, left, top, width, height, wraps, fontScale, spacingReduction, Body("anchor") ?? "t",
                Body("anchorCtr") is "1" or "true", OpenDocument ? Across(bodies.Find(b => b?.Attribute("anchorCtr") != null)) : null, Cuts()));
        }
        if (Body("vert") is "wordArtVert" or "wordArtVertRtl")
            return Unflipped(() => RenderStacked(Layout(txBody, sources, 1e6, false, fontScale, spacingReduction), Body("vert") == "wordArtVertRtl", left, top, width, height,
                Body("anchor") ?? "t", wraps, Body("anchorCtr") is "1" or "true", Cuts()));
        // Columns (catalog: text.columns): the text is laid out at the column width and its lines are shared out
        // evenly over the columns (measured: 33 lines in three columns become 11, 11 and 11, even when they overflow).
        var columns = Math.Clamp(int.TryParse(Body("numCol"), out var columnCount) ? columnCount : 1, 1, 16);
        var columnGap = (long.TryParse(Body("spcCol"), out var gap) ? gap : 0) / Units.EmuPerPoint;
        var columnWidth = columns > 1 ? Math.Max(0, (width - (columns - 1) * columnGap) / columns) : width;
        // WordArt transforms bend the glyph outlines into the preset's paths in the shape's text rectangle; text following
        // paths (arches, circle, button) is not wrapped (measured: a long line runs once around the circle, and stays
        // whole on the button's lower arc).
        var (warp, warpDefinition) = (bending, bends);
        var wrap = wraps && !(warpDefinition != null && TextWarp.FollowsPaths(warpDefinition));
        fitting = OpenDocument && warp == null && autofit?.Name.LocalName == "normAutofit";
        // So does Word with the text of its WordArt.
        unrounded = natural || OpenDocument || slide.Presentation.Word && warpDefinition != null;
        // Space before the first paragraph and after the last counts only when the body asks for it (measured).
        var spaceFirstLast = Body("spcFirstLastPara") is "1" or "true";
        // Warped text keeps its size and scale (measured with PowerPoint 365's object model: WordArt growing to its text
        // stays as large with a line more); text in columns shrinks to fit its tallest column (see Columns), measured to its
        // last line's descent at its spacing (measured: three columns of 48 lines 12.6 pt apart at 62.5 % and 20 % less
        // spacing fit 224.68 pt, the tallest 224.2 pt high as TextRange.BoundHeight says, which to the descent at single
        // spacing would not fit; four columns of 12 lines PowerPoint 365 fits at 92.5 % and 10 % less spacing).
        var refit = Refit && warp == null;
        if (refit && autofit?.Name.LocalName == "normAutofit")
        {
            (fontScale, spacingReduction) = Fit(txBody, sources, Math.Max(0, columnWidth), wrap, spaceFirstLast, height,
                columns > 1 ? (columns, columnGap, Body("rtlCol") is "1" or "true") : null);
            Fitted = new TextFit(fontScale, spacingReduction, null);
        }
        // In PowerPoint text that does not wrap keeps the spaces ending its lines (TextLayout.BreakLines); warped text
        // counts its lines' ends itself (TextWarp.Apply).
        var layout = Layout(txBody, sources, Math.Max(0, columnWidth), wrap, fontScale, spacingReduction, spaceFirstLast,
            trailingSpaces: !wrap && warp == null && !slide.Presentation.Word);
        // A shape that grows to its text is as high as the text (Bound) and its insets, by 517/512 (measured with
        // PowerPoint 365's object model: 144 boxes of 1 to 6 lines in four fonts, three sizes and three spacings, all to 0.001 pt);
        // text in columns as its tallest column, shared out at the shape's height now, where the lines do not fit it or fill
        // only the first column, there with the last paragraph's space after; lines that fit it in more columns leave it
        // (scratchpad b9/colfit.ps1, scratch/ColFit: 14 boxes with their spacing, size, anchor and insets, 12 changes each,
        // 179 of 182 heights to 0.02 pt, the others to 1 pt).
        var bound = layout.Bound;
        var fitted = true;
        // What only shapes of an OpenDocument file say stands at the body that says how the block stands.
        var told = OpenDocument ? bodies.Find(b => b?.Attribute("anchorCtr") != null) : null;
        if (columns > 1)
        {
            var (whole, after) = (layout.Height, layout.After);
            layout = Columns(layout, columns, columnWidth, columnGap, Body("rtlCol") is "1" or "true", height);
            // Lines that fit stand by their columns' height too (measured at 150 %, where at the bottom the last line stands
            // as far above it as its spacing takes).
            var grows = layout.Height > height + 0.01;
            bound = grows ? layout.Bound : layout.Height + after;
            if (!grows)
                layout.Bound = layout.Height;
            fitted = grows || layout.Height >= whole - 0.01;
        }
        else if (OpenDocument && (Across(told) ?? (!wrap && TextLayout.Widest(layout) > width + 0.01 ? Wide(told) : null)) is { } share)
            layout = TextLayout.PlaceBlock(layout, width, share, block => Layout(txBody, sources, block, wrap, fontScale, spacingReduction, spaceFirstLast,
                trailingSpaces: !wrap && warp == null && !slide.Presentation.Word));
        else if (Body("anchorCtr") is "1" or "true")
            TextLayout.CenterBlock(layout, width);
        // The least height one has that was read from a file of OpenDocument.
        if (refit && fitted && autofit?.Name.LocalName == "spAutoFit")
        {
            var least = bodies.Select(b => (long?)b?.Attribute(Docx.Wml.Own + "least")).FirstOrDefault(v => v != null) ?? 0;
            var needed = (bound + Inset("tIns", 45720) + Inset("bIns", 45720)) * (OpenDocument ? 1 : 517.0 / 512);
            Fitted = new TextFit(1, 0, Math.Max(least / Units.EmuPerPoint, needed), Body("anchor") ?? "t")
            {
                Needed = needed,
                Width = wrap ? null : TextLayout.Widest(layout) + Inset("lIns", 91440) + Inset("rIns", 91440),
                Area = ((geometry.TextRight - geometry.TextLeft) / PxPerPt, (geometry.TextBottom - geometry.TextTop) / PxPerPt),
            };
        }
        layout = Cut(layout, Cuts(), height, width);
        if (warp != null && warpDefinition is { } definition)
        {
            var box = (geometry.TextLeft, geometry.TextTop, geometry.TextRight - geometry.TextLeft, geometry.TextBottom - geometry.TextTop);
            return EmitWarped(layout, left, top, height, Body("anchor") ?? "t", warp, definition, box, Body("fromWordArt") is "1" or "true", width);
        }
        // Text that should fit its shape and does not begins at its top too.
        var items = Emit(layout, left, top, height, (Beyond(told) == false || fitting) && layout.Bound > height ? "t" : Body("anchor") ?? "t", unflip ? boxWidth : null);
        // horzOverflow clip cuts the text at the sides of the text rectangle (measured: not at the insets).
        if (Body("horzOverflow") == "clip" && items.Count > 0)
        {
            var id = $"hc{++nextClip}";
            items = [new DefsItem($"<clipPath id=\"{id}\"><rect x=\"{Units.Css(geometry.TextLeft)}\" y=\"-100000\" width=\"{Units.Css(geometry.TextRight - geometry.TextLeft)}\" height=\"200000\"/></clipPath>"),
                new SvgGroupItem($" clip-path=\"url(#{id})\"", items)];
        }
        return items;

        string? Cuts() => slide.Presentation.Told ? null : Body("vertOverflow");

        // Vertical text turned back in a flipped shape as Emit turns horizontal text back: about the middle of its room.
        List<SceneItem> Unflipped(Func<List<SceneItem>> draw)
        {
            if (!unflip)
                return draw();
            var back = new Matrix(-1, 0, 0, 1, boxWidth, 0);
            turned = back;
            try
            {
                return draw() is { Count: > 0 } drawn ? [new TransformItem(back, drawn)] : [];
            }
            finally
            {
                turned = Matrix.Identity;
            }
        }
    }

    /// <summary>
    /// Text that does not fit its shape loses its last lines with vertOverflow ellipsis (an ellipsis ends the last line kept)
    /// or clip; the remaining lines are anchored as usual (measured in every direction of text, each at all three anchors).
    /// </summary>
    static LaidOutText Cut(LaidOutText layout, string? over, double high, double wide)
    {
        if (over is not ("ellipsis" or "clip") || layout.Height <= high + 0.01 || layout.Lines.Count < 2)
            return layout;
        var kept = layout.Lines.TakeWhile((l, i) => i == 0 || l.Baseline + l.Descent <= high + 0.01).ToList();
        if (kept.Count == layout.Lines.Count)
            return layout;
        var trimmed = new LaidOutText { Height = kept[^1].Baseline + kept[^1].Descent, Bound = kept[^1].Baseline + kept[^1].Ending };
        trimmed.Lines.AddRange(kept);
        if (over == "ellipsis")
            TextLayout.Ellipsize(kept[^1], wide);
        return trimmed;
    }

    /// <summary>
    /// Text turned by 90° (vert, and East Asian vertical text) or 270° (vert270): laid out along the shape's height
    /// and anchored across it, the text's top facing right (left for vert270); anchorCtr centers it along the height
    /// (measured: LibreOffice's oox/tdf151008_eaVertAnchor), in OpenDocument files as <see cref="Across"/> says. East Asian vertical text keeps its ideographs upright;
    /// mongolianVert stacks its lines from left to right.
    /// </summary>
    List<SceneItem> RenderTurned(XElement txBody, List<Source> sources, string mode, double left, double top, double width, double height,
        bool wrap, double fontScale, double spacingReduction, string anchor, bool anchorCenter, double? across, string? over)
    {
        var layout = Cut(Along(mode, () => Layout(txBody, sources, Math.Max(0, height), wrap, fontScale, spacingReduction)), over, width, height);
        if (across is { } share)
            layout = TextLayout.PlaceBlock(layout, Math.Max(0, height), share, block => Layout(txBody, sources, block, wrap, fontScale, spacingReduction));
        else if (anchorCenter)
            TextLayout.CenterBlock(layout, height);
        return EmitTurned(layout, mode, left, top, width, height, anchor);
    }

    /// <summary>Emits text laid out along <paramref name="height"/> turned into the area (see <see cref="RenderTurned"/>).</summary>
    public List<SceneItem> EmitTurned(LaidOutText layout, string mode, double left, double top, double width, double height, string anchor, bool centered = false)
    {
        if (mode is "wordArtVert" or "wordArtVertRtl")
            return RenderStacked(layout, mode == "wordArtVertRtl", left, top, width, height, anchor, wraps: true, centered);
        if (centered)
            TextLayout.CenterBlock(layout, height);
        if (mode is "eaVert" or "mongolianVert")
            layout = Upright(layout);
        Func<LaidOutLine, double>? shift = null;
        if (mode == "mongolianVert")
        {
            // The block's anchor and its lines are mirrored: the first line lies left.
            anchor = anchor switch { "t" => "b", "b" => "t", _ => anchor };
            var total = layout.Bound;
            shift = line => total - 2 * line.Baseline - line.Descent + line.Ascent;
        }
        var (matrix, css) = mode == "vert270"
            ? (new Matrix(0, -1, 1, 0, left * PxPerPt, (top + height) * PxPerPt), $"matrix(0 -1 1 0 {Px(left)} {Px(top + height)})")
            : (new Matrix(0, 1, -1, 0, (left + width) * PxPerPt, top * PxPerPt), $"matrix(0 1 -1 0 {Px(left + width)} {Px(top)})");
        var (grid, before) = (Grid, turned);
        Grid = grid?.Of(matrix);
        turned = before.Then(matrix);
        try
        {
            return [new TransformItem(matrix, Emit(layout, 0, 0, width, anchor, lineShift: shift)) { Css = css }];
        }
        finally
        {
            Grid = grid;
            turned = before;
        }
    }

    /// <summary>How the text emitted is turned in its shape (see EmitTurned).</summary>
    Matrix turned = Matrix.Identity;

    /// <summary>
    /// A line emitted, for the effects of the shape and the groups around it (see SlideRenderer.Gather), in pixels: how it is
    /// turned in the shape, its box (as at single spacing: more or less of it leaves it where it is, measured), the size of its
    /// largest letters (0 where the box is the letters' own), and what effects its words have, drawn at a scale (see
    /// SvgEffects.TextScale).
    /// </summary>
    public sealed record LineBox(Matrix Placed, (double X, double Y, double W, double H) Box, double Size, List<XElement> Effects, double Scale);

    /// <summary>Takes the boxes of the lines emitted; null where nothing asks for them.</summary>
    public List<LineBox>? LineBoxes { get; set; }

    /// <summary>The filter of what casts a scaled or skewed shadow, where that is more than the letters as they are (see EffectModel.CastsMore).</summary>
    static (string Id, EffectModel Model)? Casting((string Id, EffectModel Model)? filter) => filter is { Model.CastsMore: true } ? filter : null;

    /// <summary>Splits runs so that East Asian characters stand alone as upright runs.</summary>
    static LaidOutText Upright(LaidOutText layout)
    {
        foreach (var line in layout.Lines)
        {
            var runs = new List<PlacedRun>();
            foreach (var run in line.Runs)
            {
                // East Asian characters stand upright, and digits of runs that ask for it (a:rPr kumimoji; measured).
                bool Stands(char c) => Scripts.Upright(c) || run.Style.UprightDigits && char.IsAsciiDigit(c);
                if (run.Picture != null || !run.Text.Any(Stands))
                {
                    runs.Add(run);
                    continue;
                }
                var style = run.Style;
                var advances = style.Advances(run.Text, style.Kerning);
                var x = run.X;
                var start = 0;
                for (var i = 0; i <= run.Text.Length; i++)
                {
                    var upright = i < run.Text.Length && Stands(run.Text[i]);
                    if (i < run.Text.Length && !upright)
                        continue;
                    if (i > start)
                    {
                        var w = advances[start..i].Sum();
                        runs.Add(run with { Text = run.Text[start..i], X = x, Width = w, Start = run.Start < 0 ? -1 : run.Start + start });
                        x += w;
                    }
                    if (upright)
                    {
                        runs.Add(run with { Text = run.Text[i].ToString(), X = x, Width = advances[i], Upright = true, Start = run.Start < 0 ? -1 : run.Start + i });
                        x += advances[i];
                    }
                    start = i + 1;
                }
            }
            line.Runs.Clear();
            line.Runs.AddRange(runs);
        }
        return layout;
    }

    /// <summary>
    /// Stacked WordArt text (wordArtVert): upright characters one below the other in columns that run left to right
    /// (right to left for wordArtVertRtl), breaking at spaces where text wraps. Measured: characters and columns are as far apart as
    /// <see cref="CellOf"/> says; the anchor places the columns, the alignment the characters in their column; trailing spaces
    /// take no room.
    /// </summary>
    List<SceneItem> RenderStacked(LaidOutText layout, bool rightToLeft, double left, double top, double width, double height, string anchor, bool wraps, bool centered = false,
        string? over = null)
    {
        var columns = Stacked(layout, wraps ? height : double.MaxValue, rightToLeft: false);
        if (over is "ellipsis" or "clip")
            columns = Kept(columns, width, height, over == "ellipsis");
        if (rightToLeft)
            columns.Reverse();
        // Centered as a block (anchorCtr), the letters stand about the middle of the height, their paragraphs aligned within the longest column.
        if (centered && columns.Count > 0 && columns.Max(c => c.High) is var longest)
            (top, height) = (top + (height - longest) / 2, longest);
        var total = columns.Sum(c => c.Wide);
        var start = anchor switch { "ctr" => (width - total) / 2, "b" => width - total, _ => 0.0 };
        if (rightToLeft) start = width - total - start;
        var stack = new SvgGroupItem(" data-tx=\"\"", []);
        var x = left + start;
        foreach (var column in columns)
        {
            var y = top + column.Align switch { "ctr" => (height - column.High) / 2, "r" => height - column.High, _ => 0.0 };
            foreach (var (letter, style, baseline, _) in column.Letters.Where(l => l.Letter != " "))
            {
                var w = style.Width(letter, false, spacing: false);
                stack.Items.AddRange(Text(new PlacedRun(letter, style, 0, w), x + (column.Wide - w) / 2, y + baseline));
            }
            if (column.Over > 0)
            {
                // The ellipsis lies along the column.
                var style = column.Letters[^1].Style;
                var (font, size) = (style.Font.Data, style.Size);
                var along = new Matrix(0, 1, -1, 0, (x + column.Wide / 2 - (font.Ascent - font.Descent) / 2 * size) * PxPerPt, (y + column.High) * PxPerPt);
                stack.Items.Add(new TransformItem(along, [.. Text(new PlacedRun("\u2026", style, 0, column.Over), 0, 0)]));
            }
            x += column.Wide;
        }
        return stack.Items.Count > 0 ? [stack] : [];
    }

    /// <summary>
    /// A column of upright letters: how wide and high it is, how far its paragraph is aligned along it, and each letter, spaces
    /// too, with its baseline and its end from the top.
    /// </summary>
    internal sealed record StackedColumn(double Wide, double High, string Align, IReadOnlyList<(string Letter, TextStyle Style, double Baseline, double To)> Letters)
    {
        /// <summary>How long the ellipsis is that follows the letters of a column cut short.</summary>
        public double Over { get; init; }
    }

    /// <summary>
    /// The room of an upright letter in stacked text, in points, down to its baseline and in all, which is also how wide a column of
    /// such letters is: the font's ascent and descent and 17 % of both above them (measured with twelve fonts, in one size and in two,
    /// plain and as WordArt: 1.31 em in Arial, 1.42 in Calibri, 1.55 in Segoe UI).
    /// </summary>
    static (double Depth, double High) CellOf(TextStyle style)
    {
        var font = style.Font.Data;
        var high = font.Ascent + font.Descent;
        return ((font.Ascent + 0.17 * high) * style.Size, 1.17 * high * style.Size);
    }

    /// <summary>
    /// Vertical text as a WordArt transform bends it (measured in all six ways of vertical text, in envelopes and along paths): in an
    /// envelope its lines run across, broken at the shape's height, those of vert and eaVert one below the other, East Asian
    /// characters lying on their left side in eaVert's, mongolianVert's lines from below, vert270 upside down as a whole; stacked
    /// letters lie on their left side too, their columns lines from below, from above for wordArtVertRtl. Along a path the letters of
    /// all six lie so, in the order of their lines, which do not wrap.
    /// </summary>
    LaidOutText BeforeWarp(XElement txBody, List<Source> sources, string mode, double height, bool wraps, double fontScale, double spacingReduction, bool follows)
    {
        if (!follows && mode is not ("wordArtVert" or "wordArtVertRtl"))
        {
            var layout = Layout(txBody, sources, Math.Max(0, height), wraps, fontScale, spacingReduction);
            if (mode is "eaVert" or "mongolianVert")
                layout = Upright(layout);
            if (mode != "mongolianVert")
                return layout;
            var turned = new LaidOutText { Height = layout.Height, Bound = layout.Bound };
            turned.Lines.AddRange(layout.Lines.Select(l => l.Moved(0, layout.Height - l.Baseline - l.Descent + l.Ascent)));
            return turned;
        }
        var columns = Stacked(Layout(txBody, sources, 1e6, false, fontScale, spacingReduction), wraps && !follows ? height : double.MaxValue, false);
        var (longest, total) = (columns.Max(c => c.High), columns.Sum(c => c.Wide));
        var lying = new LaidOutText { Lying = true, Height = total };
        var across = 0.0;
        foreach (var column in columns)
        {
            var middle = across + column.Wide / 2;
            across += column.Wide;
            var line = new LaidOutLine
            {
                Paragraph = lying.Lines.Count, Align = column.Align, Baseline = follows || mode == "wordArtVertRtl" ? middle : total - middle,
                Ascent = column.Wide / 2, Descent = column.Wide / 2, Width = column.High, Last = true,
            };
            var from = column.Align switch { "ctr" => (longest - column.High) / 2, "r" => longest - column.High, _ => 0.0 };
            var start = from;
            foreach (var (letter, style, _, to) in column.Letters)
            {
                line.Runs.Add(new PlacedRun(letter, style, from, start + to - from) { Upright = true });
                from = start + to;
            }
            lying.Lines.Add(line);
        }
        return lying;
    }

    /// <summary>The columns of a stacked text, from the left, broken at a height (see <see cref="RenderStacked"/>).</summary>
    internal static List<StackedColumn> Stacked(LaidOutText layout, double height, bool rightToLeft)
    {
        var columns = new List<(List<(string Text, TextStyle Style)> Cells, string Align)>();
        foreach (var paragraph in layout.Lines.GroupBy(l => l.Paragraph))
        {
            var cells = paragraph.SelectMany(l => l.Runs).Where(r => r.Picture == null)
                .SelectMany(r => SplitGraphemes(r.Style.AllCaps ? r.Text.ToUpperInvariant() : r.Text).Select(t => (Text: t, r.Style))).ToList();
            var align = paragraph.First().Align;
            var column = new List<(string Text, TextStyle Style)>();
            double used = 0;
            var i = 0;
            while (i < cells.Count)
            {
                // The next word with its trailing spaces.
                var end = i;
                while (end < cells.Count && cells[end].Text != " ") end++;
                while (end < cells.Count && cells[end].Text == " ") end++;
                var word = cells.GetRange(i, end - i);
                var length = word.Where(c => c.Text != " ").Sum(c => CellOf(c.Style).High);
                if (column.Count > 0 && used + length > height + 1e-6)
                {
                    columns.Add((column, align));
                    (column, used) = ([], 0);
                }
                // A word longer than a column breaks between its characters.
                foreach (var cell in word)
                {
                    var step = CellOf(cell.Style).High;
                    if (column.Count > 0 && cell.Text != " " && used + step > height + 1e-6)
                    {
                        columns.Add((column, align));
                        (column, used) = ([], 0);
                    }
                    column.Add(cell);
                    used += step;
                }
                i = end;
            }
            columns.Add((column, align));
        }
        var result = new List<StackedColumn>();
        foreach (var (cells, align) in columns)
        {
            var visible = cells.ToList();
            while (visible.Count > 0 && visible[^1].Text == " ") visible.RemoveAt(visible.Count - 1);
            var (letters, y) = (new List<(string, TextStyle, double, double)>(), 0.0);
            foreach (var (text, style) in visible)
            {
                var (depth, high) = CellOf(style);
                letters.Add((text, style, y + depth, y += high));
            }
            result.Add(new StackedColumn(cells.Count == 0 ? 1.41 * 18 : cells.Max(x => CellOf(x.Style).High), y, align, letters));
        }
        if (rightToLeft)
            result.Reverse();
        return result;
    }

    /// <summary>The columns of a stacked text that fit into a width, one at least; where there are more, an ellipsis may end the last of them.</summary>
    internal static List<StackedColumn> Kept(List<StackedColumn> columns, double wide, double high, bool ellipsis)
    {
        var (kept, used) = (0, 0.0);
        while (kept < columns.Count && (used += columns[kept].Wide) <= wide + 0.01 || kept == 0)
            kept++;
        if (kept >= columns.Count)
            return columns;
        var cut = columns.GetRange(0, kept);
        if (!ellipsis || cut[^1].Letters is not [.., var end] letters)
            return cut;
        var over = end.Style.Width("\u2026", end.Style.Kerning);
        bool Fits(int count) => letters[count - 1].To + over <= high + 0.01;
        var words = Enumerable.Range(1, letters.Count).Where(i => letters[i - 1].Letter != " " && (i == letters.Count || letters[i].Letter == " ")).ToList();
        var until = words.LastOrDefault(Fits);
        for (var i = letters.Count; until == 0; i--)
            until = i == 1 || Fits(i) ? i : 0;
        cut[^1] = cut[^1] with { Letters = letters.Take(until).ToList(), High = letters[until - 1].To, Over = over };
        return cut;
    }

    static IEnumerable<string> SplitGraphemes(string text)
    {
        var e = System.Globalization.StringInfo.GetTextElementEnumerator(text);
        while (e.MoveNext())
            yield return (string)e.Current;
    }

    /// <summary>
    /// The lines of a layout distributed over columns, each column starting at the top: each takes the lines that fit
    /// a height, the text area's or, where they do not all fit that, the least above an even share of the text's height
    /// at which they do (measured with the object model, 783 boxes of 2 to 4 columns, 10 to 200 pt high: 7 lines in 2
    /// columns 5 lines high are 5 and 2, 3 lines high 4 and 3; 13 lines in 3 columns 5, 5 and 3, plain and with space
    /// between paragraphs all so, 91 % with one line of 48 pt among 18 pt, where the even share of lines gave 73 %).
    /// PowerPoint begins each column a number of whole pixels right of the first (measured: 30 boxes of 2 to 4 columns 94 to 243 px wide at whole
    /// pixels and at fractions of one, with gaps up to 13 px: all 60 places rounded half up).
    /// </summary>
    LaidOutText Columns(LaidOutText layout, int columns, double columnWidth, double gap, bool rightToLeft, double areaHeight)
    {
        var lines = layout.Lines;
        if (lines.Count == 0)
            return layout;
        double Bottom(int line, int from) => lines[line].Baseline + lines[line].Descent - (lines[from].Baseline - lines[from].Ascent);
        var ends = new int[columns];
        var fill = areaHeight;
        // Where the lines fill a height, from each column's top: false, with the least height at which a column takes a line more.
        bool Fills(double height, out double more)
        {
            more = double.MaxValue;
            var from = 0;
            for (var c = 0; c < columns; c++)
            {
                var end = from + 1;
                while (end < lines.Count && Bottom(end, from) <= height + 0.01)
                    end++;
                ends[c] = end;
                if (end >= lines.Count)
                {
                    for (var rest = c + 1; rest < columns; rest++)
                        ends[rest] = end;
                    return true;
                }
                more = Math.Min(more, Bottom(end, from));
                from = end;
            }
            return false;
        }
        if (!Fills(fill, out var next))
        {
            fill = Math.Max(fill, Bottom(lines.Count - 1, 0) / columns);
            while (!Fills(fill, out next))
                fill = next;
        }
        var result = new LaidOutText();
        double tallest = 0;
        var start = 0;
        for (var c = 0; c < columns && start < lines.Count; c++)
        {
            var columnTop = lines[start].Baseline - lines[start].Ascent;
            var dx = Device.OnX((rightToLeft ? columns - 1 - c : c) * (columnWidth + gap) * PxPerPt, HalfUp) / PxPerPt;
            for (var i = start; i < ends[c]; i++)
                result.Lines.Add(lines[i].Moved(dx, lines[i].Baseline - columnTop));
            var bottom = Bottom(ends[c] - 1, start);
            if (bottom > tallest)
                (tallest, result.Bound) = (bottom, bottom - lines[ends[c] - 1].Descent + lines[ends[c] - 1].Ending);
            start = ends[c];
        }
        result.Height = tallest;
        return result;
    }

    /// <summary>
    /// Text with a WordArt transform (catalog: text.warp): the glyph outlines in pixels, warped by
    /// <see cref="TextWarp"/>, one path per run style; the text stays transparent on top for selection.
    /// </summary>
    List<SceneItem> EmitWarped(LaidOutText layout, double left, double top, double height, string anchor, XElement warp,
        Drawing.Geometry.GeometryDefinition definition, (double L, double T, double W, double H) box, bool fromWordArt, double width, bool upsideDown = false)
    {
        var offset = anchor switch { "ctr" => (height - layout.Height) / 2, "b" => height - layout.Height, _ => 0 };
        // Word bends the lines of its own WordArt where it laid them out, not on whole pixels: snapped baselines,
        // stretched with the glyphs, would stand up to 0.75 pt of layout apart from Word's (docx/local/wap-1: Arial
        // 20 pt lines 23 pt apart drawn 23.25 pt apart, 3.6 times that in the shape). Text converted from old WordArt
        // keeps the pixels its lines were measured with (docx/local/vwa-*).
        double Baseline(double at) => slide.Presentation.Word && !fromWordArt || layout.Lying ? at : Snap(at);
        // Word's VML WordArt places its glyphs along paths by their advances (see TextWarp.FollowPath).
        var textPath = slide.Presentation.Word && warp.Attribute(TextWarp.TextPath) != null;
        var glyphs = new List<TextWarp.Glyph>();
        var owners = new List<TextStyle>();
        var selection = new List<SceneItem>();
        for (var lineIndex = 0; lineIndex < layout.Lines.Count; lineIndex++)
        {
            var line = layout.Lines[lineIndex];
            var baseline = top + Baseline(offset + line.Baseline);
            foreach (var run in line.Runs)
            {
                if (string.IsNullOrWhiteSpace(run.Text))
                    continue;
                var style = run.Style;
                var data = style.Font.Data;
                var text = style.AllCaps ? run.Text.ToUpperInvariant() : run.Text;
                var scale = style.Size * PxPerPt / data.UnitsPerEm;
                var position = (left + run.X) * PxPerPt;
                var spacing = style.Apart(style.LetterSpacing) * PxPerPt;
                // A letter lying on its left side turns there about its place on the line: a stacked one so that its baseline crosses
                // the line at its depth, half its width on either side, one among others about the middle of its em box.
                var stands = (X: position, Y: baseline * PxPerPt);
                var lies = !run.Upright ? (X: 0.0, Y: 0.0) : layout.Lying
                    ? (X: position + CellOf(style).Depth * PxPerPt, Y: baseline * PxPerPt + style.Width(text, false, spacing: false) * PxPerPt / 2)
                    : (X: position + run.Width / 2 * PxPerPt + 0.38 * style.Size * PxPerPt, Y: (baseline - 0.38 * style.Size + run.Width / 2) * PxPerPt);
                foreach (var g in data.Glyphs(text, style.Kerning))
                {
                    var outline = data.Outline(g.Id, style.Font.SyntheticBold, style.Font.SyntheticItalic);
                    if (outline.Length > 0 && run.Upright)
                    {
                        var contours = TextWarp.Contours(outline, position + g.OffsetX * style.Size * PxPerPt, baseline * PxPerPt - g.OffsetY * style.Size * PxPerPt, scale, false);
                        glyphs.Add(new TextWarp.Glyph([.. contours.Select(c => c.Select(p => (lies.X + (p.Y - stands.Y), lies.Y - (p.X - stands.X))).ToList())], lineIndex, baseline * PxPerPt)
                        {
                            Middle = layout.Lying ? (left + run.X + run.Width / 2) * PxPerPt : null,
                        });
                        owners.Add(style);
                    }
                    else if (outline.Length > 0)
                    {
                        var x = position + g.OffsetX * style.Size * PxPerPt;
                        var y = baseline * PxPerPt - g.OffsetY * style.Size * PxPerPt;
                        glyphs.Add(new TextWarp.Glyph(TextWarp.Contours(outline, x, y, scale, slide.Presentation.Word), lineIndex, baseline * PxPerPt)
                        {
                            Middle = textPath ? position + style.Rounded(g.Advance * style.Size) * PxPerPt / 2 : null,
                        });
                        owners.Add(style);
                    }
                    position += (style.Rounded(g.Advance * style.Size) + style.Apart(g.Kerning * style.Size)) * PxPerPt + spacing;
                }
                selection.Add(new SvgTextItem(text, Enumerable.Repeat((left + run.X) * PxPerPt, text.Length).ToArray(), baseline * PxPerPt, data, style.Size * PxPerPt, style.Color)
                {
                    Hidden = true, Placement = $" x=\"{Px(left + run.X)}\"",
                });
            }
        }
        // VML WordArt that trims its text centres each line by its ink, spaces before and after it inked over their
        // advance (measured with docx/local/wtu-*: "11" and "rr" under "HHHHHH" with their ink's middle on the shape's,
        // in textPlain and textSlantUp; wts-*, wtu-*-lead1, -lead3: "HH" with one and three spaces after it 8.6 and 21.9
        // pt further left, before it as far right; docx/external/libreoffice/extras-ooxmlexport/
        // testWordArtWithinDraingtool: "program and "); untrimmed text keeps its advances (vwa-calibri2: "Air" over
        // "plane" in Calibri). Lines along paths (arches) are left as they are.
        if (fromWordArt && slide.Presentation.Word && warp.Attribute(TextWarp.Trimmed) != null && !TextWarp.FollowsPaths(definition))
        {
            for (var l = 0; l < layout.Lines.Count; l++)
            {
                var line = layout.Lines[l];
                var members = Enumerable.Range(0, glyphs.Count).Where(i => glyphs[i].Line == l && glyphs[i].Contours.Any(c => c.Count > 0)).ToList();
                if (line.Align != "ctr" || members.Count == 0 || line.Runs.Count == 0)
                    continue;
                var points = members.SelectMany(i => glyphs[i].Contours).SelectMany(c => c).ToList();
                var (inkStart, inkEnd) = (points.Min(p => p.X), points.Max(p => p.X));
                var (first, last) = (line.Runs.MinBy(r => r.X)!, line.Runs.MaxBy(r => r.X + r.Width)!);
                if (first.Text.Length > 0 && char.IsWhiteSpace(first.Text[0]))
                    inkStart = Math.Min(inkStart, (left + first.X) * PxPerPt);
                if (last.Text.Length > 0 && char.IsWhiteSpace(last.Text[^1]))
                    inkEnd = Math.Max(inkEnd, (left + last.X + last.Width) * PxPerPt);
                var shift = (left + line.Runs.Min(r => r.X) + line.Width / 2) * PxPerPt - (inkStart + inkEnd) / 2;
                foreach (var contour in members.SelectMany(i => glyphs[i].Contours))
                {
                    for (var k = 0; k < contour.Count; k++)
                        contour[k] = (contour[k].X + shift, contour[k].Y);
                }
            }
        }
        var adjustments = warp.Element(Ns.A + "avLst")?.Elements(Ns.A + "gd")
            .Select(gd => new Drawing.Geometry.Guide(gd.Str("name") ?? "", gd.Str("fmla") ?? "val 0")).ToList() ?? [];
        // Each line's alignment with the free space before and after it in the text box (pixels, insets included).
        (string, double, double, double) Alignment(int index)
        {
            var line = layout.Lines[index];
            var start = line.Runs.Count > 0 ? line.Runs.Min(r => r.X) : 0;
            return (line.Align, (left + start) * PxPerPt - box.L, box.L + box.W - (left + start + line.Width) * PxPerPt, line.Width * PxPerPt);
        }
        // Every line's baseline and how far below a single path it lies when it is the line next to it: 0.78 em under
        // the top of its line box in PowerPoint (measured with Arial and Times New Roman in 48 sizes of 10 to 57 pt, each within 0.001 em once its
        // baseline's whole pixel is counted in), 0.79 in Word and for converted WordArt (eight fonts on circles, 12 to 72 pt), in Word's VML
        // WordArt half an em less the font's GDI descent (see TextWarp.FollowPath); and its line box.
        var plain = !slide.Presentation.Word && !fromWordArt;
        var lines = layout.Lines.Select(l =>
        {
            var baseline = (top + Baseline(offset + l.Baseline)) * PxPerPt;
            // Lying letters have their middle on the line, which a path crosses 0.15 of the way across above it (measured with twelve fonts).
            var drop = layout.Lying ? 0.15 * (l.Ascent + l.Descent) : textPath && l.Runs.MaxBy(r => r.Style.Size) is { } largest
                ? (0.5 - largest.Style.Font.Data.WinDescent) * largest.Style.Size
                : l.Ascent - (plain ? 0.78 : 0.79) * (l.Runs.Count > 0 ? l.Runs.Max(r => r.Style.Size) : l.Ascent / 1.2 / 0.8);
            // In PowerPoint spaces at the line's ends count where an envelope stretches it (see TextWarp.Apply), not the
            // space a wrapped line breaks at (measured: local/warpprobe7's wrapped lines in textButtonPour keep their ink
            // across the envelope).
            var (first, last) = l.Runs.Count > 0 && !slide.Presentation.Word ? (l.Runs.MinBy(r => r.X), l.Runs.MaxBy(r => r.X + r.Width)) : (null, null);
            return new TextWarp.Line(baseline, drop * PxPerPt, baseline - l.Ascent * PxPerPt, baseline + l.Descent * PxPerPt)
            {
                Start = first is { Text.Length: > 0 } && char.IsWhiteSpace(first.Text[0]) ? (left + first.X) * PxPerPt : null,
                End = last is { Text.Length: > 0 } && char.IsWhiteSpace(last.Text[^1]) && (l.Last || l.Break >= 0)
                    ? (left + last.X + last.Width) * PxPerPt : null,
                Exact = plain && !layout.Lying ? (top + offset + l.Baseline) * PxPerPt : null,
            };
        }).ToList();
        var warped = TextWarp.Apply(definition, adjustments, box, glyphs, fromWordArt, Alignment, lines, word: slide.Presentation.Word && !fromWordArt);
        if (upsideDown)
            warped = [.. warped.Select(g => g.Select(c => c.Select(p => (2 * box.L + box.W - p.X, 2 * box.T + box.H - p.Y)).ToList()).ToList())];
        for (var i = 0; i < warped.Count && Outlines != null; i++)
            Outlines.Add((warped[i], (owners[i].Paint is { } warpedPaint ? Fill.MainColor(warpedPaint) : null) ?? owners[i].Color,
                owners[i].Paint is not (null or SolidFill or NoFill), owners[i].Paint is { } along and not (SolidFill or NoFill) ? Paint.Edges(along, box.W, box.H, 0, (box.L, box.T)) : null));

        // Warped text counts with its letters' own outlines (measured).
        if (LineBoxes != null && warped.SelectMany(g => g).SelectMany(c => c).ToList() is { Count: > 0 } ink)
            LineBoxes.Add(new LineBox(turned, SvgEffects.Around(ink), 0, [.. owners.Select(o => o.Effects).OfType<XElement>().Distinct()], 1));

        var warpedText = new SvgGroupItem(" data-tx=\"\"", []);
        var defs = new StringBuilder();
        // Shadows, glow and inner shadows fall on the warped glyphs, sized with their line's largest font.
        var lineSizes = layout.Lines.Select(l => l.Runs.Count > 0 ? l.Runs.Max(r => r.Style.Size) : 0).ToList();
        for (var i = 0; i < warped.Count;)
        {
            var style = owners[i];
            var contours = new List<List<(double X, double Y)>>();
            var glyphGroups = new List<List<List<(double X, double Y)>>>();
            var j = i;
            for (; j < warped.Count && ReferenceEquals(owners[j], style); j++)
            {
                if (warped[j].Count > 0)
                {
                    contours.AddRange(warped[j]);
                    glyphGroups.Add(warped[j]);
                }
            }
            var compound = style.Line is { Compound: not "sng" };
            var fillPaint = style.Paint is { } paint and not NoFill and not SolidFill ? paint : new SolidFill(style.Color);
            var fill = style.Paint is { } painted and not NoFill and not SolidFill
                ? Paint.Fill(painted, box.W, box.H, defs, 0, (box.L, box.T))
                : $" fill=\"{style.Color.ToHex()}\"" + (style.Color.A < 0.999 ? $" fill-opacity=\"{Units.Css4(style.Color.A)}\"" : "");
            var stroke = !compound && style.Line is { } outline ? Paint.Stroke(outline, box.W, box.H, defs) : "";
            var singleLine = compound ? null : style.Line;
            List<SceneItem> BuildWarpedPaths(string lead = "")
            {
                var path = new ShapePathItem(TextWarp.PathData(contours), fillPaint, singleLine, $"{fill}{stroke}") { Lead = lead };
                if (!compound)
                    return [path];
                var parts = new List<SceneItem> { path };
                parts.AddRange(CompoundLines.ContourStrokes(glyphGroups, style.Line!, p => Paint.Stroke(p, box.W, box.H, defs)));
                return lead.Length > 0 ? [new SvgGroupItem(lead, parts)] : parts;
            }
            // A VML WordArt shape's effects keep the shape's sizes (measured with docx/local/vps-wa-plain, vps-wa-4: its
            // shadow 2 pt off by default and 4 pt where it says so, not scaled with the text), and so do PowerPoint's
            // effects of warped text (measured with poi/PPTWithAttachments's WordArt in 10 and 40 pt, with and without
            // fromWordArt: its shadow 44.4 pt up and left in all, unscaled or scaled to 125 %).
            SvgEffects.TextScale? scale = style.Effects?.Attribute(TextWarp.ShapeEffects) != null || !slide.Presentation.Word ? null : SvgEffects.TextScale.Of(lineSizes[glyphs[i].Line]);
            // A scaled or skewed shadow of WordArt is a transformed copy of its glyphs behind them, about the
            // shape's corner or side (docx/local/vps-*; LibreOffice's extras-ooxmlexport/fdo78300: a perspective shadow
            // half as high and skewed left under "Homer was sleeping"); in PowerPoint of any warped text, its outline
            // casting it too (poi/PPTWithAttachments: a copy 125 % about the box's top left corner, 44.4 pt off).
            foreach (var copy in SvgEffects.Shadows(style.Effects, Colors, box.W, box.H, defs, scale: scale?.Outer ?? 1))
                warpedText.Items.Add(new TransformItem(Matrix.Translate(box.L, box.T), [new FilterItem(copy.Filter, copy.Model, [new TransformItem(copy.Transform,
                    [new ShapePathItem(TextWarp.PathData(contours), fillPaint, slide.Presentation.Word && fromWordArt ? null : singleLine, slide.Presentation.Word && fromWordArt ? fill : $"{fill}{stroke}")
                    {
                        Lead = $" transform=\"translate({Units.Css(-box.L)},{Units.Css(-box.T)})\"", Transform = Matrix.Translate(-box.L, -box.T),
                    }])])]) { Css = $"translate({Units.Css(box.L)},{Units.Css(box.T)})" });
            // On a printed page (Word) shadows and glow lie behind a copy of the glyphs and the glyphs themselves stay
            // unfiltered on top, as a page's runs do (PageRenderer.WithEffects): a filtered path is printed as a
            // picture (docx/external/libreoffice/extras-ooxmlexport/fdo80897: hollow WordArt with a shadow).
            SceneItem warpedItem;
            if (style.Effects is { } own && slide.Presentation.Word
                && SvgEffects.Filter(own, Colors, 0, 0, new StringBuilder(), boundingBox: true, text: scale, parts: SvgEffects.Parts.Shape) == null
                && SvgEffects.FilterOf(own, Colors, 0, 0, defs, boundingBox: true, text: scale, parts: SvgEffects.Parts.Outer) is { } outer)
            {
                var id = Paint.NewId("wa");
                warpedItem = new FilterCopyItem(id, outer.Id, outer.Model, BuildWarpedPaths($" id=\"{id}\""))
                {
                    Bare = true,
                };
            }
            else
            {
                var filter = style.Effects is { } effects ? SvgEffects.FilterOf(effects, Colors, 0, 0, defs, boundingBox: true, text: scale) : null;
                if (compound)
                {
                    var group = BuildWarpedPaths();
                    warpedItem = filter is { } own2
                        ? new SvgGroupItem($" filter=\"url(#{own2.Id})\"", group) { Effects = own2.Model }
                        : new SvgGroupItem("", group);
                }
                else
                {
                    warpedItem = new ShapePathItem(TextWarp.PathData(contours), fillPaint, singleLine,
                        $"{fill}{stroke}{(filter is { } own2 ? $" filter=\"url(#{own2.Id})\"" : "")}") { Effects = filter?.Model };
                }
            }
            // Reflection of warped WordArt: mirror the warped glyphs below their ink bottom.
            if (style.Effects?.Element(Ns.A + "reflection") is { } reflection && contours.Count > 0)
            {
                var points = contours.SelectMany(c => c).ToList();
                if (points.Count > 0)
                {
                    var (minX, maxX) = (points.Min(p => p.X), points.Max(p => p.X));
                    var (minY, maxY) = (points.Min(p => p.Y), points.Max(p => p.Y));
                    var rScale = scale ?? SvgEffects.TextScale.Of(lineSizes[glyphs[i].Line]);
                    var dist = Units.ToPx(reflection.Long("dist") ?? 0) * rScale.ReflectionDistance / 2;
                    var rBox = (minX, minY, Math.Max(1, maxX - minX), Math.Max(1, maxY - minY) + dist);
                    if (SvgEffects.ReflectionOf(style.Effects, rBox, defs, distanceScale: 0, blurScale: rScale.ReflectionBlur) is { } reflected)
                        warpedItem = new ReflectionItem(reflected, [warpedItem]);
                }
            }
            warpedText.Items.Add(warpedItem);
            i = j;
        }
        warpedText.Items.AddRange(selection);
        return defs.Length > 0 ? [new DefsItem(defs.ToString()), warpedText] : [warpedText];
    }

    /// <summary>The part the text laid out next stands in, whose relationships its links and pictures name (a shape's text sets it itself).</summary>
    internal void StandIn(string? part) => linkPart = part;

    /// <summary>Lays out the text of a table cell; <paramref name="tableStyles"/> are the cell's a:tcTxStyle elements, highest priority first.</summary>
    public LaidOutText LayoutCell(XElement txBody, IReadOnlyList<XElement> tableStyles, double width, bool wraps = true)
    {
        return Layout(txBody, CellSources(txBody, tableStyles), Math.Max(0, width), wraps, 1, 0);
    }

    /// <summary>The scene items of a laid-out text block placed in a box (points); anchor t, ctr or b.</summary>
    public List<SceneItem> Emit(LaidOutText layout, double left, double top, double height, string anchor, double? unflipWidth = null,
        Func<LaidOutLine, double>? lineShift = null)
    {
        var standing = turned;
        if (unflipWidth is { } over)
            standing = standing.Then(new Matrix(-1, 0, 0, 1, over, 0));
        var offset = anchor switch
        {
            // A text that shrinks to the shape of an OpenDocument file and still finds no room begins at its top (measured with LibreOffice).
            "ctr" or "b" when fitting && layout.Bound > height => 0,
            "ctr" => (height - layout.Bound) / 2,
            "b" => height - layout.Bound,
            _ => 0,
        };
        if (Grid == null)
            offset = Snap(offset);
        // Every baseline stands whole pixels below the block's top, which is where it falls in its box (see Row for small text).
        double Below(double depth) => top + offset + Snap(depth);
        double On(double baseline, TextStyle style) => Placed(baseline, style.Central || style.Size * PxPerPt < HintedBelow ? Row : null);

        var defs = new StringBuilder();
        var filters = new Dictionary<(XElement, double), (string Id, EffectModel Model)?>();
        // The point that stays where it is when an animation changes the font size (style.fontSize): the text's
        // anchor down, the first line's alignment across.
        var anchorAt = "";
        if (layout.Lines.Count > 0 && layout.Lines[0].Runs.Count > 0)
        {
            var first = layout.Lines[0];
            var start = left + first.Runs[0].X;
            var x = first.Align switch { "ctr" => start + first.Width / 2, "r" => start + first.Width, _ => start };
            var y = top + anchor switch { "ctr" => height / 2, "b" => height, _ => 0 };
            anchorAt = $" data-anchor=\"{Px(x)} {Px(y)}\"";
        }
        // Text drawn character by character: every paragraph's start in the whole text (paragraphs end with a break,
        // as PowerPoint counts them) and every character's word.
        var paragraphStarts = new Dictionary<int, int>();
        var words = Array.Empty<int>();
        var whole = "";
        if (units)
        {
            var body = new StringBuilder();
            foreach (var group in layout.Lines.GroupBy(l => l.Paragraph).OrderBy(g => g.Key))
            {
                paragraphStarts[group.Key] = body.Length;
                body.Append(group.First().ParagraphText).Append('\n');
            }
            // The text the units index (morph pairs words and letters by it).
            whole = $" data-text=\"{WebUtility.HtmlEncode(body.ToString())}\"";
            words = new int[body.Length];
            for (int i = 0, word = -1; i < body.Length; i++)
            {
                if (char.IsWhiteSpace(body[i]))
                {
                    words[i] = -1;
                    continue;
                }
                if (i == 0 || char.IsWhiteSpace(body[i - 1]))
                    word++;
                words[i] = word;
            }
        }
        var block = unflipWidth is { } w
            ? new SvgGroupItem($" data-tx=\"\"{whole} transform=\"matrix(-1 0 0 1 {Units.Css(w)} 0)\"", []) { Transform = new Matrix(-1, 0, 0, 1, w, 0) }
            : new SvgGroupItem($" data-tx=\"\"{whole}{anchorAt}", []);
        var paragraph = -1;
        List<SceneItem> items = [];
        // PowerPoint marks text behind all the text of its shape, whose letters reach into the lines beside theirs: a group by paragraph before the text's.
        List<SceneItem>? marks = null;
        var marked = 0;
        var tagging = Tagging();
        RunTags? tags = null;
        foreach (var line in layout.Lines)
        {
            // Every paragraph is a group of its own: animations build text by paragraph (catalog: animation.targets).
            if (line.Paragraph != paragraph)
            {
                tags?.End();
                paragraph = line.Paragraph;
                items = [];
                marks = OpenDocument ? items : null;
                block.Items.Add(new SvgGroupItem($" data-p=\"{paragraph}\"", items));
                tags = tagging(paragraph, items);
            }
            // Hinted text starts its line on the slide's whole pixels, and every format run of it does (see HintedShift).
            var lineLeft = left + HintedShift(line, left);
            // Baselines and glyphs sit on whole pixels counted from the top of the text and from the start of
            // each format run (measured with the text-snap deck; see Snap and Text).
            var shiftBy = lineShift?.Invoke(line) ?? 0;
            var baseline = Below(line.Baseline + shiftBy);
            // Text effects take their size from the line's largest font (measured: a 40 pt run beside a 120 pt run
            // casts the 120 pt run's shadow; see SvgEffects.TextScale).
            var effectSize = line.Runs.Count > 0 ? line.Runs.Max(r => r.Style.Size) : 0;
            var effectScale = SvgEffects.TextScale.Of(effectSize);
            // An empty paragraph does not count (measured).
            if (LineBoxes != null && line.Runs.Any(r => r.Picture != null || !string.IsNullOrWhiteSpace(r.Text)))
                LineBoxes.Add(new LineBox(standing, ((lineLeft + line.Runs.Min(r => r.X)) * PxPerPt, (baseline - line.Ascent) * PxPerPt,
                    line.Width * PxPerPt, (line.Ascent + line.SingleDescent) * PxPerPt), effectSize * PxPerPt, [.. line.Runs.Select(r => r.Style.Effects).OfType<XElement>().Distinct()], effectScale.Outer));
            // Where each run's format run starts in the line, where that is drawn and where in it its letters are counted anew.
            var starts = Starts(line, left);
            var shared = OpenDocument ? null : Shared(line, lineLeft, baseline);
            // All marks of a line are as high as its letters, their upper and lower edges on whole pixels as the baseline is (see TextLayout.Marks), the
            // others where the line has them, also where its letters start on a whole pixel (measured with boxes an eighth of a pixel apart).
            void Mark(RgbColor color, double from, double to)
            {
                var (above, below) = OpenDocument ? line.Marks : (-Snap(-line.Marks.Above), Snap(line.Marks.Below));
                if (marks == null)
                    block.Items.Insert(marked++, new SvgGroupItem($" data-m=\"{paragraph}\"", marks = []));
                marks.Add(new ShapeRectItem((left + from) * PxPerPt, Placed(baseline - above, null) * PxPerPt, (to - from) * PxPerPt, (above + below) * PxPerPt,
                    new SolidFill(color), null, $" fill=\"{color.ToHex()}\""));
            }
            foreach (var tab in line.Tabs.Where(t => t.Style.Highlight != null))
                Mark(tab.Style.Highlight!.Value, tab.From, tab.To);
            foreach (var (run, (formatOrigin, runLeft, counts)) in line.Runs.Zip(starts))
            {
                sharedUnderline = shared != null && shared.TryGetValue(run, out var common) ? common : null;
                if (run.Style.Inline is not Equations.Equation)
                    tags?.Meet(run);
                if (run.Style.Highlight is { } highlight)
                    Mark(highlight, run.X, run.X + run.Width);
                if (run.Struck is { } struck && line.Runs.Where(r => r.Start >= 0).ToList() is { Count: > 0 } behind)
                {
                    // The line through letters begins with the bullet before them, in their color.
                    var (from, to) = run.X <= behind[0].X ? (run.X, behind.Min(r => r.X)) : (behind.Max(r => r.X + r.Width), run.X + run.Width);
                    items.AddRange(SpaceDecorations(new PlacedRun(" ", struck, from, to - from), lineLeft + from,
                        struck.BaselineShift == 0 && !struck.Central ? baseline
                            : Below(line.Baseline + shiftBy - struck.BaselineShift * struck.Size + (struck.Central ? struck.Middle : 0))));
                }
                bare = OpenDocument || run.RightToLeft || run.Start < 0 || !run.Text.EndsWith(' ') || BetweenWords(line, run) ? 0
                    : run.Style.Width(run.Text[run.Text.TrimEnd(' ').Length..], false);
                if (run.Picture != null)
                {
                    var pictureHeight = run.PictureHeight;
                    items.Add(new ImageItem(run.Picture, (lineLeft + run.X) * PxPerPt, (On(baseline, run.Style) - pictureHeight) * PxPerPt, run.Width * PxPerPt, pictureHeight * PxPerPt));
                    continue;
                }
                if (string.IsNullOrWhiteSpace(run.Text))
                {
                    if (BetweenWords(line, run))
                        items.AddRange(SpaceDecorations(run, runLeft + run.X, run.Style.BaselineShift == 0 && run.Lift == 0
                            ? baseline
                            : Below(line.Baseline + shiftBy - run.Style.BaselineShift * run.Style.Size - run.Lift)));
                    continue;
                }
                if (run.Style.Inline is Equations.Equation equation)
                {
                    // An equation: its glyphs and rules, its characters transparent on top for selection.
                    var (drawn, mathText) = equation.Draw(lineLeft + run.X, baseline - run.Lift, slide.Presentation.Glyphs,
                        pixels: PixelsOf(equation, lineLeft + run.X, baseline - run.Lift));
                    tags?.Formula(mathText);
                    items.AddRange(drawn);
                    if (mathText.Length > 0)
                        items.Add(new HiddenSpanItem(mathText, lineLeft + run.X, baseline - run.Lift, run.Style.Size, equation.Width));
                    continue;
                }
                var filter = run.Style.Effects is { } effects
                    ? filters.TryGetValue((effects, effectSize), out var known)
                        ? known
                        : filters[(effects, effectSize)] = SvgEffects.FilterOf(effects, Colors, 0, 0, defs, boundingBox: true, text: effectScale)
                    : null;
                var level = run.Style.BaselineShift == 0 && run.Lift == 0 ? baseline : Below(line.Baseline + shiftBy - run.Style.BaselineShift * run.Style.Size - run.Lift);
                var shifted = On(level, run.Style);
                var box = (X: lineLeft + (line.Runs.Count > 0 ? line.Runs[0].X : 0), Y: baseline - line.Ascent, W: line.Width, H: line.Ascent + line.Descent);
                // Gradient and pattern fills span the line (measured: every line of a two-line text box starts the
                // gradient anew, from its ascent to its descent; for where it begins and ends see LaidOutLine.Painted).
                var painted = line.Painted is var (fillFrom, fillTo) && fillTo > fillFrom ? box with { X = lineLeft + fillFrom, W = fillTo - fillFrom } : box;
                if (units && run.Start >= 0 && !run.RightToLeft && !run.Upright
                    && Characters(run, run.X - formatOrigin, counts) is { } characters)
                {
                    foreach (var (piece, at, from, counted) in characters)
                    {
                        var index = paragraphStarts.GetValueOrDefault(line.Paragraph) + run.Start + at;
                        var word = index < words.Length ? words[index] : -1;
                        items.Add(new SvgGroupItem($" data-c=\"{index}\" data-w=\"{word}\"", Text(piece, runLeft + piece.X, shifted, filter, runLeft + formatOrigin, painted, defs, from, effectSize, counted, level)));
                    }
                    continue;
                }
                // A shadow that scales or skews the text (outerShdw sx, sy, kx, ky) is a transformed copy of the run behind
                // it, about the alignment point of its line's box, from the line's first character to its last and as high as the
                // line is (measured with one and two lines, wrapped, centered and of runs of two sizes and effects), in Word
                // of the run's box on its line (as for shapes, see SvgEffects.Shadows).
                if (run.Style.Effects is { } runEffects && !run.Upright)
                {
                    var (bx, by, bw, bh) = slide.Presentation.Word
                        ? ((runLeft + run.X) * PxPerPt, (baseline - line.Ascent) * PxPerPt, run.Width * PxPerPt, line.Ascent * PxPerPt)
                        : (box.X * PxPerPt, box.Y * PxPerPt, box.W * PxPerPt, box.H * PxPerPt);
                    foreach (var copy in SvgEffects.Shadows(runEffects, Colors, bw, bh, defs, scale: effectScale.Outer))
                        items.Add(new TransformItem(Matrix.Translate(bx, by), [new FilterItem(copy.Filter, copy.Model, [new TransformItem(copy.Transform,
                            [new TransformItem(Matrix.Translate(-bx, -by), [.. Text(run, runLeft + run.X, shifted, Casting(filter), runLeft + formatOrigin, painted, defs, counts: counts, level: level).Where(i => i is not LinkAreaItem)])
                                { Css = $"translate({Units.Css(-bx)} {Units.Css(-by)})" }])])]) { Css = $"translate({Units.Css(bx)} {Units.Css(by)})" });
                }
                var drawnRun = Text(run, runLeft + run.X, shifted, filter, runLeft + formatOrigin, painted, defs, effectSize: effectSize, counts: counts, level: level);
                // Upright characters in vertical text turn back about the middle of their em box, in PowerPoint's own lines where their font has it (measured with
                // six East Asian fonts at 14 to 44 pt).
                if (run.Upright)
                    items.Add(new RotatedItem(-90, runLeft + run.X + run.Width / 2, shifted - (run.Style.Central ? run.Style.Font.Data.SquareMiddle : 0.38) * run.Style.Size, drawnRun));
                else
                    items.AddRange(drawnRun);
            }
            (sharedUnderline, bare) = (null, 0);
            if (line.Id is { } id)
                items.Add(Places(id, line, lineLeft, baseline, starts, Device));
        }
        tags?.End();
        return defs.Length > 0 ? [new DefsItem(defs.ToString()), block] : [block];
    }

    /// <summary>
    /// The places of a laid-out line (see PlacesItem), in points from where its text area's left is <paramref name="left"/>,
    /// from its top to its bottom about its baseline: each character from where its glyphs start to where the next one's
    /// do, as Text draws them (in whole pixels from where its format run is, see Starts),
    /// right-to-left text from the right; a tab across its room; a line break and the paragraph's mark after the
    /// line's last character in reading order, or where an empty line's text would begin. Bullets and an ellipsis of
    /// the layout have none.
    /// </summary>
    static PlacesItem Places(int id, LaidOutLine line, double left, double baseline, List<(double Origin, double Left, Count[]? Counts)> placing, PixelGrid device)
    {
        var placed = new List<(int Index, double Start, double End, byte Format)>();
        for (var k = 0; k < line.Runs.Count; k++)
        {
            var run = line.Runs[k];
            if (run.Start < 0 || run.Picture != null)
                continue;
            var style = run.Style;
            var (origin, drawn, counts) = placing[k];
            double At(double from, int index) => drawn + origin + Counted(device, from, Counting(counts, index)) / PxPerPt;
            var advances = style.Inline != null ? [run.Width] : style.Advances(run.Text, style.Kerning);
            var from = run.X - origin;
            var before = 0.0;
            var format = (byte)((style.Bold ? PlacesItem.Bold : 0) | (style.Italic ? PlacesItem.Italic : 0) | (style.Underline != null ? PlacesItem.Underlined : 0));
            for (var i = 0; i < run.Text.Length - (run.Ellipsis ? 1 : 0); i++)
            {
                var after = before + advances[i];
                var (start, end) = run.RightToLeft ? (from + run.Width - before, from + run.Width - after) : (from + before, from + after);
                placed.Add((run.Start + i, At(start, i), At(end, i + 1), format));
                before = after;
            }
        }
        // Tabs stand only on lines without right-to-left text, whose runs are in reading order.
        if (line.Tabs.Count > 0)
        {
            placed.AddRange(line.Tabs.Select(t => (t.Index, left + t.From, left + t.To, (byte)0)));
            placed.Sort((a, b) => a.Index.CompareTo(b.Index));
        }
        var offsets = new List<int>(placed.Count + 1);
        var starts = new List<double>(placed.Count + 1);
        var ends = new List<double>(placed.Count + 1);
        var formats = new List<byte>(placed.Count + 1);
        var (last, at, lastFormat) = (-1, left + line.Origin, (byte)0);
        foreach (var (index, start, end, format) in placed)
        {
            if (index >= line.Sources.Length || line.Sources[index] < 0)
                continue;
            offsets.Add(line.Sources[index]);
            starts.Add(start);
            ends.Add(end);
            formats.Add(format);
            if (index > last)
                (last, at, lastFormat) = (index, end, format);
        }
        var marks = new List<int>(2);
        if (line.Break >= 0 && line.Break < line.Sources.Length && line.Sources[line.Break] >= 0)
            marks.Add(line.Sources[line.Break]);
        if (line.Last)
            marks.Add(line.Mark);
        foreach (var mark in marks)
        {
            offsets.Add(mark);
            starts.Add(at);
            ends.Add(at);
            formats.Add(lastFormat);
        }
        return new PlacesItem(id, baseline - line.Ascent, baseline + line.Descent, [.. offsets], [.. starts], [.. ends]) { Formats = [.. formats], SingleBottom = baseline + line.SingleDescent };
    }

    /// <summary>
    /// Character formatting of chart text from a:defRPr-like elements, highest priority first (catalog: chart.text);
    /// the last layer should carry the chart's default size.
    /// </summary>
    public TextStyle ChartStyle(IEnumerable<XElement?> layers)
    {
        var style = Style(null, [.. ChartSources(layers), ChartFont], 0, 1, null);
        return style with { Breadth = ChartPixels ? TextStyle.PixelBreadth(style.Size) : 1 };
    }

    /// <summary>Whether the letters of the chart being drawn are as wide as in LibreOffice's charts (see <see cref="TextStyle.PixelBreadth"/>).</summary>
    public bool ChartPixels { get; set; }

    /// <summary>Whether text of a chart is being laid out.</summary>
    bool charted;

    /// <summary>
    /// Lays out chart rich text (c:rich): the paragraph's own a:defRPr unless <paramref name="paragraphs"/> says that it does not
    /// count, the body's list style, then <paramref name="layers"/>.
    /// </summary>
    public LaidOutText ChartRich(XElement rich, IEnumerable<XElement?> layers, double width, bool wrap, bool paragraphs = true)
    {
        var shared = new List<Source>();
        if (rich.Element(Ns.A + "lstStyle") is { } own) shared.Add(new ListStyleSource(own));
        shared.AddRange(ChartSources(layers));
        shared.Add(ChartFont);
        var counters = new Numbering();
        // Its letters advance as those of all texts in charts do (see ChartRenderer.Style).
        var before = unrounded;
        unrounded = charted = true;
        var laid = rich.Elements(Ns.A + "p").Select(p =>
        {
            var own = p.Element(Ns.A + "pPr")?.Element(Ns.A + "defRPr");
            if (own != null && !paragraphs)
            {
                p = new XElement(p);
                p.Element(Ns.A + "pPr")!.Element(Ns.A + "defRPr")!.Remove();
                own = null;
            }
            var sources = ChartSources([own]);
            sources.AddRange(shared);
            return Paragraph(p, sources, 1, 0, counters);
        }).ToList();
        (unrounded, charted) = (before, false);
        return TextLayout.Layout(laid, Math.Max(0, width), wrap);
    }

    /// <summary>
    /// Chart text that no layer names a font for is set in the theme's body font, not in Arial as slide text is (see
    /// UnnamedLatin; measured: POI's aascu decks, whose chart text names none, in Calibri).
    /// </summary>
    static readonly Source ChartFont = new ListStyleSource(new XElement(Ns.A + "lstStyle", new XElement(Ns.A + "lvl1pPr",
        new XElement(Ns.A + "defRPr", new XElement(Ns.A + "latin", new XAttribute("typeface", "+mn-lt"))))));

    static List<Source> ChartSources(IEnumerable<XElement?> layers) =>
        layers.Where(l => l != null)
            .Select(l => (Source)new ListStyleSource(new XElement(Ns.A + "lstStyle",
                new XElement(Ns.A + "lvl1pPr", new XElement(Ns.A + "defRPr", l!.Attributes(), l.Elements())))))
            .ToList();

    /// <summary>A single-style label with its baseline origin at (x, baseline) in points.</summary>
    public string Label(string value, TextStyle style, double x, double baseline) =>
        string.IsNullOrWhiteSpace(value) ? "" : HtmlScene.Markup(WithLetterEffects(Text(new PlacedRun(value, style, x, 0), x, baseline), [style]));

    /// <summary>The runs of a laid-out line with the line's left edge at <paramref name="left"/> and its baseline at <paramref name="baseline"/>.</summary>
    public string EmitLine(LaidOutLine line, double left, double baseline)
    {
        var items = new List<SceneItem>();
        var shared = OpenDocument ? null : Shared(line, left, baseline);
        foreach (var run in line.Runs)
        {
            sharedUnderline = shared != null && shared.TryGetValue(run, out var common) ? common : null;
            if (!string.IsNullOrWhiteSpace(run.Text))
                items.AddRange(Text(run, left + run.X, baseline - run.Style.BaselineShift * run.Style.Size));
            else if (BetweenWords(line, run))
                items.AddRange(SpaceDecorations(run, left + run.X, baseline - run.Style.BaselineShift * run.Style.Size));
        }
        sharedUnderline = null;
        return HtmlScene.Markup(WithLetterEffects(items, [.. line.Runs.Select(r => r.Style)]));
    }

    /// <summary>
    /// A line of a chart's text over the shadow and glow of its letters, sized with its largest font as those of a slide's
    /// text (measured in print on titles of charts: xlsx/print/c-effects).
    /// </summary>
    List<SceneItem> WithLetterEffects(List<SceneItem> items, IReadOnlyList<TextStyle> styles)
    {
        if (items.Count == 0 || styles.FirstOrDefault(s => s.Effects is { HasElements: true })?.Effects is not { } effects)
            return items;
        var defs = new StringBuilder();
        return SvgEffects.FilterOf(effects, Colors, 0, 0, defs, boundingBox: true, text: SvgEffects.TextScale.Of(styles.Max(s => s.Size)), parts: SvgEffects.Parts.Outer) is { } outer
            ? [new DefsItem(defs.ToString()), new FilterCopyItem($"t{outer.Id}", outer.Id, outer.Model, items)] : items;
    }

    /// <summary>Whether a run of spaces stands before more of the line's text (not at its end).</summary>
    static bool BetweenWords(LaidOutLine line, PlacedRun run)
    {
        var index = line.Runs.IndexOf(run);
        for (var i = index + 1; i < line.Runs.Count; i++)
        {
            if (!string.IsNullOrWhiteSpace(line.Runs[i].Text) || line.Runs[i].Picture != null)
                return true;
        }
        return false;
    }

    /// <summary>
    /// The underlines runs of a line share, its text area's left at <paramref name="left"/> and its baseline at
    /// <paramref name="baseline"/> (catalog: text.underline): underlined runs side by side on one baseline draw one line,
    /// each in the style and color it asks for, at the mean of their own underlines' positions and thicknesses (each in
    /// whole pixels, see Underline) weighted by their widths and rounded, its dashes running on from the first run's
    /// start; raised runs (superscripts) underline on the line's baseline as the runs beside them do, without counting,
    /// lowered ones (subscripts) on their own (measured with local/ulmix-c and -d: 72 pt beside 12 pt text, long or
    /// short, either first, three sizes and two fonts in a line, single beside double, two colors, dotted lines, raised
    /// and lowered runs, in Arial, Calibri and Aptos; strikethroughs stay each run's own). Null where no runs share one.
    /// </summary>
    static Dictionary<PlacedRun, Underlining>? Shared(LaidOutLine line, double left, double baseline)
    {
        Dictionary<PlacedRun, Underlining>? shared = null;
        var stretch = new List<(PlacedRun Run, bool Raised, (double, double) Level, (double Position, double Thickness, double Exact) Own)>();
        void Close()
        {
            if (stretch.Count > 1 || stretch.Count == 1 && stretch[0].Raised)
            {
                // Raised runs count only where all are.
                var counted = stretch.Any(r => !r.Raised) ? stretch.Where(r => !r.Raised).ToList() : stretch;
                var weight = counted.Sum(r => r.Run.Width);
                var common = counted[0].Own;
                if (weight > 0 && counted.Any(r => r.Own != common))
                    common = (Math.Round(counted.Sum(r => r.Run.Width * r.Own.Position) / weight),
                        Math.Round(counted.Sum(r => r.Run.Width * r.Own.Thickness) / weight), counted.Sum(r => r.Run.Width * r.Own.Exact) / weight);
                shared ??= [];
                foreach (var (run, raised, _, _) in stretch)
                    shared[run] = new Underlining(common.Position, common.Thickness, common.Exact, left + stretch[0].Run.X, raised ? baseline : null);
            }
            stretch.Clear();
        }
        foreach (var run in line.Runs)
        {
            var style = run.Style;
            var drawn = style.Underline != null && run.Picture == null && style.Inline == null
                        && (!string.IsNullOrWhiteSpace(run.Text) || BetweenWords(line, run));
            // Raised runs share the line's baseline, lowered and lifted ones keep their own.
            var raised = style.BaselineShift > 0 && run.Lift == 0;
            var level = raised ? (0.0, 0.0) : (style.BaselineShift, run.Lift);
            if (stretch.Count > 0 && !(drawn && stretch[^1] is var (last, _, lastLevel, _) && lastLevel == level && Math.Abs(last.X + last.Width - run.X) < 1e-3))
                Close();
            if (drawn)
                stretch.Add((run, raised, level, Underline(style, style.Font.Data)));
        }
        Close();
        return shared;
    }

    /// <summary>
    /// A run's own underline in whole pixels (see Decorations): how far below its baseline's row it starts and how thick
    /// it is, from the post table's metrics at the font's size in whole pixels, and the thickness before rounding.
    /// </summary>
    static (double Position, double Thickness, double Exact) Underline(TextStyle style, FontData data)
    {
        var size = Math.Round(style.Size * PxPerPt);
        var exact = data.UnderlineThickness * size;
        return (Math.Round(data.UnderlinePosition * size), Math.Max(1, Math.Round(exact)), exact);
    }

    /// <summary>
    /// The underline and strikethrough of spaces between words, which PowerPoint draws through (measured: "Math Problem
    /// Solving" underlined in one piece); spaces ending a line stay bare.
    /// </summary>
    List<SceneItem> SpaceDecorations(PlacedRun run, double x, double y)
    {
        var style = run.Style;
        if (style.Underline == null && style.Strike == null)
            return [];
        var decorations = Decorations(run, style, style.Font.Data, x, y);
        var fill = $" fill=\"{style.Color.ToHex()}\"" + (style.Color.A < 0.999 ? $" fill-opacity=\"{Units.Css4(style.Color.A)}\"" : "");
        return decorations.Count > 0 ? [new SvgGroupItem(fill, decorations)] : [];
    }

    /// <summary>
    /// The steps PowerPoint shrinks text by to fit its shape (normAutofit), in its order (measured with PowerPoint 365's
    /// object model: 8 lines of 24 pt in boxes 200 pt to 24 pt high, each taking the first step whose
    /// text's height is within the box less its insets, the last whatever its height): line spacing 10 % less, the text at
    /// 92.5 % with it, line spacing 20 % less, then the text 7.5 % smaller a step down to 25 %.
    /// </summary>
    static readonly (double Scale, double Reduction)[] FitSteps =
    [
        (1, 0), (1, 0.1), (0.925, 0.1), (0.925, 0.2), (0.85, 0.2), (0.775, 0.2), (0.7, 0.2), (0.625, 0.2), (0.55, 0.2), (0.475, 0.2), (0.4, 0.2),
        (0.325, 0.2), (0.25, 0.2),
    ];

    /// <summary>
    /// The steps LibreOffice takes, one of them another than PowerPoint's. Its lines are closer by that share of their own spacing, not of
    /// single spacing, exact heights too, and so are the paragraphs (measured with 26.8: 1 to 8 lines of 18 to 40 pt at 90, 100 and
    /// 120 % in boxes of 250 heights, outlines of three levels in nine).
    /// </summary>
    static readonly (double Scale, double Reduction)[] FineSteps =
    [
        (1, 0), (1, 0.1), (0.925, 0.1), (0.85, 0.1), (0.85, 0.2), (0.775, 0.2), (0.7, 0.2), (0.625, 0.2), (0.55, 0.2), (0.475, 0.2), (0.4, 0.2),
        (0.325, 0.2), (0.25, 0.2),
    ];

    /// <summary>
    /// The first of FitSteps at which the text's height as PowerPoint measures it (LaidOutText.Bound; of text in
    /// <paramref name="columns"/> its tallest column's height, see Columns) is within a height (points), else the last.
    /// </summary>
    (double Scale, double Reduction) Fit(XElement txBody, List<Source> sources, double width, bool wrap, bool spaceFirstLast, double height,
        (int Count, double Gap, bool RightToLeft)? columns = null)
    {
        // LibreOffice counts in whole hundredths of a millimeter and lets a text be one of them too high (measured: 35 texts at eleven steps
        // in boxes from three too low to three too high).
        var most = Finely ? LineSpacing.Hundredths(height) + 72 / 2540.0 + 1e-6 : height + 0.01;
        bool Fits((double Scale, double Reduction) step)
        {
            var layout = Layout(txBody, sources, width, wrap, step.Scale, step.Reduction, spaceFirstLast);
            return (columns is var (count, gap, rightToLeft) ? Columns(layout, count, width, gap, rightToLeft, height).Height : Finely ? layout.Filled : layout.Bound) <= most;
        }
        foreach (var step in Finely ? FineSteps : FitSteps)
        {
            if (Fits(step))
                return step;
        }
        return FitSteps[^1];
    }

    LaidOutText Layout(XElement txBody, List<Source> sources, double width, bool wrap, double fontScale, double spacingReduction,
        bool spaceFirstLast = false, bool trailingSpaces = false)
    {
        var counters = new Numbering();
        even = OpenDocument && txBody.Element(Ns.A + "bodyPr")?.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext").Any(e => e.Str("uri") == EvenLines) == true;
        var content = txBody.Elements(Ns.A + "p")
            .Select((p, i) => Paragraph(p, sources, fontScale, spacingReduction, counters, i == 0, wrap ? width : double.PositiveInfinity))
            .ToList();
        return TextLayout.Layout(content, width, wrap, spaceFirstLast, trailingSpaces);
    }

    static string Px(double points) => Units.Css(points * PxPerPt);

    /// <summary>
    /// Text smaller than this (pixels per em) PowerPoint draws hinted, with crisp horizontal edges on whole-pixel
    /// baselines (measured with the text-snap deck: hinted up to 22 pt, smooth from 23 pt); the browser's own
    /// hinted text comes closest to that.
    /// </summary>
    const double HintedBelow = 30;

    /// <summary>Offsets (pixels) that align Chromium's anti-aliasing samples with PowerPoint's (see Text).</summary>
    const double SampleShiftX = 1.0 / 16, SampleShiftY = 1.0 / 8;

    /// <summary>
    /// A length down in points rounded to whole pixels (half up, and already from 0.4978 on), as PowerPoint places baselines below the block's top and the edges of marks
    /// from them (measured in twelve fonts at 24 sizes, in the first line and the second: 0.4974 goes down, 0.4979 up).
    /// </summary>
    double Snap(double points) => Device.OnY(points * PxPerPt, v => Math.Floor(v + 0.5022)) / PxPerPt;

    static double HalfUp(double v) => Math.Floor(v + 0.5);

    /// <summary>A height in the frame (points) where it is drawn, rounded on the slide's rows where it stands on them (Grid).</summary>
    double Placed(double y, Func<double, double>? round)
    {
        if (Grid is not { } place || round == null && Lowered == 1)
            return y;
        var at = place.Y + y * PxPerPt;
        return ((round != null ? Device.OnY(at, round) : at) * (place.OnSide ? 1 : Lowered) - place.Y) / PxPerPt;
    }

    /// <summary>
    /// The slide's row a baseline of small text (see HintedBelow) stands on: its exact place rounded half up, once to sixteenths of a pixel and then to
    /// whole ones. That of large text stands where it falls. Measured in PowerPoint's pictures at the top, in the middle and at the bottom of 1,000 boxes and 180
    /// table cells, at fractions of a pixel and as many tenths high, in Arial, Calibri and Times New Roman at 12 to 44 pt, also with text of two sizes in a
    /// line, each by its own size, and of 320 boxes turned by 90°, 180° and 270°; small text goes up from 0.46875 in all.
    /// </summary>
    static double Row(double v) => Math.Floor(Math.Floor(v * 16 + 0.5 + 1e-6) / 16 + 0.5);

    /// <summary>
    /// As HalfUp, a hair below the half up too: where a run starts and its letters (measured: a box at 385 762 EMU, 40.49995 pixels; letters that kerning puts 0.0003 pixels short of it).
    /// </summary>
    static double LetterUp(double v) => Math.Floor(v + 0.501);

    /// <summary>How high an equation reaches above its baseline (pixels) from which on PowerPoint draws its small signs at their exact places, too.</summary>
    const double TallEquation = 50;

    /// <summary>
    /// The pixels an equation at a place is drawn on, where it stands on the slide (Grid). PowerPoint puts each small sign (see HintedBelow) on whole pixels by itself,
    /// its exact place rounded as that of text; large ones and those that stretch stand exactly, and so do all where the line is taller than TallEquation above its
    /// baseline. Signs side by side without room between them stand whole pixels from the first of them, as the letters of a run of text, large ones too.
    /// Lines have whole pixels: the line's start and its baseline are rounded, what a line stands beside and under them and how long and thick it is for
    /// themselves; a radical's bar is as thick, but stands where its sign puts it. Measured with fractions, scripts, sums, integrals, matrices, brackets, bars and boxes,
    /// eight kinds of them at nine sizes of 12 to 44 pt, each at four fractions of a pixel, and 50 more: all lines on their pixels and all but 43 of 3,524 signs;
    /// the height with nine kinds at 16 sizes.
    /// </summary>
    Equations.MathPixels? PixelsOf(Equations.Equation equation, double x, double y)
    {
        if (Grid is not { } place)
            return null;
        double Column(double v) => (Device.OnX(place.X + v * PxPerPt, LetterUp) - place.X) / PxPerPt;
        double Across(double v) => Device.OnX(v * PxPerPt, LetterUp) / PxPerPt;
        double Down(double v) => Device.OnY(v * PxPerPt, LetterUp) / PxPerPt;
        // A line is at least one pixel long and thick.
        double Length(double v) => Math.Max(Across(v), 1 / Device.X / PxPerPt);
        double Thickness(double v) => Math.Max(Down(v), 1 / Device.Y / PxPerPt);
        var whole = equation.Ascent * PxPerPt <= TallEquation;
        return new Equations.MathPixels(
            (sign, left, baseline) => sign.Stretched ? (left, Placed(baseline, null))
                : whole && sign.Size * PxPerPt < HintedBelow ? (Column(left - sign.Into) + Across(sign.Into), Placed(baseline, Row))
                : (left - sign.Into + Across(sign.Into), Placed(baseline, null)),
            (stretched, left, top, width, height) => stretched ? (left, Placed(top, null), width, Thickness(height))
                : (Column(x) + Across(left - x), Placed(y, HalfUp) + Down(top - y), Length(width), Thickness(height)));
    }

    /// <summary>
    /// How far (points) the text of a line from <paramref name="run"/> on (by default its first) moves so that it starts on the
    /// slide's whole pixels, where it stands on the slide (Grid), reads left to right and is hinted (see HintedBelow); else not
    /// at all: its exact place on the slide to the pixel, half up. Measured
    /// with local/tsnap-probe: Aptos 12 and 18 pt, Arial 12 and Times New Roman 18 pt in boxes at 0, 1/4, 1/2 and 3/4 of a pixel
    /// start on the pixel their start rounds to, lines aligned left, centered, right and justified alike, an inset of 9.6 px counted in; Aptos 24 pt (32 px an em) where it falls;
    /// generated/lists, whose columns start at x.27, x.6 and x.93, and text-snap; later runs with a text cut in two at each of 31
    /// places, in Arial, Calibri, Times New Roman and Courier New at 12 to 20 pt. Lines holding an equation stay where they are:
    /// the math engine sets them (generated/math and the local math decks lost up to 5 points moved).
    /// </summary>
    double HintedShift(LaidOutLine line, double left, PlacedRun? run = null)
    {
        if (Grid is not { } onSlide || line.Runs.Count == 0 || line.Runs.Any(r => r.Style.Inline != null))
            return 0;
        run ??= line.Runs.MinBy(r => r.X)!;
        if (run.RightToLeft || run.Upright || run.Style.Size * PxPerPt >= HintedBelow)
            return 0;
        return (Device.OnX(onSlide.X + (left + run.X) * PxPerPt, LetterUp) - onSlide.X) / PxPerPt - left - run.X;
    }

    /// <summary>
    /// A letter of a run from which on its letters are counted in whole pixels, in points from where its format run starts and in pixels from where
    /// that is drawn.
    /// </summary>
    readonly record struct Count(int At, double From, double Drawn);

    /// <summary>The count a letter of a run belongs to: by default that of its format run.</summary>
    static Count Counting(Count[]? counts, int index) => counts?.LastOrDefault(c => c.At <= index) ?? default;

    /// <summary>The pixel, from where the format run is drawn, of a letter so many points behind its start.</summary>
    static double Counted(PixelGrid device, double from, Count count) => count.Drawn + device.OnX((from - count.From) * PxPerPt, LetterUp);

    /// <summary>
    /// For each run of a line where its format run starts, where the text area's left is drawn for it (see HintedShift) and from which of its
    /// letters on the counting of whole pixels begins anew. PowerPoint does that, at the exact place of the letter on the slide to the pixel as at the start of a
    /// run, behind the blanks a run begins with, behind a hyphen or dash and the blanks that follow it, and before and behind a dash, a backslash, a no-break
    /// space and spaces an en and an em wide, before a hyphen only where a blank or nothing follows it (measured with each sign of U+0020 to U+00FF and 60
    /// others between the letters of ten fonts and sizes, and with hyphens and dashes behind twelve words in four fonts); in justified paragraphs each word
    /// begins it, in their last lines too (measured with 16 of them in four fonts at 11 to 18 pt).
    /// </summary>
    List<(double Origin, double Left, Count[]? Counts)> Starts(LaidOutLine line, double left)
    {
        var starts = new List<(double Origin, double Left, Count[]? Counts)>(line.Runs.Count);
        var anew = !OpenDocument && !Between && line.Runs.All(r => r.Style.Inline == null) ? Grid : null;
        var words = line.Align is "just" or "justLow" or "dist" or "thaiDist";
        TextStyle? style = null;
        double origin = 0, end = double.NaN, drawn = left;
        var (last, open, blank, ends) = (default(Count), true, true, false);
        foreach (var run in line.Runs)
        {
            if (!ReferenceEquals(run.Style, style) || Math.Abs(run.X - end) > 1e-6)
            {
                (style, origin, drawn) = (run.Style, run.X, left + HintedShift(line, left, run));
                (last, open, blank, ends) = (default, true, true, false);
            }
            end = run.X + run.Width;
            List<Count>? counts = last == default ? null : [last with { At = 0 }];
            if (anew is { } slide && !run.RightToLeft && !run.Upright && run.Picture == null)
            {
                double[]? advances = null;
                for (var i = 0; i < run.Text.Length; i++)
                {
                    var c = run.Text[i];
                    var alone = words && c == ' ' || c is '\\' or '\u00A0' or '\u2002' or '\u2003' or '\u2013' or '\u2014'
                                || c == '-' && (run.Start < 0 || run.Start + i + 1 >= line.ParagraphText.Length || line.ParagraphText[run.Start + i + 1] is ' ' or '\n' or '\t');
                    if (!open && (ends || alone || blank && c != ' '))
                    {
                        advances ??= run.Style.Advances(run.Text, run.Style.Kerning);
                        var from = run.X - origin + advances[..i].Sum();
                        var place = from * PxPerPt;
                        if (run.Style.Size * PxPerPt < HintedBelow)
                            place = Device.OnX(slide.X + (left + origin + from) * PxPerPt, LetterUp) - slide.X - (drawn + origin) * PxPerPt;
                        last = new Count(i, from, place);
                        (counts ??= []).Add(last);
                        blank = true;
                    }
                    (open, blank, ends) = (false, blank && c == ' ', alone || c == '-');
                }
            }
            starts.Add((origin, drawn, counts?.ToArray()));
        }
        return starts;
    }

    /// <summary>The size of a style's letters in pixels; whole ones in PowerPoint's own picture (see PixelGrid.Picture).</summary>
    double Em(TextStyle style) =>
        slide.Presentation.Pixels.Picture && !slide.Presentation.Word ? Device.OnY(style.Size * PxPerPt, HalfUp) : style.Size * PxPerPt;

    /// <summary>
    /// The scene items of a run with its first glyph at (x, y) in points. PowerPoint draws a format run with the glyph origins
    /// rounded to whole pixels from the run's start (<paramref name="origin"/>, exact), using advances in master
    /// units (measured with the text-snap deck); a run continuing a format run passes the format run's start.
    /// Glyphs are drawn as outlines, unhinted and at their exact position like PowerPoint draws them, with the
    /// text itself transparent on top for selection, search and accessibility; color fonts, synthesized styles
    /// and glyphs missing from the font are left to the browser.
    /// </summary>
    /// <param name="from">Where the run starts from the format run's start (points), as the format run accumulates it;
    /// by default x - origin.</param>
    /// <param name="effectSize">The largest font size of the line, which sizes its effects (by default the run's).</param>
    /// <param name="counts">Where in it the counting of pixels begins anew (see Starts).</param>
    /// <param name="level">Its baseline's exact height, which the lines under and through it round for themselves; by default y.</param>
    List<SceneItem> Text(PlacedRun run, double x, double y, (string Id, EffectModel Model)? filter = null, double? origin = null,
        (double X, double Y, double W, double H)? lineBox = null, StringBuilder? defs = null, double? from = null, double? effectSize = null, Count[]? counts = null,
        double? level = null)
    {
        var style = run.Style;
        var data = style.Font.Data;
        var text = run.Style.AllCaps ? run.Text.ToUpperInvariant() : run.Text;
        var glyphs = data.Glyphs(text, style.Kerning, run.RightToLeft);
        var start = origin ?? x;
        var startPx = start * PxPerPt;

        // Glyph positions in whole pixels from the format run's start; characters take their cluster's position.
        var glyphX = new double[glyphs.Length];
        var clusterX = new double?[text.Length];
        var spacing = style.Apart(style.LetterSpacing);
        var position = from ?? x - start;
        for (var i = 0; i < glyphs.Length; i++)
        {
            var glyph = glyphs[i];
            glyphX[i] = Between ? position * PxPerPt : Counted(Device, position, Counting(counts, glyph.Cluster));
            var firstOfCluster = glyph.Cluster < text.Length && clusterX[glyph.Cluster] == null;
            if (firstOfCluster)
                clusterX[glyph.Cluster] = glyphX[i];
            position += (style.Rounded(glyph.Advance * style.Size) + style.Apart(glyph.Kerning * style.Size)) * style.Breadth + (firstOfCluster ? spacing : 0);
        }
        var xs = new StringBuilder();
        var places = new double[text.Length];
        double current = 0;
        for (var i = 0; i < text.Length; i++)
        {
            current = clusterX[i] ?? current;
            places[i] = startPx + current;
            if (char.IsLowSurrogate(text[i]))
                continue;
            if (xs.Length > 0) xs.Append(' ');
            xs.Append(Units.Css(startPx + current));
        }

        var painted = style.Paint is not null and not NoFill || style.Line != null;
        // 3D text (Outlines collected) needs the glyphs' outlines at every size; Excel's pages have letters in all sizes.
        var outlined = (style.Size * PxPerPt >= HintedBelow && !OnPaper || painted || Outlines != null) && !data.IsColor
                       && glyphs.All(g => g.Id != 0 || g.Cluster < text.Length && char.IsWhiteSpace(text[g.Cluster]));
        var family = data.Family;
        var fill = $" fill=\"{style.Color.ToHex()}\"" + (style.Color.A < 0.999 ? $" fill-opacity=\"{Units.Css4(style.Color.A)}\"" : "");
        var items = new List<SceneItem>();
        if (outlined)
        {
            var scale = Em(style) / data.UnitsPerEm;
            var units = new List<RunGlyph>();
            // A bold or an italic face the font does not have is imitated in the outlines, as PowerPoint does it.
            var (bold, italic) = (style.Font.SyntheticBold, style.Font.SyntheticItalic);
            var box = lineBox ?? (x, y - style.Size, run.Width, style.Size * 1.2);
            var (bx, by, bw, bh) = (box.X * PxPerPt, box.Y * PxPerPt, Math.Max(1, box.W * PxPerPt), Math.Max(1, box.H * PxPerPt));
            var edges = Outlines != null && style.Paint is { } along and not (SolidFill or NoFill) ? Paint.Edges(along, bw, bh, 0, (bx, by), (bx, by)) : null;
            var compoundLine = style.Line is { Compound: not "sng" } ? style.Line : null;
            var compoundGlyphs = compoundLine != null ? new List<List<List<(double X, double Y)>>>() : null;
            for (var i = 0; i < glyphs.Length; i++)
            {
                if (slide.Presentation.Glyphs.Id(data, glyphs[i].Id, bold, italic) is not { } id)
                    continue;
                if (Outlines != null || compoundGlyphs != null)
                {
                    var contours = TextWarp.Contours(data.Outline(glyphs[i].Id, bold, italic), startPx + glyphX[i] + glyphs[i].OffsetX * style.Size * PxPerPt,
                        y * PxPerPt - glyphs[i].OffsetY * style.Size * PxPerPt, scale, fromTop: compoundGlyphs != null, subdivideLines: false);
                    Outlines?.Add((contours, (style.Paint is { } glyphPaint ? Fill.MainColor(glyphPaint) : null) ?? style.Color,
                        style.Paint is not (null or SolidFill or NoFill), edges));
                    if (compoundGlyphs != null && contours.Count > 0)
                        compoundGlyphs.Add(contours);
                }
                var gx = glyphX[i] / scale + glyphs[i].OffsetX * data.UnitsPerEm;
                var gy = -glyphs[i].OffsetY * data.UnitsPerEm;
                if (style.NormalizeHeight && data.GlyphBounds(glyphs[i].Id) is var (bottom, top) && top > bottom)
                {
                    // Equalized character height (a:rPr normalizeH): the glyph's ink from the baseline to the font's
                    // ascent (measured: every letter of 32 pt Calibri 40 px tall, descenders lifted onto the baseline).
                    var k = data.WinAscent * data.UnitsPerEm / (top - bottom);
                    units.Add(new RunGlyph(id, glyphs[i].Id, gx, gy + bottom * k, k) { Cluster = glyphs[i].Cluster });
                    continue;
                }
                units.Add(new RunGlyph(id, glyphs[i].Id, gx, gy) { Cluster = glyphs[i].Cluster });
            }
            var decorations = Decorations(run, style, data, x, level ?? y);
            var grouped = filter != null || decorations.Count > 0;
            // PowerPoint samples coverage at the top-left of 8 × 4 sub-pixels, Chromium at the centers of 4 rows:
            // shifting the glyphs by half a sub-pixel makes both see the same edges.
            var (tx, ty) = (startPx + SampleShiftX, y * PxPerPt + SampleShiftY);
            var local = defs ?? new StringBuilder();
            var stroke = compoundLine == null && style.Line is { } outline ? StrokeInFontUnits(Paint.Stroke(outline, 0, 0, local), scale) : "";
            var glyphRun = new GlyphRunItem(data, tx, ty, scale, units, style.Color) { Text = text, Outline = compoundLine == null ? style.Line : null, StrokeAttributes = stroke, Bold = bold, Italic = italic };
            if (style.Paint is { } textPaint and not NoFill and not SolidFill)
            {
                // The paint fills the line box, clipped to the glyphs: gradients, patterns and pictures keep their
                // geometry in pixels while the glyphs are placed in font units.
                // A mask rather than a clip path: Chromium unites the children of a clip path with path operations
                // that fill some counters (the eye of Aptos Bold's e), a mask is rendered as an image.
                var maskId = $"tm{slide.Number}-{++nextClip}";
                var maskTransform = $"translate({Units.Css4(tx - bx)} {Units.Css4(ty - by)}) scale({Units.Scale(scale)})";
                var (rx, ry, rw, rh) = (Units.Css(-bw), Units.Css(-bh), Units.Css(3 * bw), Units.Css(3 * bh));
                local.Append($"<mask id=\"{maskId}\" maskUnits=\"userSpaceOnUse\" x=\"{rx}\" y=\"{ry}\" width=\"{rw}\" height=\"{rh}\"><g transform=\"{maskTransform}\" fill=\"#fff\">{HtmlScene.Uses(units)}</g></mask>");
                glyphRun = glyphRun with { Paint = textPaint, PaintBox = (bx, by, bw, bh), PaintAttributes = Paint.Fill(textPaint, bw, bh, local, 0, (bx, by)), Mask = maskId };
            }
            else if (!grouped)
                glyphRun = glyphRun with { FillAttributes = fill };
            items.Add(glyphRun);
            if (compoundLine != null && compoundGlyphs is { Count: > 0 })
                items.AddRange(CompoundLines.ContourStrokes(compoundGlyphs, compoundLine, p => Paint.Stroke(p, bw, bh, local, (bx, by), offset: (bx, by))));
            if (grouped)
            {
                items.AddRange(decorations);
                items = [new SvgGroupItem(fill + (filter is { } runFilter ? $" filter=\"url(#{runFilter.Id})\"" : ""), items) { Effects = filter?.Model }];
            }
            if (Reflect(items, local) is { } mirrored)
                items = [mirrored];
            if (defs == null && local.Length > 0)
                items.Insert(0, new DefsItem(local.ToString()));
        }
        else
        {
            slide.Presentation.UsedFonts.Add(family);
        }

        // Right-to-left text goes to the browser whole, from its right end, so that it is shaped and reads in order.
        var placement = run.RightToLeft
            ? $" x=\"{Units.Css(x * PxPerPt + run.Width * PxPerPt)}\" direction=\"rtl\" unicode-bidi=\"bidi-override\""
            : $" x=\"{xs}\"";
        // Small text's underline and strikethrough are drawn as for text of outlines, as PowerPoint draws them (see
        // Decorations): on whole pixels, through the spaces of the run, the text's effects on them too (measured: 20 pt
        // Aptos Display underlined in a 44 pt line, one pixel two rows below the baseline, unbroken; the browser's own
        // underline was two pixels a row lower and broke at the space).
        var lines = outlined ? [] : Decorations(run, style, data, x, level ?? y);
        // Small bold letters of a font without a bold face are its regular ones a pixel wider (see SvgTextItem.Thickened), where they lie on the slide's pixels.
        var thickened = !outlined && Grid != null && !slide.Presentation.Word && style.Font.SyntheticBold;
        // The effects of the text with its lines, and of letters leaned by us (see SvgTextItem.Leaned), whose own effects would
        // lean with them, or of those drawn twice, belong to a group around them.
        var apart = lines.Count > 0 || style.Font.SyntheticItalic || thickened;
        var attributes = new StringBuilder();
        if (!outlined)
        {
            attributes.Append(fill);
            var variations = HtmlScene.Variations(data);
            if (!style.Kerning || variations.Length > 0)
                attributes.Append($" style=\"{(style.Kerning ? variations[1..] : "font-kerning:none" + variations)}\"");
            if (filter is { } textFilter && !apart) attributes.Append($" filter=\"url(#{textFilter.Id})\"");
        }
        var textItem = new SvgTextItem(text, places, y * PxPerPt, data, Em(style), style.Color)
        {
            Hidden = outlined,
            // Simulated bold of a PostScript font only widens the text; its glyphs stay regular (measured).
            Bold = style.Bold && !style.Font.WidenedBold,
            Italic = style.Italic,
            Leaned = style.Font.SyntheticItalic,
            Thickened = thickened,
            RightToLeft = run.RightToLeft,
            Width = run.Width * PxPerPt,
            Kerning = style.Kerning,
            Effects = !outlined && !apart ? filter?.Model : null,
            Placement = placement,
            Attributes = attributes.ToString(),
        };
        if (outlined)
            items.Add(textItem);
        else
        {
            List<SceneItem> drawn = [textItem];
            if (lines.Count > 0)
                drawn.Add(new SvgGroupItem(fill, lines));
            if (apart && filter is { } groupFilter)
                drawn = [new SvgGroupItem($" filter=\"url(#{groupFilter.Id})\"", drawn) { Effects = groupFilter.Model }];
            var local = defs ?? new StringBuilder();
            if (Reflect(drawn, local) is { } reflected)
            {
                if (defs == null && local.Length > 0)
                    items.Add(new DefsItem(local.ToString()));
                items.Add(reflected);
            }
            else
                items.AddRange(drawn);
        }
        // A mouse-over action on the text (a:hlinkMouseOver, catalog: interactivity.hyperlinks) runs when the pointer
        // enters it during the show, like a shape's.
        if (style.HoverLink is { } hover)
        {
            var hoverAttributes = (hover.Action != null ? $" data-hover-action=\"{WebUtility.HtmlEncode(hover.Action)}\"" : "")
                                  + (hover.Href != null ? $" data-hover-href=\"{WebUtility.HtmlEncode(hover.Href)}\"" : "");
            items = [new SvgGroupItem(hoverAttributes, items)];
        }
        return style.Link is { } link
            ? [new WrappedItem(Links.Open(link), items, "</a>"),
                new LinkAreaItem(link, x * PxPerPt, (y - style.Size * data.Ascent) * PxPerPt, run.Width * PxPerPt, style.Size * (data.Ascent + data.Descent) * PxPerPt) { Says = text }]
            : items;

        // Text reflects line by line about its baseline: the box mirrored about its bottom reaches from the font's
        // ascent down to half the reflection's distance below the baseline, sized with the line's largest font, and
        // the fade runs over the mirrored box (measured: below 80 pt text the gap is 5.5 times the distance and the
        // fade starts halfway into it; see SvgEffects.TextScale).
        ReflectionItem? Reflect(List<SceneItem> content, StringBuilder into)
        {
            if (style.Effects?.Element(Ns.A + "reflection") is not { } reflection)
                return null;
            var scale = SvgEffects.TextScale.Of(effectSize ?? style.Size);
            var below = Units.ToPx(reflection.Long("dist") ?? 0) * scale.ReflectionDistance / 2;
            var bottom = y * PxPerPt + below;
            var height = style.Size * PxPerPt * data.Ascent + below;
            return SvgEffects.ReflectionOf(style.Effects, (x * PxPerPt, bottom - height, run.Width * PxPerPt, height), into,
                distanceScale: 0, blurScale: scale.ReflectionBlur, letters: true) is { } model ? new ReflectionItem(model, content) : null;
        }
    }

    /// <summary>
    /// A run split into its characters for builds letter by letter: every non-blank character a run of its own, with
    /// its offset in the run and where it starts from the format run's start, accumulated as <see cref="Text"/> does
    /// from <paramref name="from"/> (the same pixel rounding); null where characters and glyphs do not map one to one
    /// (ligatures, marks), which keeps the run whole.
    /// </summary>
    static List<(PlacedRun Piece, int At, double From, Count[]? Counts)>? Characters(PlacedRun run, double from, Count[]? counts)
    {
        var style = run.Style;
        var text = style.AllCaps ? run.Text.ToUpperInvariant() : run.Text;
        var glyphs = style.Font.Data.Glyphs(text, style.Kerning, false);
        var spacing = style.Apart(style.LetterSpacing);
        var starts = new double?[text.Length + 1];
        var position = from;
        foreach (var glyph in glyphs)
        {
            var first = glyph.Cluster < text.Length && starts[glyph.Cluster] == null;
            if (first)
                starts[glyph.Cluster] = position;
            position += (style.Rounded(glyph.Advance * style.Size) + style.Apart(glyph.Kerning * style.Size)) * style.Breadth + (first ? spacing : 0);
        }
        starts[text.Length] = position;
        var result = new List<(PlacedRun, int, double, Count[]?)>();
        for (var k = 0; k < text.Length;)
        {
            var length = char.IsHighSurrogate(text[k]) && k + 1 < text.Length ? 2 : 1;
            if (starts[k] is not { } at || starts[k + length] is not { } end)
                return null;
            var character = text.Substring(k, length);
            if (!string.IsNullOrWhiteSpace(character))
                result.Add((new PlacedRun(character, style, run.X + at - from, end - at) { Lift = run.Lift, Start = run.Start + k }, k, at, counts == null ? null : [Counting(counts, k) with { At = 0 }]));
            k += length;
        }
        return result;
    }

    /// <summary>Stroke attributes in pixels converted to the font units of a glyph group (width and dashes).</summary>
    static string StrokeInFontUnits(string attributes, double scale) =>
        System.Text.RegularExpressions.Regex.Replace(attributes, "(stroke-width|stroke-dasharray)=\"([^\"]+)\"", m =>
            $"{m.Groups[1].Value}=\"{string.Join(' ', m.Groups[2].Value.Split(' ').Select(v => Units.Css1(double.Parse(v, CultureInfo.InvariantCulture) / scale)))}\"");

    /// <summary>
    /// Underline and strikethrough of a run (pixels), from the font's post and OS/2 metrics, on whole pixels as PowerPoint
    /// draws them (catalog: text.underline): the baseline rounded to its row of the slide's pixels (see Grid), the metrics
    /// taken at the font's size in whole pixels and each rounded; the underline that far below the row (or where the
    /// run shares one with the runs beside it, see Shared), the strikethrough's top that far above it, each at least a
    /// pixel thick, from the run's start to its end on the slide's pixels (measured with local/ulmix-a and -b: 144 lines
    /// of Aptos, Calibri, Arial and Times New Roman from 8 to 22 pt, their baselines at every fraction of a pixel, all on
    /// PowerPoint's rows; runs of one line meet without a seam). The underline styles repeat in units of the plain line's
    /// thickness (measured with generated/text-underline: dotted 1:1, dash 3:2, long dash 7:4, dot dash 3:2:1:2, dot dot
    /// dash 3:2:1:2:1:2); a double one is two lines of half the thickness (rounded up), from the thickness above the
    /// plain one's top to its bottom, a heavy one reaches from there to half the thickness below the top, with the same
    /// pattern (measured with local/ulmix-c: Arial and Aptos from 8 to 36 pt, one to four pixels thick); wavy ones are
    /// waves four units long. An underline line of its own (a:uLn) gives the thickness, color and dash, a:uFill the
    /// color.
    /// </summary>
    List<SceneItem> Decorations(PlacedRun run, TextStyle style, FontData data, double x, double y)
    {
        if (style.Underline == null && style.Strike == null)
            return [];
        if (OpenDocument)
            return OpenDecorations(run, style, data, x, y);
        var items = new List<SceneItem>();
        var gridX = Grid?.X ?? 0;
        var device = Device;
        double OnX(double v) => device.OnX(gridX + v * PxPerPt, Math.Round) - gridX;
        double OnY(double v) => Grid != null ? Placed(v, HalfUp) * PxPerPt : device.OnY(v * PxPerPt, HalfUp);
        var left = OnX(x);
        var width = OnX(x + run.Width - bare) - left;
        if (width <= 0)
            return [];
        var size = Math.Round(style.Size * PxPerPt);
        var baseline = OnY(y);
        var (position, unit, exact) = sharedUnderline is { } shared ? (shared.Position, shared.Thickness, shared.Exact) : Underline(style, data);
        // Where the dashes start, before the run's start where it shares its underline.
        var phase = sharedUnderline is { } from ? left - OnX(from.Start) : 0;
        // A line in a color, in HTML with the attributes of its fill (none where it takes the text's from around it).
        void Line(double top, double height, RgbColor color, string fill = "", double[]? dashes = null, double dashUnit = 1)
        {
            if (dashes == null)
            {
                items.Add(new ShapeRectItem(left, top, width, height, new SolidFill(color), null, fill));
                return;
            }
            // A dashed line: one rectangle per dash, the pattern from the start of the underline.
            var (at, i) = (-phase, 0);
            while (at < width - 1e-6)
            {
                var length = dashes[i % dashes.Length] * dashUnit;
                var (start, end) = (Math.Max(at, 0), Math.Min(at + length, width));
                if (i % 2 == 0 && end > start)
                    items.Add(new ShapeRectItem(left + start, top, end - start, height, new SolidFill(color), null, fill));
                at += Math.Max(length, 1e-3);
                i++;
            }
        }
        if (style.Underline is { } underline)
        {
            var thickness = style.UnderlineWidth is { } own ? Math.Max(1, Math.Round(own * PxPerPt)) : unit;
            // The post table's underline position is the line's top; a raised run's hangs from its line's baseline.
            var top = (sharedUnderline?.Baseline is { } line ? OnY(line) : baseline) + position;
            var half = Math.Ceiling(thickness / 2);
            var lineColor = style.UnderlineColor ?? style.Color;
            var fill = style.UnderlineColor is { } color
                ? color.A < 0.999 ? $" fill=\"{color.ToHex()}\" fill-opacity=\"{Units.Css4(color.A)}\"" : $" fill=\"{color.ToHex()}\""
                : "";
            var kind = underline.Replace("Heavy", "", StringComparison.Ordinal);
            var heavy = underline != kind || underline == "heavy";
            double[]? pattern = (style.UnderlineDash ?? kind) switch
            {
                "dotted" or "dot" or "sysDot" => [1, 1],
                "dash" or "sysDash" => [3, 2],
                "dashLong" or "lgDash" => [7, 4],
                "dotDash" or "dashDot" or "sysDashDot" or "lgDashDot" => [3, 2, 1, 2],
                "dotDotDash" or "sysDashDotDot" or "lgDashDotDot" => [3, 2, 1, 2, 1, 2],
                _ => null,
            };
            if (kind is "wavy" or "wavyDbl")
            {
                // Waves four plain thicknesses long (measured: 10 px at 26 pt Arial): a thin one swinging about three
                // quarters of the thickness, a heavy one about half with twice the stroke, a double one two flat waves.
                var (stroke, swing) = kind == "wavyDbl" ? (Math.Max(1, exact * 0.8), exact * 0.25)
                    : heavy ? (Math.Max(1, exact * 0.9), exact * 0.5) : (Math.Max(1, exact * 0.45), exact * 0.75);
                var waveColor = style.UnderlineColor is { } wc ? $" stroke=\"{wc.ToHex()}\"" : " stroke=\"currentColor\"";
                var centers = kind == "wavyDbl" ? new[] { top + exact * 0.6, top - exact * 0.6 } : heavy ? [top] : [top + exact / 2];
                foreach (var center in centers)
                {
                    var path = new StringBuilder($"M{Units.Css(left)} {Units.Css(center)}");
                    var period = 4 * exact;
                    for (var px = 0.0; px < width; px += period)
                    {
                        var (a, b) = (Math.Min(period / 2, width - px), Math.Min(period, width - px));
                        path.Append($"Q{Units.Css(left + px + a / 2)} {Units.Css(center - 2 * swing)} {Units.Css(left + px + a)} {Units.Css(center)}");
                        if (b > a)
                            path.Append($"Q{Units.Css(left + px + (a + b) / 2)} {Units.Css(center + 2 * swing)} {Units.Css(left + px + b)} {Units.Css(center)}");
                    }
                    items.Add(new ShapePathItem(path.ToString(), Fill.None, Stroked(stroke, lineColor, "solid"), $" fill=\"none\"{waveColor} stroke-width=\"{Units.Css(stroke)}\""));
                }
            }
            else if (kind == "dbl")
            {
                Line(top - thickness, half, lineColor, fill);
                Line(top + thickness - half, half, lineColor, fill);
            }
            else if (style.UnderlineWidth is { } lineWidth && !heavy)
            {
                // A line of its own (a:uLn) outlines the underline: the plain underline is filled with uFill (or the
                // text's color) and stroked with uLn, half inside and half outside its edges and at least a pixel
                // (measured with Arial 40 pt and uLn of 0.25 to 6 pt: 0.25 pt adds a pixel row of line above and
                // below a fill of three rows, 2 pt leaves one row of fill between three rows of line, 3 pt covers
                // it; LibreOffice's text-underline slide).
                string Paint(RgbColor? c) => c is { } v
                    ? v.A < 0.999 ? $" fill=\"{v.ToHex()}\" fill-opacity=\"{Units.Css4(v.A)}\"" : $" fill=\"{v.ToHex()}\""
                    : "";
                var stroke = lineWidth * PxPerPt;
                var bottom = top + unit;
                if (style.UnderlineDash is { } dash && Dashes.Preset(dash) is { } lineDash)
                {
                    // Dashed: the outline as a path from the bottom left corner, where PowerPoint starts the pattern.
                    var strokeColor = style.UnderlineLineColor is { } sc ? $" stroke=\"{sc.ToHex()}\"" : " stroke=\"currentColor\"";
                    var dashUnit = Dashes.Unit(stroke);
                    items.Add(new ShapePathItem($"M{Units.Css(left)} {Units.Css(bottom)}V{Units.Css(top)}H{Units.Css(left + width)}V{Units.Css(bottom)}Z",
                        new SolidFill(style.UnderlineFillColor ?? style.Color), Stroked(Math.Max(1, stroke), style.UnderlineLineColor ?? style.Color, dash),
                        $"{Paint(style.UnderlineFillColor)}{strokeColor} stroke-width=\"{Units.Css(Math.Max(1, stroke))}\" stroke-dasharray=\"{string.Join(' ', lineDash.Select(d => Units.Css(d * dashUnit)))}\""));
                }
                else
                {
                    var inset = stroke / 2;
                    var (outerTop, outerBottom) = (Math.Floor(top - inset + 0.5), Math.Ceiling(bottom + inset));
                    var (innerTop, innerBottom) = (Math.Ceiling(top + inset), Math.Floor(bottom - inset + 0.5));
                    Line(outerTop, outerBottom - outerTop, style.UnderlineLineColor ?? style.Color, Paint(style.UnderlineLineColor));
                    if (innerBottom > innerTop)
                        Line(innerTop, innerBottom - innerTop, style.UnderlineFillColor ?? style.Color, Paint(style.UnderlineFillColor));
                }
            }
            else if (heavy)
            {
                Line(top - thickness, thickness + half, lineColor, fill, pattern, unit);
            }
            else
            {
                Line(top, thickness, lineColor, fill, pattern, unit);
            }
        }
        if (style.Strike is { } strike)
        {
            // OS/2's strikeout position is the line's top.
            var thickness = Math.Max(1, Math.Round(data.StrikeoutThickness * size));
            var top = baseline - Math.Round(data.StrikeoutPosition * size);
            if (strike == "dblStrike")
            {
                Line(top - thickness, thickness, style.Color);
                Line(top + thickness, thickness, style.Color);
            }
            else
            {
                Line(top, thickness, style.Color);
            }
        }
        return items;

        // An outline of a width in pixels and a color, flat, with a preset dash.
        static Outline Stroked(double widthPx, RgbColor color, string dash) =>
            new(widthPx * Units.EmuPerPixel, new SolidFill(color), dash, "flat", "miter", 4, "sng");
    }

    /// <summary>
    /// The lines under and through a run in files of LibreOffice and other programs (measured; see <see cref="OpenRules"/>): each run has its own by its font and size,
    /// raised letters where they stand, at their exact places; tabs and a list's label have none.
    /// </summary>
    static List<SceneItem> OpenDecorations(PlacedRun run, TextStyle style, FontData data, double x, double y)
    {
        var items = new List<SceneItem>();
        if (run.Width <= 0 || run.Text == "\t")
            return items;
        // Lines under and through small capitals lie where those of the letters around them do.
        var size = style.SmallCapitals ? style.Size / 0.8 : style.Size;
        if (style.Underline is { } underline && !(underline == "words" && string.IsNullOrWhiteSpace(run.Text)))
        {
            var (middle, thick) = OpenRules.Under(data, underline.StartsWith("wavy", StringComparison.Ordinal));
            var fill = style.UnderlineColor is { } color ? $" fill=\"{color.ToHex()}\"" + (color.A < 0.999 ? $" fill-opacity=\"{Units.Css4(color.A)}\"" : "") : "";
            // The names of the same lines in texts.
            var kind = underline switch
            {
                "dbl" => "double", "heavy" => "thick", "dashHeavy" => "dashedHeavy", "dotDashHeavy" => "dashDotHeavy", "dotDotDashHeavy" => "dashDotDotHeavy",
                "wavy" => "wave", "wavyDbl" => "wavyDouble", _ => underline,
            };
            Rule(kind, y - middle * size, thick * size, style.UnderlineColor ?? style.Color, fill, style.UnderlineColor is { } waved ? waved.ToHex() : "currentColor");
        }
        if (style.Strike is { } strike)
        {
            var (middle, thick) = OpenRules.Through(data);
            Rule(strike == "dblStrike" ? "double" : "single", y - middle * size, thick * size, style.Color, "", "currentColor");
        }
        return items;

        void Rule(string kind, double middle, double thick, RgbColor color, string fill, string stroke)
        {
            void Bar(double from, double to, double at, double height) =>
                items.Add(new ShapeRectItem((x + from) * PxPerPt, (at - height / 2) * PxPerPt, (to - from) * PxPerPt, height * PxPerPt, new SolidFill(color), null, fill));
            // Half waves four times as long as they swing to a side.
            void Wave(double at, double by, double width)
            {
                var path = new StringBuilder($"M{Units.Css(x * PxPerPt)} {Units.Css(at * PxPerPt)}");
                for (var (from, up) = (0.0, true); from < run.Width - 1e-6 && by > 0.01; from += 4 * by, up = !up)
                    path.Append($"C{Units.Css((x + from) * PxPerPt)} {Units.Css(at * PxPerPt)} {Units.Css((x + from + 2 * by) * PxPerPt)} {Units.Css((at + (up ? -2 : 2) * by) * PxPerPt)} {Units.Css((x + from + 4 * by) * PxPerPt)} {Units.Css(at * PxPerPt)}");
                items.Add(new ShapePathItem(path.ToString(), Fill.None, new Outline(width * PxPerPt * Units.EmuPerPixel, new SolidFill(color), "solid", "flat", "miter", 4, "sng"),
                    $" fill=\"none\" stroke=\"{stroke}\" stroke-width=\"{Units.Css(width * PxPerPt)}\""));
            }
            switch (kind)
            {
                case "double":
                    Bar(0, run.Width, middle - thick * 2 / 3, thick * 2 / 3);
                    Bar(0, run.Width, middle + thick * 4 / 3, thick * 2 / 3);
                    break;
                case "wave" or "wavyHeavy":
                    Wave(middle, thick, kind == "wave" ? 0.25 : 0.5);
                    break;
                case "wavyDouble":
                    Wave(middle + thick / 3, thick * 2 / 3, 0.25);
                    Wave(middle + thick * 1.05, thick * 2 / 3, 0.25);
                    break;
                default:
                    var height = kind == "thick" || kind.EndsWith("Heavy", StringComparison.Ordinal) ? 2 * thick : thick;
                    if (OpenRules.Pattern(kind) is not { } pattern || height <= 0.01)
                        Bar(0, run.Width, middle, height);
                    else
                        for (var (at, k) = (0.0, 0); at < run.Width - 1e-6; at += pattern[k] * height, k = (k + 1) % pattern.Length)
                            if (k % 2 == 0)
                                Bar(at, Math.Min(run.Width, at + pattern[k] * height), middle, height);
                    break;
            }
        }
    }

    static XElement? TxBody(XElement shape) => shape.Element(Ns.P + "txBody") ?? shape.Element(Ns.A + "txBody");

    List<Source> BuildSources(TextChain chain)
    {
        var sources = new List<Source>();
        void AddList(XElement? list) { if (list != null) sources.Add(new ListStyleSource(list)); }

        AddList(TxBody(chain.Shapes[0].Element)?.Element(Ns.A + "lstStyle"));
        if (chain.FontRef != null)
            sources.Add(new FontRefSource(chain.FontRef));
        foreach (var inherited in chain.Shapes.Skip(1))
            AddList(TxBody(inherited.Element)?.Element(Ns.A + "lstStyle"));
        AddList(chain.Defaults);

        var txStyles = slide.Master?.Root?.Element(Ns.P + "txStyles");
        // Text outside title and body placeholders takes the presentation's default text style and only its color
        // from the master's other style (measured with the object model: a text box, a shape and dt, ftr and sldNum
        // placeholders without a layout placeholder take size, italics, font, spacing, alignment, indent and line
        // spacing from defaultTextStyle, the color from otherStyle, not its bold; table cells take otherStyle).
        if (chain.StyleKind == "other")
        {
            if (txStyles?.Element(Ns.P + "otherStyle") is { } other)
                sources.Add(new FillSource(other));
            AddList(slide.Presentation.DefaultTextStyle);
        }
        else
        {
            // Title and body placeholders take nothing from the presentation's default text style (measured: POI's
            // sample and alterman_security, whose title styles have no kern: PowerPoint does not kern their titles,
            // which the default style's kern="1200" would; 30 such decks agree). A master without the style has
            // PowerPoint's own.
            AddList(txStyles?.Element(Ns.P + chain.StyleKind + "Style") ?? PresentationContext.BuiltInMasterStyle(chain.StyleKind));
        }
        return sources;
    }

    static XElement? Level(Source source, int level) =>
        source is ListStyleSource l ? l.ListStyle.Element(Ns.A + $"lvl{level + 1}pPr") : null;

    static string? ParagraphAttr(XElement? pPr, List<Source> sources, int level, string name) =>
        pPr?.Attribute(name)?.Value ?? sources.Select(s => Level(s, level)?.Attribute(name)?.Value).FirstOrDefault(v => v != null);

    static XElement? ParagraphElement(XElement? pPr, List<Source> sources, int level, params string[] names)
    {
        XElement? Find(XElement? e) => e?.Elements().FirstOrDefault(c => names.Contains(c.Name.LocalName));
        return Find(pPr) ?? sources.Select(s => Find(Level(s, level))).FirstOrDefault(e => e != null);
    }

    static string? RunAttr(XElement? rPr, List<Source> sources, int level, string name)
    {
        if (rPr?.Attribute(name)?.Value is { } own)
            return own;
        foreach (var source in sources)
        {
            if (source is TableTextSource table)
            {
                if (name is "b" or "i" && table.Style.Attribute(name)?.Value is { } flag && flag != "def")
                    return flag == "on" ? "1" : "0";
                continue;
            }
            if (Level(source, level)?.Element(Ns.A + "defRPr")?.Attribute(name)?.Value is { } inherited)
                return inherited;
        }
        return null;
    }

    static XElement? RunElement(XElement? rPr, List<Source> sources, int level, params string[] names)
    {
        XElement? Find(XElement? e) => e?.Elements().FirstOrDefault(c => names.Contains(c.Name.LocalName));
        if (Find(rPr) is { } own)
            return own;
        foreach (var source in sources)
        {
            if (source is TableTextSource table)
            {
                var color = table.Style.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Clr", StringComparison.Ordinal))
                            ?? table.Style.Element(Ns.A + "fontRef")?.Elements().FirstOrDefault();
                if (names.Contains("solidFill") && color != null)
                    return new XElement(Ns.A + "solidFill", color);
                if (names.Contains("latin"))
                {
                    if (table.Style.Element(Ns.A + "font")?.Element(Ns.A + "latin") is { } latin)
                        return latin;
                    if (table.Style.Element(Ns.A + "fontRef")?.Str("idx") is "minor" or "major")
                        return new XElement(Ns.A + "latin", new XAttribute("typeface", table.Style.Element(Ns.A + "fontRef")!.Str("idx") == "major" ? "+mj-lt" : "+mn-lt"));
                }
                continue;
            }
            if (source is FontRefSource fontRef)
            {
                if (names.Contains("solidFill") && fontRef.FontRef.Elements().Any())
                    return new XElement(Ns.A + "solidFill", fontRef.FontRef.Elements());
                if (names.Contains("latin") && fontRef.FontRef.Str("idx") is "minor" or "major")
                    return new XElement(Ns.A + "latin", new XAttribute("typeface", fontRef.FontRef.Str("idx") == "major" ? "+mj-lt" : "+mn-lt"));
                continue;
            }
            if (source is FillSource fillSource)
            {
                if (names.Contains("solidFill") && Find(fillSource.ListStyle.Element(Ns.A + $"lvl{level + 1}pPr")?.Element(Ns.A + "defRPr")) is { } fill)
                    return fill;
                continue;
            }
            if (Find(Level(source, level)?.Element(Ns.A + "defRPr")) is { } inherited)
                return inherited;
        }
        return null;
    }

    /// <param name="widest">How wide the lines may be, the paragraph's margins with them (for display equations).</param>
    ParagraphInput Paragraph(XElement p, List<Source> sources, double fontScale, double spacingReduction, Numbering counters, bool leading = false, double widest = double.PositiveInfinity)
    {
        var pPr = p.Element(Ns.A + "pPr");
        var level = Math.Clamp(pPr.Int("lvl") ?? 0, 0, 8);
        // The paragraph's own default run properties (a:pPr/a:defRPr) come before the list styles (measured: POI's
        // bug63290, a run without properties in the paragraph's red 40 pt).
        if (pPr?.Element(Ns.A + "defRPr") is { } defaults)
            sources = [new ListStyleSource(new XElement(Ns.A + "lstStyle", new XElement(Ns.A + $"lvl{level + 1}pPr", defaults))), .. sources];
        string? P(string name) => ParagraphAttr(pPr, sources, level, name);
        static double Points(string? emu) => long.TryParse(emu, out var v) ? v / Units.EmuPerPoint : 0;

        var runs = new List<TextRun>();
        // Where each child begins in the paragraph's text (SlideText), which its runs' characters show.
        var offset = 0;
        XElement? lastRun = null;
        // Runs that say the same of their letters are one in PowerPoint, those without letters between them or not; the least difference, a mark
        // of its spelling too, makes them two (measured: where small letters are rounded to pixels from, in 30 pairs of runs; see TextLayout.KerningAcross).
        XElement? alike = null;
        (FontSlot, string?) last = default;
        TextStyle One(TextStyle style, XElement run, FontSlot slot, string? script) => alike != null && runs.Count > 0 && last == (slot, script == Scripts.Signs ? script : null)
            && runs[^1].Style is var before && SameLook(alike.Element(Ns.A + "rPr"), run.Element(Ns.A + "rPr"))
            && before.Font.Equals(style.Font) && before.Size == style.Size && before.SmallCapitals == style.SmallCapitals && !before.BreakInText ? before : style;
        // The links and fields of OpenDocument files: lines do not end within them (see TextRun.Field). A link of several looks is several of them, since
        // LibreOffice's links hold letters of one look only.
        var fields = 0;
        string? within = null;
        foreach (var element in p.Elements())
        {
            var named = OpenDocument && (string?)element.Attribute(Docx.Wml.Own + "field") is { } numbered
                ? numbered + " " + element.Element(Ns.A + "rPr")?.ToString(SaveOptions.DisableFormatting) : null;
            if (OpenDocument && (element.Name.LocalName == "fld" || named != null && named != within))
                fields++;
            within = named;
            var unit = OpenDocument && (element.Name.LocalName == "fld" || named != null) ? fields : 0;
            var at = offset;
            offset += SlideText.Length(element);
            switch (element.Name.LocalName)
            {
                case "r" or "fld":
                    // Every piece of one font slot (Latin, East Asian, complex script) gets its own font.
                    lastRun = element;
                    var field = element.Name.LocalName == "fld";
                    var t = field ? FieldText(element) : element.Element(Ns.A + "t")?.Value ?? "";
                    if (field || OpenDocument)
                        alike = null;
                    var rPr = element.Element(Ns.A + "rPr");
                    // Characters of a symbol font (stored at U+F000 to U+F0FF) take the run's symbol font (a:sym).
                    var symbol = RunElement(rPr, sources, level, "sym")?.Str("typeface") is { Length: > 0 } sym ? sym : null;
                    var inRun = 0;
                    foreach (var (part, symbolic) in symbol != null ? SymbolPieces(t) : [(t, false)])
                    {
                        if (symbolic)
                        {
                            runs.Add(new TextRun(part, One(Style(rPr, sources, level, fontScale, part, symbolFont: symbol), element, FontSlot.Latin, symbol)) { Source = field ? at : at + inRun, Atomic = field, Field = unit });
                            inRun += part.Length;
                            last = (FontSlot.Latin, symbol);
                            continue;
                        }
                        foreach (var (piece, slot, script) in OpenDocument && (string?)rPr?.Attribute(Signs) is { } signs
                            ? Scripts.Split(part, signs switch { "cs" => FontSlot.Complex, "ea" => FontSlot.EastAsian, _ => FontSlot.Latin }) : OpenDocument ? Scripts.Split(part) : Scripts.SplitSlides(part, RunAttr(rPr, sources, level, "lang")))
                        {
                            // A newline in the text breaks the line as a:br does but sizes it as a character (BreakInText).
                            foreach (var line in piece.Contains('\n') ? System.Text.RegularExpressions.Regex.Split(piece, "(\n)") : [piece])
                            {
                                if (line.Length == 0)
                                    continue;
                                foreach (var (letters, small) in line != "\n" && RunAttr(rPr, sources, level, "cap") == "small" ? SmallCapitals(line, slot) : [(line, false)])
                                {
                                    var style = One(Style(rPr, sources, level, fontScale, letters, slot, script, small: small), element, slot, script);
                                    runs.Add(new TextRun(letters, letters == "\n" ? style with { BreakInText = true } : style) { Source = field ? at : at + inRun, Atomic = field, Field = unit });
                                    inRun += letters.Length;
                                    last = (slot, script == Scripts.Signs ? script : null);
                                }
                            }
                        }
                    }
                    if (t.Length > 0 && !OpenDocument)
                        alike = field ? null : element;
                    break;
                case "br":
                    alike = null;
                    runs.Add(new TextRun("\n", Style(element.Element(Ns.A + "rPr"), sources, level, fontScale, null)) { Source = at, Swallowed = element.Attribute(Docx.Wml.Own + "swallowed") != null });
                    break;
                case "m" when element.Name.Namespace == Equations.Equation.A14:
                {
                    alike = null;
                    // An equation (catalog: text.math) stands in the line as an object for each of its lines or pieces: several one after the
                    // other are one. Alone in its line, between line breaks or in a paragraph without a label, it is a display equation.
                    var maths = Maths(element);
                    if (maths[0] != element)
                        break;
                    var alone = element.ElementsBeforeSelf().LastOrDefault(Shown) is null or { Name.LocalName: "br" }
                        && maths[^1].ElementsAfterSelf().FirstOrDefault(Shown) is null or { Name.LocalName: "br" }
                        && ParagraphElement(pPr, sources, level, "buNone", "buChar", "buAutoNum", "buBlip")?.Name.LocalName is null or "buNone";
                    var begins = Points(P("marL")) + (runs.Count == 0 ? Points(P("indent")) : 0);
                    var equations = Equations.Equation.Read(maths, fonts,
                        rPr => Style(rPr, sources, level, fontScale, null) is var s ? new Equations.MathRunStyle(s.Size, s.Color) : default,
                        alone, Math.Max(1, widest - begins - Points(P("marR"))));
                    var lineStyle = Style(null, sources, level, fontScale, null);
                    foreach (var equation in equations)
                    {
                        // The break between two lines of it belongs to the first, whose height it leaves alone.
                        if (alone && equation != equations[0])
                            runs.Add(runs[^1] with { Text = "\n" });
                        runs.Add(new TextRun("￼", lineStyle with { Size = equation.Size, Inline = equation }) { Source = at, Atomic = true });
                    }
                    break;
                }
            }
        }
        var endStyle = Style(p.Element(Ns.A + "endParaRPr"), sources, level, fontScale, null);
        // A break alone is text enough for a label (measured); one of an OpenDocument file has its label in any case.
        var hasText = runs.Any(r => r.Text.Length > 0);
        // A label looks as the paragraph's first piece does, be it only a break or a blank (catalog: text.bullets).
        var opening = OpenDocument ? null : p.Elements().FirstOrDefault(Shown);
        var looks = opening is { Name.LocalName: "r" or "fld" or "br" } ? Style(opening.Element(Ns.A + "rPr"), sources, level, fontScale, null)
            : runs.FirstOrDefault(r => r.Text != "\n")?.Style ?? endStyle;
        Func<string, TextStyle>? characters = OpenDocument ? null : text => Scripts.Split(text) is [var (_, slot, script)]
            ? Style(opening?.Element(Ns.A + "rPr"), sources, level, fontScale, text, slot, script, upright: true) : looks;

        var lineSpacing = ParagraphElement(pPr, sources, level, "lnSpc");
        var closer = OpenDocument ? 1 - spacingReduction : 1;
        var said = lineSpacing?.Element(Ns.A + "spcPts") is { } pts ? new LineSpacing(true, Whole((pts.Long("val") ?? 0) / 100.0))
            : new LineSpacing(false, Whole((lineSpacing?.Element(Ns.A + "spcPct").Long("val") ?? 100000) / 1000.0) / 100);
        if (OpenDocument)
            said = said.Exact ? said with { Value = LineSpacing.Hundredths(said.Value) } : said with { Truncated = said.Value > 1 };
        var spacing = said with { Value = !OpenDocument ? said.Exact ? said.Value : Math.Max(0.01, said.Value - spacingReduction) : said.Exact ? LineSpacing.Hundredths(said.Value * closer) : said.Value * closer };
        // An empty paragraph in a list of another program's file is as high as the list's sign would be.
        var sign = OpenDocument && runs.Count == 0 && (long?)pPr?.Attribute(Docx.Wml.Own + "signSize") is { } signSize
            ? endStyle with
            {
                Size = endStyle.Size * signSize / 100000, Even = false,
                Font = Colors.Theme.ResolveTypeface((string?)pPr.Attribute(Docx.Wml.Own + "signFont") ?? "") is { Length: > 0 } signFont ? fonts.ResolveTypeface(signFont, endStyle.Bold, endStyle.Italic) : endStyle.Font,
            }
            : null;

        return new ParagraphInput
        {
            Id = slide.Presentation.Paragraphs is { } ids && ids.TryGetValue(p, out var id) ? id : null,
            Mark = offset,
            Runs = runs,
            EndStyle = endStyle,
            // A mark without formatting of its own counts as the last run's Latin font (measured with local/mixfonts-c
            // and -d: Chinese text in 等线 sits as with Aptos, the run's Latin font, in its paragraph's last line).
            MarkStyle = p.Element(Ns.A + "endParaRPr") != null ? endStyle
                : lastRun != null ? Style(lastRun.Element(Ns.A + "rPr"), sources, level, fontScale, null) : null,
            Align = P("algn") ?? "l",
            RightToLeft = P("rtl") is "1" or "true",
            Kinsoku = P("eaLnBrk") is not ("0" or "false"),
            LatinBreak = P("latinLnBrk") is "1" or "true",
            HangingPunctuation = P("hangingPunct") is "1" or "true",
            MarginLeft = Points(P("marL")),
            MarginRight = Points(P("marR")),
            Indent = Points(P("indent")),
            Spacing = spacing,
            Bare = !OpenDocument ? null : said.Exact ? said : leading ? LineSpacing.Single : said with { Truncated = true },
            Sign = sign,
            SpaceBefore = Whole(Space(ParagraphElement(pPr, sources, level, "spcBef"))).Times(closer),
            SpaceAfter = Whole(Space(ParagraphElement(pPr, sources, level, "spcAft"))).Times(closer),
            DefaultTabSize = long.TryParse(P("defTabSz"), out var tab) ? tab / Units.EmuPerPoint : 72,
            StopsFrom = long.TryParse(P((Docx.Wml.Own + "stops").ToString()), out var edge) ? edge / Units.EmuPerPoint : null,
            TabStops = (ParagraphElement(pPr, sources, level, "tabLst")?.Elements(Ns.A + "tab") ?? [])
                .Select(t => (Position: (t.Long("pos") ?? 0) / Units.EmuPerPoint, Align: t.Str("algn") ?? "l"))
                .OrderBy(t => t.Position).ToList(),
            FontAlign = P("fontAlgn") ?? "auto",
            Begins = long.TryParse(P((Docx.Wml.Own + "label").ToString()), out var room) && long.TryParse(P((Docx.Wml.Own + "words").ToString()), out var words)
                ? (room / Units.EmuPerPoint, words / Units.EmuPerPoint) : null,
            // An empty item of a list shows its sign in LibreOffice, in PowerPoint not.
            Bullet = Placed(!hasText && !OpenDocument ? ResetBullet(level, counters)
                : Bullet(pPr, sources, level, looks, counters, characters)
                    ?? (pPr?.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext").FirstOrDefault(e => e.Str("uri") == UnseenLabel)?.Elements().FirstOrDefault() is { } unseen
                        && Bullet(unseen, [], 0, looks, new Numbering(), characters) is { } label ? label with { Unseen = true } : null)),
        };

        // Whether two elements of a run's look say the same, in whatever order their attributes stand.
        static bool SameLook(XElement? one, XElement? other)
        {
            if (one == null || other == null)
                return !(one ?? other)?.HasAttributes ?? true;
            var (own, others) = (one.Attributes().Where(a => !a.IsNamespaceDeclaration).ToList(), other.Attributes().Count(a => !a.IsNamespaceDeclaration));
            return one.Name == other.Name && own.Count == others && own.All(a => other.Attribute(a.Name)?.Value == a.Value)
                   && one.Elements().Count() == other.Elements().Count() && one.Elements().Zip(other.Elements()).All(p => SameLook(p.First, p.Second));
        }

        // Equations one after the other, the others following the first.
        static List<XElement> Maths(XElement one)
        {
            var first = one;
            while (first.ElementsBeforeSelf().LastOrDefault(Shown) is { } before && before.Name == one.Name)
                first = before;
            return [first, .. first.ElementsAfterSelf().Where(Shown).TakeWhile(e => e.Name == one.Name)];
        }

        static bool Shown(XElement e) => e.Name.LocalName is "fld" or "br" or "m" || e.Name.LocalName == "r" && e.Element(Ns.A + "t")?.Value.Length > 0;

        Bullet? Placed(Bullet? label) => label != null && P((Docx.Wml.Own + "signAlign").ToString()) is { } side ? label with { Share = side == "ctr" ? 0.5 : 1 } : label;
    }

    /// <summary>
    /// The text of a field (catalog: text.fields): slide numbers and dates are computed when rendering, like
    /// PowerPoint does when it shows the slide; other fields keep their stored text.
    /// </summary>
    string FieldText(XElement field)
    {
        var type = field.Str("type") ?? "";
        var stored = field.Element(Ns.A + "t")?.Value ?? "";
        // A layout or a master drawn by itself has no number: its sign for one is shown.
        if (type == "slidenum" && (slide.Number > 0 || slide.MasterPart == null || slide.LayoutPart != null))
            return (slide.Number > 0 ? slide.NumberShown : 0).ToString(CultureInfo.InvariantCulture);
        return type.StartsWith("datetime", StringComparison.Ordinal) ? DateText(field, slide.Presentation.Shown, slide.Presentation.Culture) : stored;
    }

    /// <summary>What a field of a date reads at a time (now when null), in the language of its letters.</summary>
    internal static string DateText(XElement field, DateTime? time = null, CultureInfo? culture = null) =>
        SlideDates.Text(field.Str("type") ?? "", field.Element(Ns.A + "rPr").Str("lang"), time ?? DateTime.Now, culture ?? CultureInfo.CurrentCulture) ?? field.Element(Ns.A + "t")?.Value ?? "";

    /// <summary>
    /// Automatic numbering per level: a numbered paragraph continues the numbering of the paragraphs before it at its
    /// level while they count in the same scheme from the same start; another scheme or start begins anew (measured:
    /// LibreOffice's n90255, pairs of paragraphs in five schemes count 3 4, II III, C D, iv v, f) g)).
    /// </summary>
    sealed class Numbering
    {
        public const int Levels = 9;
        readonly int[] values = new int[Levels];
        readonly string?[] schemes = new string?[Levels];

        public void Reset(int level) => (values[level], schemes[level]) = (0, null);

        /// <summary>The number of the next paragraph at the level, numbered in the scheme from the start.</summary>
        public int Next(int level, string type, int start)
        {
            var scheme = $"{type} {start}";
            values[level] = values[level] == 0 || schemes[level] != scheme ? start : values[level] + 1;
            schemes[level] = scheme;
            return values[level];
        }
    }

    static Bullet? ResetBullet(int level, Numbering counters)
    {
        counters.Reset(level);
        return null;
    }

    static ParagraphSpace Space(XElement? spacing) =>
        spacing?.Element(Ns.A + "spcPts") is { } pts ? new ParagraphSpace(false, (pts.Long("val") ?? 0) / 100.0)
        : spacing?.Element(Ns.A + "spcPct") is { } pct ? new ParagraphSpace(true, (pct.Long("val") ?? 0) / 100000.0)
        : ParagraphSpace.None;

    // PowerPoint takes the spacing of lines and paragraphs in whole points and whole percents, and a half becomes one (measured at 11 and
    // 18 points: spcPts of 1.49 count as 1 and 1.5 as 2, spcPct of 110.49 as 110 and 110.5 as 111).
    double Whole(double value) => slide.Presentation is { Word: false, Excel: false, OpenDocument: false } ? Math.Floor(value + 0.5 + 1e-9) : value;

    ParagraphSpace Whole(ParagraphSpace space) => space with { Value = space.Percent ? Whole(space.Value * 100) / 100 : Whole(space.Value) };

    /// <summary>
    /// The label of a paragraph (catalog: text.bullets). PowerPoint sets a number in the text's own font, bold, italic and spaced as the text is,
    /// whatever font a:buFont names, and a sign in the regular face of a:buFont's or, without it, of the text's font for that sign's script
    /// (measured with 18 such elements before text in three scripts, symbols, blanks and breaks).
    /// </summary>
    /// <param name="textStyle">How the text looks the paragraph begins with.</param>
    /// <param name="signs">How a sign looks that has no font of its own; null to take the text's.</param>
    Bullet? Bullet(XElement? pPr, List<Source> sources, int level, TextStyle textStyle, Numbering counters, Func<string, TextStyle>? signs)
    {
        for (var i = level + 1; i < Numbering.Levels; i++)
            counters.Reset(i);
        var kind = ParagraphElement(pPr, sources, level, "buNone", "buChar", "buAutoNum", "buBlip");
        string text;
        string? wingdings = null;
        // Before raised and lowered letters, which are two thirds as large, it is as large as before others; a line through the letters goes through it
        // too, a link's color does not reach it (measured with bullets and numbers).
        var full = !OpenDocument && textStyle.BaselineShift != 0 ? textStyle.Size * 1.5 : textStyle.Size;
        var struck = !OpenDocument && textStyle.Strike != null ? textStyle with { Underline = null } : null;
        switch (kind?.Name.LocalName)
        {
            case "buBlip" when (kind.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed") ?? kind.Element(Ns.A + "blip")?.Attribute(Ns.R + "embed"))?.Value is { } embed
                               && (slide.Presentation.Holder(kind) ?? linkPart ?? slide.SlidePart) is var holder && slide.Images(holder)(embed) is { } picture:
            {
                // The relationship is one of the part that says so: a master's for a slide's text too.
                // A picture bullet (catalog: text.bullets).
                counters.Reset(level);
                var (w, h) = slide.ImageSizes(holder)(embed, 0);
                var pictureSize = ParagraphElement(pPr, sources, level, "buSzTx", "buSzPct", "buSzPts");
                var factor = pictureSize?.Name.LocalName == "buSzPct" ? (pictureSize.Long("val") ?? 100000) / 100000.0 : 1;
                return new Bullet("", textStyle with { Size = full * factor }, picture, w > 0 && h > 0 ? w / h : 1) { Struck = struck };
            }
            case "buChar":
                // Only the first character counts: PowerPoint draws one bullet for char="••" (SmartArt drawings saved
                // by LibreOffice, bnc862510_5, tdf93830).
                var chars = kind.Str("char") ?? "•";
                Rune.DecodeFromUtf16(chars, out _, out var length);
                text = chars[..length];
                counters.Reset(level);
                break;
            case "buAutoNum":
                var scheme = kind.Str("type") ?? "arabicPeriod";
                var number = counters.Next(level, scheme, kind.Int("startAt") ?? 1);
                text = AutoNumbering.Format(scheme, number);
                wingdings = AutoNumbering.Wingdings(scheme, number);
                break;
            default:
                counters.Reset(level);
                return null;
        }

        var font = ParagraphElement(pPr, sources, level, "buFontTx", "buFont");
        var character = kind.Name.LocalName == "buChar";
        // Those of OpenDocument files that have a font of their own are neither bold nor italic where the letters are, their numbers are (measured with LibreOffice).
        var plain = character && (!OpenDocument || font?.Name.LocalName == "buFont");
        var resolved = (character || OpenDocument) && font?.Name.LocalName == "buFont" && Colors.Theme.ResolveTypeface(font.Str("typeface") ?? "") is { Length: > 0 } family
            ? fonts.ResolveTypeface(family, textStyle.Bold && !plain, textStyle.Italic && !plain)
            : character && signs != null ? signs(text).Font : textStyle.Font;
        var sizeElement = ParagraphElement(pPr, sources, level, "buSzTx", "buSzPct", "buSzPts");
        var size = sizeElement?.Name.LocalName switch
        {
            "buSzPct" => full * (sizeElement.Long("val") ?? 100000) / 100000.0,
            "buSzPts" => (sizeElement.Long("val") ?? 1800) / 100.0,
            _ => full,
        };

        var colorElement = ParagraphElement(pPr, sources, level, "buClrTx", "buClr");
        var own = OpenDocument ? textStyle.Color : textStyle.Unlinked ?? textStyle.Color;
        var color = colorElement?.Name.LocalName == "buClr" ? Colors.ResolveChild(colorElement) ?? own : own;
        var style = new TextStyle(resolved, size, color, textStyle.Bold && !plain, textStyle.Italic && !plain, Kerning: false, LetterSpacing: character || OpenDocument ? 0 : textStyle.LetterSpacing)
        {
            OpenDocument = OpenDocument, Raster = Raster, Breadth = OpenDocument ? TextStyle.WholeBreadth(size, Raster) : 1,
            // The text's outline and effects are its label's too, its gradient, pattern or picture where the label has no color of its own.
            Line = OpenDocument ? null : textStyle.Line,
            Effects = OpenDocument ? null : textStyle.Effects,
            Paint = OpenDocument || colorElement?.Name.LocalName == "buClr" || textStyle.Unlinked != null ? null : textStyle.Paint,
        };
        var centered = OpenDocument && character;
        if (wingdings != null && fonts.TryResolveFamily("Wingdings", textStyle.Bold, textStyle.Italic) is { } symbols)
            return new Bullet(wingdings, style with { Font = symbols }) { Struck = struck };
        if (resolved.Data.Covers(text))
            return new Bullet(text, style) { Centered = centered, Struck = struck };
        if (kind?.Name.LocalName == "buAutoNum")
        {
            var pieces = NumberPieces(text, style, style.Bold, style.Italic);
            return new Bullet(pieces[0].Text, pieces[0].Style) { After = pieces.Skip(1).ToList(), Struck = struck };
        }
        // A bullet character of another script needs a font that has it.
        if (Scripts.Split(text) is [var (_, slot, script)])
        {
            var candidates = Scripts.Fallbacks(slot, slot == FontSlot.EastAsian ? Scripts.EastAsianScript(null, script) : script);
            var theme = slot switch
            {
                FontSlot.EastAsian => Colors.Theme.ScriptFonts.GetValueOrDefault((false, Scripts.EastAsianScript(null, script))),
                FontSlot.Complex when script != null => Colors.Theme.ScriptFonts.GetValueOrDefault((false, script)),
                _ => null,
            };
            style = style with { Font = fonts.ResolveCovering(theme ?? candidates[0], style.Bold, style.Italic, text, candidates) };
        }
        return new Bullet(text, style) { Centered = centered, Struck = struck };
    }

    /// <summary>
    /// How much larger than the text PowerPoint draws the Thai letters and digits of a number (measured with
    /// generated/lists: Leelawadee UI's ค ง จ ๓ ๔ ๕ at 33.5 ± 0.2 px beside 18 pt text, their periods and parentheses at
    /// the text's size; what follows them stands about a pixel further right than their advances at this size put it).
    /// </summary>
    const double ThaiNumberScale = 1.4;

    /// <summary>
    /// A number in another script than the bullet's font has, in pieces of one font and size each, as PowerPoint draws
    /// it (catalog: text.bullets; measured with generated/lists): Chinese numerals and full-width digits in MS Gothic,
    /// though the theme names Yu Gothic, DengXian and PMingLiU, and Indic letters and digits in Nirmala UI, their periods
    /// and parentheses in the bullet's font; Arabic and Hebrew letters in Arial with their hyphen; Thai numbers in
    /// Leelawadee UI, their letters and digits ThaiNumberScale times as large. (The theme's Thai and Devanagari fonts,
    /// Cordia New and Mangal, were not installed when PowerPoint drew the deck.)
    /// </summary>
    List<(string Text, TextStyle Style)> NumberPieces(string text, TextStyle style, bool bold, bool italic)
    {
        if (text.EnumerateRunes().Select(r => Scripts.Of(r.Value)).FirstOrDefault(k => k is { Slot: not FontSlot.Latin }) is not { } first)
            return [(text, style)];
        var (slot, script) = first;
        var family = slot == FontSlot.EastAsian ? "MS Gothic" : script switch { "Arab" or "Hebr" => "Arial", "Thai" => "Leelawadee UI", _ => "Nirmala UI" };
        var candidates = Scripts.Fallbacks(slot, slot == FontSlot.EastAsian ? Scripts.EastAsianScript(null, script) : script);
        var own = style with { Font = fonts.ResolveCovering(family, bold, italic, text, candidates) };
        if (script is "Arab" or "Hebr")
            return [(text, own)];
        var thai = script == "Thai";
        var large = own with { Size = own.Size * ThaiNumberScale };
        var pieces = new List<(string Text, TextStyle Style)>();
        foreach (var rune in text.EnumerateRunes())
        {
            var letter = Scripts.Of(rune.Value) is { Slot: not FontSlot.Latin };
            var pieceStyle = letter ? thai ? large : own : thai ? own : style;
            if (pieces.Count > 0 && ReferenceEquals(pieces[^1].Style, pieceStyle))
                pieces[^1] = (pieces[^1].Text + rune, pieceStyle);
            else
                pieces.Add((rune.ToString(), pieceStyle));
        }
        return pieces;
    }

    /// <summary>A run's text in pieces of symbol font characters (U+F000 to U+F0FF) and other text.</summary>
    static List<(string Text, bool Symbol)> SymbolPieces(string text)
    {
        var pieces = new List<(string Text, bool Symbol)>();
        var start = 0;
        for (var i = 1; i <= text.Length; i++)
        {
            if (i == text.Length || IsSymbol(text[i]) != IsSymbol(text[start]))
            {
                pieces.Add((text[start..i], IsSymbol(text[start])));
                start = i;
            }
        }
        return pieces;
        static bool IsSymbol(char c) => c is >= '\uF000' and <= '\uF0FF';
    }

    /// <summary>
    /// The size letters of an OpenDocument file shrink to: their own goes to whole points first, then the shrunk one, by way of hundredths of a
    /// millimeter. Where that ends in one half, the last digits of these numbers decide, 37 for 37.5 of 60 pt but 28 for 27.5 of 44 pt, which
    /// is why they are multiplied in this order (measured with LibreOffice 26.8: 73 of 73 such sizes from 10 to 118 pt).
    /// </summary>
    static double Shrunk(double size, double scale)
    {
        const double more = 2540 / 72.0, less = 72 / 2540.0;
        var whole = Math.Floor(Math.Round(size * more, MidpointRounding.AwayFromZero) * less + 0.5);
        return Math.Floor(whole * more * scale * less + 0.5);
    }

    /// <summary>
    /// A text in small capitals cut into what stands in its own size and what is drawn as smaller capitals: letters that have a capital; in the files of other programs all but
    /// capitals and the letters of the complex font, signs and digits too (measured with LibreOffice: letters of seven scripts, digits, signs and blanks).
    /// </summary>
    IEnumerable<(string Text, bool Small)> SmallCapitals(string text, FontSlot slot)
    {
        bool Small(char c) => OpenDocument ? slot != FontSlot.Complex && !char.IsUpper(c) : char.ToUpperInvariant(c) != c || char.IsLower(c);
        for (int start = 0, end; start < text.Length; start = end)
        {
            var small = Small(text[start]);
            for (end = start + 1; end < text.Length && Small(text[end]) == small;)
                end++;
            yield return (text[start..end], small);
        }
    }

    TextStyle Style(XElement? rPr, List<Source> sources, int level, double fontScale, string? text,
        FontSlot slot = FontSlot.Latin, string? script = null, string? symbolFont = null, bool small = false, bool upright = false)
    {
        string? R(string name) => RunAttr(rPr, sources, level, name);
        var size = double.TryParse(R("sz"), out var sz) ? sz / 100 : 18;
        // Autofit shrinks text to whole points, halves rounded up (measured at 90 %: 26 pt is laid out at 23 pt and
        // 25 pt, 22.5 scaled, at 23 pt too; at 62.5 %: 18 pt at 11 pt). LibreOffice does so by way of its hundredths of a millimeter,
        // and what its arithmetic makes of a half falls to either side (measured with twenty sizes at every step: 10 pt at 85 % is
        // 9 pt, 30 pt there 25 pt).
        if (fontScale != 1)
            size = Math.Max(1, OpenDocument ? Shrunk(size, fontScale) : Math.Floor(size * fontScale + 0.5 + 1e-9));
        size *= runOverride?.Size ?? 1;
        var bold = !upright && (runOverride?.Bold ?? R("b") is "1" or "true");
        var italic = !upright && (runOverride?.Italic ?? R("i") is "1" or "true");

        // The font of the slot (a:latin, a:ea or a:cs); empty East Asian and complex fonts come from the theme's
        // per-script fonts (by language for East Asian text); a font without the glyphs gives way to one that has
        // them (catalog: text.fonts).
        var latin = RunElement(rPr, sources, level, "latin");
        var major = latin?.Str("typeface") is "+mj-lt";
        var family = Typeface(latin) ?? LatinFromEastAsian(latin, R("lang"), R("altLang"))
                     ?? (slide.Presentation.Word ? Colors.Theme.MinorLatin : UnnamedLatin);
        // The language of Asia the run is in, or its alternative one (measured: signs and ideographs of a run in de-DE with altLang zh-CN are in the theme's font for that).
        var asian = slot == FontSlot.EastAsian ? R("lang") is var language && Scripts.IsEastAsian(language) ? language : R("altLang") is var other && Scripts.IsEastAsian(other) ? other : null : null;
        if (script == Scripts.Signs && Typeface(RunElement(rPr, sources, level, "ea")) is null && asian == null)
        {
            // Signs of the East Asian font have the Latin one where neither the text nor its language names another (measured).
            (slot, script) = (FontSlot.Latin, null);
        }
        else if (slot == FontSlot.EastAsian)
        {
            var themeScript = Scripts.EastAsianScript(asian ?? R("lang"), script == Scripts.Signs ? null : script);
            family = Typeface(RunElement(rPr, sources, level, "ea"))
                     ?? Colors.Theme.ScriptFonts.GetValueOrDefault((major, themeScript))
                     ?? Scripts.Fallbacks(slot, themeScript)[0];
            script = themeScript;
        }
        else if (slot == FontSlot.Complex)
        {
            family = Typeface(RunElement(rPr, sources, level, "cs"))
                     ?? (script != null ? Colors.Theme.ScriptFonts.GetValueOrDefault((major, script)) : null)
                     ?? Scripts.Fallbacks(slot, script)[0];
        }
        if (symbolFont != null && Colors.Theme.ResolveTypeface(symbolFont) is { Length: > 0 } symbolFamily)
            family = symbolFamily;
        else if (runOverride?.Family is { Length: > 0 } animated)
            family = animated;
        var resolved = text != null
            ? fonts.ResolveCovering(family, bold, italic, text, Scripts.Fallbacks(slot, script))
            : fonts.ResolveTypeface(family, bold, italic);

        // kern: kerning applies from this size (hundredths of a point) up; without it, and with 0, PowerPoint does not kern (measured).
        var kern = double.TryParse(R("kern"), out var k) && k > 0 ? k / 100 : double.MaxValue;
        // Hyperlinked text takes the theme's hyperlink color and a single underline, whatever underline its run asks for, unless
        // ahyp:hlinkClr keeps the text's own fill (catalog: interactivity.hyperlinks). Every a:hlinkClick and a:hlinkMouseOver
        // looks so, one that leads nowhere, runs a macro or has an empty id, too (measured with 33 of them, in shapes and in tables).
        var hlink = rPr?.Element(Ns.A + "hlinkClick");
        var link = hlink != null && linkPart != null ? Links.Resolve(hlink, linkPart, slide.Presentation) : null;
        var color = RunColor(rPr, sources, level);
        RgbColor? unlinked = null;
        var underline = R("u") is { } u && u != "none" ? u : null;
        if (runOverride?.Underline is { } underlined)
            underline = underlined ? underline ?? "sng" : null;
        // The underline's own line and fill (catalog: text.underline): uLn's width, dash and fill, uFill's fill where
        // uLn has none; uLnTx and uFillTx follow the text (measured with generated/text-underline).
        var underlineLine = RunElement(rPr, sources, level, "uLn", "uLnTx");
        var underlineFill = RunElement(rPr, sources, level, "uFill", "uFillTx");
        var underlineColor = underlineLine?.Name.LocalName == "uLn" && FillReader.FindFill(underlineLine) is { } lineFill
            ? Colors.ResolveChild(lineFill)
            : underlineFill?.Name.LocalName == "uFill" && FillReader.FindFill(underlineFill) is { } ownFill ? Colors.ResolveChild(ownFill) : null;
        // Gradient, pattern and picture fills and the text outline (catalog: text.fillOutline).
        var fillElement = RunElement(rPr, sources, level, FillNames);
        var part = linkPart ?? slide.SlidePart;
        Fill? paint = fillElement?.Name.LocalName is "gradFill" or "pattFill" or "blipFill"
            ? FillReader.Read(fillElement, Colors, slide.Images(part), slide.ImageSizes(part))
            : null;
        var lineElement = RunElement(rPr, sources, level, "ln");
        var line = lineElement != null ? OutlineReader.Merge([(lineElement, Colors)]) : null;
        if (line is { Visible: false }) line = null;
        if (link != null || !OpenDocument && (hlink ?? rPr?.Element(Ns.A + "hlinkMouseOver")) != null)
        {
            if ((hlink ?? rPr!.Element(Ns.A + "hlinkMouseOver"))!.Descendants(HyperlinkColor + "hlinkClr").FirstOrDefault()?.Str("val") != "tx")
            {
                unlinked = color;
                color = Colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "hlink")));
                paint = null;
            }
            if (!OpenDocument || rPr!.Attribute("u") == null) underline = "sng";
        }
        // Superscripts and subscripts are drawn at two thirds of the size, raised or lowered by the percentage of
        // the full size (measured).
        var baseline = int.TryParse(R("baseline"), out var b) ? b / 100000.0 : 0;
        var drawn = OpenDocument && int.TryParse(R(RaisedSize), out var own) ? size * own / 100000 : baseline != 0 ? size * 2 / 3 : size;
        // Those that reach as high as the letters around them, or as deep, do so in whole hundredths of the size (measured with LibreOffice).
        if (baseline != 0 && OpenDocument && R(RaisedEvenly) == "1" && resolved.Data is { Ascent: var above, Descent: var below } && above + below > 0)
            baseline = Math.Truncate(100 * (baseline > 0 ? above : -below) / (above + below) * (1 - drawn / size)) / 100;
        // Small capitals are four fifths as large, in lines as high as before; raised and lowered ones by whole percents (measured with LibreOffice: three fonts in ten sizes).
        var shown = !small ? drawn : OpenDocument && baseline != 0 ? size * Math.Truncate(80 * drawn / size + 1e-6) / 100 : drawn * 0.8;
        return new TextStyle(
            resolved,
            shown,
            color,
            bold,
            italic,
            size >= kern,
            int.TryParse(R("spc"), out var spc) ? spc / 100.0 : 0,
            underline,
            R("strike") is "sngStrike" or "dblStrike" ? R("strike") : null,
            baseline * size / shown,
            RunElement(rPr, sources, level, "highlight") is { } h ? Colors.ResolveChild(h) : null,
            small || R("cap") == "all",
            SvgEffects.Spelled(RunElement(rPr, sources, level, "effectLst"), text: true),
            link,
            paint,
            line,
            // The run's own direction (a:rtl), else its language's.
            RunElement(rPr, sources, level, "rtl") is { } rtl ? rtl.Bool("val") ?? true : RightToLeftLanguage(R("lang")),
            R("lang"))
        {
            UnderlineColor = underlineColor,
            UnderlineLineColor = underlineLine?.Name.LocalName == "uLn" && FillReader.FindFill(underlineLine) is { } outlineFill ? Colors.ResolveChild(outlineFill) : null,
            UnderlineFillColor = underlineFill?.Name.LocalName == "uFill" && FillReader.FindFill(underlineFill) is { } insideFill ? Colors.ResolveChild(insideFill) : null,
            UnderlineWidth = underlineLine?.Name.LocalName == "uLn" && underlineLine.Long("w") is { } uw ? uw / Units.EmuPerPoint : null,
            UnderlineDash = underlineLine?.Name.LocalName == "uLn" ? underlineLine.Element(Ns.A + "prstDash")?.Str("val") : null,
            NormalizeHeight = R("normalizeH") is "1" or "true",
            HoverLink = rPr?.Element(Ns.A + "hlinkMouseOver") is { } mouseOver && linkPart != null ? Links.Resolve(mouseOver, linkPart, slide.Presentation) : null,
            UprightDigits = R("kumimoji") is "1" or "true",
            Unrounded = unrounded,
            Natural = natural,
            OpenDocument = OpenDocument,
            Raster = Raster,
            Even = even,
            Central = central,
            SmallCapitals = small,
            Unlinked = unlinked,
            // Lines of nothing but raised or lowered letters are as high as those of others in files of other programs (measured with LibreOffice).
            LineSize = OpenDocument && (small || baseline != 0) ? size : small ? drawn : null,
            Breadth = charted ? ChartPixels ? TextStyle.PixelBreadth(shown) : 1 : !OpenDocument ? 1 : fitting && fontScale == 1 ? TextStyle.FittedBreadth(resolved, size, Raster) : TextStyle.WholeBreadth(shown, Raster),
        };
    }

    /// <summary>Whether a language is written right to left; null without a language.</summary>
    internal static bool? RightToLeftLanguage(string? language)
    {
        if (string.IsNullOrEmpty(language))
            return null;
        var primary = language.Split('-')[0].ToLowerInvariant();
        return primary is "ar" or "he" or "iw" or "fa" or "ur" or "yi" or "ji" or "ps" or "sd" or "ug" or "dv" or "syr" or "ckb" or "ks" or "pa-arab"
               || language.Contains("-Arab", StringComparison.OrdinalIgnoreCase) || language.Contains("-Hebr", StringComparison.OrdinalIgnoreCase);
    }

    RgbColor RunColor(XElement? rPr, List<Source> sources, int level)
    {
        var fill = RunElement(rPr, sources, level, FillNames);
        return fill?.Name.LocalName switch
        {
            "solidFill" => Colors.ResolveChild(fill) ?? RgbColor.Black,
            "noFill" => RgbColor.Black.WithAlpha(0),
            "gradFill" => Colors.ResolveChild(fill.Element(Ns.A + "gsLst")?.Element(Ns.A + "gs")) ?? RgbColor.Black,
            _ => Colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "tx1"))),
        };
    }

    string? Typeface(XElement? font) =>
        font?.Str("typeface") is { Length: > 0 } t ? Colors.Theme.ResolveTypeface(t) is { Length: > 0 } r ? r : null : null;

    /// <summary>
    /// The font of text that no style names one for: Arial, not the theme's (measured with PowerPoint's PDF: LibreOffice's
    /// tdf165341, whose master has empty title and body styles, sets its title in Arial; so are a text box under a
    /// defaultTextStyle without a:latin and the levels a built-in title style leaves empty).
    /// </summary>
    const string UnnamedLatin = "Arial";

    /// <summary>
    /// What a Latin font naming the theme's East Asian font (+mn-ea, +mj-ea) stands for where the theme has none: the
    /// theme's font for the East Asian script of the run's language, else of its alternative language (measured with
    /// local/mixfonts-d: Latin letters of a run with altLang zh-CN and latin +mn-ea are drawn in 等线, and paragraph marks
    /// and line breaks so formatted count as 等线 in their lines); null without an East Asian language.
    /// </summary>
    string? LatinFromEastAsian(XElement? latin, string? language, string? alternative)
    {
        if (latin?.Str("typeface") is not ("+mn-ea" or "+mj-ea") || (Scripts.IsEastAsian(language) ? language : Scripts.IsEastAsian(alternative) ? alternative : null) is not { } tag)
            return null;
        return Colors.Theme.ScriptFonts.GetValueOrDefault((latin.Str("typeface") == "+mj-ea", Scripts.EastAsianScript(tag, null)));
    }

}

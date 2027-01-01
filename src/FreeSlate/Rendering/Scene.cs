using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Fonts;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Rendering;

/// <summary>
/// A page as it is drawn, from back to front, in points from its top left (catalog: engine.output): what a backend
/// writes as HTML (HtmlScene) and later draws as an image or writes as PDF. What is not broken down into items yet is
/// held as the HTML or SVG it is drawn as (MarkupItem).
/// </summary>
public sealed class PageScene
{
    /// <summary>The page's number (its HTML id is page-N).</summary>
    public required int Number { get; init; }

    /// <summary>The named @page of the page's paper size in the HTML, which printing keeps every page at.</summary>
    public required string Paper { get; init; }

    /// <summary>The size the page is drawn at: its paper's, or with the markup view's pane as wide as that reaches.</summary>
    public required double Width { get; init; }
    public required double Height { get; init; }

    /// <summary>
    /// For the markup view's pane: the page's own paper width, how much printing scales the page with its pane to fit
    /// the paper, and how far down (in CSS pixels) it then stands; null for a page without the pane.
    /// </summary>
    public (double PaperWidth, double Scale, double Offset)? Sheet { get; init; }

    /// <summary>The outlines the glyph ids of the scene's items name (in HTML the document's definitions).</summary>
    public GlyphCache? Glyphs { get; init; }

    /// <summary>
    /// Where the fonts are that text held as markup names (a chart's labels, a metafile's text): the fonts the page is laid
    /// out with, a program's or a file's own among them; the installed ones when null.
    /// </summary>
    public FontLocator? Fonts { get; init; }

    /// <summary>
    /// The picture of a screen: the points in one of its pixels, of which the places and sizes of its texts are whole numbers.
    /// Where a backend draws on just these pixels it hints their letters and sets them on whole ones, as Windows does. Null for a page.
    /// </summary>
    public double? Pixel { get; init; }

    /// <summary>What keeps the pictures the scene's items name (see Pictures) where the package they come from is closed.</summary>
    public object? Keeps { get; set; }

    /// <summary>
    /// Whether outlines repeat their dash patterns in their exact width, as Word does, rather than in whole pixels, as
    /// PowerPoint does (see SvgPaint.DashUnit).
    /// </summary>
    public bool ExactDashes { get; init; }

    /// <summary>
    /// Whether the page is drawn: a Word document draws its pages when they are asked for (IEditableDocument.Scene),
    /// giving them as scenes of their size without items until then.
    /// </summary>
    public bool Drawn { get; init; } = true;

    public List<SceneItem> Items { get; } = [];

    /// <summary>
    /// The entries of the document's outline that stand on the page, in reading order: a text's headings, a slide's title,
    /// the name of a sheet on its first page. A PDF shows them as its bookmarks.
    /// </summary>
    public List<OutlineEntry> Outline { get; } = [];

    /// <summary>The places of the page links lead to besides the bookmarks among its items: cells of a printed sheet.</summary>
    public List<BookmarkItem> Places { get; } = [];

    /// <summary>What knows the structure of the document the page is one of, whose parts its items name (see TagItem); null where nothing does.</summary>
    internal ITagSource? Tagged { get; init; }
}

/// <summary>An entry of a document's outline: its level, from 1, and where it stands on its page, in points from the top left.</summary>
public sealed record OutlineEntry(string Title, int Level, double X, double Y);

/// <summary>Something drawn on a page.</summary>
public abstract record SceneItem;

/// <summary>A scene item that holds items of its own (a box's, a group's, a canvas's), drawn within it.</summary>
public interface IHoldsItems
{
    List<SceneItem> Items { get; }
}

/// <summary>What is drawn as the HTML or SVG it was written as: the parts not broken down into items yet.</summary>
public sealed record MarkupItem(string Html) : SceneItem;

/// <summary>The page's own drawing surface, the page's size, with what is drawn on it.</summary>
public sealed record CanvasItem(double Width, double Height, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>What stands on a page of vertical text, turned a quarter clockwise about the page's top right corner.</summary>
public sealed record TurnedItem(double Width, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>A filled rectangle.</summary>
public sealed record RectItem(double X, double Y, double Width, double Height, RgbColor Color) : SceneItem;

/// <summary>A black rule as Word's device draws it: a line between columns, a bar tab, a note separator.</summary>
public sealed record RuleItem(double X, double Y, double Width, double Height) : SceneItem;

/// <summary>Items turned clockwise by an angle (degrees) about a point: a line of turned text.</summary>
public sealed record RotatedItem(double Angle, double PivotX, double PivotY, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>Items that link to a target (a hyperlink's text).</summary>
public sealed record LinkItem(string Target, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>What draws nothing: it is for backends that keep links apart from what is drawn, as a PDF does.</summary>
public abstract record LeadItem : SceneItem;

/// <summary>
/// An area that leads somewhere, in pixels of what it stands in: a line's part with a hyperlink as high as the line, a shape,
/// a cell. A link with a # in front leads to a place of the document (the name of a BookmarkItem or a PlaceItem, "slide-3").
/// </summary>
public sealed record LinkAreaItem(TextLink Link, double X, double Y, double Width, double Height) : LeadItem
{
    /// <summary>The text that leads there, which says what the area is for.</summary>
    internal string? Says { get; init; }
}

/// <summary>A place links lead to that stands in something of its own, in pixels of it: a bookmark in the text of a shape.</summary>
public sealed record PlaceItem(string Name, double X, double Y) : LeadItem;

/// <summary>A check box form field's square from its top left, crossed when checked, in 0.48 pt black lines.</summary>
public sealed record CheckBoxItem(double X, double Y, double Side, double Bottom, bool Checked) : SceneItem;

/// <summary>Items cut at a rectangle in points (a drawing in a table cell, at the cell's inside).</summary>
public sealed record ClipItem(double X, double Y, double Width, double Height, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>
/// A bitmap stretched over a rectangle in points: its pixels' red, green, blue and alpha bytes, row by row (the shading
/// and borders of a grouped text box, as Word's PDF holds them).
/// </summary>
public sealed record BitmapItem(double X, double Y, double Width, double Height, int PixelWidth, int PixelHeight, byte[] Rgba) : SceneItem;

/// <summary>
/// A box of the shared DrawingML renderer (slides and the drawings of Word documents), in CSS pixels: of its size where
/// it has one, placed by its transform where it has one, holding its items; in HTML a div of class sp with the box's own
/// attributes (the player's shape id, accessibility). A shape's box holds its canvas (SvgItem), then what stands over
/// it (a picture's media, text laid out flat).
/// </summary>
public sealed record BoxItem((double Width, double Height)? Size, Matrix? Transform, string Attributes, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>A drawing surface in CSS pixels, Width by Height, with what is drawn on it (a shape's geometry, a chart, a table).</summary>
public sealed record SvgItem(double Width, double Height, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>
/// The shapes of a group (DrawingML grpSp), in HTML a div of class grp with the group's own attributes; the group's effects
/// are among them (a filter, a transform) and given besides. A group whose effects draw it more than once holds a group for
/// each: its reflection (see MirroredBoxItem), its shadow and its glow, then its shapes themselves.
/// </summary>
public sealed record GroupBoxItem(string Attributes, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>The effects drawn on all of it together, or null.</summary>
    public EffectModel? Effects { get; init; }

    /// <summary>Where its shapes are drawn (a copy that casts a scaled or skewed shadow), in pixels; or null, where they stand.</summary>
    public Matrix? Transform { get; init; }
}

/// <summary>
/// The reflection of a group's shapes, in place of them (see SlideRenderer.Layers): its items turned, scaled and skewed by the
/// reflection's transform (in pixels), faded and blurred; it falls into Window, which in HTML fades it.
/// </summary>
public sealed record MirroredBoxItem(ReflectionModel Reflection, (double X, double Y, double W, double H) Window, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>
/// A path of a shape's geometry, its SVG path data in CSS pixels, filled and outlined as DrawingML gives it (no fill,
/// no outline where it has none); in HTML a path element with the attributes of its paint, whose gradients and
/// patterns are the shape's definitions.
/// </summary>
public sealed record ShapePathItem(string Data, Fill Fill, Outline? Outline, string Attributes) : SceneItem
{
    /// <summary>Attributes HTML writes before the path data (the id a copy refers to, a transform).</summary>
    public string Lead { get; init; } = "";

    /// <summary>The transform the lead attributes hold, in CSS pixels.</summary>
    public Matrix? Transform { get; init; }

    /// <summary>The effects the filter among its attributes draws (warped text's).</summary>
    public EffectModel? Effects { get; init; }

    /// <summary>
    /// Whether the outline's dash pattern runs on closed figures, as its attributes stroke it (SvgPaint.Stroke): round
    /// caps then start half a width back.
    /// </summary>
    public bool DashesClosed { get; init; }
}

/// <summary>
/// An ellipse of a shape (an oval line end), its center and radii in CSS pixels, turned by Angle degrees about its
/// center and filled as DrawingML gives it; in HTML an ellipse element with the attributes of its paint.
/// </summary>
public sealed record ShapeEllipseItem(double X, double Y, double RadiusX, double RadiusY, double Angle, Fill Fill, string Attributes) : SceneItem;

/// <summary>
/// The definitions (gradients, patterns, filters, clip paths) that the HTML of the items around it names by their ids;
/// other backends draw from the items themselves.
/// </summary>
public sealed record DefsItem(string Markup) : SceneItem;

/// <summary>
/// A rectangle of a drawing in CSS pixels (a highlight, an underline), filled and outlined as DrawingML gives it; in HTML
/// a rect element with the attributes of its paint (none where it takes its fill from a group around it).
/// </summary>
public sealed record ShapeRectItem(double X, double Y, double Width, double Height, Fill Fill, Outline? Outline, string Attributes) : SceneItem
{
    /// <summary>Whether it stands at the origin, which HTML then leaves out (a slide table's background).</summary>
    public bool AtOrigin { get; init; }
}

/// <summary>
/// A slide's background in CSS pixels: its fill over Width by Height; in HTML an SVG of class bg with the fill's
/// definitions and paint attributes.
/// </summary>
public sealed record BackgroundItem(double Width, double Height, Fill Fill, string Defs, string Paint) : SceneItem;

/// <summary>A picture stretched over a rectangle in CSS pixels (a picture in text); Source is a URI.</summary>
public sealed record ImageItem(string Source, double X, double Y, double Width, double Height) : SceneItem;

/// <summary>
/// A picture filling a path of a shape, stretched over a rectangle in CSS pixels (its crop and fill rectangle
/// applied) and cut at the path (SVG path data); in HTML an image clipped by the shape's definition named Clip, with
/// the attribute of its filter (recoloring, its effects) where it has one. Source is the picture as a URI.
/// </summary>
public sealed record PictureItem(string Source, double X, double Y, double Width, double Height, string ClipPath, string Clip, string Filter) : SceneItem;

/// <summary>
/// Office's sign over a picture of Width × Height CSS pixels that it cannot show: Word's with its Message (on white in a
/// 0.14 pt black frame, the broken-picture icon and the message in 1.2 pt Tahoma), PowerPoint's without one (on white
/// a grey frame, the 14 × 16 icon and "The picture can't be displayed." in 10.16-pixel Tahoma, see HtmlScene); in HTML
/// a div over the picture's box.
/// </summary>
public sealed record MissingPictureItem(double Width, double Height, string? Message) : SceneItem
{
    /// <summary>
    /// PowerPoint's: the frame's box in the item's coordinates where the picture is only moved on the slide, its edges
    /// rounded to the slide's pixels; null for the picture's own box (turned, flipped or scaled).
    /// </summary>
    public (double X, double Y, double Width, double Height)? Box { get; init; }

    /// <summary>PowerPoint's: where the message begins, from the frame's left edge (CSS pixels).</summary>
    public double TextLeft { get; init; } = 27.25;
}

/// <summary>
/// Items drawn through a projection of the page's plane (points): a homography, row by row (a b c, d e f, g h i), that takes a point
/// (x, y) to ((a x + b y + c) / w, (d x + e y + f) / w), w = g x + h y + i; the text of a text box tilted in space as its camera shows it
/// (see PageRenderer.TextBox). Backends that cannot project draw the affine transform nearest to it on the corners it was made from
/// (From, see Affine).
/// </summary>
public sealed record ProjectedItem(double[] Homography, (double X, double Y)[] From, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>Where the homography takes a point.</summary>
    public (double X, double Y) Map(double x, double y)
    {
        var h = Homography;
        var w = h[6] * x + h[7] * y + h[8];
        return ((h[0] * x + h[1] * y + h[2]) / w, (h[3] * x + h[4] * y + h[5]) / w);
    }

    /// <summary>
    /// The homography that takes four points to four others (each in order: corners of a rectangle to those of what shows), or null
    /// where they give none (three in a line).
    /// </summary>
    public static double[]? Through((double X, double Y)[] from, (double X, double Y)[] to)
    {
        // a x + b y + c − g x u − h y u = u and d x + e y + f − g x v − h y v = v for each pair, i = 1.
        var m = new double[8, 9];
        for (var k = 0; k < 4; k++)
        {
            var ((x, y), (u, v)) = (from[k], to[k]);
            double[] across = [x, y, 1, 0, 0, 0, -x * u, -y * u, u];
            double[] down = [0, 0, 0, x, y, 1, -x * v, -y * v, v];
            for (var c = 0; c < 9; c++)
                (m[2 * k, c], m[2 * k + 1, c]) = (across[c], down[c]);
        }
        for (var c = 0; c < 8; c++)
        {
            var pivot = c;
            for (var r = c + 1; r < 8; r++)
            {
                if (Math.Abs(m[r, c]) > Math.Abs(m[pivot, c]))
                    pivot = r;
            }
            if (Math.Abs(m[pivot, c]) < 1e-12)
                return null;
            for (var k = 0; k < 9; k++)
                (m[c, k], m[pivot, k]) = (m[pivot, k], m[c, k]);
            for (var r = 0; r < 8; r++)
            {
                if (r == c)
                    continue;
                var f = m[r, c] / m[c, c];
                for (var k = c; k < 9; k++)
                    m[r, k] -= f * m[c, k];
            }
        }
        var h = new double[9];
        for (var r = 0; r < 8; r++)
            h[r] = m[r, 8] / m[r, r];
        h[8] = 1;
        return h;
    }

    /// <summary>
    /// The affine transform nearest the projection on the corners it was made from (least squares): x' = A x + C y + E, y' = B x + D y +
    /// F, as SVG's matrix(A B C D E F) has it.
    /// </summary>
    public FreeSlate.Html.Matrix Affine()
    {
        // The normal equations of [x y 1] p = u over the corners, for x' and y' alike.
        var n = new double[3, 3];
        var (bu, bv) = (new double[3], new double[3]);
        foreach (var (x, y) in From)
        {
            double[] row = [x, y, 1];
            var (u, v) = Map(x, y);
            for (var i = 0; i < 3; i++)
            {
                for (var j = 0; j < 3; j++)
                    n[i, j] += row[i] * row[j];
                bu[i] += row[i] * u;
                bv[i] += row[i] * v;
            }
        }
        var (pu, pv) = (Solve(n, bu, [1, 0, 0]), Solve(n, bv, [0, 1, 0]));
        return new FreeSlate.Html.Matrix(pu[0], pv[0], pu[1], pv[1], pu[2], pv[2]);

        // By Cramer's rule; where the corners give no solution (they do not, being a rectangle's), the fallback.
        static double[] Solve(double[,] a, double[] b, double[] fallback)
        {
            static double Det(double[,] m) => m[0, 0] * (m[1, 1] * m[2, 2] - m[1, 2] * m[2, 1]) - m[0, 1] * (m[1, 0] * m[2, 2] - m[1, 2] * m[2, 0])
                + m[0, 2] * (m[1, 0] * m[2, 1] - m[1, 1] * m[2, 0]);
            var det = Det(a);
            if (Math.Abs(det) < 1e-12)
                return fallback;
            var result = new double[3];
            for (var c = 0; c < 3; c++)
            {
                var m = (double[,])a.Clone();
                for (var r = 0; r < 3; r++)
                    m[r, c] = b[r];
                result[c] = Det(m) / det;
            }
            return result;
        }
    }
}

/// <summary>Items drawn transformed (in CSS pixels): a scaled, skewed or flipped shadow's copy of its shape, turned text.</summary>
public sealed record TransformItem(Matrix Transform, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>The transform as HTML writes it, where that is not its matrix (an SVG translate or rotate).</summary>
    public string? Css { get; init; }

    /// <summary>Items turned clockwise by degrees about (x, y), written as an SVG rotate.</summary>
    public static TransformItem Rotation(double degrees, double x, double y, List<SceneItem> items) =>
        new(Matrix.Rotate(degrees, x, y), items)
        {
            Css = $"rotate({Units.Css(degrees)} {Units.Css(x)} {Units.Css(y)})",
        };
}

/// <summary>
/// Items of an SVG group with attributes not broken down yet (a clip to the front face inside a bevel, a 3D face's
/// light, the hooks by which animations build a shape's background apart from its text and text by paragraph, word or
/// letter, an isolated blend, the fill a run's text and decorations share).
/// </summary>
public sealed record SvgGroupItem(string Attributes, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>The transform its attributes hold (a block of text flipped back), for other backends.</summary>
    public Matrix? Transform { get; init; }

    /// <summary>The effects the filter among its attributes draws (a run of text's), for other backends.</summary>
    public EffectModel? Effects { get; init; }

    /// <summary>
    /// The color matrix the filter among its attributes applies (a 3D face's light): 4 rows of 5, the last column added
    /// in fractions of full intensity, for other backends.
    /// </summary>
    public double[]? ColorMatrix { get; init; }
}

/// <summary>Items inside markup not broken down yet (a shape's hyperlink, the hidden SVG that holds definitions).</summary>
public sealed record WrappedItem(string Before, List<SceneItem> Items, string After) : SceneItem, IHoldsItems;

/// <summary>A solid straight line.</summary>
public sealed record LineItem(double X1, double Y1, double X2, double Y2, double Width, RgbColor Color) : SceneItem;

/// <summary>The dashes of a dashed line, each stroked as a line of its own (see PageRenderer.Dashes).</summary>
public sealed record DashesItem(List<(double X1, double Y1, double X2, double Y2)> Dashes, double Width, RgbColor Color) : SceneItem;

/// <summary>A path filled and stroked, its data in points (an art border's shape).</summary>
public sealed record PathItem(string Data, RgbColor? Fill, RgbColor? Stroke, double StrokeWidth)
{
    /// <summary>How opaque the path is drawn, 1 wholly (an art border's motif's tints).</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>Whether its strokes join and end round (an art border's drawn motifs) rather than mitred and cut.</summary>
    public bool Round { get; init; }

    /// <summary>Whether figures within others are holes whatever their direction is (a drawing taken from a PDF page).</summary>
    public bool EvenOdd { get; init; }

    /// <summary>The lengths of its strokes' dashes and of the gaps between them, in points; empty for unbroken ones.</summary>
    public double[] Dashes { get; init; } = [];
}

/// <summary>Paths in points drawn together (the shapes of a basic art border).</summary>
public sealed record PathsItem(List<PathItem> Paths) : SceneItem;

/// <summary>One palette-indexed PNG tile and the rectangles in points where it is drawn (ECMA-376 art borders).</summary>
public sealed record ArtTileGroup(byte[] Png, List<(double X, double Y, double Width, double Height)> Places);

/// <summary>Repeated tile images drawn in points (ECMA-376 art page borders).</summary>
public sealed record TilesItem(List<ArtTileGroup> Groups) : SceneItem;

/// <summary>
/// Cubic curves in points stroked in a color: from the start through each curve's two control points to its end, the
/// next curve going on from there (a wavy underline).
/// </summary>
public sealed record CurveItem((double X, double Y) Start, List<((double X, double Y) First, (double X, double Y) Second, (double X, double Y) End)> Curves,
    double Width, RgbColor Color) : SceneItem;

/// <summary>The alternative text of a region of the page (a picture's description), for assistive technology.</summary>
public sealed record AltTextItem(string Text, double X, double Y, double Width, double Height) : SceneItem;

/// <summary>A bookmark's place on the page, which links go to.</summary>
public sealed record BookmarkItem(string Name, double X, double Y) : SceneItem;

/// <summary>
/// A row of a table in the body placed on the page (or the part of one a page break cuts), drawing nothing: for an editor that
/// changes the table by its rows, cells and lines. The table's block, the row of its model (hidden rows counted), where the grid's
/// lines stand (the middle of a line drawn on them), its top and bottom, points from the page's top left; what its height has beyond
/// its at-least height (w:trHeight: its top line and its cells' margins), whether it is a head row repeated at the top of a later
/// page, and which of its lines show: upright on each line of the grid, across over each grid column at its top and at its bottom.
/// </summary>
public sealed record TableRowItem(int Table, int Row, double[] Lines, double Top, double Bottom, double Extra, bool Repeated, bool[] Uprights, bool[] Over, bool[] Under)
    : SceneItem;

/// <summary>
/// A run of text set in its font by the backend (in HTML by the browser, which shapes it), its characters on the
/// baseline Y at their places from X (Positions: each UTF-16 unit's, a piece's end after them), in its color unless it
/// has a paint of its own; right-to-left text is set whole from its right end (X + Width), its spaces wider by
/// WordSpacing.
/// </summary>
public sealed record TextItem(string Text, double X, double[] Positions, double Y, FontData Font, double Size, RgbColor Color) : SceneItem
{
    /// <summary>
    /// The paint where it is not the color, as SVG attributes each after a space: outlined letters, gradient fills and
    /// text outlines (not broken down yet).
    /// </summary>
    public string? Paint { get; init; }

    /// <summary>Whether the text is bold, from a bold face or as the backend makes letters bold.</summary>
    public bool Bold { get; init; }

    /// <summary>Bold as Word draws it in a font without a bold face: the letters stroked in the color a 35th of the size wide.</summary>
    public bool StrokedBold { get; init; }

    public bool Italic { get; init; }

    /// <summary>
    /// Whether the text is italic in a font without an italic face: its upright letters lean by a third, as in the prints of Word
    /// and Excel (Lucida Sans Unicode, Impact and Gabriola at 12 and 72 pt), a browser's by 0.25.
    /// </summary>
    public bool Leaned => Italic && !Font.IsItalic;

    /// <summary>What such letters lean by: so much to the right a unit of height.</summary>
    internal const double Lean = 1 / 3d;

    /// <summary>The OpenType features the text turns on and off (off with a minus), which shaping applies.</summary>
    public IReadOnlyList<string> Features { get; init; } = [];

    /// <summary>The text's language, which shaping may follow.</summary>
    public string? Language { get; init; }

    /// <summary>How much wider than the font draws them the letters stand (w:w), about X.</summary>
    public double Scale { get; init; } = 1;

    public bool RightToLeft { get; init; }

    /// <summary>
    /// Whether right-to-left text stands where its positions say, each the left edge of a character, as left-to-right text
    /// does; else its font's advances place it from its right end. A browser places it by its font in both cases.
    /// </summary>
    public bool Placed { get; init; }

    /// <summary>The run's width from X.</summary>
    public double Width { get; init; }

    public double WordSpacing { get; init; }

    /// <summary>Whether right-to-left text joins the letters before and after it (a word over several runs).</summary>
    public bool JoinsBefore { get; init; }

    public bool JoinsAfter { get; init; }

    /// <summary>Whether the letters are outlined in the color (w:outline), filled white over a shadow, else hollow.</summary>
    public bool Hollow { get; init; }

    public bool Shadow { get; init; }
}

/// <summary>
/// Glyphs drawn from their outlines, in a font at a size from the point X on the baseline Y: filled in the color or
/// outlined in it (Hollow; filled white over a shadow), with a synthetic bold's stroke and a synthetic italic's slant
/// (see TextItem.Leaned), each glyph wider by Scale about its own origin.
/// </summary>
public sealed record GlyphsItem(FontData Font, double Size, double X, double Y, List<GlyphItem> Glyphs, RgbColor Color) : SceneItem
{
    public double Scale { get; init; } = 1;

    public bool Hollow { get; init; }

    public bool Shadow { get; init; }

    public bool SyntheticBold { get; init; }

    public bool SyntheticItalic { get; init; }
}

/// <summary>
/// A glyph of a GlyphsItem: its id in the font, the name of its outline in the document (in HTML its path's id, see
/// GlyphCache), its place from the run's origin in font units, and for an East Asian character turned upright in a
/// vertical line the x of its middle, which it turns a quarter counterclockwise about at the font's em middle.
/// </summary>
public readonly record struct GlyphItem(uint Id, string Outline, double X, double Y, double? TurnX = null);

/// <summary>
/// Text drawn invisibly over the glyphs drawn as outlines for it, its characters at theirs (see TextItem), for
/// selecting, searching and reading it.
/// </summary>
public sealed record HiddenTextItem(string Text, double X, double[] Positions, double Y, FontData Font, double Size) : SceneItem;

/// <summary>
/// The places of a laid out line, where a cursor stands and what a selection covers (not drawn): the paragraph (its
/// Block.Id, unique in its document; a slide paragraph's id in its PresentationDocument), the line's top and bottom, and
/// for each character the line shows its offset in the paragraph's text (Docx.ParagraphText, Pptx.SlideText) and the x
/// where it begins and ends in reading order (the end left of the start in right-to-left text), in the line's order; the
/// paragraph's last line ends with its mark, of no width (a slide's line that a line break ends, with the break). All the
/// characters of a field's result or a note's mark have the field's or the reference's offset; what the layout added (a
/// list number, a bullet, a hyphen of automatic hyphenation, an ellipsis) has none.
/// </summary>
public sealed record PlacesItem(int Block, double Top, double Bottom, int[] Offsets, double[] Starts, double[] Ends) : SceneItem
{
    /// <summary>
    /// For each place the formatting its character shows, which an editor's buttons go by: <see cref="Bold"/>,
    /// <see cref="Italic"/> and <see cref="Underlined"/> together; a mark or a break as the character before it.
    /// </summary>
    public byte[] Formats { get; init; } = [];

    public const byte Bold = 1, Italic = 2, Underlined = 4;

    /// <summary>The bottom the line would have at single spacing, to which a text of a slide reaches that ends with it; 0 where nobody asks for it.</summary>
    public double SingleBottom { get; init; }

    /// <summary>
    /// For the places of drawings in the line (by their index), the drawing's box as the page shows it, in the line's units
    /// (as Top and Bottom, the starts and ends): a picture's own, which the line's height and the character's width need not
    /// be. None for other characters.
    /// </summary>
    public IReadOnlyDictionary<int, (double Left, double Top, double Right, double Bottom)> Boxes { get; init; } =
        new Dictionary<int, (double, double, double, double)>();

    /// <summary>
    /// For the boxes of drawings that show turned in their plane or tilted in space (by their index, as Boxes): the outline they show,
    /// its corners in the line's units (as Boxes), which a click on the drawing hits rather than its box. None for drawings standing
    /// straight and flat.
    /// </summary>
    public IReadOnlyDictionary<int, (double X, double Y)[]> Outlines { get; init; } = new Dictionary<int, (double X, double Y)[]>();

    /// <summary>
    /// Whether these are the places of a floating drawing rather than a line's: its one place, the offset of its anchor's character
    /// in its paragraph, over its box (in Boxes too), which a click on the drawing hits; behind the text (<see cref="Behind"/>) or not.
    /// </summary>
    public bool Floating { get; init; }

    public bool Behind { get; init; }
}

/// <summary>
/// Characters drawn invisibly in points, stretched over Width from X on the baseline Y at the font size Size, for
/// selecting and searching them (an equation's).
/// </summary>
public sealed record HiddenSpanItem(string Text, double X, double Y, double Size, double Width) : SceneItem;

/// <summary>
/// A glyph of an equation in points: the glyph Glyph of Font at Size, its origin at (X, Y) on its baseline, in its color.
/// HTML sets it as text in its font where it stands for a character (Character; a script form is the font's ssty
/// alternate of ScriptLevel), else as the outline the page's definitions hold under Id.
/// </summary>
public sealed record MathGlyphItem(FontData Font, uint Glyph, double Size, double X, double Y, RgbColor Color) : SceneItem
{
    public string? Character { get; init; }
    public int ScriptLevel { get; init; }
    public string? Id { get; init; }

    /// <summary>The character an outline shows (a stretched bracket's), for formats whose readers search and copy text; null for a sign's further parts.</summary>
    public string? Text { get; init; }
}

/// <summary>
/// A run of glyphs drawn from their outlines in CSS pixels (slide text): from its origin (X, Y) on the baseline the glyphs
/// at their places in font units, Scale pixels a unit, filled in Color, or with Paint over PaintBox (a gradient, a pattern
/// or a picture spanning the line), outlined where it has an outline. In HTML a group of uses of the glyph outlines the
/// page's definitions hold, with the attributes of its fill (none where a group around it has them) and of its outline
/// in font units; a painted run is a rectangle of its paint masked by the glyphs (the mask Mask among the definitions).
/// </summary>
public sealed record GlyphRunItem(FontData Font, double X, double Y, double Scale, List<RunGlyph> Glyphs, RgbColor Color) : SceneItem
{
    /// <summary>The characters the glyphs show, for formats whose readers search and copy text.</summary>
    public string? Text { get; init; }
    public string FillAttributes { get; init; } = "";
    public Outline? Outline { get; init; }
    public string StrokeAttributes { get; init; } = "";
    public Fill? Paint { get; init; }
    public (double X, double Y, double Width, double Height) PaintBox { get; init; }
    public string PaintAttributes { get; init; } = "";
    public string? Mask { get; init; }

    /// <summary>Whether the outlines imitate a bold or an italic face the font does not have (see FontData.Outline).</summary>
    public bool Bold { get; init; }

    public bool Italic { get; init; }
}

/// <summary>
/// A glyph of a GlyphRunItem: its outline's id among the page's definitions, the font's glyph and its place in font units
/// from the run's origin; Stretch the factor of equalized character height (its ink from the baseline to the font's
/// ascent, the place then where its outline's origin lands).
/// </summary>
public readonly record struct RunGlyph(string Id, uint Glyph, double X, double Y, double? Stretch = null)
{
    /// <summary>The place in the run's text where the characters begin that the glyph stands for.</summary>
    public int Cluster { get; init; }
}

/// <summary>
/// Slide text set by the backend in CSS pixels: its characters on the baseline Y at their places (Positions, one per
/// UTF-16 unit; right-to-left text whole from its right end, Positions[0] + Width), in Font at Size, in its color (its
/// underline and strikethrough drawn beside it, see TextRenderer.Decorations); Hidden where outlines draw it
/// (GlyphRunItem) and it stays for selecting and searching only. In HTML an SVG text element, its x attribute Placement,
/// its paint, style and filter Attributes.
/// </summary>
public sealed record SvgTextItem(string Text, double[] Positions, double Y, FontData Font, double Size, RgbColor Color) : SceneItem
{
    public bool Hidden { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }

    /// <summary>
    /// Whether the font has no italic face and its upright letters are leaned instead, by as much as Office leans them (see
    /// GlyphOutlines.Draw); a browser leans them by 0.25.
    /// </summary>
    public bool Leaned { get; init; }

    /// <summary>
    /// Whether the font has no bold face and its regular letters are drawn a pixel wider to the right instead, as high as they are, which
    /// is how PowerPoint makes up the bold of a slide's small text (measured in its pictures of 1280 pixels, pixel by pixel: Lucida Sans
    /// Unicode, Lucida Console, Segoe UI Light, Calibri Light, Century and 20 more families at 14 and 20 points); a browser thickens them all round
    /// and blurs them.
    /// </summary>
    public bool Thickened { get; init; }

    public bool RightToLeft { get; init; }
    public double Width { get; init; }
    public bool Kerning { get; init; } = true;
    public EffectModel? Effects { get; init; }
    public string Placement { get; init; } = "";
    public string Attributes { get; init; } = "";
}

/// <summary>A short text in its font and color ending at the point X on the baseline Y: a line number.</summary>
public sealed record LabelItem(string Text, double X, double Y, FontData Font, double Size, RgbColor Color, bool Bold, bool Italic) : SceneItem;

/// <summary>Items drawn from a point, turned a quarter counterclockwise about it: text set across a vertical line.</summary>
public sealed record AcrossItem(double X, double Y, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>Items drawn but neither selected nor read as text: the copies of a text that emboss, imprint and shadow lay behind it.</summary>
public sealed record DecorationItem(List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>
/// Items drawn with the effects of a DrawingML effect list (blur, soft edges, inner shadows, glow and shadow, as Effects
/// gives them; a shadow copy's, see SvgEffects.Shadow, only its shadow), in HTML through the filter of the page's
/// definitions named Filter.
/// </summary>
public sealed record FilterItem(string Filter, EffectModel Effects, List<SceneItem> Items) : SceneItem, IHoldsItems;

/// <summary>
/// Items drawn first with the outer effects of a DrawingML effect list (glow and shadow, see FilterItem), then as they
/// are over them: in HTML a copy of the group named Id through the filter Filter, which so stands in the page once
/// (text's glow and shadow).
/// </summary>
public sealed record FilterCopyItem(string Id, string Filter, EffectModel Effects, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>Whether the copy refers to the one item itself, which carries the id (see ShapePathItem.Lead), not to a group.</summary>
    public bool Bare { get; init; }
}

/// <summary>
/// Items over their reflection (a:reflection): behind them (measured: also where a shadow of theirs lies between) a copy of
/// them turned, scaled and skewed by the reflection's transform (in pixels), faded and blurred, in HTML by the page's
/// definitions numbered with the reflection (see SvgEffects.ReflectionOf).
/// </summary>
public sealed record ReflectionItem(ReflectionModel Reflection, List<SceneItem> Items) : SceneItem, IHoldsItems
{
    /// <summary>What is reflected, where that is not the items as they stand: those of a lit shape without the light on them.</summary>
    public List<SceneItem>? Reflected { get; init; }
}

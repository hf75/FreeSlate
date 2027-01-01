using FreeSlate.Html;

namespace FreeSlate.Rendering;

/// <summary>
/// Where a frame that is only moved, turned by quarters or mirrored stands on a slide's pixels: a place x along its rows lies on a whole pixel where
/// x + <paramref name="X"/> is whole, a place y down where y + <paramref name="Y"/> is. <paramref name="OnSide"/>: its rows are the slide's columns.
/// </summary>
public readonly record struct FramePlace(double X, double Y, bool OnSide = false)
{
    /// <summary>
    /// Where a picture that fills a frame fills the whole pixels the frame takes, each of its edges rounded, as PowerPoint draws it: as how many pixels one of
    /// the slide's counts, which is 1 but on a slide whose width is no whole number of them (PixelGrid.Text, across and down); else 0 (measured with pictures of three
    /// resolutions, as they are, cropped and as a shape's fill, each at 32 places and sizes in eighths of a pixel, and with 24 on slides of three such sizes).
    /// </summary>
    public double Boxed { get; init; }

    /// <summary>The whole pixels a frame this wide and high takes, as where they begin in it and how many they are; the frame itself where it is not Boxed.</summary>
    public (double X, double Y, double W, double H) Box(double width, double height)
    {
        var pixels = Boxed;
        (double From, double Size) Side(double at, double size)
        {
            var from = Math.Floor(at * pixels + 0.5);
            return (from - at, Math.Max(1, Math.Floor((at + size) * pixels + 0.5) - from));
        }
        if (pixels == 0)
            return (0, 0, width, height);
        var (across, down) = (Side(X, width), Side(Y, height));
        return (across.From, down.From, across.Size, down.Size);
    }

    /// <summary>The place of a frame with this transform in this one; null where it slopes or is scaled.</summary>
    public FramePlace? Of(Matrix m)
    {
        static bool One(double v) => Math.Abs(Math.Abs(v) - 1) < 1e-9;
        static bool None(double v) => Math.Abs(v) < 1e-9;
        if (One(m.A) && One(m.D) && None(m.B) && None(m.C))
            return new FramePlace(Math.Sign(m.A) * (X + m.E), Math.Sign(m.D) * (Y + m.F), OnSide);
        if (One(m.B) && One(m.C) && None(m.A) && None(m.D))
            return new FramePlace(Math.Sign(m.B) * (Y + m.F), Math.Sign(m.C) * (X + m.E), !OnSide);
        return null;
    }
}

/// <summary>
/// The device pixels a slide is drawn on, as how many of them a CSS pixel covers along each axis (catalog:
/// engine.output): (1, 1) draws slides at their own size; any other grid scales them to it, as PowerPoint draws a
/// slide whose size is no whole number of pixels at its rounded size (shapes 1 across and (h / H)(W / w) down; see
/// PptxConverter.ToHtml). Outlines and rectangles keep their places on the slide's own pixels and are then drawn where
/// PowerPoint's antialiasing samples the device's (SampledX, SampledY); text snaps to the device's pixels. Text and
/// tables are scaled by <paramref name="Text"/> on top, about the slide's corner: PowerPoint maps them by w / W across
/// and h / H down, which is the shapes' mapping scaled by w / W (measured with probe decks of one-cell tables at three
/// such sizes: every border as predicted). The letters in both, and the lines under and through them, stand <paramref name="Letters"/> further down:
/// with W and H rounded to sixths of a pixel, PowerPoint's own units, it maps them by w / W across and (h / H)²(W / w) down (measured with text
/// boxes and cells at eleven sizes, large letters in steps of a hundredth of a pixel, the rows small ones and underlines go to: all scales to 0.00002).
/// </summary>
/// <param name="Picture">Whether the slide is drawn for comparing it with PowerPoint's own picture of it, which shows two things otherwise than
/// they are at any other size: metafiles lie on whole pixels, one fewer than their box has (Metafiles.PixelBox.Seen), and letters have a whole number of
/// pixels an em (measured with two fonts at 130 sizes from 30 to 120 pixels, each from half a pixel below it on, whatever fills or outlines them).</param>
public readonly record struct PixelGrid(double X, double Y, double Text = 1, double Letters = 1, bool Picture = false)
{
    /// <summary>The slide's own pixels.</summary>
    public static PixelGrid Css { get; } = new(1, 1);

    /// <summary>Pixels so small that nothing stands beside its place.</summary>
    internal static PixelGrid Fine { get; } = new(1 << 20, 1 << 20);

    public bool IsCss => X == 1 && Y == 1 && Text == 1 && Letters == 1;

    /// <summary>The pixels text stands on (see Text and Letters).</summary>
    public PixelGrid OfText => new(X * Text, Y * Text * Letters);

    /// <summary>The pixels the borders of tables stand on (see Text).</summary>
    public PixelGrid OfTables => new(X * Text, Y * Text);

    /// <summary>The pixels as a frame sees them that is turned on its side.</summary>
    internal PixelGrid Turned => this with { X = Y, Y = X };

    /// <summary>An x (CSS pixels) rounded by <paramref name="round"/> on the grid's pixels, in CSS pixels.</summary>
    public double OnX(double x, Func<double, double> round) => round(x * X) / X;

    /// <summary>A y (CSS pixels) rounded by <paramref name="round"/> on the grid's pixels, in CSS pixels.</summary>
    public double OnY(double y, Func<double, double> round) => round(y * Y) / Y;

    /// <summary>
    /// A band of <paramref name="width"/> about <paramref name="center"/> across (CSS pixels, placed on the slide's own
    /// pixels) where PowerPoint draws it on the grid's: its start moved on to the next of its antialiasing samples there,
    /// an eighth's left along a row; returns the band's center.
    /// </summary>
    public double SampledX(double center, double width = 0) => X is 1 or 0 ? center : Math.Ceiling((center - width / 2) * X * 8 - 1e-9) / 8 / X + width / 2;

    /// <summary>A band down (see SampledX), its start moved on to the next quarter's top of a pixel.</summary>
    public double SampledY(double center, double width = 0) => Y is 1 or 0 ? center : Math.Ceiling((center - width / 2) * Y * 4 - 1e-9) / 4 / Y + width / 2;
}

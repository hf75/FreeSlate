using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>Where a text stands in its room.</summary>
public enum TextAnchor
{
    Top,
    Middle,
    Bottom,
}

/// <summary>What happens where a text and its shape do not fit each other.</summary>
public enum TextFitting
{
    /// <summary>Nothing: the text runs over.</summary>
    None,
    /// <summary>The letters and the space between the lines get smaller.</summary>
    ShrinkText,
    /// <summary>The shape gets as high as its text.</summary>
    ResizeShape,
}

/// <summary>Which way the lines of a text run (ECMA-376 Part 1, 20.1.10.83).</summary>
public enum TextWay
{
    Horizontal,
    /// <summary>Turned by a quarter clockwise: the lines run down.</summary>
    Down,
    /// <summary>Turned by three quarters: the lines run up.</summary>
    Up,
    /// <summary>One letter beneath the other.</summary>
    Stacked,
    /// <summary>One letter beneath the other, the lines from right to left.</summary>
    StackedFromRight,
    /// <summary>As East Asian text runs down: its letters stand upright, others are turned.</summary>
    EastAsian,
    /// <summary>The same with the lines from left to right.</summary>
    Mongolian,
}

/// <summary>
/// The room the text of a shape has (catalog: text.body): its margins, where the text stands in it, whether text and shape are fitted to each other, columns, direction and wrapping. What the shape does not say itself is
/// read from the places of its layout and master; what is given here, it says itself.
/// </summary>
public sealed class TextRoom
{
    readonly SlideShape shape;

    internal TextRoom(SlideShape shape) => this.shape = shape;

    static readonly string[] Ways = ["horz", "vert", "vert270", "wordArtVert", "wordArtVertRtl", "eaVert", "mongolianVert"], Fittings = ["noAutofit", "normAutofit", "spAutoFit"];

    IEnumerable<XElement> Said => shape.Chain.Prepend(shape.Element).Select(e => e.Element(Ns.P + "txBody")?.Element(Ns.A + "bodyPr")).OfType<XElement>();

    string? Say(string name) => Said.Select(e => (string?)e.Attribute(name)).FirstOrDefault(v => v != null);

    double Points(string name, double usual) => long.TryParse(Say(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value / 12700.0 : usual;

    void Set(string name, string? value) => shape.ChangeRoom(frame => frame.SetAttributeValue(name, value));

    static string Emu(double points)
    {
        if (!(points is >= -169000 and <= 169000))
            throw new ArgumentOutOfRangeException(nameof(points), points, "A length of up to 169000 points.");
        return ((long)Math.Round(points * 12700)).ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>The margins between the shape's box and the text, in points; a new shape has 7.2 at the sides, 3.6 above and below.</summary>
    public (double Left, double Top, double Right, double Bottom) Margins
    {
        get => (Points("lIns", 7.2), Points("tIns", 3.6), Points("rIns", 7.2), Points("bIns", 3.6));
        set
        {
            var (left, top, right, bottom) = (Emu(value.Left), Emu(value.Top), Emu(value.Right), Emu(value.Bottom));
            shape.ChangeRoom(frame =>
            {
                frame.SetAttributeValue("lIns", left);
                frame.SetAttributeValue("tIns", top);
                frame.SetAttributeValue("rIns", right);
                frame.SetAttributeValue("bIns", bottom);
            });
        }
    }

    /// <summary>Whether the text stands at the top, in the middle or at the bottom.</summary>
    public TextAnchor Anchor
    {
        get => Say("anchor") switch { "ctr" => TextAnchor.Middle, "b" => TextAnchor.Bottom, _ => TextAnchor.Top };
        set => Set("anchor", value switch { TextAnchor.Middle => "ctr", TextAnchor.Bottom => "b", _ => "t" });
    }

    /// <summary>Whether the text as a whole stands in the middle between left and right, its lines aligned with one another.</summary>
    public bool Centered
    {
        get => Say("anchorCtr") is "1" or "true";
        set => Set("anchorCtr", value ? "1" : "0");
    }

    /// <summary>Whether lines are broken at the room's edge; else each paragraph is one line.</summary>
    public bool Wraps
    {
        get => Say("wrap") != "none";
        set => Set("wrap", value ? "square" : "none");
    }

    /// <summary>What happens where the text does not fit into the shape. A text shrunk or a shape made as high as its text is so when this is set, and stays so with every change.</summary>
    public TextFitting Fitting
    {
        get => Said.Select(e => e.Elements().FirstOrDefault(c => Fittings.Contains(c.Name.LocalName))).FirstOrDefault(e => e != null) is { } said ? (TextFitting)Array.IndexOf(Fittings, said.Name.LocalName) : TextFitting.None;
        set => shape.ChangeRoom(frame =>
        {
            frame.Elements().Where(e => Fittings.Contains(e.Name.LocalName)).Remove();
            Dml.Put(frame, new XElement(Ns.A + Fittings[(int)value]), Dml.BodyOrder);
        });
    }

    /// <summary>In how many columns the text runs, 1 to 16.</summary>
    public int Columns
    {
        get => int.TryParse(Say("numCol"), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? Math.Clamp(value, 1, 16) : 1;
        set
        {
            if (value is < 1 or > 16)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A text has 1 to 16 columns.");
            Set("numCol", value.ToString(CultureInfo.InvariantCulture));
        }
    }

    /// <summary>The space between two columns in points.</summary>
    public double ColumnSpace
    {
        get => Points("spcCol", 0);
        set
        {
            if (!(value >= 0))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The space is not less than none.");
            Set("spcCol", Emu(value));
        }
    }

    /// <summary>Which way the lines run.</summary>
    public TextWay Way
    {
        get => (TextWay)Math.Max(0, Array.IndexOf(Ways, Say("vert")));
        set => Set("vert", Ways[(int)value]);
    }

    /// <summary>
    /// The way the text is bent, by the name files give it (ECMA-376 Part 1, 20.1.10.76): textArchUp, textWave1, textInflate and so on; null for a text that is not bent. A bent one is stretched over the whole shape.
    /// </summary>
    public string? Warp
    {
        get => Said.Select(e => e.Element(Ns.A + "prstTxWarp")).FirstOrDefault(e => e != null)?.Str("prst") is { } name && name != "textNoShape" ? name : null;
        set => shape.ChangeRoom(frame =>
        {
            if (value != null && value != "textNoShape" && Pptx.TextWarp.Definition(value) == null)
                throw new ArgumentException($"No text is bent as '{value}'.", nameof(value));
            frame.Elements(Ns.A + "prstTxWarp").Remove();
            if (value != null || Warp != null)
                Dml.Put(frame, new XElement(Ns.A + "prstTxWarp", new XAttribute("prst", value ?? "textNoShape"), new XElement(Ns.A + "avLst")), Dml.BodyOrder);
        });
    }

    /// <summary>How the letters stand in space: their depth, bevels, camera and light; null for flat ones, and to make them flat.</summary>
    public ShapeSolid? Solid
    {
        get => ShapeSolid.Read(Said.FirstOrDefault(e => e.Element(Ns.A + "scene3d") != null || e.Element(Ns.A + "sp3d") != null));
        set => shape.ChangeRoom(frame => ShapeSolid.Write(frame, value, Said.Skip(1).Any(e => e.Element(Ns.A + "sp3d") != null), Dml.BodyOrder));
    }
}

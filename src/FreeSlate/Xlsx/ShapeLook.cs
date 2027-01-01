using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>How a line is broken.</summary>
public enum LineDash
{
    Solid,
    /// <summary>Round dots.</summary>
    RoundDot,
    SquareDot,
    Dash,
    DashDot,
    LongDash,
    LongDashDot,
    LongDashDotDot,
}

/// <summary>The fill and the line of a shape, a picture or a piece of a chart. A color of null is one the object's style gives.</summary>
public sealed partial class ShapeLook
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly string[] Order = ["xfrm", "custGeom", "prstGeom", "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];
    static readonly string[] LineOrder = ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];
    static readonly string[] Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    readonly Func<XElement?> owner, said;
    readonly Func<XElement> made;
    readonly Action<Action> change;
    readonly int usualWidth;
    readonly string[] order, pieces;

    internal ShapeLook(Func<XElement> owner, string name, Action<Action> change, int usualWidth, string[] order)
    {
        (this.owner, this.change, this.usualWidth, this.order, pieces) = (owner, change, usualWidth, order, Order);
        said = () => owner().Elements().FirstOrDefault(e => e.Name.LocalName == name);
        made = () => SheetSections.Child(owner(), name, order);
    }

    /// <summary>The look of letters, whose properties name the line before the fill.</summary>
    /// <param name="said">What they say of themselves (a:rPr).</param>
    /// <param name="made">The same while they are changed.</param>
    internal ShapeLook(Func<XElement?> said, Func<XElement> made, Action<Action> change) =>
        (owner, this.said, this.made, this.change, usualWidth, order, pieces) = (() => null, said, made, change, 9525, [], Shapes.Dml.LetterOrder);

    XElement? Properties => said();

    XElement Made => made();

    static XElement? FillOf(XElement? parent) => parent?.Elements().FirstOrDefault(e => Fills.Contains(e.Name.LocalName));

    XElement? Line => Properties?.Element(A + "ln");

    /// <summary>A picture has a fill and a line only where it says so; other objects have those of their style.</summary>
    bool IsPicture => owner()?.Name.LocalName == "pic";

    /// <summary>Whether what an object of a slide stands on, its style and its places in the layout and the master, gives it a fill and a line.</summary>
    internal Func<(bool Filled, bool Lined)>? Below { get; init; }

    bool FilledBelow => Below is { } below ? below().Filled : !IsPicture;

    bool LinedBelow => Below is { } below ? below().Lined : !IsPicture;

    /// <summary>The color of the fill; null where the object's style gives it, or for a gradient, a pattern or a picture.</summary>
    public StyleColor? Fill
    {
        get => FillOf(Properties) is { Name.LocalName: "solidFill" } solid ? ShapeColors.Read(solid) : null;
        set => change(() => Set(Made, value is { } color ? ShapeColors.Fill(color) : null, pieces));
    }

    /// <summary>Whether the object has a fill. A fill taken away leaves what lies beneath to be seen.</summary>
    public bool Filled
    {
        get => FillOf(Properties) is { } fill ? fill.Name.LocalName != "noFill" : FilledBelow;
        set
        {
            if (value != Filled)
                // The color PowerPoint gives a fill turned on that nothing else gives one (measured).
                change(() => Set(Made, !value ? new XElement(A + "noFill") : FilledBelow ? null : ShapeColors.Fill(StyleColor.FromRgb(IsPicture ? 0xFFFFFFu : 0xBBE0E3u)), pieces));
        }
    }

    /// <summary>The color of the line; null where the object's style gives it.</summary>
    public StyleColor? LineColor
    {
        get => FillOf(Line) is { Name.LocalName: "solidFill" } solid ? ShapeColors.Read(solid) : null;
        set => change(() =>
        {
            Set(Stroke(), value is { } color ? ShapeColors.Fill(color) : null, LineOrder);
            Contour();
        });
    }

    /// <summary>Whether the object has a line around it.</summary>
    public bool Lined
    {
        get => FillOf(Line) is { } fill ? fill.Name.LocalName != "noFill" : LinedBelow;
        set
        {
            if (value == Lined)
                return;
            change(() =>
            {
                Set(Stroke(), !value ? new XElement(A + "noFill") : LinedBelow ? null : ShapeColors.Fill(StyleColor.FromRgb(0)), LineOrder);
                Contour();
            });
        }
    }

    /// <summary>The width of the line in points.</summary>
    public double LineWidth
    {
        get => (SheetSections.Number(Line, "w") ?? usualWidth) / 12700;
        set
        {
            if (!(value is >= 0 and <= 1584))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A line is 0 to 1584 points wide.");
            change(() =>
            {
                Stroke(seen: true).SetAttributeValue("w", ((long)Math.Round(value * 12700)).ToString(CultureInfo.InvariantCulture));
                Contour();
            });
        }
    }

    static readonly string[] Dashes = ["solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash", "lgDashDot", "lgDashDotDot"];

    public LineDash LineDash
    {
        get => (string?)Line?.Element(A + "prstDash")?.Attribute("val") is { } text ? text switch { "dot" => LineDash.SquareDot, "sysDashDot" => LineDash.DashDot, "sysDashDotDot" => LineDash.LongDashDotDot, _ => (LineDash)Math.Max(0, Array.IndexOf(Dashes, text)) } : LineDash.Solid;
        set => change(() =>
        {
            var line = Stroke(seen: true);
            line.Elements(A + "custDash").Remove();
            if (value == LineDash.Solid)
                line.Elements(A + "prstDash").Remove();
            else
                SheetSections.Child(line, "prstDash", LineOrder).SetAttributeValue("val", Dashes[(int)value]);
        });
    }

    /// <summary>A body in three dimensions, as the walls and the columns of a chart are, has its line for a contour, too.</summary>
    void Contour()
    {
        if (Properties?.Element(A + "sp3d") is not { } body)
            return;
        body.Attributes("contourW").Remove();
        body.Elements(A + "contourClr").Remove();
        if (FillOf(Line) is not { Name.LocalName: "solidFill" } solid || solid.Elements().FirstOrDefault() is not { } color)
            return;
        body.SetAttributeValue("contourW", (string?)Line!.Attribute("w") ?? usualWidth.ToString(CultureInfo.InvariantCulture));
        var contour = new XElement(A + "contourClr", new XElement(color));
        if (body.Element(A + "extLst") is { } more)
            more.AddBeforeSelf(contour);
        else
            body.Add(contour);
    }

    /// <summary>The element of the line, made where there is none.</summary>
    /// <param name="seen">Whether the line gets a width, a dash or an end: on a slide it has the text's color then where nothing else gives it one, as in PowerPoint.</param>
    XElement Stroke(bool seen = false)
    {
        var properties = Made;
        var line = properties.Element(A + "ln");
        if (line == null)
        {
            line = new XElement(A + "ln");
            var before = properties.Elements().LastOrDefault(e => Array.IndexOf(pieces, e.Name.LocalName) is >= 0 and var at && at < Array.IndexOf(pieces, "ln"));
            if (before != null)
                before.AddAfterSelf(line);
            else
                properties.AddFirst(line);
        }
        if (seen && Below is { } below && FillOf(line) == null && !below().Lined)
            Set(line, ShapeColors.Fill(StyleColor.FromTheme(1)), LineOrder);
        return line;
    }

    static void Set(XElement parent, XElement? fill, string[] order)
    {
        FillOf(parent)?.Remove();
        if (fill == null)
            return;
        var rank = Array.IndexOf(order, fill.Name.LocalName);
        if (parent.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is >= 0 and var at && at < rank) is { } before)
            before.AddAfterSelf(fill);
        else
            parent.AddFirst(fill);
    }
}

/// <summary>The colors of drawings (ECMA-376 Part 1, 20.1.2.3) as those of cells.</summary>
static class ShapeColors
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The theme's colors by the numbers cells give them, as drawings on a sheet name them.</summary>
    static readonly string[] Theme = ["bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    public static XElement Fill(StyleColor color) => new(A + "solidFill", Color(color));

    public static XElement Color(StyleColor color)
    {
        static XElement Part(string name, double value) => new(A + name, new XAttribute("val", ((long)Math.Round(value * 100000)).ToString(CultureInfo.InvariantCulture)));
        switch (color.Kind)
        {
            case ColorKind.Theme:
                // A tint is what a drawing says as the luminance's part and what is added to it.
                var tint = Math.Round(color.Tint, 2);
                return new XElement(A + "schemeClr", new XAttribute("val", Theme[color.Index]), tint > 0 ? new[] { Part("lumMod", 1 - tint), Part("lumOff", tint) } : tint < 0 ? [Part("lumMod", 1 + tint)] : null);
            case ColorKind.Rgb:
                return new XElement(A + "srgbClr", new XAttribute("val", (color.Argb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture)));
            case ColorKind.Indexed:
                return new XElement(A + "srgbClr", new XAttribute("val", ((color.Index < 64 ? Palette.Default[color.Index] : color.Index == 65 ? 0xFFFFFF : 0) & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture)));
            default:
                return new XElement(A + "schemeClr", new XAttribute("val", "tx1"));
        }
    }

    public static StyleColor? Read(XElement fill)
    {
        var color = fill.Elements().FirstOrDefault();
        var value = (string?)color?.Attribute("val") ?? "";
        double Part(string name, double usual) => (SheetSections.Number(color!.Element(A + name), "val") ?? usual * 100000) / 100000;
        switch (color?.Name.LocalName)
        {
            case "srgbClr" when uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb):
                return StyleColor.FromRgb(rgb);
            case "sysClr" when uint.TryParse((string?)color.Attribute("lastClr"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var last):
                return StyleColor.FromRgb(last);
            case "schemeClr":
                var index = Array.IndexOf(Theme, value switch { "lt1" => "bg1", "dk1" => "tx1", "lt2" => "bg2", "dk2" => "tx2", _ => value });
                if (index < 0)
                    return null;
                var (part, more) = (Part("lumMod", 1), Part("lumOff", 0));
                return StyleColor.FromTheme(index, more > 0 ? Math.Clamp(more, 0, 1) : Math.Clamp(part - 1, -1, 0));
            default:
                return null;
        }
    }
}

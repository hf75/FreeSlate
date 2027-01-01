using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>Reading and writing the markup of drawings (ECMA-376 Part 1, 20.1 and 21.1).</summary>
static class Dml
{
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
    public static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    /// <summary>The children of the properties of a shape in their order.</summary>
    public static readonly string[] ShapeOrder =
        ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];

    /// <summary>The children of the properties of letters in their order.</summary>
    public static readonly string[] LetterOrder =
        ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"];

    /// <summary>The children of a text's properties in their order.</summary>
    public static readonly string[] BodyOrder = ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"];

    /// <summary>The children of a line in their order.</summary>
    public static readonly string[] LineOrder = ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];

    /// <summary>The children of a list of effects in their order.</summary>
    public static readonly string[] EffectOrder = ["blur", "fillOverlay", "glow", "innerShdw", "outerShdw", "prstShdw", "reflection", "softEdge"];

    static readonly string[] Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    public static bool IsFill(XElement element) => Fills.Contains(element.Name.LocalName);

    public static XElement? Fill(XElement? parent) => parent?.Elements().FirstOrDefault(IsFill);

    public static bool IsColor(XElement element) => element.Name.LocalName is "srgbClr" or "schemeClr" or "sysClr" or "prstClr" or "hslClr" or "scrgbClr";

    public static XElement? Color(XElement? parent) => parent?.Elements().FirstOrDefault(IsColor);

    public static string Text(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);

    public static double? Number(XElement? element, string name) => SheetSections.Number(element, name);

    public static double Number(XElement? element, string name, double usual) => SheetSections.Number(element, name) ?? usual;

    /// <summary>Puts a child at the place the order gives it, in place of one of the same name.</summary>
    public static XElement Put(XElement parent, XElement child, string[] order)
    {
        parent.Elements().Where(e => e.Name.LocalName == child.Name.LocalName).Remove();
        var rank = Array.IndexOf(order, child.Name.LocalName);
        if (parent.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is var at && at >= 0 && at < rank) is { } before)
            before.AddAfterSelf(child);
        else
            parent.AddFirst(child);
        return child;
    }

    /// <summary>The child of a name, made at its place where there is none.</summary>
    public static XElement Child(XElement parent, string name, string[] order) => parent.Element(A + name) ?? Put(parent, new XElement(A + name), order);

    /// <summary>What an extension of an element holds, by its identifier; null where there is none.</summary>
    public static XElement? Extension(XElement? element, string uri) =>
        element?.Element(A + "extLst")?.Elements(A + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase))?.Elements().FirstOrDefault();

    /// <summary>Gives an element an extension, or takes it away with null.</summary>
    public static void Extend(XElement element, string uri, XElement? content, string[] order)
    {
        var list = element.Element(A + "extLst");
        list?.Elements(A + "ext").Where(e => string.Equals((string?)e.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase)).Remove();
        if (content != null)
            (list ?? Put(element, new XElement(A + "extLst"), order)).Add(new XElement(A + "ext", new XAttribute("uri", uri), content));
        else if (list is { HasElements: false })
            list.Remove();
    }
}

/// <summary>
/// Where the fill, the line and the effects of something drawn are said: the properties of a shape, of a piece of a chart or of letters. What these leave out the style beside them gives, by places in the
/// theme's lists (20.1.4.2). Reading goes through both; a change writes out what the style gave before it changes it, as Excel does.
/// </summary>
/// <param name="home">The workbook or the slide, whose theme gives the colors.</param>
/// <param name="properties">The properties as they are now; null where nothing is said.</param>
/// <param name="made">The properties, made where there are none; called within a change.</param>
/// <param name="change">Does a change, so that it is saved and can be undone.</param>
/// <param name="order">The order of the properties' children.</param>
class FormatPlace(IDrawingHome home, Func<XElement?> properties, Func<XElement> made, Action<Action> change, string[] order)
{
    static readonly XNamespace A = Dml.A;

    public IDrawingHome Home => home;

    /// <summary>The workbook of what is drawn on a sheet.</summary>
    public Workbook Book => (Workbook)home;

    public XElement? Properties => properties();

    public XElement Made => made();

    public string[] Order => order;

    public void Change(Action action) => change(action);

    /// <summary>The colors of the theme.</summary>
    public ColorContext Colors => home.DrawingColors;

    /// <summary>A reference of the style beside the properties: lnRef, fillRef, effectRef, fontRef.</summary>
    public virtual XElement? Reference(string name) => null;

    /// <summary>The part whose relationships name the pictures of fills; null where nothing can be filled with one.</summary>
    public virtual string? PicturePart => null;

    /// <summary>Whether what is drawn is letters, which keep no fill they do not show.</summary>
    public virtual bool IsText => false;

    /// <summary>Whether a line that is not seen says of itself how wide it would be, and is seen when it gets a color, as those of the pieces of charts (measured).</summary>
    public virtual bool IsOfChart => false;

    /// <summary>Whether a fill and a line stay where they are switched off, as those of the shapes in a diagram do (measured: vbaexcel3/40-smartart).</summary>
    public virtual bool StaysSeen => false;

    /// <summary>Whether it is the box of a note, whose fill keeps two colors whatever it shows, and knows by numbers which way its gradient goes (measured).</summary>
    public virtual bool IsNote => false;

    /// <summary>What an entry of the theme's lists is with a style's color in the place of the placeholder.</summary>
    static XElement Applied(XElement entry, XElement? color)
    {
        var copy = new XElement(entry.Name, entry.Attributes(), entry.Elements());
        foreach (var place in copy.DescendantsAndSelf(A + "schemeClr").Where(e => (string?)e.Attribute("val") == "phClr").ToList())
            place.ReplaceWith(color == null ? new XElement(A + "schemeClr", new XAttribute("val", "tx1"), place.Elements()) : new XElement(color.Name, color.Attributes(), color.Elements(), place.Elements()));
        return copy;
    }

    /// <summary>The fill the style gives; null for none.</summary>
    public virtual XElement? StyledFill =>
        Reference("fillRef") is { } reference && Colors.Theme.FillStyle((int)Dml.Number(reference, "idx", 0)) is { } entry ? Applied(entry, Dml.Color(reference)) : null;

    /// <summary>The line the style gives; null for none.</summary>
    public virtual XElement? StyledLine =>
        Reference("lnRef") is { } reference && Colors.Theme.LineStyle((int)Dml.Number(reference, "idx", 0)) is { } entry ? Applied(entry, Dml.Color(reference)) : null;

    /// <summary>The effects the style gives; null for none.</summary>
    public virtual XElement? StyledEffects =>
        Reference("effectRef") is { } reference && (int)Dml.Number(reference, "idx", 0) is >= 1 and var index && index <= Colors.Theme.EffectStyles.Count
        && Colors.Theme.EffectStyles[index - 1].Element(A + "effectLst") is { HasElements: true } entry ? Applied(entry, Dml.Color(reference)) : null;

    /// <summary>The entry of the theme's effects whose depth, camera and light the style gives; null where it gives none.</summary>
    public XElement? StyledSolid =>
        Reference("effectRef") is { } reference && (int)Dml.Number(reference, "idx", 0) is >= 1 and var index && index <= Colors.Theme.EffectStyles.Count
        && Colors.Theme.EffectStyles[index - 1] is var entry && (entry.Element(A + "scene3d") != null || entry.Element(A + "sp3d") != null) ? Applied(entry, Dml.Color(reference)) : null;
}

/// <summary>The properties of a shape, a picture or a line on a sheet or a slide, with the style beside them.</summary>
class ShapePlace(IDrawingHome home, string? part, Func<XElement> shape, Action<Action> change)
    : FormatPlace(home, () => Child(shape(), "spPr"), () => Child(shape(), "spPr") ?? throw new InvalidOperationException("This object has no look of its own."), change, Dml.ShapeOrder)
{
    static XElement? Child(XElement shape, string name) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == name || name == "spPr" && e.Name.LocalName == "grpSpPr");

    public override string? PicturePart => part;

    public override XElement? Reference(string name) => Child(shape(), "style")?.Element(Dml.A + name);
}

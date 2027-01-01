using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>The patterns a shape or a piece of a chart can be filled with (ECMA-376 Part 1, 20.1.10.51).</summary>
public enum ShapePattern
{
    /// <summary>Dots that cover so many percent of the ground.</summary>
    Percent5, Percent10, Percent20, Percent25, Percent30, Percent40, Percent50, Percent60, Percent70, Percent75, Percent80, Percent90,
    Horizontal, Vertical, LightHorizontal, LightVertical, DarkHorizontal, DarkVertical, NarrowHorizontal, NarrowVertical, DashedHorizontal, DashedVertical, Cross,
    /// <summary>Lines that go down to the right, and up.</summary>
    DiagonalDown, DiagonalUp, LightDiagonalDown, LightDiagonalUp, DarkDiagonalDown, DarkDiagonalUp, WideDiagonalDown, WideDiagonalUp, DashedDiagonalDown, DashedDiagonalUp, DiagonalCross,
    SmallCheckerBoard, LargeCheckerBoard, SmallGrid, LargeGrid, DottedGrid, SmallConfetti, LargeConfetti, HorizontalBrick, DiagonalBrick, SolidDiamond, OutlinedDiamond, DottedDiamond, Plaid, Sphere, Weave, Divot, Shingle, Wave,
    Trellis, ZigZag,
}

/// <summary>A pattern in two colors. A foreground of null is the color the object was filled with, a background of null is white.</summary>
public sealed record PatternFill(ShapePattern Pattern, StyleColor? Foreground = null, StyleColor? Background = null);

/// <summary>How a picture fills a column of a chart.</summary>
public enum PictureLayout
{
    /// <summary>One picture as large as the column.</summary>
    Stretch,
    /// <summary>Pictures in their own proportions, one over the other.</summary>
    Stack,
    /// <summary>Pictures one over the other, each as high as so many units of the value axis.</summary>
    StackByUnit,
}

public sealed partial class ShapeLook
{
    /// <summary>The names files give the patterns, in the order of <see cref="ShapePattern"/>.</summary>
    static readonly string[] Patterns =
    [
        "pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90",
        "horz", "vert", "ltHorz", "ltVert", "dkHorz", "dkVert", "narHorz", "narVert", "dashHorz", "dashVert", "cross",
        "dnDiag", "upDiag", "ltDnDiag", "ltUpDiag", "dkDnDiag", "dkUpDiag", "wdDnDiag", "wdUpDiag", "dashDnDiag", "dashUpDiag", "diagCross",
        "smCheck", "lgCheck", "smGrid", "lgGrid", "dotGrid", "smConfetti", "lgConfetti", "horzBrick", "diagBrick", "solidDmnd", "openDmnd", "dotDmnd", "plaid", "sphere", "weave", "divot", "shingle", "wave",
        "trellis", "zigZag",
    ];

    /// <summary>The part the look stands in, whose relationships name the pictures of fills.</summary>
    internal Func<(IDrawingHome Book, string Part)>? Home { get; init; }

    /// <summary>The pattern the object is filled with; null for another fill, or for none.</summary>
    public PatternFill? Pattern
    {
        get
        {
            if (FillOf(Properties) is not { Name.LocalName: "pattFill" } fill || Array.IndexOf(Patterns, (string?)fill.Attribute("prst")) is not (>= 0 and var kind))
                return null;
            StyleColor? Its(string name) => fill.Element(A + name) is { } color ? ShapeColors.Read(color) : null;
            return new PatternFill((ShapePattern)kind, Its("fgClr"), Its("bgClr"));
        }
        set => change(() =>
        {
            // A pattern without colors is one of the color the object had, on white.
            var had = Fill is { } color && Home?.Invoke().Book.Seen(color) is { } seen ? StyleColor.FromRgb(seen) : StyleColor.FromTheme(1);
            Set(Made, value is not { } pattern ? null : new XElement(A + "pattFill", new XAttribute("prst", Patterns[(int)pattern.Pattern]),
                new XElement(A + "fgClr", ShapeColors.Color(pattern.Foreground ?? had)), new XElement(A + "bgClr", ShapeColors.Color(pattern.Background ?? StyleColor.FromRgb(0xFFFFFF)))), pieces);
        });
    }

    /// <summary>
    /// The colors the object is filled with one after the other; null for another fill, or for none. The places of the colors go from
    /// 0 to 1, the angle clockwise from left to right.
    /// </summary>
    public GradientFill? Gradient
    {
        get
        {
            if (FillOf(Properties) is not { Name.LocalName: "gradFill" } fill)
                return null;
            static double Share(XElement? element, string name, double whole) => (Editing.SheetSections.Number(element, name) ?? 0) / whole;
            var path = fill.Element(A + "path");
            var around = path?.Element(A + "fillToRect");
            return new GradientFill
            {
                Path = path != null, Degree = Share(fill.Element(A + "lin"), "ang", 60000), Left = Share(around, "l", 100000), Top = Share(around, "t", 100000), Right = Share(around, "r", 100000), Bottom = Share(around, "b", 100000),
                Stops = [.. (fill.Element(A + "gsLst")?.Elements(A + "gs") ?? []).Select(s => new GradientStop(Share(s, "pos", 100000), ShapeColors.Read(s) ?? StyleColor.Automatic)).OrderBy(s => s.Position)],
            };
        }
        set
        {
            if (value is { Stops.Count: < 2 } || value?.Stops.Any(s => !(s.Position is >= 0 and <= 1)) == true)
                throw new ArgumentException("A gradient has two colors at least, at places from 0 to 1.", nameof(value));
            change(() => Set(Made, value == null ? null : Markup(value), pieces));
        }
    }

    /// <summary>A gradient as an element.</summary>
    internal static XElement Markup(GradientFill gradient)
    {
        static string Part(double share, double whole) => ((long)Math.Round(share * whole)).ToString(CultureInfo.InvariantCulture);
        return new XElement(A + "gradFill", new XAttribute("flip", "none"), new XAttribute("rotWithShape", "1"),
            new XElement(A + "gsLst", gradient.Stops.OrderBy(s => s.Position).Select(s => new XElement(A + "gs", new XAttribute("pos", Part(s.Position, 100000)), ShapeColors.Color(s.Color)))),
            gradient.Path
                ? new XElement(A + "path", new XAttribute("path", "rect"), new XElement(A + "fillToRect", new XAttribute("l", Part(gradient.Left, 100000)), new XAttribute("t", Part(gradient.Top, 100000)),
                    new XAttribute("r", Part(gradient.Right, 100000)), new XAttribute("b", Part(gradient.Bottom, 100000))))
                : new XElement(A + "lin", new XAttribute("ang", Part((gradient.Degree % 360 + 360) % 360, 60000)), new XAttribute("scaled", "1")),
            new XElement(A + "tileRect"));
    }

    /// <summary>The picture the object is filled with, as its file; null for another fill, or for none.</summary>
    public byte[]? Picture
    {
        get => Home?.Invoke() is var (book, part) && FillOf(Properties) is { Name.LocalName: "blipFill" } fill && (string?)fill.Element(A + "blip")?.Attribute(R + "embed") is { } id ? book.PictureOf(part, id) : null;
    }

    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>Fills the object with a picture: the bytes of a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file.</summary>
    /// <param name="layout">How it fills a column of a chart; other objects have one picture as large as they are.</param>
    /// <param name="unit">How many units of the value axis a picture stands for that is stacked by them.</param>
    public void SetPicture(byte[] picture, PictureLayout layout = PictureLayout.Stretch, double unit = 1)
    {
        ArgumentNullException.ThrowIfNull(picture);
        if (Home == null)
            throw new InvalidOperationException("This piece cannot be filled with a picture.");
        if (DrawingMarkup.PictureType(picture) == null)
            throw new ArgumentException("The bytes are no picture a workbook takes: PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.", nameof(picture));
        if (layout == PictureLayout.StackByUnit && !(unit > 0 && double.IsFinite(unit)))
            throw new ArgumentOutOfRangeException(nameof(unit), unit, "A picture stands for more than no units.");
        change(() =>
        {
            var (book, part) = Home();
            var id = book.AddPicture(part, picture);
            Set(Made, new XElement(A + "blipFill", new XElement(A + "blip", new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName), new XAttribute(R + "embed", id)), new XElement(A + "stretch", new XElement(A + "fillRect"))), pieces);
            Laid(layout, unit);
        });
    }

    /// <summary>How the picture fills a column of a chart, and how many units of the value axis one stands for that is stacked by them.</summary>
    public (PictureLayout Layout, double Unit) PictureOptions
    {
        get
        {
            var options = owner()?.Element(Charts.ChartXml.C + "pictureOptions");
            return (Charts.ChartXml.Val(options, "pictureFormat") switch { "stack" => PictureLayout.Stack, "stackScale" => PictureLayout.StackByUnit, _ => PictureLayout.Stretch }, Charts.ChartXml.Number(options, "pictureStackUnit") ?? 1);
        }
    }

    /// <summary>Says how pictures lie on one another, where the object is a column of a chart: nothing else has several.</summary>
    void Laid(PictureLayout layout, double unit)
    {
        var element = owner();
        if (element == null || element.Name.Namespace != Charts.ChartXml.C || element.Name.LocalName is not ("ser" or "dPt"))
        {
            if (layout != PictureLayout.Stretch)
                throw new InvalidOperationException("Only the columns of a chart have pictures one over the other.");
            return;
        }
        element.Elements(Charts.ChartXml.C + "pictureOptions").Remove();
        if (layout == PictureLayout.Stretch)
            return;
        Charts.ChartXml.Put(element, new XElement(Charts.ChartXml.C + "pictureOptions", new XElement(Charts.ChartXml.C + "pictureFormat", new XAttribute("val", layout == PictureLayout.Stack ? "stack" : "stackScale")),
            layout == PictureLayout.StackByUnit ? new XElement(Charts.ChartXml.C + "pictureStackUnit", new XAttribute("val", Charts.ChartXml.Text(unit))) : null), order);
    }

    /// <summary>How far one sees through the fill, from 0 (not at all) to 1: that of its first color, or of its picture.</summary>
    public double Transparency
    {
        get
        {
            var fill = FillOf(Properties);
            var share = Editing.SheetSections.Number(fill?.Element(A + "blip")?.Element(A + "alphaModFix"), "amt") ?? Editing.SheetSections.Number(Colors(fill).FirstOrDefault()?.Element(A + "alpha"), "val") ?? 100000;
            return Math.Clamp(1 - share / 100000, 0, 1);
        }
        set
        {
            if (!(value is >= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "One sees through a fill by 0 to 1.");
            if (FillOf(Properties) is not { Name.LocalName: not "noFill" })
                throw new InvalidOperationException("The object has no fill of its own to see through.");
            change(() =>
            {
                if (FillOf(Properties) is not { } fill)
                    return;
                var share = value == 0 ? null : ((long)Math.Round((1 - value) * 100000)).ToString(CultureInfo.InvariantCulture);
                if (fill.Element(A + "blip") is { } picture)
                {
                    picture.Elements(A + "alphaModFix").Remove();
                    if (share != null)
                        picture.AddFirst(new XElement(A + "alphaModFix", new XAttribute("amt", share)));
                    return;
                }
                foreach (var color in Colors(fill))
                {
                    color.Elements().Where(e => e.Name.LocalName is "alpha" or "alphaMod" or "alphaOff").Remove();
                    if (share != null)
                        color.Add(new XElement(A + "alpha", new XAttribute("val", share)));
                }
            });
        }
    }

    /// <summary>How far one sees through the line, from 0 to 1; a line without a color of its own keeps its style's.</summary>
    internal double LineTransparency
    {
        get => Math.Clamp(1 - (Editing.SheetSections.Number(Colors(FillOf(Line)).FirstOrDefault()?.Element(A + "alpha"), "val") ?? 100000) / 100000, 0, 1);
        set
        {
            if (Colors(FillOf(Line)).ToList() is not { Count: > 0 } colors || value == LineTransparency)
                return;
            change(() =>
            {
                foreach (var color in colors)
                {
                    color.Elements().Where(e => e.Name.LocalName is "alpha" or "alphaMod" or "alphaOff").Remove();
                    if (value > 0)
                        color.Add(new XElement(A + "alpha", new XAttribute("val", ((long)Math.Round((1 - value) * 100000)).ToString(CultureInfo.InvariantCulture))));
                }
            });
        }
    }

    /// <summary>Whether the colors of a gradient from a point lie around it in circles, not in rectangles.</summary>
    internal bool Round
    {
        get => (string?)FillOf(Properties)?.Element(A + "path")?.Attribute("path") == "circle";
        set
        {
            if (value != Round && FillOf(Properties)?.Element(A + "path") is { } path)
                change(() => path.SetAttributeValue("path", value ? "circle" : "rect"));
        }
    }

    static IEnumerable<XElement> Colors(XElement? fill) => fill?.Name.LocalName switch
    {
        "solidFill" => fill.Elements(),
        "gradFill" => fill.Elements(A + "gsLst").Elements(A + "gs").Elements(),
        "pattFill" => fill.Elements().Where(e => e.Name.LocalName is "fgClr" or "bgClr").Elements(),
        _ => [],
    };
}

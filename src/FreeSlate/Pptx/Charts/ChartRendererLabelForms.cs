using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Data labels in the form of a shape (c15:spPr), callouts above all: the shape grows until its room for a text holds the label, and
/// the tail of a callout whose proportions nobody set points at what the label belongs to (measured in Excel: xlsx/print/k-callouts and k-callouts2).
/// </summary>
public sealed partial class ChartRenderer
{
    const double TailInside = 14.4;     // so far inside the end of a bar its label's tail points
    const double RoomWhole = 1.01;      // shapes whose whole box is for the text are that much larger than it
    const double RoomPart = 1.004;      // others so that their room is

    /// <summary>The outline of a label, null for the plain box: said by the label that says something of its looks.</summary>
    static XElement? LabelForm(List<XElement> layers)
    {
        foreach (var layer in layers)
        {
            var said = layer.Element(Ns.C + "extLst")?.Elements().Elements().FirstOrDefault(e => e.Name.LocalName == "spPr");
            if (said != null || layer.Element(Ns.C + "spPr") != null)
                return said?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom") is { } form && form.Str("prst") != "rect" ? form : null;
        }
        return null;
    }

    static GeometryDefinition? Outlined(XElement form) => form.Name.LocalName == "custGeom" ? GeometryDefinition.Parse(form) : PresetGeometries.Get(form.Str("prst") ?? "");

    static List<Guide> Proportions(XElement form) =>
        [.. form.Element(Ns.A + "avLst")?.Elements(Ns.A + "gd").Select(g => new Guide(g.Str("name") ?? "", g.Str("fmla") ?? "")) ?? []];

    /// <summary>The size of a label's shape around a box for its text, and where in it that box begins.</summary>
    static (double W, double H, double X, double Y) Shaped(XElement form, double w, double h, bool isWhole = false)
    {
        if (Outlined(form) is not { } outline)
            return (w, h, 0, 0);
        var given = Proportions(form);
        var (wide, high) = (w, h);
        for (var round = 0; ; round++)
        {
            var shape = GeometryEvaluator.Evaluate(outline, wide * Units.EmuPerPoint, high * Units.EmuPerPoint, given);
            var (left, top, roomW, roomH) = (shape.TextLeft / PxPerPt, shape.TextTop / PxPerPt, (shape.TextRight - shape.TextLeft) / PxPerPt, (shape.TextBottom - shape.TextTop) / PxPerPt);
            if (isWhole || round == 12 || roomW <= 0 || roomH <= 0)
                return (wide, high, left + (roomW - w) / 2, top + (roomH - h) / 2);
            var more = Math.Abs(roomW - wide) < 1e-6 && Math.Abs(roomH - high) < 1e-6 ? RoomWhole : RoomPart;
            var (lackW, lackH) = (w * more / roomW, h * more / roomH);
            if (Math.Abs(lackW - 1) < 1e-4 && Math.Abs(lackH - 1) < 1e-4)
                return (wide, high, left + (roomW - w) / 2, top + (roomH - h) / 2);
            (wide, high) = (wide * lackW, high * lackH);
        }
    }

    /// <summary>The part of a label's box that its text has with its insets: all of it, or what its shape leaves for it.</summary>
    static Box TextRoom(LabelSpec spec, LabelLines label, Box box)
    {
        if (spec.Form is not { } form)
            return box;
        if (spec.Given != null)
        {
            // A box of a size of its own is the shape: its text has the room it leaves.
            if (Outlined(form) is not { } outline)
                return box;
            var shape = GeometryEvaluator.Evaluate(outline, box.W * Units.EmuPerPoint, box.H * Units.EmuPerPoint, Proportions(form));
            return new Box(box.X + shape.TextLeft / PxPerPt, box.Y + shape.TextTop / PxPerPt, (shape.TextRight - shape.TextLeft) / PxPerPt, (shape.TextBottom - shape.TextTop) / PxPerPt);
        }
        var (w, h) = PlainBox(spec, label);
        var (_, _, x, y) = Shaped(form, w, h);
        return new Box(box.X + x, box.Y + y, w, h);
    }

    /// <summary>A label's shape in its fill and outline.</summary>
    /// <param name="spec">The label.</param>
    /// <param name="form">Its outline.</param>
    /// <param name="box">The shape's place.</param>
    /// <param name="tip">Where the tail of a callout points.</param>
    string FormedArea(LabelSpec spec, XElement form, Box box, (double X, double Y)? tip)
    {
        if (Outlined(form) is not { } outline)
            return Area(spec.SpPr, box, snap: false);
        var fill = FillReader.FindFill(spec.SpPr) is { } said ? ReadFill(said) : Fill.None;
        var line = spec.SpPr?.Element(Ns.A + "ln") is { } ln ? OutlineReader.Merge([(ln, colors)]) : null;
        if (fill is NoFill && line is not { Visible: true })
            return "";
        var given = Proportions(form);
        if (given.Count == 0 && tip is { } at)
            given = Tail(form.Str("prst") ?? "", (at.X - box.X) / box.W, (at.Y - box.Y) / box.H);
        var bounds = (0.0, 0.0, box.W, box.H);
        var drawn = new StringBuilder($"<g transform=\"translate({Px(box.X)} {Px(box.Y)})\">");
        foreach (var path in GeometryEvaluator.Evaluate(outline, box.W * Units.EmuPerPoint, box.H * Units.EmuPerPoint, given).Paths)
        {
            var filled = path.Fill == "none" ? " fill=\"none\"" : FillOver(SlideRenderer.Shade(fill, path.Fill), bounds);
            drawn.Append($"<path d=\"{path.Data}\"{filled}{(path.Stroke ? StrokeOver(line, bounds) : "")}/>");
        }
        return Effected(spec.SpPr, drawn.Append("</g>").ToString(), box);
    }

    /// <summary>
    /// The proportions of a callout whose tail or line ends at a place, in parts of its box. Clouds and lines of three pieces keep theirs, as all other shapes do.
    /// </summary>
    static List<Guide> Tail(string preset, double x, double y)
    {
        Guide Number(int n, double value) => new($"adj{n}", FormattableString.Invariant($"val {Math.Round(value * 100000)}"));
        List<Guide> Wedge(double x, double y)
        {
            // A tail that would end within its own box has none.
            if (Math.Max(Math.Abs(x), Math.Abs(y)) < 0.5 && preset != "wedgeEllipseCallout")
                (x, y) = Math.Abs(y) > Math.Abs(x) ? (x, Math.CopySign(0.5, y)) : (Math.CopySign(0.5, x), y);
            else if (preset == "wedgeEllipseCallout" && Math.Sqrt(x * x + y * y) is < 0.5 and var far)
                (x, y) = far < 1e-6 ? (0, 0.5) : (x / far / 2, y / far / 2);
            return [Number(1, x), Number(2, y)];
        }
        return preset switch
        {
            "wedgeRectCallout" or "wedgeRoundRectCallout" or "wedgeEllipseCallout" => Wedge(x - 0.5, y - 0.5),
            "callout1" or "borderCallout1" or "accentCallout1" or "accentBorderCallout1" => [Number(3, y), Number(4, x)],
            "callout2" or "borderCallout2" or "accentCallout2" or "accentBorderCallout2" => [Number(5, y), Number(6, x)],
            _ => [],
        };
    }

    /// <summary>
    /// Where the tail of a bar's label points: some way inside of the bar's end, or at the end of a shorter one; at the middle of the
    /// side next to the label where bars are stacked.
    /// </summary>
    /// <param name="stacked">Whether the bars are stacked.</param>
    /// <param name="label">The label's place.</param>
    /// <param name="start">The middle of the bar's base.</param>
    /// <param name="end">The middle of its end.</param>
    /// <param name="sides">The middles of its two long sides, the left or upper one first.</param>
    static (double X, double Y) BarTip(bool stacked, Box label, (double X, double Y) start, (double X, double Y) end, ((double X, double Y) First, (double X, double Y) Second) sides)
    {
        var (x, y) = (label.X + label.W / 2, label.Y + label.H / 2);
        double Away((double X, double Y) side) => Math.Pow(side.X - x, 2) + Math.Pow(side.Y - y, 2);
        if (stacked)
            return Away(sides.First) <= Away(sides.Second) + 0.01 ? sides.First : sides.Second;
        var length = Math.Sqrt(Math.Pow(end.X - start.X, 2) + Math.Pow(end.Y - start.Y, 2));
        return length <= TailInside ? end : (end.X + (start.X - end.X) * TailInside / length, end.Y + (start.Y - end.Y) * TailInside / length);
    }
}

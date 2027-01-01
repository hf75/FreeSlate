using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Pptx;

/// <summary>Words on their way into a SmartArt diagram, and the shapes a diagram is shown with on their way out of it (see SlideShape.ConvertToSmartArt and ConvertToShapes).</summary>
static class DiagramMembers
{
    static readonly XNamespace A = Ns.A, P = Ns.P;

    /// <summary>A paragraph as a point of a diagram has it: of its letters' looks only what PowerPoint leaves them (measured: language, bold, italic, underlined, raised and lowered, links to the web).</summary>
    /// <param name="lead">Gives the id by which the diagram names what a link leads to; null for one that stays behind.</param>
    public static XElement Words(XElement paragraph, Func<XElement, string?> lead)
    {
        var made = new XElement(A + "p");
        foreach (var piece in paragraph.Elements().Where(e => e.Name.LocalName is "r" or "fld" or "br"))
        {
            var said = piece.Element(A + "rPr");
            var look = new XElement(A + "rPr", said?.Attributes().Where(a => a.Name.NamespaceName.Length == 0 && a.Name.LocalName is "lang" or "b" or "i" or "u" or "baseline"));
            if (said?.Element(A + "hlinkClick") is { } link && lead(link) is { } id)
                look.Add(new XElement(A + "hlinkClick", new XAttribute(Ns.R + "id", id), link.Attribute("tooltip")));
            if (piece.Name.LocalName == "br")
                made.Add(new XElement(A + "br", look));
            else if (piece.Element(A + "t")?.Value is { Length: > 0 } words)
                made.Add(new XElement(A + "r", look, new XElement(A + "t", words)));
        }
        return made;
    }

    /// <summary>An object's name from its kind and its number, as PowerPoint gives them.</summary>
    public static XElement Named(uint id, string kind) => new(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{kind} {(id - 1).ToString(CultureInfo.InvariantCulture)}"));

    /// <summary>Makes a shape of a diagram one of the slide: with an id and a name, at its place on the slide, its text's room said by the shape itself.</summary>
    /// <param name="shape">The shape in the names of slides, its place counted from the diagram's corner.</param>
    /// <param name="next">The next id that is free.</param>
    /// <param name="left">Where the diagram stands, in EMU.</param>
    public static void Free(XElement shape, ref uint next, long left, long top)
    {
        shape.Attributes("modelId").Remove();
        var transform = ObjectFrame.Transform(shape);
        foreach (var at in new[] { transform?.Element(A + "off"), shape.Element(P + "txXfrm")?.Element(A + "off") })
        {
            at?.SetAttributeValue("x", (at.Long("x") ?? 0) + left);
            at?.SetAttributeValue("y", (at.Long("y") ?? 0) + top);
        }
        if (shape.Name.LocalName == "sp")
            House(shape);
        var geometry = shape.Element(P + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");
        var kind = shape.Name.LocalName switch
        {
            "grpSp" => "Group", "pic" => "Picture", "cxnSp" => "Straight Connector",
            _ => geometry?.Name.LocalName == "custGeom" ? "Freeform: Shape" : ShapeKinds.Of(geometry.Str("prst") ?? "rect")?.English ?? "Shape",
        };
        var said = shape.Elements().FirstOrDefault()?.Element(P + "cNvPr");
        var named = Named(next++, kind);
        named.Add(said?.Attributes().Where(a => a.Name.LocalName is "descr" or "title" or "hidden"), said?.Elements().Where(e => e.Name.LocalName is "hlinkClick" or "hlinkHover"));
        if (said is { Parent: { } holder })
        {
            said.ReplaceWith(named);
            // Shapes of diagrams have no properties of the application's; without them PowerPoint refuses the file.
            if (holder.Element(P + "nvPr") == null)
                holder.Add(new XElement(P + "nvPr"));
        }
        else
            shape.AddFirst(new XElement(P + "nvSpPr", named, new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")));
        foreach (var member in shape.Name.LocalName == "grpSp" ? shape.Elements().Where(e => e.Name.LocalName is "sp" or "cxnSp" or "pic" or "grpSp").ToList() : [])
            Free(member, ref next, 0, 0);
    }

    /// <summary>
    /// The room of a diagram's text is said beside its shape (txXfrm), and how far it is turned; a shape of a slide says it by its geometry and the distances from its sides. Where the text is turned in its shape,
    /// PowerPoint turns the outline by quarters into a freeform until the text stands straight in it (measured); what is left of the turn it forgets, which makes the texts of three arrows about a circle lean,
    /// here the text is turned back by it.
    /// </summary>
    static void House(XElement shape)
    {
        var said = shape.Element(P + "txXfrm");
        said?.Remove();
        var look = shape.Element(P + "spPr");
        if (shape.Element(P + "txBody") is not { } body)
        {
            (shape.Element(P + "style") ?? look)?.AddAfterSelf(new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p")));
            return;
        }
        var geometry = look?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");
        var (frame, room) = (ObjectFrame.Of(shape), (X: said?.Element(A + "off").Long("x"), Y: said?.Element(A + "off").Long("y"), Width: said?.Element(A + "ext").Long("cx"), Height: said?.Element(A + "ext").Long("cy")));
        if (geometry == null || room is not ({ } x, { } y, { } across, { } down) || frame is not { Width: > 0, Height: > 0 })
            return;
        var turn = Math.IEEERemainder((said.Long("rot") ?? 0) / 60000.0, 360);
        var quarters = frame.Across || frame.Down ? 0 : ((int)Math.Round(-turn / 90) % 4 + 4) % 4;
        // Where the middle of the text's room lies from that of the shape, before the shape is turned.
        var (dx, dy) = (x + across / 2.0 - frame.X - frame.Width / 2, y + down / 2.0 - frame.Y - frame.Height / 2);
        (dx, dy) = Turned(dx, dy, quarters * 90 - frame.Turn);
        if (frame.Across)
            dx = -dx;
        if (frame.Down)
            dy = -dy;
        var outline = Outline(geometry, frame.Width, frame.Height);
        var (width, height) = quarters % 2 == 0 ? (frame.Width, frame.Height) : (frame.Height, frame.Width);
        var (left, top) = (width / 2 + dx - across / 2.0, height / 2 + dy - down / 2.0);
        double[] room4 = [left, top, width - left - across, height - top - down];
        // The distances from the sides of the room the geometry itself gives its text.
        double[] own = [Units.EmuPerPixel * outline.TextLeft, Units.EmuPerPixel * outline.TextTop, width - Units.EmuPerPixel * outline.TextRight, height - Units.EmuPerPixel * outline.TextBottom];
        if (quarters == 0 && !room4.Zip(own).Any(p => p.First < p.Second - 20))
            room4 = [.. room4.Zip(own).Select(p => p.First - p.Second)];
        else
        {
            geometry.ReplaceWith(Freeform(outline, frame.Width, frame.Height, quarters));
            PresentationDocument.Write(shape, frame with
            {
                X = frame.X + (frame.Width - width) / 2, Y = frame.Y + (frame.Height - height) / 2, Width = width, Height = height, Turn = ((frame.Turn - quarters * 90) % 360 + 360) % 360,
            });
        }
        var words = body.Element(A + "bodyPr");
        if (words == null)
            body.AddFirst(words = new XElement(A + "bodyPr"));
        string[] sides = ["lIns", "tIns", "rIns", "bIns"];
        for (var i = 0; i < 4; i++)
            words.SetAttributeValue(sides[i], Math.Max(0, (long)Math.Round((words.Long(sides[i]) ?? (i % 2 == 0 ? 91440 : 45720)) + (Math.Abs(room4[i]) < 20 ? 0 : room4[i]))));
        var rest = Math.IEEERemainder(turn + quarters * 90 + (words.Long("rot") ?? 0) / 60000.0, 360);
        words.SetAttributeValue("rot", Math.Abs(rest) < 0.01 ? null : (long)Math.Round(rest * 60000));
    }

    static (double X, double Y) Turned(double x, double y, double degrees)
    {
        var (sin, cos) = Math.SinCos(degrees * Math.PI / 180);
        return (x * cos - y * sin, x * sin + y * cos);
    }

    static EvaluatedGeometry Outline(XElement geometry, double width, double height)
    {
        var preset = geometry.Name.LocalName == "prstGeom" ? PresetGeometries.Get(geometry.Str("prst") ?? "rect") ?? PresetGeometries.Get("rect")! : null;
        return GeometryEvaluator.Evaluate(preset ?? GeometryDefinition.Parse(geometry), width, height,
            preset == null ? [] : geometry.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide(g.Str("name") ?? "", g.Str("fmla") ?? "val 0")).ToList() ?? []);
    }

    /// <summary>The outline of a shape as one of its own, turned by quarters; its text has the whole box.</summary>
    static XElement Freeform(EvaluatedGeometry outline, double width, double height, int quarters)
    {
        var all = new OdfPath();
        foreach (var path in outline.Paths)
        {
            foreach (var part in OdfPath.Svg(path.Data).Parts.Where(p => p.Steps.Count > 0))
            {
                (part.NoFill, part.NoStroke, part.Shade) = (path.Fill == "none", !path.Stroke, path.Fill is "none" or "norm" ? null : path.Fill);
                all.Parts.Add(part);
            }
        }
        var (across, down) = quarters % 2 == 0 ? (width, height) : (height, width);
        const double PointsPerPixel = 0.75;
        return all.Custom(across / Units.EmuPerPoint, down / Units.EmuPerPoint, (x, y) =>
        {
            var (px, py) = Turned(x * PointsPerPixel - width / Units.EmuPerPoint / 2, y * PointsPerPixel - height / Units.EmuPerPoint / 2, quarters * 90);
            return (px + across / Units.EmuPerPoint / 2, py + down / Units.EmuPerPoint / 2);
        });
    }
}

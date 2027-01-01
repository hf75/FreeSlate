using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>The kinds of placeholders (ECMA-376 Part 1, 19.7.10): the places a layout keeps for a title, a text, a picture.</summary>
public enum PlaceholderKind
{
    Title,
    /// <summary>The title of a title slide, which stands in the middle.</summary>
    CenteredTitle,
    Subtitle,
    /// <summary>Text.</summary>
    Body,
    /// <summary>Text or any object: a table, a chart, a picture.</summary>
    Content,
    Picture,
    Chart,
    Table,
    SmartArt,
    Media,
    ClipArt,
    Date,
    Footer,
    SlideNumber,
    Header,
    /// <summary>The picture of the slide on its notes.</summary>
    SlideImage,
}

// What stands on the slides, found and placed: the parts the handles of shapes (SlideShape) are made of.
public sealed partial class PresentationDocument
{
    /// <summary>Whether a change is under way.</summary>
    internal bool Changing => edit != null;

    static readonly string[] PlaceholderTypes = ["title", "ctrTitle", "subTitle", "body", "obj", "pic", "chart", "tbl", "dgm", "media", "clipArt", "dt", "ftr", "sldNum", "hdr", "sldImg"];

    internal static PlaceholderKind PlaceholderOf(XElement ph) => Array.IndexOf(PlaceholderTypes, Placeholders.Type(ph)) is >= 0 and var at ? (PlaceholderKind)at : PlaceholderKind.Content;

    /// <summary>A part's root as it reads now, or as the change under way has it.</summary>
    internal XElement RootOf(string part) => edit != null ? edit.Root(part) : context.Load(part).Root ?? throw new InvalidDataException($"The part {part} holds no XML.");

    static XElement? TreeOf(XElement root) => root.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree");

    /// <summary>All shapes in a tree or a group, each before those in it, as they are drawn: of alternatives the one that counts.</summary>
    internal static IEnumerable<XElement> Everything(XElement? parent)
    {
        foreach (var shape in parent == null ? [] : MarkupCompatibility.Shown(parent).Where(IsShape))
        {
            yield return shape;
            if (shape.Name.LocalName != "grpSp")
                continue;
            foreach (var inner in Everything(shape))
                yield return inner;
        }
    }

    /// <summary>The element of a shape; null where the slide or the shape is gone.</summary>
    internal XElement? Find(uint slide, uint shape)
    {
        if ((slides.FirstOrDefault(s => s.Id == slide) ?? PageAt(slide)) is not { } s)
            return null;
        var found = Everything(TreeOf(RootOf(s.Part))).Where(e => ShapeId(e) == shape).Take(2).ToList();
        return found.Count < 2 ? found.FirstOrDefault() : throw new NotSupportedException($"Several shapes of the slide have the id {shape}.");
    }

    /// <summary>The paragraphs of a shape's own text by their ids.</summary>
    internal IReadOnlyList<int> ParagraphsOf(uint slide, uint shape) => [.. AnyOf(slide).Bodies.Where(b => b.Shape == shape && b.Cell == null).SelectMany(b => b.Paragraphs)];

    /// <summary>The part of a slide, a layout or a master.</summary>
    internal string PartOf(uint slide) => AnyOf(slide).Part;

    /// <summary>The bytes of the part another names by a relationship, as they are now or in the change under way; null where there is none.</summary>
    internal byte[]? PartNamed(string part, string relationship)
    {
        if (edit != null)
            return edit.Relationship(part, relationship) is { External: false } made && edit.Exists(made.Target) ? edit.Bytes(made.Target) : null;
        return package.Relationship(part, relationship) is { External: false } link && package.Exists(link.Target) ? package.ReadBytes(link.Target) : null;
    }

    static readonly XNamespace Mc = MarkupCompatibility.Mc;

    /// <summary>An element of a shape with those that stand for it in the other alternatives of markup compatibility.</summary>
    internal static List<XElement> Twins(XElement shape)
    {
        try
        {
            return [shape, .. SlideShapes.Alternatives(shape).Where(e => e != shape)];
        }
        catch (NotSupportedException)
        {
            return [shape];
        }
    }

    /// <summary>What moves when a shape does: its element, or all its alternatives together.</summary>
    internal static XElement Unit(XElement shape) => shape.Parent is { } branch && branch.Name.Namespace == Mc && branch.Parent is { } alternatives && alternatives.Name == Mc + "AlternateContent" ? alternatives : shape;

    internal static bool IsUnit(XElement element) => element.Name == Mc + "AlternateContent" || IsShape(element);

    internal static XElement? GroupOf(XElement shape) => shape.Ancestors().FirstOrDefault(e => e.Name.LocalName is "grpSp" or "spTree") is { } holder && holder.Name.LocalName == "grpSp" ? holder : null;

    internal static SlideShapeKind KindOf(XElement shape)
    {
        switch (shape.Name.LocalName)
        {
            case "sp":
                return SlideShapeKind.Shape;
            case "cxnSp":
                return SlideShapeKind.Connector;
            case "grpSp":
                return SlideShapeKind.Group;
            case "pic":
                // A 3D model is shown by its picture to those who know no models.
                if (shape.Element(MarkupCompatibility.Annotation + "model3d") != null || Unit(shape) is var unit && unit != shape && unit.Descendants(Am3d + "model3d").Any())
                    return SlideShapeKind.Model;
                var said = shape.Elements().FirstOrDefault()?.Element(Ns.P + "nvPr");
                return said?.Element(Ns.A + "videoFile") != null || said?.Element(Ns.A + "quickTimeFile") != null ? SlideShapeKind.Video
                    : said?.Elements().Any(e => e.Name.LocalName is "audioFile" or "wavAudioFile" or "audioCd") == true ? SlideShapeKind.Audio : SlideShapeKind.Picture;
            case "graphicFrame":
                var data = shape.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
                return (string?)data?.Attribute("uri") switch
                {
                    "http://schemas.openxmlformats.org/drawingml/2006/table" => SlideShapeKind.Table,
                    "http://schemas.openxmlformats.org/drawingml/2006/chart" or "http://schemas.microsoft.com/office/drawing/2014/chartex" => SlideShapeKind.Chart,
                    "http://schemas.openxmlformats.org/drawingml/2006/diagram" => SlideShapeKind.SmartArt,
                    "http://schemas.openxmlformats.org/presentationml/2006/ole" => SlideShapeKind.Embedded,
                    _ => data?.Element(Am3d + "model3d") != null ? SlideShapeKind.Model : SlideShapeKind.Other,
                };
            case "contentPart":
                return SlideShapeKind.Ink;
            default:
                return SlideShapeKind.Other;
        }
    }

    // ---- Places

    static ObjectFrame Read(XElement? transform)
    {
        static double Number(XElement? element, string name) => element.Long(name) ?? 0;
        var (off, ext) = (transform?.Element(Ns.A + "off"), transform?.Element(Ns.A + "ext"));
        return new ObjectFrame(Number(off, "x"), Number(off, "y"), Math.Max(0, Number(ext, "cx")), Math.Max(0, Number(ext, "cy")), Number(transform, "rot") / 60000,
            (string?)transform?.Attribute("flipH") is "1" or "true", (string?)transform?.Attribute("flipV") is "1" or "true");
    }

    static ObjectFrame GroupFrame(XElement group) => Read(group.Element(Ns.P + "grpSpPr")?.Element(Ns.A + "xfrm"));

    /// <summary>Where a shape stands on its slide in EMU, a member of groups as these put it.</summary>
    internal ObjectFrame FrameOf(uint slide, XElement shape)
    {
        var frame = Read(Transform(AnyOf(slide), shape));
        // A table is as large as its columns and rows, whatever its frame says.
        if (shape.Name.LocalName == "graphicFrame" && shape.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Ns.A + "tbl") is { } table && SizesOf(slide, table) is var (columns, _, rows))
            frame = frame with { Width = Math.Round(columns.Sum() * Units.EmuPerPoint), Height = Math.Round(rows.Sum() * Units.EmuPerPoint) };
        for (var group = GroupOf(shape); group != null; group = GroupOf(group))
            frame = GroupFrame(group).Out(group, frame);
        return frame;
    }

    /// <summary>Writes a frame into a shape's own transform, which one that took its place from its layout gets.</summary>
    internal static void Write(XElement shape, ObjectFrame frame, (double X, double Y, double Width, double Height)? space = null)
    {
        SlideShapes.Place(shape, (long)Math.Round(frame.X), (long)Math.Round(frame.Y), (long)Math.Round(frame.Width), (long)Math.Round(frame.Height), null);
        var transform = shape.Name.LocalName is "graphicFrame" or "contentPart" ? shape.Elements().First(e => e.Name.LocalName == "xfrm") : (shape.Element(Ns.P + "spPr") ?? shape.Element(Ns.P + "grpSpPr"))!.Element(Ns.A + "xfrm")!;
        transform.SetAttributeValue("flipV", frame.Down ? "1" : null);
        transform.SetAttributeValue("flipH", frame.Across ? "1" : null);
        transform.SetAttributeValue("rot", Math.Round(frame.Turn * 60000) is var turn && turn == 0 ? null : ((long)turn).ToString(CultureInfo.InvariantCulture));
        // The picture an embedded object is shown by has its place once more, as PowerPoint writes it.
        foreach (var shown in shape.Name.LocalName == "graphicFrame" ? shape.Descendants(Ns.P + "oleObj").Elements(Ns.P + "pic").Elements(Ns.P + "spPr").Elements(Ns.A + "xfrm") : [])
        {
            foreach (var place in transform.Elements().Where(e => e.Name.LocalName is "off" or "ext"))
                shown.Element(place.Name)?.ReplaceAttributes(place.Attributes());
        }
        if (space is not var (x, y, width, height))
            return;
        transform.Element(Ns.A + "chOff")?.ReplaceAttributes(new XAttribute("x", (long)Math.Round(x)), new XAttribute("y", (long)Math.Round(y)));
        transform.Element(Ns.A + "chExt")?.ReplaceAttributes(new XAttribute("cx", (long)Math.Round(width)), new XAttribute("cy", (long)Math.Round(height)));
    }

    /// <summary>Gives a shape a frame on the slide; its groups fit their members anew, and connectors that hang on it follow.</summary>
    internal void PutFrame(uint slide, XElement shape, ObjectFrame frame)
    {
        SetFrame(shape, frame);
        Follow(slide, shape);
    }

    static void SetFrame(XElement shape, ObjectFrame frame)
    {
        var groups = new List<XElement>();
        for (var group = GroupOf(shape); group != null; group = GroupOf(group))
            groups.Add(group);
        for (var i = groups.Count - 1; i >= 0; i--)
            frame = GroupFrame(groups[i]).Into(groups[i], frame);
        foreach (var twin in Twins(shape))
            Write(twin, frame);
        groups.ForEach(Refitted);
    }

    /// <summary>Makes a group as large as its members need, each of which stays where it is.</summary>
    static void Refitted(XElement group)
    {
        var members = MarkupCompatibility.Shown(group).Where(IsShape).Select(e => e.Name.LocalName is "graphicFrame" or "contentPart" ? Read(e.Elements().FirstOrDefault(x => x.Name.LocalName == "xfrm")) : ObjectFrame.Of(e)).ToList();
        if (members.Count == 0)
            return;
        var (frame, space) = GroupFrame(group).Fitted(group, members);
        Write(group, frame, space);
    }

    /// <summary>Has the texts of a shape, and of those in a group, fitted anew once the change is made, and SmartArt arranged anew.</summary>
    internal void Fit(Edit edit, uint slide, XElement shape)
    {
        var part = PartOf(slide);
        // The place of a layout or a master is where the texts of slides stand, which fit it anew; its own text only shows how these look.
        if (IsPattern(slide, shape))
        {
            FitAll(edit, slides.Where(s => StandsOn(s, part)), places: true);
            return;
        }
        foreach (var diagram in (shape.Name.LocalName == "grpSp" ? Everything(shape) : [shape]).Where(IsDiagram))
            edit.Resized.Add((slide, ShapeId(diagram)));
        foreach (var fitted in (shape.Name.LocalName == "grpSp" ? Everything(shape) : [shape]).Where(e => e.Name.LocalName == "sp" && e.Element(Ns.P + "txBody") != null))
        {
            edit.Fits.Add((part, ShapeId(fitted)));
        }
    }

    // ---- Groups

    /// <summary>Puts the members of a group in its place, each where it stands.</summary>
    internal void Dissolve(Edit edit, uint slide, XElement group)
    {
        var members = group.Elements().Where(IsUnit).ToList();
        var frames = MarkupCompatibility.Shown(group).Where(IsShape).Select(e => (Shape: e, Frame: FrameOf(slide, e))).ToList();
        Unanimated(edit, slide, [.. IdsOf(group, alone: true)]);
        var place = Unit(group);
        foreach (var member in members)
        {
            member.Remove();
            place.AddBeforeSelf(member);
        }
        place.Remove();
        foreach (var (shape, frame) in frames)
            SetFrame(shape, frame);
        foreach (var link in edit.Relationships(PartOf(slide)).Where(r => r.Is("hyperlink") || r.Is("slide")).Select(r => r.Id).Where(id => Edit.Named(group).Contains(id)).ToList())
            edit.Release(PartOf(slide), [link]);
    }

    /// <summary>The ids of a shape and of those in it.</summary>
    static IEnumerable<string> IdsOf(XElement shape, bool alone = false) => alone ? [ShapeId(shape).ToString(CultureInfo.InvariantCulture)]
        : Unit(shape).DescendantsAndSelf().Where(e => e.Name.LocalName == "cNvPr").Select(e => (string?)e.Attribute("id")).OfType<string>().Distinct();

    /// <summary>Takes away what animates shapes; a timing without any animation left goes whole.</summary>
    void Unanimated(Edit edit, uint slide, HashSet<string> ids)
    {
        foreach (var timing in edit.Root(PartOf(slide)).Descendants(Ns.P + "timing").ToList())
        {
            if (SlideShapes.Unanimate(timing, ids) is (true, true))
                timing.Remove();
        }
    }

    /// <summary>Takes a shape away: its element with all alternatives, its animations, connections to it, the parts only it names.</summary>
    internal void Take(Edit edit, uint slide, XElement shape)
    {
        var (part, group) = (PartOf(slide), GroupOf(shape));
        var ids = IdsOf(shape).ToHashSet();
        var unit = Unit(shape);
        var links = Edit.Named(unit);
        SlideShapes.Connections(TreeOf(edit.Root(part))!, ids, unit).ForEach(c => c.Remove());
        Unanimated(edit, slide, ids);
        unit.Remove();
        edit.Release(part, links);
        for (var holder = group; holder != null; holder = GroupOf(holder))
        {
            var left = MarkupCompatibility.Shown(holder).Where(IsShape).ToList();
            if (left.Count == 1)
            {
                Dissolve(edit, slide, holder);
                break;
            }
            Refitted(holder);
        }
    }

    // ---- Connectors

    static XElement? Joint(XElement connector) => connector.Name.LocalName == "cxnSp" ? connector.Element(Ns.P + "nvCxnSpPr")?.Element(Ns.P + "cNvCxnSpPr") : null;

    static uint? Tie(XElement connector, bool begins, out int site)
    {
        var end = Joint(connector)?.Element(Ns.A + (begins ? "stCxn" : "endCxn"));
        site = (int)Math.Clamp(end.Long("idx") ?? 0, 0, int.MaxValue);
        return end.Long("id") is >= 0 and <= uint.MaxValue and var id ? (uint)id : null;
    }

    /// <summary>The places of a shape connectors dock at, on the slide in points, and which way a line leaves them, in degrees clockwise from the right.</summary>
    internal IReadOnlyList<(double X, double Y, double Way)> SitesOf(uint slide, XElement shape)
    {
        var frame = FrameOf(slide, shape);
        var (left, top, width, height) = (frame.X / Units.EmuPerPoint, frame.Y / Units.EmuPerPoint, frame.Width / Units.EmuPerPoint, frame.Height / Units.EmuPerPoint);
        var geometry = shape.Element(Ns.P + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom") ?? new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"));
        var (sin, cos) = Math.SinCos(frame.Turn * Math.PI / 180);
        return [.. ShapeOutline.Sites(geometry, width, height).Select(s =>
        {
            var (x, y) = ((frame.Across ? 0.5 - s.X : s.X - 0.5) * width, (frame.Down ? 0.5 - s.Y : s.Y - 0.5) * height);
            var way = s.Way;
            // A mirrored shape is left the other way about.
            if (frame.Across)
                way = 180 - way;
            if (frame.Down)
                way = -way;
            return (left + width / 2 + x * cos - y * sin, top + height / 2 + x * sin + y * cos, way + frame.Turn);
        })];
    }

    /// <summary>The two ends of a line or connector on the slide, in points.</summary>
    internal ((double X, double Y) Begin, (double X, double Y) End) EndsOf(uint slide, XElement line)
    {
        var frame = FrameOf(slide, line);
        var (left, top, width, height) = (frame.X / Units.EmuPerPoint, frame.Y / Units.EmuPerPoint, frame.Width / Units.EmuPerPoint, frame.Height / Units.EmuPerPoint);
        var (sin, cos) = Math.SinCos(frame.Turn * Math.PI / 180);
        (double, double) At(double x, double y)
        {
            (x, y) = ((frame.Across ? 0.5 - x : x - 0.5) * width, (frame.Down ? 0.5 - y : y - 0.5) * height);
            return (left + width / 2 + x * cos - y * sin, top + height / 2 + x * sin + y * cos);
        }
        return (At(0, 0), At(1, 1));
    }

    static ObjectFrame Emus(ObjectFrame points) => points with { X = points.X * Units.EmuPerPoint, Y = points.Y * Units.EmuPerPoint, Width = points.Width * Units.EmuPerPoint, Height = points.Height * Units.EmuPerPoint };

    /// <summary>Draws a straight line, or a connector as it is, from one place to another.</summary>
    static void Span(XElement line, (double X, double Y) from, (double X, double Y) to) =>
        SetFrame(line, Emus(new ObjectFrame(Math.Min(from.X, to.X), Math.Min(from.Y, to.Y), Math.Abs(to.X - from.X), Math.Abs(to.Y - from.Y), 0, to.X < from.X, to.Y < from.Y)));

    /// <summary>
    /// Leads a connector to the places it hangs on; a bent or curved one with both ends held leaves both shapes straight away (see Xlsx.Shapes.ConnectorPath: how far it goes around a shape in its way is
    /// PowerPoint's own reckoning and not done).
    /// </summary>
    internal void Route(uint slide, XElement connector)
    {
        (double X, double Y, double Way)? At(bool begins) =>
            Tie(connector, begins, out var site) is { } id && Find(slide, id) is { } shape && SitesOf(slide, shape) is var sites && site < sites.Count ? sites[site] : null;
        var (from, to) = EndsOf(slide, connector);
        var (begin, end) = (At(true), At(false));
        if (begin == null && end == null)
            return;
        if (begin is { } a)
            from = (a.X, a.Y);
        if (end is { } b)
            to = (b.X, b.Y);
        var geometry = connector.Element(Ns.P + "spPr")?.Element(Ns.A + "prstGeom");
        var preset = (string?)geometry?.Attribute("prst") ?? "";
        if (!preset.StartsWith("bentConnector", StringComparison.Ordinal) && !preset.StartsWith("curvedConnector", StringComparison.Ordinal))
        {
            Span(connector, from, to);
            return;
        }
        static int Way(double degrees) => (int)Math.Round((degrees % 360 + 360) % 360 / 90) % 4;
        // With one end loose it turns once where it can leave the shape towards the other end, else it goes about it (measured for all four sides of a rectangle, each end held).
        var (leaves, arrives) = (begin is { } first ? Way(first.Way) : 0, end is { } last ? Way(last.Way) : 0);
        var (dx, dy) = (to.X - from.X, to.Y - from.Y);
        static double Along(int way, double x, double y) => way switch { 0 => x, 1 => y, 2 => -x, _ => -y };
        if (end == null)
            arrives = Along(leaves, dx, dy) > 0 ? (leaves + (Along((leaves + 1) % 4, dx, dy) > 0 ? 3 : 1)) % 4 : leaves;
        else if (begin == null)
        {
            var axis = Along((arrives + 2) % 4, dx, dy) > 0 ? (arrives + 1) % 4 : arrives;
            leaves = Along(axis, dx, dy) > 0 ? axis : (axis + 2) % 4;
            arrives = (leaves + (Along((leaves + 1) % 4, dx, dy) > 0 ? 3 : 1)) % 4;
        }
        var (outline, parts, frame) = ConnectorPath.Of(from, to, leaves, arrives, preset[0] == 'c');
        ConnectorPath.Write(geometry!, outline, parts);
        SetFrame(connector, Emus(frame));
    }

    /// <summary>Takes the connectors that hang on a shape, or on one in it, along when it was moved, turned or got another size.</summary>
    internal void Follow(uint slide, XElement shape)
    {
        var tree = TreeOf(RootOf(PartOf(slide)));
        if (tree == null || !tree.Descendants().Any(e => e.Name == Ns.A + "stCxn" || e.Name == Ns.A + "endCxn"))
            return;
        var moved = IdsOf(shape).ToHashSet();
        var within = Unit(shape);
        foreach (var connector in Everything(tree).Where(e => Joint(e)?.Elements().Any(t => t.Name.LocalName is "stCxn" or "endCxn" && moved.Contains((string?)t.Attribute("id") ?? "")) == true).ToList())
        {
            // One that lies in the group that moved moved with it.
            if (connector != shape && !connector.Ancestors().Contains(within))
                Route(slide, connector);
        }
    }
}

using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Models;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>
/// 3D models on slides (catalog: picture.model3d): put there, turned and seen from elsewhere as PowerPoint does it, each
/// with the picture of it that programs show which know no models, drawn anew with every change.
/// </summary>
public sealed partial class PresentationDocument
{
    static readonly XNamespace Am3d = Pptx.Model3D.Am3d;

    /// <summary>
    /// Puts a 3D model on a slide, at the top of its tree, in points; returns its id on the slide. One with an animation of
    /// its own plays it as soon as the slide shows, as those PowerPoint takes in do.
    /// </summary>
    /// <param name="model">A binary glTF 2.0 file (.glb).</param>
    /// <param name="x">Where its frame begins; without it in the slide's middle.</param>
    /// <param name="width">How wide its frame is; without it as PowerPoint makes it, or as goes with the height given.</param>
    /// <param name="pose">How it stands (see <see cref="ModelConverter.Pose"/>); without it seen from the front.</param>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    public SlideShape AddModel(uint slide, byte[] model, double? x = null, double? y = null, double? width = null, double? height = null, ModelPose? pose = null)
    {
        var s = SlideOf(slide);
        // PowerPoint's own size: the room a new model may fill is four ninths of the slide's width.
        var stands = StandingModel.New(model, context.SlideWidth * 4 / 9.0);
        if (pose != null)
            stands.Set(pose);
        if (width != null || height != null)
            stands.Size(width * Units.EmuPerPoint, height * Units.EmuPerPoint);
        var raw = Parse(s);
        var tree = raw.Xml.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree") ?? throw new NotSupportedException("The slide has no shape tree.");
        var greatest = raw.Xml.Descendants().Where(e => e.Name.LocalName == "cNvPr").Select(e => e.Long("id") ?? 0).DefaultIfEmpty(0).Max();
        if (greatest >= uint.MaxValue)
            throw new NotSupportedException("The slide's shapes have used up the ids.");
        var id = (uint)(greatest + 1);
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        var links = Added(s.Part, parts, [], ("/ppt/media/model3d1.glb", ModelMarkup.ContentType, ModelMarkup.Relationship, model),
            ("/ppt/media/image1.png", "image/png", SlideList.OfficeRelationships + "/image", stands.Picture()));
        var (wide, high) = stands.View.Frame;
        var place = new XElement(Ns.A + "xfrm",
            new XElement(Ns.A + "off", new XAttribute("x", x is { } left ? Emu(left) : (long)Math.Round((context.SlideWidth - wide) / 2)), new XAttribute("y", y is { } top ? Emu(top) : (long)Math.Round((context.SlideHeight - high) / 2))),
            new XElement(Ns.A + "ext", new XAttribute("cx", (long)Math.Round(wide)), new XAttribute("cy", (long)Math.Round(high))));
        var named = new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"3D Model {id - 1}"));
        var made = ModelMarkup.OnSlide(named, place, ModelMarkup.Element(stands.View, links[0], links[1], stands.Length), links[1]);
        var changes = new List<(int Start, int End, string Text)>();
        var at = tree.Element(Ns.P + "extLst") is { } extension ? raw.Range(extension).Start : raw.Range(tree.Elements().Last()).End;
        if (tree.Element(Ns.P + "extLst") is { } after)
            after.AddBeforeSelf(made);
        else
            tree.Add(made);
        changes.Add((at, at, PartText.Xml(made)));
        if (stands.Length is { } length)
            changes.Add(Playing(raw, id, length));
        parts[s.Part] = raw.Text.Spliced(changes);
        Commit(parts, new Dictionary<string, List<List<int>>> { [s.Part] = Lists(s) });
        return new SlideShape(this, slide, id);
    }

    /// <summary>How a 3D model on a slide stands; null for a shape that is none.</summary>
    public ModelPose? ModelOf(uint slide, uint shape) => Standing(SlideOf(slide), shape)?.Stands.Pose;

    /// <summary>The file of a 3D model on a slide (.glb); null for a shape that is none.</summary>
    public byte[]? ModelFileOf(uint slide, uint shape) => Standing(SlideOf(slide), shape)?.File;

    /// <summary>
    /// Has a 3D model on a slide stand otherwise. Turned, it gets a frame that shows all of it about the same middle; once
    /// its camera is moved the frame stays as it is and shows what the camera sees.
    /// </summary>
    /// <exception cref="NotSupportedException">The shape is no 3D model.</exception>
    public void SetModel(uint slide, uint shape, ModelPose pose) => Remodel(slide, shape, m => m.Set(pose));

    /// <summary>Puts a 3D model and its camera back as they were when it was new, on request its size too.</summary>
    /// <exception cref="NotSupportedException">The shape is no 3D model.</exception>
    public void ResetModel(uint slide, uint shape, bool size = false) => Remodel(slide, shape, m => m.Reset(size ? context.SlideWidth * 4 / 9.0 : null));

    /// <summary>A model on a slide: its file, how it stands, and the elements that show it, in the XML parsed afresh.</summary>
    (byte[] File, StandingModel Stands, Raw Raw, List<XElement> Shapes, XElement Markup, XElement Frame)? Standing(Slide slide, uint shape)
    {
        var raw = Parse(slide);
        List<XElement> shapes;
        try
        {
            shapes = SlideShapes.Alternatives(raw.Of(ShapeOf(slide, shape), "shape"));
        }
        catch (NotSupportedException)
        {
            return null;
        }
        if (shapes.FirstOrDefault(e => e.Name == Ns.P + "graphicFrame" && e.Descendants(Am3d + "model3d").Any()) is not { } frame
            || frame.Descendants(Am3d + "model3d").First() is not { } markup || markup.Attribute(Ns.R + "embed")?.Value is not { } id
            || package.Relationship(slide.Part, id) is not { External: false } link || !package.Exists(link.Target)
            || frame.Element(Ns.P + "xfrm")?.Element(Ns.A + "ext") is not { } ext)
            return null;
        var file = package.ReadBytes(link.Target);
        return StandingModel.Read(file, markup, ext.Long("cx") ?? 0, ext.Long("cy") ?? 0) is { } stands ? (file, stands, raw, shapes, markup, frame) : null;
    }

    /// <summary>Changes how a model stands, gives its frame the size that goes with it and its picture anew.</summary>
    /// <param name="at">Where its frame begins in EMU; null for one about the same middle.</param>
    void Remodel(uint slide, uint shape, Action<StandingModel> change, (long X, long Y)? at = null)
    {
        var s = SlideOf(slide);
        if (Standing(s, shape) is not var (_, stands, raw, shapes, markup, frame))
            throw new NotSupportedException("The shape is no 3D model that can be read.");
        var (off, before) = (frame.Element(Ns.P + "xfrm")!.Element(Ns.A + "off"), stands.View.Frame);
        change(stands);
        var (width, height) = stands.View.Frame;
        var (x, y) = at ?? ((off.Long("x") ?? 0) + (long)Math.Round((before.Width - width) / 2), (off.Long("y") ?? 0) + (long)Math.Round((before.Height - height) / 2));
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        // The picture for programs that know no models, in the place of the one before.
        var pictures = shapes.SelectMany(e => e.Descendants()).Where(e => e.Name.LocalName == "blip" && e.Attribute(Ns.R + "embed") != null).ToList();
        var old = pictures.Select(p => p.Attribute(Ns.R + "embed")!.Value).ToHashSet();
        foreach (var id in old.Where(id => raw.Xml.Descendants().Attributes().Count(a => a.Name.Namespace == Ns.R && a.Value == id) > pictures.Count(p => p.Attribute(Ns.R + "embed")!.Value == id)).ToList())
            old.Remove(id);
        var link = Added(s.Part, parts, old, ("/ppt/media/image1.png", "image/png", SlideList.OfficeRelationships + "/image", stands.Picture()))[0];
        var whole = frame.Ancestors(MarkupCompatibility.Mc + "AlternateContent").LastOrDefault() ?? frame;
        var (start, end) = raw.Range(whole);
        foreach (var picture in pictures)
            picture.SetAttributeValue(Ns.R + "embed", link);
        ModelMarkup.Set(markup, stands.View);
        foreach (var element in shapes)
            SlideShapes.Place(element, x, y, (long)Math.Round(width), (long)Math.Round(height), null);
        parts[s.Part] = raw.Text.Spliced([(start, end, PartText.Xml(whole))]);
        Commit(parts, new Dictionary<string, List<List<int>>> { [s.Part] = Lists(s) });
    }

    /// <summary>
    /// Parts to add to a slide put among the changes, with the relationships to them, whose ids are returned, and those of
    /// some ids taken away, with their parts where nothing else leads to them.
    /// </summary>
    List<string> Added(string slide, Dictionary<string, byte[]?> parts, HashSet<string> gone, params (string Like, string Type, string Relationship, byte[] Bytes)[] added)
    {
        var relationships = SlideList.RelationshipsOf(slide);
        var known = package.Exists(relationships) ? package.Relationships(slide).ToList() : [];
        var ids = known.Select(r => r.Id).ToList();
        var (made, types) = (new List<(string Id, string Type, string Target)>(), new List<(string Part, string Type)>());
        foreach (var (like, type, relationship, bytes) in added)
        {
            var name = SlideList.FreeName(package, like, parts.Keys.ToHashSet(StringComparer.OrdinalIgnoreCase));
            var id = SlideList.NextRelationshipId(ids);
            ids.Add(id);
            parts[name] = bytes;
            types.Add((name, type));
            made.Add((id, relationship, SlideList.Relative(slide, name)));
        }
        var left = known.Where(r => gone.Contains(r.Id) && !r.External).Select(r => r.Target).ToHashSet(StringComparer.OrdinalIgnoreCase);
        left.ExceptWith(known.Where(r => !gone.Contains(r.Id) && !r.External).Select(r => r.Target));
        if (left.Count > 0)
            left.ExceptWith(package.PartNames.Where(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && p != slide).SelectMany(package.Relationships).Where(r => !r.External).Select(r => r.Target).ToList());
        foreach (var part in left)
            parts[part] = null;
        parts[relationships] = SlideList.Relationships(package.Exists(relationships) ? package.ReadBytes(relationships) : null, made, gone);
        parts["/[Content_Types].xml"] = SlideList.ContentTypes(package.ReadBytes("/[Content_Types].xml"), types, left);
        return [.. made.Select(m => m.Id)];
    }

    /// <summary>The change to a slide that has a model's own animation run with it from the beginning, again and again.</summary>
    static (int Start, int End, string Text) Playing(Raw raw, uint shape, long length)
    {
        var p = Ns.P;
        var number = raw.Xml.Descendants(p + "cTn").Select(e => e.Long("id") ?? 0).DefaultIfEmpty(0).Max();
        XAttribute Id() => new("id", ++number);
        XElement Begins(string delay, params object[] more) => new(p + "stCondLst", new XElement(p + "cond", new XAttribute("delay", delay)), more);
        XElement Of(XElement time) => new(p + "par", time);
        XElement Value(string at, string value) => new(p + "tav", new XAttribute("tm", at), new XElement(p + "val", new XElement(p + "fltVal", new XAttribute("val", value))));
        // The sequence's own number comes first where there is none yet.
        var sequence = raw.Xml.Descendants(p + "cTn").FirstOrDefault(e => (string?)e.Attribute("nodeType") == "mainSeq");
        var (root, main) = sequence == null ? (Id(), Id()) : (null!, new XAttribute(sequence.Attribute("id") ?? new XAttribute("id", 2)));
        var plays = Of(new XElement(p + "cTn", Id(), new XAttribute("fill", "hold"),
            Begins("indefinite", new XElement(p + "cond", new XAttribute("evt", "onBegin"), new XAttribute("delay", 0), new XElement(p + "tn", new XAttribute("val", main.Value)))),
            new XElement(p + "childTnLst", Of(new XElement(p + "cTn", Id(), new XAttribute("fill", "hold"), Begins("0"),
                new XElement(p + "childTnLst", Of(new XElement(p + "cTn", Id(), new XAttribute("presetID", 100), new XAttribute("presetClass", "emph"), new XAttribute("presetSubtype", 1),
                    new XAttribute("repeatCount", "indefinite"), new XAttribute("fill", "hold"), new XAttribute("nodeType", "withEffect"), Begins("0"),
                    new XElement(p + "childTnLst", new XElement(p + "anim", new XAttribute("calcmode", "lin"), new XAttribute("valueType", "num"),
                        new XElement(p + "cBhvr", new XElement(p + "cTn", Id(), new XAttribute("dur", length), new XAttribute("fill", "hold")),
                            new XElement(p + "tgtEl", new XElement(p + "spTgt", new XAttribute("spid", shape))), new XElement(p + "attrNameLst", new XElement(p + "attrName", "embedded1"))),
                        new XElement(p + "tavLst", Value("0", "0"), Value("100000", "1"))))))))))));
        if (sequence != null)
        {
            if (sequence.Element(p + "childTnLst") is { } children && raw.Range(children) is var range)
            {
                children.AddFirst(plays);
                return (range.Start, range.End, PartText.Xml(children));
            }
            var whole = raw.Range(sequence);
            sequence.Add(new XElement(p + "childTnLst", plays));
            return (whole.Start, whole.End, PartText.Xml(sequence));
        }
        XElement On(string name, string evt) => new(p + name, new XElement(p + "cond", new XAttribute("evt", evt), new XAttribute("delay", 0), new XElement(p + "tgtEl", new XElement(p + "sldTgt"))));
        var made = new XElement(p + "seq", new XAttribute("concurrent", 1), new XAttribute("nextAc", "seek"),
            new XElement(p + "cTn", main, new XAttribute("dur", "indefinite"), new XAttribute("nodeType", "mainSeq"), new XElement(p + "childTnLst", plays)), On("prevCondLst", "onPrev"), On("nextCondLst", "onNext"));
        // A slide whose timing holds only its media, or none.
        if (raw.Xml.Descendants(p + "cTn").FirstOrDefault(e => (string?)e.Attribute("nodeType") == "tmRoot") is { } time && raw.Range(time) is var of)
        {
            if (time.Element(p + "childTnLst") is { } list)
                list.AddFirst(made);
            else
                time.Add(new XElement(p + "childTnLst", made));
            return (of.Start, of.End, PartText.Xml(time));
        }
        var timing = new XElement(p + "timing", new XElement(p + "tnLst", Of(new XElement(p + "cTn", root, new XAttribute("dur", "indefinite"), new XAttribute("restart", "never"), new XAttribute("nodeType", "tmRoot"), new XElement(p + "childTnLst", made)))));
        var slide = raw.Xml.Root!;
        var (from, to) = slide.Element(p + "timing") is { } empty ? raw.Range(empty) : raw.Range(slide.Elements().TakeWhile(e => e.Name != p + "extLst").Last()) is var before ? (before.End, before.End) : default;
        slide.Add(timing);
        return (from, to, PartText.Xml(timing));
    }
}

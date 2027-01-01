using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

// Copies of shapes within a presentation and from one into another, with the parts of the file they show.
public sealed partial class PresentationDocument
{
    /// <summary>The placeholders of the layout and the master a slide's placeholder takes its look from, the nearest first.</summary>
    internal List<XElement> ChainOf(uint slide, XElement shape)
    {
        var chain = new List<XElement>();
        if (Placeholders.Ph(shape) is not { } ph)
            return chain;
        var at = At(slide);
        if (at.Layout != null)
        {
            if (Placeholders.InLayout(at.Layout, ph) is { } inLayout)
            {
                chain.Add(inLayout);
                ph = Placeholders.Ph(inLayout)!;
            }
            else if (!Placeholders.Unindexed(ph))
                return chain;
        }
        if (Placeholders.InMaster(at.Master, ph) is { } inMaster)
            chain.Add(inMaster);
        return chain;
    }

    /// <summary>The style the master gives the text of a slide's shape: that of titles, of texts or of all else.</summary>
    internal XElement? UsualOf(uint slide, XElement shape)
    {
        var kind = Placeholders.TextStyle(Placeholders.Ph(shape) is { } ph ? Placeholders.Type(ph) : null);
        return At(slide).Master?.Root?.Element(Ns.P + "txStyles")?.Element(Ns.P + kind + "Style");
    }

    /// <summary>Whether a relationship of a kind names something a shape shows or holds, which its copy takes along.</summary>
    static bool IsShown(string kind) => Owned.Contains(kind)
        || kind is "image" or "video" or "audio" or "media" or "hdphoto" or "themeOverride" or "vmlDrawing" or "model3d" or "ctrlProp" or "control" or "activeXControlBinary" or "customXml" or "customXmlProps" or "tags" or "ink";

    /// <summary>
    /// Puts a copy of a shape on a slide of this presentation, over all others, with new ids and the parts it shows: those of the same presentation that are shared (pictures, media) shared, a chart, a diagram or
    /// an embedded file copied with all it holds.
    /// </summary>
    /// <param name="from">The presentation it comes from.</param>
    /// <param name="shape">Its element there.</param>
    /// <param name="slide">The slide it comes to.</param>
    internal SlideShape Copied(PresentationDocument from, uint fromSlide, XElement shape, uint slide, double? x, double? y) => Edited(edit =>
    {
        string source = from.PartOf(fromSlide), target = PartOf(slide);
        var frame = from.FrameOf(fromSlide, shape);
        var root = edit.Root(target);
        var unit = Unit(shape);
        var copy = new XElement(unit);
        // Prefixes that attributes name by their letters alone (mc:Choice Requires) mean the same in the copy.
        foreach (var prefix in unit.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName is "Requires" or "Ignorable").SelectMany(a => a.Value.Split(' ', StringSplitOptions.RemoveEmptyEntries)).Distinct())
        {
            if (unit.GetNamespaceOfPrefix(prefix) is { } space && copy.Attribute(XNamespace.Xmlns + prefix) == null)
                copy.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }
        // New ids throughout; a name PowerPoint made of the id is made of the new one.
        var next = NextId(root);
        var ids = new Dictionary<string, uint>();
        foreach (var named in copy.DescendantsAndSelf().Where(e => e.Name.LocalName == "cNvPr").ToList())
        {
            var had = (string?)named.Attribute("id") ?? "";
            if (!ids.TryGetValue(had, out var id))
                ids[had] = id = next++;
            named.SetAttributeValue("id", id);
            var isPlaceholder = named.Parent?.Element(Ns.P + "nvPr")?.Element(Ns.P + "ph") != null;
            if (!isPlaceholder && uint.TryParse(had, NumberStyles.None, CultureInfo.InvariantCulture, out var old) && (string?)named.Attribute("name") is { } name && name.EndsWith($" {old - 1}", StringComparison.Ordinal))
                named.SetAttributeValue("name", name[..(name.LastIndexOf(' ') + 1)] + (id - 1).ToString(CultureInfo.InvariantCulture));
            // The number that tells it apart from all others is not the copy's.
            named.Elements(Ns.A + "extLst").Elements().Where(e => (string?)e.Attribute("uri") == "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}").Remove();
            named.Elements(Ns.A + "extLst").Where(e => !e.HasElements).Remove();
        }
        foreach (var tie in copy.Descendants().Where(e => e.Name == Ns.A + "stCxn" || e.Name == Ns.A + "endCxn").ToList())
        {
            if (ids.TryGetValue((string?)tie.Attribute("id") ?? "", out var id))
                tie.SetAttributeValue("id", id);
            else
                tie.Remove();
        }
        var made = MarkupCompatibility.Shown(new XElement("all", copy)).First();
        var chosen = copy.Name == Mc + "AlternateContent" ? copy.Descendants().First(e => (string?)e.Elements().FirstOrDefault()?.Element(Ns.P + "cNvPr")?.Attribute("id") == (string?)made.Elements().First().Element(Ns.P + "cNvPr")?.Attribute("id")) : copy;
        // A placeholder finds its place on the slide, or stands for itself.
        var stays = false;
        if (Placeholders.Ph(shape) is { } ph)
        {
            stays = Takes(slide, root, ph);
            if (!stays)
            {
                foreach (var each in copy.Name == Mc + "AlternateContent" ? copy.Elements().Elements().Where(IsShape).ToList() : [copy])
                    SlideWords.Free(each, from.ChainOf(fromSlide, shape), from.UsualOf(fromSlide, shape));
            }
        }
        // An element with a parent would be copied once more on its way into the slide, and the copy keep the names of what it shows.
        copy.Remove();
        Lay(root, copy);
        Linked(edit, from, source, target, copy);
        var result = new SlideShape(this, slide, ids[(string?)shape.Elements().First().Elements().First(e => e.Name.LocalName == "cNvPr").Attribute("id") ?? ""]);
        if (!stays || x != null || y != null || Transform(from.SlideOf(fromSlide), shape)?.Parent?.Parent == shape)
            PutFrame(slide, result.Element, frame with { X = x ?? frame.X, Y = y ?? frame.Y });
        Animated(edit, from, fromSlide, slide, ids);
        return result;
    });

    /// <summary>Gives copies of shapes the effects of these (see SlideTiming.Copies).</summary>
    /// <param name="ids">The ids the shapes have, and those of their copies.</param>
    internal void Animated(Edit edit, PresentationDocument from, uint fromSlide, uint slide, IReadOnlyDictionary<string, uint> ids)
    {
        var source = from.RootOf(from.PartOf(fromSlide));
        if (!source.Descendants(Ns.P + "spTgt").Any(t => ids.ContainsKey((string?)t.Attribute("spid") ?? "")))
            return;
        Timed(slide, (_, timing) => timing.Copies(source, ids, copy => Linked(edit, from, from.PartOf(fromSlide), PartOf(slide), copy)).Count);
    }

    /// <summary>Whether a slide's layout has a place for a placeholder that no other takes yet.</summary>
    bool Takes(uint slide, XElement root, XElement ph) =>
        At(slide).Layout is { } layout && Placeholders.InLayout(layout, ph) is { } place && Placeholders.Type(Placeholders.Ph(place)!) == Placeholders.Type(ph)
        && !Everything(TreeOf(root)).Select(Placeholders.Ph).OfType<XElement>().Any(other => Placeholders.InLayout(layout, other) == place);

    /// <summary>Gives a copy the relationships it names, to the parts it shows or to copies of these.</summary>
    static void Linked(Edit edit, PresentationDocument from, string source, string target, XElement copy)
    {
        var same = from == edit.Document;
        IReadOnlyList<Relationship> Of(string part) => same ? edit.Relationships(part) : from.package.Relationships(part);
        var copies = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        string Part(string part)
        {
            if (copies.TryGetValue(part, out var known))
                return known;
            var (bytes, type) = same ? (edit.Bytes(part), edit.ContentType(part)) : (from.package.ReadBytes(part), from.package.ContentType(part));
            if (part.StartsWith("/ppt/media/", StringComparison.OrdinalIgnoreCase))
                return copies[part] = edit.Medium(bytes, Path.GetExtension(part), type, Path.GetFileNameWithoutExtension(part).TrimEnd("0123456789".ToCharArray()) is { Length: > 0 } stem ? stem : "image");
            var name = copies[part] = edit.Add(part, type, bytes);
            foreach (var link in Of(part))
            {
                var kind = link.Type[(link.Type.LastIndexOf('/') + 1)..];
                if (link.External)
                    edit.RelateAs(name, link.Id, link.Type, link.Target, external: true);
                else if (IsShown(kind) && (same ? edit.Exists(link.Target) : from.package.Exists(link.Target)))
                    edit.RelateAs(name, link.Id, link.Type, Part(link.Target));
            }
            return name;
        }

        foreach (var id in Edit.Named(copy))
        {
            var link = Of(source).FirstOrDefault(r => r.Id == id);
            var kind = link?.Type[(link.Type.LastIndexOf('/') + 1)..];
            string? made = null;
            if (link is { External: true })
                made = edit.Relate(target, link.Type, link.Target, external: true);
            else if (link != null && kind == "slide")
                made = same ? edit.Relate(target, link.Type, link.Target) : null;
            else if (link != null && (same ? edit.Exists(link.Target) : from.package.Exists(link.Target)) && IsShown(kind!))
                made = edit.Relate(target, link.Type, same && kind is "image" or "video" or "audio" or "media" or "hdphoto" or "model3d" && same ? link.Target : Part(link.Target));
            foreach (var attribute in copy.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R && a.Value == id && a.Parent!.Annotation<Relinked>() == null).ToList())
            {
                if (made != null)
                    attribute.Value = Relinked.Mark + made;
                else if (attribute.Parent!.Name.LocalName is "hlinkClick" or "hlinkMouseOver" or "hlinkHover" && attribute.Parent.Parent != null)
                    attribute.Parent.Remove();
                else
                    attribute.Value = "";
            }
        }
        // Marked while others were still to come, whose names may be the same.
        foreach (var attribute in copy.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R && a.Value.StartsWith(Relinked.Mark, StringComparison.Ordinal)).ToList())
            attribute.Value = attribute.Value[Relinked.Mark.Length..];
        // A diagram has shapes of its own, which its data names by a relationship of the slide.
        foreach (var names in copy.DescendantsAndSelf(XName.Get("relIds", DiagramUri)))
        {
            if (edit.Relationship(target, (string?)names.Attribute(Ns.R + "dm")) is not { External: false } data || edit.Shapes(data.Target) is not { } shapes)
                continue;
            if (Of(source).FirstOrDefault(r => r.Id == shapes.Value) is { External: false } link && (same ? edit.Exists(link.Target) : from.package.Exists(link.Target)))
                shapes.Value = edit.Relate(target, link.Type, Part(link.Target));
            else
                shapes.Remove();
        }
    }

    /// <summary>How a relationship is marked that a copy has already.</summary>
    sealed class Relinked
    {
        public const string Mark = "\u0001";
    }
}

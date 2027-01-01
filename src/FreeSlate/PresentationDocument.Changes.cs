using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>
/// Changing a presentation in the XML of its parts (catalog: package.opc): copies of parts are changed as trees, and what became different
/// is written into the bytes the parts had (see Opc.PartDraft). Parts, their relationships and their content types come and go with the
/// change, which is one version of the presentation however much it touches.
/// </summary>
public sealed partial class PresentationDocument
{
    /// <summary>The change under way; null between changes.</summary>
    Edit? edit;

    /// <summary>
    /// Does a change, which becomes a version of the presentation, or a part of the change under way. Where it fails the presentation stays
    /// as it was; where nothing is different afterwards there is no version.
    /// </summary>
    internal T Edited<T>(Func<Edit, T> change)
    {
        if (edit != null)
            return change(edit);
        var under = edit = new Edit(this);
        T result;
        Dictionary<string, byte[]?> parts;
        Dictionary<string, List<List<int>>> lists;
        try
        {
            result = change(under);
            foreach (var (slide, shape) in under.Resized)
                Rearrange(slide, shape);
            (parts, lists) = under.Finished();
        }
        finally
        {
            edit = null;
        }
        if (parts.Count == 0)
            return result;
        Commit(parts, lists);
        foreach (var fits in under.Fits.GroupBy(f => f.Slide))
        {
            if (slides.FirstOrDefault(s => s.Part == fits.Key) is { } s || pages.TryGetValue(fits.Key, out s))
                Refit(s, fits.Select(f => f.Shape).ToHashSet());
        }
        return result;
    }

    internal void Edited(Action<Edit> change) => Edited(e =>
    {
        change(e);
        return true;
    });

    /// <summary>Does several changes as one, which is undone in one step. Where one of them fails, by an exception, the presentation is again what it was before the first.</summary>
    public void Together(Action changes)
    {
        ArgumentNullException.ThrowIfNull(changes);
        var had = version;
        try
        {
            changes();
        }
        catch
        {
            while (version > had)
                Undo();
            if (version + 1 < versions.Count)
                versions.RemoveRange(version + 1, versions.Count - version - 1);
            throw;
        }
        if (version > had + 1)
            Combine(version - had);
    }

    /// <summary>
    /// The parts of a presentation while they are changed: copies of what they hold (see Root), new parts and those that go, and what relates
    /// one to another.
    /// </summary>
    internal sealed class Edit(PresentationDocument document)
    {
        readonly OpcPackage package = document.package;
        readonly Dictionary<string, PartDraft> drafts = new(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, XElement> made = new(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, byte[]?> parts = new(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, string> types = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The relationships the XML of slides, layouts and masters named before the change: those it names no more go with what only they led to.</summary>
        readonly Dictionary<string, List<string>> named = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The ids shapes without one of their own were given in the parts under change (see SlideShapes.Number).</summary>
        readonly Dictionary<string, IReadOnlyList<(XElement Named, string? Was, uint Id)>> numbered = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Parts a relationship was taken from, which go where no other names them.</summary>
        readonly HashSet<string> loose = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The slides' shapes whose texts are to be fitted anew once the change is made (see Refit).</summary>
        public HashSet<(string Slide, uint Shape)> Fits { get; } = [];

        /// <summary>The SmartArt diagrams of slides that got another size, whose shapes are arranged anew at the end of the change.</summary>
        public HashSet<(uint Slide, uint Shape)> Resized { get; } = [];

        public PresentationDocument Document => document;

        public bool Exists(string part) => made.ContainsKey(part) || (parts.TryGetValue(part, out var bytes) ? bytes != null : package.Exists(part));

        /// <summary>The root of a part's XML, to be changed.</summary>
        /// <exception cref="NotSupportedException">The presentation is a strict one, whose names are others.</exception>
        public XElement Root(string part)
        {
            if (made.TryGetValue(part, out var root))
                return root;
            if (!drafts.TryGetValue(part, out var draft))
            {
                drafts[part] = draft = new PartDraft(Bytes(part));
                if (draft.Root.Name.NamespaceName.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal))
                    throw new NotSupportedException("The presentation is not in the transitional names of PresentationML (a strict presentation).");
                if (draft.Root.Name.LocalName is "sld" or "notes" or "sldLayout" or "sldMaster")
                    named[part] = Named(draft.Root);
                if (draft.Root.Name.LocalName is "sld" or "sldLayout" or "sldMaster" && SlideShapes.Number(draft.Root, write: true) is { Count: > 0 } given)
                    numbered[part] = given;
            }
            return draft.Root;
        }

        /// <summary>A part's bytes, as they were before the change where it is one of XML.</summary>
        public byte[] Bytes(string part) => parts.TryGetValue(part, out var bytes) ? bytes ?? throw new KeyNotFoundException($"The part {part} was taken away.") : package.ReadBytes(part);

        /// <summary>A name for a new part like another's: this one where it has no number and is free, else with the next free number.</summary>
        public string Free(string like) => !char.IsAsciiDigit(Path.GetFileNameWithoutExtension(like).LastOrDefault('0')) && !Exists(like) && !package.Exists(like) ? like : SlideList.FreeName(package, like, parts.Keys.Concat(made.Keys).ToHashSet(StringComparer.OrdinalIgnoreCase));

        /// <summary>Adds a part of XML, under a name with the next free number; gives the name.</summary>
        public string Add(string like, string type, XElement root)
        {
            var name = Free(like);
            _ = root.Document ?? new XDocument(root);
            (made[name], types[name]) = (root, type);
            return name;
        }

        /// <summary>Adds a part of any bytes, under a name with the next free number; gives the name.</summary>
        public string Add(string like, string type, byte[] bytes)
        {
            var name = Free(like);
            (parts[name], types[name]) = (bytes, type);
            return name;
        }

        /// <summary>Gives a part that is not changed as a tree other bytes.</summary>
        public void Replace(string part, byte[] bytes) => parts[part] = bytes;

        public string ContentType(string part) => types.GetValueOrDefault(part) ?? package.ContentType(part);

        /// <summary>The name a picture's (or another medium's) part has already, or gets.</summary>
        public string Medium(byte[] bytes, string extension, string type, string stem = "image")
        {
            // The sounds of effects (audio1.wav) and those that lie on slides (media1.wav) never share a part: PowerPoint refuses the file then.
            bool IsIt(string name) => name.StartsWith("/ppt/media/", StringComparison.OrdinalIgnoreCase) && Path.GetExtension(name).Equals(extension, StringComparison.OrdinalIgnoreCase)
                && (extension != ".wav" || Path.GetFileName(name).StartsWith(stem, StringComparison.OrdinalIgnoreCase)) && Exists(name) && Bytes(name).AsSpan().SequenceEqual(bytes);
            return parts.Keys.Concat(package.PartNames).FirstOrDefault(IsIt) ?? Add($"/ppt/media/{stem}1{extension}", type, bytes);
        }

        /// <summary>Has a part name a picture; gives the relationship.</summary>
        /// <exception cref="ArgumentException">The bytes are no picture PowerPoint takes.</exception>
        public string Picture(string part, byte[] picture)
        {
            var (extension, type) = Xlsx.Drawings.DrawingMarkup.PictureType(picture) ?? throw new ArgumentException("The bytes are no picture a presentation takes: PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.", nameof(picture));
            return Relate(part, "image", Medium(picture, extension, type));
        }

        static string Links(string part) => OpcPackage.RelationshipsPart(part);

        /// <summary>What a part relates to as the change leaves it.</summary>
        public IReadOnlyList<Relationship> Relationships(string part)
        {
            var links = Links(part);
            if (drafts.ContainsKey(links) || made.ContainsKey(links))
                return OpcPackage.Parsed(part, Root(links).Document!);
            return parts.ContainsKey(part) && !package.Exists(part) || made.ContainsKey(part) ? [] : package.Relationships(part);
        }

        public Relationship? Relationship(string part, string? id) => id == null ? null : Relationships(part).FirstOrDefault(r => r.Id == id);

        static readonly XNamespace Rel = SlideList.RelationshipsNs;

        /// <summary>Relates a part to another, or to something outside of the file; gives the relationship's id, the one there is where they are related so already.</summary>
        public string Relate(string part, string type, string target, bool external = false)
        {
            if (!type.Contains(':'))
                type = SlideList.OfficeRelationships + "/" + type;
            if (Relationships(part).FirstOrDefault(r => r.External == external && r.Type == type && string.Equals(r.Target, target, external ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase)) is { } known)
                return known.Id;
            var links = Links(part);
            if (!Exists(links))
                made[links] = new XDocument(new XElement(Rel + "Relationships")).Root!;
            var root = Root(links);
            var id = SlideList.NextRelationshipId(root.Elements(Rel + "Relationship").Select(r => (string?)r.Attribute("Id") ?? ""));
            root.Add(new XElement(Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", external ? target : SlideList.Relative(part, target)),
                external ? new XAttribute("TargetMode", "External") : null));
            return id;
        }

        /// <summary>Relates a new part under an id its XML names already.</summary>
        public void RelateAs(string part, string id, string type, string target, bool external = false)
        {
            var links = Links(part);
            if (!Exists(links))
                made[links] = new XDocument(new XElement(Rel + "Relationships")).Root!;
            Root(links).Add(new XElement(Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", external ? target : SlideList.Relative(part, target)),
                external ? new XAttribute("TargetMode", "External") : null));
        }

        /// <summary>Has a relationship of a part lead to another part of the same kind; the one it led to goes where nothing else names it.</summary>
        public void Retarget(string part, string id, string target)
        {
            if (Relationship(part, id) is not { External: false } link || string.Equals(link.Target, target, StringComparison.OrdinalIgnoreCase))
                return;
            Root(Links(part)).Elements(Rel + "Relationship").First(r => (string?)r.Attribute("Id") == id).SetAttributeValue("Target", SlideList.Relative(part, target));
            loose.Add(link.Target);
        }

        /// <summary>Takes a relationship of a part away; the part it names goes where nothing else names it.</summary>
        public void Unrelate(string part, string id)
        {
            if (Relationship(part, id) is not { } link)
                return;
            Root(Links(part)).Elements(Rel + "Relationship").Where(r => (string?)r.Attribute("Id") == id).Remove();
            if (!link.External)
                loose.Add(link.Target);
        }

        /// <summary>Takes those of some relationships of a part away that nothing in it names any more.</summary>
        public void Release(string part, IEnumerable<string> ids)
        {
            var named = Root(part).DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R).Select(a => a.Value).ToHashSet();
            foreach (var id in ids.Distinct().Where(id => !named.Contains(id)).ToList())
            {
                // The shapes of a SmartArt diagram are named by its data, not by its frame.
                if (Relationship(part, id) is { External: false } link && link.Is("diagramData") && Shapes(link.Target) is { } shapes && !named.Contains(shapes.Value))
                    Unrelate(part, shapes.Value);
                Unrelate(part, id);
            }
        }

        /// <summary>The attribute by which the data of a SmartArt diagram names its shapes among the relationships of its slide; null where it names none.</summary>
        public XAttribute? Shapes(string data)
        {
            if (!Exists(data))
                return null;
            try
            {
                return DiagramDesk.Naming(Root(data));
            }
            catch (System.Xml.XmlException)
            {
                return null;
            }
        }

        /// <summary>The relationships an element and what is in it name.</summary>
        public static List<string> Named(XElement element) => [.. element.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R).Select(a => a.Value).Distinct()];

        /// <summary>Takes a part away with its relationships, and what only it named.</summary>
        public void Remove(string part)
        {
            if (!Exists(part))
                return;
            foreach (var link in Relationships(part).Where(r => !r.External))
                loose.Add(link.Target);
            foreach (var name in new[] { part, Links(part) })
            {
                drafts.Remove(name);
                made.Remove(name);
                types.Remove(name);
                if (package.Exists(name))
                    parts[name] = null;
                else
                    parts.Remove(name);
            }
        }

        /// <summary>The parts that go with those that were let loose.</summary>
        void Sweep()
        {
            while (loose.Count > 0)
            {
                var asked = loose.Where(Exists).ToHashSet(StringComparer.OrdinalIgnoreCase);
                loose.Clear();
                if (asked.Count == 0)
                    return;
                foreach (var part in package.PartNames.Concat(parts.Keys).Concat(made.Keys).Where(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && Exists(p)).Distinct(StringComparer.OrdinalIgnoreCase).Append("/").ToList())
                {
                    foreach (var link in Relationships(part).Where(r => !r.External && !string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase)))
                        asked.Remove(link.Target);
                }
                foreach (var part in asked)
                    Remove(part);
            }
        }

        /// <summary>The parts that are others after the change, with the ids of the paragraphs of the slides among them.</summary>
        public (Dictionary<string, byte[]?> Parts, Dictionary<string, List<List<int>>> Lists) Finished()
        {
            foreach (var (part, draft) in drafts.Where(d => named.ContainsKey(d.Key) && Exists(d.Key)).ToList())
                document.Renew(this, part, draft.Root);
            foreach (var (part, before) in named.Where(n => Exists(n.Key)).ToList())
                Release(part, before);
            Sweep();
            var result = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
            var lists = new Dictionary<string, List<List<int>>>(StringComparer.OrdinalIgnoreCase);
            foreach (var (part, bytes) in parts)
            {
                if (bytes != null ? !package.Exists(part) || !package.ReadBytes(part).AsSpan().SequenceEqual(bytes) : package.Exists(part))
                    result[part] = bytes;
            }
            foreach (var (part, root) in made)
                result[part] = SlideList.Document(root);
            Typed(result);
            foreach (var (part, draft) in drafts.Where(d => !parts.TryGetValue(d.Key, out var bytes) || bytes != null))
            {
                if (draft.Changed() is not { } changed || numbered.TryGetValue(part, out var given) && Untouched(draft, given))
                    continue;
                result[part] = changed;
                if (document.known.TryGetValue(part, out var slide) && draft.Root.Name == Ns.P + "sld" || document.pages.TryGetValue(part, out slide))
                    lists[part] = Numbered(draft, slide);
            }
            foreach (var (part, root) in made.Where(m => m.Value.Name == Ns.P + "sld"))
                lists[part] = [.. Bodies(root.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree")).Select(b => b.Body.Elements(Ns.A + "p").Select(_ => ++document.lastId).ToList())];
            return (result, lists);
        }

        /// <summary>Whether nothing changed in a part but that shapes got ids: then it stays as it is.</summary>
        static bool Untouched(PartDraft draft, IReadOnlyList<(XElement Named, string? Was, uint Id)> given)
        {
            foreach (var (shape, was, _) in given)
                shape.SetAttributeValue("id", was);
            var untouched = draft.Changed() == null;
            foreach (var (shape, _, id) in given)
                shape.SetAttributeValue("id", id);
            return untouched;
        }

        /// <summary>The ids of a slide's paragraphs after the change: those that were there keep theirs.</summary>
        List<List<int>> Numbered(PartDraft draft, Slide slide)
        {
            var known = new Dictionary<int, int>();
            foreach (var body in slide.Bodies)
            {
                foreach (var (p, id) in body.Element.Elements(Ns.A + "p").Zip(body.Paragraphs))
                    known[draft.StartOf(p)] = id;
            }
            var used = new HashSet<int>();
            return [.. Bodies(draft.Root.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree")).Select(b => b.Body.Elements(Ns.A + "p")
                .Select(p => draft.Start(p) is { } start && known.TryGetValue(start, out var id) && used.Add(id) ? id : ++document.lastId).ToList())];
        }

        static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";

        /// <summary>Says the content types of new parts, of media once for all files of an extension as PowerPoint does, and no longer those of parts that are gone.</summary>
        void Typed(Dictionary<string, byte[]?> result)
        {
            var gone = result.Where(p => p.Value == null).Select(p => p.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var come = types.Where(t => result.GetValueOrDefault(t.Key) != null).ToList();
            var related = result.Any(p => p.Value != null && p.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase));
            if (gone.Count == 0 && come.Count == 0 && !related)
                return;
            var root = Root(OpcPackage.ContentTypesPart);
            if (related && SlideList.Related(root) is { } relationships)
                root.AddFirst(relationships);
            root.Elements(Ct + "Override").Where(o => gone.Contains((string?)o.Attribute("PartName") ?? "")).Remove();
            foreach (var (part, type) in come)
            {
                var extension = Path.GetExtension(part).TrimStart('.');
                var usual = root.Elements(Ct + "Default").FirstOrDefault(d => string.Equals((string?)d.Attribute("Extension"), extension, StringComparison.OrdinalIgnoreCase));
                var own = root.Elements(Ct + "Override").FirstOrDefault(o => string.Equals((string?)o.Attribute("PartName"), part, StringComparison.OrdinalIgnoreCase));
                if (usual != null && (string?)usual.Attribute("ContentType") == type)
                    own?.Remove();
                else if (usual == null && !extension.Equals("xml", StringComparison.OrdinalIgnoreCase) && part.StartsWith("/ppt/media/", StringComparison.OrdinalIgnoreCase))
                {
                    var said = new XElement(Ct + "Default", new XAttribute("Extension", extension), new XAttribute("ContentType", type));
                    if (root.Elements(Ct + "Default").LastOrDefault() is { } last)
                        last.AddAfterSelf(said);
                    else
                        root.AddFirst(said);
                }
                else if (own != null)
                    own.SetAttributeValue("ContentType", type);
                else
                    root.Add(new XElement(Ct + "Override", new XAttribute("PartName", part), new XAttribute("ContentType", type)));
            }
        }
    }
}

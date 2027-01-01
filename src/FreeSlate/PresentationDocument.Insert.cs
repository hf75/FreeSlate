using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

// Slides of another presentation put into this one, as PowerPoint's "Reuse Slides" does.
public sealed partial class PresentationDocument
{
    const string LayoutType = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml", MasterType = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml";

    /// <summary>
    /// Puts slides of another presentation into this one, with their notes, comments, transitions and effects and all they show; the other one stays as it is. They take the design of the slide before them, as in
    /// PowerPoint (measured): each gets the layout of its kind here, one that is missing here comes along, and a background of its own goes. Or they keep their looks and bring their design along, a master with all its
    /// layouts, which is there once however often slides of it come. Slides of another size are made larger or smaller to fit, and a link leads to the copy of its slide, or goes where that does not come along.
    /// </summary>
    /// <param name="index">The place the first of them gets.</param>
    /// <param name="from">The other presentation; this one too, for copies of slides.</param>
    /// <param name="slides">The ids of its slides in the order they are to have; all of them where left out.</param>
    /// <param name="keepsDesign">Whether they keep their looks ("Keep Source Formatting").</param>
    /// <returns>The ids of the new slides.</returns>
    public IReadOnlyList<uint> InsertSlides(int index, PresentationDocument from, IReadOnlyList<uint>? slides = null, bool keepsDesign = false)
    {
        ArgumentNullException.ThrowIfNull(from);
        if (index < 0 || index > this.slides.Count)
            throw new ArgumentOutOfRangeException(nameof(index), index, "The place lies outside the list of slides.");
        List<uint> wanted = [.. slides ?? [.. from.slides.Select(s => s.Id)]];
        wanted.ForEach(slide => from.SlideOf(slide));
        if (wanted.Count == 0)
            return [];
        var fits = (from.context.SlideWidth, from.context.SlideHeight) == (context.SlideWidth, context.SlideHeight);
        if (from != this && from.package.Foreign == null && fits)
            return Taken(index, from, wanted, keepsDesign);
        // What is to be changed first, the size, is changed in a copy.
        using var copy = Open(from.ToArray(), null, fonts, context.Culture, carriedFirst);
        if (!fits)
            copy.SetSlideSize(SlideSize.Width, SlideSize.Height);
        return Taken(index, copy, wanted, keepsDesign || from == this);
    }

    IReadOnlyList<uint> Taken(int index, PresentationDocument from, List<uint> wanted, bool keepsDesign)
    {
        IReadOnlyList<(uint Had, uint Id)> made = [];
        var told = false;
        Together(() =>
        {
            (made, told) = Edited(edit => new Insertion(this, edit, from, keepsDesign).Run(index, wanted));
            // Comments of the other kind than those here are written anew as some of this kind.
            foreach (var (had, id) in told ? [] : made)
            {
                foreach (var comment in from.Comments(had))
                    Retold(id, comment);
            }
        });
        return [.. made.Select(m => m.Id)];
    }

    /// <summary>Writes a comment of another presentation in the kind of this one, with its answers, their authors and times.</summary>
    void Retold(uint slide, DeckComment comment) => Edited(edit =>
    {
        void Dated(string id, DateTime? date, bool done)
        {
            var (_, _, isModern, _, said) = CommentOf(id);
            if (date is { } time)
                said.SetAttributeValue(isModern ? "created" : "dt", Stamp(isModern || time.Kind != DateTimeKind.Utc ? time : time.ToLocalTime()));
            if (isModern && done)
                said.SetAttributeValue("status", "resolved");
        }
        var left = comment.Left ?? 0;
        var top = comment.Top ?? 0;
        if (comment.Shape is { } about && Find(slide, about) is { } element && FrameOf(slide, element) is var frame)
            (left, top) = (left - frame.X / Units.EmuPerPoint, top - frame.Y / Units.EmuPerPoint);
        var made = AddComment(slide, comment.Text.Length == 0 ? " " : comment.Text, comment.Author, comment.Initials, left, top, comment.Shape is { } shape && Find(slide, shape) != null ? shape : null);
        foreach (var reply in comment.Replies)
            Dated(Reply(made, reply.Text.Length == 0 ? " " : reply.Text, reply.Author, reply.Initials), reply.Date, false);
        Dated(made, comment.Date, comment.Done);
    });

    /// <summary>A part's XML by itself, as it is written, white space and all.</summary>
    static XElement Parsed(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root!;
    }

    /// <summary>One insertion of slides: what has come along already, and what stands for the layouts of the other presentation here.</summary>
    sealed class Insertion(PresentationDocument deck, Edit edit, PresentationDocument from, bool keepsDesign)
    {
        readonly Carrier carrier = new(edit, from);
        readonly string presentation = deck.context.PresentationPart;
        string? master;

        static bool Parts(Relationship link) => !link.External;

        /// <summary>Puts copies of slides into the list; gives their ids, and whether their comments came along.</summary>
        public (IReadOnlyList<(uint Had, uint Id)> Made, bool Told) Run(int index, List<uint> wanted)
        {
            var root = edit.Root(presentation);
            var neighbor = deck.slides.ElementAtOrDefault(Math.Max(0, index - 1));
            master = neighbor != null ? deck.At(neighbor.Id).MasterPart : deck.MasterParts.FirstOrDefault();
            var used = root.Elements(Ns.P + "sldIdLst").Elements().Select(e => e.Long("id") ?? 0).ToHashSet();
            uint Free()
            {
                var id = used.Count == 0 ? 256 : Math.Max(256, used.Max() + 1);
                // The ids of slides end where those of masters begin.
                for (id = id < 0x80000000 ? id : 256; used.Contains(id);)
                    id++;
                used.Add(id);
                return (uint)id;
            }
            // The slides first, so that links among them find each other.
            var made = new List<(uint Had, uint Id, string Source, string Part, XElement Root)>();
            foreach (var had in wanted)
            {
                var source = from.PartOf(had);
                var slide = Parsed(from.package.ReadBytes(source));
                if (slide.Name != Ns.P + "sld")
                    throw new NotSupportedException("The other presentation is not in the transitional names of PresentationML (a strict presentation).");
                foreach (var creation in slide.Descendants(SlideList.P14 + "creationId").Where(c => c.Ancestors(Ns.P + "cSld").Any() && c.Ancestors(Ns.P + "extLst").Any() && !c.Ancestors(Ns.P + "spTree").Any()))
                    creation.SetAttributeValue("val", Random.Shared.NextInt64(1, uint.MaxValue));
                if (!keepsDesign)
                    slide.Element(Ns.P + "cSld")?.Elements(Ns.P + "bg").Remove();
                made.Add((had, Free(), source, edit.Add(deck.Folder + "slides/slide1.xml", SlideList.SlideType, slide), slide));
            }
            var kind = CommentKind();
            var told = true;
            foreach (var (had, id, source, part, slide) in made)
            {
                foreach (var link in from.package.Relationships(source))
                {
                    if (link is { External: false } && !from.package.Exists(link.Target))
                        Unnamed(slide, link.Id);
                    else if (link is { External: false } && link.Is("slideLayout"))
                        edit.RelateAs(part, link.Id, link.Type, LayoutFor(link.Target));
                    else if (link is { External: false } && link.Is("notesSlide"))
                        edit.RelateAs(part, link.Id, link.Type, Notes(link.Target, part));
                    else if (link is { External: false } && link.Is("slide"))
                    {
                        if (made.FirstOrDefault(m => string.Equals(m.Source, link.Target, StringComparison.OrdinalIgnoreCase)) is { Part: { } other } target)
                        {
                            edit.RelateAs(part, link.Id, link.Type, other);
                            foreach (var zoom in Zooms(slide).Where(z => z.Long("sldId") == target.Had))
                                zoom.SetAttributeValue("sldId", target.Id);
                        }
                        else
                            Unnamed(slide, link.Id);
                    }
                    else if (link is { External: false } && link.Is("comments"))
                    {
                        var modern = link.Type == ModernComments;
                        if (kind == null || kind == modern)
                            edit.RelateAs(part, link.Id, link.Type, Comments(link.Target, modern, slide, id));
                        else
                        {
                            told = false;
                            slide.Elements(Ns.P + "extLst").Elements(Ns.P + "ext").Where(e => e.Str("uri") == CommentsExtension).Remove();
                        }
                    }
                    else
                        carrier.Relate(part, link);
                }
                // Zooms of slides that stayed behind show their picture.
                foreach (var zoom in Zooms(slide).Where(z => z.Long("sldId") is { } shown && !made.Any(m => m.Id == shown)).ToList())
                {
                    var alternate = zoom.Ancestors(Mc + "AlternateContent").FirstOrDefault();
                    alternate?.ReplaceWith(alternate.Elements(Mc + "Fallback").Elements());
                }
                foreach (var style in slide.Descendants(Ns.A + "tableStyleId").Select(s => s.Value).Distinct())
                    Styled(style);
            }
            Listed(root, index, [.. made.Select(m => (m.Id, edit.Relate(presentation, "slide", m.Part)))]);
            return ([.. made.Select(m => (m.Had, m.Id))], told);
        }

        static IEnumerable<XElement> Zooms(XElement slide) => slide.Descendants().Where(e => e.Name.LocalName == "sldZmObj");

        /// <summary>Takes what names a relationship away that does not come along.</summary>
        static void Unnamed(XElement slide, string id)
        {
            foreach (var attribute in slide.Descendants().Attributes().Where(a => a.Name.Namespace == Ns.R && a.Value == id).ToList())
            {
                if (attribute.Parent!.Name.LocalName is "hlinkClick" or "hlinkMouseOver" or "hlinkHover")
                    attribute.Parent.Remove();
                else
                    attribute.Value = "";
            }
        }

        /// <summary>Puts new slides into the list and into the section of the slide before them.</summary>
        void Listed(XElement root, int index, IReadOnlyList<(uint Id, string Relationship)> made)
        {
            var list = root.Element(Ns.P + "sldIdLst");
            if (list == null)
                (root.Element(Ns.P + "sldSz") ?? throw new NotSupportedException("The presentation has no slide size to put a list of slides before.")).AddBeforeSelf(list = new XElement(Ns.P + "sldIdLst"));
            var before = index > 0 ? deck.slides[index - 1].Id : (uint?)null;
            var last = before is { } known ? Entry(list, known) : null;
            var sections = root.Descendants(SlideList.P14 + "sectionLst").FirstOrDefault() is { HasElements: true } all ? all : null;
            foreach (var (id, relationship) in made)
            {
                var entry = new XElement(Ns.P + "sldId", new XAttribute("id", id), new XAttribute(Ns.R + "id", relationship));
                if (last != null)
                    last.AddAfterSelf(entry);
                else
                    list.AddFirst(entry);
                last = entry;
                if (sections != null)
                    Into(sections, before, new XElement(SlideList.P14 + "sldId", new XAttribute("id", id)));
                before = id;
            }
        }

        // ---- Designs

        static string Called(XElement layout) => layout.Str("matchingName") is { Length: > 0 } given ? given : layout.Element(Ns.P + "cSld").Str("name") ?? "";

        static string? KindOf(XElement layout) => layout.Str("type") is { Length: > 0 } type && type != "cust" ? type : null;

        /// <summary>The layouts of a master here, as the change leaves it.</summary>
        IEnumerable<string> LayoutsOf(string master) => (edit.Root(master).Element(Ns.P + "sldLayoutIdLst")?.Elements(Ns.P + "sldLayoutId") ?? [])
            .Select(l => edit.Relationship(master, (string?)l.Attribute(Ns.R + "id"))).Where(r => r is { External: false } && edit.Exists(r.Target)).Select(r => r!.Target);

        /// <summary>The part that is the layout here of slides that have one in the other presentation.</summary>
        string LayoutFor(string layout)
        {
            if (carrier.Known(layout) is { } known)
                return known;
            if (keepsDesign || master == null)
            {
                if (from.package.Relationships(layout).FirstOrDefault(r => r is { External: false } && r.Is("slideMaster") && from.package.Exists(r.Target)) is not { } own)
                    throw new InvalidDataException("A layout of the other presentation has no master.");
                var design = Design(own.Target);
                return carrier.Known(layout) ?? Brought(layout, design);
            }
            var wanted = Parsed(from.package.ReadBytes(layout));
            var (kind, name) = (KindOf(wanted), Called(wanted));
            var here = LayoutsOf(master).Select(part => (Part: part, Root: edit.Root(part))).Where(l => KindOf(l.Root) == kind).ToList();
            var found = here.FirstOrDefault(l => Called(l.Root) == name).Part ?? (kind != null ? here.FirstOrDefault().Part : null);
            return carrier.Stands(layout, found ?? Brought(layout, master));
        }

        /// <summary>A number no master and no layout has: those of slides end before them.</summary>
        long FreeId()
        {
            var ids = edit.Root(presentation).Elements(Ns.P + "sldMasterIdLst").Elements()
                .Concat(edit.Relationships(presentation).Where(r => r is { External: false } && r.Is("slideMaster") && edit.Exists(r.Target)).SelectMany(r => edit.Root(r.Target).Elements(Ns.P + "sldLayoutIdLst").Elements()))
                .Select(e => e.Long("id") ?? 0).ToHashSet();
            var id = Math.Max(0x80000000, ids.Count == 0 ? 0 : ids.Max() + 1);
            for (id = id <= uint.MaxValue ? id : 0x80000000; ids.Contains(id);)
                id++;
            return id;
        }

        /// <summary>Has a layout come along, as the last one of a master here.</summary>
        string Brought(string layout, string master)
        {
            var part = Copied(layout, master);
            var root = edit.Root(master);
            var list = root.Element(Ns.P + "sldLayoutIdLst");
            if (list == null)
                root.Element(Ns.P + "clrMap")!.AddAfterSelf(list = new XElement(Ns.P + "sldLayoutIdLst"));
            list.Add(new XElement(Ns.P + "sldLayoutId", new XAttribute("id", FreeId()), new XAttribute(Ns.R + "id", edit.Relate(master, "slideLayout", part))));
            return part;
        }

        string Copied(string layout, string master)
        {
            var part = carrier.Stands(layout, edit.Add(deck.Folder + "slideLayouts/slideLayout1.xml", LayoutType, Parsed(from.package.ReadBytes(layout))));
            foreach (var link in from.package.Relationships(layout))
            {
                if (link is { External: false } && link.Is("slideMaster"))
                    edit.RelateAs(part, link.Id, link.Type, master);
                else
                    carrier.Relate(part, link);
            }
            return part;
        }

        /// <summary>The master here that is one of the other presentation: one just like it, or its copy with all its layouts and its theme.</summary>
        string Design(string theirs)
        {
            if (carrier.Known(theirs) is { } known)
                return known;
            var layouts = from.package.Relationships(theirs).Where(r => r is { External: false } && r.Is("slideLayout") && from.package.Exists(r.Target)).ToList();
            foreach (var own in edit.Relationships(presentation).Where(r => r is { External: false } && r.Is("slideMaster") && edit.Exists(r.Target)).ToList())
            {
                if (Alike(theirs, [.. layouts.Select(l => l.Target)], own.Target))
                    return carrier.Stands(theirs, own.Target);
            }
            var root = Parsed(from.package.ReadBytes(theirs));
            var part = carrier.Stands(theirs, edit.Add(deck.Folder + "slideMasters/slideMaster1.xml", MasterType, root));
            var id = FreeId();
            foreach (var link in from.package.Relationships(theirs))
            {
                if (link is { External: false } && link.Is("slideLayout") && from.package.Exists(link.Target))
                    edit.RelateAs(part, link.Id, link.Type, Copied(link.Target, part));
                else
                    carrier.Relate(part, link);
            }
            var list = root.Element(Ns.P + "sldLayoutIdLst");
            list?.Elements().Where(l => edit.Relationship(part, (string?)l.Attribute(Ns.R + "id")) == null).Remove();
            var next = id;
            foreach (var layout in list?.Elements(Ns.P + "sldLayoutId") ?? [])
                layout.SetAttributeValue("id", ++next);
            var presented = edit.Root(presentation);
            var masters = presented.Element(Ns.P + "sldMasterIdLst");
            if (masters == null)
                presented.AddFirst(masters = new XElement(Ns.P + "sldMasterIdLst"));
            masters.Add(new XElement(Ns.P + "sldMasterId", new XAttribute("id", id), new XAttribute(Ns.R + "id", edit.Relate(presentation, "slideMaster", part))));
            return part;
        }

        /// <summary>Whether a master here is the same as one there, which is the case once slides of it came along: its theme, what it shows and each of its layouts. Notes which layout is which.</summary>
        bool Alike(string theirs, IReadOnlyList<string> layouts, string own)
        {
            static XElement Without(XElement root)
            {
                var bare = new XElement(root);
                bare.Elements(Ns.P + "sldLayoutIdLst").Remove();
                return bare;
            }
            byte[]? Theme(Func<string, IEnumerable<Relationship>> links, Func<string, byte[]> read, string part) => links(part).FirstOrDefault(r => r is { External: false } && r.Is("theme")) is { } theme ? read(theme.Target) : null;
            if (!XNode.DeepEquals(Without(Parsed(from.package.ReadBytes(theirs))), Without(edit.Root(own)))
                || !Theme(from.package.Relationships, from.package.ReadBytes, theirs).AsSpan().SequenceEqual(Theme(edit.Relationships, edit.Bytes, own)))
                return false;
            var here = LayoutsOf(own).Select(part => (Part: part, Root: edit.Root(part))).ToList();
            var pairs = new List<(string Theirs, string Own)>();
            foreach (var layout in layouts)
            {
                var root = Parsed(from.package.ReadBytes(layout));
                if (here.FirstOrDefault(l => XNode.DeepEquals(l.Root, root)).Part is not { } same)
                    return false;
                pairs.Add((layout, same));
            }
            foreach (var (there, part) in pairs)
                carrier.Stands(there, part);
            return true;
        }

        // ---- What goes with a slide

        string Notes(string page, string slide)
        {
            var part = edit.Add(deck.Folder + "notesSlides/notesSlide1.xml", NotesType, Parsed(from.package.ReadBytes(page)));
            foreach (var link in from.package.Relationships(page))
            {
                if (link is { External: false } && link.Is("notesMaster"))
                    edit.RelateAs(part, link.Id, link.Type, deck.NotesMaster(edit));
                else if (link is { External: false } && link.Is("slide"))
                    edit.RelateAs(part, link.Id, link.Type, slide);
                else
                    carrier.Relate(part, link);
            }
            return part;
        }

        /// <summary>Takes over the definition of a table style that is not one of the gallery.</summary>
        void Styled(string style)
        {
            deck.Describe(edit, style);
            if (BuiltInTableStyles.Find(style) != null || from.package.FirstRelationship(from.context.PresentationPart, "tableStyles") is not { External: false } link || !from.package.Exists(link.Target))
                return;
            bool IsIt(XElement s) => string.Equals((string?)s.Attribute("styleId"), style, StringComparison.OrdinalIgnoreCase);
            if (Parsed(from.package.ReadBytes(link.Target)).Elements(Ns.A + "tblStyle").FirstOrDefault(IsIt) is { } definition && edit.Root(deck.TableStyles(edit)) is var root && !root.Elements(Ns.A + "tblStyle").Any(IsIt))
                root.Add(new XElement(definition));
        }

        /// <summary>Whether the comments here are conversations; null where there are none yet.</summary>
        bool? CommentKind()
        {
            var links = edit.Relationships(presentation);
            return links.Any(r => r.Type == ModernAuthors) ? true : links.Any(r => r.Is("commentAuthors")) ? false : null;
        }

        /// <summary>The comments of a slide, with their authors among those here.</summary>
        string Comments(string comments, bool modern, XElement slide, uint id)
        {
            var root = Parsed(from.package.ReadBytes(comments));
            var theirs = from.package.Relationships(from.context.PresentationPart).FirstOrDefault(r => r is { External: false } && (modern ? r.Type == ModernAuthors : r.Is("commentAuthors")) && from.package.Exists(r.Target));
            var authors = theirs == null ? [] : Parsed(from.package.ReadBytes(theirs.Target)).Elements().ToList();
            if (modern)
            {
                var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var author in authors.Where(a => a.Str("id") is { Length: > 0 }))
                    names[author.Str("id")!] = deck.AuthorOf(edit, true, author.Str("name") ?? "", author.Str("initials") ?? "", author).Str("id")!;
                foreach (var attribute in root.Descendants().Attributes().Where(a => a.Name.LocalName is "authorId" or "assignedTo").ToList())
                    attribute.Value = string.Join(' ', attribute.Value.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(a => names.GetValueOrDefault(a, a)));
                var creation = slide.Element(Ns.P + "cSld")?.Elements(Ns.P + "extLst").Descendants(SlideList.P14 + "creationId").FirstOrDefault().Str("val") ?? "0";
                foreach (var about in root.Descendants(Pc + "sldMk"))
                {
                    about.SetAttributeValue("cId", creation);
                    about.SetAttributeValue("sldId", id);
                }
            }
            else
            {
                var all = root.Elements(Ns.P + "cm").ToList();
                var numbers = new Dictionary<(string?, string?), (string Author, long Number)>();
                foreach (var said in all)
                {
                    var author = authors.FirstOrDefault(a => a.Str("id") == said.Str("authorId"));
                    var by = deck.AuthorOf(edit, false, author.Str("name") ?? "", author.Str("initials") ?? "");
                    var number = (by.Long("lastIdx") ?? 0) + 1;
                    by.SetAttributeValue("lastIdx", number);
                    numbers[(said.Str("authorId"), said.Str("idx"))] = (by.Str("id")!, number);
                }
                foreach (var said in all.Concat(all.Descendants(P15 + "parentCm")).ToList())
                {
                    if (!numbers.TryGetValue((said.Str("authorId"), said.Str("idx")), out var now))
                        continue;
                    said.SetAttributeValue("authorId", now.Author);
                    said.SetAttributeValue("idx", now.Number.ToString(CultureInfo.InvariantCulture));
                }
            }
            return edit.Add(deck.Folder + (modern ? "comments/modernComment1.xml" : "comments/comment1.xml"), from.package.ContentType(comments), root);
        }
    }

    /// <summary>Copies of parts of a presentation in another, or in itself: each part once, with what it shows.</summary>
    sealed class Carrier(Edit edit, PresentationDocument from)
    {
        readonly bool same = from == edit.Document;
        readonly Dictionary<string, string> copies = new(StringComparer.OrdinalIgnoreCase);

        public IReadOnlyList<Relationship> Of(string part) => same ? edit.Relationships(part) : from.package.Relationships(part);

        public bool Exists(string part) => same ? edit.Exists(part) : from.package.Exists(part);

        /// <summary>The part that stands for one of the other presentation already.</summary>
        public string? Known(string part) => copies.GetValueOrDefault(part);

        /// <summary>Notes the part that stands for one of the other presentation.</summary>
        public string Stands(string part, string here) => copies[part] = here;

        public string Part(string part)
        {
            if (copies.TryGetValue(part, out var known))
                return known;
            var (bytes, type) = same ? (edit.Bytes(part), edit.ContentType(part)) : (from.package.ReadBytes(part), from.package.ContentType(part));
            if (part.StartsWith("/ppt/media/", StringComparison.OrdinalIgnoreCase))
                return copies[part] = edit.Medium(bytes, Path.GetExtension(part), type, Path.GetFileNameWithoutExtension(part).TrimEnd("0123456789".ToCharArray()) is { Length: > 0 } stem ? stem : "image");
            var name = copies[part] = edit.Add(part, type, bytes);
            foreach (var link in Of(part))
            {
                if (link.External)
                    edit.RelateAs(name, link.Id, link.Type, link.Target, external: true);
                else if (IsShown(link.Type[(link.Type.LastIndexOf('/') + 1)..]) && Exists(link.Target))
                    edit.RelateAs(name, link.Id, link.Type, Part(link.Target));
            }
            return name;
        }

        /// <summary>Gives a copy a relationship of its original, under the same id, to a copy of what that leads to.</summary>
        public void Relate(string copy, Relationship link)
        {
            if (link.External)
                edit.RelateAs(copy, link.Id, link.Type, link.Target, external: true);
            else if (Exists(link.Target))
                edit.RelateAs(copy, link.Id, link.Type, Part(link.Target));
        }
    }
}

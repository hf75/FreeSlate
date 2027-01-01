using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>A comment on a slide with the answers to it.</summary>
/// <param name="Id">What the members that change comments know it by.</param>
/// <param name="Slide">The id of its slide.</param>
/// <param name="Date">When it was written, in UTC; null where the file does not say.</param>
/// <param name="Text">Its paragraphs with "\n" between them.</param>
/// <param name="Done">Whether the conversation is marked as resolved.</param>
/// <param name="Left">Where its mark stands on the slide, in points; null for an answer.</param>
/// <param name="Shape">The id of the object it is about; null where it is about the slide.</param>
/// <param name="Replies">The answers in their order; those have none themselves.</param>
public sealed record DeckComment(string Id, uint Slide, string Author, string Initials, DateTime? Date, string Text, bool Done, double? Left, double? Top, uint? Shape, IReadOnlyList<DeckComment> Replies);

// Comments on slides (catalog: presentation.comments): the conversations PowerPoint 365 writes, and the comments of the versions before it, which a presentation that has them keeps getting.
public sealed partial class PresentationDocument
{
    static readonly XNamespace P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
    static readonly XNamespace P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
    static readonly XNamespace Pc = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
    static readonly XNamespace Ac = "http://schemas.microsoft.com/office/drawing/2013/main/command";
    const string ModernComments = "http://schemas.microsoft.com/office/2018/10/relationships/comments", ModernAuthors = "http://schemas.microsoft.com/office/2018/10/relationships/authors";
    const string CommentsExtension = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}", ThreadExtension = "{C676402C-5697-4E1C-873F-D02D1690AC5C}";

    IReadOnlyList<Relationship> LinksOf(string part) => edit != null ? edit.Relationships(part) : package.Relationships(part);

    /// <summary>The parts of comments a slide has, and whether they are conversations.</summary>
    List<(string Part, bool IsModern, string Relationship)> CommentParts(uint slide) =>
        [.. LinksOf(SlideOf(slide).Part).Where(r => !r.External && r.Is("comments") && (edit?.Exists(r.Target) ?? package.Exists(r.Target))).Select(r => (r.Target, r.Type == ModernComments, r.Id))];

    Dictionary<string, (string Name, string Initials)> Authors(bool modern)
    {
        var link = LinksOf(context.PresentationPart).FirstOrDefault(r => !r.External && (modern ? r.Type == ModernAuthors : r.Is("commentAuthors")) && (edit?.Exists(r.Target) ?? package.Exists(r.Target)));
        var result = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        foreach (var author in link == null ? [] : RootOf(link.Target).Elements())
            result[author.Str("id") ?? ""] = (author.Str("name") ?? "", author.Str("initials") ?? "");
        return result;
    }

    static DateTime? When(string? text, bool utc) => DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time)
        ? utc ? time : DateTime.SpecifyKind(time, DateTimeKind.Unspecified) : null;

    /// <summary>The comments on a slide in the order they were written, each with its answers.</summary>
    public IReadOnlyList<DeckComment> Comments(uint slide)
    {
        var result = new List<DeckComment>();
        foreach (var (part, isModern, _) in CommentParts(slide))
            result.AddRange(isModern ? Conversations(slide, part) : Remarks(slide, part));
        return result;
    }

    IEnumerable<DeckComment> Conversations(uint slide, string part)
    {
        var authors = Authors(true);
        DeckComment Of(XElement said, double? left, double? top, uint? shape, IReadOnlyList<DeckComment> replies)
        {
            var (name, initials) = authors.GetValueOrDefault(said.Str("authorId") ?? "", ("", ""));
            return new DeckComment(said.Str("id") ?? "", slide, name, initials, When(said.Str("created"), true), SlideWords.Read(said.Element(P188 + "txBody")), said.Str("status") == "resolved", left, top, shape, replies);
        }
        foreach (var said in RootOf(part).Elements(P188 + "cm"))
        {
            var about = said.Elements().FirstOrDefault(e => e.Name.LocalName is "deMkLst" or "txMkLst")?.Elements().LastOrDefault(e => e.Name.Namespace == Ac && e.Attribute("id") != null);
            var shape = about == null ? null : Everything(TreeOf(RootOf(PartOf(slide)))).FirstOrDefault(e => ShapeId(e) == (about.Long("id") ?? -1) || CreationOf(e) is { } made && string.Equals(made, about.Str("creationId"), StringComparison.OrdinalIgnoreCase));
            var (x, y) = shape != null && FrameOf(slide, shape) is var frame ? (frame.X, frame.Y) : (0, 0);
            var at = said.Element(P188 + "pos");
            yield return Of(said, (x + (at.Long("x") ?? 0)) / Units.EmuPerPoint, (y + (at.Long("y") ?? 0)) / Units.EmuPerPoint, shape == null ? null : ShapeId(shape),
                [.. said.Elements(P188 + "replyLst").Elements(P188 + "reply").Select(r => Of(r, null, null, null, []))]);
        }
    }

    static string? CreationOf(XElement shape) => shape.Elements().FirstOrDefault()?.Element(Ns.P + "cNvPr")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "creationId").Str("id");

    /// <summary>What a comment of the versions before is known by: its author and the number the author gave it.</summary>
    static string RemarkId(XElement said) => $"{said.Str("authorId")}-{said.Str("idx")}";

    static XElement? ParentOf(XElement said) => said.Descendants(P15 + "parentCm").FirstOrDefault();

    IEnumerable<DeckComment> Remarks(uint slide, string part)
    {
        var authors = Authors(false);
        var all = RootOf(part).Elements(Ns.P + "cm").ToList();
        DeckComment Of(XElement said, bool isReply)
        {
            var (name, initials) = authors.GetValueOrDefault(said.Str("authorId") ?? "", ("", ""));
            var time = When(said.Str("dt"), false);
            // The time is that of the author's clock, whose distance to UTC stands beside it.
            if (time is { } local && said.Descendants(P15 + "threadingInfo").FirstOrDefault().Long("timeZoneBias") is >= -1440 and <= 1440 and var bias)
                time = DateTime.SpecifyKind(local.AddMinutes(bias), DateTimeKind.Utc);
            var at = said.Element(Ns.P + "pos");
            // 576 to an inch (PowerPoint's master units, [MS-OI29500] 2.1.1137).
            return new DeckComment(RemarkId(said), slide, name, initials, time, (said.Element(Ns.P + "text")?.Value ?? "").Replace("\r\n", "\n", StringComparison.Ordinal), false,
                isReply ? null : (at.Long("x") ?? 0) / 8.0, isReply ? null : (at.Long("y") ?? 0) / 8.0, null,
                isReply ? [] : [.. all.Where(r => ParentOf(r) is { } parent && $"{parent.Str("authorId")}-{parent.Str("idx")}" == RemarkId(said)).Select(r => Of(r, true))]);
        }
        var known = all.Select(RemarkId).ToHashSet();
        return all.Where(s => ParentOf(s) is not { } parent || !known.Contains($"{parent.Str("authorId")}-{parent.Str("idx")}")).Select(s => Of(s, false)).ToList();
    }

    static string InitialsOf(string name) => string.Concat(name.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(w => char.ToUpperInvariant(w[0]))) is { Length: > 0 } initials ? initials : "A";

    /// <summary>The id of an author, who is added where no comment is by them yet.</summary>
    /// <param name="like">The author of another presentation this is, as its file tells of them.</param>
    XElement AuthorOf(Edit edit, bool modern, string name, string? initials, XElement? like = null)
    {
        var type = modern ? ModernAuthors : SlideList.OfficeRelationships + "/commentAuthors";
        var link = edit.Relationships(context.PresentationPart).FirstOrDefault(r => !r.External && r.Type == type && edit.Exists(r.Target));
        var part = link?.Target;
        if (part == null)
        {
            part = edit.Add(Folder + (modern ? "authors.xml" : "commentAuthors.xml"), modern ? "application/vnd.ms-powerpoint.authors+xml" : "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
                new XElement(modern ? P188 + "authorLst" : Ns.P + "cmAuthorLst", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + (modern ? "p188" : "p"), (modern ? P188 : Ns.P).NamespaceName)));
            edit.Relate(context.PresentationPart, type, part);
        }
        var root = edit.Root(part);
        if (root.Elements().FirstOrDefault(a => a.Str("name") == name && (initials == null || a.Str("initials") == initials)) is { } known)
            return known;
        var made = modern && like != null && !root.Elements().Any(a => string.Equals(a.Str("id"), like.Str("id"), StringComparison.OrdinalIgnoreCase)) ? new XElement(like) : modern
            ? new XElement(P188 + "author", new XAttribute("id", NewId()), new XAttribute("name", name), new XAttribute("initials", initials ?? InitialsOf(name)), new XAttribute("userId", name), new XAttribute("providerId", "None"))
            : new XElement(Ns.P + "cmAuthor", new XAttribute("id", root.Elements().Select(a => a.Long("id") ?? 0).DefaultIfEmpty(-1).Max() + 1), new XAttribute("name", name), new XAttribute("initials", initials ?? InitialsOf(name)),
                new XAttribute("lastIdx", 0), new XAttribute("clrIdx", root.Elements().Count()));
        root.Add(made);
        return made;
    }

    static XElement CommentText(string text)
    {
        var body = new XElement(P188 + "txBody", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "lstStyle"), new XElement(Ns.A + "p"));
        SlideWords.WriteBody(body, text);
        return body;
    }

    static string Stamp(DateTime time) => time.ToString("yyyy-MM-dd'T'HH:mm:ss.fff", CultureInfo.InvariantCulture);

    /// <summary>What a comment of a conversation is about: the slide, or an object on it with the groups it stands in.</summary>
    XElement About(uint slide, uint? shape)
    {
        var root = RootOf(PartOf(slide));
        var creation = root.Element(Ns.P + "cSld")?.Descendants(P14 + "creationId").FirstOrDefault().Str("val") ?? "0";
        var list = new XElement(shape == null ? Pc + "sldMkLst" : Ac + "deMkLst", shape == null ? new XAttribute(XNamespace.Xmlns + "pc", Pc.NamespaceName) : new XAttribute(XNamespace.Xmlns + "ac", Ac.NamespaceName),
            new XElement(Pc + "docMk", new XAttribute(XNamespace.Xmlns + "pc", Pc.NamespaceName)), new XElement(Pc + "sldMk", new XAttribute(XNamespace.Xmlns + "pc", Pc.NamespaceName), new XAttribute("cId", creation), new XAttribute("sldId", slide)));
        if (shape is not { } id)
            return list;
        var element = Find(slide, id) ?? throw new ArgumentException($"The slide has no object {id}.", nameof(shape));
        foreach (var each in element.Ancestors().Where(e => e.Name == Ns.P + "grpSp").Reverse().Append(element))
        {
            var name = each.Name.LocalName switch { "sp" => "spMk", "pic" => "picMk", "cxnSp" => "cxnSpMk", "grpSp" => "grpSpMk", "graphicFrame" => "graphicFrameMk", _ => "spMk" };
            list.Add(new XElement(Ac + name, new XAttribute("id", ShapeId(each)), new XAttribute("creationId", CreationOf(each) ?? "{00000000-0000-0000-0000-000000000000}")));
        }
        return list;
    }

    /// <summary>
    /// Puts a comment on a slide, or on an object of it. A presentation with comments of the versions before PowerPoint 365 gets one of those, which are about the slide alone; any other a conversation.
    /// </summary>
    /// <param name="text">What it says, a paragraph for each line.</param>
    /// <param name="author">Who says it; "Author" if left out, as the engine asks the machine for no names.</param>
    /// <param name="initials">The author's initials; made of the name if left out.</param>
    /// <param name="left">Where its mark stands, in points from the corner of the slide, or of the object it is about.</param>
    /// <param name="shape">The id of the object it is about; left out it is about the slide.</param>
    /// <returns>The comment's id.</returns>
    public string AddComment(uint slide, string text, string? author = null, string? initials = null, double left = 0, double top = 0, uint? shape = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        if (!double.IsFinite(left) || !double.IsFinite(top) || Math.Abs(left) > 169000 || Math.Abs(top) > 169000)
            throw new ArgumentOutOfRangeException(nameof(left), "A comment stands at a place of the slide.");
        return Edited(edit =>
        {
            var part = PartOf(slide);
            var parts = CommentParts(slide);
            var modern = !parts.Any(p => !p.IsModern) && !(edit.Relationships(context.PresentationPart).Any(r => r.Is("commentAuthors")) && !edit.Relationships(context.PresentationPart).Any(r => r.Type == ModernAuthors));
            var by = AuthorOf(edit, modern, author ?? "Author", initials);
            var into = parts.FirstOrDefault(p => p.IsModern == modern).Part;
            if (into == null)
            {
                into = edit.Add(Folder + (modern ? "comments/modernComment1.xml" : "comments/comment1.xml"), modern ? "application/vnd.ms-powerpoint.comments+xml" : "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
                    new XElement(modern ? P188 + "cmLst" : Ns.P + "cmLst", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName),
                        new XAttribute(XNamespace.Xmlns + (modern ? "p188" : "p"), (modern ? P188 : Ns.P).NamespaceName)));
                var link = edit.Relate(part, modern ? ModernComments : SlideList.OfficeRelationships + "/comments", into);
                if (modern)
                    ExtendSlide(edit.Root(part), CommentsExtension, new XElement(P188 + "commentRel", new XAttribute(XNamespace.Xmlns + "p188", P188.NamespaceName), new XAttribute(Ns.R + "id", link)));
            }
            var list = edit.Root(into);
            if (modern)
            {
                var id = NewId();
                list.Add(new XElement(P188 + "cm", new XAttribute("id", id), new XAttribute("authorId", by.Str("id")!), new XAttribute("created", Stamp(DateTime.UtcNow)), About(slide, shape),
                    new XElement(P188 + "pos", new XAttribute("x", Whole(left * Units.EmuPerPoint)), new XAttribute("y", Whole(top * Units.EmuPerPoint))), CommentText(text)));
                return id;
            }
            if (shape is { } about && Find(slide, about) is { } element && FrameOf(slide, element) is var frame)
                (left, top) = (left + frame.X / Units.EmuPerPoint, top + frame.Y / Units.EmuPerPoint);
            var remark = Remark(by, text, left, top, null);
            list.Add(remark);
            return RemarkId(remark);
        });
    }

    static XElement Remark(XElement author, string text, double left, double top, XElement? answered)
    {
        var number = (author.Long("lastIdx") ?? 0) + 1;
        author.SetAttributeValue("lastIdx", number);
        var now = DateTime.Now;
        return new XElement(Ns.P + "cm", new XAttribute("authorId", author.Str("id")!), new XAttribute("dt", Stamp(now)), new XAttribute("idx", number),
            new XElement(Ns.P + "pos", new XAttribute("x", Whole(left * 8)), new XAttribute("y", Whole(top * 8))), new XElement(Ns.P + "text", text),
            new XElement(Ns.P + "extLst", new XElement(Ns.P + "ext", new XAttribute("uri", ThreadExtension),
                new XElement(P15 + "threadingInfo", new XAttribute(XNamespace.Xmlns + "p15", P15.NamespaceName), new XAttribute("timeZoneBias", Whole(-TimeZoneInfo.Local.GetUtcOffset(now).TotalMinutes)),
                    answered == null ? null : new XElement(P15 + "parentCm", new XAttribute("authorId", answered.Str("authorId")!), new XAttribute("idx", answered.Str("idx")!))))));
    }

    /// <summary>Gives a slide an extension among those at its end.</summary>
    static void ExtendSlide(XElement root, string uri, XElement content)
    {
        var list = root.Element(Ns.P + "extLst");
        if (list == null)
            root.Add(list = new XElement(Ns.P + "extLst"));
        list.Elements(Ns.P + "ext").Where(e => e.Str("uri") == uri).Remove();
        list.Add(new XElement(Ns.P + "ext", new XAttribute("uri", uri), content));
    }

    /// <summary>A comment or an answer by its id: its slide, its part and its element.</summary>
    (uint Slide, string Part, bool IsModern, string Relationship, XElement Said) CommentOf(string comment)
    {
        ArgumentNullException.ThrowIfNull(comment);
        foreach (var slide in slides)
        {
            foreach (var (part, isModern, relationship) in CommentParts(slide.Id))
            {
                var said = isModern ? RootOf(part).Descendants().FirstOrDefault(e => e.Name == P188 + "cm" || e.Name == P188 + "reply" ? string.Equals(e.Str("id"), comment, StringComparison.OrdinalIgnoreCase) : false)
                    : RootOf(part).Elements(Ns.P + "cm").FirstOrDefault(e => RemarkId(e) == comment);
                if (said != null)
                    return (slide.Id, part, isModern, relationship, said);
            }
        }
        throw new ArgumentException($"The presentation has no comment {comment}.", nameof(comment));
    }

    /// <summary>Answers a comment, or one that answers it: the answer comes at the end of the conversation. Gives its id.</summary>
    /// <param name="author">Who answers; "Author" if left out.</param>
    public string Reply(string comment, string text, string? author = null, string? initials = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        return Edited(edit =>
        {
            var (_, _, isModern, _, said) = CommentOf(comment);
            var by = AuthorOf(edit, isModern, author ?? "Author", initials);
            if (isModern)
            {
                var first = said.Name.LocalName == "reply" ? said.Ancestors(P188 + "cm").First() : said;
                var list = first.Element(P188 + "replyLst");
                if (list == null)
                    first.Element(P188 + "txBody")!.AddBeforeSelf(list = new XElement(P188 + "replyLst"));
                var id = NewId();
                // PowerPoint shows answers in the order of their times, and two of one moment in any.
                var now = DateTime.UtcNow;
                foreach (var other in list.Elements(P188 + "reply"))
                {
                    if (DateTime.TryParse(other.Str("created"), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var had) && had < now.AddDays(1) && had.AddMilliseconds(1) > now)
                        now = had.AddMilliseconds(1);
                }
                list.Add(new XElement(P188 + "reply", new XAttribute("id", id), new XAttribute("authorId", by.Str("id")!), new XAttribute("created", Stamp(now)), CommentText(text)));
                return id;
            }
            var root = said;
            while (ParentOf(root) is { } parent && said.Parent!.Elements(Ns.P + "cm").FirstOrDefault(e => RemarkId(e) == $"{parent.Str("authorId")}-{parent.Str("idx")}") is { } up && up != root)
                root = up;
            var at = root.Element(Ns.P + "pos");
            var made = Remark(by, text, (at.Long("x") ?? 0) / 8.0, (at.Long("y") ?? 0) / 8.0, root);
            said.Parent!.Elements(Ns.P + "cm").Last().AddAfterSelf(made);
            return RemarkId(made);
        });
    }

    /// <summary>Has a comment, or an answer, say something else.</summary>
    public void SetComment(string comment, string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        Edited(edit =>
        {
            var (_, _, isModern, _, said) = CommentOf(comment);
            if (isModern)
                SlideWords.WriteBody(said.Element(P188 + "txBody") ?? throw new InvalidOperationException("The comment holds no text."), text);
            else
                said.Element(Ns.P + "text")!.Value = text;
        });
    }

    /// <summary>Marks a conversation as resolved, or opens it again.</summary>
    /// <exception cref="InvalidOperationException">It is a comment of the versions before PowerPoint 365, which are not resolved.</exception>
    public void Resolve(string comment, bool done = true) => Edited(edit =>
    {
        var (_, _, isModern, _, said) = CommentOf(comment);
        if (!isModern)
            throw new InvalidOperationException("The comments of the versions before PowerPoint 365 are not resolved, only deleted.");
        var first = said.Name.LocalName == "reply" ? said.Ancestors(P188 + "cm").First() : said;
        if (done != (first.Str("status") == "resolved"))
            first.SetAttributeValue("status", done ? "resolved" : null);
    });

    /// <summary>Takes a comment away with the answers to it, or one answer alone.</summary>
    public void DeleteComment(string comment) => Edited(edit =>
    {
        var (slide, part, isModern, relationship, said) = CommentOf(comment);
        var list = said.Parent!;
        if (!isModern)
            list.Elements(Ns.P + "cm").Where(r => ParentOf(r) is { } parent && $"{parent.Str("authorId")}-{parent.Str("idx")}" == comment).Remove();
        said.Remove();
        if (list.Name.LocalName == "replyLst" && !list.HasElements)
            list.Remove();
        if (edit.Root(part).Elements().Any(e => e.Name.LocalName == "cm"))
            return;
        // The last one takes the part along.
        var root = edit.Root(PartOf(slide));
        root.Elements(Ns.P + "extLst").Elements(Ns.P + "ext").Where(e => e.Str("uri") == CommentsExtension).Remove();
        root.Elements(Ns.P + "extLst").Where(e => !e.HasElements).Remove();
        edit.Unrelate(PartOf(slide), relationship);
    });
}

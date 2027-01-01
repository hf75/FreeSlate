using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

// What the speaker reads (catalog: presentation.notes): the notes of a slide, on a page of their own with a picture of the slide.
public sealed partial class PresentationDocument
{
    const string NotesType = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml", NotesMasterType = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";

    string? NotesPartOf(uint slide)
    {
        var part = SlideOf(slide).Part;
        return (edit != null ? edit.Relationships(part) : package.Relationships(part)).FirstOrDefault(r => !r.External && r.Is("notesSlide") && (edit?.Exists(r.Target) ?? package.Exists(r.Target)))?.Target;
    }

    static XElement? NotesIn(XElement page) => PlacesOf(page).Where(p => Placeholders.Type(p.Ph) is "body" or "obj").Select(p => p.Shape).FirstOrDefault(s => s.Name.LocalName == "sp");

    /// <summary>The speaker's notes of a slide: their paragraphs with "\n" between them, line breaks as "\v"; empty where there are none.</summary>
    public string Notes(uint slide) => NotesPartOf(slide) is { } part && NotesIn(RootOf(part)) is { } shape ? SlideWords.Read(shape.Element(Ns.P + "txBody")) : "";

    /// <summary>Gives a slide speaker's notes, which look throughout as the first of those it had. Where the slide has no page for notes it gets one, and the presentation the master of such pages.</summary>
    /// <param name="text">The notes, a paragraph for each line; empty for none.</param>
    public void SetNotes(uint slide, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        Edited(edit =>
        {
            if (NotesPartOf(slide) is not { } part)
            {
                if (text.Length == 0)
                    return;
                part = NewNotes(edit, slide);
            }
            var page = edit.Root(part);
            if (NotesIn(page) is not { } shape)
            {
                if (text.Length == 0)
                    return;
                Lay(page, shape = NotesPlace(NextId(page), "Notes Placeholder", new XElement(Ns.P + "ph", new XAttribute("type", "body"), new XAttribute("idx", 1)), true));
            }
            if (SlideWords.Read(shape.Element(Ns.P + "txBody")) != text.Replace("\r\n", "\n", StringComparison.Ordinal))
                SlideWords.Write(shape, text);
        });
    }

    static XElement NotesPlace(uint id, string name, XElement ph, bool isText) =>
        new(Ns.P + "sp",
            new XElement(Ns.P + "nvSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{name} {id - 1}")),
                new XElement(Ns.P + "cNvSpPr", new XElement(Ns.A + "spLocks", new XAttribute("noGrp", 1), isText ? null : new XAttribute("noRot", 1), isText ? null : new XAttribute("noChangeAspect", 1))),
                new XElement(Ns.P + "nvPr", ph)),
            new XElement(Ns.P + "spPr"),
            isText ? new XElement(Ns.P + "txBody", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "lstStyle"), new XElement(Ns.A + "p", new XElement(Ns.A + "endParaRPr"))) : null);

    static XElement Page(string name, XElement? background, IEnumerable<XElement> shapes, params object?[] rest) =>
        new(Ns.P + name, new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", Ns.P.NamespaceName),
            new XElement(Ns.P + "cSld", background,
                new XElement(Ns.P + "spTree",
                    new XElement(Ns.P + "nvGrpSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(Ns.P + "cNvGrpSpPr"), new XElement(Ns.P + "nvPr")),
                    new XElement(Ns.P + "grpSpPr", new XElement(Ns.A + "xfrm", Pair("off", "x", 0, "y", 0), Pair("ext", "cx", 0, "cy", 0), Pair("chOff", "x", 0, "y", 0), Pair("chExt", "cx", 0, "cy", 0))),
                    shapes)),
            rest);

    static XElement Pair(string name, string first, long one, string second, long other) => new(Ns.A + name, new XAttribute(first, one), new XAttribute(second, other));

    /// <summary>A new page of notes for a slide: a picture of it, the place of the notes and the number.</summary>
    string NewNotes(Edit edit, uint slide)
    {
        var master = NotesMaster(edit);
        var number = NotesPlace(4, "Slide Number Placeholder", new XElement(Ns.P + "ph", new XAttribute("type", "sldNum"), new XAttribute("sz", "quarter"), new XAttribute("idx", 5)), true);
        WriteField(number.Element(Ns.P + "txBody")!, "slidenum", NumberOf(slide));
        var page = Page("notes", null,
            [NotesPlace(2, "Slide Image Placeholder", new XElement(Ns.P + "ph", new XAttribute("type", "sldImg")), false), NotesPlace(3, "Notes Placeholder", new XElement(Ns.P + "ph", new XAttribute("type", "body"), new XAttribute("idx", 1)), true), number],
            new XElement(Ns.P + "clrMapOvr", new XElement(Ns.A + "masterClrMapping")));
        page.Descendants(Ns.A + "endParaRPr").Where(e => e.Attribute("lang") == null).ToList().ForEach(e => e.SetAttributeValue("lang", LanguageOf(slide)));
        var part = edit.Add(Folder + "notesSlides/notesSlide1.xml", NotesType, page);
        edit.Relate(part, "notesMaster", master);
        edit.Relate(part, "slide", PartOf(slide));
        edit.Relate(PartOf(slide), "notesSlide", part);
        return part;
    }

    /// <summary>The folder the presentation part lies in.</summary>
    string Folder => context.PresentationPart[..(context.PresentationPart.LastIndexOf('/') + 1)];

    /// <summary>The master of the pages of notes, made where there is none: a page of our own arrangement in the theme of the slides, with the places PowerPoint's has.</summary>
    string NotesMaster(Edit edit)
    {
        var presentation = context.PresentationPart;
        if (edit.Relationships(presentation).FirstOrDefault(r => !r.External && r.Is("notesMaster") && edit.Exists(r.Target)) is { } known)
            return known.Target;
        var root = edit.Root(presentation);
        var size = root.Element(Ns.P + "notesSz");
        var (width, height) = (size.Long("cx") ?? 6858000, size.Long("cy") ?? 9144000);
        var margin = width / 10;
        // The picture has the proportions of the slides, above the middle; the notes lie below it, the four small texts in the corners.
        var (wide, high) = (width - 2 * margin, (width - 2 * margin) * context.SlideHeight / context.SlideWidth);
        if (high > height * 2 / 5)
            (wide, high) = (height * 2 / 5 * context.SlideWidth / context.SlideHeight, height * 2 / 5);
        var (corner, line) = (width * 13 / 30, height / 20);
        XElement Placed(uint id, string name, string type, string? share, int index, long x, long y, long w, long h, string? align, string? anchor)
        {
            var ph = new XElement(Ns.P + "ph", new XAttribute("type", type), share == null ? null : new XAttribute("sz", share), index == 0 ? null : new XAttribute("idx", index));
            var shape = NotesPlace(id, name, ph, type != "sldImg");
            shape.Element(Ns.P + "spPr")!.Add(new XElement(Ns.A + "xfrm", Pair("off", "x", x, "y", y), Pair("ext", "cx", w, "cy", h)), new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")));
            if (type == "sldImg")
                shape.Element(Ns.P + "spPr")!.Add(new XElement(Ns.A + "noFill"), new XElement(Ns.A + "ln", new XAttribute("w", 9525), new XElement(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", "tx1")))));
            else
            {
                shape.Descendants(Ns.A + "bodyPr").First().Add(new XAttribute("vert", "horz"), new XAttribute("lIns", 91440), new XAttribute("tIns", 45720), new XAttribute("rIns", 91440), new XAttribute("bIns", 45720), anchor == null ? null : new XAttribute("anchor", anchor));
                if (align != null)
                    shape.Descendants(Ns.A + "lstStyle").First().Add(new XElement(Ns.A + "lvl1pPr", new XAttribute("algn", align), new XElement(Ns.A + "defRPr", new XAttribute("sz", 1000))));
            }
            return shape;
        }
        var body = Placed(5, "Notes Placeholder", "body", "quarter", 3, margin, height / 12 + high + height / 24, width - 2 * margin, height - line - height / 24 - (height / 12 + high + height / 24), null, null);
        body.Element(Ns.P + "txBody")!.Elements(Ns.A + "p").Remove();
        foreach (var (words, level) in new[] { "Edit the text of the notes", "Second level", "Third level", "Fourth level", "Fifth level" }.Select((w, i) => (w, i)))
            body.Element(Ns.P + "txBody")!.Add(new XElement(Ns.A + "p", new XElement(Ns.A + "pPr", new XAttribute("lvl", level)), new XElement(Ns.A + "r", new XElement(Ns.A + "rPr", new XAttribute("lang", "en-US")), new XElement(Ns.A + "t", words))));
        var number = Placed(7, "Slide Number Placeholder", "sldNum", "quarter", 5, width - corner, height - line, corner, line, "r", "b");
        WriteField(number.Element(Ns.P + "txBody")!, "slidenum", "‹#›");
        var date = Placed(3, "Date Placeholder", "dt", null, 1, width - corner, 0, corner, line, "r", null);
        WriteField(date.Element(Ns.P + "txBody")!, "datetimeFigureOut", null);
        var style = new XElement(Ns.P + "notesStyle", Enumerable.Range(1, 9).Select(level => new XElement(Ns.A + $"lvl{level}pPr", new XAttribute("marL", (level - 1) * 457200), new XAttribute("algn", "l"), new XAttribute("defTabSz", 914400),
            new XAttribute("rtl", 0), new XAttribute("eaLnBrk", 1), new XAttribute("latinLnBrk", 0), new XAttribute("hangingPunct", 1),
            new XElement(Ns.A + "defRPr", new XAttribute("sz", 1200), new XAttribute("kern", 1200), new XElement(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", "tx1"))),
                new XElement(Ns.A + "latin", new XAttribute("typeface", "+mn-lt")), new XElement(Ns.A + "ea", new XAttribute("typeface", "+mn-ea")), new XElement(Ns.A + "cs", new XAttribute("typeface", "+mn-cs"))))));
        var map = new XElement(Ns.P + "clrMap", new[] { ("bg1", "lt1"), ("tx1", "dk1"), ("bg2", "lt2"), ("tx2", "dk2") }.Concat(Enumerable.Range(1, 6).Select(i => ($"accent{i}", $"accent{i}"))).Append(("hlink", "hlink")).Append(("folHlink", "folHlink"))
            .Select(m => new XAttribute(m.Item1, m.Item2)));
        var master = Page("notesMaster", new XElement(Ns.P + "bg", new XElement(Ns.P + "bgRef", new XAttribute("idx", 1001), new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1")))),
            [
                Placed(2, "Header Placeholder", "hdr", "quarter", 0, 0, 0, corner, line, "l", null), date,
                Placed(4, "Slide Image Placeholder", "sldImg", null, 2, (width - wide) / 2, height / 12, wide, high, null, null), body,
                Placed(6, "Footer Placeholder", "ftr", "quarter", 4, 0, height - line, corner, line, "l", "b"), number,
            ], map, style);
        master.Descendants(Ns.A + "endParaRPr").Where(e => e.Attribute("lang") == null).ToList().ForEach(e => e.SetAttributeValue("lang", "en-US"));
        var part = edit.Add(Folder + "notesMasters/notesMaster1.xml", NotesMasterType, master);
        // A theme belongs to one master: the notes get a copy of that of the slides.
        var theme = MasterParts.Select(m => package.FirstRelationship(m, "theme")).FirstOrDefault(t => t is { External: false } && package.Exists(t.Target));
        if (theme != null)
        {
            var copy = edit.Add(theme.Target, package.ContentType(theme.Target), edit.Bytes(theme.Target));
            edit.Relate(part, "theme", copy);
            foreach (var link in package.Relationships(theme.Target))
                edit.RelateAs(copy, link.Id, link.Type, link.Target, link.External);
        }
        var id = edit.Relate(presentation, "notesMaster", part);
        var list = new XElement(Ns.P + "notesMasterIdLst", new XElement(Ns.P + "notesMasterId", new XAttribute(Ns.R + "id", id)));
        if (root.Element(Ns.P + "sldMasterIdLst") is { } masters)
            masters.AddAfterSelf(list);
        else
            root.AddFirst(list);
        return part;
    }
}

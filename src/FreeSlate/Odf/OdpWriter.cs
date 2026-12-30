using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// A presentation of Office as one of OpenDocument, or as a drawing: its masters and each of their layouts as master pages, the slides
/// with what moves on them, their notes and comments, and what the file says of its show. The master pages are named as PowerPoint
/// names them, so that it finds the layouts again.
/// </summary>
sealed partial class OdpWriter
{
    readonly PresentationContext context;
    readonly OdfOutput output;
    readonly OdfPaintWriter paint;
    readonly OdfShapeWriter shapes;
    readonly OdfTextWriter text;
    readonly DeckInfo deck;
    readonly bool drawing;
    readonly double width, height;

    /// <summary>The slides' names, by which links and shows call them.</summary>
    readonly List<string> names = [];

    /// <summary>The master page and the arrangement each layout has become, by its part.</summary>
    readonly Dictionary<string, (string Page, string? Arrangement)> layouts = new(StringComparer.OrdinalIgnoreCase);

    readonly HashSet<string> shown = new(StringComparer.OrdinalIgnoreCase);

    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Presentation(string name) => OdfNs.Presentation + name;

    /// <summary>The file of a presentation.</summary>
    /// <param name="drawing">Whether it is to be a drawing, whose pages know nothing of titles, notes and shows.</param>
    /// <param name="depth">How many documents it lies within.</param>
    /// <param name="marking">Whether what is written says what it was read from, for <see cref="OdfMerge"/>.</param>
    public static byte[] Write(PresentationContext context, bool drawing, bool template, string? password, int depth = 0, bool marking = false) => new OdpWriter(context, drawing, template, depth, marking).Made(password);

    OdpWriter(PresentationContext context, bool drawing, bool template, int depth, bool marking)
    {
        (this.context, this.drawing) = (context, drawing);
        output = new OdfOutput("application/vnd.oasis.opendocument." + (drawing ? "graphics" : "presentation") + (template ? "-template" : ""), depth) { Marking = marking };
        (paint, deck) = (new OdfPaintWriter(output), new DeckInfo(context));
        (width, height) = (context.SlideWidth / OdfUnits.EmuPerPoint, context.SlideHeight / OdfUnits.EmuPerPoint);
        foreach (var part in context.SlideParts)
        {
            var name = context.Load(part).Root?.Element(Ns.P + "cSld").Str("name") is { Length: > 0 } own && !own.Contains(',', StringComparison.Ordinal) && !names.Contains(own) ? own
                : "page" + (names.Count + 1).ToString(CultureInfo.InvariantCulture);
            names.Add(names.Contains(name) ? name + "_" + names.Count.ToString(CultureInfo.InvariantCulture) : name);
        }
        shapes = new OdfShapeWriter(output, context) { Even = !context.OpenDocument, SlideName = number => number >= 1 && number <= names.Count ? names[number - 1] : null };
        text = shapes.Text;
    }

    byte[] Made(string? password)
    {
        var masters = Masters();
        var body = new XElement(OdfNs.Office + (drawing ? "drawing" : "presentation"));
        for (var i = 0; i < context.SlideParts.Count; i++)
            body.Add(Slide(context.SlideParts[i], i + 1));
        if (!drawing)
            body.Add(Show());
        output.Carry(context.Carried);
        return output.Finish(body, masters, OdfMeta.Write(context.Package, context.Load, new XAttribute(OdfNs.Meta + "page-count", context.SlideParts.Count)), Settings(), password);
    }

    /// <summary>A page while it is written: the shapes' sheet with the page's own size of things.</summary>
    static OdfShapeWriter.Sheet Sheet(SlideContext slide, string part, bool held, string? prefix, bool classes, bool pattern) =>
        new(new SlideRenderer(slide, new SvgPaint()), slide, part, held, prefix) { Classes = classes, Pattern = pattern };

    /// <summary>A layout of pages of a size in points.</summary>
    string PageLayout(double width, double height, int first = 1) => output.Styles.Page(new XElement(Style("page-layout-properties"),
        new[] { "top", "bottom", "left", "right" }.Select(s => new XAttribute(OdfNs.Fo + ("margin-" + s), "0cm")), new XAttribute(OdfNs.Fo + "page-width", OdfUnits.PointText(width)),
        new XAttribute(OdfNs.Fo + "page-height", OdfUnits.PointText(height)), new XAttribute(Style("print-orientation"), width >= height ? "landscape" : "portrait"),
        first != 1 ? new XAttribute(Style("first-page-number"), first) : null));

    /// <summary>A name as one of a style: without the signs names of elements cannot have, blanks as PowerPoint writes them.</summary>
    static string Encoded(string name)
    {
        var result = new StringBuilder();
        foreach (var c in name)
            result.Append(char.IsLetterOrDigit(c) || c is '_' or '.' ? c : '-');
        return result.ToString();
    }

    /// <summary>What a master page is called for people: each name once, for its styles are found by it.</summary>
    string Called(string name)
    {
        name = name.Trim().Length > 0 ? name.Trim() : "Master";
        var result = name;
        for (var i = 2; !shown.Add(result); i++)
            result = name + " " + i.ToString(CultureInfo.InvariantCulture);
        return result;
    }

    IEnumerable<string> Parts(string from, string list, string entry, string type)
    {
        var root = context.Load(from).Root;
        foreach (var id in root?.Element(Ns.P + list)?.Elements(Ns.P + entry) ?? [])
        {
            if (id.Attribute(Ns.R + "id")?.Value is { } relation && context.Package.Relationship(from, relation) is { External: false } to && to.Is(type) && context.Package.Exists(to.Target))
                yield return to.Target;
        }
    }

    /// <summary>What a shape without a look of its own has, the presentation's texts outside of placeholders among them.</summary>
    void Usual()
    {
        var plain = XElement.Parse($"<p:sp xmlns:p=\"{Ns.P}\" xmlns:a=\"{Ns.A}\"><p:nvSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
            + "<a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>");
        if (context.SlideParts.FirstOrDefault() is not { } first)
            return;
        var sheet = Sheet(new SlideContext(context, first, 1), first, held: false, null, classes: false, pattern: false);
        if (sheet.Renderer.Look(plain, first, SlideRenderer.OnPage, held: false) is not { } look || sheet.Renderer.TextOf(look, held: false) is not { } words)
            return;
        var level = words.Level(0);
        var letters = OdfTextWriter.Properties(level.First);
        // The language the presentation's own texts have decides which sign stands before decimals.
        if (letters.Attribute(OdfNs.Fo + "language") == null && context.DefaultTextStyle?.Descendants().Select(e => e.Str("lang")).FirstOrDefault(l => l != null) is { } language)
            OdfTextWriter.Language(language, letters);
        output.Common.Add(new XElement(Style("default-style"), new XAttribute(Style("family"), "graphic"), new XElement(Style("graphic-properties"), new XAttribute(Draw("fill"), "none"),
            new XAttribute(Draw("stroke"), "none"), OdfShapeWriter.Body(words, frame: true)), OdfTextWriter.Properties(level, level.First.Size), letters));
        output.Common.Add(new XElement(Style("style"), new XAttribute(Style("name"), "standard"), new XAttribute(Style("family"), "graphic")));
    }

    List<XElement> Masters()
    {
        output.OnMaster = true;
        Usual();
        var result = new List<XElement>();
        var notes = NotesMaster();
        var number = 0;
        foreach (var part in Parts(context.PresentationPart, "sldMasterIdLst", "sldMasterId", "slideMaster"))
        {
            number++;
            var theme = context.Package.FirstRelationship(part, "theme")?.Target is { } themed && context.Package.Exists(themed) ? context.Load(themed).Root : null;
            var name = theme.Str("name") is { Length: > 0 } said ? said : "Master";
            var master = Sheet(new SlideContext(context, part, part), part, held: false, "m" + number.ToString(CultureInfo.InvariantCulture) + "_", !drawing, pattern: true);
            called = CalledOf(master.Slide.Slide.Root, OdfMarks.Called);
            var page = MasterPage($"Master{number.ToString(CultureInfo.InvariantCulture)}-{Encoded(name)}", Called(name), master, null, notes);
            page.AddFirst(Theme(name, master.Slide));
            result.Add(page);
            var count = 0;
            foreach (var layout in Parts(part, "sldLayoutIdLst", "sldLayoutId", "slideLayout"))
            {
                var root = context.Load(layout).Root;
                var (title, kind) = (root?.Element(Ns.P + "cSld").Str("name") ?? "", root.Str("type") ?? "cust");
                count++;
                var known = $"Master{number.ToString(CultureInfo.InvariantCulture)}-Layout{count.ToString(CultureInfo.InvariantCulture)}-{kind}-{Encoded(title)}";
                var sheet = Sheet(new SlideContext(context, layout, part), layout, held: true, $"l{number.ToString(CultureInfo.InvariantCulture)}{count.ToString("00", CultureInfo.InvariantCulture)}_", !drawing, pattern: true);
                called = CalledOf(root, OdfMarks.Called);
                result.Add(MasterPage(known, Called(title), sheet, master, notes));
                layouts[layout] = (known, drawing ? null : Arrangement($"Master{number.ToString(CultureInfo.InvariantCulture)}-PPL{count.ToString(CultureInfo.InvariantCulture)}", title, sheet));
            }
        }
        if (result.Count == 0)
            result.Add(new XElement(Style("master-page"), new XAttribute(Style("name"), "Default"), new XAttribute(Style("page-layout-name"), PageLayout(width, height))));
        var layers = new XElement(Draw("layer-set"), new[] { "layout", "background", "backgroundobjects", "controls", "measurelines" }.Select(l => new XElement(Draw("layer"), new XAttribute(Draw("name"), l))),
            new XElement(Draw("layer"), new XAttribute(Draw("name"), "Invisible"), new XAttribute(Draw("display"), "none")));
        result.Insert(0, layers);
        if (Handout() is { } handout)
            result.Insert(1, handout);
        output.OnMaster = false;
        return result;
    }

    /// <summary>What the page style that is written now is called in the file it was read from; null where nobody asks.</summary>
    string? called;

    string? CalledOf(XElement? root, XName mark) => output.Marking ? (string?)root?.Attribute(mark) : null;

    /// <summary>A master or one of its layouts as a master page; a layout shows what the master shows behind its own shapes.</summary>
    XElement MasterPage(string name, string title, OdfShapeWriter.Sheet sheet, OdfShapeWriter.Sheet? master, Func<XElement?> notes)
    {
        var fill = paint.Fill(sheet.Renderer.Ground, width, height).ToList();
        var page = new XElement(Style("master-page"), new XAttribute(Style("name"), name), title != name ? new XAttribute(Style("display-name"), title) : null,
            called != null ? new XAttribute(OdfMarks.Called, called) : null, new XAttribute(Style("page-layout-name"), PageLayout(width, height, context.Presentation.Root.Int("firstSlideNum") ?? 1)),
            new XAttribute(Draw("style-name"), output.Styles.Style("drawing-page", new XElement(Style("drawing-page-properties"), fill, new XAttribute(Draw("background-size"), "border")))));
        if (master != null && sheet.Slide.Slide.Root.Bool("showMasterSp") != false)
        {
            // What the master shows, in the colors of this layout.
            page.Add(shapes.Shapes(SlideRenderer.Shapes(master.Slide.Slide).Where(s => Placeholders.Ph(s) == null), sheet with { Part = master.Part, Held = false, Prefix = null }));
        }
        if (!drawing)
            Common(name, title, sheet, master ?? sheet, fill);
        page.Add(shapes.Shapes(SlideRenderer.Shapes(sheet.Slide.Slide), sheet with { Family = name }));
        if (!drawing)
            page.Add(notes());
        return page;
    }

    /// <summary>The words of the first placeholder of a page that is of one of these types.</summary>
    static TextRenderer.Looks? Words(OdfShapeWriter.Sheet sheet, params string[] types)
    {
        foreach (var shape in SlideRenderer.Shapes(sheet.Slide.Slide))
        {
            if (Placeholders.Ph(shape) is { } ph && types.Contains(Placeholders.Type(ph)) && sheet.Renderer.Look(shape, sheet.Part, SlideRenderer.OnPage, sheet.Held) is { } look
                && sheet.Renderer.TextOf(look, sheet.Held) is { } words)
                return words;
        }
        return null;
    }

    /// <summary>The styles a master page has for the titles and texts of its slides, which new ones are set in.</summary>
    void Common(string name, string title, OdfShapeWriter.Sheet sheet, OdfShapeWriter.Sheet master, List<XAttribute> fill)
    {
        void Add(string kind, params object?[] content)
        {
            output.Known.Add(name + "-" + kind);
            output.Common.Add(new XElement(Style("style"), new XAttribute(Style("name"), name + "-" + kind), new XAttribute(Style("display-name"), title + "-" + kind),
                new XAttribute(Style("family"), "presentation"), called != null ? new XAttribute(OdfMarks.Called, called + "-" + kind) : null, content));
        }
        void Level(string kind, TextRenderer.Looks words, int level, string? listed)
        {
            var paragraph = words.Level(level);
            Add(kind, new XElement(Style("graphic-properties"), new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none"), OdfShapeWriter.Body(words, frame: true),
                    listed != null && text.Levels(words) is { Count: > 0 } levels ? new XElement(OdfNs.Text + "list-style", new XAttribute(Style("name"), name + "-" + listed), new XAttribute(Style("display-name"), title + "-" + listed), levels) : null),
                OdfTextWriter.Properties(paragraph, paragraph.First.Size, listed != null), OdfTextWriter.Properties(paragraph.First));
        }
        Add("background", new XElement(Style("graphic-properties"), new XAttribute(Draw("stroke"), "none"), fill));
        Add("backgroundobjects", new XElement(Style("graphic-properties"), new XAttribute(Draw("shadow"), "hidden")));
        if ((Words(sheet, "title", "ctrTitle") ?? Words(master, "title", "ctrTitle")) is { } titled)
            Level("title", titled, 0, null);
        if ((Words(sheet, "subTitle") ?? Words(sheet, "body", "obj") ?? Words(master, "body", "obj")) is { } subtitled)
            Level("subtitle", subtitled, 0, null);
        if ((Words(sheet, "body", "obj") ?? Words(master, "body", "obj")) is { } outlined)
        {
            for (var level = 0; level < 9; level++)
                Level("outline" + (level + 1).ToString(CultureInfo.InvariantCulture), outlined, level, level == 0 ? "outline1" : null);
        }
        if (noted != null && Words(noted, "body") is { } spoken)
            Level("notes", spoken, 0, null);
    }

    /// <summary>What places a layout has, as an arrangement new slides are made by.</summary>
    string Arrangement(string name, string title, OdfShapeWriter.Sheet sheet)
    {
        var places = new List<XElement>();
        foreach (var shape in SlideRenderer.Shapes(sheet.Slide.Slide))
        {
            if (OdfShapeWriter.Class(shape) is not { } kind || sheet.Renderer.Look(shape, sheet.Part, SlideRenderer.OnPage, sheet.Held) is not { } look)
                continue;
            places.Add(new XElement(Presentation("placeholder"), new XAttribute(Presentation("object"), kind), OdfShapeWriter.Place(look.Box, 0)));
        }
        output.Common.Add(new XElement(Style("presentation-page-layout"), new XAttribute(Style("name"), name), title.Length > 0 ? new XAttribute(Style("display-name"), title) : null,
            CalledOf(sheet.Slide.Slide.Root, OdfMarks.Masters) is { } arranged ? new XAttribute(OdfMarks.Called, arranged) : null, places));
        return name;
    }

    /// <summary>The master's theme, in the words LibreOffice has for it.</summary>
    static XElement Theme(string name, SlideContext slide)
    {
        var colors = new XElement(OdfNs.Loext + "theme-colors", new XAttribute(OdfNs.Loext + "name", name));
        foreach (var (slot, called) in new[]
        {
            ("dk1", "dark1"), ("lt1", "light1"), ("dk2", "dark2"), ("lt2", "light2"), ("accent1", "accent1"), ("accent2", "accent2"), ("accent3", "accent3"), ("accent4", "accent4"), ("accent5", "accent5"),
            ("accent6", "accent6"), ("hlink", "hyperlink"), ("folHlink", "followed-hyperlink"),
        })
        {
            if (slide.Theme.Colors.TryGetValue(slot, out var color))
                colors.Add(new XElement(OdfNs.Loext + "color", new XAttribute(OdfNs.Loext + "name", called), new XAttribute(OdfNs.Loext + "color", color.ToHex())));
        }
        return new XElement(OdfNs.Loext + "theme", new XAttribute(OdfNs.Loext + "name", name), colors);
    }

    /// <summary>The properties of a page of the presentation: its own filling where it has one, how it comes and what it shows.</summary>
    string PageStyle(string part, IEnumerable<XAttribute>? fill, IEnumerable<XObject>? transition)
    {
        var root = context.Load(part).Root;
        XAttribute Says(string name, bool value) => new(Presentation(name), value ? "true" : "false");
        return output.Styles.Style("drawing-page", new XElement(Style("drawing-page-properties"), fill, new XAttribute(Draw("background-size"), "border"), drawing ? null : new object?[]
        {
            // The master's background is hidden behind one of the slide's own.
            Says("background-visible", fill == null), Says("background-objects-visible", root.Bool("showMasterSp") != false), Says("display-header", false), Says("display-footer", false),
            Says("display-page-number", false), Says("display-date-time", false), new XAttribute(Presentation("visibility"), root.Bool("show") == false ? "hidden" : "visible"), transition,
        }));
    }

    XElement Slide(string part, int number)
    {
        var slide = new SlideContext(context, part, number + (context.Presentation.Root.Int("firstSlideNum") ?? 1) - 1);
        var root = slide.Slide.Root;
        var sheet = Sheet(slide, part, held: true, $"s{number.ToString(CultureInfo.InvariantCulture)}_", !drawing, pattern: false) with
        {
            // The texts whose paragraphs come one by one: those have names.
            Spoken = drawing ? [] : [.. root?.Element(Ns.P + "timing")?.Descendants(Ns.P + "pRg").Select(r => r.Parent?.Parent.Str("spid")).OfType<string>() ?? []],
        };
        // A slide has a filling of its own only where it says one, or where the master's has other colors on it.
        var own = root?.Element(Ns.P + "cSld")?.Element(Ns.P + "bg") != null || root?.Element(Ns.P + "clrMapOvr")?.Element(Ns.A + "overrideClrMapping") != null ? paint.Fill(sheet.Renderer.Ground, width, height).ToList() : null;
        var (page, arrangement) = slide.LayoutPart is { } layout && layouts.TryGetValue(layout, out var known) ? known : ("Default", null);
        Overfull(slide, root);
        var written = shapes.Shapes(SlideRenderer.Shapes(slide.Slide), sheet with { Family = page });
        var timing = drawing ? null : Timing(root, sheet, written, number);
        return output.Told(new XElement(Draw("page"), new XAttribute(Draw("name"), names[number - 1]), timing != null ? new[] { new XAttribute(OdfNs.Xml + "id", PageId(number)), new XAttribute(Draw("id"), PageId(number)) } : null,
            new XAttribute(Draw("style-name"), PageStyle(part, own, drawing ? null : Transition(root, part))), new XAttribute(Draw("master-page-name"), page),
            arrangement != null ? new XAttribute(Presentation("presentation-page-layout-name"), arrangement) : null, written, timing, drawing ? null : Notes(part, number), Remarks(part)), [.. new[] { root }.OfType<XElement>()]);
    }

    /// <summary>
    /// Marks the shapes whose text may be shrunk to them but is not yet, although it is higher than they are: PowerPoint shows it as large as it is said until
    /// somebody types in it, while LibreOffice shrinks every text that may be when it opens the file (measured).
    /// </summary>
    static void Overfull(SlideContext slide, XElement? root)
    {
        // Few words in a large shape need no layout to know that they fit: two lines more than they would fill with wide letters.
        static bool Doubtful(XElement shape)
        {
            var paragraphs = shape.Element(Ns.P + "txBody")!.Elements(Ns.A + "p").Select(p => p.Descendants(Ns.A + "t").Sum(t => t.Value.Length)).ToList();
            var size = shape.Descendants().Select(e => e.Name == Ns.A + "rPr" || e.Name == Ns.A + "endParaRPr" ? e.Long("sz") : null).Max() / 100.0 ?? (Placeholders.Ph(shape) is { } ph && Placeholders.Type(ph) is "title" or "ctrTitle" ? 44 : 32);
            var room = shape.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext");
            var (width, height) = ((room.Long("cx") ?? 6000000) / OdfUnits.EmuPerPoint, (room.Long("cy") ?? 1000000) / OdfUnits.EmuPerPoint);
            return (paragraphs.Sum(p => Math.Ceiling(p * size * 0.7 / Math.Max(1, width - 14.4)) + 0.4) + 1) * size * 1.25 > height;
        }
        var may = new Dictionary<uint, XElement>();
        foreach (var shape in root?.Descendants(Ns.P + "sp") ?? [])
        {
            shape.RemoveAnnotations<OdfShapeWriter.Overfull>();
            if (shape.Element(Ns.P + "txBody") is { } body && body.Descendants(Ns.A + "t").Any() && SlideRenderer.Identity(shape)?.Attribute("id") is { } id && uint.TryParse(id.Value, out var number)
                && body.Element(Ns.A + "bodyPr") is { } said && said.Element(Ns.A + "spAutoFit") == null && said.Element(Ns.A + "noAutofit") == null && said.Element(Ns.A + "normAutofit") is not { HasAttributes: true } && Doubtful(shape))
                may.TryAdd(number, shape);
        }
        if (may.Count == 0)
            return;
        var renderer = new SlideRenderer(slide, new SvgPaint()) { Refitting = may.Keys.ToHashSet() };
        renderer.Scene();
        foreach (var (number, fit) in renderer.Fitted)
        {
            if (fit.Height == null && (fit.Scale < 1 || fit.Reduction > 0) && may.TryGetValue(number, out var shape))
                shape.AddAnnotation(new OdfShapeWriter.Overfull());
        }
    }

    /// <summary>The notes master with its text's levels where a slide's master has those of its body.</summary>
    OdfShapeWriter.Sheet? noted;

    XDocument? notesMaster;

    /// <summary>What every master page says of the notes of its slides; empty for a presentation without a master for them.</summary>
    Func<XElement?> NotesMaster()
    {
        if (drawing || Parts(context.PresentationPart, "notesMasterIdLst", "notesMasterId", "notesMaster").FirstOrDefault() is not { } part)
            return () => null;
        notesMaster = new XDocument(context.Load(part));
        if (notesMaster.Root is { } root && root.Element(Ns.P + "notesStyle") is { } levels)
            levels.ReplaceWith(new XElement(Ns.P + "txStyles", new XElement(Ns.P + "titleStyle"), new XElement(Ns.P + "bodyStyle", levels.Elements()), new XElement(Ns.P + "otherStyle")));
        noted = Sheet(new SlideContext(context, part, part, notesMaster), part, held: false, null, classes: true, pattern: true);
        XElement? made = null;
        return () =>
        {
            made ??= new XElement(Presentation("notes"), new XAttribute(Style("page-layout-name"), NotesLayout()), new XAttribute(Draw("style-name"), output.Styles.Style("drawing-page", new XElement(Style("drawing-page-properties"),
                paint.Fill(noted.Renderer.Ground, width, height)))), shapes.Shapes(SlideRenderer.Shapes(noted.Slide.Slide), noted));
            return new XElement(made);
        };
    }

    /// <summary>The page handouts are printed on, with six slides on each as LibreOffice begins; null for a presentation without one.</summary>
    XElement? Handout()
    {
        if (drawing || Parts(context.PresentationPart, "handoutMasterIdLst", "handoutMasterId", "handoutMaster").FirstOrDefault() is not { } part)
            return null;
        var sheet = Sheet(new SlideContext(context, part, part), part, held: false, null, classes: true, pattern: true);
        var size = context.Presentation.Root?.Element(Ns.P + "notesSz");
        var (wide, high) = ((size.Long("cx") ?? 6858000) / OdfUnits.EmuPerPoint, (size.Long("cy") ?? 9144000) / OdfUnits.EmuPerPoint);
        var picture = Math.Min(wide * 0.38, high * 0.24 * width / height);
        return new XElement(Style("handout-master"), new XAttribute(Style("page-layout-name"), NotesLayout()), new XAttribute(Draw("style-name"), output.Styles.Style("drawing-page",
                new XElement(Style("drawing-page-properties"), paint.Fill(sheet.Renderer.Ground, wide, high)))),
            Enumerable.Range(0, 6).Select(i => new XElement(Draw("page-thumbnail"), new XAttribute(Draw("layer"), "backgroundobjects"),
                OdfShapeWriter.Place((X(wide * (i % 2 == 0 ? 0.28 : 0.72) - picture / 2), X(high * (0.22 + 0.28 * (i / 2)) - picture * height / width / 2), X(picture), X(picture * height / width)), 0))),
            shapes.Shapes(SlideRenderer.Shapes(sheet.Slide.Slide), sheet));

        static double X(double points) => points * OdfUnits.EmuPerPoint;
    }

    string NotesLayout()
    {
        var size = context.Presentation.Root?.Element(Ns.P + "notesSz");
        return PageLayout((size.Long("cx") ?? 6858000) / OdfUnits.EmuPerPoint, (size.Long("cy") ?? 9144000) / OdfUnits.EmuPerPoint);
    }

    /// <summary>The notes of a slide; null for one without.</summary>
    XElement? Notes(string slide, int number)
    {
        if (context.Package.FirstRelationship(slide, "notesSlide")?.Target is not { } part || !context.Package.Exists(part) || noted == null)
            return null;
        var page = new SlideContext(context, part, noted.Part, notesMaster, number);
        var sheet = Sheet(page, part, held: true, $"n{number.ToString(CultureInfo.InvariantCulture)}_", classes: true, pattern: false) with { Shows = number };
        return new XElement(Presentation("notes"), new XAttribute(Draw("style-name"), output.Styles.Style("drawing-page", new XElement(Style("drawing-page-properties"),
            new[] { "display-header", "display-footer", "display-page-number", "display-date-time" }.Select(d => new XAttribute(Presentation(d), "false"))))), shapes.Shapes(SlideRenderer.Shapes(page.Slide), sheet));
    }

    /// <summary>The comments on a slide, their answers behind them.</summary>
    IEnumerable<XElement> Remarks(string part)
    {
        static IEnumerable<string> Lines(string html) => html.Split("</p>", StringSplitOptions.RemoveEmptyEntries)
            .Select(line => System.Net.WebUtility.HtmlDecode(System.Text.RegularExpressions.Regex.Replace(line, "<[^>]*>", "")).Trim('\n', '\r'));
        IEnumerable<XElement> Said(SlideComment comment, (double X, double Y) place)
        {
            var spaced = true;
            yield return new XElement(OdfNs.Office + "annotation", new XAttribute(OdfNs.Svg + "x", OdfUnits.PointText(place.X * 0.75)), new XAttribute(OdfNs.Svg + "y", OdfUnits.PointText(place.Y * 0.75)),
                comment.Author.Length > 0 ? new XElement(OdfNs.Dc + "creator", comment.Author) : null, OdfProperties.Date(comment.Created) is { } date ? new XElement(OdfNs.Dc + "date", date) : null,
                comment.Initials.Length > 0 ? new XElement(OdfNs.Meta + "creator-initials", comment.Initials) : null,
                Lines(comment.Html).Select(line => new XElement(OdfNs.Text + "p", OdfTextWriter.Written(line, ref spaced))));
            foreach (var answer in comment.Replies.SelectMany(r => Said(r, place)))
                yield return answer;
        }
        return Comments.Read(context, part).SelectMany(c => Said(c, c.Position ?? (0, 0)));
    }

    /// <summary>How the presentation is shown, and the shows of some of its slides.</summary>
    XElement Show()
    {
        var show = deck.Show;
        var shows = deck.CustomShows;
        return new XElement(Presentation("settings"), show.Loop ? new XAttribute(Presentation("endless"), "true") : null, !show.ShowAnimation ? new XAttribute(Presentation("animations"), "disabled") : null,
            !show.UseTimings ? new XAttribute(Presentation("force-manual"), "true") : null, show.Mode == "browse" ? new XAttribute(Presentation("full-screen"), "false") : null,
            show.FirstSlide is > 1 and var first && first <= names.Count ? new XAttribute(Presentation("start-page"), names[first - 1]) : null,
            show.CustomShow is { } chosen && shows.FirstOrDefault(s => s.Id == chosen) is { } one ? new XAttribute(Presentation("show"), one.Name) : null,
            shows.Select(s => new XElement(Presentation("show"), new XAttribute(Presentation("name"), s.Name), new XAttribute(Presentation("pages"), string.Join(',', s.Slides.Select(n => names[n - 1]))))));
    }

    /// <summary>The settings a program needs to space the text as Office does: the distances of two paragraphs add up.</summary>
    static XElement Settings()
    {
        static XElement Item(string name, string type, string value) => new(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", name), new XAttribute(OdfNs.Config + "type", type), value);
        return new XElement(OdfNs.Office + "settings", new XElement(OdfNs.Config + "config-item-set", new XAttribute(OdfNs.Config + "name", "ooo:configuration-settings"),
            Item("IsSummationOfParagraphs", "boolean", "true"), Item("ParagraphSummation", "boolean", "true")));
    }
}

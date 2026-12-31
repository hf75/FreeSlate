using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// A presentation or drawing of OpenDocument (.odp, .odg and their templates and flat files) as a presentation of Office:
/// each master page becomes a slide master, the ways its pages arrange their placeholders become layouts, and the pages
/// slides. The meaning is the standard's, as the programs that write these files show them; files PowerPoint wrote are
/// read as it means them.
/// </summary>
sealed partial class OdfPresentation
{
    static readonly XNamespace P = Ns.P, A = Ns.A, R = Ns.R;

    const string Kind = "application/vnd.openxmlformats-officedocument.presentationml.";
    const string ThemeKind = "application/vnd.openxmlformats-officedocument.theme+xml";

    readonly OdfDocument document;
    readonly OdfStyles styles;
    readonly OfficeParts parts;
    readonly OdfText text;

    /// <summary>The slides' size in points.</summary>
    double width = 720, height = 540;

    /// <summary>What a text in no placeholder looks like, by level: the presentation's own text style.</summary>
    readonly (XElement Paragraph, XElement Run)[] common;

    readonly List<Master> masters = [];
    readonly List<Slide> slides = [];

    OdfPresentation(OdfDocument document, OfficeParts? into = null)
    {
        (this.document, styles, parts) = (document, document.Styles, into ?? new("/ppt"));
        text = new OdfText(document, parts, Click) { Held = Held };
        var usual = styles.Below ?? styles.Find("graphic", "standard") ?? styles.Find("graphic", "Graphics");
        var (paragraph, letters) = usual != null ? (styles.Look(usual, "paragraph"), styles.Look(usual, "text")) : (styles.DefaultLook("graphic", "paragraph"), styles.DefaultLook("graphic", "text"));
        common = [.. Enumerable.Range(1, 9).Select(level => Parted(text.Styled(level, paragraph, letters, null, "/ppt/presentation.xml")))];
    }

    /// <summary>The document as the bytes of a .pptx file.</summary>
    public static byte[] Translate(OdfDocument document)
    {
        if (!document.ByOffice && !document.Ours)
            document.Styles.Below = document.Styles.Find("graphic", "standard") ?? new OdfStyle("standard", "graphic", BuiltIn(), automatic: false, master: true);
        return new OdfPresentation(document).Make();
    }

    /// <summary>What shapes stand on in LibreOffice where the file has no style "standard" (measured): green, with a line of 3 points.</summary>
    static XElement BuiltIn() => new(OdfNs.Style + "style",
        new XElement(OdfNs.Style + "graphic-properties", new XAttribute(OdfNs.Draw + "fill", "solid"), new XAttribute(OdfNs.Draw + "fill-color", "#18a303"), new XAttribute(OdfNs.Draw + "stroke", "solid"),
            new XAttribute(OdfNs.Svg + "stroke-width", "3pt"), new XAttribute(OdfNs.Svg + "stroke-color", "#127a02"), new XAttribute(OdfNs.Fo + "padding-left", "0.25cm"), new XAttribute(OdfNs.Fo + "padding-right", "0.25cm"),
            new XAttribute(OdfNs.Fo + "padding-top", "0.125cm"), new XAttribute(OdfNs.Fo + "padding-bottom", "0.125cm"), new XAttribute(OdfNs.Fo + "wrap-option", "wrap")),
        new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Fo + "font-family", "Liberation Sans"), new XAttribute(OdfNs.Fo + "font-size", "18pt")));

    /// <summary>What draws the shapes of a document that is no presentation: those on a chart, or on the sheets of a spreadsheet.</summary>
    /// <param name="folder">The folder the parts they need go to.</param>
    /// <param name="goes">Where a link to a place in the document ("#Sheet2.A1") leads, as Office writes it; null for nowhere.</param>
    /// <param name="cells">The sheets whose cells charts show.</param>
    public static OdfPresentation Beside(OdfDocument document, OfficeParts parts, string folder, Func<string, string?>? goes = null, bool marking = false, IChartSheets? cells = null) =>
        new(document, parts) { marking = marking, folder = folder, goes = goes, cells = cells, apart = !document.ByOffice && !document.Ours };

    /// <summary>What LibreOffice writes with on shapes beside cells and on charts where the file does not say (measured).</summary>
    public static XElement Unsaid() => new(OdfNs.Style + "default-style",
        new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Fo + "font-family", "'Liberation Serif'"), new XAttribute(OdfNs.Fo + "font-size", "12pt")));

    /// <summary>Whether the paragraphs of shapes know no more than their named style and their own (see <see cref="Below"/>), as those of slides.</summary>
    bool apart;

    IChartSheets? cells;

    Func<string, string?>? goes;

    /// <summary>
    /// Shapes of a document that stand in no presentation: as a slide's shapes, each with the place it takes in points.
    /// </summary>
    /// <param name="part">The part they stand in, which their pictures and links belong to.</param>
    public IEnumerable<(XElement Shape, OdfPlace Place)> Loose(string part, IEnumerable<XElement> shapes)
    {
        foreach (var shape in Shapes(shapes, On(part, false), null))
        {
            // No presentation says how a text looks that says nothing of itself: the shape does.
            foreach (var words in shape.DescendantsAndSelf(P + "txBody"))
            {
                var used = words.Elements(A + "p").Select(p => Math.Clamp((int?)p.Element(A + "pPr")?.Attribute("lvl") ?? 0, 0, 8)).Distinct().Order();
                words.Element(A + "lstStyle")?.ReplaceNodes(used.Select(level => Joined(level + 1, common[level])));
            }
            if ((shape.Descendants(A + "xfrm").FirstOrDefault() ?? shape.Descendants(P + "xfrm").FirstOrDefault()) is not { } place || place.Element(A + "off") is not { } off || place.Element(A + "ext") is not { } size)
                continue;
            yield return (shape, new OdfPlace((double)off.Attribute("x")! / 12700, (double)off.Attribute("y")! / 12700, (double)size.Attribute("cx")! / 12700, (double)size.Attribute("cy")! / 12700));
        }
    }

    /// <summary>A level of a text style as the properties of a paragraph and those of its runs.</summary>
    static (XElement Paragraph, XElement Run) Parted(XElement level)
    {
        var run = level.Element(A + "defRPr")!;
        run.Remove();
        return (new XElement(A + "pPr", level.Attributes(), level.Elements()), new XElement(A + "rPr", run.Attributes(), run.Elements()));
    }

    static XElement Joined(int level, (XElement Paragraph, XElement Run) look)
    {
        var result = new XElement(A + $"lvl{level.ToString(CultureInfo.InvariantCulture)}pPr", look.Paragraph.Attributes().Where(a => a.Name.LocalName != "lvl"), look.Paragraph.Elements().Select(e => new XElement(e)));
        result.Add(new XElement(A + "defRPr", look.Run.Attributes().Where(a => a.Name.LocalName is not ("lang" or "dirty" or "err")), look.Run.Elements().Where(e => !e.Name.LocalName.StartsWith("hlink", StringComparison.Ordinal)).Select(e => new XElement(e))));
        return result;
    }

    /// <summary>A place where a page keeps a title, text or picture, and what its text looks like by level.</summary>
    sealed class Holder
    {
        /// <summary>DrawingML's kind of the placeholder ("title", "body", "ftr" …) and its number.</summary>
        public required string Type { get; init; }
        public int? Index { get; init; }
        public OdfPlace? Place { get; init; }
        public XElement? Source { get; init; }
        public (XElement Paragraph, XElement Run)[]? Levels { get; set; }
    }

    /// <summary>A part shapes stand in: a master, a layout, a slide or a page of notes.</summary>
    sealed class Sheet
    {
        public required string Part { get; init; }

        /// <summary>Whether the automatic styles it names are those of the master pages.</summary>
        public bool Master { get; init; }

        /// <summary>The style of the master page its text of several levels is built on: "Default" for "Default-outline2".</summary>
        public string Family { get; init; } = "";

        public required XElement Page { get; init; }
        public required OdfLook Look { get; init; }
        public string? Ground { get; init; }
        public int Number { get; init; }

        /// <summary>The placeholder a class of shape is one of: what its text inherits.</summary>
        public Func<string, Holder?>? Holds { get; init; }

        /// <summary>Whether it is a master or layout, whose placeholders say how others look.</summary>
        public bool Masters { get; init; }

        public Func<XElement, IEnumerable<XNode>?>? Field { get; init; }

        /// <summary>The part's own markup, once it is made.</summary>
        public XElement? Markup { get; set; }

        uint last = 1;

        /// <summary>The sheet this one's shapes stand on in truth, which numbers them.</summary>
        public Sheet? Within { get; init; }

        /// <summary>The shapes' numbers by the names other elements call them by.</summary>
        public Dictionary<string, uint> Shapes { get; } = new(StringComparer.Ordinal);

        /// <summary>The paragraphs that have a name of their own, for effects on them.</summary>
        public Dictionary<string, (uint Shape, int Paragraph)> Paragraphs { get; } = new(StringComparer.Ordinal);

        /// <summary>The films and sounds on the page that run in circles or without a sound.</summary>
        public List<OdfTimeline.Medium> Media { get; } = [];

        public uint Next() => Within?.Next() ?? ++last;

        /// <summary>The number of a shape by its name, which is kept for it where it comes later.</summary>
        public uint Numbered(string name) => Shapes.TryGetValue(name, out var id) ? id : Shapes[name] = Next();
    }

    sealed class Layout
    {
        public required string Name { get; init; }
        public required string Part { get; init; }
        public XElement? Page { get; init; }
        public string? Type { get; set; }

        /// <summary>The arrangement of the file (style:presentation-page-layout) it was made of.</summary>
        public string? Arrangement { get; set; }
        public List<Holder> Holders { get; } = [];
        public bool Hides { get; set; }
        public string? Ground { get; set; }
    }

    sealed class Master
    {
        public required string Name { get; init; }
        public required XElement Page { get; init; }
        public required string Part { get; init; }
        public required string Theme { get; init; }
        public List<Layout> Layouts { get; } = [];
        public List<Holder> Holders { get; } = [];
        public string? Ground { get; set; }

        /// <summary>Whether its background leaves the page's margins free and is a shape for that.</summary>
        public bool Framed { get; set; }
        public Dictionary<string, Layout> ByName { get; } = new(StringComparer.Ordinal);
    }

    sealed record Slide(XElement Page, string Part, Master Master, Layout Layout, Sheet Sheet);

    /// <summary>Whether what is made says which element of the file it was made of: that of a presentation, not of one of its shapes in a text.</summary>
    bool marking;

    byte[] Make()
    {
        OdfMarks.Put(document.Roots);
        text.Marking = marking = true;
        var pages = document.Body.Elements(OdfNs.Draw + "page").ToList();
        foreach (var declaration in document.Body.Elements().Where(e => e.Name.Namespace == OdfNs.Presentation && e.Name.LocalName.EndsWith("-decl", StringComparison.Ordinal)))
            declarations[(declaration.Name.LocalName, (string?)declaration.Attribute(OdfNs.Presentation + "name") ?? "")] = declaration;
        Measure(pages);
        ReadMasters(pages);
        var number = FirstNumber(pages);
        foreach (var page in pages)
            AddSlide(page, number++);
        foreach (var slide in slides)
            Fill(slide);
        Finish(pages);
        var made = parts.ToArray();
        return Fitted(made) ? parts.ToArray() : made;
    }

    /// <summary>
    /// Text that shrinks to its shape without a word of how far, as LibreOffice writes it, gets the scale it fits at, and shapes that grow with
    /// their text get the size it needs: PowerPoint fits a text only when somebody changes it, LibreOffice whenever it opens a file.
    /// </summary>
    bool Fitted(byte[] made)
    {
        static XElement? Fit(XElement shape) => shape.Element(P + "txBody")?.Element(A + "bodyPr")?.Element(A + "normAutofit") is { } fit && fit.Attribute("fontScale") == null ? fit : null;
        var wanting = new List<(Slide Slide, Dictionary<uint, XElement> Fits)>();
        foreach (var slide in slides)
        {
            var fits = new Dictionary<uint, XElement>();
            foreach (var shape in slide.Sheet.Markup!.Descendants(P + "sp"))
            {
                if ((Fit(shape) ?? (Grows(shape) ? shape : null)) is { } fit && shape.Descendants(A + "t").Any(t => t.Value.Length > 0) && (uint?)shape.Element(P + "nvSpPr")?.Element(P + "cNvPr")?.Attribute("id") is { } id)
                    fits.TryAdd(id, fit);
            }
            if (fits.Count > 0)
                wanting.Add((slide, fits));
        }
        if (document.ByOffice || document.Ours || wanting.Count == 0)
            return false;
        using var package = OpcPackage.Open(made);
        var context = new PresentationContext(package);
        var changed = false;
        foreach (var (slide, fits) in wanting)
        {
            var renderer = new SlideRenderer(new SlideContext(context, slide.Part, slides.IndexOf(slide) + 1), new SvgPaint()) { RefittingFinely = true, Refitting = fits.Keys.ToHashSet() };
            renderer.Scene();
            foreach (var (id, fit) in renderer.Fitted)
            {
                if (fits.TryGetValue(id, out var shape) && shape.Name == P + "sp")
                {
                    changed |= Grown(shape, fit);
                    continue;
                }
                if (fit.Height != null || fit.Scale > 0.9999 && fit.Reduction < 0.0001 || !fits.TryGetValue(id, out var element))
                    continue;
                if (fit.Scale <= 0.9999)
                    element.SetAttributeValue("fontScale", (long)Math.Round(fit.Scale * 100000));
                if (fit.Reduction >= 0.0001)
                    element.SetAttributeValue("lnSpcReduction", (long)Math.Round(fit.Reduction * 100000));
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>
    /// That a shape grows with its text: a frame, which does not get smaller, or another, which does; and which side of it stays as its width
    /// changes ("left", "right", else its middle).
    /// </summary>
    sealed record Growing(bool Frame, string? Side);

    static Growing? GrowthOf(XElement shape) => shape.Element(P + "txBody")?.Element(A + "bodyPr")?.Annotation<Growing>();

    /// <summary>Whether a shape grows with its text and one sees it: the text of an upright box without line and filling stands where it stands.</summary>
    static bool Grows(XElement shape) => GrowthOf(shape) != null && shape.Element(P + "spPr") is { } properties
        && (properties.Element(A + "custGeom") != null || (string?)properties.Element(A + "prstGeom")?.Attribute("prst") is not (null or "rect")
            || properties.Element(A + "noFill") == null || properties.Element(A + "ln") is { } line && line.Element(A + "noFill") == null);

    /// <summary>
    /// Makes a shape as large as its text needs. Of a custom shape the area for text becomes as high as the text, the shape higher or lower with it,
    /// and as wide where lines do not break; a frame only becomes larger. Its top, middle or bottom stays by the place of the text, and
    /// its left, middle or right (measured with LibreOffice 26.8: 370 shapes in drawings and on slides).
    /// </summary>
    static bool Grown(XElement shape, TextFit fit)
    {
        var properties = shape.Element(P + "spPr")!;
        if (fit.Height == null || fit.Vertical != null || fit.Area is not { Width: > 0, Height: > 0 } area || GrowthOf(shape) is not { } growing
            || (properties.Element(A + "xfrm") ?? fit.Transform) is not { } placed || placed.Element(A + "off") is not { } off || placed.Element(A + "ext") is not { } ext)
            return false;
        var (x, y, w, h) = ((double)off.Attribute("x")!, (double)off.Attribute("y")!, (double)ext.Attribute("cx")!, (double)ext.Attribute("cy")!);
        var high = growing.Frame ? Math.Max(h, fit.Needed * Units.EmuPerPoint) : h * fit.Needed / area.Height;
        var wide = fit.Width is not { } across ? w : growing.Frame ? Math.Max(w, across * Units.EmuPerPoint) : w * across / area.Width;
        const double little = 0.05 * Units.EmuPerPoint;
        if (Math.Abs(high - h) < little && Math.Abs(wide - w) < little)
            return false;
        // What stays is said in the shape's own directions, which a turned one's are not the slide's; it turns about its middle.
        var (dx, dy) = ((w - wide) * (growing.Side switch { "left" => 0, "right" => 1, _ => 0.5 } - 0.5), (h - high) * (fit.Anchor switch { "ctr" => 0.5, "b" => 1, _ => 0.0 } - 0.5));
        var (sin, cos) = Math.SinCos(((double?)placed.Attribute("rot") ?? 0) / 60000 * Math.PI / 180);
        var (middleX, middleY) = (x + w / 2 + dx * cos - dy * sin, y + h / 2 + dx * sin + dy * cos);
        var made = new XElement(A + "xfrm", placed.Attributes(), new XElement(A + "off", new XAttribute("x", (long)Math.Round(middleX - wide / 2)), new XAttribute("y", (long)Math.Round(middleY - high / 2))),
            new XElement(A + "ext", new XAttribute("cx", (long)Math.Round(wide)), new XAttribute("cy", (long)Math.Round(high))));
        if (properties.Element(A + "xfrm") is { } own)
            own.ReplaceWith(made);
        else
            properties.AddFirst(made);
        return true;
    }

    readonly Dictionary<(string Kind, string Name), XElement> declarations = [];

    XElement? PageLayout(XElement? master) => (string?)master?.Attribute(OdfNs.Style + "page-layout-name") is { } name && styles.PageLayouts.GetValueOrDefault(name) is { } layout ? layout.Element(OdfNs.Style + "page-layout-properties") : null;

    static readonly (double Width, double Height) A4 = (21 / 2.54 * 72, 29.7 / 2.54 * 72);

    /// <summary>The size of a master's pages in points: a side its layout does not say is that of A4 (measured with LibreOffice); null for one without a layout.</summary>
    (double Width, double Height)? PageSize(XElement? master)
    {
        if (PageLayout(master) is not { } layout)
            return null;
        double Side(string name, double otherwise) => Math.Abs(OdfUnits.Points((string?)layout.Attribute(OdfNs.Fo + name)) ?? 0) is > 0 and var points ? points : otherwise;
        return (Side("page-width", A4.Width), Side("page-height", A4.Height));
    }

    /// <summary>
    /// A presentation has one size of slides: that of its first page, or the one all pages of a drawing have room in. Where no layout says any, slides are 28 by 15.75 centimeters large and the
    /// pages of drawings A4 (measured with LibreOffice).
    /// </summary>
    void Measure(List<XElement> pages)
    {
        var sizes = pages.Select(p => PageSize(styles.MasterPage((string?)p.Attribute(OdfNs.Draw + "master-page-name")))).Where(s => s != null).Select(s => s!.Value).ToList();
        if (sizes.Count == 0 && PageSize(styles.MasterPages.FirstOrDefault()) is { } only)
            sizes.Add(only);
        (width, height) = document.Kind is OdfKind.Drawing
            ? sizes.Count > 0 ? (sizes.Max(s => s.Width), sizes.Max(s => s.Height)) : A4
            : sizes.Count > 0 ? sizes[0] : (28 / 2.54 * 72, 15.75 / 2.54 * 72);
        (width, height) = (Math.Min(width, 160_000), Math.Min(height, 160_000));
    }

    int FirstNumber(List<XElement> pages) =>
        OdfUnits.Whole((string?)PageLayout(styles.MasterPage((string?)pages.FirstOrDefault()?.Attribute(OdfNs.Draw + "master-page-name")))?.Attribute(OdfNs.Style + "first-page-number")) ?? 1;

    [GeneratedRegex(@"^Master(\d+)-Layout(\d+)-([A-Za-z0-9]+)-(.*)$")]
    private static partial Regex OfficeLayout();

    [GeneratedRegex(@"^Master(\d+)-(.*)$")]
    private static partial Regex OfficeMaster();

    void ReadMasters(List<XElement> pages)
    {
        if (styles.MasterPages.Count == 0)
            styles.MasterPages.Add(new XElement(OdfNs.Style + "master-page", new XAttribute(OdfNs.Style + "name", "Default")));
        var byNumber = new Dictionary<string, Master>(StringComparer.Ordinal);
        foreach (var page in styles.MasterPages)
        {
            var name = (string?)page.Attribute(OdfNs.Style + "name") ?? "";
            if (OfficeLayout().Match(name) is { Success: true } known && byNumber.TryGetValue(known.Groups[1].Value, out var group))
            {
                var type = known.Groups[3].Value;
                AddLayout(group, name, page, type is "cust" ? null : type, document.Ours && (string?)page.Attribute(OdfNs.Style + "display-name") is { Length: > 0 } called ? called : known.Groups[4].Value.Replace('-', ' '));
                continue;
            }
            var number = (masters.Count + 1).ToString(CultureInfo.InvariantCulture);
            var master = new Master { Name = name, Page = page, Part = $"/ppt/slideMasters/slideMaster{number}.xml", Theme = $"/ppt/theme/theme{number}.xml" };
            masters.Add(master);
            master.Ground = Ground(page, true, name, null);
            ReadHolders(master);
            if (OfficeMaster().Match(name) is { Success: true } numbered)
                byNumber.TryAdd(numbered.Groups[1].Value, master);
        }
        foreach (var page in pages)
            LayoutOf(page);
        foreach (var master in masters)
        {
            if (master.Layouts.Count == 0)
                AddLayout(master, "", null, "blank", "Blank");
        }
    }

    (Master Master, Layout Layout) LayoutOf(XElement page)
    {
        var name = (string?)page.Attribute(OdfNs.Draw + "master-page-name");
        foreach (var known in masters)
        {
            if (name != null && known.ByName.TryGetValue(name, out var own))
                return (known, own);
        }
        var master = masters.FirstOrDefault(m => m.Name == name) ?? masters[0];
        var arrangement = (string?)page.Attribute(OdfNs.Presentation + "presentation-page-layout-name") ?? "";
        // Pages that name no arrangement are told apart by the placeholders they have.
        var classes = page.Elements().Select(e => (string?)e.Attribute(OdfNs.Presentation + "class")).Where(c => c is "title" or "subtitle" or "outline" or "text" or "object" or "chart" or "table" or "graphic").ToList();
        var key = "\n" + arrangement + "\n" + string.Join(' ', classes);
        if (master.ByName.TryGetValue(key, out var layout))
            return (master, layout);
        var boxes = styles.SlideLayouts.GetValueOrDefault(arrangement)?.Elements(OdfNs.Presentation + "placeholder").ToList() ?? [];
        var holds = classes.Count > 0 ? classes : [.. boxes.Select(b => (string?)b.Attribute(OdfNs.Presentation + "object")).Where(c => c is "title" or "subtitle" or "outline" or "text" or "object" or "chart" or "table" or "graphic")];
        var (type, title) = string.Join(' ', holds) switch
        {
            "" => ("blank", "Blank"),
            "title" => ("titleOnly", "Title Only"),
            "title subtitle" => ("title", "Title Slide"),
            "title outline" or "title object" or "title text" => ("obj", "Title and Content"),
            "title outline outline" or "title object object" or "title outline object" or "title object outline" => ("twoObj", "Two Content"),
            _ => (null, "Layout " + (master.Layouts.Count + 1).ToString(CultureInfo.InvariantCulture)),
        };
        if (master.Layouts.Any(l => l.Name == title))
            title += " " + (master.Layouts.Count + 1).ToString(CultureInfo.InvariantCulture);
        layout = AddLayout(master, key, null, type, title);
        layout.Arrangement = arrangement;
        var index = 1;
        for (var i = 0; i < holds.Count; i++)
        {
            var kind = holds[i]!;
            var box = boxes.Where(b => (string?)b.Attribute(OdfNs.Presentation + "object") == kind).Skip(holds.Take(i).Count(h => h == kind)).FirstOrDefault()
                ?? page.Elements().Where(e => (string?)e.Attribute(OdfNs.Presentation + "class") == kind).Skip(holds.Take(i).Count(h => h == kind)).FirstOrDefault();
            var place = box != null ? OdfPlace.Of(box) : (OdfPlace?)null;
            // A slide has one title: others are texts of their own, which know their places.
            if (kind == "title" && holds.IndexOf("title") < i)
                continue;
            if (kind == "title")
                layout.Holders.Add(new Holder { Type = type == "title" ? "ctrTitle" : "title", Place = place, Levels = master.Holders.FirstOrDefault(h => h.Type == "title")?.Levels });
            else if (kind == "subtitle")
                layout.Holders.Add(new Holder { Type = "subTitle", Index = index++, Place = place, Levels = Levels(master, "subtitle") });
            else
            {
                layout.Holders.Add(new Holder
                {
                    Type = kind switch { "outline" or "object" => "obj", "text" => "body", "chart" => "chart", "table" => "tbl", _ => "pic" }, Index = index++, Place = place,
                    Levels = master.Holders.FirstOrDefault(h => h.Type == "body")?.Levels,
                });
            }
        }
        return (master, layout);
    }

    Layout AddLayout(Master master, string key, XElement? page, string? type, string name)
    {
        var number = (masters.Sum(m => m.Layouts.Count) + 1).ToString(CultureInfo.InvariantCulture);
        var layout = new Layout { Name = name, Part = $"/ppt/slideLayouts/slideLayout{number}.xml", Page = page, Type = type, Ground = master.Ground };
        master.Layouts.Add(layout);
        master.ByName[key] = layout;
        if (page != null)
        {
            layout.Ground = Ground(page, true, key, null) ?? master.Ground;
            var index = 0;
            foreach (var shape in page.Elements())
            {
                if ((string?)shape.Attribute(OdfNs.Presentation + "class") is not { } kind || shape.Name == OdfNs.Presentation + "notes" || Placeholder(kind) is not { } holder)
                    continue;
                if (kind == "title" && type == "title")
                    holder = "ctrTitle";
                layout.Holders.Add(new Holder
                {
                    Type = holder, Index = holder is "title" or "ctrTitle" ? null : holder is "dt" ? 10 : holder is "ftr" ? 11 : holder is "sldNum" ? 12 : ++index, Place = OdfPlace.Of(shape), Source = shape,
                    Levels = Levels(shape, true, key, layout.Part, layout.Ground),
                });
            }
        }
        return layout;
    }

    /// <summary>The kind of placeholder a class of OpenDocument is.</summary>
    static string? Placeholder(string kind) => kind switch
    {
        "title" => "title",
        "subtitle" => "subTitle",
        "outline" or "object" => "obj",
        "text" => "body",
        "chart" => "chart",
        "table" => "tbl",
        "graphic" => "pic",
        "orgchart" => "dgm",
        "date-time" => "dt",
        "footer" => "ftr",
        "header" => "hdr",
        "page-number" => "sldNum",
        "notes" => "body",
        "page" => "sldImg",
        _ => null,
    };

    void ReadHolders(Master master)
    {
        foreach (var shape in master.Page.Elements())
        {
            if (shape.Name == OdfNs.Presentation + "notes" || (string?)shape.Attribute(OdfNs.Presentation + "class") is not { } kind)
                continue;
            var type = kind switch { "title" => "title", "outline" or "text" or "object" => "body", "date-time" => "dt", "footer" => "ftr", "page-number" => "sldNum", _ => null };
            if (type != null && master.Holders.All(h => h.Type != type))
                master.Holders.Add(new Holder { Type = type, Index = type switch { "body" => 1, "dt" => 2, "ftr" => 3, "sldNum" => 4, _ => null }, Place = OdfPlace.Of(shape), Source = shape, Levels = Levels(shape, true, master.Name, master.Part, master.Ground) });
        }
        // A master without them still has styles for its pages' titles and texts.
        if (master.Holders.All(h => h.Type != "title"))
            master.Holders.Add(new Holder { Type = "title", Levels = Levels(master, "title") });
        if (master.Holders.All(h => h.Type != "body"))
            master.Holders.Add(new Holder { Type = "body", Index = 1, Levels = Levels(master, "outline1") });
    }

    /// <summary>The levels of a master's text by the name of its style.</summary>
    (XElement Paragraph, XElement Run)[]? Levels(Master master, string name) =>
        styles.Find("presentation", master.Name + "-" + name, true) is { } style ? Levels(new XElement(OdfNs.Draw + "frame", new XAttribute(OdfNs.Presentation + "style-name", style.Name)), true, master.Name, master.Part, master.Ground)
            : name == "subtitle" ? master.Holders.FirstOrDefault(h => h.Type == "body")?.Levels : common;

    /// <summary>What the nine levels of a placeholder's text look like: by its paragraphs, or by its styles where it holds none.</summary>
    (XElement Paragraph, XElement Run)[] Levels(XElement shape, bool master, string family, string part, string? ground)
    {
        var below = Below(shape, master, family);
        var list = ListOf(shape, master);
        var result = new (XElement Paragraph, XElement Run)?[9];
        for (var level = 1; level <= 9; level++)
        {
            var (paragraph, letters) = below(level);
            var levelled = family.Length > 0 && level > 1 && styles.Find("presentation", family + "-outline" + level.ToString(CultureInfo.InvariantCulture), true) is { } own ? ListOf(own) ?? list : list;
            result[level - 1] = Parted(text.Styled(level, paragraph, letters, levelled, part));
        }
        var holder = shape.Element(OdfNs.Draw + "text-box") ?? shape;
        foreach (var paragraph in text.Paragraphs(holder, new TextPlace { Part = part, Master = master, Below = below, List = list, Ground = ground, Apart = true }))
        {
            if (paragraph.Element(A + "pPr") is not { } properties || !holder.Elements().Any(e => e.Name.Namespace == OdfNs.Text))
                continue;
            var at = (int?)properties.Attribute("lvl") ?? 0;
            var run = paragraph.Descendants(A + "rPr").FirstOrDefault() ?? paragraph.Element(A + "endParaRPr")!;
            result[at] = (new XElement(properties), new XElement(A + "rPr", run.Attributes(), run.Elements()));
            // Deeper levels the placeholder shows none of look as the last one it shows.
            if (document.ByOffice)
            {
                for (var deeper = at + 1; deeper < 9; deeper++)
                    result[deeper] = result[at];
            }
        }
        return [.. result.Select(r => r!.Value)];
    }

    /// <summary>
    /// The style of a shape: one of the presentation's, or one of a drawing's shapes. A frame of a text that names none, or none the file
    /// has, stands in the common one of its kind (measured with LibreOffice: frames, pictures and formulas at every anchor).
    /// </summary>
    public OdfStyle? StyleOf(XElement shape, bool master)
    {
        var said = (string?)shape.Attribute(OdfNs.Presentation + "style-name");
        var style = styles.Find("presentation", said, master);
        if (said != null && !silent && !document.ByOffice && !document.Ours && style is null or { Automatic: true })
            style = Placeheld(shape, style, master) ?? style;
        return style ?? styles.Find("graphic", (string?)shape.Attribute(OdfNs.Draw + "style-name"), master)
            ?? (silent && !document.ByOffice && !document.Ours ? styles.Find("graphic", OdfBuiltInStyles.Usual(document, shape), master) : null);
    }

    /// <summary>
    /// The style of a slide's title, outline or notes that is not there, stands on none, or on one that is not there: it stands on the one the
    /// master page has for texts of its kind (measured with LibreOffice). Null where the style knows by itself what it stands on.
    /// </summary>
    OdfStyle? Placeheld(XElement shape, OdfStyle? style, bool master)
    {
        var kind = (string?)shape.Attribute(OdfNs.Presentation + "class") switch { "title" or "text" => "title", "subtitle" => "subtitle", "outline" => "outline1", "notes" => "notes", _ => null };
        if (kind == null || style?.Parent is { } parent && styles.Find("presentation", parent, true) is { Automatic: false })
            return null;
        var page = shape.Ancestors().FirstOrDefault(e => e.Name == OdfNs.Draw + "page" || e.Name == OdfNs.Style + "master-page");
        var usual = (string?)page?.Attribute(page.Name == OdfNs.Draw + "page" ? OdfNs.Draw + "master-page-name" : OdfNs.Style + "name") + "-" + kind;
        if (styles.Find("presentation", usual, true) is not { Automatic: false })
            return null;
        if (!placeheld.TryGetValue((style, usual), out var made))
            placeheld[(style, usual)] = made = new OdfStyle(style?.Name ?? "", "presentation", style?.Element ?? new XElement(OdfNs.Style + "style"), true, style?.Master ?? master) { Instead = usual };
        return made;
    }

    readonly Dictionary<(OdfStyle?, string), OdfStyle> placeheld = [];

    /// <summary>Whether a shape's style is a common one or built on one: only those say of themselves where in its line an object stands.</summary>
    internal bool Founded(XElement shape, bool master) => StyleOf(shape, master) is { } style && styles.Chain(style).Any(s => !s.Automatic);

    OdfLook LookOf(XElement shape, bool master)
    {
        var style = StyleOf(shape, master);
        // The drawn shapes of a text know nothing of the styles its frames stand on, even where theirs name one.
        if (silent && !document.ByOffice && style is { Automatic: true } && (shape.Name.LocalName != "frame" || LoneFrame(shape, master)))
            return styles.Over(styles.DefaultLook("graphic", "graphic"), style, "graphic");
        var look = (style ?? styles.Below) is { } known ? LookOf(known, "graphic") : styles.DefaultLook("graphic", "graphic");
        if (!silent || shape.Name.LocalName != "frame")
            return look;
        // The frames of a text are filled and have lines only where their own styles say so: the default one is that of drawn shapes.
        bool Says(string name) => style != null && styles.Chain(style).Any(s => s.Element.Element(OdfNs.Style + "graphic-properties")?.Attribute(OdfNs.Draw + name) != null);
        if (!Says("fill"))
            look = look.Without(OdfNs.Draw + "fill", OdfNs.Draw + "fill-color");
        if (!document.ByOffice && !document.Ours && shape.Parent?.Name != OdfNs.Draw + "g" && shape.Elements().All(e => e.Name != OdfNs.Draw + "object" && e.Name != OdfNs.Draw + "object-ole"))
        {
            // The text's own frames and pictures have borders and a shadow within their size, and nothing of what is said of shapes; a picture whose style stands on none is
            // drawn, and has only that (measured with LibreOffice).
            if (OwnFrame(shape, master))
                return look.Without(OdfNs.Draw + "stroke", OdfNs.Draw + "shadow", OdfNs.Loext + "glow-radius", OdfNs.Loext + "softedge-radius");
            if (shape.Element(OdfNs.Draw + "image") != null)
                look = look.Without([OdfNs.Style + "shadow", .. new[] { "left", "top", "right", "bottom" }.SelectMany(s => new[] { OdfNs.Fo + ("border-" + s), OdfNs.Fo + ("padding-" + s) })]);
        }
        return Says("stroke") ? look : look.Without(OdfNs.Draw + "stroke");
    }

    /// <summary>
    /// Whether a frame in a text is a text box of the drawing tools rather than one of the text's own frames: its automatic style is
    /// built on none (so LibreOffice tells them apart). Such a box has the line and filling of shapes, and grows with its text.
    /// </summary>
    internal bool LoneFrame(XElement shape, bool master) => silent && !document.ByOffice && !document.Ours && shape.Name.LocalName == "frame" && shape.Element(OdfNs.Draw + "text-box") != null
        && StyleOf(shape, master) is { Automatic: true, Parent: null };

    /// <summary>Whether what stands in a text is one of its own frames, with words or a picture, and nothing that is drawn (see <see cref="LoneFrame"/>).</summary>
    internal bool OwnFrame(XElement shape, bool master) => shape.Name.LocalName == "frame" && StyleOf(shape, master) is not { Automatic: true, Parent: null };

    /// <summary>
    /// Whether a shape in a text has a frame of the text within it, whose words are laid out as the text's own and cut where the frame
    /// ends: its style stands on that of the frames itself (so LibreOffice tells them apart; those of its drawing tools, lines, boxes and
    /// ellipses among them, never have one).
    /// </summary>
    internal bool HoldsFrame(XElement shape, bool master) => silent && !document.ByOffice && !document.Ours && shape.Name.LocalName == "custom-shape" && StyleOf(shape, master)?.Parent == "Frame";

    /// <summary>A style's look; what stands below the presentation's own styles is what all shapes stand on.</summary>
    OdfLook LookOf(OdfStyle style, string kind)
    {
        if (style.Family != "presentation" || styles.Default("presentation") != null)
            return styles.Look(style, kind);
        if (merged.TryGetValue((style, kind), out var look))
            return look;
        look = styles.DefaultLook("graphic", kind);
        foreach (var step in styles.Chain(style).Reverse())
            look = styles.Over(look, step, kind);
        return merged[(style, kind)] = look;
    }

    readonly Dictionary<(OdfStyle, string), OdfLook> merged = [];

    /// <summary>The list style a shape's own style holds.</summary>
    XElement? ListOf(XElement shape, bool master) => StyleOf(shape, master) is { } style ? ListOf(style) : null;

    XElement? ListOf(OdfStyle style) => styles.Chain(style).Select(s => s.Element.Element(OdfNs.Style + "graphic-properties")?.Element(OdfNs.Text + "list-style")).FirstOrDefault(l => l != null);

    /// <summary>What the words of the shapes of a text stand on where another program wrote it.</summary>
    (OdfLook Paragraph, OdfLook Text)? drawnWords;

    /// <summary>
    /// What stands below the paragraphs of a shape: its style, and for the levels of an outline the master page's style of
    /// each, over which the shape's own changes lie. In LibreOffice those reach the shape alone: its paragraphs know the named
    /// style and their own (measured: sizes, alignment, distances and directions said by a shape's automatic style or that of its
    /// text have no effect on them).
    /// </summary>
    Func<int, (OdfLook Paragraph, OdfLook Text)> Below(XElement shape, bool master, string family)
    {
        // The words of a dimension line are the only ones that have the letters of its own style and of that of its text (measured with LibreOffice).
        var measures = shape.Name == OdfNs.Draw + "measure";
        if (silent && !document.ByOffice && !document.Ours && !measures)
        {
            // The words of a text's shapes stand on the defaults alone: the letters and the alignment paragraphs have where nothing is said, and
            // over them what is said of all shapes; no style of a shape or of its text reaches them (measured with LibreOffice).
            if (drawnWords is not { } plain)
            {
                var (lines, letters) = (OdfLook.Empty, styles.DefaultLook("paragraph", "text"));
                if (styles.DefaultLook("paragraph", "paragraph")[OdfNs.Fo + "text-align"] is { } align)
                    lines = lines.With(new XElement(OdfNs.Style + "paragraph-properties", new XAttribute(OdfNs.Fo + "text-align", align)));
                if (styles.Default("graphic") is { } usual)
                    (lines, letters) = (styles.Over(lines, usual, "paragraph"), styles.Over(letters, usual, "text"));
                drawnWords = plain = (lines, letters);
            }
            return _ => plain;
        }
        var strict = apart || !silent && styles.Below != null && !measures;
        var style = StyleOf(shape, master) ?? (apart || !silent ? styles.Below : null);
        var whole = strict ? null : styles.Find("paragraph", (string?)shape.Attribute(OdfNs.Draw + "text-style-name"), master);
        var steps = style == null ? [] : styles.Chain(style).Where(s => !strict || !s.Automatic).ToList();
        if (strict)
            style = steps.FirstOrDefault();
        var named = steps.FirstOrDefault(s => !s.Automatic);
        var outline = named is { Family: "presentation" } && named.Name.Length > 1 && named.Name[..^1].EndsWith("-outline", StringComparison.Ordinal) && char.IsAsciiDigit(named.Name[^1]) ? named.Name[..^1] : null;
        var known = new Dictionary<int, (OdfLook, OdfLook)>();
        return depth =>
        {
            var level = outline != null ? Math.Max(1, depth) : 0;
            if (known.TryGetValue(level, out var look))
                return look;
            OdfLook Kind(string kind)
            {
                OdfLook below;
                if (level > 1 && styles.Find("presentation", outline + level.ToString(CultureInfo.InvariantCulture), master) is { } deeper)
                {
                    below = LookOf(deeper, kind);
                    foreach (var step in steps.TakeWhile(s => s.Automatic).Reverse())
                        below = styles.Over(below, step, kind);
                }
                else
                    below = style != null ? LookOf(style, kind) : styles.DefaultLook("graphic", kind);
                return whole != null ? styles.Over(below, whole, kind, withParents: true) : below;
            }
            return known[level] = (Kind("paragraph"), Kind("text"));
        };
    }

    /// <summary>What a page is painted with: its own filling, else that of the master's background; null for none.</summary>
    XElement? Background(XElement page, bool master, string family, OdfPaint paint)
    {
        var look = styles.Look("drawing-page", (string?)page.Attribute(OdfNs.Draw + "style-name"), "drawing-page", master);
        // A page's own filling lies over the master's, which background-visible speaks of.
        if (look[OdfNs.Draw + "fill"] is { } kind && kind != "none")
            return paint.Fill(look, width, height, ground: true);
        if (master && styles.Find("presentation", family + "-background", true) is { } style && LookOf(style, "graphic") is var background && background[OdfNs.Draw + "fill"] != "none")
            return paint.Fill(background, width, height, "solid", ground: true);
        return !master && look[OdfNs.Presentation + "background-visible"] == "false" ? new XElement(A + "solidFill", OdfPaint.Color("FFFFFF")) : null;
    }

    /// <summary>A background that leaves the margins of its page white, as a shape of its own that lies under all others; null for one of the whole page.</summary>
    XElement? Framed(Sheet sheet, XElement page, bool master, XElement fill)
    {
        var below = master ? page : styles.MasterPage((string?)page.Attribute(OdfNs.Draw + "master-page-name"));
        string? Said(XElement? of, bool ofMaster) => styles.Look("drawing-page", (string?)of?.Attribute(OdfNs.Draw + "style-name"), "drawing-page", ofMaster)[OdfNs.Draw + "background-size"];
        if (document.ByOffice || fill.Name.LocalName == "noFill" || (Said(page, master) ?? Said(below, true)) != "border" || PageLayout(below) is not { } layout)
            return null;
        double Margin(string side) => Math.Max(0, OdfUnits.Points((string?)layout.Attribute(OdfNs.Fo + "margin-" + side)) ?? OdfUnits.Points((string?)layout.Attribute(OdfNs.Fo + "margin")) ?? 0);
        var (left, top, right, bottom) = (Margin("left"), Margin("top"), Margin("right"), Margin("bottom"));
        if (left + top + right + bottom < 0.5 || left + right >= width || top + bottom >= height)
            return null;
        return new XElement(P + "sp", new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", "Background")), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr", new XAttribute("userDrawn", 1))),
            new XElement(P + "spPr", new OdfPlace(left, top, width - left - right, height - top - bottom).Transform(), Preset("rect"), fill, new XElement(A + "ln", new XElement(A + "noFill"))));
    }

    /// <summary>The color a page's background is on the whole, for the automatic color of its letters; null for a light one or none.</summary>
    string? Ground(XElement page, bool master, string family, string? otherwise)
    {
        if (!document.ByOffice && !document.Ours)
        {
            // As behind the letters of a shape (measured with LibreOffice).
            var look = styles.Look("drawing-page", (string?)page.Attribute(OdfNs.Draw + "style-name"), "drawing-page", master);
            if (look[OdfNs.Draw + "fill"] is { } kind && kind != "none")
                return OwnGround(look) ?? otherwise;
            if (master && styles.Find("presentation", family + "-background", true) is { } style && LookOf(style, "graphic") is var background && background[OdfNs.Draw + "fill"] != "none")
                return OwnGround(background) ?? otherwise;
            return !master && look[OdfNs.Presentation + "background-visible"] == "false" ? "FFFFFF" : otherwise;
        }
        var fill = Background(page, master, family, new OdfPaint(document, _ => "rId1"));
        if (fill == null || fill.Name.LocalName == "noFill")
            return otherwise;
        return Mean(fill) ?? otherwise;
    }

    /// <summary>The mean of the colors a filling has.</summary>
    static string? Mean(XElement? fill)
    {
        var colors = fill?.Name.LocalName is "solidFill" or "gradFill" ? fill.Descendants(A + "srgbClr").Select(c => (string)c.Attribute("val")!).ToList() : [];
        return colors.Count == 0 ? null : string.Concat(Enumerable.Range(0, 3).Select(i => ((int)colors.Average(c => int.Parse(c.AsSpan(2 * i, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture))).ToString("X2", CultureInfo.InvariantCulture)));
    }

    void AddSlide(XElement page, int number)
    {
        var (master, layout) = LayoutOf(page);
        var part = $"/ppt/slides/slide{(slides.Count + 1).ToString(CultureInfo.InvariantCulture)}.xml";
        var look = styles.Look("drawing-page", (string?)page.Attribute(OdfNs.Draw + "style-name"), "drawing-page");
        slides.Add(new Slide(page, part, master, layout, new Sheet
        {
            Part = part, Page = page, Look = look, Number = number, Family = master.Name, Ground = Ground(page, false, "", layout.Ground),
            Holds = Places(layout.Holders), Field = field => Said(field, page, number),
        }));
    }

    /// <summary>What a field of a page says that is kept with the page: its header, footer, date and name.</summary>
    IEnumerable<XNode>? Said(XElement field, XElement page, int number)
    {
        var name = field.Name.LocalName;
        if (field.Name.Namespace == OdfNs.Presentation)
        {
            var use = name switch { "footer" => "use-footer-name", "header" => "use-header-name", "date-time" => "use-date-time-name", _ => null };
            if (use == null)
                return null;
            var declared = (string?)page.Attribute(OdfNs.Presentation + use) is { } key ? declarations.GetValueOrDefault((name + "-decl", key)) : null;
            if (declared != null && name == "date-time" && (string?)declared.Attribute(OdfNs.Presentation + "source") == "current-date")
                return [new XElement(OdfNs.Text + "date", declared.Attribute(OdfNs.Style + "data-style-name"), DateTime.Today.ToString("d", CultureInfo.InvariantCulture))];
            return [new XText(declared?.Value ?? "")];
        }
        return name switch
        {
            "page-name" or "sheet-name" => [new XText((string?)page.Attribute(OdfNs.Draw + "name") ?? "page" + number.ToString(CultureInfo.InvariantCulture))],
            "page-count" => [new XText(document.Body.Elements(OdfNs.Draw + "page").Count().ToString(CultureInfo.InvariantCulture))],
            _ => null,
        };
    }

    static XElement Tree(IEnumerable<XElement> shapes)
    {
        var tree = new XElement(P + "spTree",
            new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
            new XElement(P + "grpSpPr", new XElement(A + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0)),
                new XElement(A + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "chExt", new XAttribute("cx", 0), new XAttribute("cy", 0)))), shapes);
        Join(tree);
        SetAside(tree);
        OdfPlace.Hold(tree);
        return tree;
    }

    static XElement Root(string name, params object?[] content) =>
        new(P + name, new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "mc", MarkupCompatibility.Mc.NamespaceName), new XAttribute(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName), new XAttribute(MarkupCompatibility.Mc + "Ignorable", "fs"), content);

    static XElement Painted(XElement fill) => new(P + "bg", new XElement(P + "bgPr", fill, new XElement(A + "effectLst")));

    OdfPaint Paint(Sheet sheet) => new(document, bytes => parts.Picture(sheet.Part, OdfPictures.Shown(bytes))) { OfSlides = !silent && !apart };

    void Fill(Slide slide)
    {
        var (page, part, master, layout, sheet) = slide;
        parts.Relate(part, "slideLayout", layout.Part);
        var shapes = Shapes(page.Elements(), sheet, null).ToList();
        shapes.AddRange(Repeated(slide));
        var background = Background(page, false, "", Paint(sheet));
        if (background?.Name.LocalName == "noFill" || background != null && layout.Page != null && Equals(background, layout.Page))
            background = null;
        var hidden = sheet.Look[OdfNs.Presentation + "background-objects-visible"] == "false";
        if (background != null && Framed(sheet, page, false, background) is var framed && (framed != null || master.Framed))
        {
            // What the master shows lies over the page's own filling: where a shape stands for the one or the other, the page draws it itself.
            if (!hidden)
                shapes.InsertRange(0, Shapes(master.Page.Elements().Where(e => e.Name.Namespace == OdfNs.Draw && e.Attribute(OdfNs.Presentation + "class") == null),
                    new Sheet { Part = part, Within = sheet, Master = true, Page = page, Look = sheet.Look, Ground = sheet.Ground, Number = sheet.Number, Family = master.Name, Field = sheet.Field }, null));
            hidden = true;
            if (framed != null)
            {
                shapes.Insert(0, framed);
                background = new XElement(A + "solidFill", OdfPaint.Color("FFFFFF"));
            }
        }
        var root = Root("sld",
            hidden ? new XAttribute("showMasterSp", 0) : null,
            sheet.Look[OdfNs.Presentation + "visibility"] == "hidden" ? new XAttribute("show", 0) : null,
            new XElement(P + "cSld", (string?)page.Attribute(OdfNs.Draw + "name") is { Length: > 0 } name ? new XAttribute("name", name) : null, background != null ? Painted(background) : null, Tree(shapes)),
            new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")),
            Transition(sheet), Timing(sheet));
        parts.Add(part, Kind + "slide+xml", sheet.Markup = OdfMarks.Hand(page, root));
        AddNotes(slide);
        AddComments(slide);

        // A file of Office says the background at every slide: one like the layout's is no slide's own.
        bool Equals(XElement own, XElement below) =>
            Background(below, true, "", Paint(new Sheet { Part = part, Page = below, Look = OdfLook.Empty })) is { } its && XNode.DeepEquals(its, own);
    }

    /// <summary>The footer, date and number a master page shows on its pages, where a page wants them: placeholders of the slide.</summary>
    IEnumerable<XElement> Repeated(Slide slide)
    {
        var (page, _, master, layout, sheet) = slide;
        if (layout.Page != null)
            yield break;
        foreach (var shape in master.Page.Elements())
        {
            var (type, shown, index) = (string?)shape.Attribute(OdfNs.Presentation + "class") switch
            {
                "date-time" => ("dt", "display-date-time", 10),
                "footer" => ("ftr", "display-footer", 11),
                "page-number" => ("sldNum", "display-page-number", 12),
                _ => ("", "", 0),
            };
            if (type.Length == 0 || sheet.Look[OdfNs.Presentation + shown] is var wanted && (wanted == "false" || wanted == null && type == "sldNum"))
                continue;
            var holder = master.Holders.FirstOrDefault(h => h.Type == type);
            var body = Body(shape, new Sheet { Part = sheet.Part, Master = true, Page = page, Look = sheet.Look, Ground = sheet.Ground, Number = sheet.Number, Family = master.Name, Field = sheet.Field }, holder?.Levels, "none");
            // Without any text there is nothing to show.
            if (body.Descendants(A + "t").All(t => t.Value.Length == 0))
                continue;
            yield return new XElement(P + "sp",
                new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", type switch { "dt" => "Date Placeholder", "ftr" => "Footer Placeholder", _ => "Slide Number Placeholder" })),
                    new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", 1))), new XElement(P + "nvPr", new XElement(P + "ph", new XAttribute("type", type), new XAttribute("sz", "quarter"), new XAttribute("idx", index)))),
                new XElement(P + "spPr"), body);
        }
    }
}

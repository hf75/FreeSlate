using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>
/// The pages of the text: OpenDocument's page styles, which follow one another by name, as Word's sections with their headers for the
/// first, the odd and the even pages.
/// </summary>
sealed partial class OdfWords
{
    /// <summary>What a page style says of its pages: its layout, and over it the drawing style in which newer files say how far the background reaches.</summary>
    OdfLook PageLook(XElement? master)
    {
        var look = (string?)master?.Attribute(Style("page-layout-name")) is { } name && styles.PageLayouts.TryGetValue(name, out var layout) ? OdfLook.Empty.With(layout.Element(Style("page-layout-properties"))) : OdfLook.Empty;
        return styles.Find("drawing-page", (string?)master?.Attribute(OdfNs.Draw + "style-name"), true) is { } drawn ? look.With(drawn.Element.Element(Style("drawing-page-properties"))) : look;
    }

    OdfLook AreaLook(XElement master, string kind) => (string?)master.Attribute(Style("page-layout-name")) is { } name && styles.PageLayouts.TryGetValue(name, out var layout)
        ? OdfLook.Empty.With(layout.Element(Style(kind + "-style"))?.Element(Style("header-footer-properties"))) : OdfLook.Empty;

    /// <summary>The measures of a page style's pages in points.</summary>
    /// <param name="Top">Where the text begins, below the least the header takes.</param>
    /// <param name="Above">Where the header begins.</param>
    /// <param name="Below">How far over the page's end the footer ends.</param>
    readonly record struct Page(double Width, double Height, double Left, double Right, double Top, double Bottom, double Above, double Below, bool FixedTop, bool FixedBottom);

    readonly Dictionary<XElement, Page> pages = [];

    /// <summary>The largest page Word has, 22 inches; other programs have larger ones (measured with LibreOffice up to 7 m), which have their size beside it.</summary>
    const double WordsLargestPage = 1584;

    /// <summary>The largest page read, 10 m, so that a file cannot ask for any size at all.</summary>
    const double LargestPage = 28800;

    static XElement? Area(XElement master, string kind) => master.Element(Style(kind)) is { } area && (string?)area.Attribute(Style("display")) != "false" ? area
        : master.Element(OdfNs.Loext + kind) is { } other && (string?)other.Attribute(Style("display")) != "false" ? other : null;

    Page PageOf(XElement? master)
    {
        if (master == null)
            return new Page(595.3, 841.9, 56.7, 56.7, 56.7, 56.7, 35.4, 35.4, false, false);
        if (pages.TryGetValue(master, out var known))
            return known;
        var look = PageLook(master);
        double Edge(string side) => (OdfUnits.Points(look[Fo("margin-" + side)]) ?? 56.7) + (EdgeOf(look, side)?.Width ?? 0) + Padding(look, side);
        var (width, height) = (OdfUnits.Points(look[Fo("page-width")]) ?? 595.3, OdfUnits.Points(look[Fo("page-height")]) ?? 841.9);
        var (above, below) = (Edge("top"), Edge("bottom"));
        var (top, bottom, fixedTop, fixedBottom) = (above, below, false, false);
        // What a header takes at least counts its distance to the text.
        foreach (var kind in new[] { "header", "footer" })
        {
            if (Area(master, kind) == null)
                continue;
            var area = AreaLook(master, kind);
            var least = OdfUnits.Points(area[Fo("min-height")]);
            var fix = least == null && OdfUnits.Points(area[OdfNs.Svg + "height"]) is > 0;
            var room = least ?? OdfUnits.Points(area[OdfNs.Svg + "height"]) ?? 0;
            if (kind == "header")
                (top, fixedTop) = (top + room, fix);
            else
                (bottom, fixedBottom) = (bottom + room, fix);
        }
        return pages[master] = new Page(Math.Clamp(width, 8, LargestPage), Math.Clamp(height, 8, LargestPage), Edge("left"), Edge("right"), top, bottom, above, below, fixedTop, fixedBottom);
    }

    /// <summary>A section of the text: which page style it begins with, how, and in which columns its text runs.</summary>
    sealed class Section
    {
        public XElement? Master { get; set; }
        public string Type { get; init; } = "nextPage";
        public int? Number { get; set; }

        /// <summary>The columns of a part of the text; null for those of the page.</summary>
        public XElement? Columns { get; init; }

        /// <summary>The width its columns share, in points; null for the page's.</summary>
        public (double Left, double Right) Room { get; init; }

        /// <summary>Whether its columns follow each other from the right to the left; null where it is as the page has it.</summary>
        public bool? Backwards { get; init; }

        /// <summary>The part of the text it was made for (text:section).</summary>
        public XElement? Source { get; init; }

        /// <summary>Whether it begins at a page break alone: with the page style that follows the one of the page before, whichever that has come to be.</summary>
        public bool GoesOn { get; init; }

        /// <summary>For the pages behind a section's first ones, which are of another page style: whether they begin at an even page, counted from the section's first.</summary>
        public bool? Even { get; init; }

        public XElement Properties { get; } = new(W + "sectPr");
    }

    static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    readonly List<Section> sections = [];
    bool evenHeaders, mirrored;

    XElement? Next(XElement? master) => styles.MasterPage((string?)((document.Ours ? master?.Attribute(OdtWriter.Followed) : null) ?? master?.Attribute(Style("next-style-name")))) ?? master;

    static bool Alike(Page a, Page b) => Math.Abs(a.Width - b.Width) < 0.6 && Math.Abs(a.Height - b.Height) < 0.6 && Math.Abs(a.Left - b.Left) < 0.6 && Math.Abs(a.Right - b.Right) < 0.6;

    static bool Mirrors(Page a, Page b) => Math.Abs(a.Left - a.Right) > 0.6 && Math.Abs(a.Width - b.Width) < 0.6 && Math.Abs(a.Height - b.Height) < 0.6 && Math.Abs(a.Left - b.Right) < 0.6 && Math.Abs(a.Right - b.Left) < 0.6;

    /// <summary>
    /// Whether the pages after a section's first are of another size, have other margins or keep other lines for their text, so that they
    /// need a section of their own.
    /// </summary>
    bool Differs(XElement? master)
    {
        var next = Next(master);
        return next != master && PageOf(master) is var a && PageOf(next) is var b && (!Alike(a, b) && !(Next(next) == master && Mirrors(a, b)) || !byOffice && !document.Ours && Register(master) != Register(next));
    }

    /// <summary>The paragraph style that says how far apart the lines are that a page keeps for its text (style:register-truth-ref-style-name).</summary>
    string? Register(XElement? master) => (string?)master?.Attribute(Style("page-layout-name")) is { } name && styles.PageLayouts.TryGetValue(name, out var layout)
        ? (string?)layout.Element(Style("page-layout-properties"))?.Attribute(Style("register-truth-ref-style-name")) : null;

    /// <summary>
    /// The master page a text begins with that names none: the one called "Standard". Where there is none it has plain pages in
    /// LibreOffice, without a header (measured with own files); the texts of Word begin with their first.
    /// </summary>
    XElement? FirstPage => styles.MasterPage("Standard") ?? (byOffice || document.Ours ? styles.MasterPages.FirstOrDefault() : null);

    /// <summary>The body with its sections, each one's properties in its last paragraph and the last one's at the end.</summary>
    List<XElement> Flow(XElement body)
    {
        var usual = FirstPage;
        sections.Add(new Section { Master = usual });
        var page = PageOf(usual);
        var story = new Story(this, new Place { Part = Main, Width = page.Width - page.Left - page.Right, Flows = true });
        story.Walk(body);
        story.Finish();
        story.Result.Add(sections[^1].Properties);
        if (endnotes.Count == 0 || !EndnotesApart)
            FinishSections();
        else
        {
            // The section their pages are of is none of the text: the last one of the text names it.
            var (last, apart) = (sections[^1], new Section { Master = EndnotePage });
            sections.Add(apart);
            FinishSections();
            sections.Remove(apart);
            last.Properties.Add(new XElement(Wml.Own + "endnotes", apart.Properties));
        }
        return story.Result;
    }

    /// <summary>Whether endnotes stand on pages of their own behind the text, as LibreOffice sets them where the settings do not say that they follow it (measured).</summary>
    bool EndnotesApart => !byOffice && !document.Ours && document.Setting("ContinuousEndnotes") != "true";

    /// <summary>The page style of the endnotes' own pages: the one their configuration names, else the one called "Endnote"; null for plain pages (measured with LibreOffice).</summary>
    XElement? EndnotePage => styles.MasterPage((string?)Notes("endnote")?.Attribute(Text("master-page-name"))) ?? styles.MasterPage("Endnote");

    /// <summary>Ends the section the text stands in and begins another one.</summary>
    /// <param name="any">Whether anything stands in the section yet: else it is itself another one.</param>
    void Begin(Section section, List<XElement> text, bool any)
    {
        var last = sections[^1];
        // Columns that end level do so before a new page too, where Word fills them one after the other: another section stands between them and the page (measured with LibreOffice).
        any |= !byOffice && !document.Ours && last.Type == "continuous" && section.Type != "continuous" && sections.Count > 1 && Level(sections[^2]);
        if (!any)
        {
            sections[^1] = new Section { Master = section.Master, Type = sections.Count > 1 && last.Type != "continuous" ? last.Type : section.Type, Number = section.Number ?? last.Number, Columns = section.Columns, Room = section.Room, Backwards = section.Backwards, Source = section.Source };
            return;
        }
        // Word leaves out an empty paragraph with the end of a section where the next one goes on on the page: another one behind it is.
        if (text.LastOrDefault() is not { } holder || holder.Name != W + "p" || holder.Element(W + "pPr")?.Element(W + "sectPr") != null
            || section.Type == "continuous" && holder.Element(W + "pPr")?.Element(W + "numPr") == null && holder.Elements().All(e => e.Name == W + "pPr" || e.Name.LocalName is "bookmarkStart" or "bookmarkEnd"))
            text.Add(holder = Tiny());
        var properties = holder.Element(W + "pPr");
        if (properties == null)
            holder.AddFirst(properties = new XElement(W + "pPr"));
        if (properties.Element(W + "pPrChange") is { } change)
            change.AddBeforeSelf(last.Properties);
        else
            properties.Add(last.Properties);
        sections.Add(section);
    }

    /// <summary>Whether a section is a part of the text whose columns end level.</summary>
    static bool Level(Section section) => OdfUnits.Whole((string?)section.Columns?.Attribute(Fo("column-count"))) > 1
        && (string?)section.Columns!.Parent?.Attribute(Text("dont-balance-text-columns")) != "true";

    /// <summary>A paragraph nobody sees: where Word needs one and the text has none. One that is to have no height at all has the least there is in Word.</summary>
    static XElement Tiny(double height = 1) => new(W + "p", new XAttribute(OdfMarks.Number, 0), new XElement(W + "pPr", new XElement(W + "widowControl", Val("0")), new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
        new XAttribute(W + "line", Twips(Math.Max(0.05, height))), new XAttribute(W + "lineRule", "exact"), height < 0.05 ? new XAttribute(Wml.Own + "line", 0) : null), new XElement(W + "rPr", Said("sz", "2"), Said("szCs", "2"))));

    void FinishSections()
    {
        // Pages behind the first of another size or with other margins at the sides: Word needs a section for them, which only the text can
        // begin; our layout has them from the section before (see SectionProperties.Then).
        var foreign = !byOffice && !document.Ours;
        List<Section> all = [.. sections];
        var behind = new List<(Section Before, Section Then)>();
        foreach (var section in foreign ? sections : [])
        {
            var (before, master) = (section, section.Master);
            for (var step = 1; step <= 12 && Differs(master); step++)
            {
                master = Next(master);
                var then = new Section { Master = master, Columns = section.Columns, Room = section.Room, Backwards = section.Backwards, Source = section.Source, Even = ((section.Number ?? 1) + step) % 2 == 0 };
                all.Add(then);
                behind.Add((before, then));
                before = then;
            }
        }
        // Which page styles the first, the odd and the even pages of each section are of.
        var plans = all.Select(s =>
        {
            var first = s.Master;
            var second = Next(first);
            // Pages of another size begin a section of their own where the text says so; until then all are like the first.
            if (Differs(first))
                second = first;
            var third = Next(second);
            if (Differs(second))
                third = second;
            return (s.Even ?? s.Number % 2 == 0) && third != second ? (First: first, Even: third, Odd: second) : (First: first, Even: second, Odd: third);
        }).ToList();
        evenHeaders = plans.Any(p => p.Even != p.Odd || p.Even != null && (Area(p.Even, "header-left") ?? Area(p.Even, "footer-left")) != null);
        bool Turns((XElement? First, XElement? Even, XElement? Odd) p) => PageUsage(foreign ? p.Even : p.First) == "mirrored" || p.Even != p.Odd && Mirrors(PageOf(p.Even), PageOf(p.Odd));
        mirrored = plans.Any(Turns);
        var said = new HashSet<string>(StringComparer.Ordinal);
        for (var i = 0; i < all.Count; i++)
        {
            var (section, plan) = (all[i], plans[i]);
            var properties = section.Properties;
            var (first, even, odd) = plan;
            var page = PageOf(first);
            var (firstPage, oddPage, evenPage) = (page, PageOf(odd), PageOf(even));
            OdfMarks.Hand(section.Source, properties);
            if (section.GoesOn)
                properties.SetAttributeValue(Docx.Wml.Own + "goesOn", 1);
            if (foreign && even == odd && PageUsage(even) is "left" or "right")
                properties.SetAttributeValue(Docx.Wml.Own + "side", PageUsage(even));
            properties.SetAttributeValue(OdfMarks.Masters, string.Join('|', new[] { first, even, odd }.Select(m => (string?)m?.Attribute(Style("name")))));
            // The pages after the first may begin their text higher or lower: what they have less is the page's margin, and the rest is taken by the header.
            var top = Math.Min(page.Top, Math.Min(oddPage.Top, evenPage.Top));
            var bottom = Math.Min(page.Bottom, Math.Min(oddPage.Bottom, evenPage.Bottom));
            var above = Math.Min(page.Above, Math.Min(oddPage.Above, evenPage.Above));
            var below = Math.Min(page.Below, Math.Min(oddPage.Below, evenPage.Below));
            // An area that holds nothing, or only what is painted on the page, leaves the text where it is.
            XElement?[] masters = [first, even, odd];
            bool Bare(string kind) => masters.Any(m => m == null || Area(m, kind) == null) && masters.Any(m => m != null && (Area(m, kind) != null || kind == "header" && PageShape(m) != null));
            if (Bare("header"))
                above = Math.Max(0, Math.Min(above, top - 1.1));
            if (Bare("footer"))
                below = Math.Max(0, Math.Min(below, bottom - 1.1));
            var own = first != null && (Area(first, "header-first") ?? Area(first, "footer-first")) != null;
            var title = own || first != odd || first != even && evenHeaders;
            foreach (var kind in new[] { "header", "footer" })
            {
                void Refer(string type, XElement? master, string area)
                {
                    var on = PageOf(master);
                    var shift = kind == "header" ? (Above: on.Above - above, Room: on.Top - top) : (Above: on.Below - below, Room: on.Bottom - bottom);
                    var source = master == null ? null : Area(master, area) ?? Area(master, kind);
                    var part = AreaPart(kind, master, source, shift.Above, shift.Room);
                    if (part == null && (i >= sections.Count || !said.Contains(kind + type)))
                        return;
                    if (i < sections.Count)
                        said.Add(kind + type);
                    properties.Add(new XElement(W + (kind + "Reference"), new XAttribute(W + "type", type), new XAttribute(R + "id", parts.Relate(Main, kind, part ?? Nothing(kind)))));
                }
                if (title)
                    Refer("first", first, kind + "-first");
                if (evenHeaders)
                    Refer("even", even, kind + "-left");
                Refer("default", odd, kind);
            }
            properties.Add(NoteCounting("footnote"), NoteCounting("endnote"));
            // A text whose first page is a left one begins with the number two (measured with LibreOffice).
            if (section.Type != "nextPage" || i > 0 || foreign && PageUsage(first) == "left")
                properties.Add(Said("type", section.Type == "nextPage" ? PageUsage(first) switch { "left" => "evenPage", "right" => "oddPage", _ => "nextPage" } : section.Type));
            var look = PageLook(first);
            properties.Add(new XElement(W + "pgSz", new XAttribute(W + "w", Twips(Math.Min(page.Width, WordsLargestPage))), new XAttribute(W + "h", Twips(Math.Min(page.Height, WordsLargestPage))),
                page.Width > page.Height ? new XAttribute(W + "orient", "landscape") : null,
                page.Width > WordsLargestPage ? new XAttribute(Wml.Own + "w", OdfUnits.Text(page.Width)) : null, page.Height > WordsLargestPage ? new XAttribute(Wml.Own + "h", OdfUnits.Text(page.Height)) : null));
            // With mirrored margins left is the inner one, which a page style made for left pages has at its right.
            var turns = foreign && mirrored && !Turns(plan) ? new XAttribute(Docx.Wml.Own + "mirrors", 0) : null;
            var (left, right) = mirrored && turns == null && (PageUsage(first) == "left" || even != odd && first == even && Mirrors(evenPage, oddPage)) ? (page.Right, page.Left) : (page.Left, page.Right);
            properties.Add(new XElement(W + "pgMar", turns, new XAttribute(W + "top", Twips(page.FixedTop ? -top : top)), new XAttribute(W + "right", Twips(right + section.Room.Right)), new XAttribute(W + "bottom", Twips(page.FixedBottom ? -bottom : bottom)),
                new XAttribute(W + "left", Twips(left + section.Room.Left)), new XAttribute(W + "header", Twips(above)), new XAttribute(W + "footer", Twips(below + Lift(odd, "footer", oddPage))), new XAttribute(W + "gutter", Twips(OdfUnits.Points(look[OdfNs.Loext + "margin-gutter"]) ?? 0))));
            // Lines around the first page alone, or around all but the first.
            var (around, later) = (PageBorders(look), first != odd && title ? PageBorders(PageLook(odd)) : null);
            if (first != odd && title && around == null != (later == null))
                (around ?? later)!.SetAttributeValue(W + "display", around != null ? "firstPage" : "notFirstPage");
            if ((around ?? later) is { } borders)
                properties.Add(borders);
            if (styles.Setting(Text("linenumbering-configuration")) is { } lines && (string?)lines.Attribute(Text("number-lines")) != "false")
            {
                properties.Add(new XElement(W + "lnNumType", new XAttribute(W + "countBy", Math.Max(1, OdfUnits.Whole((string?)lines.Attribute(Text("increment"))) ?? 1)),
                    OdfUnits.Points((string?)lines.Attribute(Text("offset"))) is > 0 and var offset ? new XAttribute(W + "distance", Twips(offset)) : null,
                    new XAttribute(W + "restart", (string?)lines.Attribute(Text("restart-on-page")) == "true" ? "newPage" : "continuous"),
                    // What Word has no word for (see Paginator.NumberLines).
                    // LibreOffice says inside and outside where the standard has inner and outer, and knows only its own words.
                    (string?)lines.Attribute(Text("number-position")) is ("right" or "inner" or "inside" or "outer" or "outside") and var side ? new XAttribute(Docx.Wml.Own + "place", side) : null,
                    Format("format", (string?)lines.Attribute(Style("num-format")) ?? "1", (string?)lines.Attribute(Style("num-letter-sync")), NumberName((string?)lines.Attribute(W + "numFmt")))[^1] is XAttribute { Value: not ("decimal" or "none") } written ? new XAttribute(Docx.Wml.Own + "format", written.Value) : null,
                    (string?)lines.Attribute(Text("count-empty-lines")) == "false" ? new XAttribute(Docx.Wml.Own + "empty", 0) : null,
                    lines.Element(Text("linenumbering-separator")) is { Value.Length: > 0 } between && OdfUnits.Whole((string?)between.Attribute(Text("increment"))) is > 0 and var betweenBy
                        ? (object[])[new XAttribute(Docx.Wml.Own + "between", between.Value), new XAttribute(Docx.Wml.Own + "betweenBy", betweenBy)] : null));
            }
            var named = NumberName(look[W + "numFmt"]);
            var format = named ?? FormatOf(look[Style("num-format")] ?? "1").Format;
            if (section.Number != null || format is not ("decimal" or "none"))
                properties.Add(new XElement(W + "pgNumType", format is not ("decimal" or "none") ? Format("fmt", look[Style("num-format")], look[Style("num-letter-sync")], named) : null, section.Number is { } number ? new XAttribute(W + "start", number) : null));
            var columns = Columns(section.Columns ?? look.Child(Style("columns")), page.Width - page.Left - page.Right - section.Room.Left - section.Room.Right);
            // Those of a part of the text all begin where its first line stands, those of a page at its top.
            if (!byOffice && !document.Ours && section.Columns != null)
                columns.SetAttributeValue(Docx.Wml.Own + "level", 1);
            properties.Add(columns);
            if (title)
                properties.Add(new XElement(W + "titlePg"));
            if (document.Ours && look[W + "vAlign"] is ("center" or "bottom" or "both") and var stands)
                properties.Add(Said("vAlign", stands));
            var mode = look[Style("writing-mode")];
            if (mode is "tb-rl" or "tb")
                properties.Add(Said("textDirection", "tbRl"));
            else if (mode == "tb-lr")
                properties.Add(Said("textDirection", "tbLrV"));
            if (section.Backwards ?? mode is "rl-tb" or "rl")
                properties.Add(new XElement(W + "bidi"));
            properties.Add(Grid(look));
            // Each column has the notes of its own lines at its foot; those of a part of the text whose columns end level stand below them all where
            // the document says so, which files of one piece need not (measured with LibreOffice).
            if (!byOffice && !document.Ours && OdfUnits.Whole((string?)(section.Columns ?? look.Child(Style("columns")))?.Attribute(Fo("column-count"))) > 1)
            {
                if (section.Columns != null && columns.Attribute(Docx.Wml.Own + "unbalanced") == null
                    && (document.Setting("FootnoteInColumnToPageEnd") ?? (document.Package is { Flat: true } ? "true" : null)) == "true")
                    properties.Add(new XElement(W15 + "footnoteColumns", Val("1")));
                else
                    properties.SetAttributeValue(Docx.Wml.Own + "columnNotes", 1);
            }
            if (!byOffice && !document.Ours && look[Style("register-truth-ref-style-name")] is { } reference && paragraphs.TryGetValue(reference, out var truth))
                properties.SetAttributeValue(Docx.Wml.Own + "register", truth.Id);
            // What letters of automatic color go by, wherever the page's color itself is drawn from.
            if (!byOffice && Filled(look) && (look[OdfNs.Draw + "fill"] is { } fill ? fill == "solid" ? look[OdfNs.Draw + "fill-color"] : null : look[Fo("background-color")]) is { } ground && OdfUnits.Color(ground) is { } shade
                && (look[OdfNs.Draw + "fill"] == null || OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) is not < 0.5))
                properties.SetAttributeValue(Docx.Wml.Own + "ground", shade);
        }
        foreach (var (before, then) in behind)
            before.Properties.Add(new XElement(Docx.Wml.Own + "then", then.Properties));
    }

    string? PageUsage(XElement? master) => (string?)master?.Attribute(Style("page-layout-name")) is { } name && styles.PageLayouts.TryGetValue(name, out var layout) ? (string?)layout.Attribute(Style("page-usage")) : null;

    /// <summary>
    /// The lines and characters Asian text is set on; Word's plain one where there are none. Beside it stands what other programs make of their own
    /// (see <see cref="Docx.Layout.TextGrid"/>): the room for ruby, and the lines of a page unless it takes as many as it has room for.
    /// </summary>
    XElement Grid(OdfLook look)
    {
        var foreign = document.Ours ? look[W + "grid"] == "open" : !byOffice;
        var ruby = OdfUnits.Points(look[Style("layout-grid-ruby-height")]) ?? (foreign ? 10 : 0);
        var height = (OdfUnits.Points(look[Style("layout-grid-base-height")]) ?? (foreign ? 20 : 0)) + ruby;
        var grid = Made();
        if (foreign && height > 0 && grid.Attribute(W + "type") != null)
        {
            grid.SetAttributeValue(Docx.Wml.Own + "ruby", Twips(ruby));
            if (look[Style("layout-grid-ruby-below")] == "true")
                grid.SetAttributeValue(Docx.Wml.Own + "below", 1);
            if (document.Setting("MsWordCompGridMetrics") != "true")
                grid.SetAttributeValue(Docx.Wml.Own + "rows", OdfUnits.Whole(look[Style("layout-grid-lines")]) is > 0 and var rows ? rows : 20);
        }
        return grid;

        XElement Made() => look[Style("layout-grid-mode")] switch
        {
            "line" when height > 0 => new XElement(W + "docGrid", new XAttribute(W + "type", "lines"), new XAttribute(W + "linePitch", Twips(height))),
            "both" when height > 0 => new XElement(W + "docGrid", new XAttribute(W + "type", look[Style("layout-grid-snap-to")] == "true" ? "snapToChars" : "linesAndChars"), new XAttribute(W + "linePitch", Twips(height)),
                OdfUnits.Points(look[Style("layout-grid-base-width")]) is > 0 and var cell && OdfUnits.Points(look[Style("layout-grid-base-height")]) is > 0 and var letter ? new XAttribute(W + "charSpace", Whole((cell - letter) * 4096)) : null),
            _ => new XElement(W + "docGrid", new XAttribute(W + "linePitch", 360)),
        };
    }

    /// <param name="width">What the columns share.</param>
    XElement Columns(XElement? said, double width)
    {
        var count = Math.Clamp(OdfUnits.Whole((string?)said?.Attribute(Fo("column-count"))) ?? 1, 1, 45);
        var gap = OdfUnits.Points((string?)said?.Attribute(Fo("column-gap")));
        var each = said?.Elements(Style("column")).ToList() ?? [];
        var result = new XElement(W + "cols", count > 1 ? new XAttribute(W + "num", count) : null, new XAttribute(W + "space", Twips(gap ?? 0)));
        // Word writes the line between columns without saying what it is like.
        if (count > 1 && (string?)said!.Parent?.Attribute(Text("dont-balance-text-columns")) == "true")
            result.SetAttributeValue(Docx.Wml.Own + "unbalanced", 1);
        if (count > 1 && said!.Element(Style("column-sep")) is { } line && (OdfUnits.Points((string?)line.Attribute(Style("width"))) ?? 1) > 0 && (string?)line.Attribute(Style("style")) != "none")
            result.SetAttributeValue(W + "sep", 1);
        // The gap is meant for columns that say nothing of themselves; LibreOffice goes by it wherever there is one.
        var foreign = !byOffice && !document.Ours;
        if (count == 1 || each.Count < count || foreign && gap != null || gap > 0 && each.All(c => (OdfUnits.Points((string?)c.Attribute(Fo("start-indent"))) ?? 0) == 0 && (OdfUnits.Points((string?)c.Attribute(Fo("end-indent"))) ?? 0) == 0))
            return result;
        static double Of(XElement column, string name) => OdfUnits.Points((string?)column.Attribute(Fo(name))) ?? 0;
        var shares = each.Take(count).Select(c => OdfUnits.Number(((string?)c.Attribute(Style("rel-width")))?.TrimEnd('*')) is > 0 and var share ? share : 1).ToList();
        var sum = shares.Sum();
        var texts = new List<(double Width, double After)>();
        // LibreOffice reckons in whole twips: a column's share is cut to them, its indents are rounded, and the last one has what is left.
        static double Whole(double points) => Math.Round(points * 20) / 20;
        var left = Whole(width);
        for (var i = 0; i < count; i++)
        {
            var share = !foreign ? width * shares[i] / sum : i + 1 < count ? Math.Floor(Whole(width) * 20 * shares[i] / sum + 1e-6) / 20 : left;
            left -= share;
            var (start, end) = (Of(each[i], "start-indent"), Of(each[i], "end-indent"));
            texts.Add(foreign ? (Math.Max(1, share - Whole(start) - Whole(end)), i + 1 < count ? Whole(end) + Whole(Of(each[i + 1], "start-indent")) : 0)
                : (Math.Max(1, share - start - end), i + 1 < count ? end + Of(each[i + 1], "start-indent") : 0));
        }
        var near = foreign ? 0.01 : 0.8;
        if (texts.All(t => Math.Abs(t.Width - texts[0].Width) < near) && texts.Take(count - 1).All(t => Math.Abs(t.After - texts[0].After) < near))
            result.SetAttributeValue(W + "space", Twips(texts[0].After));
        else
        {
            result.SetAttributeValue(W + "equalWidth", 0);
            result.Add(texts.Select((t, i) => new XElement(W + "col", new XAttribute(W + "w", Twips(t.Width)), i + 1 < count ? new XAttribute(W + "space", Twips(t.After)) : null)));
        }
        return result;
    }

    /// <summary>How wide the first of the columns is that share a width; the width itself where there are none.</summary>
    double ColumnOf(XElement? said, double width)
    {
        var columns = Columns(said, width);
        return (int?)columns.Attribute(W + "num") is not (> 1 and var count) ? width
            : columns.Element(W + "col") is { } column ? (double)column.Attribute(W + "w")! / 20 : (width - (double)columns.Attribute(W + "space")! / 20 * (count - 1)) / count;
    }

    static XElement? PageBorders(OdfLook look)
    {
        var sides = new[] { "top", "left", "bottom", "right" }.Select(s => (Side: s, Edge: EdgeOf(look, s))).ToList();
        if (sides.All(s => s.Edge == null))
            return null;
        // Word's border stands off the text or off the page's edge, by 31 points at most.
        var far = sides.Any(s => s.Edge != null && Padding(look, s.Side) > 31);
        var shadow = look[Style("shadow")] is not (null or "none");
        return new XElement(W + "pgBorders", new XAttribute(W + "offsetFrom", far ? "page" : "text"),
            sides.Select(s => s.Edge?.Word(s.Side, far ? OdfUnits.Points(look[Fo("margin-" + s.Side)]) : Padding(look, s.Side), shadow)));
    }

    // Headers and footers.

    readonly Dictionary<(XElement?, XElement?, string, double, double), string?> areas = [];
    int headers, footers;

    string NewArea(string kind) => $"/word/{kind}{(kind == "header" ? ++headers : ++footers).ToString(CultureInfo.InvariantCulture)}.xml";

    void AddArea(string part, string kind, List<XElement> content, params XAttribute[] says) => parts.Add(part, Kind + kind + "+xml", Root(kind == "header" ? "hdr" : "ftr", says, content));

    readonly Dictionary<string, string> nothing = [];

    /// <summary>A header without anything, for pages that have none after some that do.</summary>
    string Nothing(string kind)
    {
        if (!nothing.TryGetValue(kind, out var part))
        {
            nothing[kind] = part = NewArea(kind);
            AddArea(part, kind, [Tiny()]);
        }
        return part;
    }

    /// <summary>The part of a header or footer of a page style; null where its pages have none.</summary>
    /// <param name="shift">How much farther from the page's edge it begins than the section says.</param>
    /// <param name="room">How much more the text's margin is on its pages than the section says.</param>
    string? AreaPart(string kind, XElement? master, XElement? source, double shift, double room)
    {
        var painted = master != null && kind == "header" ? PageShape(master) : null;
        if (source == null && painted == null && room < 0.1)
            return null;
        var key = (master, source, kind, Math.Round(shift, 1), Math.Round(room, 1));
        if (areas.TryGetValue(key, out var known))
            return known;
        var part = NewArea(kind);
        areas[key] = part;
        var page = PageOf(master);
        var look = master == null ? OdfLook.Empty : AreaLook(master, kind);
        double Beside(string side) => (OdfUnits.Points(look[Fo("margin-" + side)]) ?? 0) + (EdgeOf(look, side)?.Width ?? 0) + Padding(look, side);
        List<XElement> content = [Tiny()];
        if (source != null)
        {
            var place = new Place { Part = part, Master = true, Holders = [kind + "()"], Width = page.Width - page.Left - page.Right - Beside("left") - Beside("right"), Left = Beside("left"), Right = Beside("right") };
            var story = new Story(this, place);
            story.Walk(source);
            story.Finish();
            content = story.Result;
            // What the last paragraph has below it does not count, unless the settings say so (measured with LibreOffice).
            if (!byOffice && !document.Ours && document.Setting("HeaderSpacingBelowLastPara") != "true" && content.LastOrDefault()?.Annotation<Room>() is { After: > 0 } last)
                Distance(content, after: true, -last.After);
            Frame(content, look);
            // The distance to the text belongs to the header.
            var gap = look[Style("dynamic-spacing")] == "true" || byOffice ? 0 : OdfUnits.Points(look[Fo(kind == "header" ? "margin-bottom" : "margin-top")]) ?? 0;
            if (gap > 0.05)
                Distance(content, kind == "header", gap);
        }
        if (shift > 0.1 && source != null)
            Distance(content, kind != "header", shift);
        if (room > 0.1)
            First().Add(new XElement(W + "r", Filler(kind, master)));
        if (painted != null)
            First().Add(painted(part));
        // The paragraph that holds what belongs to all of the page: a table takes none of it.
        XElement First()
        {
            var first = content.FirstOrDefault(c => c.Name == W + "p");
            if (first == null)
                content.Insert(0, first = Tiny());
            return first;
        }
        // Where the footer's text begins: at the top of its room, which it makes higher where it needs more, into the distance to the text
        // where that gives way (see StoryOf).
        var gives = look[Style("dynamic-spacing")] == "true" ? OdfUnits.Points(look[Fo("margin-top")]) ?? 0 : 0;
        List<XAttribute> says = [.. source?.Attributes(OdfMarks.Number) ?? []];
        if (!byOffice && !document.Ours && (room > 0.1 || kind == "footer" && source != null))
        {
            says.Add(new XAttribute(Docx.Wml.Own + "room", Twips(kind == "header" ? page.Top : page.Bottom - gives)));
            if (kind == "footer" && source != null)
                says.Add(new XAttribute(Docx.Wml.Own + "edge", Twips(page.Below - shift)));
        }
        AddArea(part, kind, content, [.. says]);
        return part;
    }

    /// <summary>Adds a distance after the last paragraph of a text, or before the first.</summary>
    static void Distance(List<XElement> content, bool after, double gap)
    {
        var holder = after ? content.LastOrDefault() : content.FirstOrDefault();
        if (holder == null || holder.Name != W + "p")
        {
            holder = Tiny(gap);
            content.Insert(after ? content.Count : 0, holder);
            return;
        }
        var properties = holder.Element(W + "pPr");
        if (properties == null)
            holder.AddFirst(properties = new XElement(W + "pPr"));
        var spacing = properties.Element(W + "spacing");
        if (spacing == null)
        {
            properties.Add(spacing = new XElement(W + "spacing"));
            Order(properties, ParagraphOrder);
        }
        var name = W + (after ? "after" : "before");
        var room = holder.Annotation<Room>() ?? new Room(((double?)spacing.Attribute(W + "before") ?? 0) / 20, ((double?)spacing.Attribute(W + "after") ?? 0) / 20);
        room = after ? room with { After = room.After + gap } : room with { Before = room.Before + gap };
        holder.RemoveAnnotations<Room>();
        holder.AddAnnotation(room);
        spacing.SetAttributeValue(name, Twips(after ? room.After : room.Before));
        // What stands so far below the paragraph's top keeps its place.
        static IEnumerable<XElement> Own(XElement e) => e.Name == W + "txbxContent" ? [] : e.Elements().SelectMany(Own).Prepend(e);
        if (!after)
        {
            foreach (var offset in Own(holder).Where(e => e.Name == Wp + "positionV" && (string?)e.Attribute("relativeFrom") == "paragraph").Elements(Wp + "posOffset"))
                offset.Value = (((long?)offset ?? 0) + OdfUnits.Emu(gap)).ToString(CultureInfo.InvariantCulture);
        }
    }

    /// <summary>What a paragraph has above and below it in points, whether its style says it or it does itself.</summary>
    sealed record Room(double Before, double After);

    /// <summary>The lines round a header and its color: Word has them for paragraphs only.</summary>
    void Frame(List<XElement> content, OdfLook look)
    {
        var (ground, edges) = (Ground(look), new[] { "top", "left", "bottom", "right" }.Select(s => (Side: s, Edge: EdgeOf(look, s))).ToList());
        var lines = content.Where(c => c.Name == W + "p").ToList();
        if (ground == null && edges.All(e => e.Edge == null) || lines.Count == 0)
            return;
        foreach (var paragraph in lines)
        {
            var properties = paragraph.Element(W + "pPr");
            if (properties == null)
                paragraph.AddFirst(properties = new XElement(W + "pPr"));
            if (ground != null && properties.Element(W + "shd") == null)
                properties.Add(Shading(ground));
            if (properties.Element(W + "pBdr") == null && edges.Any(e => e.Edge != null))
            {
                properties.Add(new XElement(W + "pBdr", edges.Where(e => e.Edge != null && (e.Side != "top" || paragraph == lines[0]) && (e.Side != "bottom" || paragraph == lines[^1]))
                    .Select(e => e.Edge!.Value.Word(e.Side, Padding(look, e.Side)))));
            }
            Order(properties, ParagraphOrder);
        }
    }

    /// <summary>How much higher than the page style's margin a footer ends: it stands at the top of its room there, and at the bottom in Word.</summary>
    double Lift(XElement? master, string kind, Page page)
    {
        if (master == null || byOffice || Area(master, kind) is not { } source || source.Elements().Any(e => e.Name != Text("p")) || source.Descendants().Any(e => e.Name.Namespace == OdfNs.Draw))
            return 0;
        var look = AreaLook(master, kind);
        var content = 0.0;
        foreach (var p in source.Elements(Text("p")))
        {
            var style = styles.Find("paragraph", (string?)p.Attribute(Text("style-name")), true);
            var (lines, letters) = style == null ? (standard.Paragraph, standard.Text) : (styles.Look(style, "paragraph"), styles.Look(style, "text"));
            var size = OdfUnits.Points(letters[Fo("font-size")]) ?? 12;
            content += (OdfUnits.Points(lines[Fo("margin-top")]) ?? 0) + (OdfUnits.Points(lines[Fo("margin-bottom")]) ?? 0) + (OdfUnits.Points(lines[Fo("line-height")]) ?? size * 1.15 * (OdfUnits.Percent(lines[Fo("line-height")]) ?? 1));
        }
        return Math.Max(0, page.Bottom - page.Below - (OdfUnits.Points(look[Fo("margin-top")]) ?? 0) - (EdgeOf(look, "top")?.Width ?? 0) - (EdgeOf(look, "bottom")?.Width ?? 0) - Padding(look, "top") - Padding(look, "bottom") - content);
    }

    // What lies behind the text of the pages.

    string? pageColor;

    /// <summary>
    /// Whether a page's fill covers its margins too: as the drawing style of the page style says, which covers them where it is there and says nothing of it; without one it goes by the program
    /// that wrote the file (measured with LibreOffice).
    /// </summary>
    bool Fully(XElement master, OdfLook look) => styles.Find("drawing-page", (string?)master.Attribute(OdfNs.Draw + "style-name"), true)?.Element.Element(Style("drawing-page-properties")) is { } own
        ? (string?)own.Attribute(OdfNs.Draw + "background-size") != "border"
        : !document.GroundsEndAtMargins(look[OdfNs.Draw + "fill"] == "bitmap" && look[Style("repeat")] is "stretch" or "no-repeat");

    static bool Filled(OdfLook look) => look[OdfNs.Draw + "fill"] is { } fill ? fill != "none" && !(fill == "solid" && OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) == "FFFFFF")
        : OdfUnits.Color(look[Fo("background-color")]) is not (null or "FFFFFF") || look.Child(Style("background-image")) is { } picture && (picture.Attribute(OdfNs.XLink + "href") != null || picture.HasElements);

    /// <summary>The color of all pages, where they have one and the same all over.</summary>
    XElement? PageColor()
    {
        var used = sections.SelectMany(s => new[] { s.Master, Next(s.Master) }).Where(m => m != null).Distinct().Select(m => (Look: PageLook(m), Whole: m != null && Fully(m, PageLook(m)))).ToList();
        if (used.Count == 0 || used.Any(u => u.Look is var l && (l[OdfNs.Draw + "fill"] is not (null or "solid") || l.Child(Style("background-image")) is { HasAttributes: true } image && image.Attribute(OdfNs.XLink + "href") != null || !u.Whole && !byOffice)))
            return null;
        var colors = used.Select(u => u.Look).Select(l => l[OdfNs.Draw + "fill"] == "solid" ? OdfUnits.Color(l[OdfNs.Draw + "fill-color"]) : OdfUnits.Color(l[Fo("background-color")])).Distinct().ToList();
        if (colors is not [{ } color] || color == "FFFFFF")
            return null;
        pageColor = color;
        return new XElement(W + "background", new XAttribute(W + "color", color));
    }

    /// <summary>The paint of a page style's pages as a shape behind the text of its header; null where they have none or all pages have the same color.</summary>
    Func<string, XElement>? PageShape(XElement master)
    {
        var look = PageLook(master);
        if (!Filled(look) || pageColor != null || PageColor() != null)
            return null;
        var page = PageOf(master);
        double Margin(string side) => Fully(master, look) || byOffice ? 0 : OdfUnits.Points(look[Fo("margin-" + side)]) ?? 56.7;
        var (left, top) = (Margin("left"), Margin("top"));
        var (width, height) = (page.Width - left - Margin("right"), page.Height - top - Margin("bottom"));
        return part =>
        {
            var paint = new OdfPaint(document, bytes => parts.Picture(part, OdfPictures.Shown(bytes)));
            var fill = Backing(look, width, height, paint);
            return new XElement(W + "r", Anchored("Background", width, height, Plain(new XElement(Drawings.Wps + "spPr", Box(width, height), fill, new XElement(A + "ln", new XElement(A + "noFill")))),
                new Standing("page", left, null, "page", top, null) { Behind = true }));
        };
    }

    /// <summary>
    /// A frame's look without the filling of its common styles where a style above them says in the older words what stands behind the text: the last
    /// style that speaks of it says all of it (measured with LibreOffice).
    /// </summary>
    OdfLook Backed(OdfLook look, XElement frame, bool master)
    {
        if (byOffice || document.Ours || look[OdfNs.Draw + "fill"] == null)
            return look;
        foreach (var style in styles.Chain(shapes.StyleOf(frame, master)))
        {
            var said = style.Element.Element(Style("graphic-properties"));
            if (said?.Attribute(OdfNs.Draw + "fill") != null)
                return look;
            if (said?.Attribute(Fo("background-color")) != null || said?.Element(Style("background-image")) is { HasAttributes: true })
                return look.Without(OdfNs.Draw + "fill");
        }
        return look;
    }

    /// <summary>What a page or frame is filled with: as its drawing properties say it, or in the older words, a picture or color behind its text.</summary>
    XElement Backing(OdfLook look, double width, double height, OdfPaint paint)
    {
        // Where both say a picture, the older words are the ones LibreOffice shows.
        if (look[OdfNs.Draw + "fill"] is { } kind && !(kind == "bitmap" && (string?)look.Child(Style("background-image"))?.Attribute(Style("repeat")) == "stretch"))
            return paint.Fill(look, width, height, ground: true) ?? new XElement(A + "noFill");
        if (look.Child(Style("background-image")) is { } image && document.Bytes(image) is { Length: > 0 } bytes && paint.Picture(bytes) is { } id)
        {
            var blip = new XElement(A + "blip", new XAttribute(R + "embed", id));
            var way = (string?)image.Attribute(Style("repeat")) ?? "repeat";
            if (way == "no-repeat" && OdfPictures.Size(OdfPictures.Shown(bytes)) is var (wide, high) && wide > 0 && high > 0)
            {
                // Once, where it is said to stand.
                var place = ((string?)image.Attribute(Style("position")) ?? "center").Split(' ', StringSplitOptions.RemoveEmptyEntries);
                var (across, down) = (place.Contains("left") ? 0 : place.Contains("right") ? 1 : 0.5, place.Contains("top") ? 0 : place.Contains("bottom") ? 1 : 0.5);
                string Share(double value) => ((long)Math.Round(value * 100000)).ToString(CultureInfo.InvariantCulture);
                var (left, top) = ((width - wide) * across / width, (height - high) * down / height);
                return new XElement(A + "blipFill", blip, new XElement(A + "stretch", new XElement(A + "fillRect", new XAttribute("l", Share(left)), new XAttribute("t", Share(top)), new XAttribute("r", Share(1 - left - wide / width)), new XAttribute("b", Share(1 - top - high / height)))));
            }
            return new XElement(A + "blipFill", blip, way == "stretch" ? new XElement(A + "stretch", new XElement(A + "fillRect"))
                : new XElement(A + "tile", new XAttribute("tx", 0), new XAttribute("ty", 0), new XAttribute("sx", 100000), new XAttribute("sy", 100000), new XAttribute("flip", "none"), new XAttribute("algn", "tl")));
        }
        return Ground(look) is { } ground ? new XElement(A + "solidFill", OdfPaint.Color(ground, look[Style("background-transparency")] is { } clear ? 1 - (OdfUnits.Percent(clear) ?? 0) : 1)) : new XElement(A + "noFill");
    }

    /// <summary>A shape nobody sees that keeps the text of a page off its margin, where the first page's is wider than the others'.</summary>
    XElement Filler(string kind, XElement? master)
    {
        var page = PageOf(master);
        var top = kind == "header" ? 0 : page.Height - page.Bottom;
        var height = kind == "header" ? page.Top : page.Bottom;
        return Anchored("Margin", page.Width, height, Plain(new XElement(Drawings.Wps + "spPr", Box(page.Width, height), new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill")))),
            new Standing("page", 0, null, "page", top, null) { Wrap = new XElement(Drawings.Wp + "wrapTopAndBottom"), Behind = true, Margin = !byOffice && !document.Ours });
    }
}

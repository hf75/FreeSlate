using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;

namespace FreeSlate.Odf;

// Pages: a section that begins one is a page style of its own, one that goes on on the same page a section of the text.
sealed partial class OdtWriter
{
    /// <summary>The page styles, in the order of their sections.</summary>
    readonly List<XElement> masters = [];

    /// <summary>What Word's sections come to here.</summary>
    /// <param name="Master">The page style it begins a page of; null for one that goes on on the page.</param>
    /// <param name="Part">The style of the section of the text it is; null for one whose text runs across the page.</param>
    /// <param name="Page">The page style of one that goes on on the page and has other pages than the one that began it (see Repages).</param>
    sealed record Plan(string? Master, string? Part, bool Column, double Width, string? Page = null);

    /// <summary>
    /// What the format has no words for: the page style a part of the text brings, whose pages begin behind the one it begins on. For
    /// others the page styles follow each other (see Follow).
    /// </summary>
    public static readonly XName Paged = W + "page";

    /// <summary>The page style that follows another one for Word, where it names one that follows it as the document is laid out.</summary>
    public static readonly XName Followed = W + "next";

    List<Plan> plans = [];

    /// <summary>The sections of the document in their order, each with the headers and footers it has from the ones before.</summary>
    List<SectionProperties> Sections => sections ??= ReadSections();
    List<SectionProperties>? sections;

    /// <summary>Which of them the text stands in.</summary>
    int section;
    SectionProperties? SectionAt => section < Sections.Count ? Sections[section] : null;

    List<SectionProperties> ReadSections()
    {
        var body = context.Document.Root.Child("body");
        var found = body?.Descendants(W + "sectPr").Where(s => s.Parent == body || s.Parent?.Name == W + "pPr" && s.Parent.Parent?.Name == W + "p" && !s.Ancestors().Any(a => a.Name == W + "tc" || a.Name == W + "txbxContent"))
            .Cast<XElement?>().ToList() ?? [];
        if (found.Count == 0 || found[^1]!.Parent != body)
            found.Add(null);
        var result = found.Select(s => SectionProperties.Read(s, id => context.Package.Relationship(context.MainPart, id) is { External: false } target && context.Package.Exists(target.Target) ? target.Target : null, context.Culture)).ToList();
        for (var i = 1; i < result.Count; i++)
        {
            foreach (var (own, before) in new[] { (result[i].Headers, result[i - 1].Headers), (result[i].Footers, result[i - 1].Footers) })
            {
                foreach (var (type, part) in before)
                    own.TryAdd(type, part);
            }
        }
        return result;
    }

    bool Set(string setting) => context.Settings.Child(setting).OnOff() == true;

    XElement Body()
    {
        PlanSections();
        var flow = new Flow(this, context.MainPart, FlowKind.Body, plans[0].Width);
        flow.Enter(0);
        flow.Walk(context.Document.Root.Child("body")?.Elements().Where(e => e.Name != W + "sectPr").ToList() ?? []);
        flow.Finish();
        return new XElement(OdfNs.Office + "text", global ? new XAttribute(Text("global"), "true") : null, regions.Count > 0 || Set("trackRevisions") ? new XElement(Text("tracked-changes"), Set("trackRevisions") ? null : new XAttribute(Text("track-changes"), "false"), regions) : null,
            Declarations(), flow.Root.Nodes());
    }

    void PlanSections()
    {
        var all = Sections;
        output.OnMaster = true;
        for (var i = 0; i < all.Count;)
        {
            // The sections that go on on the same page belong to the one that began it.
            var next = i + 1;
            while (next < all.Count && !BeginsPage(all[next - 1], all[next]))
                next++;
            var group = all.GetRange(i, next - i);
            var (left, right) = (group.Min(s => s.Left), group.Min(s => s.Right));
            var columned = group.Count == 1 && group[0].Columns > 1;
            var repages = group.Exists(s => Repages(group[0], s));
            var pages = new List<string>();
            foreach (var one in group)
            {
                // What stands in the headers stands on the pages of this section.
                this.section = i + pages.Count;
                pages.Add(pages.Count == 0 || Repages(group[0], one) ? AddMaster(one, this.section, left, right, columned, alone: repages && pages.Count == 0) : pages[0]);
            }
            this.section = 0;
            if (repages && !marking)
                Follow(group, i, pages);
            var master = pages[0];
            foreach (var one in group)
            {
                var page = pages[group.IndexOf(one)] is var named && named != master ? named : null;
                var (beside, after) = (one.Left - left, one.Right - right);
                var width = TextWidth(one);
                string? part = null;
                if (!columned && (one.Columns > 1 || beside > 0.05 || after > 0.05 || page != null))
                {
                    var last = one == group[^1];
                    output.OnMaster = false;
                    part = output.Styles.Style("section", new XElement(Style("section-properties"), new XAttribute(Fo("margin-left"), Points(beside)), new XAttribute(Fo("margin-right"), Points(after)),
                        // Columns before a break on the same page end alike; the last ones are filled one after the other.
                        new XAttribute(Text("dont-balance-text-columns"), last || !context.Profile.BalancesColumns || one.Element?.Child("cols")?.Attribute(Wml.Own + "unbalanced") != null ? "true" : "false"), new XAttribute(Style("editable"), "false"), Columns(one)));
                    output.OnMaster = true;
                }
                plans.Add(new Plan(one == group[0] ? master : null, part, one.Start == "nextColumn" && one != group[0], one.Columns > 1 ? one.ColumnWidths is [var (first, _), ..] ? first : (width - (one.Columns - 1) * one.ColumnSpace) / one.Columns : width, page));
            }
            i = next;
        }
        output.OnMaster = false;
    }

    /// <summary>Whether a section that goes on on the page brings pages that look another way than those of the one that began it: headers and footers, room above and below, numbers.</summary>
    static bool Repages(SectionProperties first, SectionProperties section)
    {
        static bool Alike(Dictionary<string, string> a, Dictionary<string, string> b) => a.Count == b.Count && a.All(e => b.GetValueOrDefault(e.Key) == e.Value);
        static bool Near(double a, double b) => Math.Abs(a - b) < 0.05;
        return section != first && (!Alike(first.Headers, section.Headers) || !Alike(first.Footers, section.Footers) || first.TitlePage != section.TitlePage || section.PageNumberStart != null || first.PageNumberFormat != section.PageNumberFormat
            || !Near(first.Top, section.Top) || !Near(first.Bottom, section.Bottom) || first.TopFixed != section.TopFixed || first.BottomFixed != section.BottomFixed || first.VerticalAlign != section.VerticalAlign
            || (first.Headers.Count > 0 && !Near(first.Header, section.Header)) || (first.Footers.Count > 0 && !Near(first.Footer, section.Footer)) || !XNode.DeepEquals(first.Element.Child("pgBorders"), section.Element.Child("pgBorders")));
    }

    /// <summary>The pages of the document as it is laid out; asked for only where sections bring other pages without beginning one.</summary>
    List<PageBox>? laid;

    /// <summary>
    /// Lets the page styles of sections that go on on the page follow each other: the pages behind the one such a section begins on are
    /// its own, which a page style alone cannot say. There are as many of them as there are pages until then, as the document is laid out.
    /// </summary>
    void Follow(List<SectionProperties> group, int number, List<string> names)
    {
        laid ??= DocxConverter.PagesOf(context);
        var pages = laid.Where(p => !p.Blank && p.SectionIndex >= number && p.SectionIndex < number + group.Count).Select(p => p.SectionIndex - number).ToList();
        var last = pages.FindLastIndex(k => names[k] != names[pages[^1]]) + 1;
        if (last is 0 or > MostPages)
            return;
        XElement Called(string name) => masters.Find(m => (string?)m.Attribute(Style("name")) == name)!;
        var before = Called(names[0]);
        before.SetAttributeValue(Followed, (string?)before.Attribute(Style("next-style-name")) ?? names[0]);
        for (var at = 1; at <= last; at++)
        {
            var section = group[pages[at]];
            var page = Called(names[pages[at]]);
            // Its first page is the one it begins on.
            if ((string?)(page.Attribute(Followed) ?? page.Attribute(Style("next-style-name"))) is { } usual)
                page = Called(usual);
            if (at < last || section.TitlePage || page.Attribute(Followed) != null)
            {
                var shown = "Page " + (laid.FindIndex(p => p.SectionIndex >= number) + at + 1).ToString(CultureInfo.InvariantCulture);
                page = new XElement(page);
                page.SetAttributeValue(Style("name"), OdfStyles.Encode(shown));
                page.SetAttributeValue(Style("display-name"), shown);
                page.SetAttributeValue(Style("next-style-name"), null);
                page.SetAttributeValue(Followed, null);
                page.Elements().Where(e => e.Name.LocalName is "header-first" or "footer-first").Remove();
                // Names stand once in a document.
                page.Descendants().Where(e => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is "bookmark" or "bookmark-start" or "bookmark-end").Remove();
                page.Descendants().Attributes(XNamespace.Xml + "id").Remove();
                masters.Add(page);
            }
            before.SetAttributeValue(Style("next-style-name"), (string?)page.Attribute(Style("name")));
            before = page;
        }
    }

    /// <summary>For how many pages page styles follow each other at most.</summary>
    const int MostPages = 50;

    /// <summary>
    /// The page style of the pages a section stands on where they are all alike, so that to name it once more begins a page like any other; null where the first page
    /// has headers of its own, another style follows or the section stands within the pages of others.
    /// </summary>
    string? SteadyPage(int number)
    {
        if (plans[number].Part != null)
            return null;
        while (number > 0 && plans[number].Master == null)
            number--;
        return plans[number].Master is { } name && masters.Find(m => (string?)m.Attribute(Style("name")) == name) is { } page && page.Attribute(Style("next-style-name")) == null && page.Attribute(Followed) == null
            && !page.Elements().Any(e => e.Name.LocalName is "header-first" or "footer-first") ? name : null;
    }

    static double TextWidth(SectionProperties s) => Math.Max(10, (s.Vertical ? s.PageHeight - s.Top - s.Bottom : s.PageWidth - s.Left - s.Right - s.Gutter));

    static bool BeginsPage(SectionProperties before, SectionProperties section) => section.Start is "nextPage" or "oddPage" or "evenPage" || Math.Abs(before.PageWidth - section.PageWidth) > 0.5 || Math.Abs(before.PageHeight - section.PageHeight) > 0.5
        || section.Start == "nextColumn" && (before.Columns < 2 || before.Columns != section.Columns) || before.TextDirection != section.TextDirection;

    static XElement Columns(SectionProperties section)
    {
        var line = section.ColumnSeparator ? new XElement(Style("column-sep"), new XAttribute(Style("width"), "0.5pt"), new XAttribute(Style("color"), "#000000"), new XAttribute(Style("height"), "100%"), new XAttribute(Style("vertical-align"), "top"),
            new XAttribute(Style("style"), "solid")) : null;
        if (section.Columns < 2)
            return new XElement(Style("columns"), new XAttribute(Fo("column-count"), 1), new XAttribute(Fo("column-gap"), "0pt"));
        // Each column takes half of the gaps beside it. LibreOffice makes all columns alike where a gap is said for them, too.
        var own = section.ColumnWidths is { } said && said.Count >= section.Columns ? said.Take(section.Columns).ToList() : null;
        var each = own?.Select((c, i) => (c.Width, Before: i > 0 ? own[i - 1].Space / 2 : 0, After: i + 1 < own.Count ? c.Space / 2 : 0)).ToList();
        return new XElement(Style("columns"), new XAttribute(Fo("column-count"), section.Columns), own == null ? new XAttribute(Fo("column-gap"), Points(section.ColumnSpace)) : null, line,
            each?.Select(c => new XElement(Style("column"), new XAttribute(Style("rel-width"), ((int)Math.Round((c.Width + c.Before + c.After) * 20)).ToString(CultureInfo.InvariantCulture) + "*"), new XAttribute(Fo("start-indent"), Points(c.Before)),
                new XAttribute(Fo("end-indent"), Points(c.After)))));
    }

    readonly Dictionary<string, string> masterNames = new(StringComparer.Ordinal);

    /// <summary>The page style of a section that begins a page, and where its first page differs in more than its header a second one for the others.</summary>
    /// <param name="alone">Whether other sections must not share it.</param>
    string AddMaster(SectionProperties section, int number, double left, double right, bool columned, bool alone = false)
    {
        var even = Set("evenAndOddHeaders");
        string[] types = [.. section.TitlePage ? ["first"] : Array.Empty<string>(), .. even ? ["even"] : Array.Empty<string>(), "default"];
        var (header, footer) = (types.Any(section.Headers.ContainsKey), types.Any(section.Footers.ContainsKey));
        var display = section.Element.Child("pgBorders").Attr("display");
        var usage = number == 0 ? null : section.Start switch { "oddPage" => "right", "evenPage" => "left", _ => null };
        var split = usage != null || display is "firstPage" or "notFirstPage" && Bordered(section);
        var width = TextWidth(section);
        var usual = Layout(section, left, right, columned, header, footer, Set("mirrorMargins") ? "mirrored" : null, display != "firstPage");
        var name = number == 0 ? "Standard" : "Section " + (number + 1).ToString(CultureInfo.InvariantCulture);

        XElement Area(string kind, Dictionary<string, string> parts, string type)
        {
            var area = new XElement(Style(kind));
            if (parts.TryGetValue(type, out var part) && context.Load(part).Root is { } root)
            {
                Hand(root, area);
                var flow = new Flow(this, part, FlowKind.Header, width);
                flow.Walk(root.Elements().ToList());
                flow.Finish();
                area.Add(flow.Root.Nodes());
            }
            else
                area.Add(new XElement(Text("p"), new XAttribute(Text("style-name"), Least())));
            return area;
        }
        XElement Master(string shown, string layout, string? follows, bool first, bool others)
        {
            IEnumerable<XElement> Areas(string kind, Dictionary<string, string> parts)
            {
                yield return Area(kind, parts, others ? "default" : first && section.TitlePage ? "first" : "default");
                if (others && even)
                    yield return Area(kind + "-left", parts, "even");
                if (others && first && section.TitlePage)
                    yield return Area(kind + "-first", parts, "first");
            }
            var encoded = OdfStyles.Encode(shown);
            return new XElement(Style("master-page"), new XAttribute(Style("name"), encoded), encoded != shown ? new XAttribute(Style("display-name"), shown) : null, new XAttribute(Style("page-layout-name"), layout),
                marking && section.Element?.Attribute(OdfMarks.Masters) is { } of ? new XAttribute(of) : null,
                PageGround() is { } ground ? new XAttribute(OdfNs.Draw + "style-name", ground) : null, follows != null ? new XAttribute(Style("next-style-name"), follows) : null,
                header ? Areas("header", section.Headers) : null, footer ? Areas("footer", section.Footers) : null);
        }
        if (split)
        {
            // Its first page stands on one side of the sheet, or has lines the others do not have.
            var others = Master(name, usual, null, first: false, others: true);
            var start = Master(name + " Start", Layout(section, left, right, columned, header, footer, usage ?? (Set("mirrorMargins") ? "mirrored" : null), display != "notFirstPage"), (string)others.Attribute(Style("name"))!, first: true, others: false);
            masters.Add(start);
            masters.Add(others);
            return (string)start.Attribute(Style("name"))!;
        }
        // Sections that look alike share a page style, but one with a first page of its own: only another style begins with that again.
        var key = section.TitlePage || alone ? null : string.Join('|', types.Select(t => section.Headers.GetValueOrDefault(t) + "," + section.Footers.GetValueOrDefault(t)).Prepend(usual));
        if (key != null && masterNames.TryGetValue(key, out var known))
            return known;
        var master = Master(name, usual, null, first: true, others: true);
        masters.Add(master);
        var result = (string)master.Attribute(Style("name"))!;
        if (key != null)
            masterNames[key] = result;
        return result;
    }

    static bool Bordered(SectionProperties section) => section.Element.Child("pgBorders") is { } borders && Sides.Any(s => BorderLine.Read(borders.Child(s)) is { Visible: true });

    /// <summary>What a header takes at least: the smallest height LibreOffice lays anything out in.</summary>
    const double LeastArea = 1.15;

    /// <summary>Whether headers take next to no height: those that only hold what stands elsewhere on the page.</summary>
    bool Slight(IEnumerable<string> parts) => parts.All(part => context.Load(part).Root is { } root
        && root.Elements().Sum(e => e.Name == W + "p" && e.Child("pPr").Child("spacing") is { } spacing && spacing.Attr("lineRule") == "exact" ? spacing.Twips("line") ?? 100 : e.Name.LocalName.StartsWith("bookmark", StringComparison.Ordinal) ? 0 : 100) < LeastArea);

    string Layout(SectionProperties section, double left, double right, bool columned, bool header, bool footer, string? usage, bool bordered)
    {
        var borders = bordered ? section.Element.Child("pgBorders") : null;
        BorderLine? Line(string side) => BorderLine.Read(borders.Child(side)) is { Visible: true } line ? line : null;
        var fromPage = borders.Attr("offsetFrom") == "page";
        var (above, below) = (header ? section.Header : section.Top, footer ? section.Footer : section.Bottom);
        if (header && above > section.Top - LeastArea && (section.TopFixed || Slight(section.Headers.Values)))
            above = Math.Max(0, section.Top - LeastArea);
        if (footer && below > section.Bottom - LeastArea && Slight(section.Footers.Values))
            below = Math.Max(0, section.Bottom - LeastArea);
        var gutterTop = Set("gutterAtTop");
        (above, left, right) = gutterTop ? (above + section.Gutter, left, right) : section.Element.Child("rtlGutter").OnOff() == true ? (above, left, right + section.Gutter) : (above, left + section.Gutter, right);
        // The room between the page's edge and the text: outside of its line, and within.
        var margins = new Dictionary<string, (double Outside, double Within)>(StringComparer.Ordinal);
        foreach (var (side, room) in new[] { ("top", above), ("left", left), ("bottom", below), ("right", right) })
        {
            if (Line(side) is not { } line)
            {
                margins[side] = (room, 0);
                continue;
            }
            var width = Edge.Of(line, side).Width;
            var within = fromPage ? room - width - line.Space : line.Space;
            within = Math.Clamp(within, 0, Math.Max(0, room - width));
            margins[side] = (Math.Max(0, room - width - within), within);
        }
        var format = FormatOf(section.PageNumberFormat);
        var shadow = Sides.Select(Line).FirstOrDefault(l => l is { Shadow: true });
        var properties = new XElement(Style("page-layout-properties"), new XAttribute(Fo("page-width"), Points(section.PageWidth)), new XAttribute(Fo("page-height"), Points(section.PageHeight)),
            new XAttribute(Style("num-format"), format), Beside(section.PageNumberFormat), new XAttribute(Style("print-orientation"), section.PageWidth > section.PageHeight ? "landscape" : "portrait"),
            Sides.Select(s => new XAttribute(Fo("margin-" + s), Points(margins[s].Outside))), borders != null ? Edges(Line, "", padding: s => margins[s].Within) : null,
            shadow != null ? new XAttribute(Style("shadow"), $"#000000 {Points(shadow.Total)} {Points(shadow.Total)}") : null,
            new XAttribute(Style("writing-mode"), section.TextDirection switch { "tbRl" or "btLr" or "tbRlV" => "tb-rl", "tbLrV" => "tb-lr", _ => section.Element.Child("bidi").OnOff() == true ? "rl-tb" : "lr-tb" }),
            section.VerticalAlign is "center" or "bottom" or "both" ? new XAttribute(W + "vAlign", section.VerticalAlign) : null, Grid(section), new XAttribute(Style("footnote-max-height"), "0pt"), PageColor is { Length: > 0 } color ? new XAttribute(Fo("background-color"), color) : null, columned ? Columns(section) : null, Separator(TextWidth(section)));
        XElement? Area(string kind, bool there, double room, bool fix)
        {
            if (!there)
                return new XElement(Style(kind + "-style"));
            room = Math.Max(LeastArea, room);
            return new XElement(Style(kind + "-style"), new XElement(Style("header-footer-properties"), new XAttribute(fix ? OdfNs.Svg + "height" : Fo("min-height"), Points(room)), new XAttribute(Fo("margin-left"), Points(section.Left - left + (gutterTop ? 0 : section.Gutter))),
                new XAttribute(Fo("margin-right"), Points(section.Right - right)), new XAttribute(Fo(kind == "header" ? "margin-bottom" : "margin-top"), Points(room - LeastArea)), new XAttribute(Style("dynamic-spacing"), "true")));
        }
        return output.Styles.Page(usage != null ? new XAttribute(Style("page-usage"), usage) : null, properties, Area("header", header, section.Top - above + (gutterTop ? section.Gutter : 0), section.TopFixed),
            Area("footer", footer, section.Bottom - below, section.BottomFixed));
    }

    /// <summary>The lines and characters Asian text is set on.</summary>
    IEnumerable<XAttribute> Grid(SectionProperties section)
    {
        var grid = section.Element.Child("docGrid");
        if (grid.Attr("type") is not ("lines" or "linesAndChars" or "snapToChars") || grid.Twips("linePitch") is not (> 0 and var pitch))
            yield break;
        var size = styles.Run(styles.DefaultParagraphStyle, null, null).Size ?? 10;
        // Where only lines are counted the whole of one is there for the letters, in whose middle they stand in Word and in LibreOffice (measured); where
        // letters are counted too, Word reads how far they stand from each other from the height that is left without the room for signs above them.
        // The grid of a text of another program is written as it was, with a word this engine reads it by again.
        var ruby = grid.OwnNumber("ruby") / 20;
        var letter = ruby != null ? pitch - ruby.Value : grid.Attr("type") == "lines" ? pitch : Math.Min(size, pitch);
        yield return new XAttribute(Style("layout-grid-mode"), grid.Attr("type") == "lines" ? "line" : "both");
        yield return new XAttribute(Style("layout-grid-standard-mode"), "false");
        yield return new XAttribute(Style("layout-grid-base-height"), Points(letter));
        yield return new XAttribute(Style("layout-grid-ruby-height"), Points(pitch - letter));
        yield return new XAttribute(Style("layout-grid-lines"), (int?)grid.OwnNumber("rows") ?? Math.Max(1, (int)((section.PageHeight - section.Top - section.Bottom) / pitch)));
        yield return new XAttribute(Style("layout-grid-snap-to"), grid.Attr("type") == "snapToChars" ? "true" : "false");
        yield return new XAttribute(Style("layout-grid-base-width"), Points(size + (grid.Number("charSpace") ?? 0) / 4096));
        yield return new XAttribute(Style("layout-grid-ruby-below"), grid.OwnNumber("below") == 1 ? "true" : "false");
        yield return new XAttribute(Style("layout-grid-print"), "false");
        yield return new XAttribute(Style("layout-grid-display"), "false");
        yield return new XAttribute(Style("layout-grid-color"), "#c0c0c0");
        if (ruby != null)
            yield return new XAttribute(W + "grid", "open");
    }

    /// <summary>The line above the footnotes: two inches long, in a line of its own of the text.</summary>
    XElement? Separator(double width)
    {
        // A document without footnotes has the line of its endnotes.
        XElement? SeparatorOf(bool endnote) => NotesOf(endnote) is var (_, notes) && (endnote || notes.Values.Any(n => n.Attr("type") is null or "normal")) ? notes.Values.FirstOrDefault(n => n.Attr("type") == "separator") : null;
        var separator = SeparatorOf(endnote: false) ?? SeparatorOf(endnote: true) ?? NotesOf(endnote: false).Item2.Values.FirstOrDefault(n => n.Attr("type") == "separator");
        (ParagraphFormat Format, double Line, double Height) Measured(XElement? paragraph)
        {
            var direct = new ParagraphFormat();
            direct.Apply(paragraph.Child("pPr"));
            var format = styles.Paragraph(direct.Style, direct);
            var size = styles.Run(styles.ParagraphStyleOf(direct.Style), null, null).Size ?? 10;
            var line = format.Line is > 0 and var given ? given : 240;
            return (format, line, format.LineRule switch { "exact" => line / 20, "atLeast" => Math.Max(line / 20, size * 1.2), _ => size * 1.2 * line / 240 });
        }
        if (separator != null && !separator.Descendants(W + "separator").Any())
        {
            // Paragraphs of the document's own, of which the last may have a line below.
            var own = separator.Elements(W + "p").Select(p => (Paragraph: p, Look: Measured(p))).ToList();
            var (last, look) = own.LastOrDefault();
            var rule = BorderLine.Read(last.Child("pPr").Child("pBdr").Child("bottom")) is { Visible: true } drawn ? drawn : null;
            var above = own.Sum(p => (p.Look.Format.Before ?? 0) + p.Look.Height) + own.SkipLast(1).Sum(p => p.Look.Format.After ?? 0);
            var (from, to) = last == null ? (0.0, 0.0) : (look.Format.Left ?? 0, look.Format.Right ?? 0);
            var edge = rule != null ? Edge.Of(rule, "bottom") : default;
            return new XElement(Style("footnote-sep"), new XAttribute(Style("width"), Points(rule != null ? edge.Width : 0)), new XAttribute(Style("line-style"), rule == null ? "none" : rule.Style switch { "dotted" => "dotted", "dashed" or "dashSmallGap" => "dash", _ => "solid" }),
                new XAttribute(Style("distance-before-sep"), Points(above + (rule?.Space ?? 0))), new XAttribute(Style("distance-after-sep"), Points(look.Format?.After ?? 0)), new XAttribute(Style("adjustment"), from <= 0.05 ? "left" : to <= 0.05 ? "right" : "center"),
                new XAttribute(Style("rel-width"), OdfUnits.PercentText(rule == null ? 0 : Math.Clamp((width - from - to) / width, 0, 1))), new XAttribute(Style("color"), rule != null ? Hex(rule.Color) : "#000000"));
        }
        var (format, line, height) = Measured(separator.Child("p"));
        var backwards = format.Bidi == true;
        return new XElement(Style("footnote-sep"), new XAttribute(Style("width"), "0.5pt"), new XAttribute(Style("line-style"), "solid"), new XAttribute(Style("distance-before-sep"), Points((format.Before ?? 0) + height * 0.62)),
            new XAttribute(Style("distance-after-sep"), Points((format.After ?? 0) + Math.Max(0, height * 0.38 - 0.5))), new XAttribute(Style("adjustment"), backwards ? "right" : "left"), new XAttribute(Style("rel-width"), OdfUnits.PercentText(Math.Min(1, 144 / width))),
            new XAttribute(Style("color"), "#000000"), new XAttribute(W + "before", (int)Math.Round((format.Before ?? 0) * 20)), new XAttribute(W + "after", (int)Math.Round((format.After ?? 0) * 20)), new XAttribute(W + "line", (int)line),
            new XAttribute(W + "lineRule", format.LineRule is "exact" or "atLeast" ? format.LineRule : "auto"));
    }

    // What lies behind the text of all pages.

    string? PageColor => pageColor ??= context.Background is { } ground && Vml.BackgroundFill(ground, drawings.Colors) is { } fill && Drawing.Fill.MainColor(Drawing.FillReader.Read(fill, drawings.Colors)) is { } color ? Hex(color) : "";
    string? pageColor;

    string? PageGround() => PageColor is { Length: > 0 } color
        ? output.Styles.Style("drawing-page", new XElement(Style("drawing-page-properties"), new XAttribute(OdfNs.Draw + "background-size", "full"), new XAttribute(OdfNs.Draw + "fill", "solid"), new XAttribute(OdfNs.Draw + "fill-color", color))) : null;

    /// <summary>The style of a paragraph that takes as little room as can be.</summary>
    string Least() => output.Styles.Style("paragraph", new XElement(Style("paragraph-properties"), new XAttribute(Fo("margin-top"), "0pt"), new XAttribute(Fo("margin-bottom"), "0pt"), new XAttribute(Fo("line-height"), "1pt"),
        new XAttribute(Fo("orphans"), 0), new XAttribute(Fo("widows"), 0)), new XElement(Style("text-properties"), new XAttribute(Fo("font-size"), "1pt"), new XAttribute(Style("font-size-asian"), "1pt"), new XAttribute(Style("font-size-complex"), "1pt")));

    /// <summary>The lists of the headers and footers count together.</summary>
    Count? stories;

    int parts;

    sealed partial class Flow
    {
        /// <summary>The section of the text its blocks stand in, and what that stands in.</summary>
        (XElement Element, string Style, string? Page, XElement Around)? within;

        /// <summary>Begins a section of the document: a page of its style, or a part of the text.</summary>
        public void Enter(int number)
        {
            if (number >= writer.plans.Count)
                return;
            (writer.section, flowed) = (number, false);
            var (plan, section) = (writer.plans[number], writer.Sections[number]);
            Leave();
            Width = plan.Width;
            // The first page is of the first style whether the text says so or not.
            if (plan.Master != null && (number > 0 || section.PageNumberStart != null))
                (master, pageNumber, breaks) = (plan.Master, section.PageNumberStart, null);
            else if (plan.Column)
                breaks = "column";
            if (plan.Part != null)
                OpenPart(plan.Part, plan.Page, plan.Page != null ? section.PageNumberStart : null);
        }

        void OpenPart(string style, string? page, int? number = null)
        {
            var element = new XElement(Text("section"), new XAttribute(Text("style-name"), style), new XAttribute(Text("name"), "Section" + (++writer.parts).ToString(CultureInfo.InvariantCulture)),
                page != null ? new XAttribute(Paged, page) : null, number is { } begins ? new XAttribute(W + "pageNumber", begins) : null);
            writer.Hand(writer.SectionAt?.Element, element);
            Put(element);
            within = (element, style, page, Holder);
            Holder = element;
        }

        /// <summary>Ends the part of the text its blocks stand in, with an index that began there.</summary>
        void Leave()
        {
            lists.Clear();
            if (within is not var (element, _, _, around))
                return;
            if (index != null && index.Element.Ancestors().Contains(element))
                CloseIndex(null);
            within = null;
            Holder = around;
        }

        /// <summary>Goes on to the next section where a paragraph ends one.</summary>
        void Leaving(XElement paragraph)
        {
            if (Kind != FlowKind.Body || paragraph.Child("pPr").Child("sectPr") is not { } ends)
                return;
            var at = writer.Sections.FindIndex(writer.section, s => s.Element != null && (s.Element == ends || XNode.DeepEquals(s.Element, ends)));
            Enter((at >= 0 ? at : writer.section) + 1);
        }
    }
}

using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Styles;

// Styles of slicers and timelines made, changed and deleted. Saving writes the lists of them anew, each format as the
// part had it but for those that were changed; the rest of the part stays as it was.
public sealed partial class Stylesheet
{
    /// <summary>Whether the styles of slicers and timelines are others than the part says.</summary>
    bool slicerStylesChanged;

    /// <summary>The names of the styles that were deleted.</summary>
    readonly List<string> deletedSlicerStyles = [];

    /// <summary>Everything about the styles of slicers and timelines at a moment.</summary>
    sealed record KeptSlicerStyles((SlicerStyle Style, bool Changed, DifferentialFormat?[] Formats, XElement?[] Markup)[] OfSlicers, (SlicerStyle Style, bool Changed, DifferentialFormat?[] Formats, XElement?[] Markup)[] OfTimelines,
        TableStyle[] Tables, string[] Deleted, string Default, string DefaultTimeline, bool Changed)
    {
        public static KeptSlicerStyles Take(Stylesheet styles) => new(Copied(styles.slicerStyles), Copied(styles.timelineStyles), [.. styles.tableStyles], [.. styles.deletedSlicerStyles],
            styles.DefaultSlicerStyle, styles.DefaultTimelineStyle, styles.slicerStylesChanged);

        static (SlicerStyle, bool, DifferentialFormat?[], XElement?[])[] Copied(List<SlicerStyle> list) =>
            [.. list.Select(s => (s, s.Changed, Enumerable.Range(0, Slicers.SlicerStyle.PartCount).Select(p => s[(SlicerStylePart)p]).ToArray(), (XElement?[])s.Markup.Clone()))];

        public void Put(Stylesheet styles)
        {
            Fill(styles.slicerStyles, OfSlicers);
            Fill(styles.timelineStyles, OfTimelines);
            styles.tableStyles.Clear();
            styles.tableStyles.AddRange(Tables);
            styles.deletedSlicerStyles.Clear();
            styles.deletedSlicerStyles.AddRange(Deleted);
            (styles.DefaultSlicerStyle, styles.DefaultTimelineStyle, styles.slicerStylesChanged) = (Default, DefaultTimeline, Changed);
            styles.ShareSlicerStyles();

            void Fill(List<SlicerStyle> list, (SlicerStyle Style, bool Changed, DifferentialFormat?[] Formats, XElement?[] Markup)[] kept)
            {
                list.ForEach(s => s.Owner = null);
                list.Clear();
                foreach (var (style, changed, formats, markup) in kept)
                {
                    (style.Owner, style.Changed) = (styles, changed);
                    for (var p = 0; p < formats.Length; p++)
                        (style[(SlicerStylePart)p], style.Markup[p]) = (formats[p], markup[p]);
                    list.Add(style);
                }
            }
        }
    }

    sealed class SlicerStylesChange(Stylesheet styles) : Cells.Change
    {
        KeptSlicerStyles kept = KeptSlicerStyles.Take(styles);

        public override void Exchange()
        {
            var had = KeptSlicerStyles.Take(styles);
            kept.Put(styles);
            kept = had;
            styles.Version++;
        }
    }

    /// <summary>The styles of slicers are about to change.</summary>
    void KeepSlicerStyles()
    {
        Journal?.Add(new SlicerStylesChange(this));
        slicerStylesChanged = true;
        Version++;
    }

    /// <summary>The formats of the whole and of the header are those of the table style of the name too.</summary>
    void ShareSlicerStyles()
    {
        foreach (var style in slicerStyles.Concat(timelineStyles))
        {
            if (tableStyles.Find(t => string.Equals(t.Name, style.Name, StringComparison.OrdinalIgnoreCase)) is { } table)
                (table[TableStylePart.WholeTable], table[TableStylePart.HeaderRow]) = (style[SlicerStylePart.Whole], style[SlicerStylePart.Header]);
        }
    }

    /// <summary>Adds a style for slicers or for timelines, a copy of another one or without any format.</summary>
    internal SlicerStyle AddSlicerStyle(string name, SlicerStyle? from, bool timeline)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (from != null && from.ForTimelines != timeline)
            throw new ArgumentException("A style for slicers has other parts than one for timelines.", nameof(from));
        if (TableStyle(name) != null || SlicerStyle(name) != null || TimelineStyle(name) != null)
            throw new InvalidOperationException($"The workbook has a style {name} already.");
        KeepSlicerStyles();
        var style = new SlicerStyle(name, timeline) { Owner = this, Changed = true };
        for (var p = 0; from != null && p < Slicers.SlicerStyle.PartCount; p++)
        {
            if (from[(SlicerStylePart)p] is { } format)
                (style[(SlicerStylePart)p], style.Markup[p]) = (format, from.Markup[p] is { } known ? new XElement(known) : DifferentialMarkup(Changes(format, this)));
        }
        var list = timeline ? timelineStyles : slicerStyles;
        list.Add(style);
        list.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
        tableStyles.Add(new TableStyle(name).Offered(false, false));
        ShareSlicerStyles();
        return style;
    }

    /// <summary>Makes a style that is offered for nothing yet one of slicers or of timelines, with what it says of the whole and of the header.</summary>
    internal SlicerStyle TurnTableStyle(TableStyle from, bool timeline)
    {
        KeepTableStyles();
        KeepSlicerStyles();
        var style = new SlicerStyle(from.Name, timeline) { Owner = this, Changed = true };
        foreach (var (part, other) in new[] { (SlicerStylePart.Whole, TableStylePart.WholeTable), (SlicerStylePart.Header, TableStylePart.HeaderRow) })
        {
            if (from[other] is { } format)
                (style[part], style.Markup[(int)part]) = (format, DifferentialMarkup(Changes(format, this)));
        }
        var list = timeline ? timelineStyles : slicerStyles;
        list.Add(style);
        list.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
        from.Owner = null;
        tableStyles.Remove(from);
        tableStyles.Add(new TableStyle(from.Name).Offered(false, false));
        ShareSlicerStyles();
        return style;
    }

    /// <summary>Makes a style of slicers or timelines that is offered for them no more one of tables, with what it says of the whole and of the header.</summary>
    internal TableStyle TurnSlicerStyle(SlicerStyle from)
    {
        KeepTableStyles();
        KeepSlicerStyles();
        (from.ForTimelines ? timelineStyles : slicerStyles).Remove(from);
        tableStyles.RemoveAll(t => string.Equals(t.Name, from.Name, StringComparison.OrdinalIgnoreCase));
        from.Owner = null;
        var style = new TableStyle(from.Name) { Owner = this, Changed = true }.Offered(false, false);
        foreach (var (part, other) in new[] { (SlicerStylePart.Whole, TableStylePart.WholeTable), (SlicerStylePart.Header, TableStylePart.HeaderRow) })
        {
            if (from.Markup[(int)part] is { } markup)
                Set(style, other, new XElement(markup));
        }
        tableStyles.Add(style);
        return style;
    }

    XElement DifferentialMarkup(FormatChange look) => XElement.Parse($"<dxf xmlns=\"{Main}\">{Differential(look, this)}</dxf>");

    internal void Format(SlicerStyle style, SlicerStylePart part, FormatChange? look)
    {
        if (look == null ? style[part] == null : look.Parts == FormatParts.None)
            return;
        KeepSlicerStyles();
        var markup = look == null ? null : DifferentialMarkup(style[part] is { } before ? After(Changes(before, this), look) : look);
        (style[part], style.Markup[(int)part], style.Changed) = (markup == null ? null : ReadDifferential(markup), markup, true);
        ShareSlicerStyles();
    }

    /// <summary>Two changes as one: what the later one leaves out is as the earlier one says.</summary>
    static FormatChange After(FormatChange first, FormatChange then) => new()
    {
        NumberFormat = then.NumberFormat ?? first.NumberFormat,
        FontName = then.FontName ?? (then.FontScheme == null ? first.FontName : null),
        FontScheme = then.FontScheme ?? (then.FontName == null ? first.FontScheme : null),
        FontSize = then.FontSize ?? first.FontSize,
        Bold = then.Bold ?? first.Bold,
        Italic = then.Italic ?? first.Italic,
        Strike = then.Strike ?? first.Strike,
        Underline = then.Underline ?? first.Underline,
        VerticalAlign = then.VerticalAlign ?? first.VerticalAlign,
        FontColor = then.FontColor ?? first.FontColor,
        Fill = then.Fill ?? first.Fill,
        Border = then.Border ?? first.Border,
        Horizontal = then.Horizontal ?? first.Horizontal,
        Vertical = then.Vertical ?? first.Vertical,
        WrapText = then.WrapText ?? first.WrapText,
        ShrinkToFit = then.ShrinkToFit ?? first.ShrinkToFit,
        Indent = then.Indent ?? first.Indent,
        TextRotation = then.TextRotation ?? first.TextRotation,
        ReadingOrder = then.ReadingOrder ?? first.ReadingOrder,
        JustifyLastLine = then.JustifyLastLine ?? first.JustifyLastLine,
        Locked = then.Locked ?? first.Locked,
        FormulaHidden = then.FormulaHidden ?? first.FormulaHidden,
    };

    /// <summary>Deletes a style; where it was the one of new slicers, that is Excel's again.</summary>
    internal void RemoveSlicerStyle(SlicerStyle style)
    {
        KeepSlicerStyles();
        (style.ForTimelines ? timelineStyles : slicerStyles).Remove(style);
        tableStyles.RemoveAll(t => string.Equals(t.Name, style.Name, StringComparison.OrdinalIgnoreCase));
        deletedSlicerStyles.Add(style.Name);
        style.Owner = null;
        if (string.Equals(style.Name, DefaultSlicerStyle, StringComparison.OrdinalIgnoreCase))
            DefaultSlicerStyle = Slicers.SlicerStyle.Usual;
        if (string.Equals(style.Name, DefaultTimelineStyle, StringComparison.OrdinalIgnoreCase))
            DefaultTimelineStyle = Slicers.SlicerStyle.UsualTimeline;
    }

    internal void SetDefaultSlicerStyle(string name, bool timeline)
    {
        KeepSlicerStyles();
        if (timeline)
            DefaultTimelineStyle = name;
        else
            DefaultSlicerStyle = name;
    }

    // ---------------------------------------------------------------- the part

    const string SlicerFormatsUri = "{46F421CA-312F-682f-3DD2-61675219B42D}", SlicerStylesUri = "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}",
        TimelineFormatsUri = "{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}", TimelineStylesUri = "{9260A510-F301-46a8-8635-F512D64BE5F5}";

    /// <summary>The parts of slicers and of timelines in the order files list them.</summary>
    static readonly SlicerStylePart[] filedParts =
    [
        SlicerStylePart.UnselectedItemWithData, SlicerStylePart.UnselectedItemWithNoData, SlicerStylePart.SelectedItemWithData, SlicerStylePart.SelectedItemWithNoData,
        SlicerStylePart.HoveredUnselectedItemWithData, SlicerStylePart.HoveredSelectedItemWithData, SlicerStylePart.HoveredUnselectedItemWithNoData, SlicerStylePart.HoveredSelectedItemWithNoData,
        SlicerStylePart.SelectionLabel, SlicerStylePart.TimeLevel, SlicerStylePart.PeriodLabel1, SlicerStylePart.PeriodLabel2,
        SlicerStylePart.SelectedTimeBlock, SlicerStylePart.UnselectedTimeBlock, SlicerStylePart.SelectedTimeBlockSpace,
    ];

    /// <summary>
    /// The styles part with the styles of slicers and timelines as they are now, as Excel writes them: a table style of
    /// each name that is offered neither for tables nor for pivot tables, with the formats of the whole and of the header;
    /// and in the extensions the formats of the other parts, and the styles that name them.
    /// </summary>
    byte[] WithSlicerStyles(byte[] part)
    {
        using var stream = new MemoryStream(part, false);
        var document = XDocument.Load(stream);
        var root = document.Root!;
        var main = root.Name.Namespace;
        XElement List(string name, params string[] before)
        {
            if (Child(root, name) is { } known)
                return known;
            var made = new XElement(main + name, new XAttribute("count", "0"));
            if (root.Elements().FirstOrDefault(e => before.Contains(e.Name.LocalName)) is { } next)
                next.AddBeforeSelf(made);
            else
                root.Add(made);
            return made;
        }

        var tables = List("tableStyles", "colors", "extLst");
        var formats = List("dxfs", "tableStyles");
        bool Called(XElement element, string name) => string.Equals((string?)element.Attribute("name"), name, StringComparison.OrdinalIgnoreCase);
        tables.Elements().Where(e => deletedSlicerStyles.Exists(name => Called(e, name))).ToList().ForEach(e => e.Remove());
        foreach (var style in slicerStyles.Concat(timelineStyles).Where(s => s.Changed))
        {
            var entry = tables.Elements().FirstOrDefault(e => Called(e, style.Name));
            if (entry == null)
            {
                entry = new XElement(main + "tableStyle", new XAttribute("name", style.Name), new XAttribute("pivot", "0"), new XAttribute("table", "0"), new XAttribute("count", "0"));
                if (tables.Elements().FirstOrDefault(e => string.Compare((string?)e.Attribute("name"), style.Name, StringComparison.OrdinalIgnoreCase) > 0) is { } next)
                    next.AddBeforeSelf(entry);
                else
                    tables.Add(entry);
            }
            entry.Elements().Where(e => (string?)e.Attribute("type") is "wholeTable" or "headerRow").ToList().ForEach(e => e.Remove());
            foreach (var p in new[] { SlicerStylePart.Header, SlicerStylePart.Whole })
            {
                if (style.Markup[(int)p] is not { } markup)
                    continue;
                entry.AddFirst(new XElement(main + "tableStyleElement", new XAttribute("type", Slicers.SlicerStyle.NameOf(p)), new XAttribute("dxfId", Text(formats.Elements().Count()))));
                formats.Add(Into(markup, main));
            }
            entry.SetAttributeValue("count", Text(entry.Elements().Count() + filedParts.Count(p => style.Markup[(int)p] != null)));
        }
        formats.SetAttributeValue("count", Text(formats.Elements().Count()));
        tables.SetAttributeValue("count", Text(tables.Elements().Count()));

        var extensions = Child(root, "extLst");
        if (extensions == null)
            root.Add(extensions = new XElement(main + "extLst"));
        extensions.Elements().Where(e => ((string?)e.Attribute("uri"))?.ToUpperInvariant() is { } uri && new[] { SlicerFormatsUri, SlicerStylesUri, TimelineFormatsUri, TimelineStylesUri }.Any(u => u.ToUpperInvariant() == uri))
            .ToList().ForEach(e => e.Remove());
        extensions.AddFirst(
            Formats(slicerStyles, SlicerMarkup.X14, "x14", SlicerFormatsUri), Styles(slicerStyles, SlicerMarkup.X14, "x14", SlicerStylesUri, "slicerStyle", "defaultSlicerStyle", DefaultSlicerStyle),
            Formats(timelineStyles, SlicerMarkup.X15, "x15", TimelineFormatsUri), Styles(timelineStyles, SlicerMarkup.X15, "x15", TimelineStylesUri, "timelineStyle", "defaultTimelineStyle", DefaultTimelineStyle));
        return PackageParts.Bytes(document);

        static string Text(int number) => number.ToString(CultureInfo.InvariantCulture);

        // The formats stand in the list the last first, as Excel writes them.
        static List<(SlicerStyle Style, SlicerStylePart Part)> Listed(List<SlicerStyle> styles) =>
            [.. styles.SelectMany(s => filedParts.Where(p => s.Markup[(int)p] != null).Select(p => (s, p)))];

        XElement Extension(XNamespace ns, string prefix, string uri, XElement content) => new(main + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + prefix, ns.NamespaceName), content);

        XElement? Formats(List<SlicerStyle> styles, XNamespace ns, string prefix, string uri)
        {
            var listed = Listed(styles);
            listed.Reverse();
            return listed.Count == 0 ? null : Extension(ns, prefix, uri, new XElement(ns + "dxfs", new XAttribute("count", Text(listed.Count)), listed.Select(l => Into(l.Style.Markup[(int)l.Part]!, main))));
        }

        XElement Styles(List<SlicerStyle> styles, XNamespace ns, string prefix, string uri, string name, string attribute, string usual)
        {
            var listed = Listed(styles);
            return Extension(ns, prefix, uri, new XElement(ns + (name + "s"), new XAttribute(attribute, usual), styles.Select(s => new XElement(ns + name, new XAttribute("name", s.Name),
                listed.Exists(l => l.Style == s) ? new XElement(ns + (name + "Elements"), listed.Select((l, i) => (l, Id: listed.Count - 1 - i)).Where(l => l.l.Style == s)
                    .Select(l => new XElement(ns + (name + "Element"), new XAttribute("type", Slicers.SlicerStyle.NameOf(l.l.Part)), new XAttribute("dxfId", Text(l.Id))))) : null))));
        }
    }

    /// <summary>An element with all that stands in it, in the namespace of the part it goes to.</summary>
    static XElement Into(XElement element, XNamespace main) => new(element.Name.NamespaceName is Main or "" ? main + element.Name.LocalName : element.Name,
        element.Attributes().Where(a => !a.IsNamespaceDeclaration), element.Nodes().Select(n => n is XElement child ? Into(child, main) : n));
}

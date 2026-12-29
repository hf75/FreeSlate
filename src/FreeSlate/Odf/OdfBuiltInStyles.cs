using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// The styles LibreOffice has of its own. A text that names one of them without defining it gets it (measured: the styles LibreOffice
/// writes for texts that name each of them), under the very name it has in the program only: "Heading", not "Heading_20_1".
/// </summary>
static class OdfBuiltInStyles
{
    /// <summary>What each says, as "attribute: value" pairs of the paragraphs or frames and of the letters; names without a prefix are of "fo".</summary>
    static readonly Dictionary<(string Family, string Name), (string? Parent, string Look, string Letters)> Known = new()
    {
        [("paragraph", "Text body")] = ("Standard", "margin-top: 0cm; margin-bottom: 0.247cm; line-height: 115%", ""),
        [("paragraph", "Heading")] = ("Standard", "margin-top: 0.423cm; margin-bottom: 0.212cm; keep-with-next: always", "style:font-name: Liberation Sans; font-size: 14pt"),
        [("paragraph", "Heading 1")] = ("Heading", "margin-top: 0.423cm; margin-bottom: 0.212cm", "font-size: 18pt; font-weight: bold"),
        [("paragraph", "Heading 2")] = ("Heading", "margin-top: 0.353cm; margin-bottom: 0.212cm", "font-size: 16pt; font-weight: bold"),
        [("paragraph", "Heading 3")] = ("Heading", "margin-top: 0.247cm; margin-bottom: 0.212cm", "font-size: 14pt; font-weight: bold"),
        [("paragraph", "Heading 4")] = ("Heading", "margin-top: 0.212cm; margin-bottom: 0.212cm", "font-size: 13pt; font-style: italic; font-weight: bold"),
        [("paragraph", "Heading 5")] = ("Heading", "margin-top: 0.212cm; margin-bottom: 0.106cm", "font-size: 12pt; font-weight: bold"),
        [("paragraph", "Heading 6")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.106cm", "font-size: 12pt; font-style: italic; font-weight: bold"),
        [("paragraph", "Heading 7")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.106cm", "font-size: 10pt; font-weight: bold"),
        [("paragraph", "Heading 8")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.106cm", "font-size: 10pt; font-style: italic; font-weight: bold"),
        [("paragraph", "Heading 9")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.106cm", "font-size: 9pt; font-weight: bold"),
        [("paragraph", "Heading 10")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.106cm", "font-size: 9pt; font-weight: bold"),
        [("paragraph", "Title")] = ("Heading", "text-align: center", "font-size: 28pt; font-weight: bold"),
        [("paragraph", "Subtitle")] = ("Heading", "margin-top: 0.106cm; margin-bottom: 0.212cm; text-align: center", "font-size: 18pt"),
        [("paragraph", "Appendix")] = ("Heading", "text-align: center", "font-size: 16pt; font-weight: bold"),
        [("paragraph", "List")] = ("Text body", "", ""),
        [("paragraph", "Marginalia")] = ("Text body", "margin-left: 4.001cm; text-indent: 0cm", ""),
        [("paragraph", "Salutation")] = ("Standard", "", ""),
        [("paragraph", "Signature")] = ("Standard", "", ""),
        [("paragraph", "Index")] = ("Standard", "", ""),
        [("paragraph", "Caption")] = ("Standard", "margin-top: 0.212cm; margin-bottom: 0.212cm", "font-size: 12pt; font-style: italic"),
        [("paragraph", "Illustration")] = ("Caption", "", ""),
        [("paragraph", "Table")] = ("Caption", "", ""),
        [("paragraph", "Text")] = ("Caption", "", ""),
        [("paragraph", "Figure")] = ("Caption", "", ""),
        [("paragraph", "Drawing")] = ("Caption", "", ""),
        [("paragraph", "Footnote")] = ("Standard", "margin-left: 0.6cm; text-indent: -0.6cm", "font-size: 10pt"),
        [("paragraph", "Endnote")] = ("Standard", "margin-left: 0.6cm; text-indent: -0.6cm", "font-size: 10pt"),
        [("paragraph", "Header and Footer")] = ("Standard", "stops: 8.5cm center 17cm right", ""),
        [("paragraph", "Header")] = ("Header and Footer", "stops: 8.5cm center 17cm right", ""),
        [("paragraph", "Footer")] = ("Header and Footer", "stops: 8.5cm center 17cm right", ""),
        [("paragraph", "Addressee")] = ("Standard", "margin-top: 0cm; margin-bottom: 0.106cm", ""),
        [("paragraph", "Sender")] = ("Standard", "margin-top: 0cm; margin-bottom: 0.106cm", ""),
        [("paragraph", "Quotations")] = ("Standard", "margin-left: 1cm; margin-right: 1cm; margin-top: 0cm; margin-bottom: 0.499cm; text-indent: 0cm", ""),
        [("paragraph", "Comment")] = ("Standard", "margin-left: 0.1cm; margin-right: 0.1cm; margin-top: 0.099cm; margin-bottom: 0cm; line-height: 100%; text-indent: 0cm", "font-size: 10pt"),
        [("paragraph", "Frame contents")] = ("Standard", "", ""),
        [("text", "Internet link")] = (null, "", "color: #000080; style:text-underline-style: solid; style:text-underline-width: auto; style:text-underline-color: font-color"),
        [("text", "Footnote anchor")] = (null, "", "style:text-position: super 58%"),
        [("text", "Endnote anchor")] = (null, "", "style:text-position: super 58%"),
        [("text", "Emphasis")] = (null, "", "font-style: italic"),
        [("text", "Placeholder")] = (null, "", "font-variant: small-caps; color: #008080; style:text-underline-style: dotted; style:text-underline-width: auto; style:text-underline-color: font-color"),
        [("text", "Variable")] = (null, "", "font-style: italic"),
        [("text", "Example")] = (null, "", "style:font-name: Liberation Mono"),
        [("text", "Teletype")] = (null, "", "style:font-name: Liberation Mono"),
        [("text", "Citation")] = (null, "", "font-style: italic"),
        [("text", "Rubies")] = (null, "", "font-size: 6pt; style:text-underline-style: none"),
        [("graphic", "Frame")] = (null, "text:anchor-type: paragraph; svg:x: 0cm; svg:y: 0cm; margin-left: 0.201cm; margin-right: 0.201cm; margin-top: 0.201cm; margin-bottom: 0.201cm; style:wrap: parallel; "
            + "style:number-wrapped-paragraphs: no-limit; style:wrap-contour: false; style:vertical-pos: top; style:vertical-rel: paragraph-content; style:horizontal-pos: center; style:horizontal-rel: paragraph-content; "
            + "draw:fill: none; padding: 0.15cm; border: 0.06pt solid #000000", ""),
        [("graphic", "Graphics")] = (null, "text:anchor-type: paragraph; svg:x: 0cm; svg:y: 0cm; style:wrap: dynamic; style:number-wrapped-paragraphs: no-limit; style:wrap-contour: false; style:vertical-pos: top; "
            + "style:vertical-rel: paragraph; style:horizontal-pos: center; style:horizontal-rel: paragraph; draw:fill: none", ""),
        [("graphic", "OLE")] = (null, "text:anchor-type: paragraph; svg:x: 0cm; svg:y: 0cm; style:wrap: dynamic; style:number-wrapped-paragraphs: no-limit; style:wrap-contour: false; style:vertical-pos: top; "
            + "style:vertical-rel: paragraph; style:horizontal-pos: center; style:horizontal-rel: paragraph; draw:fill: none", ""),
        [("graphic", "Formula")] = (null, "text:anchor-type: as-char; svg:y: 0cm; margin-left: 0cm; margin-right: 0cm; style:vertical-pos: middle; style:vertical-rel: text; draw:fill: none", ""),
        [("graphic", "Marginalia")] = (null, "svg:width: 3.5cm; min-height: 0.499cm; text:anchor-type: paragraph; svg:x: 0cm; svg:y: 0cm; style:wrap: parallel; style:number-wrapped-paragraphs: no-limit; "
            + "style:wrap-contour: false; style:vertical-pos: top; style:vertical-rel: paragraph; style:horizontal-pos: left; style:horizontal-rel: paragraph; draw:fill: none", ""),
        [("graphic", "Watermark")] = (null, "text:anchor-type: page; svg:x: 0cm; svg:y: 0cm; style:run-through: background; style:wrap: run-through; style:number-wrapped-paragraphs: no-limit; style:vertical-pos: middle; "
            + "style:vertical-rel: page; style:horizontal-pos: center; style:horizontal-rel: paragraph; draw:fill: none", ""),
        [("graphic", "Labels")] = (null, "text:anchor-type: as-char; svg:y: 0cm; margin-left: 0.201cm; margin-right: 0.201cm; style:vertical-pos: top; style:vertical-rel: baseline; draw:fill: none", ""),
    };

    /// <summary>The common style a frame of a text goes by that has none of its own.</summary>
    public static string? Usual(OdfDocument document, XElement frame)
    {
        if (frame.Name != OdfNs.Draw + "frame")
            return null;
        foreach (var content in frame.Elements())
        {
            switch (content.Name.LocalName)
            {
                case "text-box":
                    return "Frame";
                case "object" or "object-ole":
                    return content.Name.LocalName == "object" && document.Object(content) is { Kind: OdfKind.Formula } ? "Formula" : "OLE";
                case "image":
                    return "Graphics";
            }
        }
        return null;
    }

    static int Level(XElement heading) => OdfUnits.Whole((string?)heading.Attribute(OdfNs.Text + "outline-level")) ?? 1;

    /// <summary>The level of the headings a built-in style is for; null for other styles and those of the file, which say it themselves.</summary>
    public static int? LevelOf(OdfStyle? style) =>
        style is { BuiltIn: true, Family: "paragraph" } && OdfStyles.Decode(style.Name) is ['H', 'e', 'a', 'd', 'i', 'n', 'g', ' ', .. var number] && OdfUnits.Whole(number) is >= 1 and <= 10 and var level ? level : null;

    /// <summary>
    /// The style of a heading that names none: the one the file has for headings of its level, else the built-in one, unless the file has
    /// one of that name (measured with LibreOffice).
    /// </summary>
    public static OdfStyle? Heading(OdfDocument document, XElement heading)
    {
        var level = Level(heading).ToString(CultureInfo.InvariantCulture);
        return document.Styles.Common.LastOrDefault(s => s.Family == "paragraph" && s.Attribute(OdfNs.Style + "default-outline-level") == level) ?? document.Styles.Find("paragraph", "Heading " + level);
    }

    /// <summary>
    /// What the style of paragraphs that name none the file has is called, by what holds them (measured with LibreOffice): notes, headers,
    /// footers and frames have one of their own; null for the text itself and for cells, wherever they stand.
    /// </summary>
    static string? Place(XElement paragraph)
    {
        foreach (var holder in paragraph.Ancestors())
        {
            var (space, name) = (holder.Name.Namespace, holder.Name.LocalName);
            if (space == OdfNs.Office || space == OdfNs.Table && name is "table-cell" or "covered-table-cell")
                return null;
            if (holder.Name == OdfNs.Text + "note-body")
                return (string?)holder.Parent?.Attribute(OdfNs.Text + "note-class") == "endnote" ? "Endnote" : "Footnote";
            // The words of a shape are read apart from it: they stand in an element without a namespace then.
            if (space == OdfNs.Draw || space == XNamespace.None)
                return "Frame contents";
            if (space == OdfNs.Style || space == OdfNs.Loext)
                return name.StartsWith("header", StringComparison.Ordinal) ? "Header" : name.StartsWith("footer", StringComparison.Ordinal) ? "Footer" : null;
        }
        return null;
    }

    /// <summary>The style a paragraph has where it names none the file has, and which one of its own stands on that names none; null for the standard one.</summary>
    public static OdfStyle? Placed(OdfDocument document, XElement paragraph) => Place(paragraph) is { } name ? Shown(document.Styles, "paragraph", name) : null;

    /// <summary>The common style people see under a name: the file's or, once the styles are complete, the built-in one.</summary>
    static OdfStyle? Shown(OdfStyles styles, string family, string name) => styles.Common.FirstOrDefault(s => s.Family == family && s.Display == name);

    /// <summary>How links look that name no style the file has (measured with LibreOffice); null for those that lead nowhere, which look as the text around them.</summary>
    public static OdfStyle? Linked(OdfDocument document) => Shown(document.Styles, "text", "Internet link");

    /// <summary>How the sign of a note looks in the text where the settings of the notes name no style the file has: raised (measured with LibreOffice).</summary>
    /// <param name="kind">"footnote" or "endnote".</param>
    public static OdfStyle? Sign(OdfDocument document, string kind) => Shown(document.Styles, "text", kind == "endnote" ? "Endnote anchor" : "Footnote anchor");

    /// <summary>The style of lists that name none the file has (measured with LibreOffice): the same sign on all ten levels, half an inch and a quarter for each from the edge.</summary>
    public static XElement List()
    {
        static string At(int level) => (18 * level).ToString(CultureInfo.InvariantCulture) + "pt";
        return new XElement(OdfNs.Text + "list-style", Enumerable.Range(1, 10).Select(level => new XElement(OdfNs.Text + "list-level-style-bullet",
            new XAttribute(OdfNs.Text + "level", level), new XAttribute(OdfNs.Text + "bullet-char", "\u2022"),
            new XElement(OdfNs.Style + "list-level-properties", new XAttribute(OdfNs.Text + "list-level-position-and-space-mode", "label-alignment"),
                new XElement(OdfNs.Style + "list-level-label-alignment", new XAttribute(OdfNs.Text + "label-followed-by", "listtab"), new XAttribute(OdfNs.Text + "list-tab-stop-position", At(level + 1)),
                    new XAttribute(OdfNs.Fo + "text-indent", "-18pt"), new XAttribute(OdfNs.Fo + "margin-left", At(level + 1)))),
            new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Style + "font-name", "OpenSymbol")))));
    }

    /// <summary>Adds those a text names and does not define to its styles.</summary>
    public static void Complete(OdfDocument document)
    {
        var styles = document.Styles;
        // Those people see under other names than the file has for them ("Frame_20_contents") are there too.
        void Need(string family, string? name)
        {
            if (name != null && Shown(styles, family, name) == null)
                Add(styles, family, name);
        }
        void Name(string? family, string? name)
        {
            if (family is not ("paragraph" or "text" or "graphic") || name is not { Length: > 0 } || !Known.ContainsKey((family, name))
                || styles.Find(family, name) != null || styles.Find(family, name, ofMaster: true) != null)
                return;
            Add(styles, family, name);
        }
        // Common styles are built on none of these where the file has no part of its master pages (measured with LibreOffice).
        var masters = document.Roots.Any(r => r.Descendants(OdfNs.Office + "master-styles").Any());
        foreach (var root in document.Roots)
        {
            foreach (var element in root.Descendants())
            {
                if (element.Name == OdfNs.Style + "style" && (masters || element.Parent?.Name == OdfNs.Office + "automatic-styles"))
                    Name((string?)element.Attribute(OdfNs.Style + "family"), (string?)element.Attribute(OdfNs.Style + "parent-style-name"));
                else if (element.Name.Namespace == OdfNs.Text)
                {
                    if (element.Attribute(OdfNs.Text + "style-name") is { } said)
                        Name(element.Name.LocalName switch { "p" or "h" => "paragraph", "span" or "a" => "text", _ => null }, said.Value);
                    else if (element.Name.LocalName == "h" && Heading(document, element) == null && "Heading " + Level(element).ToString(CultureInfo.InvariantCulture) is var heading
                        && !styles.Common.Any(s => s.Family == "paragraph" && s.Display == heading))
                        Name("paragraph", heading);
                    var named = (string?)element.Attribute(OdfNs.Text + "style-name");
                    switch (element.Name.LocalName)
                    {
                        case "p" or "h" when (named != null || element.Name.LocalName == "p") && (styles.Find("paragraph", named) ?? styles.Find("paragraph", named, ofMaster: true)) is var own
                            && (own == null || own.Automatic && (own.Parent == null || styles.Find("paragraph", own.Parent) is not { Automatic: false })):
                            Need("paragraph", Place(element));
                            break;
                        case "a" when styles.Find("text", named) == null && styles.Find("text", named, ofMaster: true) == null:
                            Need("text", "Internet link");
                            break;
                        case "note":
                            Need("text", (string?)element.Attribute(OdfNs.Text + "note-class") == "endnote" ? "Endnote anchor" : "Footnote anchor");
                            break;
                    }
                }
                else if (element.Name.Namespace == OdfNs.Draw && (string?)element.Attribute(OdfNs.Draw + "style-name") is var drawn && (drawn != null || element.Name.LocalName == "frame"))
                {
                    Name("graphic", drawn);
                    if (element.Name.LocalName != "frame")
                        continue;
                    var own = drawn == null ? null : styles.Find("graphic", drawn) ?? styles.Find("graphic", drawn, ofMaster: true);
                    if (own == null)
                        Name("graphic", Usual(document, element));
                    else if (own is { Automatic: true, Parent: { } parent } && styles.Find("graphic", parent, own.Master) is not { Automatic: false })
                        Name("graphic", own.Instead = Usual(document, element));
                }
            }
        }
    }

    /// <summary>Adds one with those it is built on; one of these the file defines under the name people see is taken as it is there.</summary>
    static string Add(OdfStyles styles, string family, string name)
    {
        var (parent, look, letters) = Known[(family, name)];
        var below = parent == null ? null : styles.Common.FirstOrDefault(s => s.Family == family && s.Display == parent)?.Name ?? (Known.ContainsKey((family, parent)) ? Add(styles, family, parent) : null);
        styles.Include(new OdfStyle(name, family, new XElement(OdfNs.Style + "style", new XAttribute(OdfNs.Style + "name", name), new XAttribute(OdfNs.Style + "family", family),
            below != null ? new XAttribute(OdfNs.Style + "parent-style-name", below) : null, Said(family, look), Said("text", letters)), automatic: false, master: false) { BuiltIn = true });
        return name;
    }

    /// <summary>An element of properties from its short form.</summary>
    static XElement? Said(string kind, string look)
    {
        if (look.Length == 0)
            return null;
        var result = new XElement(OdfNs.Style + (kind + "-properties"));
        foreach (var pair in look.Split("; "))
        {
            var at = pair.IndexOf(": ", StringComparison.Ordinal);
            var (name, value) = (pair[..at], pair[(at + 2)..]);
            if (name == "stops")
            {
                var stops = value.Split(' ');
                result.Add(new XElement(OdfNs.Style + "tab-stops", Enumerable.Range(0, stops.Length / 2).Select(i =>
                    new XElement(OdfNs.Style + "tab-stop", new XAttribute(OdfNs.Style + "position", stops[2 * i]), new XAttribute(OdfNs.Style + "type", stops[2 * i + 1])))));
                continue;
            }
            var colon = name.IndexOf(':', StringComparison.Ordinal);
            var space = colon < 0 ? OdfNs.Fo : name[..colon] switch { "style" => OdfNs.Style, "text" => OdfNs.Text, "svg" => OdfNs.Svg, "draw" => OdfNs.Draw, _ => OdfNs.Fo };
            var local = name[(colon + 1)..];
            result.Add(new XAttribute(space + local, value));
            // What sizes, weights and slants are said of letters holds for those of all scripts.
            if (local is "font-size" or "font-weight" or "font-style")
                result.Add(new XAttribute(OdfNs.Style + (local + "-asian"), value), new XAttribute(OdfNs.Style + (local + "-complex"), value));
        }
        return result;
    }
}

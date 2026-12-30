using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// Styles: what they come to, whatever they are called; what of them was changed; and what comes new to the file, by names of its own.
sealed partial class OdfMerge
{
    /// <summary>What an attribute names: a style of a family, a definition shapes are painted with, a list, a data style, a page style or its layout, a change, an entry of the package, a font.</summary>
    internal const string Look = "s:", Paint = "p:", Listed = "list", Data = "data", Master = "master", Layout = "layout", Slide = "slide", Region = "change", Linked = "link", Face = "font";

    internal static (string Kind, string Family)? Reference(XElement e, XName attribute)
    {
        if (attribute == OdtWriter.Paged || attribute == OdtWriter.Followed)
            return (Master, "");
        var (space, name, on) = (attribute.Namespace, attribute.LocalName, e.Name.LocalName);
        if (space == OdfNs.Text)
        {
            return name switch
            {
                "style-name" => on switch
                {
                    "p" or "h" or "index-title-template" or "index-source-style" => (Look, "paragraph"),
                    "list" => (Listed, ""),
                    "section" or "index-title" or "table-of-content" or "illustration-index" or "table-index" or "object-index" or "user-index" or "alphabetical-index" or "bibliography" => (Look, "section"),
                    "ruby" => (Look, "ruby"),
                    _ => (Look, on.EndsWith("-entry-template", StringComparison.Ordinal) ? "paragraph" : "text"),
                },
                "visited-style-name" or "citation-style-name" or "citation-body-style-name" or "main-entry-style-name" => (Look, "text"),
                "default-style-name" or "cond-style-name" => (Look, "paragraph"),
                "style-override" => (Listed, ""),
                "change-id" => (Region, ""),
                "master-page-name" => (Master, ""),
                _ => null,
            };
        }
        if (space == OdfNs.Style)
        {
            var family = (string?)e.Attribute(Style("family")) ?? "";
            return name switch
            {
                "parent-style-name" => (Look, family),
                "next-style-name" => on == "master-page" ? (Master, "") : (Look, family),
                "list-style-name" => (Listed, ""),
                "data-style-name" or "percentage-data-style-name" => (Data, ""),
                "master-page-name" => (Master, ""),
                "page-layout-name" => (Layout, ""),
                "register-truth-ref-style-name" => (Look, "paragraph"),
                "leader-text-style" or "style-name" => (Look, "text"),
                "apply-style-name" => e.Parent?.Name == Style("style") ? (Look, (string?)e.Parent.Attribute(Style("family")) ?? "") : (Data, ""),
                "font-name" or "font-name-asian" or "font-name-complex" => (Face, ""),
                _ => null,
            };
        }
        if (space == OdfNs.Draw)
        {
            return name switch
            {
                "style-name" => (Look, on is "page" or "master-page" or "notes" or "handout-master" ? "drawing-page" : "graphic"),
                "text-style-name" => (Look, "paragraph"),
                "fill-gradient-name" => (Paint, "gradient"),
                "fill-hatch-name" => (Paint, "hatch"),
                "fill-image-name" => (Paint, "fill-image"),
                "opacity-name" => (Paint, "opacity"),
                "stroke-dash" => (Paint, "stroke-dash"),
                "marker-start" or "marker-end" => (Paint, "marker"),
                "master-page-name" => (Master, ""),
                _ => null,
            };
        }
        if (space == OdfNs.Table)
        {
            return name switch
            {
                "style-name" => (Look, on is "table" or "table-column" or "table-row" ? on : on == "background" ? "table" : "table-cell"),
                "default-cell-style-name" => (Look, "table-cell"),
                _ => null,
            };
        }
        if (space == OdfNs.Presentation)
            return name switch { "style-name" => (Look, "presentation"), "presentation-page-layout-name" => (Slide, ""), _ => null };
        if (attribute == Calcext("apply-style-name") || attribute == Calcext("style") && on == "date-is")
            return (Look, "table-cell");
        if (attribute == OdfNs.Loext + "marker-style-name")
            return (Look, "text");
        return attribute == OdfNs.XLink + "href" ? (Linked, "") : attribute == OdfNs.Chart + "style-name" ? (Look, "chart") : null;
    }

    static readonly HashSet<string> Paints = ["gradient", "hatch", "fill-image", "marker", "opacity", "stroke-dash"];

    /// <summary>What tells that a common style is for the signs of notes or the labels of a list, and no style of the document.</summary>
    static readonly XName Sign = Docx.Wml.Own + "sign";

    /// <summary>Whether an attribute only says what a thing is called or where it stands among others; so do the notes of our own but one: that a rule of a conditional format does not stop the others.</summary>
    static bool Passed(XElement e, XName attribute) => attribute.Namespace == Docx.Wml.Own && attribute.LocalName != "stop" || attribute.Namespace == XNamespace.Xmlns || attribute == OdfNs.Xml + "id" || attribute == Text("id") || attribute == Draw("id")
        || attribute == Style("name") || attribute == Draw("z-index") || attribute == Draw("display-name") || attribute == Text("continue-list")
        || attribute == Text("ref-name") && e.Name == Text("sequence") || attribute == Draw("name") && e.Name.Namespace == OdfNs.Draw && Paints.Contains(e.Name.LocalName)
        || attribute == Table("name") && e.Name == Table("table") || attribute == Text("name") && e.Name == Text("section")
        || attribute.Namespace == OdfNs.XLink && attribute.LocalName is "type" or "show" or "actuate"
        || attribute == Calcext("id")
        // The line above the notes is as long as it is in Office: what that is of the page's width goes with that.
        || attribute == Style("rel-width") && e.Name == Style("footnote-sep");

    /// <summary>What an attribute comes to in a document, by whatever name it says it.</summary>
    string Meaning(Side side, XElement e, XAttribute attribute, bool master)
    {
        if (attribute.Name == Draw("start-shape") || attribute.Name == Draw("end-shape"))
            return (string?)side.Ids.GetValueOrDefault(attribute.Value)?.Attribute(OdfMarks.Number) ?? "?";
        if (Reference(e, attribute.Name) is not var (kind, family) || attribute.Value.Length == 0)
            return attribute.Value;
        return Means(side, kind, family, attribute.Value, master);
    }

    string Means(Side side, string kind, string family, string value, bool master)
    {
        switch (kind)
        {
            case Look:
                return LookOf(side, family, value, master);
            case Listed:
                return side.Looks.List(value, master) is { } list ? "=" + IdentityOf(list, side) : value;
            case Data:
                return side.Looks.Data(value, master) is { } data ? Canon(data, side, master) : value;
            case Paint:
                return side.Looks.Paint(family, value) is { } paint ? Canon(paint, side, master: true) : value;
            case Master:
                return PageOf(side, value);
            case Layout:
                return side.Looks.PageLayouts.TryGetValue(value, out var layout) ? Canon(layout, side, master: true) : value;
            case Region:
                return side.Called.GetValueOrDefault(value) ?? value;
            case Linked:
                return EntryOf(value, side) is { } entry ? "=" + ContentOf(entry, side) : value;
            case Face:
                return side.Looks.Fonts.TryGetValue(value, out var font) ? font.Family : value;
            default:
                return value;
        }
    }

    /// <summary>What a style that is named comes to: a common one is itself, an automatic one all that it says.</summary>
    string LookOf(Side side, string family, string? name, bool master) => string.IsNullOrEmpty(name) ? "" : side.Looks.Find(family, name, master) is not { } style ? "?" + name
        : style.Automatic ? Canon(style.Element, side, master) : "=" + IdentityOf(style.Element, side);

    /// <summary>What a common style or a list is called in the file; what is new there by a name no file has.</summary>
    string IdentityOf(XElement style, Side side)
    {
        var name = (string?)style.Attribute(Style("name")) ?? "";
        return side == original ? name : (string?)style.Attribute(OdfMarks.Called) is { Length: > 0 } called ? called
            // Lists of slides are automatic styles, whose names mean nothing.
            : "\u0001" + (style.Name == Text("list-style") && style.Parent?.Name == Office("automatic-styles") ? Canon(style, side, master: false) : name);
    }

    /// <summary>The page style of the file one of the documents written stands for.</summary>
    string PageOf(Side side, string name)
    {
        if (side == original || side.Looks.MasterPage(name) is not { } page)
            return name;
        if (side == after && split.Contains(name))
            return "\u0002" + name;
        return ((string?)page.Attribute(OdfMarks.Masters) ?? (string?)page.Attribute(OdfMarks.Called)) is { Length: > 0 } called ? called : "\u0001" + name;
    }

    /// <summary>The page styles of the document as it is now that are no longer the ones of the file they were made of, for others still are.</summary>
    readonly HashSet<string> split = new(StringComparer.Ordinal);

    readonly Dictionary<(Side, string), string> contents = [];

    /// <summary>What tells what an entry of a package holds, or all of a folder.</summary>
    string ContentOf(string entry, Side side)
    {
        if (contents.TryGetValue((side, entry), out var known))
            return known;
        if (side.Package.Exists(entry))
            return contents[(side, entry)] = Mark(side.Package.Read(entry));
        var folder = entry.TrimEnd('/') + "/";
        return contents[(side, entry)] = Mark(string.Join('|', side.Package.Names.Where(n => n.StartsWith(folder, StringComparison.Ordinal)).Order(StringComparer.Ordinal).Select(n => n[folder.Length..] + "=" + Mark(side.Package.Read(n)))));
    }

    readonly Dictionary<(XElement, bool), string> canons = [];

    /// <summary>An element with all that is in it, as a text that is the same for all that come to the same.</summary>
    string Canon(XElement e, Side side, bool master)
    {
        var known = e.Name == Style("style") || e.Name.Namespace == OdfNs.Number || e.Name == Style("page-layout") || e.Name == Text("list-style");
        if (known && canons.TryGetValue((e, master), out var said))
            return said;
        var to = new StringBuilder();
        Write(e);
        said = to.ToString();
        if (known && side != original)
            canons[(e, master)] = said;
        return said;

        void Write(XElement one)
        {
            to.Append('<').Append(one.Name.LocalName);
            foreach (var attribute in one.Attributes().Where(a => !a.IsNamespaceDeclaration && !Passed(one, a.Name)).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).ThenBy(a => a.Name.NamespaceName, StringComparer.Ordinal))
                to.Append(' ').Append(attribute.Name.LocalName).Append('=').Append(Meaning(side, one, attribute, master));
            to.Append('>');
            foreach (var node in one.Nodes())
            {
                if (node is XElement inner)
                    Write(inner);
                else if (node is XText text)
                    to.Append(text.Value);
            }
            to.Append("</>");
        }
    }

    // What was changed.

    /// <summary>The properties a program says in one word for all four sides.</summary>
    static readonly XName[] Sided = [Fo("margin"), Fo("padding"), Fo("border"), Style("border-line-width")];

    static readonly HashSet<string> Undivided = ["tab-stops", "columns", "background-image", "drop-cap", "footnote-sep"];

    /// <summary>Carries over into an element of the file what differs between the two that were written of it.</summary>
    /// <param name="but">Attributes that are not to be held against each other.</param>
    void Carry(XElement to, XElement? was, XElement now, bool master, Func<XName, bool>? but = null)
    {
        (was, now) = (was != null ? Sides(was) : null, Sides(now));
        if (tells != null && was != null)
        {
            // What names cells counts from a cell of its own: with another one all of it is said anew. The sheet has its name already.
            foreach (var based in now.Attributes().Where(a => a.Name.LocalName == "base-cell-address").ToList())
            {
                static string Cell(string? address) => address?[(address.LastIndexOf('.') + 1)..].Replace("$", "", StringComparison.Ordinal) ?? "";
                var naming = now.Attributes().Where(a => a.Value.Contains('[') && !Passed(now, a.Name)).ToList();
                if (Cell((string?)was.Attribute(based.Name)) != Cell(based.Value) || naming.Exists(a => (string?)was.Attribute(a.Name) != a.Value))
                {
                    foreach (var said in naming.Append(based))
                        to.SetAttributeValue(said.Name, Translated(now, said, master));
                }
                var kept = but;
                but = name => name == based.Name || kept?.Invoke(name) == true;
            }
        }
        // A color that was left to the program is given now, though both call the same one: it is to be said.
        var free = Style("use-window-font-color");
        var given = (string?)was?.Attribute(free) == "true" && (string?)now.Attribute(free) != "true";
        foreach (var name in (was?.Attributes() ?? []).Concat(now.Attributes()).Select(a => a.Name).Distinct().ToList())
        {
            if (Passed(now, name) || but?.Invoke(name) == true)
                continue;
            var (first, second) = (was?.Attribute(name), now.Attribute(name));
            if (first != null && second != null && !(given && name == Fo("color")) && Meaning(before, was!, first, master) == Meaning(after, now, second, master))
                continue;
            if (second == null)
                Unsay(to, name);
            else
                Say(to, name, first?.Value, Translated(now, second, master));
        }
        var (olds, news, owns) = (Keyed(was), Keyed(now), Keyed(to));
        foreach (var key in olds.Keys.Concat(news.Keys).Distinct().ToList())
        {
            var (first, second, own) = (olds.GetValueOrDefault(key), news.GetValueOrDefault(key), owns.GetValueOrDefault(key));
            if (first != null && second != null && Canon(first, before, master) == Canon(second, after, master))
                continue;
            if (second == null)
            {
                if (own != null && (Undivided.Contains(own.Name.LocalName) || !own.Name.LocalName.EndsWith("-properties", StringComparison.Ordinal)))
                    own.Remove();
                else if (own != null)
                    Carry(own, first, new XElement(first!.Name), master);
            }
            else if (own == null && first != null && second.Name.LocalName.EndsWith("-properties", StringComparison.Ordinal))
            {
                // The file says nothing of it at the piece itself: it is to say no more than what was changed.
                var group = new XElement(second.Name);
                Carry(group, first, second, master);
                if (group.HasAttributes || group.HasElements)
                    Join(to, group);
            }
            else if (own == null || Undivided.Contains(second.Name.LocalName))
            {
                own?.Remove();
                Join(to, Import(second, master));
            }
            else
                Carry(own, first, second, master);
        }
        if (was != null && !was.HasElements && !now.HasElements && was.Value != now.Value)
            to.Value = now.Value;
    }

    /// <summary>A group of properties with what it says of all four sides said of each; itself where it says nothing so.</summary>
    static XElement Sides(XElement properties)
    {
        if (!Array.Exists(Sided, s => properties.Attribute(s) != null))
            return properties;
        var made = new XElement(properties);
        if (properties.Parent is { } parent)
            made = new XElement(parent.Name, parent.Attributes(), made).Elements().First();
        foreach (var name in Sided)
            Spread(made, name.Namespace + (name.LocalName + "-top"));
        return made;
    }

    static Dictionary<string, XElement> Keyed(XElement? holder)
    {
        var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var e in holder?.Elements() ?? [])
        {
            var key = e.Name + "|" + ((string?)e.Attribute(Text("level")) ?? (string?)e.Attribute(Style("condition")) ?? "");
            for (var i = 0; !result.TryAdd(i == 0 ? key : key + "|" + Say(i), e); i++)
            {
            }
        }
        return result;
    }

    /// <summary>Puts a group of properties into a style where the standard has it: those of its kind, those of paragraphs, those of letters, its conditions.</summary>
    static void Join(XElement to, XElement part)
    {
        static int Rank(XElement e) => e.Name == Style("paragraph-properties") ? 1 : e.Name == Style("text-properties") ? 2 : e.Name == Style("map") ? 3 : 0;
        if (to.Name == Style("style") || to.Name == Style("default-style"))
        {
            if (to.Elements().FirstOrDefault(e => Rank(e) > Rank(part)) is { } next)
            {
                next.AddBeforeSelf(part);
                return;
            }
        }
        to.Add(part);
    }

    /// <summary>Says a property, in the place of all others that say the same in another way.</summary>
    /// <param name="was">What was written of it before: a length the file says otherwise is changed by as much.</param>
    void Say(XElement to, XName name, string? was, string now)
    {
        Spread(to, name);
        if (tells == null && was != null && (string?)to.Attribute(name) is { } own && OdfUnits.Points(own) is { } there && OdfUnits.Points(was) is { } first && OdfUnits.Points(now) is { } second && Math.Abs(there - first) > 0.5)
            now = OdfUnits.PointText(there + second - first);
        foreach (var rival in Rivals(name))
            to.Attribute(rival)?.Remove();
        var colored = name.LocalName switch { "color" => "char-complex-color", "fill-color" => "fill-complex-color", "stroke-color" => "stroke-complex-color", "background-color" => "background-complex-color", _ => null };
        if (colored != null)
            to.Elements(OdfNs.Loext + colored).Remove();
        to.SetAttributeValue(name, now);
        // One that a program chooses itself is seen through wholly in LibreOffice, and so would be the color in its place.
        if (name == Fo("color") && (string?)to.Attribute(OdfNs.Loext + "opacity") is null or "0%" && Opaque)
            to.SetAttributeValue(OdfNs.Loext + "opacity", "100%");
    }

    /// <summary>Whether the file says how much of the letters' colors is seen.</summary>
    bool Opaque => opaque ??= new[] { original.Styles, original.Content }.Any(root => root.Descendants(Style("text-properties")).Any(t => t.Attribute(OdfNs.Loext + "opacity") != null));
    bool? opaque;

    static void Unsay(XElement to, XName name)
    {
        Spread(to, name);
        to.Attribute(name)?.Remove();
    }

    /// <summary>A word for all four sides becomes one for each, where one of them is to be another.</summary>
    static void Spread(XElement to, XName name)
    {
        if (Array.Find(Sided, s => s.Namespace == name.Namespace && name.LocalName.StartsWith(s.LocalName + "-", StringComparison.Ordinal)) is not { } all || to.Attribute(all) is not { } said)
            return;
        said.Remove();
        foreach (var side in new[] { "-top", "-left", "-bottom", "-right" })
        {
            if (to.Attribute(all.Namespace + (all.LocalName + side)) == null)
                to.SetAttributeValue(all.Namespace + (all.LocalName + side), said.Value);
        }
    }

    static IEnumerable<XName> Rivals(XName name)
    {
        var word = name.LocalName;
        var script = word.EndsWith("-asian", StringComparison.Ordinal) ? "-asian" : word.EndsWith("-complex", StringComparison.Ordinal) ? "-complex" : "";
        var bare = word[..^script.Length];
        switch (bare)
        {
            case "font-name":
                yield return script.Length == 0 ? Fo("font-family") : Style("font-family" + script);
                foreach (var part in new[] { "font-style-name", "font-family-generic", "font-pitch", "font-charset" })
                    yield return Style(part + script);
                break;
            case "font-weight" or "font-style":
                yield return Style("font-style-name" + script);
                break;
            case "color" when name.Namespace == OdfNs.Fo:
                yield return Style("use-window-font-color");
                break;
            case "use-window-font-color":
                yield return Fo("color");
                break;
            case "background-color":
                yield return OdfNs.Loext + "char-shading-value";
                break;
            case "line-height" or "line-height-at-least" or "line-spacing":
                foreach (var other in new[] { Fo("line-height"), Style("line-height-at-least"), Style("line-spacing") }.Where(n => n != name))
                    yield return other;
                break;
        }
    }

    readonly Dictionary<(string, string?, string?, string?, bool, bool, bool), string?> restyled = [];

    /// <summary>The style for a piece of the file, which has one of its own, with what was changed between two others.</summary>
    /// <param name="context">Whether only what the piece begins counts: a page, a page style, a page number.</param>
    /// <param name="letters">Whether what it says of letters counts.</param>
    string? Restyled(string family, string? own, string? was, string? now, bool master, bool context = false, bool letters = true)
    {
        // The styles of a workbook are called by what they say; those of drawings name gradients, pictures and the like besides, whose names say nothing.
        if (tells != null && was == now && family != "graphic" || LookOf(before, family, was, master) == LookOf(after, family, now, master))
            return own;
        if (restyled.TryGetValue((family, own, was, now, master, context, letters), out var known))
            return known;
        var (first, second) = (before.Looks.Find(family, was, master), after.Looks.Find(family, now, master));
        var (on, onto) = (first is { Automatic: false } ? was : first?.Parent, second is { Automatic: false } ? now : second?.Parent);
        var there = OwnStyle(family, own, master);
        // A paragraph that names no style has that of its place, a heading that of its level (see OdfBuiltInStyles); one made for it says so.
        var based = own ?? (family == "paragraph" && onto is { Length: > 0 } and not "Standard" ? Tried(family, onto, master) : null);
        var made = there is { Automatic: true } ? new XElement(there.Element) : new XElement(Style("style"), new XAttribute(Style("name"), ""), new XAttribute(Style("family"), family), based != null ? new XAttribute(Style("parent-style-name"), based) : null);
        var nothing = new XElement(Style("style"), new XAttribute(Style("family"), family));
        var (a, b) = (first is { Automatic: true } ? first.Element : nothing, second is { Automatic: true } ? second.Element : nothing);
        if (context)
        {
            // All else stays as it was, whatever the two say of it.
            var kept = new XElement(a);
            foreach (var name in new[] { Style("master-page-name") })
                kept.SetAttributeValue(name, (string?)b.Attribute(name));
            foreach (var group in new[] { Style("paragraph-properties"), Style("table-properties") })
            {
                foreach (var name in new[] { Fo("break-before"), Style("page-number") })
                {
                    var value = (string?)b.Element(group)?.Attribute(name);
                    if (kept.Element(group) is { } properties)
                        properties.SetAttributeValue(name, value);
                    else if (value != null)
                        Join(kept, new XElement(group, new XAttribute(name, value)));
                }
            }
            b = kept;
        }
        else if (!letters)
        {
            b = new XElement(b);
            b.Element(Style("text-properties"))?.Remove();
            if (a.Element(Style("text-properties")) is { } said)
                Join(b, new XElement(said));
        }
        if (!context && LookOf(before, family, on, master) != LookOf(after, family, onto, master))
            made.SetAttributeValue(Style("parent-style-name"), onto != null ? Named(Look, family, onto, master) : null);
        if (family == "table-cell")
            (a, b) = Mapped(made, a, b, master);
        Carry(made, a, b, master, name => name == Style("parent-style-name") || name == Style("family"));
        if (there is { Automatic: true } && XNode.DeepEquals(made, there.Element))
            return restyled[(family, own, was, now, master, context, letters)] = own;
        made.Elements().Where(e => !e.HasAttributes && !e.HasElements && e.Name.LocalName.EndsWith("-properties", StringComparison.Ordinal)).Remove();
        var alone = !made.HasElements && made.Attributes().All(x => x.Name == Style("name") || x.Name == Style("family") || x.Name == Style("parent-style-name"));
        return restyled[(family, own, was, now, master, context, letters)] = alone && (string?)made.Attribute(Style("parent-style-name")) is { } parent ? parent : alone ? null : Automatic(made, master);
    }

    /// <summary>Carries over the conditions under which cells look otherwise, all of them where one is another; and gives the styles without these.</summary>
    (XElement Was, XElement Now) Mapped(XElement made, XElement was, XElement now, bool master)
    {
        var map = Style("map");
        if (was.Element(map) == null && now.Element(map) == null)
            return (was, now);
        if (!was.Elements(map).Select(m => (string?)m.Attribute(OdfMarks.Called)).SequenceEqual(now.Elements(map).Select(m => (string?)m.Attribute(OdfMarks.Called))))
        {
            made.Elements(map).Remove();
            made.Add(now.Elements(map).Select(m => Import(m, master)));
        }
        static XElement Without(XElement style)
        {
            var copy = new XElement(style);
            copy.Elements(Style("map")).Remove();
            return copy;
        }
        return (Without(was), Without(now));
    }

    readonly Dictionary<(string Family, string Name, bool Master), OdfStyle> madeStyles = [];
    readonly Dictionary<(bool Master, string Said), string> automatic = [];

    /// <summary>A style of the file, or one that came to it.</summary>
    OdfStyle? OwnStyle(string family, string? name, bool master) => string.IsNullOrEmpty(name) ? null : madeStyles.GetValueOrDefault((family, name, master)) ?? original.Looks.Find(family, name, master);

    /// <summary>Puts an automatic style into the file under a name of its own, and gives that; one that says the same is there only once.</summary>
    string Automatic(XElement style, bool master)
    {
        style.SetAttributeValue(Style("name"), "");
        var said = style.ToString(SaveOptions.DisableFormatting);
        if (automatic.TryGetValue((master, said), out var known))
            return known;
        var family = (string?)style.Attribute(Style("family")) ?? "";
        var letters = style.Name == Text("list-style") ? "L" : style.Name.Namespace == OdfNs.Number ? "N" : family switch
        {
            "paragraph" => "P", "text" => "T", "section" => "Sect", "graphic" => "fr", "table" => "Tbl", "table-column" => "co", "table-row" => "ro", "table-cell" => "ce", "ruby" => "Ru", "drawing-page" => "dp", "presentation" => "pr", _ => "s",
        };
        var name = Free(family.Length > 0 ? Look + family : letters, letters, master);
        style.SetAttributeValue(Style("name"), name);
        HolderOf("automatic-styles", master).Add(style);
        if (family.Length > 0)
            madeStyles[(family, name, master)] = new OdfStyle(name, family, style, automatic: true, master);
        return automatic[(master, said)] = name;
    }

    readonly Dictionary<(string, bool), HashSet<string>> taken = [];
    readonly Dictionary<(string, string, bool), int> last = [];

    /// <summary>A name nothing of its kind has in the file.</summary>
    string Free(string kind, string letters, bool master)
    {
        if (!taken.TryGetValue((kind, master), out var names))
        {
            // A style the file names though it has none of that name is not to get one either.
            taken[(kind, master)] = names = namedBefore.Select(n => n.Name).ToHashSet(StringComparer.Ordinal);
            foreach (var root in new[] { original.Styles, original.Content })
            {
                foreach (var style in (root.Element(Office("automatic-styles"))?.Elements() ?? []).Concat(root.Element(Office("styles"))?.Elements() ?? []))
                {
                    if (((string?)style.Attribute(Style("name")) ?? (string?)style.Attribute(Draw("name"))) is { } name)
                        names.Add(name);
                }
            }
        }
        var number = last.GetValueOrDefault((kind, letters, master));
        string free;
        do
            free = letters + Say(++number);
        while (!names.Add(free));
        last[(kind, letters, master)] = number;
        return free;
    }

    /// <summary>The element of a part of the file that holds styles, made where it is not there.</summary>
    XElement HolderOf(string name, bool master)
    {
        var root = master ? original.Styles : original.Content;
        if (root.Element(Office(name)) is { } known)
            return known;
        var holder = new XElement(Office(name));
        string[] order = ["scripts", "font-face-decls", "styles", "automatic-styles", "master-styles", "body"];
        if (root.Elements().FirstOrDefault(e => Array.IndexOf(order, e.Name.LocalName) > Array.IndexOf(order, name)) is { } next)
            next.AddBeforeSelf(holder);
        else
            root.Add(holder);
        return holder;
    }

    // What comes new to the file.

    readonly Dictionary<(string Kind, string Name, bool Master), string> names = [];

    string Translated(XElement e, XAttribute attribute, bool master) => Reference(e, attribute.Name) is var (kind, family) ? Named(kind, family, attribute.Value, master) : attribute.Value;

    /// <summary>What something the document as it is now names is called in the file; what is not there yet comes to it.</summary>
    string Named(string kind, string family, string name, bool master)
    {
        if (name.Length == 0)
            return name;
        var key = (kind + family, name, master);
        if (names.TryGetValue(key, out var known))
            return known;
        switch (kind)
        {
            case Look:
                if (after.Looks.Find(family, name, master) is not { } style)
                    return names[key] = name;
                if (style.Automatic)
                {
                    if (Likes.TryGetValue((family, master, LookOf(after, family, name, master)), out var like))
                        return names[key] = like;
                    return names[key] = Automatic(Import(style.Element, master), master);
                }
                var called = (string?)style.Element.Attribute(OdfMarks.Called);
                if (called is { Length: > 0 } && original.Looks.Find(family, called, master) != null || applied.TryGetValue(name, out called))
                    return names[key] = called;
                // A style that only is a sign, such as one of a list's labels, may be there already.
                if (ours && style.Element.Attribute(Sign) is { } sign && original.Styles.Element(Office("styles"))?.Elements(style.Element.Name)
                        .FirstOrDefault(s => (string?)s.Attribute(Sign) == sign.Value && Canon(s, original, master: true) == Canon(style.Element, after, master: true)) is { } alike)
                    return names[key] = (string)alike.Attribute(Style("name"))!;
                return Common(style.Element, style.Name, key);
            case Listed:
                if (after.Looks.List(name, master) is not { } list)
                    return names[key] = name;
                if ((string?)list.Attribute(OdfMarks.Called) is { Length: > 0 } counted && original.Looks.List(counted, master) != null)
                    return names[key] = counted;
                if (list.Parent?.Name == Office("automatic-styles"))
                {
                    _ = Likes;
                    return names[key] = listed.GetValueOrDefault((master, IdentityOf(list, after))) ?? Automatic(Import(list, master), master);
                }
                return Common(list, name, key);
            case Data:
                if (after.Looks.Data(name, master) is not { } data)
                    return names[key] = name;
                if (!common)
                    return names[key] = Automatic(Import(data, master), master);
                // How a common style shows numbers stands with these; the letter keeps it apart from the automatic ones.
                if (names.TryGetValue((key.Item1 + "c", name, true), out known))
                    return known;
                var shown = Import(data, master: true);
                var number = 100;
                while (original.Looks.Data("N" + Say(number), true) != null || original.Looks.Data("N" + Say(number), false) != null || HolderOf("styles", master: true).Elements().Any(e => (string?)e.Attribute(Style("name")) == "N" + Say(number)))
                    number++;
                shown.SetAttributeValue(Style("name"), names[(key.Item1 + "c", name, true)] = known = "N" + Say(number));
                HolderOf("styles", master: true).Add(shown);
                return known;
            case Paint:
                return names[key] = after.Looks.Paint(family, name) is { } paint ? Painted(paint, family) : name;
            case Master:
                return names[key] = name;
            case Layout:
                if (!after.Looks.PageLayouts.TryGetValue(name, out var layout))
                    return names[key] = name;
                var copy = Import(layout, master: true);
                copy.SetAttributeValue(Style("name"), names[key] = Free(Layout, "Mpm", master: true));
                HolderOf("automatic-styles", master: true).Add(copy);
                return names[key];
            case Region:
                return names[key] = RegionOf(name);
            case Linked:
                return names[key] = EntryFor(name);
            case Face:
                return names[key] = Declare(name);
            default:
                return name;
        }
    }

    /// <summary>Puts a common style into the file, by its own name where no other has it.</summary>
    string Common(XElement style, string name, (string, string, bool) key)
    {
        var holder = HolderOf("styles", master: true);
        var family = (string?)style.Attribute(Style("family"));
        bool Taken(string wanted) => family != null ? original.Looks.Find(family, wanted, ofMaster: true) != null || madeStyles.ContainsKey((family, wanted, true)) : original.Looks.List(wanted, ofMaster: true) != null || holder.Elements(style.Name).Any(e => (string?)e.Attribute(Style("name")) == wanted);
        var free = name;
        // The look a condition gives cells has no name in a workbook: here it has, one people see.
        var nameless = tells != null && family == "table-cell" && name.Length == 18 && name.StartsWith("cf", StringComparison.Ordinal);
        bool Shown(string wanted) => original.Looks.Common.Any(s => s.Family == family && ((string?)s.Element.Attribute(Style("display-name")) ?? OdfStyles.Decode(s.Name)) == OdfStyles.Decode(wanted));
        for (var i = 1; nameless && (free == name || Shown(free)) || Taken(free); i++)
            free = (nameless ? "ConditionalStyle_5f_" : name + "_") + Say(i);
        names[key] = names[(key.Item1, key.Item2, !key.Item3)] = free;
        var outer = common;
        common = true;
        var made = Import(style, master: true);
        common = outer;
        made.SetAttributeValue(Style("name"), free);
        if (nameless)
            made.SetAttributeValue(Style("display-name"), OdfStyles.Decode(free));
        else if (free != name && (string?)made.Attribute(Style("display-name")) is { } shown)
            made.SetAttributeValue(Style("display-name"), shown + free[name.Length..].Replace('_', ' '));
        if (family != null && !original.Looks.Linked)
            Alone(made, style);
        holder.Add(made);
        commons.Add(made);
        if (family != null)
            madeStyles[(family, free, true)] = madeStyles[(family, free, false)] = new OdfStyle(free, family, made, automatic: false, master: true);
        return free;
    }

    /// <summary>Whether what is made is for the common styles.</summary>
    bool common;

    /// <summary>The common styles made for the file, in this order, and those of them that were only asked for to compare with: they go again where nothing has them.</summary>
    readonly List<XElement> commons = [], tried = [];

    /// <summary>As <see cref="Named"/>, for a style nothing has to have for that.</summary>
    string Tried(string family, string name, bool master)
    {
        var count = commons.Count;
        var result = Named(Look, family, name, master);
        tried.AddRange(commons.Skip(count));
        return result;
    }

    /// <summary>Lets a common style say all that those it stands on say, for a file whose common styles stand by themselves (see <see cref="OdfStyles.Linked"/>).</summary>
    void Alone(XElement made, XElement style)
    {
        var family = (string?)style.Attribute(Style("family")) ?? "";
        for (var (below, count) = (after.Looks.Find(family, (string?)style.Attribute(Style("parent-style-name")), ofMaster: true), 0); below != null && count < 50; count++)
        {
            foreach (var group in below.Element.Elements().Where(e => e.Name.LocalName.EndsWith("-properties", StringComparison.Ordinal)))
            {
                if (made.Element(group.Name) is not { } said)
                {
                    Join(made, Import(group, master: true));
                    continue;
                }
                foreach (var attribute in group.Attributes().Where(a => said.Attribute(a.Name) == null))
                    said.SetAttributeValue(attribute.Name, Translated(group, attribute, master: true));
                said.Add(group.Elements().Where(e => said.Element(e.Name) == null).Select(e => Import(e, master: true)));
            }
            below = after.Looks.Find(family, below.Parent, ofMaster: true);
        }
    }

    /// <summary>What the file calls the looks conditions give cells, by the names these were written by.</summary>
    readonly Dictionary<string, string> applied = new(StringComparer.Ordinal);

    string Painted(XElement paint, string family)
    {
        var said = Canon(paint, after, master: true);
        if (automatic.TryGetValue((true, said), out var known))
            return known;
        var holder = HolderOf("styles", master: true);
        var shown = (string?)paint.Attribute(Draw("name")) ?? family;
        var free = shown;
        for (var i = 1; holder.Elements(paint.Name).Any(e => (string?)e.Attribute(Draw("name")) == free); i++)
            free = shown + "_" + Say(i);
        var made = Import(paint, master: true);
        made.SetAttributeValue(Draw("name"), free);
        if (free != shown)
            made.SetAttributeValue(Draw("display-name"), null);
        holder.AddFirst(made);
        return automatic[(true, said)] = free;
    }

    /// <summary>
    /// Declares a font in both parts of the file, where they do not know it, and tells its name there: one that names no other. Styles may name a font that is declared
    /// nowhere, which means nothing to LibreOffice and is to go on so.
    /// </summary>
    string Declare(string name)
    {
        if (!after.Looks.Fonts.TryGetValue(name, out var font))
            return name;
        var free = name;
        for (var i = 1; original.Looks.Fonts.TryGetValue(free, out var other) ? other.Family != font.Family : Undeclared.Contains(free); i++)
            free = name + Say(i);
        foreach (var master in new[] { false, true })
        {
            var holder = HolderOf("font-face-decls", master);
            if (holder.Elements(Style("font-face")).Any(f => (string?)f.Attribute(Style("name")) == free))
                continue;
            var made = new XElement(font.Element.Name, font.Element.Attributes().Where(a => !a.IsNamespaceDeclaration));
            made.SetAttributeValue(Style("name"), free);
            holder.Add(made);
        }
        return free;
    }

    /// <summary>The names of fonts the file uses and declares nowhere.</summary>
    HashSet<string> Undeclared => undeclared ??= [.. new[] { original.Styles, original.Content }.Distinct().SelectMany(r => r.Descendants(Style("text-properties"))).Attributes()
        .Where(a => a.Name == Style("font-name") || a.Name == Style("font-name-asian") || a.Name == Style("font-name-complex")).Select(a => a.Value).Where(n => !original.Looks.Fonts.ContainsKey(n))];
    HashSet<string>? undeclared;

    /// <summary>The automatic styles of the file by what they come to in the document written of it.</summary>
    Dictionary<(string Family, bool Master, string Look), string> Likes => likes ??= ReadLikes();
    Dictionary<(string Family, bool Master, string Look), string>? likes;

    Dictionary<(string, bool, string), string> ReadLikes()
    {
        var result = new Dictionary<(string, bool, string), string>();
        foreach (var (number, was) in before.Numbered)
        {
            if (!original.Numbered.TryGetValue(number, out var own) || own.Name != was.Name)
                continue;
            var master = was.Ancestors(Office("master-styles")).Any();
            // What a page shows of its master has styles there that no page can name.
            if (master != own.Ancestors(Office("master-styles")).Any())
                continue;
            foreach (var attribute in was.Attributes())
            {
                if (Reference(was, attribute.Name) is (Look, var family) && (string?)own.Attribute(attribute.Name) is { Length: > 0 } name && before.Looks.Find(family, attribute.Value, master) is { Automatic: true } style
                    && Begins(original.Looks.Find(family, name, master)) == Begins(style))
                    result.TryAdd((family, master, LookOf(before, family, attribute.Value, master)), name);
            }
            if (Paragraph(was) && was.Ancestors(Text("list")).LastOrDefault() is { } list && own.Ancestors(Text("list")).LastOrDefault() is { } there && (string?)list.Attribute(Text("style-name")) is { } said
                && (string?)there.Attribute(Text("style-name")) is { Length: > 0 } called && before.Looks.List(said, master) is { } counted)
                listed.TryAdd((master, IdentityOf(counted, before)), called);
        }
        return result;
    }

    /// <summary>The lists of the file by what they come to in the document written of it.</summary>
    readonly Dictionary<(bool Master, string Look), string> listed = [];

    /// <summary>Whether a style of paragraphs or tables is one a page or column begins with.</summary>
    static bool Begins(OdfStyle? style) => (string?)style?.Element.Attribute(Style("master-page-name")) is { Length: > 0 }
        || (string?)style?.Element.Element(Style(style.Family + "-properties"))?.Attribute(Fo("break-before")) is not (null or "auto");

    readonly Dictionary<string, string> ids = new(StringComparer.Ordinal);
    /// <summary>What the file calls its elements, and what was called so anew.</summary>
    readonly HashSet<string> usedIds = new(StringComparer.Ordinal), newIds = new(StringComparer.Ordinal);

    /// <summary>An id of the document as it is now, as one the file does not have.</summary>
    string IdOf(string id)
    {
        if (ids.TryGetValue(id, out var known))
            return known;
        var free = id;
        for (var i = 1; usedIds.Contains(free) || !newIds.Add(free); i++)
            free = id + "_" + Say(i);
        return ids[id] = free;
    }

    /// <summary>A copy of a piece of the document as it is now for the file, with all it names; pieces of the file within it are these themselves.</summary>
    XElement Import(XElement from, bool master)
    {
        var made = Shell(from, master);
        foreach (var node in from.Nodes())
        {
            if (node is XText text)
                made.Add(new XText(text));
            else if (node is XElement inner && !Beside(inner))
                made.Add(Piece(inner, master));
        }
        return made;
    }

    /// <summary>An element of the document as it is now without what is in it.</summary>
    XElement Shell(XElement from, bool master)
    {
        var made = new XElement(from.Name);
        var marks = from.Name.Namespace == OdfNs.Text && Marks.Contains(from.Name.LocalName);
        foreach (var attribute in from.Attributes())
        {
            if (marks && attribute.Name == Text("name") || attribute.Name == Text("ref-name") && from.Name.LocalName is "bookmark-ref" or "reference-ref")
            {
                var (kind, name) = MarkOf(attribute.Value);
                made.SetAttributeValue(attribute.Name, name);
                if (kind == "ref")
                    made.Name = Text(from.Name.LocalName.Replace("bookmark", "reference-mark").Replace("reference-mark-ref", "reference-ref"));
                else if (kind is "seq" or "all")
                    made.Name = Text("sequence-ref");
                if (kind is "seq" or "all")
                    made.SetAttributeValue(Text("reference-format"), kind == "seq" ? "value" : "category-and-value");
                continue;
            }
            if (attribute.Name == Text("ref-name") && from.Name == Text("note-ref"))
            {
                made.SetAttributeValue(attribute.Name, NoteId(attribute.Value));
                continue;
            }
            if (attribute.Name == Office("name") && from.Name.LocalName is "annotation" or "annotation-end" || attribute.Name == OdfNs.Loext + "parent-name")
            {
                made.SetAttributeValue(attribute.Name, RemarkName(attribute.Value));
                continue;
            }
            if (attribute.Name == OdfNs.XLink + "href" && attribute.Value is ['#', ..] && after.Called.ContainsKey(attribute.Value[1..]))
            {
                // What stands for the name of a frame or the words of a heading is called as the link to it.
                made.SetAttributeValue(attribute.Name, MarkOf(attribute.Value[1..]).Name is var aim && aim.StartsWith('#') ? aim : "#" + aim);
                continue;
            }
            if (made.Name == Text("reference-format"))
                continue;
            if (attribute.IsNamespaceDeclaration || attribute.Name.Namespace == Docx.Wml.Own && attribute.Name.LocalName != "stop" && !(ours && attribute.Name == Sign) || attribute.Name.Namespace == Ns.A && !ours)
                continue;
            if (attribute.Name == OdfNs.Xml + "id" || attribute.Name == Text("id") || attribute.Name == Draw("id") && from.Name != Draw("glue-point") || attribute.Name == Draw("start-shape") || attribute.Name == Draw("end-shape"))
                made.SetAttributeValue(attribute.Name, IdOf(attribute.Value));
            else if (attribute.Name == Text("continue-list"))
                made.SetAttributeValue(attribute.Name, ListId(attribute.Value));
            else if (attribute.Name == Table("name") && from.Name == Table("table") || attribute.Name == Text("name") && from.Name == Text("section") || attribute.Name == Text("name") && from.Name.LocalName.EndsWith("-index", StringComparison.Ordinal))
                made.SetAttributeValue(attribute.Name, FreeName(from.Name, attribute.Value));
            else
                made.SetAttributeValue(attribute.Name, Translated(from, attribute, master));
        }
        if (made.Name == Text("sequence") || made.Name.LocalName is "user-field-get" or "user-field-input" or "variable-get" or "variable-set" or "variable-input")
            Declared(made);
        return made;
    }

    static readonly HashSet<string> Marks = ["bookmark", "bookmark-start", "bookmark-end", "reference-mark", "reference-mark-start", "reference-mark-end"];

    readonly Dictionary<string, (string Kind, string Name)> marks = new(StringComparer.Ordinal);
    readonly HashSet<string> newMarks = new(StringComparer.Ordinal);
    HashSet<string>? marked;

    /// <summary>What a mark of the document as it is now is called in the file, and what it is there: one of a reference, of a counter; none of these for a bookmark.</summary>
    (string Kind, string Name) MarkOf(string name)
    {
        if (marks.TryGetValue(name, out var known))
            return known;
        if (after.Called.GetValueOrDefault(name) is { Length: > 0 } called && called[0] != '\u0001')
        {
            var kind = called.IndexOf(':') is > 0 and var colon && called[..colon] is "ref" or "seq" or "all" or "note" ? called[..called.IndexOf(':')] : "";
            return marks[name] = original.Called.ContainsKey(called) ? ("", called) : (kind, kind.Length > 0 ? called[(kind.Length + 1)..] : called);
        }
        // A name is free again where the mark that had it has gone.
        marked ??= after.Called.Values.ToHashSet(StringComparer.Ordinal);
        var free = name;
        for (var i = 1; original.Called.TryGetValue(free, out var has) && marked.Contains(has) || !newMarks.Add(free); i++)
            free = name + "_" + Say(i);
        return marks[name] = ("", free);
    }

    /// <summary>Whether a mark only is there for what stands within it, which the file knows by a name of its own: a note, a counter.</summary>
    bool Beside(XElement e) => e.Name.Namespace == OdfNs.Text && Marks.Contains(e.Name.LocalName) && (string?)e.Attribute(Text("name")) is { } name && MarkOf(name).Kind is "note" or "seq" or "all";

    /// <summary>The id of a note of the document as it is now in the file.</summary>
    string NoteId(string id)
    {
        if (after.Notes.GetValueOrDefault(id) is not { } note || (string?)note.Attribute(OdfMarks.Number) is not { } number || original.Numbered.GetValueOrDefault(number) is not { } own || own.Name != note.Name)
            return IdOf(id);
        if ((string?)own.Attribute(Text("id")) is not { Length: > 0 } known)
            own.SetAttributeValue(Text("id"), known = IdOf(id));
        return known;
    }

    readonly Dictionary<string, string> remarks = new(StringComparer.Ordinal);

    /// <summary>The name of a remark of the document as it is now in the file: what ends its range names it so.</summary>
    string RemarkName(string name)
    {
        if (remarks.TryGetValue(name, out var known))
            return known;
        var own = after.Remarks.GetValueOrDefault(name) is { } remark && (string?)remark.Attribute(OdfMarks.Number) is { } number && original.Numbered.GetValueOrDefault(number) is { } there && there.Name == remark.Name ? there : null;
        if ((string?)own?.Attribute(Office("name")) is { Length: > 0 } called)
            return remarks[name] = called;
        var free = "__Annotation__" + name;
        for (var i = 1; original.Remarks.ContainsKey(free) || remarks.ContainsValue(free); i++)
            free = "__Annotation__" + name + "_" + Say(i);
        own?.SetAttributeValue(Office("name"), free);
        return remarks[name] = free;
    }

    readonly Dictionary<XName, HashSet<string>> called = [];

    /// <summary>A name no other table or section of the file has.</summary>
    string FreeName(XName kind, string wanted)
    {
        var attribute = kind == Table("table") ? Table("name") : Text("name");
        if (!called.TryGetValue(kind, out var known))
            called[kind] = known = original.Content.Descendants(kind).Concat(original.Styles.Descendants(kind)).Select(e => (string?)e.Attribute(attribute) ?? "").ToHashSet(StringComparer.Ordinal);
        var free = wanted;
        for (var i = 1; !known.Add(free); i++)
            free = wanted + "_" + Say(i);
        return free;
    }

    /// <summary>The counters and variables a field names are declared before the text.</summary>
    void Declared(XElement field)
    {
        var (holder, one) = field.Name.LocalName switch { "sequence" => ("sequence-decls", "sequence-decl"), "user-field-get" or "user-field-input" => ("user-field-decls", "user-field-decl"), _ => ("variable-decls", "variable-decl") };
        var name = (string?)field.Attribute(Text("name"));
        if (name == null || original.Body.Element(Text(holder)) is { } known && known.Elements(Text(one)).Any(d => (string?)d.Attribute(Text("name")) == name)
            || after.Body.Element(Text(holder))?.Elements(Text(one)).FirstOrDefault(d => (string?)d.Attribute(Text("name")) == name) is not { } said)
            return;
        if (original.Body.Element(Text(holder)) is not { } place)
        {
            place = new XElement(Text(holder));
            var head = original.Body.Elements().TakeWhile(e => e.Name == Office("forms") || e.Name == Text("tracked-changes") || e.Name.LocalName.EndsWith("-decls", StringComparison.Ordinal)).LastOrDefault();
            if (head != null)
                head.AddAfterSelf(place);
            else
                original.Body.AddFirst(place);
        }
        place.Add(new XElement(said));
    }

    /// <summary>A change of the document as it is now, among those of the file.</summary>
    string RegionOf(string id)
    {
        var known = after.Called.GetValueOrDefault(id);
        if (known != null && known[0] != '\u0001' && !known.Contains(Part))
            return known;
        if (after.Ids.GetValueOrDefault(id) is not { } region)
            return id;
        var holder = original.Body.Element(Text("tracked-changes"));
        if (holder == null)
        {
            holder = new XElement(Text("tracked-changes"), after.Body.Element(Text("tracked-changes"))?.Attributes());
            if (original.Body.Element(Office("forms")) is { } forms)
                forms.AddAfterSelf(holder);
            else
                original.Body.AddFirst(holder);
        }
        var made = Import(region, master: false);
        var name = IdOf(id);
        made.SetAttributeValue(OdfNs.Xml + "id", name);
        made.SetAttributeValue(Text("id"), name);
        holder.Add(made);
        return name;
    }

    readonly Dictionary<string, string> brought = new(StringComparer.Ordinal);

    /// <summary>Brings an entry of the document as it is now into the package of the file: a picture that is there already is taken from there.</summary>
    string EntryFor(string address)
    {
        if (EntryOf(address, after) is not { } entry)
            return address;
        var content = ContentOf(entry, after);
        if (brought.TryGetValue(content, out var known))
            return known;
        var package = after.Package;
        if (package.Exists(entry))
        {
            var bytes = package.Read(entry);
            foreach (var (kind, name, _) in namedBefore)
            {
                if (kind == Linked && original.Package.Exists(name) && ContentOf(name, original) == content)
                    return brought[content] = name;
            }
            var (stem, ending) = entry.LastIndexOf('.') is var dot && dot > entry.LastIndexOf('/') ? (entry[..dot], entry[dot..]) : (entry, "");
            var free = entry;
            for (var i = 1; Taken(free); i++)
                free = stem + "_" + Say(i) + ending;
            added.Add((free, package.TypeOf(entry), bytes));
            return brought[content] = address.StartsWith("./", StringComparison.Ordinal) ? "./" + free : free;
        }
        var (folder, whole) = (NextObject(), entry.TrimEnd('/') + "/");
        added.Add((folder + "/", package.TypeOf(whole), null));
        foreach (var inner in package.Folders.Where(f => f.Length > whole.Length && f.StartsWith(whole, StringComparison.Ordinal)))
            added.Add((folder + "/" + inner[whole.Length..], package.TypeOf(inner), null));
        foreach (var name in package.Names.Where(n => n.StartsWith(whole, StringComparison.Ordinal) && !n.EndsWith('/')).ToList())
            added.Add((folder + "/" + name[whole.Length..], package.TypeOf(name), package.Read(name)));
        return brought[content] = "./" + folder;
    }

    /// <summary>Whether the package has an entry or a folder of a name, or gets one.</summary>
    bool Taken(string name) => original.Package.Exists(name) || original.Package.Names.Any(n => n.StartsWith(name + "/", StringComparison.Ordinal)) || added.Any(a => a.Name == name || a.Name == name + "/");

    /// <summary>The name of an object that comes to the package.</summary>
    string NextObject()
    {
        var number = 1;
        while (Taken("Object " + Say(number)) || Taken(Replacing + Say(number)))
            number++;
        return "Object " + Say(number);
    }

    /// <summary>What the names of the pictures of objects begin with, that are shown by those that do not know these.</summary>
    const string Replacing = "ObjectReplacements/Object ";

    /// <summary>
    /// Gives an object that stands in several places an entry for each of them, and a picture: LibreOffice shows it in the first of them only, and
    /// a sign in the others (measured).
    /// </summary>
    void Apart()
    {
        // The entries of an object as they are to be: those of the file, with what was changed in them, and those that have come to it.
        List<(string Name, string Type, byte[]? Bytes)> Entries(string name) =>
        [
            .. original.Package.Folders.Where(f => f.StartsWith(name + "/", StringComparison.Ordinal)).Select(f => (f, original.Package.TypeOf(f), (byte[]?)null)),
            .. original.Package.Names.Where(n => n == name || n.StartsWith(name + "/", StringComparison.Ordinal) && !n.EndsWith('/')).Select(n => (n, original.Package.TypeOf(n), (byte[]?)(parts.GetValueOrDefault(n) ?? original.Package.Read(n)))),
            .. added.Where(a => a.Name == name || a.Name.StartsWith(name + "/", StringComparison.Ordinal)),
        ];
        static string Plain(string address) => (address.StartsWith("./", StringComparison.Ordinal) ? address[2..] : address).TrimEnd('/');

        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var shown in new[] { original.Content, original.Styles }.SelectMany(root => root.Descendants()).Where(e => e.Name == Draw("object") || e.Name == Draw("object-ole")).ToList())
        {
            if (shown.Attribute(OdfNs.XLink + "href") is not { Value: [not '#', ..] } link)
                continue;
            var name = EntryOf(link.Value, original)?.TrimEnd('/') ?? Plain(link.Value);
            if (seen.Add(name) || Entries(name) is not { Count: > 0 } entries)
                continue;
            var free = NextObject();
            foreach (var (entry, type, bytes) in entries)
                added.Add((free + entry[name.Length..], type, bytes));
            link.Value = "./" + free;
            foreach (var picture in shown.Parent!.Elements(Draw("image")).Select(i => i.Attribute(OdfNs.XLink + "href")).OfType<XAttribute>())
            {
                if (Plain(picture.Value) is not { Length: > 0 } shows || !shows.StartsWith("ObjectReplacements/", StringComparison.Ordinal) || Entries(shows) is not [var (_, kind, drawn)])
                    continue;
                added.Add(("ObjectReplacements/" + free, kind, drawn));
                picture.Value = "./ObjectReplacements/" + free;
            }
        }
    }

    // The common styles, and the styles of the pages.

    /// <summary>Carries over what was changed in the common styles, and brings those that are new.</summary>
    void Common()
    {
        string? Key(XElement e, Side side) => e.Name == Style("style") ? "s|" + (string?)e.Attribute(Style("family")) + "|" + IdentityOf(e, side)
            : e.Name == Style("default-style") ? "d|" + (string?)e.Attribute(Style("family")) : e.Name == Text("list-style") ? "l|" + IdentityOf(e, side)
            : e.Name == Text("notes-configuration") ? "n|" + (string?)e.Attribute(Text("note-class")) : e.Name == Text("linenumbering-configuration") || e.Name == Text("outline-style") ? e.Name.LocalName : null;
        var was = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var e in before.Styles.Element(Office("styles"))?.Elements() ?? [])
        {
            if (Key(e, before) is { } key)
                was.TryAdd(key, e);
        }
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var now in after.Styles.Element(Office("styles"))?.Elements() ?? [])
        {
            if (Key(now, after) is not { } key || !seen.Add(key))
                continue;
            var family = (string?)now.Attribute(Style("family")) ?? "";
            if (!was.TryGetValue(key, out var old))
            {
                // A style that is new is there whether anything has it yet or not; a list that is comes with what it counts.
                if (now.Name == Style("style"))
                    Named(Look, family, (string)now.Attribute(Style("name"))!, master: true);
                continue;
            }
            if (Canon(old, before, master: true) == Canon(now, after, master: true))
                continue;
            var name = IdentityOf(now, after);
            var own = now.Name == Style("style") ? original.Looks.Find(family, name, ofMaster: true) is { Automatic: false } style ? style.Element : family == "paragraph" && old.Attribute(Style("parent-style-name")) == null ? DefaultOf(family) : null
                : now.Name == Style("default-style") ? DefaultOf(family)
                : now.Name == Text("list-style") ? original.Looks.List(name) ?? original.Looks.List(name, ofMaster: true)
                : original.Styles.Element(Office("styles"))?.Elements(now.Name).FirstOrDefault(e => (string?)e.Attribute(Text("note-class")) == (string?)now.Attribute(Text("note-class")));
            // What the signs of notes look like is read off the notes there are.
            bool Noted(Side side) => side.Content.Descendants(Text("note")).Any(n => (string?)n.Attribute(Text("note-class")) == (string?)now.Attribute(Text("note-class")));
            if (own != null)
                Carry(own, old, now, master: true, a => now.Name == Text("notes-configuration") && a.LocalName is "citation-style-name" or "citation-body-style-name" && !(Noted(before) && Noted(after)) || a == Style("display-name") || a == Style("family") || own.Name == Style("default-style") && a.LocalName is "parent-style-name" or "next-style-name" or "class" or "list-style-name" or "default-outline-level");
            else if (now.Name == Style("style"))
                Named(Look, family, (string)now.Attribute(Style("name"))!, master: true);
        }
    }

    /// <summary>The style of the file all of a family stand on.</summary>
    XElement DefaultOf(string family)
    {
        if (original.Looks.Default(family) is { } known)
            return known.Element;
        var holder = HolderOf("styles", master: true);
        if (holder.Elements(Style("default-style")).FirstOrDefault(e => (string?)e.Attribute(Style("family")) == family) is { } made)
            return made;
        made = new XElement(Style("default-style"), new XAttribute(Style("family"), family));
        holder.AddFirst(made);
        return made;
    }

    static readonly string[] Areas = ["header", "header-left", "header-first", "footer", "footer-left", "footer-first"];

    /// <summary>Carries over what was changed in the styles of the pages, their layouts, headers and footers, and brings those that are new.</summary>
    void Pages()
    {
        static string Called(XElement page) => (string?)page.Attribute(OdfMarks.Masters) ?? "";
        static string NameOf(XElement page) => (string?)page.Attribute(Style("name")) ?? "";
        string Said(XElement page, Side side) => Canon(page, side, master: true);
        var left = before.Looks.MasterPages.ToList();
        var pairs = new List<(XElement? Was, XElement Now)>();
        foreach (var now in after.Looks.MasterPages)
        {
            var was = left.Find(m => Called(m) == Called(now) && (Called(now).Length > 0 || NameOf(m) == NameOf(now)));
            if (was != null)
                left.Remove(was);
            pairs.Add((was ?? before.Looks.MasterPages.Find(m => Called(now).Length > 0 && Called(m) == Called(now)), now));
        }
        foreach (var (was, now) in pairs)
        {
            var own = Called(now).Split('|').Select(n => original.Looks.MasterPage(n)).ToList();
            var same = was != null && Said(was, before) == Said(now, after);
            if (was == null || own.Exists(m => m == null) || own.Count == 0)
            {
                // Where the file has none of that name its reader took what is usual: now it has to say it.
                if (was == null)
                    NewPage(now);
                else if (!same)
                    NewPage(now, Called(now).Split('|').FirstOrDefault(n => n.Length > 0 && original.Looks.MasterPage(n) == null));
                continue;
            }
            if (!same && pairs.Exists(p => p.Now != now && Called(p.Now) == Called(now) && p.Was != null && Said(p.Was, before) == Said(p.Now, after)))
            {
                // Others go on with the pages as they are: these get styles of their own.
                split.Add(NameOf(now));
                var copies = own.Distinct().ToDictionary(m => m!, m =>
                {
                    var copy = new XElement(m!);
                    copy.SetAttributeValue(Style("name"), FreePage(NameOf(m!)));
                    copy.SetAttributeValue(Style("display-name"), null);
                    return copy;
                });
                foreach (var (from, copy) in copies)
                {
                    if ((string?)copy.Attribute(Style("next-style-name")) is { } next && copies.FirstOrDefault(c => NameOf(c.Key) == next).Value is { } follows)
                        copy.SetAttributeValue(Style("next-style-name"), NameOf(follows));
                    from.AddAfterSelf(copy);
                }
                own = [.. own.Select(m => copies[m!])];
            }
            names[(Master, NameOf(now), false)] = names[(Master, NameOf(now), true)] = NameOf(own[0]!);
            if (!same)
                PageAs(own, was, now);
        }
    }

    /// <summary>Carries over what was changed in a page style: its layout, its look, its headers and footers.</summary>
    void PageAs(List<XElement?> own, XElement was, XElement now)
    {
        var (first, second) = (before.Looks.PageLayouts.GetValueOrDefault((string?)was.Attribute(Style("page-layout-name")) ?? ""), after.Looks.PageLayouts.GetValueOrDefault((string?)now.Attribute(Style("page-layout-name")) ?? ""));
        if (first != null && second != null && Canon(first, before, master: true) != Canon(second, after, master: true))
        {
            foreach (var page in own.Distinct())
            {
                if (original.Looks.PageLayouts.GetValueOrDefault((string?)page!.Attribute(Style("page-layout-name")) ?? "") is not { } layout)
                {
                    page.SetAttributeValue(Style("page-layout-name"), Named(Layout, "", (string)second.Attribute(Style("name"))!, master: true));
                    continue;
                }
                var copy = new XElement(layout);
                copy.SetAttributeValue(Style("name"), Free(Layout, "Mpm", master: true));
                Carry(copy, first, second, master: true);
                layout.AddAfterSelf(copy);
                page!.SetAttributeValue(Style("page-layout-name"), (string?)copy.Attribute(Style("name")));
            }
        }
        if (LookOf(before, "drawing-page", (string?)was.Attribute(Draw("style-name")), master: true) != LookOf(after, "drawing-page", (string?)now.Attribute(Draw("style-name")), master: true))
        {
            foreach (var page in own.Distinct())
                page!.SetAttributeValue(Draw("style-name"), Restyled("drawing-page", (string?)page.Attribute(Draw("style-name")), (string?)was.Attribute(Draw("style-name")), (string?)now.Attribute(Draw("style-name")), master: true));
        }
        foreach (var kind in Areas)
            Area(kind, own!, was.Element(Style(kind)), now.Element(Style(kind)));
    }

    /// <summary>The headers and footers of the file that were changed, with what they are now: several kinds of pages may show one.</summary>
    readonly Dictionary<XElement, string> areas = [];

    /// <summary>Carries over what was changed in one header or footer.</summary>
    void Area(string kind, List<XElement> pages, XElement? was, XElement? now)
    {
        if (was == null && now == null || was != null && now != null && Canon(was, before, master: true) == Canon(now, after, master: true))
            return;
        // The page style of the first page may be another, whose header it is then; the same goes for the left ones.
        var page = kind.EndsWith("-first", StringComparison.Ordinal) ? pages[0] : kind.EndsWith("-left", StringComparison.Ordinal) ? pages[Math.Min(1, pages.Count - 1)] : pages[^1];
        var name = page == pages[^1] ? kind : kind.Split('-')[0];
        var own = (string?)was?.Attribute(OdfMarks.Number) is { } number && original.Numbered.TryGetValue(number, out var there) && there.Parent == page ? there : page.Element(Style(name));
        if (now == null)
        {
            own?.Remove();
            return;
        }
        if (own != null && !areas.TryAdd(own, Canon(now, after, master: true)))
        {
            if (areas[own] == Canon(now, after, master: true))
                return;
            // Those pages show another now.
            (own, name) = (page.Element(Style(kind)) is { } apart && apart != own ? apart : null, kind);
        }
        if (own != null && was != null && (string?)now.Attribute(OdfMarks.Number) == (string?)was.Attribute(OdfMarks.Number) && now.Attribute(OdfMarks.Number) != null)
        {
            Story(own, was, now, master: true);
            return;
        }
        var made = Import(now, master: true);
        made.Name = Style(name);
        if (own != null)
            own.ReplaceWith(made);
        else if (page.Elements().LastOrDefault(e => Array.IndexOf(Areas, e.Name.LocalName) is >= 0 and var at && at < Array.IndexOf(Areas, name)) is { } before1)
            before1.AddAfterSelf(made);
        else
            page.AddFirst(made);
    }

    string FreePage(string wanted)
    {
        var free = wanted;
        for (var i = 1; original.Styles.Element(Office("master-styles"))?.Elements(Style("master-page")).Any(m => (string?)m.Attribute(Style("name")) == free) == true; i++)
            free = wanted + "_" + Say(i);
        return free;
    }

    void NewPage(XElement now, string? wanted = null)
    {
        var name = (string?)now.Attribute(Style("name")) ?? "";
        if (names.ContainsKey((Master, name, false)))
            return;
        var free = FreePage(wanted ?? name);
        names[(Master, name, false)] = names[(Master, name, true)] = free;
        if ((string?)now.Attribute(Style("next-style-name")) is { } next && after.Looks.MasterPage(next) is { } follows)
            NewPage(follows);
        var made = Import(now, master: true);
        made.SetAttributeValue(Style("name"), free);
        if (free != name)
            made.SetAttributeValue(Style("display-name"), null);
        HolderOf("master-styles", master: true).Add(made);
    }
}

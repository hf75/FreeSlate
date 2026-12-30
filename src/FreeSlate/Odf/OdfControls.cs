using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

/// <summary>
/// The controls of forms as LibreOffice prints them: their boxes, signs, values and words, measured with documents that hold every kind
/// of them. A field, a label or a button is one shape with its words; what has a sign beside its words, a list or several parts is a
/// group, whose box is the control's and whose first shape is as large as it.
/// </summary>
sealed partial class OdfPresentation
{
    static readonly XNamespace F = OdfNs.Form;

    const string Black = "000000", White = "FFFFFF", Face = "F0F0F0", Shade = "A0A0A0", Dark = "696969";

    Dictionary<string, XElement>? forms;

    /// <summary>The data styles of the document, for the values of its fields.</summary>
    OdsStyles? formats;

    /// <summary>The data its controls may be bound to.</summary>
    OdfFormData? formData;

    /// <summary>What the forms say of a control, by the name its shape calls it.</summary>
    public XElement? FormOf(XElement control)
    {
        if (forms == null)
        {
            forms = new(StringComparer.Ordinal);
            foreach (var e in document.Body.Descendants().Where(e => e.Name.Namespace == F))
            {
                foreach (var name in new[] { (string?)e.Attribute(OdfNs.Xml + "id"), (string?)e.Attribute(F + "id") })
                {
                    if (name is { Length: > 0 })
                        forms.TryAdd(name, e);
                }
            }
        }
        return Said(control, "control") is { } id ? forms.GetValueOrDefault(id) : null;
    }

    /// <summary>A control of a form as it looks on paper; null for one nothing is seen of.</summary>
    XElement? Control(XElement control, Sheet sheet, XElement? click)
    {
        if (FormOf(control) is not { } form)
            return null;
        var widget = new Widget(this, control, form, sheet);
        return widget.Kind == "hidden" ? null : widget.Drawn(click);
    }

    /// <summary>What a label says: a tilde in it marks the letter that calls its control.</summary>
    public static string Unmarked(string? label) => (label ?? "").Replace("~~", "\uE000", StringComparison.Ordinal).Replace("~", "", StringComparison.Ordinal).Replace('\uE000', '~');

    /// <summary>
    /// Has the form say other words of a control than those it is shown with: its label, the entry it has chosen, or its value, a number, a
    /// day or a time as the reader writes them. False where that cannot be said of it.
    /// </summary>
    /// <param name="shown">The words it was shown with, a line for each of its paragraphs.</param>
    public static bool Tell(XElement form, string shown, string words)
    {
        var (kind, culture, data) = (form.Name.LocalName, CultureInfo.CurrentCulture, new OdfFormData(form.AncestorsAndSelf().Last()));
        if (kind is "fixed-text" or "button" or "checkbox" or "radio" or "frame")
        {
            if (Unmarked((string?)form.Attribute(F + "label")) != shown)
                return false;
            form.SetAttributeValue(F + "label", words.Replace("~", "~~", StringComparison.Ordinal));
            return true;
        }
        if (kind == "listbox")
        {
            // What is shown of a list that drops down is the entry it has chosen: another one is chosen instead, or it is called otherwise.
            var options = form.Elements(F + "option").ToList();
            if (data.Of(form) != null)
                return options.Find(o => (string?)o.Attribute(F + "label") == words) is { } named && data.Tell(form, (string?)named.Attribute(F + "value") ?? words);
            var chosen = options.Find(o => (string?)o.Attribute(F + "current-selected") == "true") ?? options.Find(o => (string?)o.Attribute(F + "selected") == "true");
            if ((string?)form.Attribute(F + "dropdown") != "true" || chosen == null || (string?)chosen.Attribute(F + "label") != shown)
                return false;
            if (options.Find(o => (string?)o.Attribute(F + "label") == words) is { } other)
            {
                chosen.SetAttributeValue(F + "current-selected", null);
                other.SetAttributeValue(F + "current-selected", "true");
            }
            else
                chosen.SetAttributeValue(F + "label", words);
            return true;
        }
        var before = data.Of(form) ?? (string?)form.Attribute(F + "current-value") ?? (string?)form.Attribute(F + "value") ?? "";
        var bare = before.Length > 0 && before.All(char.IsAsciiDigit);
        // A field shows its value its own way: what is written otherwise would come back in other words.
        static string Pattern(string words) => string.Concat(words.Select((c, i) => char.IsLetter(c) ? i > 0 && char.IsLetter(words[i - 1]) ? "" : "a" : char.IsDigit(c) ? "0" : c.ToString()));
        var alike = Pattern(words) == Pattern(shown);
        string Places(string number) => number.LastIndexOf(culture.NumberFormat.NumberDecimalSeparator, StringComparison.Ordinal) is >= 0 and var point ? Pattern(number[point..]) : "";
        string? Whole(double number) => Places(words) == Places(shown) || number.ToString(culture) == words ? OdfUnits.Text(number, 15) : null;
        var value = kind switch
        {
            "text" or "file" or "combobox" => words,
            "textarea" => words.Replace("\n", Environment.NewLine, StringComparison.Ordinal),
            "date" => alike && DateTime.TryParse(words, culture, out var day) ? day.ToString(bare ? "yyyyMMdd" : "yyyy-MM-dd", CultureInfo.InvariantCulture) : null,
            "time" => alike && TimeOnly.TryParse(words, culture, out var time) ? time.ToString(bare ? "HHmmss00" : "'PT'HH'H'mm'M'ss'S'", CultureInfo.InvariantCulture) : null,
            "number" => double.TryParse(words, NumberStyles.Number, culture, out var number) ? Whole(number) : null,
            "formatted-text" => OdfUnits.Number(before) == null ? words : double.TryParse(words, NumberStyles.Any, culture, out var any) ? Whole(any) : null,
            _ => null,
        };
        if (value == null)
            return false;
        if (data.Tell(form, value))
            return true;
        form.SetAttributeValue(F + "current-value", value);
        if (form.Elements(OdfNs.Text + "p").ToList() is { Count: > 0 } lines)
        {
            lines[0].AddBeforeSelf(words.Split('\n').Select(line => new XElement(OdfNs.Text + "p", line)));
            lines.ForEach(l => l.Remove());
        }
        return true;
    }

    /// <summary>A property of a control that has no attribute of its own.</summary>
    static string? Property(XElement form, string name) => form.Element(F + "properties")?.Elements(F + "property").FirstOrDefault(p => (string?)p.Attribute(F + "property-name") == name) is { } property
        ? (string?)property.Attribute(OdfNs.Office + "string-value") ?? (string?)property.Attribute(OdfNs.Office + "value") ?? (string?)property.Attribute(OdfNs.Office + "boolean-value") : null;

    /// <summary>One control that is being drawn.</summary>
    sealed class Widget
    {
        /// <summary>How far the words of a field keep from its sides, and how thick its line is.</summary>
        const double Inset = 2.1, Hair = 0.2;

        readonly OdfPresentation owner;
        readonly XElement control, form;
        readonly Sheet sheet;
        readonly OdfPlace place;
        readonly double width, height;
        readonly OdfStyle? style;
        readonly XElement? look;
        readonly OdfLook letters;
        readonly string? align;

        /// <summary>The value of the data it is bound to, and the entries its list has from there; null for a control on its own.</summary>
        readonly string? bound;
        readonly List<string>? entries;

        /// <summary>What kind of control it is, by the name of its element or of the component that is to show it.</summary>
        public string Kind { get; }

        public Widget(OdfPresentation owner, XElement control, XElement form, Sheet sheet)
        {
            (this.owner, this.control, this.form, this.sheet, place) = (owner, control, form, sheet, OdfPlace.Of(control));
            (width, height) = (place.Width, place.Height);
            Kind = ((string?)form.Attribute(F + "control-implementation"))?.Split('.', ':')[^1] switch
            {
                "NumericField" => "number", "CurrencyField" => "currency", "DateField" => "date", "TimeField" => "time", "PatternField" => "pattern", "FormattedField" => "formatted-text",
                "NavigationToolBar" => "hidden", "SpinButton" => "spin", "ScrollBar" => "scroll",
                _ => form.Name.LocalName is "value-range" ? "scroll" : form.Name.LocalName,
            };
            var data = owner.formData ??= new(owner.document.Body);
            (bound, entries) = (data.Of(form), data.Entries(form));
            style = owner.StyleOf(control, sheet.Master);
            look = style?.Element.Element(OdfNs.Style + "graphic-properties");
            // Only what its own styles say counts: the letters of the document's paragraphs are not those of its controls.
            var words = owner.styles.Find("paragraph", (string?)control.Attribute(OdfNs.Draw + "text-style-name"), sheet.Master)?.Element;
            align = (string?)words?.Element(OdfNs.Style + "paragraph-properties")?.Attribute(OdfNs.Fo + "text-align");
            letters = OdfLook.Empty.With(new XElement("said", new XAttribute(OdfNs.Fo + "font-family", "Segoe UI"), new XAttribute(OdfNs.Style + "font-family-generic", "system"),
                new XAttribute(OdfNs.Fo + "font-size", Kind == "grid" || Kind == "listbox" && Is("dropdown") ? "9pt" : "8pt"), new XAttribute(OdfNs.Fo + "color", "#" + Black)), words?.Element(OdfNs.Style + "text-properties"));
        }

        string? this[string name] => (string?)form.Attribute(F + name);

        bool Is(string name) => this[name] == "true";

        string? Styled(XName name) => (string?)look?.Attribute(name);

        string? Upright => Styled(OdfNs.Draw + "textarea-vertical-align");

        double Size => OdfUnits.Points(letters[OdfNs.Fo + "font-size"]) ?? 8;

        string? Family => letters[OdfNs.Fo + "font-family"]?.Trim('\'', '"') ?? letters[OdfNs.Style + "font-name"];

        /// <summary>How high a line of its words is: known of the fonts most controls have, so that signs and bars stand beside it.</summary>
        double Line => Size * Family switch
        {
            "Segoe UI" => 1.33, "Calibri" or "Carlito" => 1.221, "Verdana" => 1.215, "Tahoma" => 1.207, "DejaVu Sans" => 1.164, "Courier New" or "Liberation Mono" => 1.133,
            "Times New Roman" or "Liberation Serif" => 1.107, "Arial" or "Helvetica" or "Liberation Sans" => 1.117, _ => 1.17,
        };

        string? Ground => OdfUnits.Color(Styled(OdfNs.Fo + "background-color"));

        /// <summary>The color of its border; null where it has none.</summary>
        string? Border(string usual)
        {
            var said = Styled(OdfNs.Fo + "border");
            return said is null || !said.Contains("none", StringComparison.Ordinal) && !said.Contains("hidden", StringComparison.Ordinal)
                ? said?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(OdfUnits.Color).FirstOrDefault(c => c != null) ?? usual : null;
        }

        public XElement? Drawn(XElement? click)
        {
            var made = Kind switch
            {
                "fixed-text" => Label(),
                "button" => One(Ground ?? "C0C0C0", (Shade, 0.25), Words([Unmarked(this["label"])], Anchor(Upright, "ctr"), align ?? "center", 0.4, wraps: false, above: 0.25)),
                "checkbox" or "radio" => Choice(),
                "listbox" when !Is("dropdown") => List(Entries("option"), Chosen(), 0),
                "combobox" when !Is("dropdown") => List(Entries("item"), -1, Math.Min(height, Line + 4)),
                "listbox" => Field([Chosen() is >= 0 and var at ? Entries("option")[at] : ""]),
                "textarea" => Area(),
                "frame" => Frame(),
                "scroll" => Bar(),
                "spin" => Spin(),
                "grid" => Grid(),
                "image" or "image-frame" => Picture(click),
                _ => Field([Shown()]),
            };
            if (made == null)
                return null;
            // The control's own name and number, and what a click does; one that is not to be printed is there and not seen.
            var name = owner.Named(control, sheet, "Control", click);
            if (this["printable"] == "false")
                name.SetAttributeValue("hidden", 1);
            var described = made.Elements().First().Element(P + "cNvPr")!;
            if ((string?)described.Attribute("descr") is { } said && name.Attribute("descr") == null)
                name.SetAttributeValue("descr", said);
            described.ReplaceWith(name);
            return made;
        }

        // Shapes.

        static XElement? Filled(string? color) => color != null ? new XElement(A + "solidFill", OdfPaint.Color(color)) : new XElement(A + "noFill");

        static XElement Lined((string Color, double Width)? line) => line is var (color, thick) ? new XElement(A + "ln", new XAttribute("w", OdfUnits.Emu(thick)), Filled(color)) : new XElement(A + "ln", new XElement(A + "noFill"));

        XElement Shape(XElement transform, XElement geometry, string? fill, (string Color, double Width)? line, XElement? words) =>
            new(P + "sp", new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", "Part")), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")),
                new XElement(P + "spPr", transform, geometry, Filled(fill), Lined(line)), words);

        /// <summary>The whole control as one shape.</summary>
        XElement One(string? fill, (string Color, double Width)? line, XElement? words) => Shape(place.Transform(), Preset("rect"), fill, line, words);

        /// <summary>A part of the control, its place measured from the control's corner.</summary>
        XElement Part(double x, double y, double w, double h, string? fill, (string Color, double Width)? line, XElement? words = null, string form = "rect") =>
            Shape(new OdfPlace(x, y, Math.Max(0, w), Math.Max(0, h)).Transform(), Preset(form), fill, line, words);

        /// <summary>Lines from point to point, or areas between them.</summary>
        XElement Path(double w, double h, string? fill, (string Color, double Width)? line, params ReadOnlySpan<(double X, double Y)[]> runs)
        {
            var path = new XElement(A + "path", new XAttribute("w", OdfUnits.Emu(w)), new XAttribute("h", OdfUnits.Emu(h)), fill == null ? new XAttribute("fill", "none") : null);
            foreach (var run in runs)
            {
                for (var i = 0; i < run.Length; i++)
                    path.Add(new XElement(A + (i > 0 ? "lnTo" : "moveTo"), new XElement(A + "pt", new XAttribute("x", OdfUnits.Emu(run[i].X)), new XAttribute("y", OdfUnits.Emu(run[i].Y)))));
                if (fill != null)
                    path.Add(new XElement(A + "close"));
            }
            return Shape(new OdfPlace(0, 0, w, h).Transform(), new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
                new XElement(A + "rect", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", "r"), new XAttribute("b", "b")), new XElement(A + "pathLst", path)), fill, line, null);
        }

        XElement Group(params IEnumerable<XElement?> parts)
        {
            var box = place.Transform();
            box.Add(new XElement(A + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "chExt", box.Element(A + "ext")!.Attributes()));
            return new XElement(P + "grpSp", new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr"), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")), new XElement(P + "grpSpPr", box), parts);
        }

        // Words.

        /// <summary>
        /// The text of one of its shapes (p:txBody); null for none. Lines that do not wrap are cut at the shape's edge. Word would make its box
        /// as wide as such a line: there it has room for one line only, and what does not fit into it stands on another one nobody sees.
        /// </summary>
        /// <param name="within">How high the shape is; 0 for the control's own height.</param>
        XElement? Words(IReadOnlyList<string> lines, string anchor, string across, double beside, bool wraps, double above = 0, double within = 0, double wide = 0, string? ink = null, OdfLook? of = null)
        {
            if (lines.All(l => l.Length == 0))
                return null;
            var tall = within > 0 ? within : height;
            var single = !wraps && lines.Count == 1;
            var (top, bottom, held) = (above, above, anchor);
            if (owner.silent && single)
            {
                var spare = Math.Max(0, tall - 1.35 * Line);
                (top, bottom) = anchor switch { "ctr" => (spare / 2, spare / 2), "b" => (spare, above), _ => (above, spare) };
                // Without a place to break at it is the last letters that are cut off, not the last word.
                if (lines[0].Length * Size * 0.5 > ((wide > 0 ? wide : width) - 2 * beside) * 0.8)
                {
                    lines = [lines[0].Replace(' ', '\u00A0')];
                    // Its rest stands on a line nobody sees, which must not lift it: it has its place by the room above it.
                    if (anchor == "ctr")
                        (held, top, bottom) = ("t", Math.Max(0, (tall - Line) / 2), Math.Max(0, (tall - 1.7 * Line) / 2));
                }
            }
            var body = new XElement(A + "bodyPr", new XAttribute("vertOverflow", "clip"), new XAttribute("horzOverflow", "clip"), new XAttribute("wrap", wraps || owner.silent ? "square" : "none"),
                new XAttribute("lIns", OdfUnits.Emu(beside)), new XAttribute("tIns", OdfUnits.Emu(top)), new XAttribute("rIns", OdfUnits.Emu(across is "start" or "left" ? 0 : beside)), new XAttribute("bIns", OdfUnits.Emu(bottom)),
                new XAttribute("anchor", held), new XElement(A + "noAutofit"));
            var paragraph = OdfLook.Empty.With(new XElement("said", new XAttribute(OdfNs.Fo + "text-align", across), new XAttribute(OdfNs.Fo + "margin", "0cm"), new XAttribute(OdfNs.Fo + "margin-left", "0cm"),
                new XAttribute(OdfNs.Fo + "margin-right", "0cm"), new XAttribute(OdfNs.Fo + "margin-top", "0cm"), new XAttribute(OdfNs.Fo + "margin-bottom", "0cm"), new XAttribute(OdfNs.Fo + "text-indent", "0cm"),
                new XAttribute(OdfNs.Fo + "line-height", "100%")));
            var written = ink != null ? letters.With(new XElement("said", new XAttribute(OdfNs.Fo + "color", "#" + ink))) : of ?? letters;
            var holder = new XElement(OdfNs.Draw + "text-box", lines.Select(line => new XElement(OdfNs.Text + "p", Spaced(line))));
            if (owner.silent)
            {
                var spoken = new XElement(P + "txBody", body);
                spoken.AddAnnotation(new Speech(control, holder) { Looks = (paragraph, written) });
                return spoken;
            }
            return new XElement(P + "txBody", body, new XElement(A + "lstStyle"), owner.text.Paragraphs(holder, new TextPlace
            {
                Part = sheet.Part, Master = sheet.Master, Below = _ => (paragraph, written), Page = sheet.Number, Known = level => owner.common[Math.Clamp(level, 0, 8)],
            }));
        }

        /// <summary>A line whose spaces all count.</summary>
        static string Spaced(string line) => line.Replace("  ", " \u00A0", StringComparison.Ordinal).Replace('\t', ' ');

        // Kinds.

        /// <summary>A field of one line, its words in the middle of its height.</summary>
        XElement Field(IReadOnlyList<string> words) => One(Ground, Border(Black) is { } color ? (color, Hair) : null, Words(words, "ctr", align ?? "start", Inset, wraps: false));

        /// <summary>A field of several lines; one for texts with looks of their own holds them itself.</summary>
        XElement Area()
        {
            var words = form.Elements(OdfNs.Text + "p").Select(p => p.Value).ToList();
            if (words.Count == 0 || bound != null)
                words = [.. Value().Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n', '\r')];
            return One(Ground, Border(Shade) is { } color ? (color, Hair) : null, Words(words, "t", align ?? "start", Inset, wraps: true, above: 1.4));
        }

        static string Anchor(string? upright, string usual) => upright switch { "top" => "t", "middle" => "ctr", "bottom" => "b", _ => usual };

        XElement Label()
        {
            var several = Is("multi-line") || Property(form, "MultiLine") == "true";
            return One(Ground, Styled(OdfNs.Fo + "border") != null && Border(Black) is { } color ? (color, Hair) : null,
                Words(several ? Unmarked(this["label"]).Split('\n') : [Unmarked(this["label"]).Replace('\n', ' ')], Anchor(Upright, "t"), align ?? "start", 0, wraps: several));
        }

        /// <summary>A box to check or a button to choose with, and its label. Where nothing is said of it both stand at the top.</summary>
        XElement Choice()
        {
            const double Sign = 8.5, Beside = 11.5;
            var several = Is("multi-line") || Property(form, "MultiLine") == "true";
            // The sign stands in the middle of the label's first line, whichever way that stands in the control.
            var middle = Upright switch { "top" => Line / 2, "bottom" => height - Line / 2, "middle" => height / 2, _ => Sign / 2 };
            var tall = several ? height : 2 * Math.Max(Line, Sign);
            var label = Words(several ? Unmarked(this["label"]).Split('\n') : [Unmarked(this["label"]).Replace('\n', ' ')], several ? Anchor(Upright, "t") : "ctr", align ?? "start", 0, wraps: several, within: tall, wide: width - Beside);
            var state = Kind == "radio" ? bound != null ? bound == this["value"] ? "checked" : null : Is("current-selected") || this["current-selected"] == null && Is("selected") && !Told ? "checked" : null
                : bound != null ? bound is "true" or "1" ? "checked" : null : this["current-state"] ?? (Told ? null : this["state"]);
            var y = middle - Sign / 2;
            // A background is not theirs: only their signs are filled.
            var parts = new List<XElement?> { Part(0, 0, width, height, null, null) };
            if (Kind == "radio")
            {
                parts.Add(Part(0.3, y + 0.35, 7.8, 7.8, White, (Black, 0.6), form: "ellipse"));
                if (state == "checked")
                    parts.Add(Part(1.2, y + 1.25, 6, 6, Black, null, form: "ellipse"));
            }
            else
            {
                parts.Add(Part(0.3, y + 0.3, 7.9, 7.9, state == "unknown" ? "C0C0C0" : White, (Black, 0.6)));
                if (state == "checked")
                {
                    var cross = Path(Sign, Sign, null, (Black, 0.6), [(1.5, 1.5), (6.95, 6.9)], [(6.95, 1.5), (1.5, 6.9)]);
                    cross.Descendants(A + "off").First().SetAttributeValue("y", OdfUnits.Emu(y));
                    parts.Add(cross);
                }
            }
            if (label != null)
                parts.Add(Part(Beside, several ? 0 : middle - tall / 2, width - Beside, tall, null, null, label));
            return Group(parts);
        }

        List<string> Entries(string kind) => entries ?? [.. form.Elements(F + kind).Select(e => (string?)e.Attribute(F + "label") ?? "")];

        /// <summary>The place of the entry a list has chosen, -1 for none.</summary>
        int Chosen()
        {
            if (entries != null)
                return entries.IndexOf(bound ?? "\0");
            var options = form.Elements(F + "option").ToList();
            if (bound != null)
                return options.FindIndex(o => ((string?)o.Attribute(F + "value") ?? (string?)o.Attribute(F + "label")) == bound);
            var chosen = options.FindIndex(o => (string?)o.Attribute(F + "current-selected") == "true");
            return chosen >= 0 || Told ? chosen : options.FindIndex(o => (string?)o.Attribute(F + "selected") == "true");
        }

        /// <summary>The entries of a list that have room, the chosen one white on black, and the field over them some lists have.</summary>
        XElement List(List<string> entries, int chosen, double field)
        {
            var rows = Math.Max(1, (int)((height - field) / Line + 0.05));
            var box = Border(Black) is { } color ? (color, Hair) : ((string, double)?)null;
            var shown = entries.Take(rows).ToList();
            var words = Words([.. shown.Select((e, i) => i == chosen ? "" : e)], "t", align ?? "start", Inset, wraps: false, within: height - field);
            if (field == 0 && (chosen < 0 || chosen >= shown.Count))
                return One(Ground, box, words);
            List<XElement?> parts = [Part(0, 0, width, height, Ground, box, field == 0 ? words : null)];
            if (field > 0)
            {
                parts.Add(Part(0, 0, width, field, null, box, Words([Value()], "ctr", align ?? "start", Inset, wraps: false, within: field)));
                parts.Add(words != null ? Part(0, field, width, height - field, null, null, words) : null);
            }
            if (chosen >= 0 && chosen < shown.Count)
                parts.Add(Part(0, chosen * Line, width, Math.Min(Line + 1.5, height - chosen * Line), Black, null, Words([shown[chosen]], "t", align ?? "start", Inset, wraps: false, within: Line + 1.5, ink: White)));
            return Group(parts);
        }

        /// <summary>A box around others, its label in the line at its top.</summary>
        XElement Frame()
        {
            var label = Unmarked(this["label"]);
            var top = Line / 2;
            // What the label is wide nobody knows here: it covers the line behind it, as far as its letters reach.
            var words = Words([label], "ctr", "start", 0, wraps: false, within: Line);
            var gap = label.Length == 0 ? 0 : label.Sum(c => char.IsUpper(c) || c is 'm' or 'w' ? 0.66 : c is 'i' or 'l' or 't' or 'f' or 'r' or ' ' or '.' or ',' ? 0.3 : 0.55) * Size + 0.6;
            (double, double)[] around = gap > 0 ? [(1.27 + gap, top), (width, top), (width, height), (0, height), (0, top), (1.07, top)] : [(0, top), (width, top), (width, height), (0, height), (0, top + 0.001)];
            return Group(Part(0, 0, width, height, null, null), Path(width, height, null, ("808080", 0.25), around), words != null ? Part(1.27, 0, Math.Max(width - 2.5, 1), Line, null, null, words) : null);
        }

        double Number(string name, double otherwise) => OdfUnits.Number(this[name]) ?? otherwise;

        /// <summary>The value a bar or a pair of buttons stands at.</summary>
        double Standing => Number("current-value", Told ? 0 : Number("value", 0));

        /// <summary>A bar to scroll with: a button at each end, and between them the thumb at its share.</summary>
        XElement Bar()
        {
            var down = this["orientation"] == "vertical";
            var (along, across) = down ? (height, width) : (width, height);
            var (least, most) = (Number("min-value", 0), Number("max-value", 100));
            var share = most > least ? Math.Clamp((Standing - least) / (most - least), 0, 1) : 0;
            var side = Math.Min(across, along / 2);
            var free = along - 2 * side;
            // The thumb is as long as a page is of the whole, and never less than a sliver.
            var page = OdfUnits.Number(this["page-step-size"]) ?? 0;
            var thumb = Math.Clamp(most - least + page > 0 ? free * page / (most - least + page) : 0, Math.Min(free, 1.5), free);
            XElement At(double start, double length, string fill) => down ? Part(0, start, across, length, fill, (Shade, 0.25)) : Part(start, 0, length, across, fill, (Shade, 0.25));
            var face = Ground ?? Face;
            return Group([Part(0, 0, width, height, "F7F7F7", null), At(0, side, face), At(along - side, side, face), free > 0 ? At(side + share * (free - thumb), thumb, face) : null,
                Arrow(down ? "up" : "left", down ? across / 2 : side / 2, down ? side / 2 : across / 2, Math.Min(side, across) * 0.43, share > 0 ? Black : Shade),
                Arrow(down ? "down" : "right", down ? across / 2 : along - side / 2, down ? along - side / 2 : across / 2, Math.Min(side, across) * 0.43, share < 1 ? Black : Shade)]);
        }

        /// <summary>Two buttons to count up and down with.</summary>
        XElement Spin()
        {
            var down = this["orientation"] == "vertical";
            var (value, least, most) = (Standing, Number("min-value", 0), Number("max-value", 100));
            var (w, h) = down ? (width, height / 2) : (width / 2, height);
            var (size, face) = (Math.Min(w, h) * 0.48, Ground ?? Face);
            return Group(Part(0, 0, width, height, face, (Dark, 0.25)), down ? Part(0, h, width, h, face, (Dark, 0.25)) : Part(w, 0, w, height, face, (Dark, 0.25)),
                Arrow(down ? "up" : "left", w / 2, h / 2, size, (down ? value < most : value > least) ? Black : Shade),
                Arrow(down ? "down" : "right", down ? w / 2 : w * 1.5, down ? h * 1.5 : h / 2, size, (down ? value > least : value < most) ? Black : Shade));
        }

        /// <summary>A triangle about a point, half as far to its tip as it is wide.</summary>
        XElement Arrow(string way, double x, double y, double half, string color)
        {
            var (left, top) = (x - half, y - half / 2);
            (double, double)[] points = way switch
            {
                "up" => [(half, 0), (0, half), (2 * half, half)],
                "down" => [(half, half), (0, 0), (2 * half, 0)],
                "left" => [(0, half), (half, 0), (half, 2 * half)],
                _ => [(half, half), (0, 0), (0, 2 * half)],
            };
            if (way is "left" or "right")
                (left, top) = (x - half / 2, y - half);
            var (w, h) = way is "left" or "right" ? (half, 2 * half) : (2 * half, half);
            var made = Path(w, h, color, null, points);
            var off = made.Descendants(A + "off").First();
            off.SetAttributeValue("x", OdfUnits.Emu(left));
            off.SetAttributeValue("y", OdfUnits.Emu(top));
            return made;
        }

        /// <summary>
        /// A table for the rows of a database: the names of its columns, a mark before each row, and the rows whoever opened the database
        /// put into it (fs:row with an fs:cell for each column).
        /// </summary>
        XElement Grid()
        {
            const double Heading = 15, Marks = 18.1;
            // A row is as high as its letters in whole points of the screen, and four more; columns are so many tenths of a millimetre wide, those that say nothing by the size
            // of the letters. The names of the columns are in the letters of the system (measured).
            var tall = Math.Round(Size * 4 / 3);
            var (above, below) = Family switch { "Segoe UI" => (1.079, 0.251), "Times New Roman" or "Liberation Serif" => (0.891, 0.216), _ => (0.905, 0.212) };
            var row = Math.Round((Math.Round(tall * above) + Math.Round(tall * below) + 4) * 254 / 96) * 72 / 254;
            var system = letters.With(new XElement("said", new XAttribute(OdfNs.Fo + "font-family", "Segoe UI"), new XAttribute(OdfNs.Fo + "font-size", "9pt")));
            var columns = form.Elements(F + "column").Where(c => c.Elements().FirstOrDefault(e => e.Name.Namespace == F && e.Name.LocalName != "properties") is not { } inner || Property(inner, "Hidden") != "true").ToList();
            var rows = form.Elements(Wml.Own + "row").ToList();
            List<XElement?> parts = [Part(0, 0, width, height, Ground ?? White, Border(Dark) is { } color ? (color, Hair) : null), Part(0, 0, width, Math.Min(Heading, height), Face, (Dark, 0.1)), Part(0, 0, Math.Min(Marks, width), height, Ground ?? Face, (Black, 0.1))];
            for (var i = 0; i < rows.Count && Heading + i * row < height; i++)
                parts.Add(Part(0, Heading + i * row, Math.Min(Marks, width), Math.Min(row, height - Heading - i * row), Ground ?? Face, (Shade, 0.1)));
            var x = Marks;
            for (var c = 0; c < columns.Count && x < width; c++)
            {
                var inner = columns[c].Elements().FirstOrDefault(e => e.Name.Namespace == F && e.Name.LocalName != "properties");
                var wide = Math.Min(OdfUnits.Number(inner != null ? Property(inner, "Width") : null) * 72 / 254 ?? Size * 4.2, width - x);
                var name = (string?)columns[c].Attribute(F + "label") ?? (string?)columns[c].Attribute(F + "name") ?? "";
                parts.Add(Part(x, 0, wide, Math.Min(Heading, height), null, (Dark, 0.1), Words([Unmarked(name)], "ctr", "center", 1, wraps: false, within: Heading, wide: wide, of: system)));
                for (var i = 0; i < rows.Count && Heading + i * row < height; i++)
                {
                    var cell = rows[i].Elements(Wml.Own + "cell").ElementAtOrDefault(c)?.Value ?? "";
                    var high = Math.Min(row, height - Heading - i * row);
                    parts.Add(Part(x, Heading + i * row, wide, high, null, (Shade, 0.1), high < row / 2 ? null : Words([cell], "ctr", (string?)rows[i].Elements(Wml.Own + "cell").ElementAtOrDefault(c)?.Attribute(OdfNs.Fo + "text-align") ?? "start", 0.2, wraps: false, within: high, wide: wide)));
                }
                x += wide;
            }
            return Group(parts);
        }

        /// <summary>A picture, or a button that shows one: the border every field has around it.</summary>
        XElement? Picture(XElement? click)
        {
            if (this["image-data"] is { Length: > 0 } picture && owner.Frame(new XElement(OdfNs.Draw + "frame", control.Attributes(), new XElement(OdfNs.Draw + "image", new XAttribute(OdfNs.XLink + "href", picture))), sheet, click).FirstOrDefault() is { } made)
            {
                if (made.Element(P + "spPr") is { } properties && Border(Black) is { } color)
                {
                    properties.Elements(A + "ln").Remove();
                    if (properties.Elements().FirstOrDefault(e => e.Name.LocalName is "effectLst" or "effectDag" or "scene3d" or "sp3d" or "extLst") is { } next)
                        next.AddBeforeSelf(Lined((color, Hair)));
                    else
                        properties.Add(Lined((color, Hair)));
                }
                return made.Elements().First().Element(P + "cNvPr") != null ? made : null;
            }
            return One(null, Border(Black) is { } line ? (line, Hair) : null, null);
        }

        // Values.

        /// <summary>
        /// Whether what the file does not say of a control's present value is said to be nothing: LibreOffice leaves out the value of a field
        /// that is empty, though it has one it begins with; for the standard that one counts then.
        /// </summary>
        bool Told => owner.document.Generator.Contains("Office", StringComparison.OrdinalIgnoreCase);

        /// <summary>The value of a field as the file has it.</summary>
        string Value() => bound ?? this["current-value"] ?? (Told ? null : this["value"]) ?? "";

        string Shown()
        {
            var value = Value();
            switch (Kind)
            {
                case "password":
                    var typed = value.Length > 0 ? value : Property(form, "Text") ?? "";
                    return new string(this["echo-char"] is { Length: > 0 } sign ? sign[0] : '*', typed.Length);
                case "pattern":
                    return value.Length > 0 ? value : Property(form, "Text") ?? "";
                case "currency":
                    if ((OdfUnits.Number(value) ?? OdfUnits.Number(Property(form, "Value")) ?? OdfUnits.Number(Property(form, "DefaultValue"))) is not { } amount)
                        return value;
                    var money = Formatted(amount, Decimals(2));
                    var unit = Property(form, "CurrencySymbol") is { Length: > 0 } own ? own : CultureInfo.CurrentCulture.NumberFormat.CurrencySymbol;
                    // Where the field does not say it, the sign stands on the side the reader's language has it (measured).
                    return Property(form, "PrependCurrencySymbol") is { } side ? side == "true" ? unit + " " + money : money + " " + unit
                        : Culture.Get(CultureInfo.CurrentCulture.Name).Words.CurrencyAfter ? money + " " + unit : unit + " " + money;
                case "number":
                    return OdfUnits.Number(value) is { } number ? Formatted(number, Code() ?? Decimals(2)) : value;
                case "formatted-text":
                    return OdfUnits.Number(value) is { } any && Code() is not "@" ? Formatted(any, Code() ?? "General") : value;
                case "date":
                    if (Day(value) is not { } day)
                        return value;
                    // Cells have no days before 1900, fields do.
                    var code = Dated(Code());
                    return day.Year > 1900 ? Formatted(day.ToOADate(), code) : day.ToString(code.Contains("mmm", StringComparison.Ordinal) ? "D" : code.Replace('m', 'M'), CultureInfo.CurrentCulture);
                case "time":
                    // A clock of a field has two digits for each part, whatever the style has, and nothing before its half of the day.
                    return Hour(value) is not { } hour ? value : Formatted(hour, Code() is not { } clock ? "hh:mm" : clock.Contains("[h", StringComparison.Ordinal) ? clock
                        : "hh:mm" + (clock.Contains('s') ? ":ss" : "") + (clock.Contains("AM/PM", StringComparison.Ordinal) ? "AM/PM" : ""));
                default:
                    // The lines of a text stand one behind the other in a field of one line, without anything between them (measured).
                    return value.ReplaceLineEndings("");
            }
        }

        string Decimals(int usual) => (Property(form, "ShowThousandsSeparator") == "true" ? "#,##0" : "0") + ((OdfUnits.Whole(Property(form, "DecimalAccuracy")) ?? usual) is > 0 and < 20 and var places ? "." + new string('0', places) : "");

        /// <summary>
        /// The code of a field for days: LibreOffice's have the parts in the order their style says, two digits for the day and the month and the
        /// signs of the reader's dates between them, but for the standard's "2020-03-04"; with a word in it, it is the reader's long date.
        /// </summary>
        static string Dated(string? code)
        {
            // Without a style it is the reader's short date, whose day and month have two digits in a field too (measured).
            code ??= Culture.Get(CultureInfo.CurrentCulture.Name).Words.BuiltIn[14];
            if (code.Contains("mmm", StringComparison.Ordinal) || code.Contains("ddd", StringComparison.Ordinal))
                return Culture.Get(CultureInfo.CurrentCulture.Name).Words.LongDate;
            var order = string.Concat(code.Where(c => c is 'y' or 'm' or 'd').Distinct());
            return order.Length < 3 ? code : string.Join(order[0] == 'y' && code.Contains('-') ? "\\-" : "/", order.Select(c => c != 'y' ? new string(c, 2) : code.Contains("yyy", StringComparison.Ordinal) ? "yyyy" : "yy"));
        }

        /// <summary>The code of the data style its style names; null for none.</summary>
        string? Code()
        {
            if ((string?)style?.Element.Attribute(OdfNs.Style + "data-style-name") is not { Length: > 0 } name)
                return null;
            if (owner.formats == null)
            {
                owner.formats = new OdsStyles { ByOthers = !owner.document.ByOffice && !owner.document.Ours };
                foreach (var root in owner.document.Roots)
                    owner.formats.Read(root, content: true);
            }
            return owner.formats.DataStyle(name) is { } data ? OdsNumberFormats.Code(owner.formats, data) : null;
        }

        /// <summary>A number as a code shows it to the reader; a day without one as short dates stand in the reader's language.</summary>
        string Formatted(double number, string? code)
        {
            var culture = Culture.Get(CultureInfo.CurrentCulture.Name);
            var format = code == null ? NumberFormat.BuiltIn(14, culture) : NumberFormat.TryParse(code, out var said) ? said : NumberFormat.General;
            return format.Format(CellValue.From(number), culture).Text;
        }

        /// <summary>A day, said as "2023-05-04", in older files as 20230504.</summary>
        static DateTime? Day(string said) => DateTime.TryParse(said, CultureInfo.InvariantCulture, DateTimeStyles.None, out var day)
            || DateTime.TryParseExact(said, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out day) ? day : null;

        /// <summary>A time as a part of a day: said as "PT15H7M9S", in older files as 15070900.</summary>
        static double? Hour(string said)
        {
            if (said.StartsWith('P') || said.Contains(':', StringComparison.Ordinal))
                return (said[0] == 'P' ? OdfUnits.Seconds(said) : TimeSpan.TryParse(said, CultureInfo.InvariantCulture, out var time) ? time.TotalSeconds : null) / 86400;
            return OdfUnits.Whole(said) is >= 0 and < 24_000_000 and var digits ? (digits / 1_000_000 * 3600 + digits / 10_000 % 100 * 60 + digits / 100 % 100 + digits % 100 / 100.0) / 86400 : null;
        }
    }
}

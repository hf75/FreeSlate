using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Text;

namespace FreeSlate.Odf;

/// <summary>
/// The text of shapes, from the looks the engine sets it with to the paragraphs, lists and spans of OpenDocument: the counterpart
/// of <see cref="OdfText"/>. Every property is said in the automatic styles, so that a text looks the same whatever stands below it.
/// </summary>
sealed class OdfTextWriter(OdfOutput output)
{
    static XName Text(string name) => OdfNs.Text + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Fo(string name) => OdfNs.Fo + name;

    /// <summary>Where a link of a text leads, as an address; null for one that says nothing here.</summary>
    public required Func<XElement, string?> Address { get; init; }

    /// <summary>An equation in a text as the frame that stands in the line; null for one that cannot be said.</summary>
    public Func<XElement, TextRenderer.RunLook, XElement?>? Equation { get; init; }

    /// <summary>The picture of a label, by the element that names it (a:buBlip).</summary>
    public Func<XElement, byte[]?>? Picture { get; init; }

    /// <summary>The kinds of numbers DrawingML names, as OpenDocument says them: format, what stands before and behind.</summary>
    static readonly Dictionary<string, (string Format, string Before, string After)> Schemes = Schemed();

    static Dictionary<string, (string, string, string)> Schemed()
    {
        var all = new Dictionary<string, (string, string, string)>(StringComparer.Ordinal);
        foreach (var (name, format) in new[] { ("alphaLc", "a"), ("alphaUc", "A"), ("romanLc", "i"), ("romanUc", "I"), ("arabic", "1"), ("thaiAlpha", "ก, ข, ค, ..."), ("thaiNum", "๑, ๒, ๓, ..."), ("hindiNum", "१, २, ३, ...") })
        {
            all[name + "Period"] = (format, "", ".");
            all[name + "ParenR"] = (format, "", ")");
            all[name + "ParenBoth"] = (format, "(", ")");
            all[name + "Plain"] = (format, "", "");
        }
        foreach (var name in new[] { "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain" })
            all[name] = ("①, ②, ③, ...", "", "");
        foreach (var name in new[] { "ea1Chs", "ea1Cht", "ea1JpnKor" })
        {
            all[name + "Plain"] = ("一, 二, 三, ...", "", "");
            all[name + "Period"] = ("一, 二, 三, ...", "", ".");
        }
        all["ea1JpnChsDbPeriod"] = ("一, 二, 三, ...", "", "．");
        all["arabicDbPlain"] = ("１, ２, ３, ...", "", "");
        all["arabicDbPeriod"] = ("１, ２, ３, ...", "", "．");
        all["arabic1Minus"] = ("أ, ب, ت, ...", "", "-");
        all["arabic2Minus"] = ("ا, ب, ج, ...", "", "-");
        all["hebrew2Minus"] = ("א, ב, ג, ...", "", "-");
        all["hindiAlphaPeriod"] = ("अ, आ, इ, ...", "", ".");
        all["hindiAlpha1Period"] = ("क, ख, ग, ...", "", ".");
        return all;
    }

    /// <summary>The paragraphs of a text, those with a label within lists.</summary>
    public List<XElement> Paragraphs(TextRenderer.Looks looks)
    {
        var result = new List<XElement>();
        // The list that runs, by the name of its style, and the last number at each of its levels.
        XElement? list = null;
        string? running = null;
        var numbers = new int[10];
        foreach (var paragraph in looks.Paragraphs())
        {
            if (!paragraph.Speaks || paragraph.Label is not { } label || ListStyle(looks, paragraph) is not var (style, start))
            {
                result.Add(Paragraph(paragraph));
                (list, running) = (null, null);
                continue;
            }
            var written = Paragraph(paragraph, listed: true);
            if (list == null || running != style)
            {
                list = new XElement(Text("list"), new XAttribute(Text("style-name"), style));
                result.Add(list);
                running = style;
                numbers = new int[10];
            }
            // The item stands in the last item of the level above it, as deep as its level is.
            var holder = list;
            for (var i = 0; i < paragraph.Level; i++)
            {
                if (holder.Elements(Text("list-item")).LastOrDefault() is not { } item)
                    holder.Add(item = new XElement(Text("list-item")));
                if (item.Elements().LastOrDefault() is not { } last || last.Name != Text("list"))
                    item.Add(last = new XElement(Text("list")));
                holder = last;
            }
            var numbered = new XElement(Text("list-item"));
            if (paragraph.Number > 0)
            {
                var next = numbers[paragraph.Level] == 0 ? start : numbers[paragraph.Level] + 1;
                if (paragraph.Number != next)
                    numbered.Add(new XAttribute(Text("start-value"), paragraph.Number));
                numbers[paragraph.Level] = paragraph.Number;
            }
            for (var i = paragraph.Level + 1; i < numbers.Length; i++)
                numbers[i] = 0;
            numbered.Add(written);
            holder.Add(numbered);
        }
        return result;
    }

    /// <summary>The levels of a text's lists as a text without words of its own has them.</summary>
    public List<XElement> Levels(TextRenderer.Looks looks) => [.. Enumerable.Range(0, 9).Select(i => looks.Level(i) is var level ? Level(level, level.First, i) : null).OfType<XElement>()];

    /// <summary>The style of the list a paragraph stands in, its levels as the text around it has them and its own as it says; and the number its level starts with.</summary>
    (string Name, int Start)? ListStyle(TextRenderer.Looks looks, TextRenderer.ParagraphLook paragraph)
    {
        var levels = new List<XElement>();
        for (var i = 0; i < 9; i++)
        {
            var level = i == paragraph.Level ? paragraph : looks.Level(i);
            if (Level(level, level.First, i) is { } said)
                levels.Add(said);
            else if (i == paragraph.Level)
                return null;
        }
        return (output.Styles.List(levels), paragraph.Label?.Int("startAt") ?? 1);
    }

    /// <summary>Whether a paragraph's label hangs beside its text: the level of its list says then where both stand, which is what gives the label its room everywhere.</summary>
    static bool Hangs(TextRenderer.ParagraphLook paragraph) => paragraph.Label != null && paragraph.Length("indent") < 0;

    /// <summary>A level of a list as its paragraphs say it: the label, and its place where it hangs beside the text; else that is the paragraph's affair.</summary>
    XElement? Level(TextRenderer.ParagraphLook paragraph, TextRenderer.RunLook letters, int level)
    {
        if (paragraph.Label is not { } label)
            return null;
        var at = new XAttribute(Text("level"), level + 1);
        var (ahead, room) = Hangs(paragraph) ? (Math.Max(0, paragraph.Length("marL") + paragraph.Length("indent")), -paragraph.Length("indent")) : (0, 0);
        var place = new XElement(Style("list-level-properties"), new XAttribute(Text("space-before"), OdfUnits.PointText(ahead)), new XAttribute(Text("min-label-width"), OdfUnits.PointText(room)));
        if (paragraph.Attribute((Docx.Wml.Own + "signAlign").ToString()) is { } side)
            place.Add(new XAttribute(Fo("text-align"), side == "ctr" ? "center" : "end"));
        var size = letters.Size;
        var share = paragraph.Element("buSzTx", "buSzPct", "buSzPts") switch
        {
            { Name.LocalName: "buSzPct" } percent => (percent.Long("val") ?? 100000) / 100000.0,
            { Name.LocalName: "buSzPts" } points when size > 0 => (points.Long("val") ?? 1200) / 100.0 / size,
            _ => 1,
        };
        if (label.Name.LocalName == "buBlip")
        {
            if (Picture?.Invoke(label) is not { } bytes)
                return null;
            var (w, h) = OdfPictures.Size(bytes) ?? (1, 1);
            var height = 0.7 * size * share;
            place.Add(new XAttribute(Fo("width"), OdfUnits.PointText(height * w / h)), new XAttribute(Fo("height"), OdfUnits.PointText(height)), new XAttribute(Style("vertical-pos"), "middle"), new XAttribute(Style("vertical-rel"), "line"));
            return new XElement(Text("list-level-style-image"), at, OdfOutput.Link(output.Picture(bytes)), place);
        }
        // The label has the color of the first letters where it names none; a program that is told of no color takes black.
        var color = paragraph.Element("buClrTx", "buClr") is { Name.LocalName: "buClr" } own && letters.Text.ColorOf(own) is { } named ? named : letters.Color;
        var font = paragraph.Element("buFontTx", "buFont") is { Name.LocalName: "buFont" } said ? letters.Text.FamilyOf(said) : null;
        var look = new XElement(Style("text-properties"), new XAttribute(Fo("color"), color.ToHex()), new XAttribute(Fo("font-size"), OdfUnits.PercentText(share)));
        if (label.Name.LocalName == "buChar")
        {
            var sign = label.Str("char") ?? "";
            if (sign.Length == 0)
                return null;
            var first = sign.EnumerateRunes().First().ToString();
            look.Add(Family(font ?? letters.Family(FontSlot.Latin) ?? "Arial", ""));
            return new XElement(Text("list-level-style-bullet"), at, new XAttribute(Text("bullet-char"), first), place, look);
        }
        var (format, before, after) = Schemes.GetValueOrDefault(label.Str("type") ?? "arabicPeriod", ("1", "", "."));
        if (font != null)
            look.Add(Family(font, ""));
        return new XElement(Text("list-level-style-number"), at, new XAttribute(Style("num-format"), format), before.Length > 0 ? new XAttribute(Style("num-prefix"), before) : null, after.Length > 0 ? new XAttribute(Style("num-suffix"), after) : null,
            format is "a" or "A" ? new XAttribute(Style("num-letter-sync"), "true") : null, new XAttribute(Text("start-value"), label.Int("startAt") ?? 1), place, look);
    }

    /// <summary>A font's name for a side of the letters, and that its signs are its own where they are.</summary>
    internal static IEnumerable<XAttribute> Family(string font, string side, bool own = false)
    {
        yield return new XAttribute(side.Length == 0 ? Fo("font-family") : Style("font-family" + side), font.Contains(' ', StringComparison.Ordinal) || font.Any(c => !char.IsAsciiLetterOrDigit(c)) ? "'" + font.Replace("'", "", StringComparison.Ordinal) + "'" : font);
        if (own || font is "Symbol" or "Webdings" || font.StartsWith("Wingdings", StringComparison.Ordinal))
            yield return new XAttribute(Style("font-charset" + side), "x-symbol");
    }

    /// <summary>The distances above and below a paragraph of a slide.</summary>
    static readonly string[] Distances = ["spcBef", "spcAft"];

    /// <summary>What a paragraph says of itself, as the properties of a style.</summary>
    /// <param name="listed">Whether it stands in a list, whose level says where its lines begin if its label hangs beside them.</param>
    public static XElement Properties(TextRenderer.ParagraphLook paragraph, double size, bool listed = false)
    {
        var rtl = paragraph.Attribute("rtl") is "1" or "true";
        listed &= Hangs(paragraph);
        var said = new XElement(Style("paragraph-properties"),
            new XAttribute(Fo("margin-left"), OdfUnits.PointText(listed ? 0 : paragraph.Length("marL"))), new XAttribute(Fo("margin-right"), OdfUnits.PointText(paragraph.Length("marR"))),
            new XAttribute(Fo("text-indent"), OdfUnits.PointText(listed ? 0 : paragraph.Length("indent"))),
            // "start" and "end" mean other sides to older programs where the lines run from the right, "left" and "right" do not.
            new XAttribute(Fo("text-align"), paragraph.Attribute("algn") switch
            {
                "ctr" => "center", "just" or "justLow" or "dist" or "thaiDist" => "justify", "r" => rtl ? "right" : "end", "l" => rtl ? "left" : "start", _ => rtl ? "right" : "start",
            }),
            paragraph.Attribute("algn") is "dist" or "thaiDist" ? new XAttribute(Fo("text-align-last"), "justify") : null,
            new XAttribute(Style("writing-mode"), rtl ? "rl-tb" : "lr-tb"));
        // A share of the line's height is one of the font's; the distances around a paragraph are lengths here.
        string Distance(string which) => OdfUnits.PointText(paragraph.Space(which).Points(size));
        var line = paragraph.Element("lnSpc") != null ? paragraph.Space("lnSpc") : new ParagraphSpace(true, 1);
        said.Add(new XAttribute(Fo("line-height"), line.Percent ? OdfUnits.PercentText(line.Value) : OdfUnits.PointText(line.Value)),
            new XAttribute(Fo("margin-top"), Distance("spcBef")), new XAttribute(Fo("margin-bottom"), Distance("spcAft")));
        // That one goes along with the size of the letters no format of others has a word for.
        foreach (var which in Distances)
        {
            if (paragraph.Space(which) is { Percent: true, Value: > 0 } share)
                said.Add(new XAttribute(Ns.A + which, OdfUnits.PercentText(share.Value)));
        }
        if (paragraph.Attribute("defTabSz") is not null && paragraph.Length("defTabSz") is > 0 and var tab)
            said.Add(new XAttribute(Style("tab-stop-distance"), OdfUnits.PointText(tab)), new XAttribute(OdfNs.Loext + "tab-stop-distance", OdfUnits.PointText(tab)));
        said.Add(new XAttribute(Style("punctuation-wrap"), paragraph.Attribute("hangingPunct") is "0" or "false" ? "simple" : "hanging"),
            new XAttribute(Style("vertical-align"), paragraph.Attribute("fontAlgn") switch { "t" => "top", "ctr" => "middle", "b" => "bottom", "base" => "baseline", _ => "auto" }));
        // Without the rules of East Asian texts a line may begin with any sign.
        if (paragraph.Attribute("eaLnBrk") is "0" or "false")
            said.Add(new XAttribute(Style("line-break"), "normal"));
        if (paragraph.Element("tabLst")?.Elements(Ns.A + "tab").ToList() is { Count: > 0 } stops)
        {
            // The stops are counted from the indent here, from the text's edge in DrawingML.
            var stopsFrom = (Docx.Wml.Own + "stops").ToString();
            var from = paragraph.Length(paragraph.Attribute(stopsFrom) != null ? stopsFrom : "marL");
            said.Add(new XElement(Style("tab-stops"), stops.Select(s => new XElement(Style("tab-stop"), new XAttribute(Style("position"), OdfUnits.PointText((s.Long("pos") ?? 0) / OdfUnits.EmuPerPoint - from)),
                s.Str("algn") switch { "ctr" => new XAttribute(Style("type"), "center"), "r" => new XAttribute(Style("type"), "right"), "dec" => new object[] { new XAttribute(Style("type"), "char"), new XAttribute(Style("char"), ".") }, _ => (object?)null }))));
        }
        return said;
    }

    static readonly HashSet<string> EastAsian = new(StringComparer.OrdinalIgnoreCase) { "ja", "zh", "ko", "yue" },
        Complex = new(StringComparer.OrdinalIgnoreCase) { "ar", "he", "fa", "ur", "yi", "hi", "mr", "ne", "sa", "bn", "pa", "gu", "or", "ta", "te", "kn", "ml", "si", "th", "lo", "bo", "my", "ka", "km", "dv", "ps", "sd", "ug", "syr", "ckb" };

    /// <summary>The properties of letters with another size.</summary>
    public static XElement Sized(XElement said, double size)
    {
        foreach (var name in new[] { Fo("font-size"), Style("font-size-asian"), Style("font-size-complex") })
            said.SetAttributeValue(name, OdfUnits.PointText(size));
        return said;
    }

    /// <summary>What letters say of themselves, as the properties of a style.</summary>
    /// <param name="words">The letters: their scripts choose the font where only the theme names one for them.</param>
    /// <param name="symbols">Whether they are the signs of a symbol font.</param>
    public static XElement Properties(TextRenderer.RunLook run, string words = "", bool symbols = false)
    {
        var said = new XElement(Style("text-properties"));
        var scripts = words.All(c => c < '\u0300') ? [] : Scripts.Split(words);
        void Say(XName name, string value) => said.SetAttributeValue(name, value);
        void All(string name, string value)
        {
            Say(Fo(name), value);
            Say(Style(name + "-asian"), value);
            Say(Style(name + "-complex"), value);
        }
        foreach (var (slot, side) in new[] { (FontSlot.Latin, ""), (FontSlot.EastAsian, "-asian"), (FontSlot.Complex, "-complex") })
        {
            if (symbols && run.Symbols is { Length: > 0 } signs)
                said.Add(Family(signs, side, own: true));
            else if ((run.Family(slot) ?? (scripts.FirstOrDefault(s => s.Slot == slot) is { Text: not null } part && slot != FontSlot.Latin ? run.Scripted(slot, part.Script) : null)) is { Length: > 0 } family)
                said.Add(Family(family, side));
        }
        All("font-size", OdfUnits.PointText(run.Size));
        All("font-weight", run.Flag("b") ? "bold" : "normal");
        All("font-style", run.Flag("i") ? "italic" : "normal");
        // Hollow letters are the outline alone, in its color; white ones with a line round them come next to that.
        var (outline, painted) = (run.Outline, run.Painted);
        var hollow = outline != null && (run.Hollow || painted == null && run.Color is { R: > 0.97, G: > 0.97, B: > 0.97 });
        var color = hollow && Fill.MainColor(outline!.Fill) is { } line ? line : painted != null && OdfPaintWriter.Mean(painted) is { } mean ? mean : run.Color;
        // A color goes with how much of it is seen: that of a style below it may be none.
        Say(Fo("color"), color.ToHex());
        Say(OdfNs.Loext + "opacity", color.A < 0.9995 ? OdfUnits.PercentText(color.A) : "100%");
        Say(Style("text-outline"), hollow ? "true" : "false");
        var (style, type, width) = Underline(run.Underline);
        Say(Style("text-underline-style"), style);
        Say(Style("text-underline-type"), type);
        if (type != "none")
        {
            Say(Style("text-underline-width"), width);
            Say(Style("text-underline-color"), run.UnderlineColor?.ToHex() ?? "font-color");
            if (run.Underline == "words")
                Say(Style("text-underline-mode"), "skip-white-space");
        }
        var strike = run.Attribute("strike");
        Say(Style("text-line-through-style"), strike is "sngStrike" or "dblStrike" ? "solid" : "none");
        Say(Style("text-line-through-type"), strike switch { "sngStrike" => "single", "dblStrike" => "double", _ => "none" });
        Say(Fo("font-variant"), run.Attribute("cap") == "small" ? "small-caps" : "normal");
        Say(Fo("text-transform"), run.Attribute("cap") == "all" ? "uppercase" : "none");
        Say(Fo("letter-spacing"), OdfUnits.Number(run.Attribute("spc")) is { } spacing && spacing != 0 ? OdfUnits.PointText(spacing / 100) : "normal");
        Say(Style("letter-kerning"), OdfUnits.Number(run.Attribute("kern")) is > 0 and var from && from / 100 <= run.Size ? "true" : "false");
        // Raised and lowered letters are drawn at two thirds of their size, unless the file they came from says otherwise.
        var share = OdfUnits.Number(run.Attribute(TextRenderer.RaisedSize)) is { } large ? OdfUnits.PercentText(large / 100000) : null;
        Say(Style("text-position"), OdfUnits.Number(run.Attribute("baseline")) is { } raised && raised != 0
            ? (run.Attribute(TextRenderer.RaisedEvenly) != null ? raised > 0 ? "super" : "sub" : OdfUnits.PercentText(raised / 100000)) + " " + (share ?? "66.6%") : "0% " + (share ?? "100%"));
        Say(Fo("background-color"), run.Highlight?.ToHex() ?? "transparent");
        if (run.Effects?.Element(Ns.A + "outerShdw") is { } shadow && run.Text.ColorOf(shadow) is { } dark)
        {
            var (sin, cos) = Math.SinCos((shadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180);
            var distance = (shadow.Long("dist") ?? 0) / OdfUnits.EmuPerPoint;
            Say(Fo("text-shadow"), $"{OdfUnits.PointText(distance * cos)} {OdfUnits.PointText(distance * sin)} {OdfUnits.PointText((shadow.Long("blurRad") ?? 0) / OdfUnits.EmuPerPoint)} {dark.ToHex()}");
        }
        else
            Say(Fo("text-shadow"), "none");
        if (run.Effects?.Element(Ns.A + "glow") is { } glow && glow.Long("rad") is > 0 and var reach && run.Text.ColorOf(glow) is { } light)
        {
            Say(OdfNs.Loext + "glow-text-radius", OdfUnits.PointText(reach / OdfUnits.EmuPerPoint));
            Say(OdfNs.Loext + "glow-text-color", light.ToHex());
            Say(OdfNs.Loext + "glow-text-transparency", OdfUnits.PercentText(1 - light.A));
        }
        Language(run.Attribute("lang"), said);
        Language(run.Attribute("altLang"), said);
        return said;
    }

    /// <summary>The language of the letters, for the side of them whose it is; a side that has one keeps it.</summary>
    public static void Language(string? tag, XElement said)
    {
        if (tag?.Split('-') is not [{ Length: 2 or 3 } language, ..] parts)
            return;
        var side = EastAsian.Contains(language) ? "-asian" : Complex.Contains(language) ? "-complex" : "";
        var (named, country) = side.Length == 0 ? (Fo("language"), Fo("country")) : (Style("language" + side), Style("country" + side));
        if (said.Attribute(named) != null)
            return;
        said.SetAttributeValue(named, language.ToLowerInvariant());
        said.SetAttributeValue(country, parts.Skip(1).FirstOrDefault(p => p.Length == 2)?.ToUpperInvariant() ?? "none");
    }

    /// <summary>A line under letters by its style, type and width.</summary>
    static (string Style, string Type, string Width) Underline(string? kind) => kind switch
    {
        null or "none" => ("none", "none", "auto"),
        "dbl" => ("solid", "double", "auto"),
        "heavy" => ("solid", "single", "bold"),
        "dotted" => ("dotted", "single", "auto"), "dottedHeavy" => ("dotted", "single", "bold"),
        "dash" => ("dash", "single", "auto"), "dashHeavy" => ("dash", "single", "bold"),
        "dashLong" => ("long-dash", "single", "auto"), "dashLongHeavy" => ("long-dash", "single", "bold"),
        "dotDash" => ("dot-dash", "single", "auto"), "dotDashHeavy" => ("dot-dash", "single", "bold"),
        "dotDotDash" => ("dot-dot-dash", "single", "auto"), "dotDotDashHeavy" => ("dot-dot-dash", "single", "bold"),
        "wavy" => ("wave", "single", "auto"), "wavyHeavy" => ("wave", "single", "bold"), "wavyDbl" => ("wave", "double", "auto"),
        _ => ("solid", "single", "auto"),
    };

    /// <summary>A paragraph with its style; an empty one has the height its mark gives it.</summary>
    public XElement Paragraph(TextRenderer.ParagraphLook paragraph, bool listed = false)
    {
        var first = paragraph.First;
        // An empty last line is as high as the paragraph's own letters.
        var broken = paragraph.Holder.Elements().LastOrDefault(e => e.Name.LocalName is "r" or "fld" or "br" or "m") is { Name.LocalName: "br" };
        var style = output.Styles.Style("paragraph", Properties(paragraph, first.Size, listed), Properties(paragraph.Speaks && !broken ? first : paragraph.End));
        var result = output.Told(new XElement(Text("p"), new XAttribute(Text("style-name"), style)), paragraph.Holder);
        var spaced = true;
        var parts = paragraph.Holder.Elements().ToList();
        for (var i = 0; i < parts.Count; i++)
        {
            var part = parts[i];
            var rPr = part.Element(Ns.A + "rPr");
            switch (part.Name.LocalName)
            {
                case "r":
                    var look = paragraph.Run(rPr);
                    var letters = part.Element(Ns.A + "t")?.Value ?? "";
                    // Two links to the same place are one with the blanks between them, though lines may end there only.
                    while (i + 1 < parts.Count && parts[i + 1] is var next && next.Name == part.Name && (parts[i].Attribute(Docx.Wml.Own + "field") ?? next.Attribute(Docx.Wml.Own + "field")) != null
                        && XNode.DeepEquals(next.Element(Ns.A + "rPr"), rPr))
                        letters += parts[++i].Element(Ns.A + "t")?.Value;
                    foreach (var (words, signs) in Pieces(letters, look.Symbols != null))
                        Span(result, look, Written(words, ref spaced), words, signs);
                    break;
                case "br":
                    Span(result, paragraph.Run(rPr), [new XElement(Text("line-break"))]);
                    spaced = true;
                    break;
                case "fld":
                    var shown = paragraph.Said(part);
                    Span(result, paragraph.Run(rPr), Field(part, shown) is { } field ? [field] : Written(shown, ref spaced), shown);
                    spaced = false;
                    break;
                case "m" when Equation != null && part.Name == Equations.Equation.A14 + "m":
                    if (Equation(part, first) is { } equation)
                        result.Add(equation);
                    spaced = false;
                    break;
            }
        }
        return result;
    }

    /// <summary>Adds a run's content under its style, its letters as links where a click on it leads somewhere.</summary>
    void Span(XElement paragraph, TextRenderer.RunLook look, List<XNode> content, string words = "", bool symbols = false)
    {
        if (content.Count == 0)
            return;
        var span = new XElement(Text("span"), new XAttribute(Text("style-name"), output.Styles.Style("text", Properties(look, words, symbols))), content);
        if (look.Link is { } link && Address(link) is { } address)
            Linked(span, new XElement(Text("a"), OdfOutput.Link(address, embedded: false)));
        paragraph.Add(span);
    }

    /// <summary>
    /// Puts the links of a text within its spans, right round their letters, as LibreOffice wants them in shapes and comments: it shows nothing
    /// there of the spans, blanks, tabs and breaks a link holds (measured). In a text itself and in its frames links stand round the spans.
    /// </summary>
    public static void Inward(XElement text)
    {
        foreach (var link in text.Descendants(Text("a")).Where(a => a.Elements().Any() && a.Element(OdfNs.Office + "event-listeners") == null).ToList())
        {
            Linked(link, link);
            link.ReplaceWith(link.Nodes());
        }
    }

    /// <summary>Makes the letters right within an element and its spans links like the one given.</summary>
    static void Linked(XElement holder, XElement link)
    {
        foreach (var node in holder.Nodes().ToList())
        {
            if (node is XText letters)
                letters.ReplaceWith(new XElement(link.Name, link.Attributes(), new XText(letters.Value)));
            else if (node is XElement span && span.Name == Text("span"))
                Linked(span, link);
        }
    }

    /// <summary>The private signs of a symbol font apart from the letters around them.</summary>
    static IEnumerable<(string Text, bool Symbols)> Pieces(string text, bool symbols)
    {
        static bool Sign(char c) => c is >= '\uF000' and <= '\uF0FF';
        if (!symbols || !text.Any(Sign))
        {
            yield return (text, false);
            yield break;
        }
        for (var start = 0; start < text.Length;)
        {
            var (end, sign) = (start, Sign(text[start]));
            while (end < text.Length && Sign(text[end]) == sign)
                end++;
            yield return (text[start..end], sign);
            start = end;
        }
    }

    /// <summary>A field that keeps itself up to date: the page's number, today's date or the time; null for one that is plain text.</summary>
    XElement? Field(XElement field, string shown)
    {
        var type = field.Str("type") ?? "";
        if (type == "slidenum")
            return new XElement(Text("page-number"), shown);
        // OpenDocument's programs show none of the pictures of dates PowerPoint takes: what one shows today is text.
        if (!type.StartsWith("datetime", StringComparison.Ordinal) || SlideDates.Listed(type) == null)
            return null;
        var time = type is "datetime10" or "datetime11" or "datetime12" or "datetime13";
        return new XElement(Text(time ? "time" : "date"), new XAttribute(Text("fixed"), "false"), new XAttribute(Style("data-style-name"), output.Styles.Data(Date(type, field.Element(Ns.A + "rPr").Str("lang")))),
            new XAttribute(Ns.A + "type", type), shown);
    }

    /// <summary>
    /// The style of a date or time for each of DrawingML's thirteen kinds. LibreOffice knows only the forms it writes itself on slides, which it shows in the order
    /// of the letters' language; for whatever else it shows a short date, or the time with its seconds (measured with its version 26.8). So each kind has the closest of these.
    /// </summary>
    static XElement Date(string type, string? language)
    {
        XElement Part(string name, bool big = false, bool worded = false) =>
            new(OdfNs.Number + name, big ? new XAttribute(OdfNs.Number + "style", "long") : null, worded ? new XAttribute(OdfNs.Number + "textual", "true") : null);
        static XElement Between(string text) => new(OdfNs.Number + "text", text);
        XElement[] Worded(bool whole) => [Part("day"), Between(". "), Part("month", whole, true), Between(" "), Part("year", true)];
        XElement[] Clock(bool seconds, bool halves) => [Part("hours"), Between(":"), Part("minutes"), .. seconds ? new[] { Between(":"), Part("seconds") } : [], .. halves ? new[] { Part("am-pm") } : []];
        XElement[] parts = type switch
        {
            "datetime2" => [Part("day-of-week", true), Between(", "), .. Worded(true)],
            "datetime3" or "datetime4" or "datetime6" => Worded(true),
            "datetime5" or "datetime7" => Worded(false),
            "datetime10" => Clock(false, false),
            "datetime11" => Clock(true, false),
            "datetime12" => Clock(false, true),
            "datetime13" => Clock(true, true),
            _ => [Part("day", true), Between("."), Part("month", true), Between("."), Part("year", true)],
        };
        var style = new XElement(OdfNs.Number + (type is "datetime10" or "datetime11" or "datetime12" or "datetime13" ? "time-style" : "date-style"));
        if (language?.Split('-') is [{ Length: 2 or 3 } spoken, ..] tags)
            style.Add(new XAttribute(OdfNs.Number + "language", spoken.ToLowerInvariant()), tags.Skip(1).FirstOrDefault(t => t.Length == 2) is { } country ? new XAttribute(OdfNs.Number + "country", country.ToUpperInvariant()) : null);
        if (type == "datetime2")
            style.Add(new XAttribute(OdfNs.Number + "automatic-order", "true"));
        style.Add(parts);
        return style;
    }

    /// <summary>
    /// Text with its blanks, tabs and breaks as OpenDocument keeps them: of blanks that follow one another, or begin a paragraph, only
    /// the first is one by itself.
    /// </summary>
    /// <param name="spaced">Whether a blank before the text swallows one at its beginning; afterwards, the same of its end.</param>
    public static List<XNode> Written(string text, ref bool spaced)
    {
        var result = new List<XNode>();
        var plain = new StringBuilder();
        var blanks = 0;
        void Flush()
        {
            if (blanks > 0)
                result.Add(new XElement(Text("s"), blanks > 1 ? new XAttribute(Text("c"), blanks) : null));
            blanks = 0;
        }
        void Settle()
        {
            if (plain.Length > 0)
                result.Add(new XText(plain.ToString()));
            plain.Clear();
        }
        foreach (var c in text)
        {
            switch (c)
            {
                case ' ' when spaced:
                    Settle();
                    blanks++;
                    break;
                case ' ':
                    plain.Append(c);
                    spaced = true;
                    break;
                case '\t' or '\v' or '\n':
                    Settle();
                    Flush();
                    result.Add(new XElement(Text(c == '\t' ? "tab" : "line-break")));
                    spaced = true;
                    break;
                case < ' ' or '\uFFFE' or '\uFFFF':
                    break;
                default:
                    Flush();
                    plain.Append(c);
                    spaced = false;
                    break;
            }
        }
        Settle();
        Flush();
        return result;
    }
}

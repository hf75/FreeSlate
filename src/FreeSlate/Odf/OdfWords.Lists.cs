using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;
using ListLevel = FreeSlate.Odf.OdfText.ListLevel;

namespace FreeSlate.Odf;

/// <summary>
/// The lists of the text: a list style becomes a numbering of Word's with its nine levels. OpenDocument says of every list whether
/// it begins anew, goes on or starts at a number; Word counts along by itself, so what it would count is followed here, and
/// a new start is written wherever it would come to another number.
/// </summary>
sealed partial class OdfWords
{
    /// <summary>A list style as Word's numbering: its levels, where they start, and which numbers above their own they show.</summary>
    sealed class Numbering
    {
        public required string Id { get; init; }

        /// <summary>The instance paragraphs name as long as nothing starts over.</summary>
        public required string Num { get; init; }
        public required XElement Element { get; init; }
        public required ListLevel?[] Levels { get; init; }
        public int[] Starts { get; } = [1, 1, 1, 1, 1, 1, 1, 1, 1];
        public bool[] Counts { get; } = new bool[9];
        public int[] Shows { get; } = new int[9];
        public XElement?[] Indents { get; } = new XElement?[9];
    }

    readonly Dictionary<(XElement List, double Size, bool Hangs), Numbering> numberings = [];
    readonly List<XElement> abstracts = [], instances = [], pictureBullets = [];

    static ListLevel? LevelOf(XElement? list, int level) => list?.Elements().FirstOrDefault(l => OdfUnits.Whole((string?)l.Attribute(Text("level"))) == level
        && (l.Name.LocalName.StartsWith("list-level-style", StringComparison.Ordinal) || l.Name.LocalName == "outline-level-style")) is { } element ? new ListLevel(element) : null;

    /// <summary>
    /// How a list looks at a level. A level its style leaves out has plain numbers, each 18 points further in than the one above it (measured
    /// with LibreOffice: styles with some of their levels and with none, numbers and bullets, for four levels).
    /// </summary>
    ListLevel? ShownAt(XElement? list, int level) => LevelOf(list, level) ?? (byOffice || document.Ours || list == null || list == Outline ? null : UsualLevels[Math.Clamp(level, 1, 10) - 1]);

    static readonly ListLevel[] UsualLevels = [.. Enumerable.Range(1, 10).Select(level => new ListLevel(new XElement(Text("list-level-style-number"), new XAttribute(Text("level"), level),
        new XAttribute(Style("num-suffix"), "."), new XAttribute(Style("num-format"), "1"),
        new XElement(Style("list-level-properties"), new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"),
            new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), "listtab"),
                new XAttribute(Text("list-tab-stop-position"), OdfUnits.PointText(18 * (level + 1))), new XAttribute(Fo("text-indent"), "-18pt"), new XAttribute(Fo("margin-left"), OdfUnits.PointText(18 * (level + 1))))))))];

    /// <summary>Whether a list style has labels whose size is a share of the text's.</summary>
    bool Relative(XElement list) => list.Elements().Any(l => OdfUnits.IsPercent((string?)LettersOf(l).Own?.Attribute(Fo("font-size")))
        || styles.Chain(LettersOf(l).Named).Any(s => OdfUnits.IsPercent((string?)s.Element.Element(Style("text-properties"))?.Attribute(Fo("font-size")))));

    /// <summary>
    /// The letters of a level's labels: a style of letters, and what the level says itself. LibreOffice goes by a style the document has in common alone, and takes
    /// from the level itself no more than the font of a bullet (measured: 40 lists).
    /// </summary>
    (OdfStyle? Named, XElement? Own) LettersOf(XElement level)
    {
        var (named, own) = (styles.Find("text", (string?)level.Attribute(Text("style-name"))), level.Element(Style("text-properties")));
        if (byOffice || document.Ours)
            return (named, own);
        return (named is { Automatic: true } ? null : named,
            level.Name.LocalName == "list-level-style-bullet" && own != null ? new XElement(own.Name, own.Attributes().Where(a => a.Name.LocalName is "font-name" or "font-family" or "font-family-generic" or "font-pitch" or "font-charset")) : null);
    }

    /// <summary>The numbering of a list style, for paragraphs whose letters have a size.</summary>
    /// <param name="hangs">Whether the text of the paragraphs begins where their indent is, however little room the list says its labels have: in drawn shapes.</param>
    Numbering NumberingOf(XElement list, double size, bool hangs = false)
    {
        var key = (list, Relative(list) ? Math.Round(size, 1) : 0, hangs);
        if (numberings.TryGetValue(key, out var known))
            return known;
        var result = Made(new XElement(W + "abstractNum", new XAttribute(OdfMarks.Called, list.Name.LocalName == "outline-style" ? "Outline" : (string?)list.Attribute(Style("name")) ?? "")), [.. Enumerable.Range(1, 9).Select(l => ShownAt(list, l))],
            document.Ours ? (string?)list.Attribute(W + "name") : null);
        for (var i = 0; i < 9; i++)
            result.Counts[i] = result.Levels[i]?.Element is { } element && element.Name.LocalName is "list-level-style-number" or "outline-level-style" && FormatOf(element).Format != "none";
        for (var i = 0; i < 9; i++)
            result.Element.Add(LevelMarkup(result, i, size));
        if (hangs)
        {
            foreach (var follows in result.Element.Elements(W + "lvl").Where(l => (string?)l.Element(W + "lvlText")?.Attribute(W + "val") is { Length: > 0 }).Elements(W + "suff"))
                follows.SetAttributeValue(W + "val", "tab");
        }
        return numberings[key] = result;
    }

    Numbering Made(XElement element, ListLevel?[] levels, string? called = null)
    {
        var id = abstracts.Count.ToString(CultureInfo.InvariantCulture);
        element.SetAttributeValue(W + "abstractNumId", id);
        element.Elements(W + "nsid").Remove();
        element.AddFirst(Said("nsid", (0x4F440000 + abstracts.Count).ToString("X8", CultureInfo.InvariantCulture)));
        if (element.Element(W + "multiLevelType") == null)
            element.Element(W + "nsid")!.AddAfterSelf(Said("multiLevelType", "multilevel"));
        if (called is { Length: > 0 })
            element.Element(W + "multiLevelType")!.AddAfterSelf(Said("name", called));
        abstracts.Add(element);
        return new Numbering { Id = id, Num = Instance(id, null), Element = element, Levels = levels };
    }

    /// <summary>A new instance of a numbering, one level of it started over where asked for.</summary>
    string Instance(string id, (int Level, int Start)? over)
    {
        var num = (instances.Count + 1).ToString(CultureInfo.InvariantCulture);
        instances.Add(new XElement(W + "num", new XAttribute(W + "numId", num), Said("abstractNumId", id),
            over is var (level, start) ? new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", level), Said("startOverride", start.ToString(CultureInfo.InvariantCulture))) : null));
        return num;
    }

    /// <summary>The numbering once more, beginning at other numbers: for a list whose upper levels stand elsewhere than Word has counted them.</summary>
    Numbering Copy(Numbering numbering, int level, int[] wanted)
    {
        var element = new XElement(numbering.Element);
        var result = Made(element, numbering.Levels);
        numbering.Starts.CopyTo(result.Starts, 0);
        numbering.Counts.CopyTo(result.Counts, 0);
        numbering.Shows.CopyTo(result.Shows, 0);
        numbering.Indents.CopyTo(result.Indents, 0);
        for (var i = 0; i <= level; i++)
        {
            result.Starts[i] = wanted[i];
            element.Elements(W + "lvl").First(l => (int?)l.Attribute(W + "ilvl") == i).Element(W + "start")!.SetAttributeValue(W + "val", wanted[i]);
        }
        return result;
    }

    /// <summary>Word's name for the way an element has numbers written, and beside it what letters do after z where that is not what they do in Word.</summary>
    /// <param name="own">The name itself, where our own files say it.</param>
    static XObject[] Format(string attribute, string? format, string? synchronous, string? own = null)
    {
        if (own != null)
            return [new XAttribute(W + attribute, own)];
        var name = FormatOf(format).Format;
        return format is "a" or "A" && synchronous != "true" ? [new XAttribute(W + attribute, name), new XAttribute(Docx.Wml.Own + "letters", format == "a" ? "lowerAlphabet" : "upperAlphabet")] : [new XAttribute(W + attribute, name)];
    }

    /// <summary>Word's name for the way an element has its numbers written: our own files say it beside the word where that alone would come to another.</summary>
    (string Format, string? Custom) FormatOf(XElement element) => NumberName((string?)element.Attribute(W + "numFmt")) is { } own ? (own, null)
        : (string?)element.Attribute(Style("num-format")) is var said && !byOffice && !document.Ours && said is ['一', ..] && !said.EndsWith("(ko)", StringComparison.Ordinal) ? ("chineseCountingThousand", null) // measured: 十, 十一, 一百零一
        : FormatOf(said);

    string? NumberName(string? own) => document.Ours && own is { Length: > 0 and < 60 } && own.All(char.IsAsciiLetterOrDigit) ? own : null;

    /// <summary>Word's name for a way of writing numbers, and for one it only knows by its first numbers those.</summary>
    public static (string Format, string? Custom) FormatOf(string? format) => format switch
    {
        null or "" => ("none", null),
        "a" => ("lowerLetter", null),
        "A" => ("upperLetter", null),
        "i" => ("lowerRoman", null),
        "I" => ("upperRoman", null),
        "1st" or "1st, 2nd, 3rd, ..." => ("ordinal", null),
        "One" or "One, Two, Three, ..." => ("cardinalText", null),
        "First" or "First, Second, Third, ..." => ("ordinalText", null),
        "Native Numbering" => ("decimal", null),
        _ when format.StartsWith("01,", StringComparison.Ordinal) => ("decimalZero", null),
        ['0', ..] => ("custom", format),
        ['①', ..] => ("decimalEnclosedCircle", null),
        ['⒈', ..] => ("decimalEnclosedFullstop", null),
        ['⑴', ..] => ("decimalEnclosedParen", null),
        ['１', ..] => ("decimalFullWidth", null),
        ['*', ..] => ("chicago", null),
        ['一', ..] => (format.EndsWith("(ko)", StringComparison.Ordinal) ? "koreanDigital2" : "ideographDigital", null),
        ['壹', ..] => (format.Contains('貳', StringComparison.Ordinal) ? "ideographLegalTraditional" : "chineseLegalSimplified", null),
        ['壱', ..] => ("japaneseLegal", null),
        ['甲', ..] => ("ideographTraditional", null),
        ['子', ..] => ("ideographZodiac", null),
        ['㈠', ..] or ['㊀', ..] => ("ideographEnclosedCircle", null),
        ['ア', ..] or ['㋐', ..] => ("aiueoFullWidth", null),
        ['ｱ', ..] => ("aiueo", null),
        ['イ', ..] or ['㋑', ..] => ("irohaFullWidth", null),
        ['ｲ', ..] => ("iroha", null),
        ['가', ..] or ['㉮', ..] or ['㈎', ..] => ("ganada", null),
        ['ㄱ', ..] or ['㉠', ..] or ['㈀', ..] => ("chosung", null),
        ['일', ..] => (format.EndsWith("(ko-x-digital)", StringComparison.Ordinal) ? "koreanDigital" : "koreanCounting", null),
        ['하', ..] => ("koreanLegal", null),
        ['א', ..] => (format.Contains('י', StringComparison.Ordinal) ? "hebrew1" : "hebrew2", null),
        ['أ', ..] or ['آ', ..] or ['ا', ..] => (format.Contains('ت', StringComparison.Ordinal) || format.Contains('پ', StringComparison.Ordinal) ? "arabicAlpha" : "arabicAbjad", null),
        ['ก', ..] => ("thaiLetters", null),
        ['๑', ..] => ("thaiNumbers", null),
        ['अ', ..] => ("hindiVowels", null),
        ['क', ..] => ("hindiConsonants", null),
        ['१', ..] => ("hindiNumbers", null),
        ['а', ..] => ("russianLower", null),
        ['А', ..] => ("russianUpper", null),
        _ => ("decimal", null),
    };

    [GeneratedRegex("%([0-9]+)%")]
    private static partial Regex NumberSigns();

    /// <summary>A level's label with "%1" for the number of a level, as Word writes it.</summary>
    static string Pattern(XElement element, int level, bool[] counts)
    {
        if (((string?)element.Attribute(OdfNs.Loext + "num-list-format") ?? (string?)element.Attribute(Style("num-list-format"))) is { } pattern)
            return NumberSigns().Replace(pattern, m => OdfUnits.Whole(m.Groups[1].Value) is >= 1 and <= 9 and var k && counts[k - 1] ? "%" + k.ToString(CultureInfo.InvariantCulture) : "");
        var shown = Math.Clamp(OdfUnits.Whole((string?)element.Attribute(Text("display-levels"))) ?? 1, 1, level + 1);
        return (string?)element.Attribute(Style("num-prefix")) + string.Join('.', Enumerable.Range(level + 1 - shown, shown).Where(k => counts[k]).Select(k => "%" + (k + 1).ToString(CultureInfo.InvariantCulture)))
            + (string?)element.Attribute(Style("num-suffix"));
    }

    XElement LevelMarkup(Numbering numbering, int index, double size)
    {
        var result = new XElement(W + "lvl", new XAttribute(W + "ilvl", index));
        if (numbering.Levels[index] is not { } level)
        {
            result.Add(Said("start", "1"), Said("numFmt", "none"), Said("suff", "nothing"), new XElement(W + "lvlText", Val("")), Said("lvlJc", "left"));
            return result;
        }
        var element = level.Element;
        var start = OdfUnits.Whole((string?)element.Attribute(Text("start-value"))) is >= 0 and <= 32767 and var first ? first : 1;
        numbering.Starts[index] = start;
        result.Add(Said("start", start.ToString(CultureInfo.InvariantCulture)));

        // The label's letters: a size in percent is one of the paragraph's.
        var sizes = OdfUnits.PointText(size);
        var look = OdfLook.Empty.With(new XElement(Style("text-properties"), new XAttribute(Fo("font-size"), sizes), new XAttribute(Style("font-size-asian"), sizes), new XAttribute(Style("font-size-complex"), sizes)));
        var (named, own) = LettersOf(element);
        look = styles.Over(look, named, "text", withParents: true).With(own);
        // How far our own files raise a label stands beside its style.
        if (document.Ours && look[W + "position"] is { } raised)
            look = look.With(new XElement(Style("text-properties"), new XAttribute(Style("text-position"), raised)));
        var sized = styles.Chain(named).Select(s => s.Element.Element(Style("text-properties"))).Append(own).Any(said => said != null && (said.Attribute(Fo("font-size")) ?? said.Attribute(Style("font-size-asian"))) != null);
        var scale = 1.0;
        string? family = null, picture = null;
        var (format, custom, text) = ("none", (string?)null, "");
        switch (element.Name.LocalName)
        {
            case "list-level-style-bullet":
                text = (string?)element.Attribute(Text("bullet-char")) ?? "";
                if (OdfSymbols.Bullet(text, styles.Family(look)) is var (common, other, larger) && other != null)
                    (text, family, scale) = (common, other, larger);
                format = "bullet";
                break;
            case "list-level-style-image":
                (format, text) = ("bullet", "");
                if (document.Bytes(element) is { } bytes && OdfPictures.Shown(bytes) is var shown && parts.Picture(Lists, shown) is { } id)
                {
                    picture = PictureBullet(id, level, OfficeParts.Kind(shown).Ending == "svg");
                    // Word sets the picture as high as the label's letters, less two points.
                    (size, scale, sized) = (((level.Height ?? 12) + 1.97) / 0.996, 1, true);
                    look = look.With(new XElement(Style("text-properties"), new XAttribute(Fo("font-size"), OdfUnits.PointText(size))));
                    text = "\u2022";
                }
                break;
            default:
                (format, custom) = FormatOf(element);
                // A bullet of ours without a sign.
                text = format == "bullet" ? "" : Pattern(element, index, numbering.Counts);
                for (var k = 0; k < index; k++)
                {
                    if (text.Contains("%" + (k + 1).ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal))
                        numbering.Shows[index] |= 1 << k;
                }
                break;
        }
        result.Add(custom == null ? format is "lowerLetter" or "upperLetter" ? new XElement(W + "numFmt", Format("val", (string?)element.Attribute(Style("num-format")), (string?)element.Attribute(Style("num-letter-sync")))) : Said("numFmt", format) : new XElement(Opc.MarkupCompatibility.Mc + "AlternateContent",
            new XElement(Opc.MarkupCompatibility.Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(W + "numFmt", Val(format), new XAttribute(W + "format", custom))),
            new XElement(Opc.MarkupCompatibility.Mc + "Fallback", Said("numFmt", "decimal"))));

        var (left, hanging, side, after) = Stand(level);
        // The label of a picture that is missing still takes its tab stop, and so do levels without numbers in texts that came from Word
        // (measured with LibreOffice).
        var bare = text.Length == 0 && picture == null && !document.Ours && (byOffice || element.Name.LocalName != "list-level-style-image" && document.Setting("NoNumberingShowFollowBy") != "true");
        result.Add(Said("suff", bare ? "nothing" : after));
        result.Add(new XElement(W + "lvlText", Val(text)));
        if (picture != null)
            result.Add(Said("lvlPicBulletId", picture));
        // The older way sets the text so far from the label's start at least, and from its end: as Word 6 did. A label that is not at
        // the box's left stays within it all the same, which Word has no words for.
        var boxed = !byOffice && !document.Ours && level.Margin == null && (text.Length > 0 || picture != null);
        var gap = Twips(OdfUnits.Points((string?)element.Element(Style("list-level-properties"))?.Attribute(Text("min-label-distance"))) ?? 0);
        if (boxed && side == "left" && (level.Width > 0 || after == "space"))
        {
            result.Element(W + "suff")!.SetAttributeValue(W + "val", "tab");
            result.Add(new XElement(W + "legacy", new XAttribute(W + "legacy", 1), new XAttribute(W + "legacySpace", gap), new XAttribute(W + "legacyIndent", Twips(level.Width))));
        }
        if (document.Ours && ((string?)element.Element(Style("list-level-properties"))?.Attribute(W + "legacy"))?.Split(' ') is [var between, var room] && OdfUnits.Points(between) is { } space && OdfUnits.Points(room) is { } takes)
            result.Add(new XElement(W + "legacy", new XAttribute(W + "legacy", 1), new XAttribute(W + "legacySpace", Twips(space)), new XAttribute(W + "legacyIndent", Twips(takes))));
        result.Add(new XElement(W + "lvlJc", Val(side), boxed ? [new XAttribute(Docx.Wml.Own + "width", Twips(level.Width)), new XAttribute(Docx.Wml.Own + "distance", gap)] : Array.Empty<XAttribute>()));
        numbering.Indents[index] = Indent(new Edges(left, 0, -hanging) { Stops = level.Margin == null && tabsFromIndent && !document.Ours ? 0 : null });
        var lines = new XElement(W + "pPr");
        if (Stop(level) is { } stop && !(byOffice && hanging > 0 && Math.Abs(stop - left) < 0.06))
            lines.Add(new XElement(W + "tabs", new XElement(W + "tab", Val("num"), new XAttribute(W + "pos", Twips(stop)))));
        var indent = new XElement(numbering.Indents[index]!);
        indent.Attribute(W + "right")!.Remove();
        lines.Add(indent);
        result.Add(lines);

        var letters = Letters(look, partial: true);
        // Our own files leave the tab behind a label without the label's line.
        if (document.Ours && letters.Element(W + "u") is { } lined && (string?)lined.Attribute(W + "val") == "words")
            lined.SetAttributeValue(W + "val", "single");
        if (!sized && scale == 1)
        {
            letters.Element(W + "sz")?.Remove();
            letters.Element(W + "szCs")?.Remove();
        }
        else if (scale != 1)
        {
            foreach (var name in new[] { "sz", "szCs" })
            {
                if (letters.Element(W + name) is { } said && (double?)said.Attribute(W + "val") is { } half)
                {
                    said.SetAttributeValue(W + "val", Whole(Math.Max(2, half * scale)));
                    said.Attribute(Docx.Wml.Own + "points")?.Remove();
                    // The sign makes its line no higher than the font it was meant in.
                    if (name == "sz" && !byOffice && !document.Ours)
                    {
                        letters.SetAttributeValue(Docx.Wml.Own + "above", Twips(OdfSymbols.Above * half / 2));
                        letters.SetAttributeValue(Docx.Wml.Own + "below", Twips(OdfSymbols.Below * half / 2));
                    }
                }
            }
        }
        letters.Element(W + "lang")?.Remove();
        // A label has the line through its paragraph's letters, but neither the one under nor the one above them unless the file is so old that its settings do not
        // know this one yet (measured: whether it is true or false makes no difference, nor does any other).
        if (!byOffice && !document.Ours && (!document.Configured || document.Setting("ConsiderTextWrapOnObjPos") != null))
            foreach (var name in new[] { W + "u", Docx.Wml.Own + "overline" })
                if (letters.Element(name) == null)
                    letters.Add(new XElement(name, Val("none")));
        if (family != null)
        {
            letters.Element(W + "rFonts")?.Remove();
            if (family.Length > 0)
                letters.Add(new XElement(W + "rFonts", new XAttribute(W + "ascii", family), new XAttribute(W + "hAnsi", family), new XAttribute(W + "cs", family)));
        }
        if (format == "bullet" && letters.Element(W + "rFonts") is { } fonts)
            fonts.SetAttributeValue(W + "hint", "default");
        Order(letters, LetterOrder);
        if (letters.HasElements)
            result.Add(letters);
        return result;
    }

    /// <summary>Where a level's text and label stand: the text's indent, how far before it the label does, to which side it is set there, and what follows it.</summary>
    (double Left, double Hanging, string Side, string After) Stand(ListLevel level)
    {
        var properties = level.Element.Element(Style("list-level-properties"));
        // Only the end is read, not the right (measured with LibreOffice).
        var side = (string?)properties?.Attribute(Fo("text-align")) switch { "end" => "right", "right" when byOffice => "right", "center" => "center", _ => "left" };
        if (level.Margin is { } margin)
        {
            var alignment = properties!.Element(Style("list-level-label-alignment"))!;
            var follows = (string?)alignment.Attribute(OdfNs.Loext + "label-followed-by") == "newline" ? "nothing" : (string?)(alignment.Attribute(W + "suff") ?? alignment.Attribute(Text("label-followed-by"))) switch { "space" => "space", "nothing" => "nothing", _ => "tab" };
            return (margin, -level.Indent, side, follows);
        }
        // The older way: the label lies in a box before the text, at one of its sides.
        var gap = OdfUnits.Points((string?)properties?.Attribute(Text("min-label-distance"))) ?? 0;
        var left = level.Space + level.Width;
        return side switch
        {
            "right" => (left, gap, side, gap > 0 ? "tab" : "nothing"),
            "center" => (left, level.Width / 2, side, "tab"),
            _ => (left, level.Width, side, level.Width > 0 ? "tab" : gap > 0 ? "space" : "nothing"),
        };
    }

    const string Lists = "/word/numbering.xml";

    string PictureBullet(string relation, ListLevel level, bool vector)
    {
        var id = pictureBullets.Count.ToString(CultureInfo.InvariantCulture);
        var said = level.Element.Element(Style("list-level-properties"));
        var width = OdfUnits.Points((string?)said?.Attribute(Fo("width"))) ?? level.Height ?? 12;
        // Where the picture stands: in the middle of its line where nothing is said (measured with LibreOffice).
        var (at, of) = ((string?)said?.Attribute(Style("vertical-pos")), (string?)said?.Attribute(Style("vertical-rel")));
        var side = at is "top" ? "Top" : at is "bottom" ? "Bottom" : "Middle";
        var stands = of == "char" && at != null ? side.ToLowerInvariant() : of == "baseline" && at != null ? "base" + side : "line" + side;
        var told = byOffice || document.Ours ? null : new XAttribute(Docx.Wml.Own + "at", stands);
        // Word opens no document in which the older form of a picture is a drawing (SVG).
        if (vector)
        {
            var (number, name, across, high) = (1025 + pictureBullets.Count, "Bullet " + (pictureBullets.Count + 1).ToString(CultureInfo.InvariantCulture), OdfUnits.Emu(width), OdfUnits.Emu(level.Height ?? 12));
            pictureBullets.Add(new XElement(W + "numPicBullet", new XAttribute(W + "numPicBulletId", id), new XElement(W + "drawing", new XElement(Wp + "inline", ((string[])["distT", "distB", "distL", "distR"]).Select(d => new XAttribute(d, 0)), told,
                new XElement(Wp + "extent", new XAttribute("cx", across), new XAttribute("cy", high)), new XElement(Wp + "docPr", new XAttribute("id", number), new XAttribute("name", name)), new XElement(Wp + "cNvGraphicFramePr"),
                new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", Pic.NamespaceName), new XElement(Pic + "pic",
                    new XElement(Pic + "nvPicPr", new XElement(Pic + "cNvPr", new XAttribute("id", number), new XAttribute("name", name)), new XElement(Pic + "cNvPicPr")),
                    new XElement(Pic + "blipFill", new XElement(A + "blip", OdfPictures.Vector(relation)), new XElement(A + "stretch", new XElement(A + "fillRect"))),
                    new XElement(Pic + "spPr", new XElement(A + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", across), new XAttribute("cy", high))),
                        new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))))))))));
            return id;
        }
        pictureBullets.Add(new XElement(W + "numPicBullet", new XAttribute(W + "numPicBulletId", id), new XElement(W + "pict",
            new XElement(Vml.V + "shape", new XAttribute("id", "_x0000_i" + (1025 + pictureBullets.Count).ToString(CultureInfo.InvariantCulture)), new XAttribute("style", $"width:{OdfUnits.PointText(width)};height:{OdfUnits.PointText(level.Height ?? 12)}"),
                new XAttribute(Vml.O + "bullet", "t"), told, new XElement(Vml.V + "imagedata", new XAttribute(R + "id", relation), new XAttribute(Vml.O + "title", ""))))));
        return id;
    }

    void AddNumbering()
    {
        if (abstracts.Count == 0)
            return;
        parts.Relate(Main, "numbering", Lists);
        parts.Add(Lists, Kind + "numbering+xml", Root("numbering", pictureBullets, abstracts, instances));
    }

    // Styles whose paragraphs stand in lists.

    readonly Dictionary<Named, (string Num, int Level)?> listed = [];

    /// <summary>
    /// The numbering of the headings. For LibreOffice the common list style with the name "Outline" is that too, whichever of the two the file
    /// says last, and a file with neither has one without numbers and indents (measured).
    /// </summary>
    XElement? Outline
    {
        get
        {
            var said = styles.Setting(Text("outline-style"));
            if (byOffice || document.Ours)
                return said;
            if (outline != null)
                return outline;
            var list = styles.CommonLists.FirstOrDefault(l => (string?)l.Attribute(Style("name")) == "Outline");
            return outline = list == null || said != null && said.IsAfter(list) ? said ?? new XElement(Text("outline-style"),
                Enumerable.Range(1, 10).Select(level => new XElement(Text("outline-level-style"), new XAttribute(Text("level"), level), new XAttribute(Style("num-format"), "")))) : list;
        }
    }

    XElement? outline;

    /// <summary>A list style by its name. "Outline" is the numbering of the headings, whatever the automatic styles call so (measured with LibreOffice).</summary>
    XElement? ListStyle(string? name, bool ofMaster = false) => name == "Outline" && !byOffice && !document.Ours ? Outline : styles.List(name, ofMaster);

    /// <summary>
    /// The level of the headings a common style is the style of: the first one of the file that says a level, and no list but "Outline"
    /// (measured with LibreOffice). All its paragraphs count at that level, whatever level they say themselves.
    /// </summary>
    int? Heads(OdfStyle style)
    {
        if (byOffice || document.Ours || style.Automatic)
            return null;
        if (heads == null)
        {
            heads = [];
            foreach (var common in styles.Common)
            {
                if (common.Family == "paragraph" && !common.BuiltIn && Outlined(common) is { } level && (common.Attribute(Style("list-style-name")) is not { } list || list == "Outline" || list.Length > 0 && styles.List(list) == null)
                    && !heads.ContainsValue(level))
                    heads[common.Name] = level;
            }
        }
        return heads.TryGetValue(style.Name, out var own) ? own : null;
    }

    Dictionary<string, int>? heads;

    /// <summary>Whether a level of the outline is to be seen in its paragraphs: by its numbers, or by indents alone where other programs than Office wrote it.</summary>
    bool Seen(int level) => Numbers(level) || !byOffice && !document.Ours && LevelOf(Outline, level) is { } said && Stand(said) is var (left, hanging, _, _) && (left != 0 || hanging != 0);

    /// <summary>Whether the headings of a level have numbers.</summary>
    bool Numbers(int level) => LevelOf(Outline, level) is { } said && (FormatOf((string?)said.Element.Attribute(Style("num-format"))).Format != "none" || Pattern(said.Element, Math.Min(level, 9) - 1, new bool[9]).Trim().Length > 0);

    readonly Dictionary<Named, XElement> listedBy = [];

    /// <summary>The list style that numbers a named style's paragraphs.</summary>
    XElement? ListedBy(Named style) => ListOf(style) == null ? null : listedBy.GetValueOrDefault(style);

    /// <summary>The level of a list a named style's paragraphs stand at.</summary>
    ListLevel? LevelOf(Named style) => ListOf(style) is var (_, level) ? ShownAt(ListedBy(style), level + 1) : null;

    /// <summary>The list a named style puts its paragraphs in, itself or by a parent.</summary>
    (string Num, int Level)? ListOf(Named style)
    {
        if (listed.TryGetValue(style, out var known))
            return known;
        listed[style] = null;
        foreach (var step in styles.Chain(style.Source))
        {
            if (step.Attribute(Style("list-style-name")) is { Length: > 0 } name && ListStyle(name) is { } list && (list != Outline || Heads(step) == null))
            {
                var level = Math.Clamp(OdfUnits.Whole(step.Attribute(Style("list-level")) ?? step.Attribute(OdfNs.Loext + "list-level")) ?? (list == Outline ? Outlined(step) : null) ?? 1, 1, 9) - 1;
                listedBy[style] = list;
                return listed[style] = (NumberingOf(list, SizeOf(style.Text)).Num, level);
            }
            if ((byOffice || document.Ours ? Outlined(step) : Heads(step)) is { } outline and <= 9 && Outline is { } headings)
            {
                if (!Seen(outline) || !byOffice && !document.Ours && step != style.Source)
                    return null;
                listedBy[style] = headings;
                return listed[style] = (NumberingOf(headings, SizeOf(style.Text)).Num, outline - 1);
            }
            if (step.Attribute(Style("list-style-name")) == "")
                return null;
        }
        return null;
    }

    static double SizeOf(OdfLook text) => OdfUnits.Points(text[Fo("font-size")]) ?? 12;

    static XElement NumPr(string num, int level) => new(W + "numPr", Said("ilvl", level.ToString(CultureInfo.InvariantCulture)), Said("numId", num));

    /// <summary>What a style's own properties say of the list its paragraphs stand in; null for nothing beyond its parent's.</summary>
    XElement? Numbered(Named style)
    {
        var (own, parent) = (ListOf(style), ParentOf(style.Source, paragraphs) is { } below ? ListOf(below) : null);
        return own == parent ? null : own is var (num, level) ? NumPr(num, level) : NumPr("0", 0);
    }

    /// <summary>Whether what a paragraph's styles say of an indent stands over what the level of its list says.</summary>
    bool Owns(OdfStyle? style, string property)
    {
        bool InList(OdfStyle step) => step.Attribute(Style("list-style-name")) is { Length: > 0 } || (byOffice || document.Ours ? Outlined(step) : Heads(step)) is <= 9;
        static bool Says(OdfStyle step, string property) => step.Element.Element(Style("paragraph-properties")) is { } said && (said.Attribute(Fo(property)) != null || said.Attribute(OdfNs.Loext + property) != null || property.StartsWith("margin", StringComparison.Ordinal) && said.Attribute(Fo("margin")) != null);
        var chain = styles.Chain(style).ToList();
        // A list the text itself puts the paragraph in stands over all but what the paragraph says for itself.
        if (!chain.Any(InList))
            return chain is [{ Automatic: true } first, ..] && Says(first, property);
        foreach (var step in chain)
        {
            if (Says(step, property))
                return true;
            if (InList(step))
                return false;
        }
        return false;
    }

    /// <summary>The tab stop a level of the newer way sets behind its labels, or null.</summary>
    static double? Stop(ListLevel level) => level.Margin != null && level.Element.Descendants(Style("list-level-label-alignment")).FirstOrDefault() is { } alignment
        && (string?)alignment.Attribute(OdfNs.Loext + "label-followed-by") != "newline" && (string?)(alignment.Attribute(W + "suff") ?? alignment.Attribute(Text("label-followed-by"))) is not ("space" or "nothing")
        ? OdfUnits.Points((string?)alignment.Attribute(Text("list-tab-stop-position"))) : null;

    /// <summary>The indents of a paragraph in a list: the level's, or its own where it says some.</summary>
    /// <param name="labelled">Whether it has the item's label: the later paragraphs of an item have none.</param>
    Edges Indents(OdfStyle? style, OdfLook p, ListLevel level, bool labelled)
    {
        var (listLeft, hanging, side, _) = Stand(level);
        var (left, right, first) = ((OdfUnits.Points(p[Fo("margin-left")]) ?? 0) + Beside(p, "left"), (OdfUnits.Points(p[Fo("margin-right")]) ?? 0) + Beside(p, "right"), OdfUnits.Points(p[Fo("text-indent")]) ?? 0);
        // The box around a paragraph in a list begins where its label would, its later paragraphs' too (measured with LibreOffice).
        var boxed = !byOffice && !document.Ours && Boxed(p);
        // In the older way Office's programs only repeat at the level what the paragraph says.
        if (level.Margin != null || byOffice)
        {
            if (!Owns(style, "margin-left"))
                left += listLeft - (OdfUnits.Points(p[Fo("margin-left")]) ?? 0);
            if (!Owns(style, "text-indent"))
                first = -hanging;
            else if (formerIndents && !document.Ours)
                first = 0;
            // In older files the tab stop of the list counts from the paragraph's own indent (measured with LibreOffice).
            (double, double)? stop = labelled && formerIndents && !document.Ours && Owns(style, "margin-left") && OdfUnits.Points(p[Fo("margin-left")]) is { } from and not 0 && Stop(level) is { } listed ? (listed, listed + from) : null;
            return new(left, right, labelled ? first : 0)
            {
                Inside = boxed && !labelled && first < 0 ? left + first : null, Stop = stop,
                Stops = Beside(p, "left") is > 0 and var taken && tabsFromIndent && !byOffice && !document.Ours ? left - taken : null,
            };
        }
        // Older files go without the indent of the first line.
        var (own, end) = (OdfUnits.Points(p[Fo("margin-left")]) ?? 0, OdfUnits.Points(p[Fo("margin-right")]) ?? 0);
        // The tab stops count from the paragraph's own indent, without the list's (measured with LibreOffice).
        double? stops = tabsFromIndent && !document.Ours ? own : null;
        var room = Beside(p, "left");
        if (boxed && formerIndents)
        {
            // The label begins within the box, the lines where the list says, or within the box where that is further in; what is left
            // between them is the label's (measured with LibreOffice: labels at three sides, narrower and wider than the box's room, with and
            // without indents of the paragraph's own).
            var inside = own + level.Space + room + (room > 0 ? Math.Min(0, first) : 0);
            var (start, lines) = (Math.Max(inside, own + level.Space), Math.Max(inside, own + listLeft));
            var wide = lines - start;
            return new(lines, right, !labelled ? 0 : side switch { "right" => -hanging, "center" => -wide / 2, _ => -wide })
                { Stops = stops, Inside = inside, Label = Math.Abs(wide - level.Width) > 0.03 ? wide : null };
        }
        return Within(p, own + listLeft, end, labelled ? formerIndents ? -hanging : first - hanging : 0) with
            { Stops = stops, Inside = boxed ? own + level.Space + room + Math.Min(0, first) : null };
    }

    /// <summary>What Word has counted of a numbering in one story: the body, a header, the text of a frame.</summary>
    sealed class Counted(string num)
    {
        public int[] Values { get; } = new int[9];
        public bool[] Used { get; } = new bool[9];
        public string Num { get; set; } = num;
    }

    /// <summary>The numbers of one story, as OpenDocument means them and as Word comes to them.</summary>
    /// <param name="apart">
    /// Whether the numbers stand apart from those of the text around: in the frames of other programs' files. Their numberings are then
    /// ones of their own, so that they are right whether the frames are counted with the text around them or after it.
    /// </param>
    sealed class Counter(OdfWords words, bool apart = false)
    {
        readonly Dictionary<Numbering, Counted> counted = [];
        readonly Dictionary<Numbering, Numbering> copies = [];

        /// <summary>The instance under which Word counts the next paragraph of a level as it is meant.</summary>
        /// <param name="wanted">The numbers of the levels up to the paragraph's.</param>
        public string Next(Numbering numbering, int level, int[] wanted)
        {
            while (copies.TryGetValue(numbering, out var copy))
                numbering = copy;
            if (!counted.TryGetValue(numbering, out var state))
            {
                if (apart && numbering.Counts.Contains(true))
                {
                    var own = words.Copy(numbering, -1, []);
                    copies[numbering] = own;
                    numbering = own;
                }
                counted[numbering] = state = new Counted(numbering.Num);
            }
            for (var k = 0; k < level; k++)
            {
                if ((numbering.Shows[level] & 1 << k) == 0 || (state.Used[k] ? state.Values[k] : numbering.Starts[k]) == wanted[k])
                    continue;
                var other = words.Copy(numbering, level, wanted);
                copies[numbering] = other;
                counted[numbering = other] = state = new Counted(other.Num);
                break;
            }
            var next = state.Used[level] ? state.Values[level] + 1 : numbering.Starts[level];
            if (numbering.Counts[level] && next != wanted[level])
            {
                next = wanted[level];
                state.Num = words.Instance(numbering.Id, (level, next));
            }
            (state.Values[level], state.Used[level]) = (next, true);
            for (var d = level + 1; d < 9; d++)
                state.Used[d] = false;
            for (var k = 0; k < level; k++)
            {
                if ((numbering.Shows[level] & 1 << k) != 0 && !state.Used[k])
                    (state.Values[k], state.Used[k]) = (numbering.Starts[k], true);
            }
            return state.Num;
        }
    }
}

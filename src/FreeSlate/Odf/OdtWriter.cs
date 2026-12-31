using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>
/// Texts of Word as texts of OpenDocument (.odt): the counterpart of <see cref="OdfWords"/>. The document's own markup is walked, so that
/// tracked changes, comments, bookmarks, fields and controls stay what they are, while what everything looks like is what the engine works
/// out of its styles: a style of the file says no more than what differs from the one it stands on.
/// </summary>
sealed partial class OdtWriter
{
    const string MediaType = "application/vnd.oasis.opendocument.text";

    static readonly XNamespace W = Wml.W, W14 = Wml.W14;

    readonly DocumentContext context;
    readonly OdfOutput output;
    readonly StyleSheet styles;
    readonly RunStyles fonts;
    readonly ModelReader reader;
    readonly Drawings drawings;

    /// <summary>The fonts of signs rather than letters, by the document's own word.</summary>
    readonly HashSet<string> symbolic, declared = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, XElement> table = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether it is a master text, which brings the texts of others together.</summary>
    readonly bool global;

    /// <summary>Whether what is written says what it was read from (see <see cref="OdfMarks"/>).</summary>
    readonly bool marking;

    /// <summary>Hands the number of a piece of the document on to what is written for it, with what tells whether it is still the same, where that is asked for.</summary>
    /// <param name="all">What tells it, where that is more than what has the number.</param>
    T Hand<T>(XElement? from, T made, XElement? all = null) where T : XElement?
    {
        if (!marking || from == null || made == null)
            return made;
        OdfMarks.Tell(made, [all ?? from]);
        if (all != null)
            made.SetAttributeValue(OdfMarks.Number, (string?)from.Attribute(OdfMarks.Number));
        return made;
    }

    /// <summary>The name a style, mark or change had in the file the document was read from, where that is asked for.</summary>
    XAttribute? CalledOf(XElement? from) => marking && from?.Attribute(OdfMarks.Called) is { } called ? new XAttribute(called) : null;

    OdtWriter(DocumentContext context, OdfKind kind, bool template, int depth, bool marking)
    {
        (this.context, global, this.marking) = (context, kind == OdfKind.Master, marking);
        output = new OdfOutput(MediaType + (global ? "-master" : "") + (template ? "-template" : ""), depth);
        (styles, fonts, reader, drawings) = (context.Styles, new RunStyles(context), new ModelReader(context), new Drawings(context, context.Culture));
        foreach (var font in context.Related("fontTable")?.Root?.Elements(W + "font") ?? [])
        {
            if (font.Attr("name") is { Length: > 0 } name)
                table[name] = font;
        }
        symbolic = [.. table.Where(f => f.Value.Child("charset").Val() == "02").Select(f => f.Key)];
    }

    /// <summary>A document as a package of OpenDocument.</summary>
    /// <param name="depth">How many documents it stands within.</param>
    /// <param name="marking">Whether what is written says what it was read from, for <see cref="OdfMerge"/>.</param>
    public static byte[] Write(DocumentContext context, OdfKind kind, bool template, string? password, int depth = 0, bool marking = false) =>
        new OdtWriter(context, kind, template, depth, marking).Write(password);

    byte[] Write(string? password)
    {
        AddStyles();
        AddNotesSettings();
        var body = Body();
        AddCitationSettings();
        output.Carry(context.Carried);
        var statistics = new List<XAttribute>();
        if (context.Package.FirstRelationship("/", "extended-properties")?.Target is { } part && context.Package.Exists(part) && context.Package.ReadXml(part).Root is { } counts)
        {
            foreach (var (name, said) in new[] { ("Pages", "page-count"), ("Paragraphs", "paragraph-count"), ("Words", "word-count"), ("CharactersWithSpaces", "character-count"), ("Characters", "non-whitespace-character-count") })
            {
                if (counts.Elements().FirstOrDefault(e => e.Name.LocalName == name) is { } count && int.TryParse(count.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                    statistics.Add(new XAttribute(OdfNs.Meta + said, number));
            }
        }
        return output.Finish(body, masters, OdfMeta.Write(context.Package, part => context.Package.ReadXml(part), [.. statistics]), Settings(), password);
    }

    /// <summary>What LibreOffice is told of the ways a document of Word was laid out: it does without them what its own documents do.</summary>
    XElement Settings()
    {
        static XElement Item(string name, bool value) => new(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", name), new XAttribute(OdfNs.Config + "type", "boolean"), value ? "true" : "false");
        var profile = context.Profile;
        var modern = context.CompatibilityMode >= 15;
        string[] yes =
        [
            "AddParaLineSpacingToTableCells", "AddParaSpacingToTableCells", "AddParaTableSpacingAtStart", "AddVerticalFrameOffsets", "AlignTabStopPosition",
            "ApplyParagraphMarkFormatToNumbering", "ApplyParagraphMarkFormatToEmptyLineAtEndOfParagraph", "AutoFirstLineIndentDisregardLineSpace", "BackgroundParaOverDrawings", "ClippedPictures", "CollapseEmptyCellPara",
            "ConsiderTextWrapOnObjPos", "ContinuousEndnotes", "DisableOffPagePositioning", "DoNotMirrorRtlDrawObjs", "DropCapPunctuation", "EmptyDbFieldHidesPara", "FootnoteInColumnToPageEnd",
            "FrameAutowidthWithMorePara", "HeaderSpacingBelowLastPara",
            "IgnoreHiddenCharsForLineCalculation", "IgnoreTabsAndBlanksForLineCalculation", "MathBaselineAlignment", "MsWordCompTrailingBlanks",
            "NoClippingWithWrapPolygon", "NoNumberingShowFollowBy", "PaintHellOverHeaderFooter", "PropLineSpacingShrinksFirstLine", "SurroundTextWrapSmall",
            "TabAtLeftIndentForParagraphsInList", "TabOverSpacing", "TabOverflow", "TableRowKeep",
            "TreatSingleColumnBreakAsPageBreak", "UnbreakableNumberings",
        ];
        string[] no =
        [
            "ApplyTextAttrToEmptyLineAtEndOfParagraph", "ClipAsCharacterAnchoredWriterFlyFrames", "DoNotCaptureDrawObjsOnPage", "DoNotResetParaAttrsForNumFont", "HyphenateURLs", "IgnoreFirstLineIndentInNumbering", "InvertBorderSpacing",
            "ListLabelAlignmentIgnoresDirection", "MinRowHeightInclBorder", "OutlineLevelYieldsNumbering", "SmallCapsPercentage66", "StylesNoDefault", "SubtractFlysAnchoredAtFlys", "TabsRelativeToIndent", "UnxForceZeroExtLeading", "UseFormerLineSpacing", "UseFormerObjectPositioning",
            "UseFormerTextWrapping", "UseOldNumbering", "UseOldPrinterMetrics",
        ];
        var items = new List<(string Name, bool Value)>([.. yes.Select(n => (n, true)), .. no.Select(n => (n, false)), ("AddParaTableSpacing", profile.AddsSpacing), ("DoNotJustifyLinesWithManualBreak", !profile.ExpandsLineBreaks),
            ("EmbedFonts", context.Carried.Count > 0), ("GutterAtTop", context.Settings.Child("gutterAtTop").OnOff() == true),
            // Without this word a note's text begins at the indent of its lines, as it does in Word where a tab stands behind the sign. It holds for all notes.
            ("NoGapAfterNoteNumber", hanging.Tabbed <= hanging.Bare),
            // What Word does since its version of 2013, and did before.
            ("JustifyLinesWithShrinking", modern), ("AddFrameOffsets", !modern), ("HiddenParagraphMarkPerLineProperties", !modern), ("MsWordCompMinLineHeightByFly", !modern), ("TabOverMargin", !modern),
            ("AddExternalLeading", !context.Compat("noLeading")), ("AdjustTableLineHeightsToGridHeight", profile.OpenDocument ? !profile.CellsOffGrid : context.Compat("adjustLineHeightInTable")),
            // Whether pages have as many lines of a text grid as they have room for, from their top on.
            ("MsWordCompGridMetrics", Sections.All(s => s.Element.Child("docGrid").OwnNumber("rows") == null)),
            ("BalanceSpacesAndIdeographicSpaces", context.Compat("balanceSingleByteDoubleByteWidth")), ("MsWordUlTrailSpace", context.Compat("ulTrailSpace"))]);
        return new XElement(OdfNs.Office + "settings", new XElement(OdfNs.Config + "config-item-set", new XAttribute(OdfNs.Config + "name", "ooo:configuration-settings"),
            items.OrderBy(i => i.Name, StringComparer.Ordinal).Select(i => Item(i.Name, i.Value)),
            // Without this word a program may lay the text out by the resolution of the printer it finds, and ask that printer for every font.
            new XElement(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", "PrinterIndependentLayout"), new XAttribute(OdfNs.Config + "type", "string"), "high-resolution"),
            Compatibility() is { } words ? new XElement(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", OdfWords.Compatibility), new XAttribute(OdfNs.Config + "type", "string"), words) : null,
            SourcesText() is { } sources ? new XElement(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", OdfSources.Setting), new XAttribute(OdfNs.Config + "type", "string"), sources) : null));
    }

    /// <summary>
    /// The settings Word lays the document out by, where they are others than those of a document read from OpenDocument: this engine
    /// goes by them when it reads the file again, other programs pass over them.
    /// </summary>
    string? Compatibility()
    {
        List<string> said = context.CompatSetting("compatibilityMode") == null ? ["compatibilityMode=" + context.CompatibilityMode.ToString(CultureInfo.InvariantCulture)] : [];
        foreach (var option in context.Settings.Child("compat")?.Elements() ?? [])
        {
            var word = option.Name.LocalName == "compatSetting" ? option.Attr("name") + "=" + option.Val() : option.OnOff() == true ? option.Name.LocalName : "";
            if (word.Length > 1 && word.All(c => char.IsAsciiLetterOrDigit(c) || c is '=' or '-' or '.'))
                said.Add(word);
        }
        // The settings outside of those that say how lines run too.
        foreach (var name in OdfWords.OwnSettings)
        {
            if (name == "characterSpacingControl" ? context.Settings.Child(name).Val() is { } kind and not "doNotCompress" && kind.All(char.IsAsciiLetter) : context.Settings.Child(name).OnOff() == true)
                said.Add(name == "characterSpacingControl" ? name + "=" + context.Settings.Child(name).Val() : name);
        }
        // Where words are parted it counts too whether a document says how pages end with one: Word's own new ones do.
        var usual = said.Contains("compatibilityMode=15") && said.All(s => OdfWords.UsualCompatibility.Contains(s))
            && (said.Contains("useWord2013TrackBottomHyphenation=0") || context.Settings.Child("autoHyphenation").OnOff() != true);
        return usual ? null : string.Join(' ', said);
    }

    // Styles.

    /// <summary>A style others name: what the file calls it, and all it comes to.</summary>
    /// <param name="Listed">The list its paragraphs stand in by themselves.</param>
    /// <param name="Indented">Whether it or one it stands on says where its lines begin.</param>
    sealed record Named(string Name, OdfSaid Lines, OdfSaid Letters, (string Num, int Level)? Listed, bool Indented, bool Outlined);

    readonly Dictionary<string, Named> paragraphs = new(StringComparer.Ordinal);

    /// <summary>The styles of letters: what the file calls them, and what they say themselves.</summary>
    readonly Dictionary<string, (string Name, OdfSaid Said)> letters = new(StringComparer.Ordinal);

    /// <summary>The style of paragraphs that name none.</summary>
    Named standard = null!;

    /// <summary>A style of letters that says nothing, for links whose letters look like those around them.</summary>
    const string Neutral = "Default_20_Paragraph_20_Font";

    /// <summary>The names of the styles by a table of the reader's, the other way round.</summary>
    static Dictionary<string, string> Reversed(Dictionary<string, string> usual)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, words) in usual)
            result.TryAdd(words, name);
        return result;
    }

    static readonly Dictionary<string, string> ParagraphNames = Reversed(OdfWords.Usual), LetterNames = Reversed(OdfWords.UsualLetters);

    static string Called(string name, Dictionary<string, string> usual)
    {
        if (usual.TryGetValue(name, out var known))
            return known;
        foreach (var (word, said) in new[] { ("heading ", "Heading "), ("toc ", "Contents "), ("index ", "Index ") })
        {
            if (name.StartsWith(word, StringComparison.OrdinalIgnoreCase) && name.Length == word.Length + 1 && char.IsAsciiDigit(name[^1]))
                return said + name[^1];
        }
        return name;
    }

    /// <summary>The names people see of the styles of letters.</summary>
    readonly HashSet<string> usedByLetters = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>A name as people see it that no other style has.</summary>
    static string Sole(string name, HashSet<string> used)
    {
        // A name is one word of XML: what is not a letter in one stands coded in it.
        name = new string([.. name.Where(c => c >= ' ' && !char.IsSurrogate(c))]).Trim();
        if (name.Length == 0)
            name = "Style";
        var result = name;
        for (var i = 2; !used.Add(result); i++)
            result = name + " " + i.ToString(CultureInfo.InvariantCulture);
        return result;
    }

    void AddStyles()
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        XElement Defined(string family, string shown, string name, params XObject?[] said) => new(Style("style"), new XAttribute(Style("name"), name), name != shown ? new XAttribute(Style("display-name"), shown) : null,
            new XAttribute(Style("family"), family), said);

        // What holds where nothing else is said.
        var (defaultLines, defaultLetters) = (Lines(styles.DefaultParagraph), Letters(styles.DefaultRun));
        defaultLetters.Say("hyphens", Hyphens(styles.DefaultParagraph));
        var lines = defaultLines.Element(Style("paragraph-properties"))!;
        lines.SetAttributeValue(Style("tab-stop-distance"), Points(context.DefaultTabStop));
        if (context.Settings.Child("consecutiveHyphenLimit").Number("val") is > 0 and < 100 and var most)
            lines.SetAttributeValue(Fo("hyphenation-ladder-count"), most);
        if (context.Settings.Child("autoHyphenation").OnOff() == true && (context.Profile.HyphenMoves || context.Profile.HyphenBreaksAnew))
        {
            // No page ends with a part of a word: its line goes on to the next one, or that word alone.
            lines.SetAttributeValue(Fo("hyphenation-keep"), "page");
            if (context.Profile.HyphenBreaksAnew)
                lines.SetAttributeValue(OdfNs.Loext + "hyphenation-keep-line", "true");
        }
        output.Common.Add(new XElement(Style("default-style"), new XAttribute(Style("family"), "paragraph"), lines, defaultLetters.Element(Style("text-properties"))));
        output.Common.Add(new XElement(Style("default-style"), new XAttribute(Style("family"), "table"), new XElement(Style("table-properties"), new XAttribute(OdfNs.Table + "border-model", "collapsing"))));
        output.Common.Add(new XElement(Style("default-style"), new XAttribute(Style("family"), "table-row"), new XElement(Style("table-row-properties"), new XAttribute(Fo("keep-together"), "auto"))));

        // The style of paragraphs that name none goes first: no other may take its name.
        var all = styles.All.Where(s => s.Type == "paragraph").OrderBy(s => s.Id != styles.DefaultParagraphStyle).ToList();
        var shown = new Dictionary<string, (string Shown, string Name)>(StringComparer.Ordinal);
        foreach (var style in all)
        {
            var name = Sole(style.Id == styles.DefaultParagraphStyle ? "Standard" : Called(style.Name ?? style.Id, ParagraphNames), used);
            shown[style.Id] = (name, OdfStyles.Encode(name));
        }
        var byLetters = new Dictionary<string, (string Shown, string Name)>(StringComparer.Ordinal);
        usedByLetters.Add("Default Paragraph Font");
        var allLetters = styles.All.Where(s => s.Type == "character" && s.Id != styles.DefaultCharacterStyle).ToList();
        foreach (var style in allLetters)
        {
            var name = Sole(Called(style.Name ?? style.Id, LetterNames), usedByLetters);
            byLetters[style.Id] = (name, OdfStyles.Encode(name));
        }

        Named Paragraph(StyleDefinition style)
        {
            if (paragraphs.TryGetValue(style.Id, out var known))
                return known;
            var parent = style.BasedOn != null && style.BasedOn != style.Id && styles.Find(style.BasedOn) is { Type: "paragraph" } below && !styles.Chain(below.Id).Any(s => s.Id == style.Id) ? Paragraph(below) : null;
            var format = styles.Paragraph(style.Id, null);
            OwnUnits(format, style.Id);
            var own = new ParagraphFormat();
            own.Apply(style.ParagraphProperties);
            var listed = LevelOf(format, style.Id) is { } level && ListOf(format.NumberingId) is { } ? (format.NumberingId!, level) : ((string, int)?)null;
            var (baseLines, baseLetters) = (parent?.Lines ?? defaultLines, parent?.Letters ?? defaultLetters);
            if (listed is var (num, at) && context.Numbering.Find(num)?.Levels[at] is { } said && listed != parent?.Listed)
            {
                // The level's own indents stand below those the style says beside its number.
                format = styles.Paragraph(style.Id, null, said.ParagraphProperties, null, numberingUnderStyle: true);
                OwnUnits(format, style.Id);
                baseLines = baseLines.With(IndentsOf(num, at));
            }
            var (allLines, letters) = (Lines(format), Letters(styles.Run(style.Id, null, null)));
            letters.Say("hyphens", Hyphens(format));
            var less = allLines.Less(baseLines);
            var outline = format.OutlineLevel is >= 0 and <= 8 and var deep ? deep + 1 : (int?)null;
            var (name, encoded) = shown[style.Id];
            var result = new Named(encoded, allLines, letters, listed, parent?.Indented == true || less.Says(Indent), outline != null);
            paragraphs[style.Id] = result;
            var next = style.Next is { } follows && follows != style.Id && shown.TryGetValue(follows, out var after) ? after.Name : null;
            var twin = style.Element.Child("link").Val() is { } link && byLetters.TryGetValue(link, out var other) ? other.Name : null;
            var list = listed is var (n, l) ? listed == parent?.Listed ? null : (ListOf(n), l + 1) : parent?.Listed != null ? ("", 0) : ((string?, int)?)null;
            var element = Defined("paragraph", name, encoded, CalledOf(style.Element), parent != null ? new XAttribute(Style("parent-style-name"), parent.Name) : null, next != null ? new XAttribute(Style("next-style-name"), next) : null,
                twin != null ? new XAttribute(Loext("linked-style-name"), twin) : null, own.OutlineLevel is not null ? new XAttribute(Style("default-outline-level"), outline?.ToString(CultureInfo.InvariantCulture) ?? "") : null,
                list is var (listName, _) ? new XAttribute(Style("list-style-name"), listName ?? "") : null, list is (_, > 0) deeper ? new XAttribute(Loext("list-level"), deeper.Item2) : null,
                KindOf(style) is { } kind ? new XAttribute(Style("class"), kind) : null,
                style.Element.Child("semiHidden").OnOff() == true && style.Element.Child("unhideWhenUsed").OnOff() != true ? new XAttribute(Loext("hidden"), "true") : null,
                less.Element(Style("paragraph-properties")), letters.Less(baseLetters).Element(Style("text-properties")));
            output.Common.Add(element);
            return result;
        }
        foreach (var style in all)
            Paragraph(style);
        standard = styles.DefaultParagraphStyle != null && paragraphs.TryGetValue(styles.DefaultParagraphStyle, out var usual) ? usual : new Named("Standard", defaultLines, defaultLetters, null, false, false);
        if (styles.DefaultParagraphStyle == null || !paragraphs.ContainsKey(styles.DefaultParagraphStyle))
            output.Common.Add(Defined("paragraph", "Standard", "Standard", new XAttribute(Style("class"), "text")));

        output.Common.Add(Defined("text", "Default Paragraph Font", Neutral));
        foreach (var style in allLetters)
        {
            var parent = style.BasedOn != null && style.BasedOn != style.Id && byLetters.TryGetValue(style.BasedOn, out var below) && !styles.Chain(style.BasedOn).Any(s => s.Id == style.Id) ? below.Name : null;
            var (name, encoded) = byLetters[style.Id];
            var said = LettersOf(style.Id);
            letters[style.Id] = (encoded, said);
            output.Common.Add(Defined("text", name, encoded, CalledOf(style.Element), parent != null ? new XAttribute(Style("parent-style-name"), parent) : null,
                style.Element.Child("semiHidden").OnOff() == true && style.Element.Child("unhideWhenUsed").OnOff() != true ? new XAttribute(Loext("hidden"), "true") : null,
                (parent != null ? said.Less(LettersOf(style.BasedOn!)) : said).Element(Style("text-properties"))));
        }
        output.Common.Add(Defined("graphic", "Graphics", "Graphics"));
        // Without an anchor there the words of a shape that stands in a centred line, or in a group in it, stay behind at its left in LibreOffice (measured).
        output.Common.Add(Defined("graphic", "Frame", "Frame", new XElement(Style("graphic-properties"), new XAttribute(Text("anchor-type"), "paragraph"))));
        // Headings are numbered by lists of their own where they are: the outline itself counts nothing.
        output.Common.Add(new XElement(Text("outline-style"), new XAttribute(Style("name"), "Outline"), Enumerable.Range(1, 10).Select(level => new XElement(Text("outline-level-style"), new XAttribute(Text("level"), level),
            new XAttribute(Style("num-format"), ""), new XElement(Style("list-level-properties"), new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"),
                new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), "nothing")))))));
        AddLineNumbers();
    }

    /// <summary>The groups the programs show styles in.</summary>
    static string? KindOf(StyleDefinition style) => style.Name?.ToLowerInvariant() switch
    {
        "normal" or "body text" or "body text indent" or "body text first indent" => "text",
        "header" or "footer" or "caption" or "footnote text" or "endnote text" or "envelope address" or "envelope return" => "extra",
        "title" or "subtitle" => "chapter",
        { } name when name.StartsWith("heading ", StringComparison.Ordinal) => "text",
        { } name when name.StartsWith("toc ", StringComparison.Ordinal) || name.StartsWith("index ", StringComparison.Ordinal) => "index",
        _ => null,
    };

    /// <summary>Whether the words of a paragraph are parted, and how much room a line has to leave for it: Word fills justified lines whatever they leave.</summary>
    XObject?[] Hyphens(ParagraphFormat format)
    {
        if (context.Settings.Child("autoHyphenation").OnOff() != true || format.SuppressAutoHyphens == true)
            return [new XAttribute(Fo("hyphenate"), "false")];
        var fills = format.Justification is "both" or "distribute" && context.Profile.SqueezesJustifiedLines;
        var zone = fills ? 0 : context.Profile.FixedHyphenationZone ? 18 : context.Settings.Child("hyphenationZone").Twips("val") ?? 18;
        return
        [
            new XAttribute(Fo("hyphenate"), "true"), new XAttribute(OdfNs.Loext + "hyphenation-zone", zone > 0 ? Math.Round(zone * 20).ToString(CultureInfo.InvariantCulture) : "no-limit"),
            context.Settings.Child("doNotHyphenateCaps").OnOff() == true ? new XAttribute(OdfNs.Loext + "hyphenation-no-caps", "true") : null,
        ];
    }

    /// <summary>A paragraph's indents in characters and its spacing in lines in points.</summary>
    void OwnUnits(ParagraphFormat format, string? styleId)
    {
        format.ApplyLineUnits(ParagraphFormat.LineUnit(SectionAt?.Element));
        if (format.LeftChars is null or 0 && format.RightChars is null or 0 && format.FirstLineChars is null or 0)
            return;
        var normal = styles.Run(styles.DefaultParagraphStyle, null, null).Size ?? 10;
        format.ApplyCharacterUnits(normal, styles.Run(styleId, null, null).Size ?? normal);
    }

    void AddLineNumbers()
    {
        var numbered = context.Document.Descendants(W + "lnNumType").FirstOrDefault(l => l.Number("countBy") is null or > 0);
        if (numbered == null)
            return;
        var style = styles.All.FirstOrDefault(s => s.Type == "character" && string.Equals(s.Name, "line number", StringComparison.OrdinalIgnoreCase));
        output.Common.Add(new XElement(Text("linenumbering-configuration"), style != null && letters.TryGetValue(style.Id, out var named) ? new XAttribute(Text("style-name"), named.Name) : null, new XAttribute(Text("number-lines"), "true"),
            new XAttribute(Text("increment"), Math.Max(1, (int)(numbered.Number("countBy") ?? 1))), new XAttribute(Text("offset"), Points(numbered.Twips("distance") is > 0 and var distance ? distance : 18)),
            new XAttribute(Style("num-format"), FormatOf((string?)numbered.Attribute(Wml.Own + "format"))), Beside((string?)numbered.Attribute(Wml.Own + "format")),
            new XAttribute(Text("number-position"), (string?)numbered.Attribute(Wml.Own + "place") ?? "left"),
            new XAttribute(Text("count-empty-lines"), (string?)numbered.Attribute(Wml.Own + "empty") == "0" ? "false" : "true"), new XAttribute(Text("count-in-text-boxes"), "false"),
            new XAttribute(Text("restart-on-page"), numbered.Attr("restart") is null or "newPage" ? "true" : "false"),
            numbered.Attribute(Wml.Own + "between") is { } between ? new XElement(Text("linenumbering-separator"), new XAttribute(Text("increment"), (string?)numbered.Attribute(Wml.Own + "betweenBy") ?? "1"), between.Value) : null));
    }
}

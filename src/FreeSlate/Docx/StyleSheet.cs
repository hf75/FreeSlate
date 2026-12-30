using System.Xml.Linq;

namespace FreeSlate.Docx;

/// <summary>A style of the styles part: its type, the style it is based on and the formatting it states.</summary>
public sealed class StyleDefinition
{
    public required string Id { get; init; }
    public required string Type { get; init; }
    public string? Name { get; init; }
    public string? BasedOn { get; init; }
    public string? Next { get; init; }
    public bool Default { get; init; }
    public XElement? ParagraphProperties { get; init; }
    public XElement? RunProperties { get; init; }
    public XElement? TableProperties { get; init; }
    public XElement Element { get; init; } = new("style");
}

/// <summary>
/// The styles part (catalog: style.definitions, style.defaults): document defaults and styles, and the resolution of
/// paragraph and character formatting through the style hierarchy (ISO/IEC 29500 17.7.2): document defaults, table
/// style, numbering, paragraph style, character style, direct formatting, each style along its basedOn chain.
/// </summary>
public sealed class StyleSheet
{
    readonly Dictionary<string, StyleDefinition> styles = new(StringComparer.Ordinal);

    /// <summary>All of them, each once.</summary>
    internal IEnumerable<StyleDefinition> All => styles.Values.Distinct();

    public RunFormat DefaultRun { get; } = new();
    public ParagraphFormat DefaultParagraph { get; } = new();

    /// <summary>
    /// The default paragraph style, applied where a paragraph names none: the last paragraph style marked w:default,
    /// without one the paragraph style named Normal, in any case (measured with docx/local/nodefault-id, -name,
    /// -other, -lower, -first, -mine, -two: its id does not count).
    /// </summary>
    public string? DefaultParagraphStyle { get; }

    /// <summary>
    /// Whether a table style's font size and justification win over the default paragraph style's in its cells where
    /// that style gives 12 pt or left alignment itself, a size of the table style's (or the document default's where it
    /// gives none, TableReader) but 10 pt: where the compatibility settings leave overrideTableStyleFontSizeAndJustification
    /// off (DocumentContext; measured with docx/local/tso-*: a table style of 8 pt and centred over Normal of 12 pt sets
    /// text of Normal and of a style based on it without a size 8 pt and centred in modes 11, 12 and 14, a style of its
    /// own size keeps it; Normal of 10, 11 or 14 pt keeps its size, aligned right its alignment, aligned left explicitly
    /// not; table styles of 9, 11 and 14 pt win, of 10 pt not; mode 15 and mode 11 with the setting 1 as styles stack;
    /// docx/external/libreoffice/extras-ooxmlexport/tdf118812_tableStyles-comprehensive; tdf90906_colAutoB, tsx-*:
    /// Table Grid of 10 pt).
    /// </summary>
    public bool TableStyleOverridesNormal
    {
        get => tableStyleOverridesNormal;
        set
        {
            tableStyleOverridesNormal = value;
            Forget();
        }
    }

    bool tableStyleOverridesNormal;

    /// <summary>
    /// What Paragraph and Run resolve below a paragraph's or run's own formatting, by what they resolve it from: a
    /// document's paragraphs and runs are many, their styles few. Those under a table style's level are kept for the
    /// level asked with last only, as each cell has its own (TableReader).
    /// </summary>
    readonly Dictionary<(string? Style, XElement? Numbering, bool UnderStyle), ParagraphFormat> paragraphBases = [];
    readonly Dictionary<(string? Style, XElement? Numbering, bool UnderStyle), ParagraphFormat> tableParagraphBases = [];
    ParagraphFormat? tableParagraphLevel;
    readonly Dictionary<(string? ParagraphStyle, string? CharacterStyle), RunFormat> runBases = [];
    readonly Dictionary<(string? ParagraphStyle, string? CharacterStyle), RunFormat> tableRunBases = [];
    RunFormat? tableRunLevel;

    /// <summary>Forgets what Paragraph and Run resolved, where the styles or the way they resolve change.</summary>
    void Forget()
    {
        paragraphBases.Clear();
        tableParagraphBases.Clear();
        runBases.Clear();
        tableRunBases.Clear();
        (tableParagraphLevel, tableRunLevel) = (null, null);
    }

    /// <summary>The default character style ("Default Paragraph Font").</summary>
    public string? DefaultCharacterStyle { get; }

    static readonly XElement TemplateParagraph = new(Wml.W + "pPr",
        new XElement(Wml.W + "spacing", new XAttribute(Wml.W + "after", "160"), new XAttribute(Wml.W + "line", "278"), new XAttribute(Wml.W + "lineRule", "auto")));

    /// <summary>
    /// The document defaults Word gives a document without a styles part: those of its own Normal template as its
    /// styles part states them, the document theme's minor fonts at 12 pt, kerning and standard and contextual
    /// ligatures, 8 pt after paragraphs and 1.16 lines (measured with docx/local/defaults-none: without a theme part
    /// Aptos, East Asian text falling back from it, Arabic without w:rtl in Arial; thd-nostyles-georgia,
    /// thd-nodef-calibri: with a theme of Georgia or Calibri those, right-to-left text in Times New Roman;
    /// docx/external/libreoffice/extras-ooxmlexport/tdf108496). So it does for each of w:rPrDefault and w:pPrDefault
    /// a styles part leaves out (also in an empty w:docDefaults, in every mode: thd-emptydef-georgia, thd-ppr-georgia,
    /// thd-nodef-georgia-12, -14; thd2-b prints as thd2-c, which names these theme fonts); where they are, empty ones
    /// too, Times New Roman 10 pt and single spacing are the base (docx/local/defaults-empty, nodefaults-none, -empty,
    /// -run, -para).
    /// </summary>
    static readonly XElement TemplateThemeRun = new(Wml.W + "rPr",
        new XElement(Wml.W + "rFonts", new XAttribute(Wml.W + "asciiTheme", "minorHAnsi"), new XAttribute(Wml.W + "eastAsiaTheme", "minorHAnsi"),
            new XAttribute(Wml.W + "hAnsiTheme", "minorHAnsi"), new XAttribute(Wml.W + "cstheme", "minorBidi")),
        new XElement(Wml.W + "kern", new XAttribute(Wml.W + "val", "2")),
        new XElement(Wml.W + "sz", new XAttribute(Wml.W + "val", "24")),
        new XElement(Wml.W + "szCs", new XAttribute(Wml.W + "val", "24")),
        new XElement(Wml.W14 + "ligatures", new XAttribute(Wml.W14 + "val", "standardContextual")));

    /// <param name="fromTemplate">
    /// Whether the styles update from the template on opening (w:linkStyles) without one attached: Word takes its
    /// Normal template's document defaults and its Normal style, which states nothing, the document's other styles
    /// based on them (measured with docx/local/lsk-1: Arial 10 pt single in Normal turns to the theme font at 12 pt,
    /// 1.16 lines and 8 pt after, a heading keeps its 16 pt bold; lsk-2: with a template attached that cannot be found
    /// nothing changes; docx/external/libreoffice/extras-ooxmlexport/tdf61000).
    /// </param>
    /// <param name="effects">Word 2010's copy of the styles (stylesWithEffects.xml), for its Normal Table.</param>
    public StyleSheet(XDocument? document, bool fromTemplate = false, XDocument? effects = null)
    {
        var root = document?.Root;
        if (root == null)
        {
            DefaultRun.Apply(TemplateThemeRun);
            DefaultParagraph.Apply(TemplateParagraph);
            return;
        }
        var defaults = root.Child("docDefaults");
        if (fromTemplate)
        {
            DefaultRun.Apply(TemplateThemeRun);
            DefaultParagraph.Apply(TemplateParagraph);
        }
        else
        {
            DefaultRun.Apply(defaults.Child("rPrDefault") is { } runDefault ? runDefault.Child("rPr") : TemplateThemeRun);
            DefaultParagraph.Apply(defaults.Child("pPrDefault") is { } paragraphDefault ? paragraphDefault.Child("pPr") : TemplateParagraph);
        }
        var builtIn = new Dictionary<(string Type, string Name), List<string>>();
        foreach (var e in root.Elements(Wml.W + "style"))
        {
            // A style without an id has its name for one, as it is (measured with docx/local/styleid: a paragraph naming
            // it applies it, one naming it without its spaces or in another case not, nor one naming a style that has
            // an id by its name; docx/external/poi/60329, written by SQL Server Reporting Services).
            var id = e.Attr("styleId") ?? e.Child("name").Val();
            if (id == null)
                continue;
            var style = new StyleDefinition
            {
                Id = id,
                Type = e.Attr("type") ?? "paragraph",
                Name = e.Child("name").Val(),
                BasedOn = e.Child("basedOn").Val(),
                Next = e.Child("next").Val(),
                Default = e.Attr("default") is "1" or "true" or "on",
                ParagraphProperties = e.Child("pPr"),
                // Run properties written inside the style's w:pPr (not the schema's place) are the style's too, under its
                // own w:rPr (LibreOffice's extras-ooxmlexport/tdf135774_numberingCRProps: a style's w:pPr/w:rPr/w:highlight
                // highlights its paragraphs' runs in Word).
                RunProperties = e.Child("pPr")?.Child("rPr") is { HasElements: true } markRun
                    ? new XElement(Wml.W + "rPr", markRun.Elements(), e.Child("rPr")?.Elements() ?? [])
                    : e.Child("rPr"),
                TableProperties = e.Child("tblPr"),
                Element = e,
            };
            // Word keeps its own Normal Table: of a table style of that name only its place counts (docx/local/
            // tn-default, tn-explicit, tn-named-only, tdef-zero: no borders, indent or text formatting of it show,
            // cells keep 5.4 pt margins left and right; a style with its id and another name is used as it is).
            if (style.Type == "table" && string.Equals(style.Name, "Normal Table", StringComparison.OrdinalIgnoreCase))
                style = BuiltInNormalTable(id, style.Default);
            // The template's Normal style states nothing.
            if (fromTemplate && style.Type == "paragraph" && string.Equals(style.Name, "Normal", StringComparison.OrdinalIgnoreCase))
                style = new StyleDefinition
                {
                    Id = id, Type = "paragraph", Name = style.Name, Next = style.Next, Default = style.Default,
                    Element = new XElement(Wml.W + "style", new XAttribute(Wml.W + "type", "paragraph"), new XAttribute(Wml.W + "styleId", id),
                        new XElement(Wml.W + "name", new XAttribute(Wml.W + "val", style.Name!))),
                };
            if (styles.TryAdd(id, style) && style.Name is { } styleName && BuiltInNames.Contains(styleName))
            {
                if (!builtIn.TryGetValue((style.Type, styleName.ToLowerInvariant()), out var ids))
                    builtIn[(style.Type, styleName.ToLowerInvariant())] = ids = [];
                ids.Add(id);
            }
            if (style.Default && style.Type == "paragraph")
                DefaultParagraphStyle = id;
            if (style.Default && style.Type == "character")
                DefaultCharacterStyle = id;
            if (style.Default && style.Type == "table")
                DefaultTableStyle = id;
        }
        // A built-in style defined twice under its name in any case is the later definition, also where a paragraph
        // names the earlier one (measured with docx/local/dupst-*: "footnote text" of 20 pt, then "Footnote Text"
        // empty, a paragraph of the first prints in Normal's 11 pt; custom names keep the first; docx/external/tika/
        // testWORD_various).
        foreach (var ids in builtIn.Values.Where(ids => ids.Count > 1))
        {
            var last = styles[ids[^1]];
            foreach (var earlier in ids.Take(ids.Count - 1))
            {
                styles[earlier] = new StyleDefinition
                {
                    Id = earlier, Type = last.Type, Name = last.Name, BasedOn = last.BasedOn, Next = last.Next, Default = styles[earlier].Default,
                    ParagraphProperties = last.ParagraphProperties, RunProperties = last.RunProperties, TableProperties = last.TableProperties,
                    Element = last.Element,
                };
            }
        }
        // A styles part without a default table style takes Word's Normal Table where Word 2010's copy of the styles
        // has it (measured with docx/local/swe-tbl: cells with 5.4 pt margins, the table's edge outdented by them, as
        // with the style in styles.xml, swe-own*; swe-none without it: none; its other styles do not count, swe-font,
        // swe-pstyle, swe-tstyle; LibreOffice's core-ooxml-pass/liststyle-gridbefore).
        if (DefaultTableStyle == null
            && effects?.Root?.Elements(Wml.W + "style").FirstOrDefault(e => e.Attr("type") == "table" && e.Attr("default") is "1" or "true" or "on"
                && string.Equals(e.Child("name").Val(), "Normal Table", StringComparison.OrdinalIgnoreCase)) is { } normalTable
            && (normalTable.Attr("styleId") ?? "TableNormal") is var tableId && !styles.ContainsKey(tableId))
        {
            styles[tableId] = BuiltInNormalTable(tableId, true);
            DefaultTableStyle = tableId;
        }
        DefaultParagraphStyle ??= IdByName("Normal", "paragraph");
    }

    /// <summary>Names of Word's built-in styles that a document may define twice (the later definition counts).</summary>
    static readonly HashSet<string> BuiltInNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "footnote text", "endnote text", "footnote reference", "endnote reference", "annotation text", "annotation reference",
        "header", "footer", "caption", "title", "subtitle", "balloon text", "list paragraph", "no spacing", "quote",
        "intense quote", "page number", "line number", "body text", "plain text", "hyperlink", "followedhyperlink",
        "heading 1", "heading 2", "heading 3", "heading 4", "heading 5", "heading 6", "heading 7", "heading 8", "heading 9",
        "toc 1", "toc 2", "toc 3", "toc 4", "toc 5", "toc 6", "toc 7", "toc 8", "toc 9",
    };

    /// <summary>Word's own Normal Table under a document's id for it: no indent, cell margins 0 and 5.4 pt.</summary>
    static StyleDefinition BuiltInNormalTable(string id, bool isDefault)
    {
        XElement Margin(string side, int twips) =>
            new(Wml.W + side, new XAttribute(Wml.W + "w", twips), new XAttribute(Wml.W + "type", "dxa"));
        var element = new XElement(Wml.W + "style", new XAttribute(Wml.W + "type", "table"), new XAttribute(Wml.W + "styleId", id),
            new XElement(Wml.W + "name", new XAttribute(Wml.W + "val", "Normal Table")),
            new XElement(Wml.W + "tblPr",
                new XElement(Wml.W + "tblInd", new XAttribute(Wml.W + "w", 0), new XAttribute(Wml.W + "type", "dxa")),
                new XElement(Wml.W + "tblCellMar", Margin("top", 0), Margin("left", 108), Margin("bottom", 0), Margin("right", 108))));
        return new StyleDefinition
        {
            Id = id, Type = "table", Name = "Normal Table", Default = isDefault, TableProperties = element.Element(Wml.W + "tblPr"), Element = element,
        };
    }

    /// <summary>
    /// The default table style, applied where a table names none: the last table style marked w:default
    /// (docx/local/tdef-two); none without one.
    /// </summary>
    public string? DefaultTableStyle { get; }

    public StyleDefinition? Find(string? id) => id != null && styles.TryGetValue(id, out var style) ? style : null;

    /// <summary>
    /// A style by its name, in any case (Word's built-in styles by their English names, "heading 1", "toc 1", whatever their ids, which
    /// Word writes in the language of its interface: "berschrift1", "Verzeichnis1"), or null.
    /// </summary>
    public StyleDefinition? Named(string name) => styles.Values.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Adds a paragraph style of imported content (an RTF chunk's style the document lacks) with its own paragraph and
    /// run properties; returns its id.
    /// </summary>
    public string AddImported(string name, XElement paragraphProperties, XElement runProperties)
    {
        var id = "Imported" + new string(name.Where(char.IsAsciiLetterOrDigit).ToArray());
        for (var n = 2; styles.ContainsKey(id); n++)
            id = "Imported" + new string(name.Where(char.IsAsciiLetterOrDigit).ToArray()) + n;
        var element = new XElement(Wml.W + "style", new XAttribute(Wml.W + "type", "paragraph"), new XAttribute(Wml.W + "styleId", id),
            new XElement(Wml.W + "name", new XAttribute(Wml.W + "val", name)), new XElement(paragraphProperties), new XElement(runProperties));
        styles[id] = new StyleDefinition
        {
            Id = id, Type = "paragraph", Name = name, ParagraphProperties = element.Element(Wml.W + "pPr"), RunProperties = element.Element(Wml.W + "rPr"), Element = element,
        };
        Forget();
        return id;
    }

    /// <summary>The id of the style of a type with a name (w:name, ignoring case), or null.</summary>
    public string? IdByName(string name, string type) =>
        styles.Values.FirstOrDefault(s => s.Type == type && string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))?.Id;

    /// <summary>
    /// The id Word makes of the name a style has in its user interface: without blanks and letters beyond ASCII. Fields call styles by these names, in whatever
    /// language Word spoke (docx/external/libreoffice/extras-ooxmlexport/StyleRef-DE: "Intensive Hervorhebung" is Intense Emphasis with the id
    /// IntensiveHervorhebung). Null where too little is left to go by.
    /// </summary>
    public static string? IdOfShown(string name) =>
        string.Concat(name.Where(char.IsAsciiLetterOrDigit)) is { Length: > 2 } id && char.IsAsciiLetter(id[0]) ? id : null;

    /// <summary>A style and the styles it is based on, the root first (cycles are cut).</summary>
    public List<StyleDefinition> Chain(string? id)
    {
        var chain = new List<StyleDefinition>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (var style = Find(id); style != null && seen.Add(style.Id); style = Find(style.BasedOn))
            chain.Insert(0, style);
        return chain;
    }

    /// <summary>The paragraph style of a paragraph: its own if it exists and is a paragraph style, else the default one.</summary>
    public string? ParagraphStyleOf(string? id) => Find(id) is { Type: "paragraph" } ? id : DefaultParagraphStyle;

    /// <summary>The paragraph formatting of a paragraph with this style and direct formatting.</summary>
    /// <param name="numbering">The paragraph properties of the paragraph's list level, between the style and the direct formatting.</param>
    /// <param name="table">The paragraph properties of the table style of the paragraph's cell, above the document defaults.</param>
    /// <param name="numberingUnderStyle">
    /// Whether the list level's properties go under the style's: where the numbering comes from the paragraph style,
    /// the style's indents and tabs override the level's attribute by attribute (measured with docx/local/styleind-A …
    /// -H: a style's left 1080 with a level's left 1620 and hanging 360 makes left 1080 and hanging 360); where the
    /// paragraph numbers itself, the level's override the style's (docx/generated/lists).
    /// </param>
    public ParagraphFormat Paragraph(string? styleId, ParagraphFormat? direct, XElement? numbering = null, ParagraphFormat? table = null,
        bool numberingUnderStyle = false)
    {
        if (table != null && !ReferenceEquals(table, tableParagraphLevel))
        {
            tableParagraphBases.Clear();
            tableParagraphLevel = table;
        }
        var bases = table != null ? tableParagraphBases : paragraphBases;
        if (!bases.TryGetValue((styleId, numbering, numberingUnderStyle), out var resolved))
            bases[(styleId, numbering, numberingUnderStyle)] = resolved = Styled(styleId, numbering, table, numberingUnderStyle);
        var result = resolved.Clone();
        if (direct != null)
            result.Overlay(direct);
        return result;
    }

    /// <summary>The paragraph formatting of a paragraph with this style and no direct formatting (see Paragraph).</summary>
    ParagraphFormat Styled(string? styleId, XElement? numbering, ParagraphFormat? table, bool numberingUnderStyle)
    {
        var result = DefaultParagraph.Clone();
        if (table != null)
            result.Overlay(table);
        // Under the style that numbers the paragraph, above the styles it is based on (measured with docx/local/lvb-base,
        // lvb-own, lvb-derived: a level's left 2160 over a base style's 1440, under the numbering style's own 1440 and
        // under a style based on it; docx/external/libreoffice/extras-ooxmlexport/n778836).
        var chain = Chain(ParagraphStyleOf(styleId));
        var holder = numbering != null && numberingUnderStyle
            ? Math.Max(0, chain.FindLastIndex(style => style.ParagraphProperties?.Element(Wml.W + "numPr") != null))
            : -1;
        for (var k = 0; k <= chain.Count; k++)
        {
            if (k == holder)
            {
                var level = new ParagraphFormat();
                level.Apply(numbering);
                result.Overlay(level);
            }
            if (k < chain.Count)
            {
                var own = new ParagraphFormat();
                own.Apply(chain[k].ParagraphProperties);
                // A style's indent of 0 characters without one in twips beside it makes that indent 0, over the styles
                // it is based on; in direct formatting 0 characters keep the twips (measured with docx/local/chi-15,
                // chi-14: leftChars 0 on a base style's left of 2880 begins the lines at the margin, firstLineChars or
                // hangingChars 0 drop a base style's hanging; the same directly keeps them; docx/external/libreoffice/
                // extras-ooxmlexport/tdf167721_chUnits2, tdf167721_chUnits3).
                if (chain[k].ParagraphProperties?.Element(Wml.W + "ind") is { } ind)
                {
                    if ((ind.Number("startChars") ?? ind.Number("leftChars")) == 0 && ind.Twips("start") == null && ind.Twips("left") == null)
                        own.Left = 0;
                    if ((ind.Number("endChars") ?? ind.Number("rightChars")) == 0 && ind.Twips("end") == null && ind.Twips("right") == null)
                        own.Right = 0;
                    if ((ind.Number("hangingChars") ?? ind.Number("firstLineChars")) == 0 && ind.Twips("hanging") == null && ind.Twips("firstLine") == null)
                        own.FirstLine = 0;
                }
                // A style that switches numbering off (w:numId 0) drops the left and first-line indents of the styles
                // it is based on, numbered or not, for itself and the styles based on it; the right one stays
                // (measured with docx/local/nzs-15, nzs-14: under a numbered style of left 2000, right 1500, hanging 500
                // such styles' lines begin at the margin, with a left of their own of 1000 there, and end 1500 twips
                // from the right; docx/external/libreoffice/extras-ooxmlexport/tdf132752).
                if (own.NumberingId == "0")
                    (result.Left, result.FirstLine, result.LeftChars, result.FirstLineChars)
                        = (DefaultParagraph.Left, DefaultParagraph.FirstLine, DefaultParagraph.LeftChars, DefaultParagraph.FirstLineChars);
                result.Overlay(own);
            }
        }
        if (TableStyleOverridesNormal && table?.Justification != null && result.Justification is "left" or "start"
            && chain.LastOrDefault(s => s.ParagraphProperties?.Element(Wml.W + "jc") != null)?.Id == DefaultParagraphStyle)
            result.Justification = table.Justification;
        if (numbering != null && !numberingUnderStyle)
        {
            var level = new ParagraphFormat();
            level.Apply(numbering);
            result.Overlay(level);
        }
        return result;
    }

    /// <summary>
    /// The character formatting of a run: document defaults, the paragraph style's run properties, the character style's,
    /// then the run's own (<paramref name="direct"/>), with toggle properties combined per ISO/IEC 29500 17.7.3.
    /// </summary>
    public RunFormat Run(string? paragraphStyleId, string? characterStyleId, RunFormat? direct, RunFormat? extraLevel = null)
    {
        if (extraLevel != null && !ReferenceEquals(extraLevel, tableRunLevel))
        {
            tableRunBases.Clear();
            tableRunLevel = extraLevel;
        }
        var bases = extraLevel != null ? tableRunBases : runBases;
        if (!bases.TryGetValue((paragraphStyleId, characterStyleId), out var resolved))
            bases[(paragraphStyleId, characterStyleId)] = resolved = Styled(paragraphStyleId, characterStyleId, extraLevel);
        // The run's own formatting laid over the styles' as Combine lays it: toggle properties it sets are its own.
        var result = resolved.Clone();
        if (direct != null)
            result.Overlay(direct);
        return result;
    }

    /// <summary>The character formatting of a run without formatting of its own (see Run).</summary>
    RunFormat Styled(string? paragraphStyleId, string? characterStyleId, RunFormat? extraLevel)
    {
        var levels = new List<RunFormat>();
        if (extraLevel != null)
            levels.Add(extraLevel);
        var chain = Chain(ParagraphStyleOf(paragraphStyleId));
        var paragraphLevel = Level(chain, s => s.RunProperties);
        if (TableStyleOverridesNormal && extraLevel?.Size is { } tableSize && Math.Abs(tableSize - 10) > 0.01 && paragraphLevel.Size is { } size && Math.Abs(size - 12) < 0.01
            && chain.LastOrDefault(s => s.RunProperties?.Element(Wml.W + "sz") != null)?.Id == DefaultParagraphStyle)
            paragraphLevel.Size = null;
        levels.Add(paragraphLevel);
        var character = Find(characterStyleId) is { Type: "character" } ? characterStyleId : null;
        // Word ignores a character style's highlighting, a color as none (docx/external/libreoffice/extras-ooxmlexport/
        // tdf138345_charStyleHighlight: no yellow behind the style's text; tdf137683_charHighlightTests: a paragraph
        // style's cyan under a character style's none).
        var characterLevel = Level(Chain(character), s => s.RunProperties);
        characterLevel.Highlight = null;
        levels.Add(characterLevel);
        return RunFormat.Combine(DefaultRun, levels, null);
    }

    /// <summary>One level of the hierarchy: the run properties along a basedOn chain, the nearest style winning.</summary>
    static RunFormat Level(List<StyleDefinition> chain, Func<StyleDefinition, XElement?> properties)
    {
        var result = new RunFormat();
        foreach (var style in chain)
        {
            var level = new RunFormat();
            level.Apply(properties(style));
            result.Overlay(level);
        }
        return result;
    }
}

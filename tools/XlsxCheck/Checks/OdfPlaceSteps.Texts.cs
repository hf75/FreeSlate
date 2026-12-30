namespace XlsxCheck.Checks;

/// <summary>What the texts of <see cref="OdfPlaceSteps"/> are, and those of letters, lines, styles, lists, pages and tables.</summary>
public sealed partial class OdfPlaceSteps
{
    const string LibreOffice = "LibreOffice/26.8.0.0$Windows_X86_64 LibreOffice_project/0";

    /// <summary>What a new text of today's LibreOffice says of itself; a setting that a file with settings lacks is that of the first versions.</summary>
    const string Today = "AddExternalLeading=true AddParaLineSpacingToTableCells=true AddParaSpacingToTableCells=true AddParaTableSpacing=true AddParaTableSpacingAtStart=true ApplyParagraphMarkFormatToNumbering=false "
        + "ClipAsCharacterAnchoredWriterFlyFrames=false CollapseEmptyCellPara=true ConsiderTextWrapOnObjPos=false ContinuousEndnotes=false DoNotCaptureDrawObjsOnPage=false DoNotJustifyLinesWithManualBreak=false "
        + "HeaderSpacingBelowLastPara=false IgnoreFirstLineIndentInNumbering=false IgnoreHiddenCharsForLineCalculation=true IgnoreTabsAndBlanksForLineCalculation=false InvertBorderSpacing=false JustifyLinesWithShrinking=false "
        + "MsWordCompMinLineHeightByFly=false MsWordCompTrailingBlanks=false PrinterIndependentLayout=high-resolution PropLineSpacingShrinksFirstLine=true SmallCapsPercentage66=false TabAtLeftIndentForParagraphsInList=false "
        + "TabOverMargin=false TabOverSpacing=false TabOverflow=true TabsRelativeToIndent=true UseFormerLineSpacing=false UseFormerObjectPositioning=false UseFormerTextWrapping=false UseOldNumbering=false";

    const string Spaces = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" "
        + "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" "
        + "xmlns:config=\"urn:oasis:names:tc:opendocument:xmlns:config:1.0\" xmlns:ooo=\"http://openoffice.org/2004/office\" xmlns:ooow=\"http://openoffice.org/2004/writer\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"";

    static string Settings(string changed)
    {
        var values = Today.Split(' ').Concat(changed.Split(' ', StringSplitOptions.RemoveEmptyEntries)).Select(s => s.Split('=')).ToLookup(s => s[0], s => s[1]);
        return "<office:settings><config:config-item-set config:name=\"ooo:configuration-settings\">"
            + string.Concat(values.Select(v => $"<config:config-item config:name=\"{v.Key}\" config:type=\"{(v.Last() is "true" or "false" ? "boolean" : "string")}\">{v.Last()}</config:config-item>"))
            + "</config:config-item-set></office:settings>";
    }

    /// <summary>
    /// A text as one XML file: pages of 21 by 29.7 cm with margins of 2 cm, letters of 12 points. <paramref name="settings"/> are those that
    /// differ from today's, null for a file without any; <paramref name="masters"/> replaces the pages' own.
    /// </summary>
    static string Text(string body, string automatic = "", string styles = "", string master = "", string? settings = "", string layout = "", string areas = "", string usual = "style:tab-stop-distance=\"1cm\"",
        string? masters = null, string standard = "<style:style style:name=\"Standard\" style:family=\"paragraph\"/>", string configured = "", string generator = LibreOffice) =>
        $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document {Spaces} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:meta><meta:generator>{generator}</meta:generator></office:meta>"
        + (settings == null ? "" : Settings(settings)) + "<office:font-face-decls><style:font-face style:name=\"Liberation Serif\" svg:font-family=\"'Liberation Serif'\"/></office:font-face-decls>"
        + $"<office:styles><style:default-style style:family=\"paragraph\"><style:paragraph-properties {usual}/><style:text-properties style:font-name=\"Liberation Serif\" fo:font-size=\"12pt\" fo:language=\"en\" fo:country=\"US\"/></style:default-style>"
        + $"{standard}{styles}{configured}</office:styles><office:automatic-styles>{automatic}<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\" fo:margin-top=\"2cm\" "
        + $"fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\">{layout}</style:page-layout-properties>{areas}</style:page-layout></office:automatic-styles>"
        + (masters ?? $"<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">{master}</style:master-page></office:master-styles>")
        + $"<office:body><office:text>{body}</office:text></office:body></office:document>";

    static string P(string text, string style = "Standard") => $"<text:p text:style-name=\"{style}\">{text}</text:p>";

    static string S(string text, string style) => $"<text:span text:style-name=\"{style}\">{text}</text:span>";

    /// <summary>A style of paragraphs: what it says of them and of their letters, and what stands within.</summary>
    static string Para(string name, string looks = "", string letters = "", string? parent = "Standard", string within = "", string more = "") =>
        $"<style:style style:name=\"{name}\" style:family=\"paragraph\"{(parent == null ? "" : $" style:parent-style-name=\"{parent}\"")} {more}><style:paragraph-properties {looks}>{within}</style:paragraph-properties><style:text-properties {letters}/></style:style>";

    /// <summary>A style of letters.</summary>
    static string Span(string name, string looks, string more = "") => $"<style:style style:name=\"{name}\" style:family=\"text\" {more}><style:text-properties {looks}/></style:style>";

    /// <summary>A style of frames and shapes.</summary>
    static string Shape(string name, string looks, string? parent = null, string paragraphs = "", string letters = "") =>
        $"<style:style style:name=\"{name}\" style:family=\"graphic\"{(parent == null ? "" : $" style:parent-style-name=\"{parent}\"")}><style:graphic-properties {looks}/><style:paragraph-properties {paragraphs}/><style:text-properties {letters}/></style:style>";

    static string Stop(string at, string kind = "left") => $"<style:tab-stop style:position=\"{at}\" style:type=\"{kind}\"{(kind == "char" ? " style:char=\".\"" : "")}/>";

    static string TabStops(params string[] stops) => $"<style:tab-stops>{string.Concat(stops)}</style:tab-stops>";

    static string Words(string word, int count) => string.Join(' ', Enumerable.Repeat(word, count));

    const string Tab = "<text:tab/>";
    const string Break = "<text:line-break/>";

    /// <summary>Sizes, places and widths of letters.</summary>
    void Letters()
    {
        Stand("letters count in whole twentieths of a point", "end", Text(P(S(Words("mm", 30) + " end", "T")), Span("T", "fo:font-size=\"10.33pt\"")));
        Stand("sizes in percent: one of a named style of letters is a share of the usual size, one of an automatic style of none", "one, two, three, four",
            Text(P("mm mm " + S("mm mm one", "Named") + S(" mm mm two", "T") + S(" mm mm three", "T2"), "P1") + P("four"), Para("P1", letters: "fo:font-size=\"20pt\"") + Span("T", "fo:font-size=\"50%\"") + Span("T2", "", "style:parent-style-name=\"Named\""),
                Span("Named", "fo:font-size=\"150%\"")));
        Stand("raised letters move their line apart as LibreOffice does", "aa, two, bb, three, cc, four, dd, five, ee, six",
            Text(P("aa " + S("two", "T1") + " bb") + P("cc " + S("three", "T2") + " dd") + P("ee " + S("four", "T3") + " ff") + P("gg " + S("five", "T4") + " hh") + P("six"),
                Span("T1", "style:text-position=\"super 58%\"") + Span("T2", "style:text-position=\"33% 80%\"") + Span("T3", "style:text-position=\"-40% 100%\"") + Span("T4", "style:text-position=\"sub\"")));
        foreach (var (what, settings) in new[] { ("as today", ""), ("as Word's", "SmallCapsPercentage66=true") })
            Stand("small capitals " + what, "aa, bb", Text(P("aa " + S("mmmm mmmm mmmm mmmm 12", "T") + " bb"), Span("T", "fo:font-variant=\"small-caps\""), settings: settings));
        Stand("italic letters at the end of a line keep room behind them", "one, two, three, four", Text(P(S("mm one", "T"), "R") + P("mm two", "R") + P(S("mm three", "T"), "C") + P(S(Words("mmmm", 13) + " four", "T"), "J"),
            Para("R", "fo:text-align=\"end\"") + Para("C", "fo:text-align=\"center\"") + Para("J", "fo:text-align=\"justify\" fo:margin-right=\"1.23cm\"") + Span("T", "fo:font-style=\"italic\"")));
        Stand("hidden letters hold their line's height apart, where the file does not say otherwise", "aa, bb, cc",
            Text(P("aa") + P("bb " + S("mm", "T")) + P("cc"), Span("T", "fo:font-size=\"30pt\" text:display=\"none\""), settings: "IgnoreHiddenCharsForLineCalculation=false"));
    }

    /// <summary>How high lines are, and what stands between paragraphs.</summary>
    void Lines()
    {
        var large = Span("T", "fo:font-size=\"24pt\"");
        Stand("a space and a tab stop count for the height of their line", "aa, bb, cc, dd", Text(P("aa") + P("bb" + S(" ", "T")) + P("cc" + S(Tab, "T") + "x") + P("dd"), large));
        Stand("or not, where the file says so", "aa, bb, cc, dd", Text(P("aa") + P("bb" + S(" ", "T")) + P("cc" + S(Tab, "T") + "x") + P("dd"), large, settings: "IgnoreTabsAndBlanksForLineCalculation=true"));
        Stand("lines of a share of their height", "aa, bb, cc, dd, ee, ff", Text(P("aa") + P("bb" + Break + "cc", "P1") + P("dd" + Break + "ee", "P2") + P("ff"), Para("P1", "fo:line-height=\"150%\"") + Para("P2", "fo:line-height=\"70%\"")));
        Stand("lines of a share of their height, as they were", "aa, bb, cc, dd, ee, ff", Text(P("aa") + P("bb" + Break + "cc", "P1") + P("dd" + Break + "ee", "P2") + P("ff"),
            Para("P1", "fo:line-height=\"150%\"") + Para("P2", "fo:line-height=\"70%\""), settings: "UseFormerLineSpacing=true PropLineSpacingShrinksFirstLine=false"));
        var sizes = Span("L", "fo:font-size=\"30pt\"") + Span("M", "fo:font-size=\"20pt\"") + Shape("fr", "fo:padding=\"0cm\" fo:border=\"none\" style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", "Frame");
        static string Box(string height) => TextBox("fr", $"text:anchor-type=\"as-char\" svg:width=\"1cm\" svg:height=\"{height}\"", P(""));
        foreach (var (share, name) in new[] { ("200%", "wide"), ("80%", "narrow") })
        {
            Stand($"what stands between lines of several sizes, {name}", "aa, bb, cc, dd, ee, ff, gg", Text(P("aa") + P("bb" + Break + S("cc", "L") + Break + S("dd", "M") + Break + "ee" + Break + S("ff", "L"), "P1") + P("gg"),
                sizes + Para("P1", $"fo:line-height=\"{share}\"")));
            Stand($"and of lines with objects, {name}", "aa, bb, cc, dd, ee, ff, gg, hh", Text(P("aa") + P("bb" + Break + Box("2cm") + S("cc", "L") + Break + "dd" + Break + Box("0.8cm") + S("ee", "L") + Break + "ff" + Break + S("gg", "M") + Box("2cm")
                + S("x", "L"), "P1") + P("hh"), sizes + Para("P1", $"fo:line-height=\"{share}\""), Shape("Frame", "")));
            Stand($"tabs, signs of notes and fields among letters count as objects, {name}", "aa, bb, cc, dd, ee, ff, gg", Text(P("aa") + P("bb" + Break + "cc" + S(Tab, "L") + "x" + Break + "dd" + S("<text:page-number>1</text:page-number>", "L") + "x"
                + Break + S("<text:page-number>1</text:page-number>", "L") + "x ee" + Break + "ff" + S(Note("footnote", "1", P("<text:s/>note")), "L") + "x", "P1") + P("gg"), sizes + Para("P1", $"fo:line-height=\"{share}\"")));
        }
        const string dot = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
        Stand("a picture in the line of a frame in the line", "aa, bb, cc, dd", Text(P("aa" + TextBox("fr", "text:anchor-type=\"as-char\" svg:width=\"6cm\" svg:height=\"3cm\"",
            P("bb <draw:frame draw:style-name=\"fr\" text:anchor-type=\"as-char\" svg:width=\"2cm\" svg:height=\"1cm\"><draw:image><office:binary-data>" + dot + "</office:binary-data></draw:image></draw:frame> cc"))) + P("dd"), sizes, Shape("Frame", "")));
        Stand("a single span gives its letters to its paragraph's end, one of several does not", "aa, bb, cc, dd", Text(P("aa") + P(S("", "T")) + P("bb") + P("cc" + S("", "T")) + P("dd"), large));
        Stand("margins in percent: a single one of all is none, that of a side a share of the one below", "aa, bb, cc", Text(P("aa") + P("bb", "P1") + P("cc", "P2") + P("dd", "P3"),
            Para("P1", "fo:margin-top=\"100%\" fo:margin-left=\"50%\"", parent: "Far") + Para("P2", "fo:margin=\"50%\"", parent: "Far") + Para("P3", "", parent: "Far"), Para("Far", "fo:margin-top=\"0.6cm\" fo:margin-bottom=\"0.4cm\" fo:margin-left=\"1cm\"")));
        Stand("a border stands about the text with its indents, its padding between them and the text", "aa, bb, cc, dd",
            Text(P("aa bb " + Words("mmmm", 14) + " cc" + Tab + "dd", "P1"), Para("P1", "fo:margin-left=\"1cm\" fo:text-indent=\"-0.7cm\" fo:border=\"0.5pt solid #000000\" fo:padding=\"0.3cm\"")));
        Stand("a line of blanks alone at a paragraph's end counts where a centered line stands", "aa, bb", Text(P("aa     ", "C") + P("bb" + S("", "T") + "   " + Break + "x", "C"), Para("C", "fo:text-align=\"center\"") + large));
        Stand("or does not, where the file says so", "aa, bb", Text(P("aa     ", "C") + P("bb   " + Break + "x", "C"), Para("C", "fo:text-align=\"center\""), settings: "MsWordCompTrailingBlanks=true"));
        Stand("a blank after a line's break stays", "aa, bb", Text(P("aa" + Break + " <text:s text:c=\"2\"/>bb")));
        Stand("lines end between a space and a no-break space", "aa, bb, cc", Text(P("aa\u00A0 \u00A0bb \u00A0cc", "P1") + P("dd"), Para("P1", "fo:margin-right=\"15.6cm\"")));
        Stand("lines of a page's grid of lines", "aa, bb, cc, dd", Text(P("aa") + P("bb" + Break + "cc", "Body") + P("dd"), "",
            Para("Body", "style:register-true=\"true\" fo:margin-top=\"0.1cm\"", "fo:font-size=\"10pt\""), layout: ""));
    }

    /// <summary>Where tabs go.</summary>
    void Stops()
    {
        var indented = Para("P1", "fo:margin-left=\"1.3cm\"") + Para("P2", "fo:margin-left=\"1.3cm\"", within: TabStops(Stop("2cm")));
        Stand("tab stops count from the indent", "aa, bb, cc, dd, ee", Text(P("aa" + Tab + "bb", "P1") + P("cc" + Tab + "dd" + Tab + "ee", "P2"), indented));
        Stand("or from the text's edge, where the file says so", "aa, bb, cc, dd, ee", Text(P("aa" + Tab + "bb", "P1") + P("cc" + Tab + "dd" + Tab + "ee", "P2"), indented, settings: "TabsRelativeToIndent=false"));
        Stand("the usual distance of tab stops in a file of one piece that says none", "aa, bb", Text(P("aa" + Tab + "bb"), usual: ""));
        var past = Para("P1", "fo:margin-right=\"12cm\"", within: TabStops(Stop("8cm"))) + Para("P2", "fo:margin-right=\"12cm\"", within: TabStops(Stop("8cm", "right")));
        foreach (var settings in new[] { "", "TabOverflow=false", "TabOverMargin=true", "TabOverSpacing=true" })
            Stand("stops past the indent on the right, " + (settings.Length > 0 ? settings : "as today"), "aa, bb, cc, dd, ee", Text(P("aa" + Tab + "bb", "P1") + P("cc" + Tab + "dd", "P2") + P("ee"), past, settings: settings));
        const string sections = "<style:style style:name=\"One\" style:family=\"section\"><style:section-properties fo:margin-right=\"5cm\"/></style:style>"
            + "<style:style style:name=\"Two\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"/></style:section-properties></style:style>";
        foreach (var (name, what) in new[] { ("One", "with a margin"), ("Two", "with columns") })
            Stand($"stops past the edge of a section {what} end there", "aa, bb, cc, dd, ee, ff", Text($"<text:section text:style-name=\"{name}\" text:name=\"s\">{P("aa" + Tab + "bb", "P1")}{P("cc" + Tab + "dd", "P2")}</text:section>"
                + P("ee" + Tab + "ff", "P2"), sections + Para("P1", within: TabStops(Stop("15cm"))) + Para("P2", within: TabStops(Stop("15cm", "right"))), settings: "TabOverMargin=true"));
        Stand("numbers at a stop with a character of its own", "aa, 12.5, 7,25, 12x5", Text(P("aa" + Tab + "12.5", "P1") + P("bb" + Tab + "7,25", "P1") + P("cc" + Tab + "12x5", "P1"), Para("P1", within: TabStops(Stop("5cm", "char")))));
    }

    /// <summary>Which words are broken at the end of a line, and how far spaces give way before.</summary>
    void Hyphens()
    {
        const string text = "extraordinary international extraordinary international extraordinary international extraordinary INTERNATIONAL extraordinary international";
        foreach (var (what, letters, looks) in new[]
        {
            ("as usual", "", ""),
            ("words of fourteen letters", "loext:hyphenation-word-char-count=\"14\"", ""),
            ("with six letters before the hyphen and behind it", "fo:hyphenation-remain-char-count=\"6\" fo:hyphenation-push-char-count=\"6\"", ""),
            ("where two centimeters are left", "loext:hyphenation-zone=\"1134\"", ""),
            ("no word in capitals", "loext:hyphenation-no-caps=\"true\"", ""),
            ("not the last word", "loext:hyphenation-no-last-word=\"true\"", ""),
            ("one line after another only", "", "fo:hyphenation-ladder-count=\"1\""),
            ("in justified lines", "", "fo:text-align=\"justify\""),
            ("in justified lines whose spaces may grow", "", "fo:text-align=\"justify\" loext:word-spacing-maximum=\"900%\""),
        })
        {
            Stand("words are broken: " + what, "aa, bb, zz", Text(P("aa " + text + " bb " + text + " zz " + text, "P1") + P("yy"),
                Para("P1", "fo:margin-right=\"11.35cm\" " + looks, "fo:hyphenate=\"true\" " + (letters.Contains("remain") ? "" : "fo:hyphenation-remain-char-count=\"2\" fo:hyphenation-push-char-count=\"2\" ") + letters)));
        }
        const string plain = "aaaa bbbb cccc dddd eeee ffff gggg hhhh iiii jjjj kkkk llll mmmm nnnn oooo pppp";
        Stand("justified lines shrink their spaces where the file says so", "aaaa, ffff, hhhh, llll, pppp", Text(P(plain, "P1"), Para("P1", "fo:margin-right=\"10.14cm\" fo:text-align=\"justify\""), settings: "JustifyLinesWithShrinking=true"));
        Stand("but not where a paragraph says how far its own give way", "aaaa, ffff, hhhh, llll, pppp",
            Text(P(plain, "P1"), Para("P1", "fo:margin-right=\"10.14cm\" fo:text-align=\"justify\" loext:word-spacing-maximum=\"150%\""), settings: "JustifyLinesWithShrinking=true"));
    }

    /// <summary>What styles mean that a file does not have, or does not name.</summary>
    void Named()
    {
        Stand("styles LibreOffice brings itself", "aa, bb, cc, dd", Text(P("aa") + P("bb", "P1") + P("cc", "Text_20_body") + P("dd", "Title"), Para("P1", parent: "Heading_20_2")));
        Stand("an unknown style of an automatic one and of a paragraph is Standard, that of a common one none", "aa, bb, cc, dd",
            Text(P("aa", "P1") + P("bb", "Nobody") + P("cc", "Common") + P("dd"), Para("P1", parent: "Nobody"), Para("Common", parent: "Nobody"), standard: Para("Standard", "fo:margin-left=\"1cm\" fo:margin-top=\"0.3cm\"", parent: null)));
        Stand("headings without a style are those of their level", "aa, bb, cc", Text("<text:h text:outline-level=\"1\">aa</text:h><text:h text:outline-level=\"2\">bb</text:h><text:h text:outline-level=\"3\">cc</text:h>" + P("dd"), "",
            Para("Mine", "fo:margin-left=\"2cm\"", "fo:font-size=\"16pt\"", more: "style:display-name=\"Mine\" style:default-outline-level=\"2\"")));
        Stand("a file of one piece without master pages: its common styles do not stand on each other", "aa, bb, cc", Text(P("aa", "Upper") + P("bb", "P1") + P("cc"), Para("P1", "fo:margin-top=\"0.2cm\"", parent: "Upper"),
            Para("Lower", "fo:margin-left=\"3cm\"", "fo:font-size=\"20pt\"") + Para("Upper", "fo:text-indent=\"1cm\"", parent: "Lower"), masters: ""));
        Stand("a hidden end joins a paragraph with the next", "aa, bb, cc, dd", Text(P("aa") + "<text:p text:style-name=\"Standard\" loext:marker-style-name=\"T\">bb </text:p>" + P("cc") + P("dd"), Span("T", "text:display=\"none\"")));
    }

    /// <summary>What paragraphs without a style look like, by where they stand.</summary>
    void ByPlace()
    {
        const string bare = "<text:p>{0}</text:p>";
        static string Bare(string text) => string.Format(System.Globalization.CultureInfo.InvariantCulture, bare, text);
        Stand("paragraphs without a style in headers, footers, notes and cells", "head, foot, aa, bb, note",
            Text(P("aa<text:note text:id=\"ftn1\" text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body>" + Bare("<text:s/>note") + "</text:note-body></text:note>") + $"<table:table table:name=\"T\"><table:table-column/><table:table-row><table:table-cell>{Bare("bb")}</table:table-cell></table:table-row></table:table>" + P(""),
                "", Para("Header", "fo:margin-left=\"1cm\"", "fo:font-size=\"9pt\"") + Para("Footnote", "fo:margin-left=\"2cm\"", "fo:font-size=\"8pt\""),
                $"<style:header>{Bare("head")}</style:header><style:footer>{Bare("foot")}</style:footer>", areas: "<style:header-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-bottom=\"0.2cm\"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-top=\"0.2cm\"/></style:footer-style>"));
        Stand("and in frames", "aa, bb, cc", Text(P($"<draw:frame draw:style-name=\"fr\" text:anchor-type=\"paragraph\" svg:x=\"5cm\" svg:y=\"1cm\" svg:width=\"4cm\" svg:height=\"2cm\"><draw:text-box>{Bare("bb")}{P("cc")}</draw:text-box></draw:frame>aa"),
            Shape("fr", "fo:padding=\"0cm\" fo:border=\"none\" style:wrap=\"parallel\"", "Frame"), Shape("Frame", "") + Para("Frame_20_contents", "fo:margin-left=\"1cm\"", "fo:font-size=\"16pt\"", more: "style:display-name=\"Frame contents\"")));
    }

    static string Level(int level, string looks, string label, string suffix = ".", bool outline = false) =>
        $"<text:{(outline ? "outline-level-style" : "list-level-style-number")} text:level=\"{level}\" style:num-format=\"1\" style:num-suffix=\"{suffix}\"><style:list-level-properties {looks}>{label}</style:list-level-properties></text:{(outline ? "outline-level-style" : "list-level-style-number")}>";

    static string Aligned(string left, string indent, string followed = "listtab", string stop = "") =>
        $"<style:list-level-label-alignment text:label-followed-by=\"{followed}\" fo:margin-left=\"{left}\" fo:text-indent=\"{indent}\"{(stop.Length > 0 ? $" text:list-tab-stop-position=\"{stop}\"" : "")}/>";

    static string Items(string style, params string[] items) => $"<text:list{(style.Length > 0 ? $" text:style-name=\"{style}\"" : "")}>{string.Concat(items.Select(i => $"<text:list-item>{i}</text:list-item>"))}</text:list>";

    /// <summary>Labels of lists, and how their items are counted.</summary>
    void Lists()
    {
        var newer = "<text:list-style style:name=\"L1\">" + Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1.5cm", "-1cm", stop: "1.5cm")) + "</text:list-style>";
        var ends = "<text:list-style style:name=\"L2\">" + Level(1, "text:list-level-position-and-space-mode=\"label-alignment\" fo:text-align=\"end\"", Aligned("1.5cm", "-0.5cm", stop: "1.5cm")) + "</text:list-style>";
        var older = "<text:list-style style:name=\"L3\">" + Level(1, "text:space-before=\"0.4cm\" text:min-label-width=\"0.7cm\" text:min-label-distance=\"0.3cm\"", "") + "</text:list-style>";
        Stand("labels of lists", "1., aa, bb, cc, dd", Text(Items("L1", P("aa")) + Items("L2", P("bb")) + Items("L3", P("cc"), P("dd")), newer + ends + older));
        const string dot = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNQSDigkHCAAUIBACCOBQE+qfjoAAAAAElFTkSuQmCC";
        foreach (var (at, of) in new[] { ("", ""), ("top", "line"), ("middle", "line"), ("middle", "char"), ("bottom", "char"), ("top", "baseline"), ("middle", "baseline"), ("bottom", "baseline") })
        {
            var says = at.Length > 0 ? $" style:vertical-pos=\"{at}\" style:vertical-rel=\"{of}\"" : "";
            var pictured = $"<text:list-style style:name=\"L4\"><text:list-level-style-image text:level=\"1\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"{says} fo:width=\"0.7cm\" fo:height=\"0.7cm\">"
                + Aligned("1.5cm", "-1cm", stop: "1.5cm") + $"</style:list-level-properties><office:binary-data>{dot}</office:binary-data></text:list-level-style-image></text:list-style>";
            Stand($"lines with a picture as the sign of a list, {(at.Length > 0 ? $"{at} of the {of}" : "nothing said")}", "aa, bb, cc, dd", Text(P("aa") + Items("L4", P("bb"), P("cc")) + P("dd"), pictured));
        }
        Stand("a list without a style has a sign", "aa, bb, cc", Text(Items("", P("aa"), P("bb") + Items("", P("cc"))) + P("dd")));
        Stand("labels as large as a single span's letters", "1., aa, 2., bb", Text(Items("L1", P(S("aa", "T")), P("bb")), newer + Span("T", "fo:font-size=\"24pt\"")));
        var frame = $"<draw:frame draw:style-name=\"fr\" text:anchor-type=\"paragraph\" svg:x=\"8cm\" svg:y=\"0cm\" svg:width=\"4cm\" svg:height=\"2cm\"><draw:text-box>{Items("L1", P("bb"), P("cc"))}</draw:text-box></draw:frame>";
        Stand("a list in a frame has numbers of its own", "1., 2., aa, bb, cc, dd, ee", Text(Items("L1", P("aa")) + P(frame) + "<text:list text:style-name=\"L1\" text:continue-numbering=\"true\"><text:list-item>" + P("dd") + "</text:list-item><text:list-item>" + P("ee") + "</text:list-item></text:list>",
            newer + Shape("fr", "fo:padding=\"0cm\" fo:border=\"none\" style:wrap=\"run-through\"", "Frame"), Shape("Frame", "")));
        var outline = "<text:outline-style style:name=\"Outline\">" + Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("0.8cm", "-0.8cm", stop: "0.8cm"), suffix: ")", outline: true) + "</text:outline-style>";
        Stand("which headings the outline numbers", "1), 2), aa, bb, cc, dd", Text("<text:h text:style-name=\"Head\" text:outline-level=\"1\">aa</text:h><text:h text:style-name=\"P1\" text:outline-level=\"1\">bb</text:h><text:h text:style-name=\"Free\" text:outline-level=\"1\">cc</text:h><text:h text:style-name=\"Head\" text:outline-level=\"1\">dd</text:h>",
            Para("P1", parent: "Head", more: "style:list-style-name=\"\""), Para("Head", more: "style:default-outline-level=\"1\"") + Para("Free", more: "style:list-style-name=\"\"") + outline));
        Stand("headings in lists are items of those", "1., 2), 3., aa, bb, cc", Text(Items("L1", P("aa"), "<text:h text:style-name=\"Plain\" text:outline-level=\"1\">bb</text:h>", P("cc")), newer, Para("Plain") + outline));
    }

    const string Areas = "<style:header-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-bottom=\"0.3cm\"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-top=\"0.3cm\"/></style:footer-style>";

    /// <summary>What stands about the text on its pages, and which pages it has.</summary>
    void Pages()
    {
        var spaced = Para("P1", "fo:margin-top=\"0.4cm\" fo:margin-bottom=\"0.6cm\"") + Para("P2", "fo:line-height=\"200%\"");
        Stand("the last distance of a header and a footer does not count", "head, aa, foot", Text(P("aa"), spaced, "", $"<style:header>{P("head", "P1")}</style:header><style:footer>{P("foot", "P1")}</style:footer>", areas: Areas));
        Stand("but does where the file says so", "head, aa, foot", Text(P("aa"), spaced, "", $"<style:header>{P("head", "P1")}</style:header><style:footer>{P("foot", "P1")}</style:footer>", "HeaderSpacingBelowLastPara=true", areas: Areas));
        Stand("a header ends with the letters of its last line", "head, aa", Text(P("aa"), spaced, "", $"<style:header>{P("head", "P2")}</style:header>", areas: Areas));
        var begins = Para("P3", "fo:margin-top=\"0.5cm\" fo:margin-bottom=\"0.2cm\" fo:break-before=\"page\"") + Para("P4", "fo:margin-top=\"0.4cm\"");
        Stand("an empty paragraph that begins a page stands on it", "aa, 2:bb, 2:cc", Text(P("aa") + P("", "P3") + P("bb") + P("cc", "P4"), begins));
        Stand("also where the page before is full", "a0, 2:bb, 2:cc, 3:dd", Text(string.Concat(Enumerable.Range(0, 52).Select(i => P("a" + i))) + P("", "P3") + P("bb") + P("cc", "P4") + P("dd", "P3"), begins));
        Stand("a page may be larger than the largest of Word", "aa, bb", Text(P("aa") + P("bb", "End"), Para("End", "fo:text-align=\"end\"")).Replace("fo:page-width=\"21cm\"", "fo:page-width=\"80cm\""));
        Stand("a text whose pages have another name begins with LibreOffice's own", "aa, bb", Text(P("aa") + P("bb"),
            "<style:page-layout style:name=\"pm2\"><style:page-layout-properties fo:page-width=\"15cm\" fo:page-height=\"15cm\" fo:margin-top=\"4cm\" fo:margin-left=\"5cm\" fo:margin-right=\"1cm\" fo:margin-bottom=\"1cm\"/></style:page-layout>",
            masters: $"<office:master-styles><style:master-page style:name=\"Other\" style:page-layout-name=\"pm2\"><style:header>{P("head")}</style:header></style:master-page></office:master-styles>"));
    }

    static string Note(string kind, string sign, string text) => $"<text:note text:id=\"n{kind}{sign}\" text:note-class=\"{kind}\"><text:note-citation>{sign}</text:note-citation><text:note-body>{text}</text:note-body></text:note>";

    /// <summary>Where notes stand, and what stands between them and the text.</summary>
    void Notes()
    {
        var small = Para("N", "fo:margin-top=\"0.2cm\" fo:margin-bottom=\"0.5cm\"", "fo:font-size=\"10pt\"") + Para("N2", "fo:line-height=\"150%\"", "fo:font-size=\"10pt\"");
        Stand("the last distance below the last note does not count", "aa, one, two", Text(P("aa" + Note("footnote", "1", P("<text:s/>one", "N")) + Note("footnote", "2", P("<text:s/>two", "N"))), small));
        Stand("nor the room its line leaves", "aa, one, two", Text(P("aa" + Note("footnote", "1", P("<text:s/>one", "N2")) + Note("footnote", "2", P("<text:s/>two", "N2"))), small));
        Stand("the room below a line does not count above its note", "aa, bb, cc, one", Text(P("aa") + P("", "D") + P("bb" + Break + "cc" + Note("footnote", "1", P("<text:s/>one")), "W"),
            Para("D", "fo:margin-top=\"22.4cm\"") + Para("W", "fo:line-height=\"200%\" fo:margin-bottom=\"1cm\" fo:orphans=\"0\" fo:widows=\"0\"")));
        Stand("the line over the notes where a page says nothing of it, and where it has one", "aa, one", Text(P("aa" + Note("footnote", "1", P("<text:s/>one"))),
            layout: "<style:footnote-sep style:width=\"0.018cm\" style:distance-before-sep=\"1cm\" style:distance-after-sep=\"0.6cm\" style:line-style=\"solid\" style:adjustment=\"left\" style:rel-width=\"25%\"/>"));
        var endnotes = "<text:notes-configuration text:note-class=\"endnote\" style:num-format=\"i\" text:master-page-name=\"Endnote\"/>";
        var masters = "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\"/><style:master-page style:name=\"Endnote\" style:page-layout-name=\"pm2\"/></office:master-styles>";
        var pages = "<style:page-layout style:name=\"pm2\"><style:page-layout-properties fo:page-width=\"15cm\" fo:page-height=\"15cm\" fo:margin-top=\"4cm\" fo:margin-left=\"3cm\" fo:margin-right=\"1cm\" fo:margin-bottom=\"1cm\"/></style:page-layout>";
        Stand("endnotes stand on pages of their own", "aa, bb, 2:one, 2:two", Text(P("aa" + Note("endnote", "i", P("<text:s/>one"))) + P("bb" + Note("endnote", "ii", P("<text:s/>two"))), pages, masters: masters, configured: endnotes));
        Stand("or right behind the text, where the file says so", "aa, bb, one, two", Text(P("aa" + Note("endnote", "i", P("<text:s/>one"))) + P("bb" + Note("endnote", "ii", P("<text:s/>two"))), pages, masters: masters, configured: endnotes, settings: "ContinuousEndnotes=true"));
    }

    /// <summary>Tables within others, and what counts for the height of a cell.</summary>
    void Tables()
    {
        static string Table(string name, string columns, string rows) => $"<table:table table:name=\"{name}\" table:style-name=\"{name}\"><table:table-column table:number-columns-repeated=\"{columns}\"/>{rows}</table:table>";
        static string Row(params string[] cells) => "<table:table-row>" + string.Concat(cells.Select(c => $"<table:table-cell table:style-name=\"C\">{c}</table:table-cell>")) + "</table:table-row>";
        const string look = "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.2cm\" fo:border=\"0.5pt solid #000000\"/></style:style>";
        var within = $"<table:table table:is-sub-table=\"true\" table:name=\"U\"><table:table-column table:number-columns-repeated=\"2\"/>{Row(P("bb"), P("cc"))}{Row(P("dd"), P("ee"))}</table:table>";
        Stand("a table within a cell that is part of the outer one", "aa, bb, cc, dd, ee, ff, gg", Text(Table("T", "2", Row(P("aa"), "").Replace("</table:table-cell></table:table-row>", within + "</table:table-cell></table:table-row>") + Row(P("ff"), P("gg"))) + P("hh"), look));
        // The page holds 10 cm; the tables begin 1.8 cm above its end.
        static string Rows(string height, int lines) => P("aa") + $"<table:table table:name=\"T\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"1\"/>"
            + Row([string.Concat(Enumerable.Range(0, lines).Select(i => P("r" + i)))]).Replace("<table:table-row>", $"<table:table-row table:style-name=\"{height}\">") + Row(P("bb")) + "</table:table>" + P("cc");
        var heights = string.Concat(new[] { "1", "2", "4" }.Select(h => $"<style:style style:name=\"R{h}\" style:family=\"table-row\"><style:table-row-properties style:min-row-height=\"{h}cm\"/></style:style>")) + Para("P0", "fo:margin-top=\"7.2cm\"");
        const string low = "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm2\"/></office:master-styles>";
        const string area = "<style:page-layout style:name=\"pm2\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"14cm\" fo:margin=\"2cm\"/></style:page-layout>";
        foreach (var (height, lines) in new[] { ("1", 4), ("2", 4), ("4", 4), ("4", 1) })
            Stand($"a row of at least {height} cm goes over a page's end by its {(lines > 1 ? "lines" : "only line")}", lines > 1 ? "aa, r0, 2:r3, 2:bb, 2:cc" : "aa, 2:r0, 2:bb, 2:cc",
                Text(P("", "P0") + Rows("R" + height, lines), look + heights + area, masters: low));
        Stand("the last distance in a cell counts", "aa, bb, cc", Text(Table("T", "1", Row(P("aa", "P1")) + Row(P("bb", "P2"))) + P("cc"), look + Para("P1", "fo:margin-bottom=\"0.5cm\"") + Para("P2", "fo:line-height=\"180%\"")));
    }
}

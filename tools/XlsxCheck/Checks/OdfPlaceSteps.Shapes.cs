namespace XlsxCheck.Checks;

/// <summary>The frames and shapes of <see cref="OdfPlaceSteps"/>: in texts, on slides and in drawings.</summary>
public sealed partial class OdfPlaceSteps
{
    const string Bare = "fo:padding=\"0cm\" fo:border=\"none\"";

    static string TextBox(string style, string place, string text) => $"<draw:frame draw:style-name=\"{style}\" {place}><draw:text-box>{text}</draw:text-box></draw:frame>";

    static string Custom(string style, string place, string text, string kind = "rectangle") =>
        $"<draw:custom-shape draw:style-name=\"{style}\" {place}>{text}<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"{kind}\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/></draw:custom-shape>";

    /// <summary>Frames with text of the document: where they stand, how high they are, and what stands beside them.</summary>
    void Frames()
    {
        const string sizes = "svg:width=\"3cm\" svg:height=\"1.5cm\"";
        string Lined(string looks, string more = "", string common = "") => Text(P("aa " + TextBox("fr", $"text:anchor-type=\"as-char\" {more} {sizes}", P("ff")) + " bb") + P("cc"), Shape("fr", Bare + " " + looks, "Frame"), Shape("Frame", common));
        Stand("a frame in the line stands on it", "aa, ff, bb, cc", Lined("style:vertical-pos=\"top\" style:vertical-rel=\"baseline\""));
        Stand("or hangs from its place", "aa, ff, bb, cc", Lined("style:vertical-pos=\"from-top\" style:vertical-rel=\"baseline\"", "svg:y=\"-1cm\""));
        Stand("or stands about the letters of the line", "aa, ff, bb, cc", Lined("style:vertical-pos=\"middle\" style:vertical-rel=\"text\""));
        Stand("or below it", "aa, ff, bb, cc", Lined("style:vertical-pos=\"below\" style:vertical-rel=\"text\""));
        Stand("where nothing says how, its place counts", "aa, ff, bb, cc", Lined("", "svg:y=\"-1cm\"", "style:vertical-rel=\"paragraph\""));
        var tall = Para("P1", "fo:margin-bottom=\"0.8cm\"") + Para("P2", "fo:line-height=\"200%\"");
        Stand("a frame as high as its text leaves out the last distance only", "aa, ff, bb, cc", Text(P("aa") + P(TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"3cm\"", P("ff", "P2") + P("bb", "P1")).Replace("<draw:text-box>", "<draw:text-box fo:min-height=\"0.2cm\">") + "cc") + P("dd"),
            Shape("fr", Bare + " style:wrap=\"none\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\"", "Frame") + tall, Shape("Frame", "")));
        foreach (var (what, x) in new[] { ("on the right", "3cm"), ("on the left", "10cm") })
            Stand("text beside a frame takes the wider side " + what, "aa, bb, cc", Text(P(TextBox("fr", $"text:anchor-type=\"paragraph\" svg:x=\"{x}\" svg:y=\"0cm\" svg:width=\"4cm\" svg:height=\"1.2cm\"", P("ff")) + "aa " + Words("mmmm", 11) + " bb " + Words("mmmm", 11) + " cc"),
                Shape("fr", Bare + " style:wrap=\"dynamic\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\"", "Frame"), Shape("Frame", "")));
        Stand("a frame without a style takes the common one of its kind", "aa, ff, bb", Text(P($"<draw:frame text:anchor-type=\"as-char\" {sizes}><draw:text-box>{P("ff")}</draw:text-box></draw:frame> aa") + P("bb"), "", Shape("Frame", "fo:padding=\"0.4cm\" fo:border=\"none\" style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"")));
        Stand("a break right after an object as wide as the line stays on its line", "aa, ff, bb", Text(P("aa") + P($"<draw:frame draw:style-name=\"fr\" text:anchor-type=\"as-char\" svg:width=\"17.5cm\" svg:height=\"1cm\"><draw:text-box>{P("ff")}</draw:text-box></draw:frame>" + Break + "bb"),
            Shape("fr", Bare + " style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", "Frame"), Shape("Frame", "")));
        Stand("a frame reaches beyond the page as far as its file says", "ff, aa", Text(P(TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"-1.5cm\" svg:y=\"-1cm\" svg:width=\"3cm\" svg:height=\"1cm\"", P("ff")) + "aa"),
            Shape("fr", Bare + " style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\"", "Frame"), Shape("Frame", "")));
        Stand("a line at one side of a frame takes no room beside it", "aa, ff", Text(P(TextBox("fr", $"text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" {sizes}", P("ff")) + "aa"),
            Shape("fr", "fo:padding=\"0cm\" fo:margin=\"0cm\" fo:border-left=\"9pt solid #000000\" fo:border-right=\"9pt solid #000000\" fo:border-top=\"none\" fo:border-bottom=\"none\" " + At("parallel"), "Frame"), Shape("Frame", "")));
        // In headers and footers, and in cells.
        string Headed(string looks, string settings = "") => Text(P("aa"), Shape("fr", Bare + " " + looks, "Frame") + Para("P1", "fo:margin-top=\"0.6cm\""), Shape("Frame", ""),
            $"<style:header>{P(TextBox("fr", $"text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" {sizes}", P("ff")) + "head")}</style:header><style:footer>{P(TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"5cm\" svg:y=\"0.2cm\" svg:width=\"3cm\" svg:height=\"0.6cm\"", P("gg")) + "foot", "P1")}</style:footer>",
            settings, areas: Areas);
        Stand("the text of a header does not go round its frames, that of the page does", "head, ff, aa, foot, gg", Headed(At("parallel")));
        Stand("nor does that of the page round frames that flow with the header's", "head, ff, aa, foot, gg", Headed(At("parallel") + " style:flow-with-text=\"true\""));
        Stand("the other way round with the wrapping of old", "head, ff, aa", Headed(At("parallel"), "UseFormerTextWrapping=true"));
        const string cell = "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.3cm\" fo:border=\"none\"/></style:style>";
        foreach (var (kept, flows) in new[] { ("kept in its cell", "true"), ("that leaves its cell", "false") })
            foreach (var (from, x) in new[] { ("page", "0.5cm"), ("page-content", "0.5cm"), ("paragraph", "2cm") })
                Stand($"a frame {kept}, measured from the {from}", "aa, bb, ff, cc, dd, ee", Text(P("aa") + "<table:table table:name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/><table:table-row><table:table-cell table:style-name=\"C\">" + P("bb")
                    + "</table:table-cell><table:table-cell table:style-name=\"C\">" + P(TextBox("fr", $"text:anchor-type=\"paragraph\" svg:x=\"{x}\" svg:y=\"0.2cm\" {sizes}", P("ff")) + "cc") + "</table:table-cell></table:table-row><table:table-row><table:table-cell table:style-name=\"C\">"
                    + P("dd") + "</table:table-cell><table:table-cell table:style-name=\"C\">" + P("x") + "</table:table-cell></table:table-row></table:table>" + P("ee"),
                    cell + Shape("fr", Bare + $" style:flow-with-text=\"{flows}\" " + At("parallel", from), "Frame"), Shape("Frame", "")));
    }

    /// <summary>Where a frame stands that is measured from its paragraph's place, and how the text goes round it.</summary>
    static string At(string wrap, string from = "paragraph") => $"style:wrap=\"{wrap}\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"{from}\"";

    /// <summary>The text of shapes drawn in texts, which is not laid out as the text is.</summary>
    void ShapesOfTexts()
    {
        const string place = "text:anchor-type=\"paragraph\" svg:x=\"1cm\" svg:y=\"0.5cm\" svg:width=\"6cm\" svg:height=\"4cm\"";
        const string look = "draw:stroke=\"none\" draw:fill=\"none\" fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\" style:wrap=\"run-through\"";
        const string flat = "draw:textarea-horizontal-align=\"justify\" fo:wrap-option=\"wrap\"";
        string Drawn(string text, string automatic, string looks = flat, string styles = "", string kind = "rectangle") => Text(P(Custom("s", place, text, kind) + "zz"), Shape("s", look + " " + looks) + automatic, styles);
        var spaced = Para("P1", "fo:margin-top=\"0.5cm\" fo:margin-bottom=\"0.7cm\"", parent: null) + Para("P2", "fo:margin-top=\"0.4cm\"", parent: null);
        Stand("of the distances between two paragraphs of a shape the wider counts", "aa, bb, cc", Drawn(P("aa", "P1") + P("bb", "P2") + P("cc", "P2"), spaced));
        Stand("names of styles count for nothing there", "aa, bb, cc", Drawn(P("aa", "Far") + P("bb", "P3") + P("cc"), Para("P3", letters: "fo:font-size=\"16pt\"", parent: "Far"), styles: Para("Far", "fo:margin-left=\"1cm\"", "fo:font-size=\"24pt\"")));
        Stand("lines of a share of their height there", "aa, bb, cc, dd", Drawn(P("aa" + Break + "bb", "P1") + P("cc" + Break + "dd", "P2"), Para("P1", "fo:line-height=\"150%\"", parent: null) + Para("P2", "fo:line-height=\"70%\"", parent: null)));
        Stand("tab stops there count from the paragraph's own margin", "aa, bb, cc", Drawn(P("aa" + Tab + "bb" + Tab + "cc", "P1"), Para("P1", "fo:margin-left=\"1cm\" fo:text-indent=\"-0.5cm\"", parent: null, within: TabStops(Stop("1.5cm")))));
        Stand("blanks at the end count for a line on the right there, not for one in the middle", "aa, bb", Drawn(P("aa  ", "P1") + P("bb  ", "P2"), Para("P1", "fo:text-align=\"end\"", parent: null) + Para("P2", "fo:text-align=\"center\"", parent: null)));
        foreach (var side in new[] { "left", "center", "right" })
            Stand("a block of text as wide as its widest line, " + side, "aa, bb", Drawn(P("aa mmmm", "P1") + P("bb", "P1"), Para("P1", "fo:text-align=\"start\"", parent: null), $"draw:textarea-horizontal-align=\"{side}\" fo:wrap-option=\"wrap\""));
        var line = "aa " + Words("mmmm", 6) + " bb";
        Stand("a shape that does not say so does not break its lines", "aa, bb", Drawn(P(line), "", ""));
        Stand("one that does breaks them, but a rectangle of the old kind never", "aa, bb, cc, dd", Text(P(Custom("s", place, P(line)) + $"<draw:rect draw:style-name=\"s\" text:anchor-type=\"paragraph\" svg:x=\"1cm\" svg:y=\"6cm\" svg:width=\"6cm\" svg:height=\"2cm\">{P(line.Replace("aa", "cc").Replace("bb", "dd"))}</draw:rect>zz"), Shape("s", look + " " + flat)));
        // Lines that are turned: where they begin, what turns them, and that they run on where the file does not say they break.
        string Turned(string kept, string? parent, params (string Word, string Looks, string Paragraphs)[] shapes) => Text(P(string.Concat(shapes.Select((s, k) => (s.Word == "gg" ? "<draw:rect draw:style-name=\"" + s.Word + "s\"" : "<draw:custom-shape draw:style-name=\"" + s.Word + "s\"")
                + $" text:anchor-type=\"paragraph\" svg:x=\"{k * 3}cm\" svg:y=\"3cm\" svg:width=\"2.5cm\" svg:height=\"3cm\">" + P(s.Word + " mm mm", "P1") + P(s.Word + "x", "P1")
                + (s.Word == "gg" ? "</draw:rect>" : "<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/></draw:custom-shape>"))) + "zz"),
            Para("P1", parent: null) + string.Concat(shapes.Select(s => Shape(s.Word + "s", look + " " + kept + " " + s.Looks, parent, s.Paragraphs))), parent == null ? "" : Shape(parent, ""));
        const string down = "loext:writing-mode=\"tb-rl90\"", up = "loext:writing-mode=\"bt-lr\"", falls = "style:writing-mode=\"tb-rl\"";
        Stand("turned lines of shapes stand as a block along their direction, on the side the shape says", "aa, aax, bb, bbx, cc, ccx, dd, ddx, ee, eex", Turned("fo:wrap-option=\"wrap\"", null, ("aa", down + " draw:textarea-horizontal-align=\"left\"", ""),
            ("bb", down + " draw:textarea-horizontal-align=\"center\"", ""), ("cc", up + " draw:textarea-horizontal-align=\"right\"", ""), ("dd", up + " draw:textarea-horizontal-align=\"left\"", ""),
            ("ee", "draw:textarea-horizontal-align=\"left\"", falls)));
        Stand("a shape itself turns lines with their letters only, its paragraphs those that keep them upright, and nothing turns those of a rectangle", "aa, aax, bb, bbx, cc, ccx, dd, ddx, gg, ggx", Turned("fo:wrap-option=\"wrap\"", null, ("aa", falls, ""),
            ("bb", "style:writing-mode=\"tb-lr\"", ""), ("cc", "", falls), ("dd", "", "style:writing-mode=\"tb-lr\""), ("gg", down, "")));
        Stand("turned lines run on too where the shape does not say they break", "aa, aax, bb, bbx, cc, ccx", Turned("", null, ("aa", down, ""), ("bb", up, ""), ("cc", "", falls)).Replace(" mm mm<", " " + Words("mmmm", 4) + "<"));
        Stand("those of a frame of the text that run up begin as far down as they are long", "aa, aax, bb, bbx", Turned("", "Frame", ("aa", down, ""), ("bb", up, "")).Replace(" mm mm<", " " + Words("mmmm", 4) + "<"));
        Stand("a shape whose style stands on Frame holds a text of the document", "aa, bb", Text(P(Custom("s", place, P("aa", "Far") + P("bb", "Far")) + "zz"), Shape("s", look + " " + flat, "Frame"), Shape("Frame", "") + Para("Far", "fo:margin-left=\"1cm\" fo:margin-top=\"0.3cm\" fo:margin-bottom=\"0.5cm\"", "fo:font-size=\"16pt\"")));
    }

    /// <summary>A presentation or a drawing as one XML file: pages of 28 by 21 cm, letters of 18 points.</summary>
    static string Drawing(string shapes, string automatic = "", string styles = "", string kind = "graphics", string generator = LibreOffice)
    {
        var body = kind == "graphics" ? "drawing" : "presentation";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document {Spaces} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.{kind}\"><office:meta><meta:generator>{generator}</meta:generator></office:meta>"
            + "<office:font-face-decls><style:font-face style:name=\"Liberation Sans\" svg:font-family=\"'Liberation Sans'\"/></office:font-face-decls><office:styles><style:default-style style:family=\"graphic\"><style:graphic-properties fo:wrap-option=\"no-wrap\"/>"
            + "<style:paragraph-properties style:tab-stop-distance=\"1.25cm\"/><style:text-properties style:font-name=\"Liberation Sans\" fo:font-size=\"18pt\" fo:language=\"en\" fo:country=\"US\"/></style:default-style>"
            + $"{Shape("standard", "draw:stroke=\"none\" draw:fill=\"none\"")}{styles}</office:styles><office:automatic-styles>{automatic}<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:margin-top=\"1cm\" fo:margin-bottom=\"1cm\" "
            + "fo:margin-left=\"1cm\" fo:margin-right=\"1cm\" fo:page-width=\"28cm\" fo:page-height=\"21cm\"/></style:page-layout><style:style style:name=\"dp1\" style:family=\"drawing-page\"/></office:automatic-styles><office:master-styles>"
            + $"<style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\" draw:style-name=\"dp1\"/></office:master-styles><office:body><office:{body}><draw:page draw:name=\"page1\" draw:style-name=\"dp1\" draw:master-page-name=\"Default\">{shapes}"
            + $"</draw:page></office:{body}></office:body></office:document>";
    }

    /// <summary>The text of shapes on slides and in drawings.</summary>
    void Slides()
    {
        const string place = "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"5cm\"";
        const string look = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\"";
        string One(string text, string automatic, string looks = "", string kind = "presentation") => Drawing(TextBox("s", place, text), Shape("s", look + " " + looks, "standard") + automatic, kind: kind);
        Stand("slides: tab stops from the paragraph's margin, and none at a hanging indent", "aa, bb, cc, dd", One(P("aa" + Tab + "bb" + Tab + "cc", "P1") + P("dd", "P1"), Para("P1", "fo:margin-left=\"1cm\" fo:text-indent=\"-1cm\"", parent: null, within: TabStops(Stop("1.6cm")))));
        foreach (var (what, looks) in new[] { ("not", ""), ("where the file says so", "style:letter-kerning=\"true\"") })
            Stand("slides: letters are kerned " + what, "end", One(P(S("AVAVAVAV AVAVAVAV end", "T")), Span("T", looks)));
        Stand("slides: raised letters without a size, and as large as said", "aa, one, bb, two, cc", One(P("aa " + S("one", "T1") + " bb " + S("two", "T2") + " cc"), Span("T1", "style:text-position=\"super\"") + Span("T2", "style:text-position=\"-25% 70%\"")));
        var shrunk = One(P("aa" + Break + string.Join(Break, Enumerable.Repeat("mm", 9)) + Break + "bb", "P1") + P("cc", "P1"), Para("P1", "fo:margin-bottom=\"0.3cm\"", parent: null), "draw:fit-to-size=\"shrink-to-fit\"");
        Stand("slides: text shrinks to its shape in LibreOffice's steps", "aa, bb, cc", shrunk);
        Stand("slides: signs of lists are not as large as their text", "aa", One("<text:list text:style-name=\"L\"><text:list-item>" + P("aa") + "</text:list-item></text:list>",
            "<text:list-style style:name=\"L\"><text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"•\"><style:list-level-properties text:space-before=\"0.4cm\" text:min-label-width=\"0.6cm\"/></text:list-level-style-bullet></text:list-style>"));
        string Beside(string shapes, params (string Name, string Looks, string Paragraphs)[] looks) => Drawing(shapes, string.Concat(looks.Select(l => Shape(l.Name, "fo:padding-left=\"0cm\" fo:padding-top=\"0cm\" fo:padding-right=\"0cm\" fo:padding-bottom=\"0cm\" draw:auto-grow-height=\"false\" " + l.Looks, "standard", l.Paragraphs))))
            .Replace("<style:graphic-properties fo:wrap-option=\"no-wrap\"/>", "<style:graphic-properties/>");
        string Place(int k) => $"svg:x=\"{2 + 4 * k}cm\" svg:y=\"2cm\" svg:width=\"3.5cm\" svg:height=\"3.5cm\"";
        Stand("slides: lines of a shape break unless it says they do not, also those that are turned", "aa, bb, cc, dd, ee, ff", Beside(Custom("s", Place(0), P("aa mmm mmm bb")) + Custom("t", Place(1), P("cc mmm mmm dd")) + Custom("w", Place(3), P("ee mmm mmm ff")),
            ("s", "", ""), ("t", "loext:writing-mode=\"tb-rl90\"", ""), ("w", "fo:wrap-option=\"no-wrap\" draw:textarea-horizontal-align=\"left\"", "")));
        Stand("slides: lines that run down by the paragraphs stand at the height the shape says, and a word at a box turns none", "aa, aax, bb, bbx, cc, ccx, dd, ddx", Beside(
            Custom("s", Place(0), P("aa mm") + P("aax")) + Custom("t", Place(1), P("bb mm") + P("bbx")) + Custom("u", Place(2), P("cc mm") + P("ccx")) + TextBox("w", Place(3), P("dd mm") + P("ddx")),
            ("s", "draw:textarea-horizontal-align=\"left\"", "style:writing-mode=\"tb-rl\""), ("t", "draw:textarea-horizontal-align=\"center\" draw:textarea-vertical-align=\"middle\"", "style:writing-mode=\"tb-rl\""),
            ("u", "draw:textarea-horizontal-align=\"right\" draw:textarea-vertical-align=\"bottom\"", "style:writing-mode=\"tb-rl\""), ("w", "loext:writing-mode=\"tb-rl90\"", "")));
        Stand("drawings: a rectangle does not break its lines, a shape only where it says so", "aa, bb, cc, dd, ee, ff", Drawing(
            $"<draw:rect draw:style-name=\"s\" {place}>{P("aa " + Words("mmmm", 6) + " bb")}</draw:rect>" + Custom("s", place.Replace("svg:y=\"2cm\"", "svg:y=\"8cm\""), P("cc " + Words("mmmm", 6) + " dd"))
                + Custom("w", place.Replace("svg:y=\"2cm\"", "svg:y=\"14cm\""), P("ee " + Words("mmmm", 6) + " ff")), Shape("s", look, "standard") + Shape("w", look + " fo:wrap-option=\"wrap\"", "standard")));
    }

    /// <summary>What color letters have that say none, and links.</summary>
    void Colors()
    {
        const string link = "<text:a xlink:type=\"simple\" xlink:href=\"https://example.org/\">{0}</text:a>";
        static string Link(string text) => link.Replace("{0}", text);
        Stand("links of a text without a style of their own", "aa*, bb*, cc*, dd*", Text(P("aa " + Link("bb") + " " + Link(S("cc", "T")) + " " + Link("dd").Replace("<text:a ", "<text:a text:style-name=\"Named\" ")),
            Span("T", "fo:color=\"#800000\""), Span("Named", "fo:color=\"#008000\"")));
        Stand("links as the file has them", "aa*, bb*", Text(P("aa " + Link("bb")), "", Span("Internet_20_link", "fo:color=\"#804000\"", "style:display-name=\"Internet link\"")));
        Stand("links on slides", "aa*, bb*", Drawing(TextBox("s", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"2cm\"", P("aa " + Link("bb"))), Shape("s", "fo:padding=\"0cm\"", "standard"), kind: "presentation"));
        string On(string word, int y, string fill) => TextBox(word + "s", $"svg:x=\"2cm\" svg:y=\"{y}cm\" svg:width=\"6cm\" svg:height=\"1.5cm\"", P(word));
        static string Filled(string word, string looks) => Shape(word + "s", "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" " + looks, "standard", letters: "style:use-window-font-color=\"true\"");
        Stand("letters of no color are white on what is dark, but not on LibreOffice's own blue", "aa*, bb*, cc*, dd*, ee*", Drawing(
            On("aa", 1, "") + On("bb", 3, "") + On("cc", 5, "") + On("dd", 7, "") + On("ee", 9, ""),
            Filled("aa", "draw:fill=\"solid\" draw:fill-color=\"#0000ff\"") + Filled("bb", "draw:fill=\"solid\" draw:fill-color=\"#a0a0a0\"") + Filled("cc", "draw:fill=\"solid\" draw:fill-color=\"#729fcf\"")
                + Filled("dd", "draw:fill=\"solid\" draw:fill-color=\"#909090\"") + Filled("ee", "draw:fill=\"solid\" draw:fill-color=\"#0000ff\" draw:opacity=\"30%\"")));
        static string Counted(string name, string looks, int from) => $"<text:list-style style:name=\"{name}\"><text:list-level-style-number text:level=\"1\" text:start-value=\"{from}\" style:num-format=\"1\" style:num-suffix=\".\">"
            + $"<style:list-level-properties text:min-label-width=\"1.5cm\"/><style:text-properties {looks} fo:font-size=\"100%\"/></text:list-level-style-number></text:list-style>";
        static string Item(string list, string text, string style = "Red") => $"<text:list text:style-name=\"{list}\"><text:list-item>{P(text, style)}</text:list-item></text:list>";
        static string Labelled(string shape, string place, string first, string second, string third) => TextBox(shape, $"svg:x=\"{place}cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"6cm\"", Item(first, "x") + Item(second, S("x", "T")) + Item(third, "x"));
        Stand("labels of no color of their own are black or white by their ground, whatever color the letters are", "1.*, 2.*, 3.*, 4.*, 5.*, 6.*", Drawing(
            Labelled("s1", "2", "L1", "L2", "L3") + Labelled("s2", "12", "L4", "L5", "L6"), Shape("s1", "fo:padding=\"0cm\"", "standard") + Shape("s2", "fo:padding=\"0cm\" draw:fill=\"solid\" draw:fill-color=\"#000080\"", "standard")
                + Para("Red", letters: "fo:color=\"#ff0000\"", parent: null) + Span("T", "fo:color=\"#00a000\"")
                + string.Concat(Enumerable.Range(1, 6).Select(n => Counted("L" + n, (n % 3) switch { 1 => "", 2 => "style:use-window-font-color=\"true\"", _ => "fo:color=\"#0070c0\"" }, n))), kind: "presentation"));
        Stand("a color said later shows letters that were clear below", "aa*", Text(P(S("aa", "T")), Span("T", "fo:color=\"#c00000\""), standard: Para("Standard", letters: "style:use-window-font-color=\"true\" loext:opacity=\"0%\"", parent: null)));
    }

    /// <summary>What Office wrote goes by Office's rules: the places are those of the engine before it knew any of the above.</summary>
    void Offices()
    {
        const string word = "MicrosoftOffice/16.0 MicrosoftWord";
        var indented = Para("P1", "fo:margin-left=\"1.3cm\"", within: TabStops(Stop("2cm")));
        Stand("Word's own files: tab stops, small and raised letters", "aa, bb, cc, dd, ee, ff", Text(P("aa" + Tab + "bb", "P1") + P("cc " + S("mmmm mmmm mmmm", "T") + " dd") + P("ee " + S("two", "T1") + " ff"),
            indented + Span("T", "fo:font-variant=\"small-caps\"") + Span("T1", "style:text-position=\"super 58%\""), settings: null, generator: word));
        Stand("Word's own files: lines and the end of a frame", "aa, bb, cc, dd", Text(P("aa") + P("bb" + Break + "cc", "P2") + P("dd"), Para("P2", "fo:line-height=\"150%\""), settings: null, generator: word));
        Stand("PowerPoint's own files: raised letters and tab stops", "aa, one, bb, cc, dd", Drawing(TextBox("s", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"5cm\"", P("aa " + S("one", "T1") + " bb") + P("cc" + Tab + "dd", "P1")),
            Shape("s", "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\"", "standard") + Span("T1", "style:text-position=\"super\"") + Para("P1", "fo:margin-left=\"1cm\" fo:text-indent=\"-1cm\"", parent: null), kind: "presentation", generator: "MicrosoftOffice/16.0 MicrosoftPowerPoint"));
    }
}

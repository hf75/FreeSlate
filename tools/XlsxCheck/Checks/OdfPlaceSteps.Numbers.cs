namespace XlsxCheck.Checks;

/// <summary>The numbers of headings and notes in <see cref="OdfPlaceSteps"/>, and what stands beside frames, in them and in columns.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>A heading of a level in the style of one, or in another.</summary>
    static string H(string text, int level, string? style = null) => $"<text:h text:style-name=\"{style ?? "Heading_20_" + level}\" text:outline-level=\"{level}\">{text}</text:h>";

    /// <summary>A style that is one of headings by the level it says.</summary>
    static string Head(string name, int level, string more = "", string looks = "") => Para(name, looks, more: $"style:default-outline-level=\"{level}\" {more}");

    /// <summary>The numbers of the headings: levels that show all numbers above them, each ending with <paramref name="suffix"/>.</summary>
    static string Outline(string suffix = ".", string name = "Outline") => $"<text:outline-style style:name=\"{name}\">{Levels(suffix, true)}</text:outline-style>";

    static string Levels(string suffix, bool outline) => string.Concat(Enumerable.Range(1, 3).Select(n =>
        Level(n, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned($"{n}cm", "-1cm"), suffix, outline).Replace("style:num-format=\"1\"", $"style:num-format=\"1\" text:display-levels=\"{n}\"")));

    static string Heads => string.Concat(Enumerable.Range(1, 3).Select(n => Head("Heading_20_" + n, n)));

    /// <summary>Lists that name the numbering of the headings, headings outside of lists and which style is the one of a level.</summary>
    void HeadingNumbers()
    {
        const string bullets = "<text:list-style style:name=\"Bul\"><text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"-\"><style:list-level-properties text:space-before=\"0.5cm\" text:min-label-width=\"0.5cm\"/></text:list-level-style-bullet></text:list-style>";
        static string Body(string list = "Outline", string goesOn = "") => Items(list, H("aa", 1)) + Items("Bul", P("xx")) + H("bb", 1) + H("cc", 2) + Items(list, H("dd", 1, "Later")).Replace("<text:list ", $"<text:list {goesOn} ")
            + H("ee", 2) + H("ff", 1);
        var later = "<style:style style:name=\"Later\" style:family=\"paragraph\" style:parent-style-name=\"Heading_20_1\"><style:paragraph-properties fo:break-before=\"page\"/></style:style>";
        const string goes = "text:continue-numbering=\"true\"";
        var common = ListStyle("Outline", Levels(")", false));
        Stand("a list that names the headings' numbering", "1., aa, 2., bb, 2.1., cc, 2:1., 2:dd, 2:2.2., 2:ee, 2:3., 2:ff", Text(Body(), later, Heads + bullets + Outline()));
        Stand("a list that names the headings' numbering by any name", "aa, 1., bb, 1.1., cc, 2:dd, 2:1.2., 2:ee, 2:2., 2:ff", Text(Body("Foo"), later, Heads + bullets + Outline(name: "Foo")));
        Stand("a list style that is the headings' numbering", "1), aa, 2), bb, 2.1), cc, 2:1), 2:dd, 2:2.2), 2:ee, 2:3), 2:ff", Text(Body(), later, Heads + bullets + common));
        Stand("a list style behind the headings' numbering", "1), aa, 2), bb, 2.1), cc, 2:1), 2:dd", Text(Body(), later, Heads + bullets + Outline() + common));
        Stand("the headings' numbering behind a list style", "1., aa, 2., bb, 2.1., cc, 2:1., 2:dd", Text(Body(), later, Heads + bullets + common + Outline()));
        Stand("a list style of the headings' name among the automatic ones", "aa, bb, cc, 2:dd", Text(Body(), later + common, Heads + bullets));
        Stand("a list of the headings' numbering that goes on behind another", "1., aa, 2., bb, 2:1., 2:dd, 2:2.2., 2:ee, 2:3., 2:ff", Text(Body(goesOn: goes), later, Heads + bullets + Outline()));
        foreach (var program in new[] { "NeoOffice/2.2$Unix OpenOffice.org_project/", "NeoOffice/3.1$Unix OpenOffice.org_project/" })
        {
            Stand("headings behind a list of theirs, by " + program.Split('$')[0], program.StartsWith("NeoOffice/2", StringComparison.Ordinal) ? "1., aa, 2., bb, 2:1., 2:dd, 2:1.1., 2:ee, 2:2., 2:ff" : "1., aa, 2., bb, 2:1., 2:dd, 2:2.2., 2:ee, 2:3., 2:ff",
                Text(Body(), later, Heads + bullets + Outline(), generator: program));
            Stand("headings behind a list that goes on, by " + program.Split('$')[0], program.StartsWith("NeoOffice/2", StringComparison.Ordinal) ? "1., aa, 2., bb, 2:3., 2:dd, 2:3.1., 2:ee, 2:4., 2:ff" : "1., aa, 2., bb, 2:1., 2:dd, 2:2.2., 2:ee, 2:3., 2:ff", Text(Body(goesOn: goes), later, Heads + bullets + Outline(), generator: program));
        }

        // Each on a page of its own, behind a heading of the first and one of the second level.
        const string page = "fo:break-before=\"page\"";
        var paged = string.Concat(new[] { ("A2", "Heading_20_2"), ("AN", "Child"), ("AL", "Lev") }.Select(s => $"<style:style style:name=\"{s.Item1}\" style:family=\"paragraph\" style:parent-style-name=\"{s.Item2}\"><style:paragraph-properties {page}/></style:style>"));
        var heads = Head("Heading_20_1", 1) + Head("Heading_20_2", 2);
        var child = "<style:style style:name=\"Child\" style:family=\"paragraph\" style:parent-style-name=\"Heading_20_2\"/>";
        Stand("the level a paragraph has by its style", "1., hh, 1.1., ii, 2:1.2., 2:aa, 3:1.3., 3:bb, 4:cc, 5:dd, 6:ee, 6:ff", Text(H("hh", 1) + H("ii", 2) + P("aa", "A2") + H("bb", 1, "A2") + P("cc", "AN") + H("dd", 2, "AN") + H("ee", 1, "AN") + P("ff", "Child"), paged, heads + child + Outline()));
        foreach (var (what, styles, words) in new[]
        {
            ("another style of the level before it", Head("Heading_20_1", 1) + Head("Lev", 2) + Head("Heading_20_2", 2), "1., hh, 1.1., ii, 2:1.2., 2:aa, 3:1.3., 3:bb"),
            ("another style of the level behind it", heads + Head("Lev", 2), "1., hh, 1.1., ii, 2:aa, 3:2., 3:bb"),
            ("another style of the level that names no list", Head("Heading_20_1", 1) + Head("Lev", 2, "style:list-style-name=\"\"") + Head("Heading_20_2", 2), "1., hh, 1.1., ii, 2:aa, 3:bb"),
            ("the level's style names the headings' numbering", Head("Heading_20_1", 1) + Head("Lev", 2, "style:list-style-name=\"Outline\"") + Head("Heading_20_2", 2), "1., hh, 1.1., ii, 2:1.2., 2:aa, 3:bb"),
        })
            Stand("whose the second level is: " + what, words, Text(H("hh", 1) + H("ii", 2) + P("aa", "AL") + H("bb", 1, "AL"), paged, styles + child + Outline()));

        // Levels without numbers count too, and their indents hold.
        static string Bare(int level, string left, string indent) => Level(level, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned(left, indent), "", true).Replace("style:num-format=\"1\"", "style:num-format=\"\"");
        static string Numbered(int level) => Level(level, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned($"{level}cm", "-1cm"), ".", true);
        var three = "<style:style style:name=\"Later\" style:family=\"paragraph\" style:parent-style-name=\"Heading_20_2\"><style:paragraph-properties fo:break-before=\"page\"/></style:style>";
        Stand("a level without numbers above one with them", "aa, 1., bb, 2., cc, dd, 2:1., 2:ee", Text(H("aa", 1) + H("bb", 2) + H("cc", 2) + H("dd", 1) + H("ee", 2, "Later"), three, Heads + $"<text:outline-style style:name=\"Outline\">{Bare(1, "0cm", "0cm")}{Numbered(2)}</text:outline-style>"));
        foreach (var (left, indent) in new[] { ("0.762cm", "-0.762cm"), ("2cm", "0.5cm") })
            Stand($"a heading without a number over two lines, {left} and {indent}", "aa, bb, cc, dd", Text(H("aa " + Words("mmmm", 12) + " bb", 1) + P("cc"), "", Heads + $"<text:outline-style style:name=\"Outline\">{Bare(1, left, indent)}</text:outline-style>").Replace("cc</text:p>", "cc</text:p>" + H("dd", 2)));
    }

    /// <summary>The sign of a note and the text behind it.</summary>
    void NoteSigns()
    {
        static string Noted(string sign, string looks, string text = "xx yy", string kind = "footnote", string settings = "", string more = "") =>
            Text(P("before") + P("word" + Note(kind, sign, P(text, "N") + P("second", "N")) + " more"), styles: Para("N", looks, "fo:font-size=\"10pt\"") + $"<text:notes-configuration text:note-class=\"{kind}\" text:default-style-name=\"N\" style:num-format=\"1\" text:start-value=\"0\" {more}/>", settings: settings)
                .Replace("<text:note-citation>", $"<text:note-citation text:label=\"{sign}\">");
        const string hanging = "fo:margin-left=\"0.6cm\" fo:text-indent=\"-0.6cm\"";
        foreach (var sign in new[] { "1", "WWWWW" })
        {
            Stand($"a note's sign {sign} in the room of the hanging indent", "yy, second", Noted(sign, hanging));
            Stand($"a note's sign {sign} without a hanging indent", "yy, second", Noted(sign, "fo:margin-left=\"0.6cm\""));
            Stand($"a note's sign {sign} with no gap behind it", "yy, second", Noted(sign, hanging, settings: "NoGapAfterNoteNumber=true"));
            Stand($"an endnote's sign {sign}", "2:yy, 2:second", Noted(sign, hanging, kind: "endnote"));
        }
        Stand("a note's sign with letters around it", "yy, second", Noted("1", hanging, more: "style:num-prefix=\"(\" style:num-suffix=\") \""));
        Stand("a note that begins with a tab", "yy, second", Noted("1", hanging, Tab + "xx yy"));
        foreach (var align in new[] { "center", "end" })
            Stand("a note's sign in a line aligned " + align, "yy, second", Noted("1", hanging + $" fo:text-align=\"{align}\""));
    }

    static string Beside(string name, string place, string wrap, string width, string from = "top", string more = "") =>
        Shape(name, $"fo:margin=\"0cm\" {Bare} style:wrap=\"{wrap}\" style:vertical-pos=\"{from}\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"{place}\" style:horizontal-rel=\"paragraph\" {more}", "Frame");

    /// <summary>Indents that newer files of LibreOffice say in letters: of the size of the paragraph's own, or of its East Asian ones.</summary>
    void IndentsInLetters()
    {
        var long1 = " " + Words("mmmm", 40);
        Stand("indents in letters", "aa, bb, cc, dd, ee, ff, gg, hh, end", Text(P("aa", "First") + P("bb", "Larger") + P("cc" + long1, "Sides") + P("dd", "Asian") + P("ee", "Unsaid") + P("ff", "Both") + P("gg", "Hanging") + P("hh", "Length") + P("end"),
            Para("First", "loext:text-indent=\"2em\"") + Para("Larger", "", "fo:font-size=\"20pt\"", "Two") + Para("Sides", "loext:margin-left=\"2em\" loext:margin-right=\"6em\"") + Para("Asian", "loext:text-indent=\"2ic\"", "style:font-size-asian=\"30pt\"")
            + Para("Unsaid", "loext:text-indent=\"2ic\"") + Para("Both", "loext:text-indent=\"2em\" fo:text-indent=\"1cm\"") + Para("Hanging", "fo:margin-left=\"3cm\" loext:text-indent=\"-2em\"") + Para("Length", "loext:text-indent=\"0.5in\"", parent: "Two"),
            Para("Two", "loext:text-indent=\"2em\"")));
        Stand("the indents of list items in letters", "1., aa, 2., bb", Text(Items("Num", P("aa", "First"), P("bb", "Side")),
            Para("First", "loext:text-indent=\"3em\"") + Para("Side", "loext:margin-left=\"5em\"") + ListStyle("Num", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("2cm", "-1cm", "listtab", "2cm")))));
    }

    /// <summary>Indents of paragraphs and list items beside a frame at their left, and lines that find no room beside two.</summary>
    void IndentsBesideFrames()
    {
        const string frames = "<style:style style:name=\"Frame\" style:family=\"graphic\"/>";
        string Around(string width, string indents, string wrap = "parallel", string place = "left", string text = "aa ", string more = "") =>
            Text(P(TextBox("F", $"text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:width=\"{width}\" svg:height=\"1.7cm\"", P("frame")) + "anchor") + P(text + Words("mmmm", 26) + " bb " + Words("mmmm", 12) + " cc", "A") + P("after"),
                Beside("F", place, wrap, width) + Para("A", indents) + more, frames);
        foreach (var width in new[] { "3cm", "1.5cm", "1cm" })
        {
            Stand($"a margin beside a frame of {width}", "aa, bb, cc, after", Around(width, "fo:margin-left=\"1.5cm\""));
            Stand($"a hanging indent beside a frame of {width}", "aa, bb, cc, after", Around(width, "fo:margin-left=\"1.5cm\" fo:text-indent=\"-1cm\""));
            Stand($"a first line beside a frame of {width}", "aa, bb, cc, after", Around(width, "fo:text-indent=\"1cm\""));
        }
        Stand("a margin in a box beside a frame", "aa, bb, cc, after", Around("3cm", "fo:margin-left=\"1.5cm\" fo:border=\"1pt solid #ff0000\" fo:padding=\"0.2cm\""));
        Stand("a margin beside a frame with text at its right alone", "aa, bb, cc, after", Around("3cm", "fo:margin-left=\"1.5cm\"", "right"));
        Stand("a negative margin beside a frame", "aa, bb, cc, after", Around("3cm", "fo:margin-left=\"-1cm\""));
        Stand("a right margin beside a frame at the right", "aa, bb, cc, after", Around("3cm", "fo:margin-right=\"1.5cm\"", place: "right"));
        Stand("a margin from right to left beside a frame", "after", Around("3cm", "fo:margin-left=\"1.5cm\" style:writing-mode=\"rl-tb\""));
        foreach (var mode in new[] { "newer", "older" })
        {
            var list = ListStyle("L", mode == "newer" ? Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1.5cm", "-1cm")) : Level(1, "text:space-before=\"0.5cm\" text:min-label-width=\"1cm\"", ""));
            var text = Around("3cm", "", more: list);
            var from = text.IndexOf("<text:p text:style-name=\"A\">", StringComparison.Ordinal);
            var to = text.IndexOf("</text:p>", from, StringComparison.Ordinal) + "</text:p>".Length;
            Stand($"a list item beside a frame, the {mode} way", "1., aa, bb, cc, after", text[..from] + Items("L", text[from..to]) + text[to..]);
        }

        string Two(string wrapped, string other, double high, double next, double lower = 0, double wide = 8, double at = 5.5, double across = 6) =>
            Text(P("before") + P(TextBox("F1", $"text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"{Cm(wide)}\" svg:height=\"{Cm(high)}\"", P("one"))
                + TextBox("F2", $"text:anchor-type=\"paragraph\" svg:x=\"{Cm(at)}\" svg:y=\"{Cm(lower)}\" svg:width=\"{Cm(across)}\" svg:height=\"{Cm(next)}\"", P("two")) + "aa " + Words("mmmm", 40) + " bb") + P("after"),
                Beside("F1", "from-left", wrapped, "", "from-top") + Beside("F2", "from-left", other, "", "from-top"), frames);
        static string Cm(double value) => value.ToString(System.Globalization.CultureInfo.InvariantCulture) + "cm";
        foreach (var (high, next) in new[] { (2.0, 4.0), (4.0, 2.0), (3.0, 3.0) })
        {
            Stand($"a line without room beside frames of {high:0} and {next:0} cm", "aa, bb, after", Two("right", "left", high, next));
            Stand($"a line without room between frames that touch, {high:0} and {next:0} cm", "aa, bb, after", Two("parallel", "parallel", high, next, wide: 10, at: 10, across: 7));
        }
        Stand("a line without room beside a frame that begins lower", "aa, bb, after", Two("right", "left", 3, 3, 1.2));
    }

    /// <summary>Frames that show nothing: what they leave free, and pictures that are not there.</summary>
    void EmptyFrames()
    {
        static string Held(string held, string anchor) => Text(P("before") + P($"<draw:frame draw:style-name=\"F\" text:anchor-type=\"{anchor}\" svg:width=\"4cm\" svg:height=\"2cm\">{held}</draw:frame>anchor") + P("after"),
            Shape("F", "style:wrap=\"none\" style:vertical-pos=\"top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"center\" style:horizontal-rel=\"paragraph\"", "Graphics"), "<style:style style:name=\"Graphics\" style:family=\"graphic\"/>");
        foreach (var anchor in new[] { "paragraph", "as-char" })
        {
            Stand($"a picture without an address, {anchor}", "anchor, after", Held("<draw:image/>", anchor));
            Stand($"a frame that holds nothing, {anchor}", "anchor, after", Held("", anchor));
            Stand($"a picture that is not there, {anchor}", "before, anchor, after", Held("<draw:image xlink:href=\"Pictures/none.png\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>", anchor));
        }

        // The line round a picture that is there takes room beside it.
        const string dot = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
        foreach (var (wide, padding) in new[] { ("0.5pt", "0cm"), ("6pt", "0cm"), ("3pt", "0.2cm") })
        {
            foreach (var (side, wrap) in new[] { ("left", "right"), ("center", "none") })
            {
                Stand($"a picture with a line of {wide} and {padding} within it, {side}", "before, anchor, second, after", Text(P("before")
                    + P($"<draw:frame draw:style-name=\"F\" text:anchor-type=\"paragraph\" svg:width=\"3cm\" svg:height=\"1.8cm\"><draw:image><office:binary-data>{dot}</office:binary-data></draw:image></draw:frame>anchor{Break}second") + P("after"),
                    Shape("F", $"style:wrap=\"{wrap}\" fo:border=\"{wide} solid #ff0000\" fo:padding=\"{padding}\" style:vertical-pos=\"top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"{side}\" style:horizontal-rel=\"paragraph\"", "Graphics"),
                    "<style:style style:name=\"Graphics\" style:family=\"graphic\"/>"));
            }
        }
    }

    /// <summary>Tables from margin to margin in columns, of pages and of sections.</summary>
    void TablesInColumns()
    {
        const string table = "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-column/><table:table-row><table:table-cell><text:p>aa</text:p></table:table-cell><table:table-cell><text:p>bb</text:p></table:table-cell></table:table-row></table:table>";
        const string looks = "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"8cm\" table:align=\"margins\"/></style:style>";
        foreach (var (what, columns) in new[]
        {
            ("two columns with a gap", "<style:columns fo:column-count=\"2\" fo:column-gap=\"0.5cm\"/>"),
            ("two columns with a gap that say their room", "<style:columns fo:column-count=\"2\" fo:column-gap=\"0.5cm\"><style:column style:rel-width=\"1*\" fo:start-indent=\"0cm\" fo:end-indent=\"0.25cm\"/><style:column style:rel-width=\"1*\" fo:start-indent=\"0.25cm\" fo:end-indent=\"0cm\"/></style:columns>"),
            ("a narrow column first", "<style:columns fo:column-count=\"2\"><style:column style:rel-width=\"1*\" fo:start-indent=\"0cm\" fo:end-indent=\"0.25cm\"/><style:column style:rel-width=\"2*\" fo:start-indent=\"0.25cm\" fo:end-indent=\"0cm\"/></style:columns>"),
            ("three columns", "<style:columns fo:column-count=\"3\" fo:column-gap=\"1cm\"/>"),
        })
        {
            Stand($"a table on a page of {what}", "before, aa, bb, after", Text(P("before") + table + P("after"), looks, layout: columns));
            Stand($"a table in a section of {what}", "before, aa, bb, inside", Text(P("before") + $"<text:section text:style-name=\"S\" text:name=\"s\">{table}{P("inside")}</text:section>",
                looks + $"<style:style style:name=\"S\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"true\">{columns}</style:section-properties></style:style>"));
        }
    }
}

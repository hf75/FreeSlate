using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>Pages, sections, tables and styles in <see cref="OdfWrittenSteps"/>.</summary>
public sealed partial class OdfWrittenSteps
{
    /// <summary>A paragraph that ends a section.</summary>
    static string Ends(string text, string section, string looks = "") => $"<w:p><w:pPr>{looks}{section}</w:pPr>{(text.Length > 0 ? R(text) : "")}</w:p>";

    static string Head(string type, string part) => $"<w:headerReference w:type=\"{type}\" r:id=\"{part}\"/>";

    const string GoesOn = "<w:type w:val=\"continuous\"/>";

    /// <summary>Sections that go on on the page and bring headers, margins or numbers of their own for the pages behind it.</summary>
    void SectionsOnAPage()
    {
        (string, string)[] heads = [("header1", P("h1")), ("header2", P("h2")), ("header3", P("h3"))];
        foreach (var (what, body) in new[]
        {
            ("a section with a header of its own", Lines("a", 5) + Ends("ab", Section(Head("default", "header1"))) + Lines("b", 60) + Section(Head("default", "header2") + GoesOn)),
            ("a section with another margin", Lines("a", 5) + Ends("ab", Section(Head("default", "header1"))) + Lines("b", 60) + Section(Head("default", "header1") + GoesOn, margins: "w:top=\"2835\" w:bottom=\"1701\"")),
            ("a section with a first page of its own", Lines("a", 5) + Ends("ab", Section(Head("default", "header1"))) + Lines("b", 60) + Section(Head("default", "header2") + Head("first", "header3") + GoesOn, "<w:titlePg/>")),
            ("a section with a header behind several pages", Lines("a", 70) + Ends("ab", Section(Head("default", "header1") + Head("first", "header3"), "<w:titlePg/>")) + Lines("b", 60) + Section(Head("default", "header2") + GoesOn)),
        })
        {
            var made = Text(what, Word(body, parts: heads));
            Says(what, made.Said("style:master-page", "style:name", "style:next-style-name", "w:next"), made.Said("text:section", "w:page", "w:pageNumber"));
        }
        var counted = Text("a section that counts anew", Word(Lines("a", 5) + Ends("ab", Section(Head("default", "header1"))) + Lines("b", 60) + Section(Head("default", "header1") + GoesOn, "<w:pgNumType w:start=\"7\"/>"),
            parts: ("header1", Around(R("n ") + Field("PAGE", "1")))));
        Says("a section that counts anew", counted.Said("text:section", "w:page", "w:pageNumber"));

        // Empty paragraphs that only end a section: LibreOffice would give them a page of their own where the page before is full.
        foreach (var (what, behind) in new[] { ("an empty end of a section before a paragraph", P("bb")), ("an empty end of a section before a table", Table(Row(Cell("bb"), Cell("cc"))) + P("dd")) })
        {
            var made = Text(what, Word(P("aa", "<w:spacing w:after=\"200\"/>") + Ends("", Section(), "<w:pStyle w:val=\"End\"/>") + behind + Section(), Style("End", "<w:spacing w:after=\"60\"/>")));
            Says(what, made.Said("text:p", "w:ended!", "="), made.Said("table:table", "w:ended"), made.Said("text:p", "="));
        }
        // The second half of a paragraph that was parted there has no such end before it.
        Text("an empty end of a section before a paragraph that is parted", Word(P("aa") + Ends("", Section()) + P("bbcc") + P("dd") + Section()), document => document.Split(Number(document, "bbcc"), 2));
        foreach (var (what, end) in new[] { ("an empty end of a section that has a box", "<w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>"), ("an empty end of a section with a ground", "<w:shd w:val=\"clear\" w:fill=\"FF0000\"/>") })
            Says(what, Text(what, Word(P("aa") + Ends("", Section(), end) + P("bb") + Section())).Said("text:p", "w:ended", "="));

        // Before Word 2013 a page break in the paragraph that ends a section does not show where the next one goes on on the page.
        foreach (var mode in new[] { 14, 15 })
        {
            var what = $"a page break that ends a section, mode {mode}";
            var made = Text(what, Word(P("aa") + $"<w:p><w:pPr>{Section()}</w:pPr>{R("bb")}{PageBreak}</w:p>" + P("cc") + Section(GoesOn), mode: mode));
            Says(what, made.Said("style:paragraph-properties", "fo:break-before", "fo:break-after"));
        }

        // Lines on a grid.
        // The text grid of another program, as a document read from OpenDocument has it.
        var open = Text("lines on the grid of another program", Word(Lines("a", 13) + Table(High(0, "atLeast", Cell(P("bb") + P("cc")))) + Section(behind: "<w:docGrid xmlns:fs=\"urn:freeslate:layout\" w:type=\"lines\" w:linePitch=\"600\" fs:ruby=\"240\" fs:rows=\"10\" fs:below=\"1\"/>"),
            settings: "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/><w:compatSetting w:name=\"openDocument\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"1\"/></w:compat>"));
        Says("the grid of another program", open.Said("style:page-layout-properties", "style:layout-grid-mode", "style:layout-grid-base-height", "style:layout-grid-ruby-height", "style:layout-grid-lines", "style:layout-grid-ruby-below"),
            open.Setting("MsWordCompGridMetrics"), open.Setting("AdjustTableLineHeightsToGridHeight"));
        var grid = Text("lines on a grid", Word(Lines("a", 6) + Section(behind: "<w:docGrid w:type=\"lines\" w:linePitch=\"400\"/>")));
        Says("lines on a grid", grid.Said("style:page-layout-properties", "style:layout-grid-mode", "style:layout-grid-base-height", "style:layout-grid-ruby-height"));
    }

    /// <summary>The number of the paragraph that holds these words.</summary>
    static int Number(WordDocument document, string words)
    {
        var paragraph = document.Beginning!.Value;
        while (document.Text(paragraph) != words)
            paragraph = document.Next(paragraph)!.Value;
        return paragraph;
    }

    /// <summary>What a paragraph that begins a page keeps above itself: LibreOffice counts what Word leaves out, and leaves out what Word 2013 counts.</summary>
    void PageBeginnings()
    {
        const string apart = "<w:spacing w:before=\"400\" w:after=\"100\"/>";
        foreach (var mode in new[] { 14, 15 })
        {
            foreach (var (what, body) in new[]
            {
                ("a break of its own", P("aa", apart) + Around(PageBreak + R("bb"), apart)), ("a break that ends the one before", Around(R("aa") + PageBreak, apart) + P("bb", apart)),
                ("a break before it", P("aa", apart) + P("bb", apart + "<w:pageBreakBefore/>")), ("a section before it", Ends("aa", Section(), apart) + P("bb", apart)),
                ("an empty end of a section before it", P("aa", apart) + Ends("", Section(), "<w:spacing w:after=\"40\"/>") + P("bb", apart)),
            })
            {
                var name = $"a paragraph that begins a page by {what}, mode {mode}";
                var made = Text(name, Word(body, mode: mode));
                Says(name, made.Looks("bb", "text:p", "", "style:master-page-name"), made.Looks("bb", "text:p", "style:paragraph-properties", "fo:break-before", "fo:margin-top", "w:before", "w:br"));
            }
        }
        // Where the page styles are not all alike, naming one again would begin its first page again.
        var first = Text("a break of its own behind a first page", Word(P("aa", apart) + Around(PageBreak + R("bb"), apart) + Section(Head("first", "header1"), "<w:titlePg/>"), parts: ("header1", P("h1"))));
        Says("a break of its own behind a first page", first.Looks("bb", "text:p", "", "style:master-page-name"), first.Looks("bb", "text:p", "style:paragraph-properties", "fo:break-before", "fo:margin-top"));
    }

    static string Borders(string name, string outer, string inner) => $"<w:{name}>{string.Concat(new[] { "top", "left", "bottom", "right" }.Select(s => $"<w:{s} {outer}/>"))}<w:insideH {inner}/><w:insideV {inner}/></w:{name}>";

    const string Thick = "w:val=\"single\" w:sz=\"24\" w:space=\"0\" w:color=\"auto\"", Thin = "w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"", Double = "w:val=\"double\" w:sz=\"12\" w:space=\"0\" w:color=\"auto\"";

    /// <summary>The lines a table has as a whole, which show where a page begins with one of its rows.</summary>
    void LinesOfTables()
    {
        var rows = string.Concat(Enumerable.Range(1, 60).Select(i => Row(Cell($"a{i}"), Cell($"b{i}", i == 52 ? "<w:tcBorders><w:top w:val=\"nil\"/></w:tcBorders>" : ""))));
        var made = Text("a table with thick lines around it on two pages", Word(P("zz") + Table(rows, Borders("tblBorders", Thick, Thin)) + P("yy")));
        Says("a table with thick lines around it on two pages", made.Said("style:table-properties", "w:tblBorders"), made.Said("style:table-cell-properties", "w:nil"));

        // A row that comes among those every page repeats stands there in the saved file too.
        const string repeated = "<w:trPr><w:tblHeader/></w:trPr>";
        Text("a row added among the heads of a table", Word(P("zz") + Table(string.Concat(new[] { "h1", "h2", "h3" }.Select(h => Row(repeated, Cell(h)))) + Row(Cell("a1")) + Row(Cell("a2")), Borders("tblBorders", Thin, Thin), [2268]) + P("yy")), document =>
        {
            var table = document.TableOf(Number(document, "h1"))!.Value;
            document.AddRows(table, 1, 1, 0);
            document.Insert(document.Next(Number(document, "h1"))!.Value, 0, "new");
        });

        // A table as wide as the text follows the page's margins, as it does in Word's own document.
        foreach (var mode in new[] { 14, 15 })
            Text($"a table with a share of the text's width beside a changed margin, mode {mode}", Word(P("zz") + Table(Row(Cell("a1"), Cell("b1")) + Row(Cell("a2"), Cell("b2")), "<w:tblW w:w=\"4000\" w:type=\"pct\"/>" + Borders("tblBorders", Thin, Thin)) + P("yy"), mode: mode),
                document => document.Format(document.Beginning!.Value, new SectionFormatting { Left = 100 }));

        // A line between paragraphs, by the paragraphs' own looks and by a style, and one like it without that line.
        const string edges = "<w:top w:val=\"single\" w:sz=\"8\" w:space=\"2\"/><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"2\"/>", divided = "<w:between w:val=\"double\" w:sz=\"6\" w:space=\"5\" w:color=\"FF0000\"/>";
        made = Text("lines between paragraphs", Word(P("aa") + P("bb", $"<w:pBdr>{edges}{divided}</w:pBdr>") + P("cc", $"<w:pBdr>{edges}{divided}</w:pBdr>") + P("dd") + P("ee", "<w:pStyle w:val=\"Lines\"/>") + P("ff", "<w:pStyle w:val=\"Lines\"/>")
            + P("gg", "<w:pStyle w:val=\"Lines\"/><w:pBdr><w:between w:val=\"nil\"/></w:pBdr>") + P("hh", "<w:pStyle w:val=\"Lines\"/><w:pBdr><w:between w:val=\"nil\"/></w:pBdr>"), Style("Lines", $"<w:pBdr>{edges}{divided}</w:pBdr>")));
        foreach (var word in new[] { "bb", "gg" })
            Says("lines between paragraphs, " + word, made.Looks(word, "text:p", "style:paragraph-properties", "w:pBdr", "style:join-border", "fo:border-top", "fo:border-bottom"));

        // Least heights hold their rows' paddings and lines, as LibreOffice counts without its setting.
        made = Text("rows with least heights", Word(P("zz") + Table(High(800, "atLeast", Cell("aa"), Cell("bb")) + High(800, "exact", Cell("cc"), Cell("dd")), Borders("tblBorders", Thick, Thin) + "<w:tblCellMar><w:top w:w=\"100\" w:type=\"dxa\"/><w:bottom w:w=\"60\" w:type=\"dxa\"/></w:tblCellMar>") + P("yy")));
        Says("rows with least heights", made.Said("style:table-row-properties", "style:min-row-height", "style:row-height"), made.Setting("MinRowHeightInclBorder"));
    }

    /// <summary>Where tables stand by what Word is told, which OpenDocument has no words for.</summary>
    void PlacesOfTables()
    {
        foreach (var (what, looks, mode) in new[]
        {
            ("a table without an indent", "", 15), ("a table with an indent", "<w:tblInd w:w=\"567\" w:type=\"dxa\"/>", 15), ("a table at the right", "<w:jc w:val=\"right\"/>", 15), ("a table with double lines of an older document", Borders("tblBorders", Double, Thin), 14),
            ("a table with room between its cells", "<w:tblCellSpacing w:w=\"100\" w:type=\"dxa\"/>" + Borders("tblBorders", Thin, Thin), 15),
        })
        {
            var made = Text(what, Word(P("zz") + Table(Row(Cell("aa"), Cell("bb")) + Row(Cell("cc"), Cell("dd")), looks) + P("yy"), mode: mode));
            Says(what, made.Said("style:table-properties", "style:width", "table:align", "fo:margin-left", "w:tblInd", "w:jc", "w:tblCellSpacing"));
        }
    }

    /// <summary>Tables in notes: LibreOffice leaves out those that stand in the note itself, and shows those in a frame that stands in a line.</summary>
    void TablesOfNotes()
    {
        foreach (var (what, looks, before) in new[]
        {
            ("a table in a footnote", "", P("cc")), ("a table that begins a footnote", "", ""), ("an indented table in a footnote", "<w:tblInd w:w=\"567\" w:type=\"dxa\"/>", P("cc")), ("a centered table in a footnote", "<w:jc w:val=\"center\"/>", P("cc")),
        })
        {
            foreach (var kind in new[] { "footnote", "endnote" })
            {
                var name = what.Replace("footnote", kind);
                var first = Around(Sign(kind: kind) + R(" dd"));
                var note = before.Length > 0 ? Around(Sign(kind: kind) + R(" cc")) + Table(Row(Cell("aa"), Cell("bb")), looks) : Table(Row(Cell(first), Cell("bb")), looks);
                var made = Text(name, Word(Around(R("zz") + To(2, kind: kind)) + P("yy"), parts: (kind + "s", Noted(kind, note + P("ee")))));
                Says(name, made.Said("draw:frame", "w:tbl!", "text:anchor-type", "svg:width"), made.Said("text:p", "w:holder!"), made.Said("style:table-properties", "w:tblInd", "w:jc", "table:align", "fo:margin-left"));
            }
        }
    }

    /// <summary>Settings of the document that OpenDocument has other words for, or none.</summary>
    void Compatibility()
    {
        var made = Text("words set apart as the document wants it", Word(P("aa (bb) cc: dd; ee"), settings: "<w:noPunctuationKerning/><w:characterSpacingControl w:val=\"doNotCompress\"/><w:strictFirstAndLastChars/>"));
        Says("words set apart as the document wants it", made.Setting("WordCompatibility"));

        // From Word 2013 on the zone is always a quarter of an inch.
        foreach (var mode in new[] { 14, 15 })
        {
            var what = $"how words are parted, mode {mode}";
            made = Text(what, Word(P(string.Join(' ', Enumerable.Repeat("international representation", 20)), "<w:jc w:val=\"both\"/>"),
                settings: "<w:autoHyphenation/><w:consecutiveHyphenLimit w:val=\"2\"/><w:hyphenationZone w:val=\"425\"/><w:doNotHyphenateCaps/>", mode: mode));
            Says(what, made.Said("style:text-properties", "fo:hyphenate!", "loext:hyphenation-zone", "loext:hyphenation-no-caps"),
                made.Said("style:paragraph-properties", "fo:hyphenation-ladder-count", "fo:hyphenation-keep", "loext:hyphenation-keep-line"), made.Setting("WordCompatibility"));
        }
    }

    /// <summary>Styles named by a field as Word shows them, large letters of numbered paragraphs, fonts by several names, and single line heights that say nothing.</summary>
    void Styles()
    {
        var made = Text("a field that names a style as Word shows it", Word(P("aa", "<w:pStyle w:val=\"MeinTitel\"/>") + Around(Field("STYLEREF \"Mein Titel\"", "old") + R(" bb")), Style("MeinTitel", name: "my title")));
        Says("a field that names a style as Word shows it", made.Said("loext:style-ref", "text:ref-name", "="), made.Said("text:p", "="));

        const string over = "<w:framePr w:dropCap=\"drop\" w:lines=\"3\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/><w:spacing w:line=\"828\" w:lineRule=\"exact\"/><w:textAlignment w:val=\"baseline\"/>";
        made = Text("letters over lines in a list", Word(Around(R("A", "<w:position w:val=\"-9\"/>" + Sized(108)), over) + P("bb " + string.Join(' ', Enumerable.Repeat("mm", 100)), Listed()) + P("cc", Listed()), parts: ("numbering", Lists(Level("decimal", "%1.")))));
        Says("letters over lines in a list", made.Said("style:drop-cap", "style:lines", "style:length", "w:line", "w:sz", "w:position"));

        made = Text("fonts by several names", Word(P("aa", letters: "<w:rFonts w:ascii=\"Nowhere\" w:hAnsi=\"Nowhere\"/>") + P("bb", letters: "<w:rFonts w:ascii=\"Unsaid\" w:hAnsi=\"Unsaid\"/>") + P("cc", letters: "<w:rFonts w:ascii=\"Missing\" w:hAnsi=\"Missing\"/>"),
            parts: ("fontTable", "<w:font w:name=\"Nowhere\"><w:altName w:val=\"Nobody;Arial\"/><w:family w:val=\"swiss\"/><w:pitch w:val=\"variable\"/></w:font><w:font w:name=\"Missing\"><w:altName w:val=\"Courier\"/><w:family w:val=\"roman\"/><w:pitch w:val=\"variable\"/></w:font>")));
        Says("fonts by several names", made.Said("style:font-face", "style:name", "svg:font-family", "style:font-family-generic", "style:font-pitch", "w:unlisted"));

        made = Text("lines at least nothing high", Word(P("aa", "<w:spacing w:line=\"0\" w:lineRule=\"atLeast\"/>") + P("bb")));
        Says("lines at least nothing high", made.Looks("aa", "text:p", "style:paragraph-properties", "fo:line-height", "style:line-height-at-least"));

        made = Text("an index in columns", Word(P("zz") + Ends("", Section(), "") + Around($"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> INDEX \\c \"2\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>") 
            + Ends("", Section(GoesOn)) + P("aa, 1") + P("bb, 2") + Ends("cc, 3", Section(GoesOn, "<w:cols w:num=\"2\" w:space=\"720\"/>")) + Around("<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>") + P("yy") + Section(GoesOn)));
        Says("an index in columns", made.Said("text:alphabetical-index", "text:name"), made.Said("text:p", "="));

        // Word shares the rows of a table out too (its print of LibreOffice's extras-layout/fdo43573-2-min).
        Text("a table in columns that end level", Word(P("top") + Ends("", Section()) + Table(string.Concat(Enumerable.Range(1, 6).Select(i => Row(Cell(P("a" + i)))))) + Ends("", Section(GoesOn, "<w:cols w:num=\"2\" w:space=\"720\"/>")) + P("after") + Section(GoesOn)));
        var words = Words(DocxConverter.ToScenes(Path.Combine(at, $"{number}.docx")), 1).ToDictionary(w => w.Word);
        Is("a table in columns that end level, its rows and what follows", (true, true, true),
            (words["a6"].X > words["a1"].X + 100, words["a6"].Y < words["a1"].Y + 60, words["after"].Y > words["a6"].Y + 10 && words["after"].X < words["a6"].X));
    }
}

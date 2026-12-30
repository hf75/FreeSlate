namespace XlsxCheck.Checks;

/// <summary>What stands around and between the letters of <see cref="OdfPlaceSteps"/>: boxes, room, the lines a page keeps, its head and foot, and turned letters.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>Boxes and shadows around letters.</summary>
    void LetterBoxes()
    {
        const string red = "1pt solid #ff0000";
        string[] around = [$"fo:border=\"{red}\" fo:padding=\"0.2cm\""];
        foreach (var (what, looks) in new[]
        {
            ("on all sides", around[0]), ("at the left alone", $"fo:border-left=\"{red}\" fo:padding=\"0.2cm\""), ("above alone", $"fo:border-top=\"{red}\" fo:padding=\"0.2cm\""),
            ("with sides of their own", "loext:border-left=\"3pt solid #ff0000\" loext:border-right=\"1pt solid #0000ff\" loext:padding-left=\"0.3cm\" loext:padding-right=\"0.1cm\""),
            ("without lines, which counts nothing", "fo:padding=\"0.2cm\""), ("with a shadow", around[0] + " style:shadow=\"#808080 0.2cm 0.2cm\""), ("a shadow alone", "style:shadow=\"#808080 0.2cm 0.2cm\""),
        })
            Stand("letters in a box " + what, "aa, bb, cc, dd", Text(P("aa " + S("bb", "B") + " cc") + P("dd"), Span("B", looks)));
        var box = Span("B", around[0]) + Span("Big", around[0] + " fo:font-size=\"24pt\"") + Span("Other", "fo:border=\"2pt solid #0000ff\" fo:padding=\"0.2cm\"");
        Stand("letters of two sizes share their box, two boxes that differ stand apart", "aa, bb, cc, dd, ee, ff", Text(P("aa " + S("bb", "B") + S("cc", "Big") + S("dd", "Other") + " ee") + P("ff"), box));
        var many = P("aa " + S(Words("mmmm", 30) + " bb", "B") + " cc");
        Stand("a box around letters goes over several lines", "aa, bb, cc, dd", Text(many + P("dd"), box));
        Stand("also in lines aligned at the right", "aa, bb, cc, dd", Text(many.Replace("Standard", "R") + P("dd"), box + Para("R", "fo:text-align=\"end\"")));
        foreach (var share in new[] { "150%", "80%" })
            Stand("a box around letters counts for the spacing of lines of " + share, "aa, bb, cc, dd", Text(P("aa" + Break + Words("mm", 3) + " " + S("bb", "B") + Break + "cc", "L") + P("dd"), box + Para("L", $"fo:line-height=\"{share}\"")));
    }

    /// <summary>Boxes and shadows of paragraphs where sections begin and end.</summary>
    void ParagraphBoxes()
    {
        const string box = "fo:border=\"1pt solid #ff0000\" fo:padding=\"0.2cm\" fo:orphans=\"0\" fo:widows=\"0\"";
        static string Section(string text, string name = "s") => $"<text:section text:name=\"{name}\">{text}</text:section>";
        var looks = Para("Box", box) + Para("Cast", box + " style:shadow=\"#808080 -0.2cm -0.2cm\"") + Para("Bare", "style:shadow=\"#808080 0.2cm 0.2cm\"") + Para("Low", "fo:margin-top=\"0.5cm\" " + box);
        Stand("a shadow of a paragraph without lines takes room", "aa, bb, cc, dd", Text(P("aa") + P("bb", "Bare") + P("cc", "Bare") + P("dd"), looks));
        Stand("the box that begins a section stands lower", "aa, bb, cc, dd", Text(P("aa") + Section(P("bb", "Box") + P("cc", "Box")) + P("dd"), looks));
        Stand("a shadow above it counts too, and a distance does as ever", "aa, bb, cc, dd", Text(P("aa") + Section(P("bb", "Cast")) + Section(P("cc", "Low"), "t") + P("dd"), looks));
        Stand("boxes before, in and behind a section are not one", "aa, bb, cc, dd", Text(P("aa", "Box") + Section(P("bb", "Box")) + P("cc", "Box") + P("dd"), looks));
        Stand("nor are those of a section within another", "aa, bb, cc, dd", Text(P("aa") + Section(P("bb", "Box") + Section(P("cc", "Box"), "t") + P("dd", "Box")), looks));
        Stand("the box of a second paragraph stands where it does elsewhere", "aa, bb, cc, dd", Text(P("aa") + Section(P("bb") + P("cc", "Box")) + P("dd"), looks));
        Stand("in a cell a section changes nothing", "aa, bb, cc, dd", Text(P("aa") + $"<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell>{Section(P("bb", "Box"))}{P("cc", "Box")}</table:table-cell></table:table-row></table:table>" + P("dd"), looks));
        Stand("a hidden section parts no boxes", "aa, bb, cc", Text(P("aa", "Box") + "<text:section text:name=\"h\" text:display=\"none\"><text:p>x</text:p></text:section>" + P("bb", "Box") + P("cc"), looks));
        Stand("the title of a table of contents is a section of its own", "aa, bb, cc, dd, ee", Text(P("aa") + "<text:table-of-content text:name=\"i\"><text:table-of-content-source text:outline-level=\"1\"/><text:index-body><text:index-title text:name=\"h\">"
            + P("bb", "Box") + "</text:index-title>" + P("cc", "Box") + P("dd", "Box") + "</text:index-body></text:table-of-content>" + P("ee"), looks));
        Stand("a box in a section stands lower on the next page too", "aa, bb, 2:cc, 2:dd", Text(P("aa") + Section(P("bb " + Words("mm", 420) + " cc", "Box")) + P("dd"), looks + Layout("low", "2cm", "2cm"), masters: Masters(Master("Standard", "low"))));
    }

    /// <summary>Letters turned a quarter.</summary>
    void TurnedLetters()
    {
        static string Turned(int angle) => $"style:text-rotation-angle=\"{angle}\"";
        var up = Span("Up", Turned(90)) + Span("UpBig", Turned(90) + " fo:font-size=\"20pt\"") + Span("Down", Turned(270)) + Span("Level", Turned(0)) + Span("Apart", Turned(90) + " fo:letter-spacing=\"2pt\"");
        foreach (var (what, style) in new[] { ("up", "Up"), ("up, larger", "UpBig"), ("down", "Down"), ("not at all", "Level") })
            Stand("letters turned " + what, "aa, two, bb, cc", Text(P("aa " + S("one two", style) + " bb") + P("cc"), up));
        Stand("letters turned up, set apart", "aa, w, bb, cc", Text(P("aa " + S("v w", "Apart") + " bb") + P("cc"), up));
        Stand("letters of two sizes turned alike go on one behind the other", "aa, two, four, bb, cc", Text(P("aa " + S("one two", "Up") + S(" three four", "UpBig") + " bb") + P("cc"), up));
        Stand("those turned another way stand beside them", "aa, one, two, bb, cc", Text(P("aa " + S("one", "Up") + S("two", "Down") + " bb") + P("cc"), up));
        Stand("a paragraph of turned letters", "aa, two, bb, right, cc", Text(P("aa") + P("one two", "All") + P("bb") + P("right", "AllRight") + P("cc"), Para("All", letters: Turned(90)) + Para("AllRight", "fo:text-align=\"end\"", Turned(90))));
        foreach (var share in new[] { "150%", "80%" })
        {
            Stand($"turned letters among lines of {share}", "aa, two, bb, cc, dd, ee", Text(P("aa" + Break + "x " + S("one two", "Up") + " bb" + Break + "cc" + Break + "dd", "L") + P("ee"), up + Para("L", $"fo:line-height=\"{share}\"")));
            Stand($"and at the beginning of a line of {share}", "two, bb, cc, dd", Text(P(S("one two", "Up") + " bb" + Break + "cc", "L") + P("dd"), up + Para("L", $"fo:line-height=\"{share}\"")));
        }
    }

    /// <summary>What sets letters apart at the ends of lines.</summary>
    void Apart()
    {
        var apart = Span("T", "fo:letter-spacing=\"6pt\"");
        foreach (var align in new[] { "end", "center", "justify" })
            Stand($"letters set apart end a line without that, {align}", "q, x, z", Text(P(S(Words("mmm", 13) + " q " + Words("mmm", 2) + " x", "T") + Break + S("z", "T"), "A"), apart + Para("A", $"fo:text-align=\"{align}\"")));
        // The word fits the line without the room behind its last letter, and not with it: 4 letters of 9.33 points and 3 times 6.
        Stand("what fits a line does not count it", "aa, x, cc", Text(P("aa") + P(S("mmmm x", "T"), "Nar") + P("cc"), apart + Para("Nar", "fo:margin-right=\"15cm\"")));
        var shape = Shape("Bx", "fo:padding=\"0cm\" draw:textarea-vertical-align=\"top\" draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\"", "standard", letters: "fo:font-size=\"12pt\"");
        foreach (var align in new[] { "end", "center" })
            Stand($"nor do letters in a drawing, {align}", "q, x, z", Drawing(TextBox("Bx", "svg:x=\"2cm\" svg:y=\"1cm\" svg:width=\"6cm\" svg:height=\"8cm\"", P(S("mmm mmm q mmm x", "T") + Break + S("z", "T"), "A")),
                shape + apart + Para("A", $"fo:text-align=\"{align}\"", parent: null)));
    }

    /// <summary>The lines a page keeps for its text.</summary>
    void Grids()
    {
        static string Grid(string name, string style, string left) => Layout(name, left, "2cm").Replace("<style:page-layout-properties ", $"<style:page-layout-properties style:register-truth-ref-style-name=\"{style}\" ");
        var styles = Para("R1", "", "fo:font-size=\"16pt\"") + Para("R2", "fo:line-height=\"0.9cm\"") + Para("R3", "fo:line-height=\"80%\"", "fo:font-size=\"20pt\"");
        const string stands = "style:register-true=\"true\" fo:margin-top=\"0.1cm\" fo:orphans=\"0\" fo:widows=\"0\" ";
        var looks = Grid("g1", "R1", "2cm") + Grid("g2", "R2", "3cm") + Grid("g3", "R3", "2cm") + Para("B", stands) + Para("P0", stands, more: "style:master-page-name=\"A\"") + Para("Pb", stands + " fo:break-before=\"page\"")
            + Para("Small", stands, "fo:font-size=\"9pt\"") + Para("Close", stands + "fo:line-height=\"70%\"");
        static string Few(string style) => P("bb" + Break + "cc", style) + P("dd", style);
        Stand("each page style keeps lines of its own", "aa, bb, cc, dd, 2:ee, 2:ff, 2:gg", Text(P("aa", "P0") + Few("Small") + P("ee", "Pb") + P("ff", "Small") + P("gg", "B"), looks, styles, masters: Masters(Master("A", "g1", "B"), Master("B", "g2"))));
        Stand("lines as close as a share of their height", "aa, bb, cc, dd, ee", Text(P("aa", "P0") + Few("B") + P("ee", "Close"), looks, styles, masters: Masters(Master("A", "g3"))));
        Stand("closer lines on such lines", "aa, bb, cc, dd, ee", Text(P("aa", "P0") + Few("Close") + P("ee", "B"), looks, styles, masters: Masters(Master("A", "g1"))));
        const string two = "<style:style style:name=\"Two\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"/></style:section-properties></style:style>";
        Stand("the columns of a section stand on the page's lines", "aa, bb, cc, dd, ee", Text(P("aa", "P0") + $"<text:section text:style-name=\"Two\" text:name=\"s\">{Few("Small")}{P("ee", "Small")}</text:section>" + P("ff", "B"), looks + two, styles, masters: Masters(Master("A", "g1"))));
    }

    /// <summary>Tables whose rows say more or fewer cells than they have columns, what ends a cell, and the heads of tables that go over pages.</summary>
    void Cells()
    {
        static string Cell(string text) => $"<table:table-cell table:style-name=\"C\">{P(text)}</table:table-cell>";
        static string Row(params string[] cells) => $"<table:table-row>{string.Concat(cells)}</table:table-row>";
        static string Table(string rows) => $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"3\"/>{rows}</table:table>";
        const string cell = "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:border=\"0.5pt solid #000000\" fo:padding=\"0.2cm\"/></style:style>";
        foreach (var model in new[] { "collapsing", "separating" })
        {
            var looks = $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\" table:border-model=\"{model}\"/></style:style>" + cell;
            Stand("cells left out at the end of a row, " + model, "aa, bb, cc, dd, ee, ff", Text(Table(Row(Cell("aa"), Cell("bb"), Cell("cc")) + Row(Cell("dd")) + Row(Cell("ee"))) + P("ff"), looks, configured: "", styles: Para("Standard", "", "fo:font-size=\"20pt\"", null), standard: ""));
            Stand("a row without any cell, " + model, "aa, bb, cc", Text(Table(Row(Cell("aa"), Cell("x"), Cell("x")) + Row() + Row(Cell("bb"), Cell("x"), Cell("x"))) + P("cc"), looks));
            Stand("cells beyond the columns are left out, " + model, "aa, bb, cc, dd, ee", Text(Table(Row(Cell("aa"), Cell("bb"), Cell("cc"), Cell("x"), Cell("x")) + Row(Cell("dd"), Cell("x"), Cell("x"), Cell("x" + Break + "x"))) + P("ee"), looks));
        }
        var one = "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\" table:border-model=\"collapsing\"/></style:style>" + cell;
        foreach (var size in new[] { "9pt", "12pt", "20pt" })
            Stand("below a cell's last line stands what the letters of its paragraph ask for, " + size, "aa, bb, cc", Text(Table(Row(Cell("aa").Replace("Standard", "L"))) + Table(Row(Cell("bb"))).Replace("\"t\"", "\"u\"") + P("cc"),
                one + Para("L", "fo:line-height=\"150%\"", $"fo:font-size=\"{size}\"")));

        // Pages whose text is 8 cm high, rows of 1.5 cm and others that fill the page.
        const string rows = "<style:style style:name=\"H\" style:family=\"table-row\"><style:table-row-properties style:min-row-height=\"2cm\"/></style:style>";
        static string Head(int count) => $"<table:table-header-rows>{string.Concat(Enumerable.Range(0, count).Select(i => Row(Cell("h" + i)).Replace("<table:table-row>", "<table:table-row table:style-name=\"H\">")))}</table:table-header-rows>";
        var low = Layout("low", "2cm", "2cm") + rows + one + Para("Tight", "fo:orphans=\"0\" fo:widows=\"0\"");
        string Long(int lines, char name) => Row(Cell(string.Join(Break, Enumerable.Range(0, lines).Select(i => name + "" + i))).Replace("Standard", "Tight"));
        Stand("the heads of a table stand on every page of it", "aa, h0, a0, a9, 2:h0, 2:a20, 3:h0, 3:b0, 4:h0, 4:bb", Text(P("aa") + Table(Head(1) + Long(21, 'a') + Long(21, 'b')) + P("bb"), low, masters: Masters(Master("Standard", "low"))));
        Stand("also where the next row has no room below them", "aa, h0, h2, 2:h0, 2:h2, 3:h0", Text(P("aa") + Table(Head(3) + Long(5, 'a') + Long(5, 'b')) + P("bb"), low, masters: Masters(Master("Standard", "low"))));
    }

    /// <summary>Heads and feet of pages that leave little room.</summary>
    void HeadsAndFeet()
    {
        const string areas = "<style:header-style><style:header-footer-properties fo:min-height=\"0.6cm\" fo:margin-bottom=\"0.3cm\"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height=\"0.6cm\" fo:margin-top=\"0.3cm\"/></style:footer-style>";
        var low = Layout("low", "2cm", "2cm", areas: areas);
        static string Of(string kind, int lines) => $"<style:{kind}>{string.Concat(Enumerable.Range(0, lines).Select(i => P((kind == "header" ? "h" : "f") + i)))}</style:{kind}>";
        static string Page(string areas) => Master("Standard", "low").Replace("></style:master-page>", $">{areas}</style:master-page>");
        foreach (var (what, head, foot) in new[] { ("high head", 9, 1), ("a head as high as the page", 16, 0), ("high foot", 1, 9), ("both", 8, 8) })
            Stand("a fifth of the page is left for its text: " + what, "a0, a2, 2:a5", Text(string.Concat(Enumerable.Range(0, 30).Select(i => P("a" + i))), low, masters: Masters(Page((head > 0 ? Of("header", head) : "") + (foot > 0 ? Of("footer", foot) : "")))));
    }
}

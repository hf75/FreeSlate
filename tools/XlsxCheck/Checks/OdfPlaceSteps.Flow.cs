namespace XlsxCheck.Checks;

/// <summary>How the text of <see cref="OdfPlaceSteps"/> goes on from page to page, from column to column and in the rows of tables, and where its lines end.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>A page layout: its margins, its size, for which pages it is, and its areas.</summary>
    static string Layout(string name, string left, string right, string top = "2cm", string bottom = "2cm", string width = "21cm", string height = "12cm", string usage = "", string areas = "") =>
        $"<style:page-layout style:name=\"{name}\"{(usage.Length > 0 ? $" style:page-usage=\"{usage}\"" : "")}><style:page-layout-properties fo:page-width=\"{width}\" fo:page-height=\"{height}\" fo:margin-top=\"{top}\" fo:margin-bottom=\"{bottom}\" fo:margin-left=\"{left}\" fo:margin-right=\"{right}\"/>{areas}</style:page-layout>";

    /// <summary>A page style: its layout, the one behind it, and what stands above its text.</summary>
    static string Master(string name, string layout, string next = "", string head = "") =>
        $"<style:master-page style:name=\"{name}\" style:page-layout-name=\"{layout}\"{(next.Length > 0 ? $" style:next-style-name=\"{next}\"" : "")}>{(head.Length > 0 ? $"<style:header>{P(head)}</style:header>" : "")}</style:master-page>";

    static string Masters(params string[] pages) => $"<office:master-styles>{string.Concat(pages)}</office:master-styles>";

    /// <summary>Pages of one style behind those of another, and what is hidden.</summary>
    void PageStyles()
    {
        const string head = "<style:header-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-bottom=\"0.3cm\"/></style:header-style>";
        const string number = "<text:page-number text:select-page=\"current\">0</text:page-number>";
        const string count = " <text:page-count>0</text:page-count>";
        var layouts = Layout("pa", "2.5cm", "2.5cm", areas: head) + Layout("pb", "5cm", "2cm", areas: head) + Layout("pw", "2cm", "2cm", width: "28cm", height: "9cm", areas: head) + Layout("pr", "4cm", "2cm", usage: "right", areas: head)
            + Layout("pl", "2cm", "5cm", usage: "left", areas: head) + Layout("pm", "3cm", "1cm", usage: "mirrored", areas: head) + Layout("pt", "2.5cm", "2.5cm", "4cm", "3cm", areas: head);
        static string First(string master, string more = "") => Para("P0", more, more: $"style:master-page-name=\"{master}\"") + Para("Br", "fo:break-before=\"page\"") + Para("Wide", "fo:orphans=\"0\" fo:widows=\"0\"");
        var lines = Words("mm", 420) + " zz";
        Stand("the pages behind the first have the margins of their own page style", "aa, 2:zz", Text(P("aa " + lines, "P0"), layouts + First("A"), masters: Masters(Master("A", "pa", "B"), Master("B", "pb"))));
        Stand("and their own size, in turn", "aa, 2:zz, 3:bb", Text(P("aa " + lines, "P0") + P("bb", "Br"), layouts + First("A"), masters: Masters(Master("A", "pa", "W"), Master("W", "pw", "A"))));
        Stand("a page break goes on with the page style that has its turn", "aa, 2:bb, 3:cc, 4:dd", Text(P("aa", "P0") + P("bb", "Br") + P("cc", "Br") + P("dd", "Br"), layouts + First("A"),
            masters: Masters(Master("A", "pa", "B", "head"), Master("B", "pb", "T", "head"), Master("T", "pt", "", "head"))));
        Stand("also behind pages that came by themselves", "aa, 2:zz, 3:bb", Text(P("aa " + lines, "P0") + P("bb", "Br"), layouts + First("A"), masters: Masters(Master("A", "pa", "B"), Master("B", "pb", "T"), Master("T", "pt"))));
        Stand("columns on a later page have the width of its page style", "aa, 2:zz, 2:bb, 2:cc", Text(P("aa " + lines, "P0") + $"<text:section text:style-name=\"Two\" text:name=\"s\">{P("bb")}{P("cc")}</text:section>",
            layouts + First("A") + "<style:style style:name=\"Two\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"/></style:section-properties></style:style>",
            masters: Masters(Master("A", "pa", "B"), Master("B", "pb"))));
        Stand("a page style for right pages passes over the left ones, which count", "1, 2:3, 3:5, 2:bb, 2:5, 3:cc", Text(P("aa", "P0") + P("bb" + count, "Br") + P("cc", "Br"), layouts + First("A"),
            masters: Masters(Master("A", "pa", "R", number), Master("R", "pr", "", number))));
        Stand("pages of a style named on the wrong side leave one out", "1, 2:3, 3:4, 2:bb, 2:4", Text(P("aa", "P0") + P("bb" + count, "PR") + P("cc", "PA"), layouts + First("A") + Para("PR", more: "style:master-page-name=\"R\"") + Para("PA", more: "style:master-page-name=\"A\""),
            masters: Masters(Master("A", "pa", "", number), Master("R", "pr", "", number))));
        Stand("a text that begins with a left page has the number two and counts a page before it", "2, 3, bb, 2:3, 2:cc", Text(P("bb" + count, "P0") + P("cc", "Br"), layouts + First("L"),
            masters: Masters(Master("L", "pl", "B", number), Master("B", "pb", "", number))));
        Stand("pages mirror by their own page style, not by the first one's", "aa, 2:bb, 3:cc", Text(P("aa", "P0") + P("bb", "Br") + P("cc", "Br"), layouts + First("A"), masters: Masters(Master("A", "pa", "M"), Master("M", "pm"))));
        // Rows of two centimeters: which of them the first page holds goes by its own margins.
        var rows = string.Concat(Enumerable.Range(0, 8).Select(i => $"<table:table-row table:style-name=\"R\"><table:table-cell>{P("r" + i)}</table:table-cell></table:table-row>"));
        Stand("a table ends on the first page where that one's margin says, and goes on where the next one's says", "aa, r0, 2:r7", Text(P("aa", "P0") + $"<table:table table:name=\"t\"><table:table-column/>{rows}</table:table>",
            layouts + First("T") + "<style:style style:name=\"R\" style:family=\"table-row\"><style:table-row-properties style:min-row-height=\"0.9cm\"/></style:style>", masters: Masters(Master("T", "pt", "A2", "head"), Master("A2", "pa", "", "head"))));
    }

    /// <summary>Frames that stand on pages by number, and tables where frames stand.</summary>
    void Beside()
    {
        static string OnPage(int page, string style, string size, string text) => $"<draw:frame draw:style-name=\"{style}\" text:anchor-type=\"page\" text:anchor-page-number=\"{page}\" {size}><draw:text-box>{P(text)}</draw:text-box></draw:frame>";
        static string Where(string wrap, string side, string from) => $"style:wrap=\"{wrap}\" style:number-wrapped-paragraphs=\"no-limit\" style:horizontal-pos=\"{side}\" style:horizontal-rel=\"{from}\" style:vertical-pos=\"from-top\" style:vertical-rel=\"{from}\" fo:padding=\"0cm\" fo:border=\"none\"";
        var low = Masters(Master("Standard", "low"));
        var looks = Layout("low", "2cm", "2cm") + Shape("side", Where("parallel", "from-left", "page")) + Shape("all", Where("none", "from-left", "page")) + Para("Tight", "fo:orphans=\"0\" fo:widows=\"0\"");
        var lines = P("aa") + string.Concat(Enumerable.Range(0, 40).Select(i => P("l" + i, "Tight")));
        Stand("a frame stands on the page it names", "aa, 2:ff, 2:l17, 3:l39", Text(OnPage(2, "side", "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"4cm\" svg:height=\"2cm\"", "ff") + lines, looks, masters: low));
        Stand("the text goes on behind a page that a frame fills", "aa, 2:ff, 3:l20, 4:l39", Text(OnPage(2, "all", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"17cm\" svg:height=\"8cm\"", "ff") + lines, looks, masters: low));
        Stand("frames stand on pages the text does not reach", "aa, 3:ff", Text(OnPage(3, "side", "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"4cm\" svg:height=\"2cm\"", "ff") + P("aa"), looks, masters: low));

        static string Rows(int count) => "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-column/>"
            + string.Concat(Enumerable.Range(0, count).Select(i => $"<table:table-row><table:table-cell>{P("a" + i)}</table:table-cell><table:table-cell>{P("b" + i)}</table:table-cell></table:table-row>")) + "</table:table>";
        static string As(string looks) => $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties {looks}/></style:style>";
        const string whole = "table:align=\"margins\" style:width=\"17cm\"", half = "style:width=\"10cm\" table:align=";
        const string size = "text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0.6cm\" svg:width=\"4cm\" svg:height=\"2cm\"", frames = "<style:style style:name=\"Frame\" style:family=\"graphic\"/>";
        foreach (var (what, wrap, side, table) in new[]
        {
            ("a table runs across a frame that says how far it is from the left", "parallel", "from-left", whole), ("a table runs across one in the middle", "parallel", "center", whole),
            ("a table begins right of a frame at the left", "parallel", "left", whole), ("a table ends left of a frame at the right", "parallel", "right", whole),
            ("a table at the left moves right of a frame there", "parallel", "left", half + "\"left\""), ("a table at the right moves left of a frame there", "parallel", "right", half + "\"right\""),
            ("a table in the middle gets narrower", "parallel", "left", half + "\"center\""), ("a table runs across a frame with text at its wider side", "dynamic", "left", whole),
            ("a table begins below a frame without text beside it", "none", "from-left", whole), ("also one that would stand beside it", "none", "from-left", half + "\"right\""),
        })
            Stand(what, "aa, a0, b0, a2, b2, zz", Text(P("aa" + TextBox("fr", size, P("ff"))) + Rows(3) + P("zz"), Shape("fr", Where(wrap, side, "paragraph"), "Frame") + As(table), frames));
        Stand("each part of a table goes by the frames of its page", "aa, a0, b0, 2:a30, 2:b30, 3:zz", Text(P("aa" + TextBox("fr", size, P("ff"))) + Rows(31) + P("zz"),
            Layout("low", "2cm", "2cm") + Shape("fr", Where("parallel", "left", "paragraph"), "Frame") + As(whole), frames, masters: low));
        foreach (var (what, wrap, side) in new[] { ("without text beside it", "none", "from-left"), ("at the left", "parallel", "left") })
        {
            Stand("a table runs across a drawn shape " + what, "aa, a0, b0, zz", Text(P("aa" + Custom("fr", size, "")) + Rows(3) + P("zz"), Shape("fr", Where(wrap, side, "paragraph") + " draw:auto-grow-height=\"false\"") + As(whole)));
            Stand("a table runs across a frame of the drawing tools " + what, "aa, a0, b0, zz", Text(P("aa" + TextBox("fr", size, P("ff"))) + Rows(3) + P("zz"), Shape("fr", Where(wrap, side, "paragraph")) + As(whole)));
        }
        Stand("a shape that holds a frame does not get narrower than it says", "aa, bb, cc", Text(P("aa" + Custom("fr", size, P("ff"))) + P("bb") + P("cc"), Shape("fr", Where("right", "from-left", "paragraph"), "Frame"), frames));
    }

    /// <summary>What is hidden takes no room and begins no pages.</summary>
    void Hidden()
    {
        static string Unseen(string text) => $"<text:section text:name=\"h\" text:display=\"none\">{text}</text:section>";
        var looks = Para("Br", "fo:break-before=\"page\"") + Para("Af", "fo:break-after=\"page\"") + Para("Bt", "fo:break-before=\"page\"", "text:display=\"none\"");
        Stand("hidden sections begin and end no pages", "aa, bb", Text(P("aa") + Unseen(P("x1", "Br") + P("x2", "Af")) + P("bb"), looks));
        Stand("the page a hidden paragraph begins is that of what comes behind it", "aa, 2:bb, 3:cc", Text(P("aa") + P("<text:hidden-paragraph text:condition=\"ooow:true\" text:is-hidden=\"true\"/>x1", "Br") + P("bb") + P("x2", "Bt") + P("cc"), looks));
        var frame = $"<draw:frame draw:style-name=\"fr\" text:anchor-type=\"page\" text:anchor-page-number=\"1\" svg:x=\"6cm\" svg:y=\"5cm\" svg:width=\"3cm\" svg:height=\"1cm\"><draw:text-box>{P("ff")}</draw:text-box></draw:frame>";
        var page = Shape("fr", "style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" fo:padding=\"0cm\" fo:border=\"none\"");
        const string table = "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table>";
        var upper = "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties fo:margin-top=\"0.5cm\" table:align=\"margins\"/></style:style>";
        Stand("a frame of the page before hidden text", "ff, bb", Text(frame + Unseen(P("x1")) + P("bb"), page));
        Stand("a frame of the page before a table", "ff, cell, bb", Text(frame + table + P("bb"), page + upper));
        Stand("a table stands apart from hidden text before it", "aa, cell, bb", Text(P("aa") + Unseen(P("x1")) + table + P("bb"), upper));
    }

    /// <summary>Columns of tables, and rows that a page's end cuts.</summary>
    void Rows()
    {
        // The lines of cells: thick ones, and those of tables that do not say whether they are one where cells meet.
        static string Lined(string looks, string cells) => $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\" {looks}/></style:style><style:style style:name=\"c\" style:family=\"table-cell\"><style:table-cell-properties {cells}/></style:style>";
        var four = "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/>" + string.Concat(new[] { ("aa", "bb"), ("cc", "dd") }.Select(r => $"<table:table-row><table:table-cell table:style-name=\"c\">{P(r.Item1)}</table:table-cell><table:table-cell table:style-name=\"c\">{P(r.Item2)}</table:table-cell></table:table-row>")) + "</table:table>" + P("ee");
        const string thick = "fo:border=\"8pt solid #000000\" fo:padding=\"0.1cm\"", usually = "<style:default-style style:family=\"table\"><style:table-properties/></style:default-style>";
        Stand("thick lines that are one do not push the words away", "aa, bb, cc, dd, ee", Text(four, Lined("table:border-model=\"collapsing\"", thick)));
        Stand("thick lines of each cell of its own", "aa, bb, cc, dd, ee", Text(four, Lined("table:border-model=\"separating\"", thick)));
        Stand("a flat file that says nothing of its tables' lines", "aa, bb, cc, dd, ee", Text(four, Lined("", thick)));
        Stand("a flat file that has a usual look of tables but says nothing of their lines", "aa, bb, cc, dd, ee", Text(four, Lined("", thick), usually));
        Stand("a package that says nothing of its tables' lines", "aa, bb, cc, dd, ee", Text(four, Lined("", thick)), packed: true);
        static string Cells(string first, string second) => $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/><table:table-row><table:table-cell table:style-name=\"c\">{first}</table:table-cell><table:table-cell table:style-name=\"c\">{second}</table:table-cell></table:table-row></table:table>";
        var many = string.Concat(Enumerable.Range(0, 30).Select(i => P("l" + i, "Tight")));
        var own = Lined("table:border-model=\"separating\"", "fo:border=\"6pt solid #000000\" fo:padding=\"0.2cm\"") + Layout("low", "2cm", "2cm") + Para("Tight", "fo:orphans=\"0\" fo:widows=\"0\"");
        Stand("a row of cells with lines of their own goes over pages", "l0, x0, l13, 2:l14, 2:l27, 3:l28, 3:l29, 3:zz", Text(Cells(many, P("x0")) + P("zz"), own, masters: Masters(Master("Standard", "low"))));
        Stand("also with a table in the cell", "l0, x0, y0, l11, 2:l14, 3:l27, 3:zz", Text(Cells(Cells(many, P("x0")).Replace("\"T\"", "\"N\""), P("y0")) + P("zz"), own + Lined("table:border-model=\"separating\"", "").Replace("\"T\"", "\"N\"").Replace("\"c\"", "\"cn\"").Replace("17cm", "8cm"), masters: Masters(Master("Standard", "low"))));
        Stand("a package whose usual look of tables says that their lines are one", "aa, bb, cc, dd, ee", Text(four, Lined("", thick), usually.Replace("properties", "properties table:border-model=\"collapsing\"")), packed: true);

        static string Column(string name, string looks) => $"<style:style style:name=\"{name}\" style:family=\"table-column\"><style:table-column-properties {looks}/></style:style>";
        const string three = "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:style-name=\"c1\"/><table:table-column table:style-name=\"c2\"/><table:table-column table:style-name=\"c3\"/><table:table-row><table:table-cell><text:p>aa</text:p></table:table-cell>"
            + "<table:table-cell><text:p>bb</text:p></table:table-cell><table:table-cell><text:p>cc</text:p></table:table-cell></table:table-row></table:table>";
        foreach (var (what, table) in new[] { ("a table of its own width", "style:width=\"12cm\" table:align=\"left\""), ("a table as wide as the page", "style:width=\"17cm\" table:align=\"margins\"") })
        {
            Stand($"columns that share {what}", "aa, bb, cc", Text(three, $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties {table}/></style:style>"
                + Column("c1", "style:column-width=\"2cm\" style:rel-column-width=\"100*\"") + Column("c2", "style:column-width=\"3cm\" style:rel-column-width=\"300*\"") + Column("c3", "style:column-width=\"9cm\" style:rel-column-width=\"200*\"")));
            Stand($"one of them says a length: {what}", "aa, bb, cc", Text(three, $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties {table}/></style:style>"
                + Column("c1", "style:column-width=\"2cm\"") + Column("c2", "style:column-width=\"3cm\" style:rel-column-width=\"300*\"") + Column("c3", "style:column-width=\"9cm\" style:rel-column-width=\"200*\"")));
        }
        // The page's text is 8 cm high, the row begins 1.5 cm above its end.
        const string cells = "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"0.5pt solid #000000\"/></style:style>";
        var low = Masters(Master("Standard", "low"));
        var looks = cells + Layout("low", "2cm", "2cm") + Para("P0", "fo:margin-top=\"5.5cm\"") + Para("P1", "fo:margin-top=\"5.2cm\"") + Para("Loose", "fo:line-height=\"150%\" fo:margin-top=\"0.3cm\" fo:margin-bottom=\"0.4cm\" fo:orphans=\"0\" fo:widows=\"0\"");
        static string Cut(string text, string from = "P0") => P("aa") + P("", from) + $"<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell table:style-name=\"C\">{text}</table:table-cell></table:table-row></table:table>" + P("bb");
        foreach (var (what, settings) in new[] { ("", ""), (", as in older files", "AddParaSpacingToTableCells=false AddParaLineSpacingToTableCells=false"), (", its lines alone", "AddParaLineSpacingToTableCells=false"), (", beginning bare", "AddParaTableSpacingAtStart=false") })
        {
            Stand("a cell of loose lines goes over a page's end" + what, "l0, 2:l5, 2:bb", Text(Cut(P(string.Join(Break, Enumerable.Range(0, 6).Select(i => "l" + i)), "Loose")), looks, masters: low, settings: settings));
            Stand("and one of loose paragraphs" + what, "l0, 2:l3, 2:bb", Text(Cut(string.Concat(Enumerable.Range(0, 4).Select(i => P("l" + i, "Loose"))), "P1"), looks, masters: low, settings: settings));
        }
        // Paragraphs in boxes: each part of one is a box of its own.
        const string box = "fo:border=\"0.5pt solid #000000\" fo:padding=\"0.2cm\" fo:orphans=\"0\" fo:widows=\"0\" ";
        static string Over(string text) => P("aa") + P("", "P1") + text + P("bb");
        foreach (var (what, more) in new[] { ("", ""), (" with distances", "fo:margin-top=\"0.3cm\" fo:margin-bottom=\"0.2cm\""), (" of loose lines", "fo:line-height=\"150%\"") })
        {
            var boxed = looks + Para("Box", box + more);
            var (one, several) = (P(string.Join(Break, Enumerable.Range(0, 7).Select(i => "l" + i)), "Box"), string.Concat(Enumerable.Range(0, 7).Select(i => P("l" + i, "Box"))));
            Stand("a paragraph in a box goes over a page's end" + what, "l0, 2:l6, 2:bb", Text(Over(one), boxed, masters: low));
            Stand("paragraphs in one box go over a page's end" + what, "l0, 2:l6, 2:bb", Text(Over(several), boxed, masters: low));
            Stand("a paragraph in a box in a cell goes over a page's end" + what, "l0, 2:l6, 2:bb", Text(Cut(one, "P1"), boxed, masters: low));
            Stand("paragraphs in one box in a cell go over a page's end" + what, "l0, 2:l6, 2:bb", Text(Cut(several, "P1"), boxed, masters: low));
        }
        static string Row(string style, string text) => $"<table:table-row table:style-name=\"{style}\"><table:table-cell table:style-name=\"C\">{P(text)}</table:table-cell></table:table-row>";
        Stand("rows lower than the padding of their cells", "r0, r2, r4, bb", Text($"<table:table table:name=\"t\"><table:table-column/>{Row("", "r0")}{Row("Low", "")}{Row("", "r2")}{Row("Low", "")}{Row("", "r4")}</table:table>".Replace(" table:style-name=\"\"", "") + P("bb"),
            cells + "<style:style style:name=\"Low\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"0.065cm\"/></style:style>"));
        var notes = Para("N", "", "fo:font-size=\"10pt\"") + Para("Tight", "fo:orphans=\"0\" fo:widows=\"0\"");
        string Noted(int first, int count) => Cut(P(string.Join(Break, Enumerable.Range(0, 6).Select(i => "l" + i + (i == first ? Note("footnote", "1", P("<text:s/>" + string.Join(Break, Enumerable.Range(0, count).Select(k => "n" + k)), "N")) : ""))), "Tight"));
        Stand("the lines of a row above the note of one of them", "l0, 2:l5, n0, 2:bb", Text(Noted(0, 1), looks + notes, masters: low));
        Stand("a long note of a row goes on with it", "l0, 2:l5, n0, 2:n5", Text(Noted(0, 6), looks + notes, masters: low));
        Stand("the note of a line that goes on goes with it", "l0, 2:l5, 2:n0, 2:bb", Text(Noted(4, 1), looks + notes, masters: low));
    }

    /// <summary>What stands between paragraphs of one style, below frames and in columns.</summary>
    void Between()
    {
        var spaced = Para("S1", "fo:margin-top=\"0.4cm\" fo:margin-bottom=\"0.6cm\" style:contextual-spacing=\"true\"") + Para("S2", "fo:margin-top=\"0.4cm\" fo:margin-bottom=\"0.6cm\"");
        static string Alike(string first, string second, string style = "S1") => $"<style:style style:name=\"{style}a\" style:family=\"paragraph\" style:parent-style-name=\"{first}\"/><style:style style:name=\"{style}b\" style:family=\"paragraph\" style:parent-style-name=\"{second}\"/>";
        Stand("paragraphs of one style that ask for it stand close", "aa, bb, cc, dd, ee", Text(P("aa", "S1a") + P("bb", "S1b") + P("cc", "S1") + P("dd", "S2") + P("ee", "S2"), Alike("S1", "S1"), spaced));
        Stand("where only one of two asks for it", "aa, bb, cc, dd", Text(P("aa", "Xa") + P("bb", "Xb") + P("cc", "Xa") + P("dd"),
            "<style:style style:name=\"Xa\" style:family=\"paragraph\" style:parent-style-name=\"S2\"><style:paragraph-properties fo:margin-top=\"0.4cm\" fo:margin-bottom=\"0.6cm\" style:contextual-spacing=\"true\"/></style:style><style:style style:name=\"Xb\" style:family=\"paragraph\" style:parent-style-name=\"S2\"/>", spaced));
        Stand("in cells and headers", "head, foot, aa, bb, cc", Text($"<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell>{P("aa", "S1")}{P("bb", "S1")}</table:table-cell></table:table-row></table:table>" + P("cc", "S1"), "", spaced,
            $"<style:header>{P("head", "S1")}{P("h2", "S1")}</style:header><style:footer>{P("foot", "S1")}{P("f2", "S1")}</style:footer>", areas: Areas));
        var wide = Shape("fr", At("none") + " style:number-wrapped-paragraphs=\"no-limit\" fo:margin-bottom=\"0.2cm\" fo:padding=\"0cm\" fo:border=\"none\"");
        var frame = TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0.6cm\" svg:width=\"17cm\" svg:height=\"2cm\"", P("ff"));
        foreach (var (what, height) in new[] { ("", "100%"), (" of one and a half times their height", "150%"), (" of twice their height", "200%") })
            Stand("lines below a frame as wide as the text" + what, "aa, bb, cc, dd", Text(P(frame + "aa" + Break + "bb" + Break + "cc", "L") + P("dd"), wide + Para("L", $"fo:line-height=\"{height}\" fo:margin-top=\"0.5cm\"")));
        // A frame in the line that says no height is as high as its text, also where a shape stands in that.
        var held = Shape("in", "style:vertical-pos=\"top\" style:vertical-rel=\"baseline\" fo:padding=\"0cm\" fo:border=\"none\"") + Shape("sh", At("run-through") + " draw:stroke=\"solid\" draw:fill=\"none\"");
        var shape = Custom("sh", "text:anchor-type=\"paragraph\" svg:x=\"3cm\" svg:y=\"0.2cm\" svg:width=\"2cm\" svg:height=\"0.5cm\"", "");
        Stand("a frame in the line grows with its text, a shape in it", "aa, f0, f3, bb", Text(P("aa") + P(TextBox("in", "text:anchor-type=\"as-char\" svg:width=\"8cm\"", P(shape + "f0") + P("f1") + P("f2") + P("f3"))) + P("bb"), held));
        const string two = "<style:style style:name=\"Two\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"/></style:section-properties></style:style>";
        static string Section(string text) => $"<text:section text:style-name=\"Two\" text:name=\"s\">{text}</text:section>";
        var upper = Para("U", "fo:margin-top=\"1cm\"") + Para("V", "fo:margin-top=\"0.3cm\"");
        Stand("columns of a part of the text begin level", "aa, bb, cc, dd, ee", Text(P("aa") + Section(P("bb", "U") + P("cc", "V") + P("dd", "V") + P("ee", "V")) + P("zz"), two + upper));
        Stand("also where it begins the page", "bb, cc, dd, ee", Text(Section(P("bb", "U") + P("cc", "V") + P("dd", "V") + P("ee", "V")) + P("zz"), two + upper));
        Stand("a column's break takes no line", "aa, bb, cc, dd", Text(P("aa") + Section(P("bb", "U") + P("cc", "Cb") + P("dd")) + P("zz"), two + upper + Para("Cb", "fo:break-before=\"column\"")));
        Stand("a label whose picture is missing keeps its room", "aa, bb", Text($"<text:list text:style-name=\"L\"><text:list-item>{P("aa")}</text:list-item></text:list>" + P("bb"),
            "<text:list-style style:name=\"L\"><text:list-level-style-image text:level=\"1\" xlink:href=\"Pictures/none.png\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\" fo:width=\"0.4cm\" fo:height=\"0.4cm\"><style:list-level-label-alignment text:label-followed-by=\"listtab\" text:list-tab-stop-position=\"1.5cm\" fo:text-indent=\"-0.5cm\" fo:margin-left=\"1.5cm\"/></style:list-level-properties></text:list-level-style-image></text:list-style>"));
    }

    /// <summary>Between which signs a line ends.</summary>
    void Ends()
    {
        // A column of 3 cm: the line ends where it may before its edge.
        string[] tries = ["mmmmmm-mmmmmm", "mmmmmm-123456", "123456-123456", "mmmmmm/mmmmmm", "mm mmmm/mmmmmm", "mmmmmm(mmmmmm", "mmmmmm)mmmmmm", "mmmmmm!mmmmmm", "mmmmmm.mmmmmm", "mmmmmm%mmmmmm", "mmmmm +mmmmmm", "mmmmm / mmmmmm", "mmmmmm\u2013mmmmmm", "mmmmmm\u2014mmmmmm", "mm -mmmmmmmmm", "mmmmm |mmmmmmm"];
        var narrow = string.Concat(tries.Select((t, i) => P(t.Replace("&", "&amp;") + $" z{i}", "Nar")));
        Stand("where lines end between signs", string.Join(", ", tries.Select((_, i) => "z" + i)), Text(narrow, Para("Nar", "fo:margin-right=\"14.2cm\" fo:orphans=\"0\" fo:widows=\"0\"")));
        Stand("and in a shape", string.Join(", ", tries.Take(8).Select((_, i) => "z" + i)), Drawing(TextBox("Bx", "svg:x=\"2cm\" svg:y=\"1cm\" svg:width=\"3cm\" svg:height=\"18cm\"", string.Concat(tries.Take(8).Select((t, i) => $"<text:p>{t} z{i}</text:p>"))),
            Shape("Bx", "fo:padding=\"0cm\" draw:textarea-vertical-align=\"top\" draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\"", "standard", letters: "fo:font-size=\"12pt\"")));
    }
}

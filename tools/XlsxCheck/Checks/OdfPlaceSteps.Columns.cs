namespace XlsxCheck.Checks;

/// <summary>Notes below columns in <see cref="OdfPlaceSteps"/>, notes and tables that leave something out, frames that do not say what holds them, and how wide the letters of slides are.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>Lines "l0", "l1" ..., some with a footnote: the number of its line and its text.</summary>
    static string Noted(int count, params (int Line, string Text)[] notes) => string.Concat(Enumerable.Range(0, count).Select(i =>
        P("l" + i + string.Concat(notes.Select((n, k) => n.Line == i ? Note("footnote", (k + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), P("<text:s/>" + n.Text)) : "")) + " tail")));

    /// <summary>A section with columns that end level, or stay as the text fills them.</summary>
    static string Columned(string text, bool level = true) => $"<text:section text:style-name=\"{(level ? "Level" : "Filled")}\" text:name=\"s\">{text}</text:section>";

    static string ColumnStyles => string.Concat(new[] { ("Level", "false"), ("Filled", "true") }.Select(s =>
        $"<style:style style:name=\"{s.Item1}\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"{s.Item2}\"><style:columns fo:column-count=\"2\" fo:column-gap=\"0.5cm\"/></style:section-properties></style:style>"));

    /// <summary>Footnotes of text in columns: across the page or below the column that refers to them, and what follows the columns.</summary>
    void NotesInColumns()
    {
        const string below = "FootnoteInColumnToPageEnd=false", across = "FootnoteInColumnToPageEnd=true";
        var few = Noted(10, (1, "one"), (4, "two"), (8, "three"));
        const string all = "before, l0, l4, l5, l9, one, two, three";
        foreach (var (what, settings, packed) in new[]
        {
            ("a flat file that says nothing", "", false), ("a flat file that wants them across", across, false), ("a flat file that does not", below, false),
            ("a package that says nothing", "", true), ("a package that wants them across", across, true),
        })
            Stand("notes of a section's columns, " + what, all, Text(P("before") + Columned(few), ColumnStyles, settings: settings), packed);
        Stand("columns with notes at their feet, and what follows them", all + ", 2:after", Text(P("before") + Columned(few) + P("after"), ColumnStyles, settings: below));
        Stand("columns with notes across the page, and what follows them", all + ", after", Text(P("before") + Columned(few) + P("after"), ColumnStyles, settings: across));
        Stand("columns that need not end level have their notes at their feet", "before, l0, l9, one, two, three, 2:after", Text(P("before") + Columned(few, false) + P("after"), ColumnStyles, settings: across));
        Stand("what follows them begins the next page once, also where it says so", "before, l9, three, 2:after", Text(P("before") + Columned(few, false) + P("after", "PB"), ColumnStyles + Para("PB", "fo:break-before=\"page\""), settings: across));
        Stand("a section on two pages whose last part has no notes", "l0, one, l56, 2:l119, 2:after", Text(Columned(Noted(120, (10, "one"))) + P("after"), ColumnStyles, settings: below));
        Stand("a section on two pages, the notes of both columns below both", "before, l0, l40, l70, one, two, three, 2:four, 2:l119, 2:after", Text(P("before") + Columned(Noted(120, (1, "one"), (40, "two"), (70, "three"), (110, "four"))) + P("after"), ColumnStyles, settings: across));
        const string columns = "<style:columns fo:column-count=\"2\" fo:column-gap=\"0.5cm\"/>";
        Stand("notes on pages with columns", "l0, one, l40, two, l70, three", Text(Noted(120, (1, "one"), (40, "two"), (70, "three")), settings: across, layout: columns));
        Stand("a long note goes on below the next column", "l0, one, l44, zwei, l70, three", Text(Noted(120, (1, "one"), (44, "zwei " + Words("mmmm", 60)), (70, "three")), settings: across, layout: columns));
    }

    /// <summary>
    /// Tables and frames in the columns of a section that end level: rows are shared out, cut where they may be, head rows stand in each column again,
    /// and frames keep their paragraphs. Only where the parts can be equally high: else LibreOffice leaves all of it in the first column.
    /// </summary>
    void LevelColumns()
    {
        static string Rows(char name, int count, int lines = 1, string style = "") => string.Concat(Enumerable.Range(0, count).Select(i => $"<table:table-row{style}>" + string.Concat(new[] { "", "r" }.Select(end =>
            "<table:table-cell table:style-name=\"C\">" + P(string.Join(Break, Enumerable.Range(0, end.Length > 0 ? 1 : lines).Select(l => $"{name}{i}{(l == 0 ? "" : "abcdefgh"[l].ToString())}{end}"))) + "</table:table-cell>")) + "</table:table-row>"));
        static string Table(string rows, string head = "") => "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/>"
            + (head.Length > 0 ? $"<table:table-header-rows>{head}</table:table-header-rows>" : "") + rows + "</table:table>";
        static string Section(string body, string before = "", bool level = true) => Text((before.Length > 0 ? before : P("top")) + Columned(body, level) + P("after"), ColumnStyles
            + "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"8cm\" table:align=\"margins\"/></style:style>"
            + "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"0.5pt solid #000000\"/></style:style>"
            + "<style:style style:name=\"K\" style:family=\"table-row\"><style:table-row-properties fo:keep-together=\"always\"/></style:style>"
            + Shape("fr", "style:wrap=\"none\" " + AtParagraph, "Frame") + Shape("beside", "style:wrap=\"parallel\" " + AtParagraph, "Frame"), Shape("Frame", ""));
        const string kept = " table:style-name=\"K\"";
        Stand("rows in level columns", "a0, a1, a2, a3r, after", Section(Table(Rows('a', 4, 3))));
        Stand("rows cut between level columns", "a0, a1, a1b, a1c, a2, after", Section(Table(Rows('a', 3, 3))));
        Stand("rows that may not be cut between level columns", "a0, a1, a2, after", Section(Table(Rows('a', 3, 3, kept))));
        Stand("a row cut between level columns", "a0, a0d, a0e, a0h, after", Section(Table(Rows('a', 1, 8))));
        Stand("words and a row that may not be cut", "w0, a0, a0h, x0, x2, after", Section(Many('w', 3) + Table(Rows('a', 1, 8, kept)) + Many('x', 3)));
        Stand("head rows in level columns", "a0, a2, a3, a5, after", Section(Table(Rows('a', 6), Rows('h', 1))));
        Stand("two tables in level columns", "a0, a2, w0, w1, b0, b2, after", Section(Table(Rows('a', 3)) + Many('w', 2) + Table(Rows('b', 3))));
        Stand("rows in columns that need not end level", "a0, a4, after", Section(Table(Rows('a', 5)), level: false));
        Stand("rows on two pages with level columns", "v0, a0, 2:a19, 2:a20, 2:a23, 2:x0, 2:x3, 2:after", Section(Many('v', 4) + Table(Rows('a', 24)) + Many('x', 4), Many('p', 40)));
        Stand("a frame beside lines in level columns", "w0, ff, anchor, x0, x3, after", Section(Many('w', 3) + P(High(57, "ff", 0, "beside", width: "3cm") + "anchor") + Many('x', 4)));
        Stand("a frame at the beginning of level columns", "ff, anchor, x0, x5, after", Section(P(High(57, "ff", width: "4cm") + "anchor") + Many('x', 6)));
        Stand("frames in level columns on two pages", "v0, ff, anchor, x0, 2:x11, 2:gg, 2:other, 2:z0, 2:z8, 2:after",
            Section(Many('v', 10) + P(High(57, "ff", width: "4cm") + "anchor") + Many('x', 12) + P(High(57, "gg", width: "4cm") + "other") + Many('z', 9), Many('p', 40)));
    }

    /// <summary>Columns of tables that say no width at all: each takes its share of what the ones before it have left.</summary>
    void ColumnsUnsaid()
    {
        foreach (var (what, looks) in new[]
        {
            ("a width of its own", "style:width=\"12cm\" table:align=\"left\""), ("the width of the page", "table:align=\"margins\""), ("a share of the page", "style:rel-width=\"60%\" style:width=\"10cm\" table:align=\"left\""),
        })
        {
            foreach (var (columns, name) in new[] { ("nnn", "three"), ("nnnnn", "five"), ("onn", "one centimetre and two"), ("nno", "two and one centimetre") })
                Stand($"columns that say no width: {name} in a table of {what}", string.Join(", ", columns.Select((_, i) => "co" + i)), Text(
                    $"<table:table table:name=\"t\" table:style-name=\"T\">{string.Concat(columns.Select(c => $"<table:table-column{(c == 'o' ? " table:style-name=\"O\"" : "")}/>"))}<table:table-row>"
                    + string.Concat(columns.Select((_, i) => $"<table:table-cell>{P("co" + i)}</table:table-cell>")) + "</table:table-row></table:table>" + P("zz"),
                    $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties {looks}/></style:style><style:style style:name=\"O\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"1cm\"/></style:style>"));
        }
    }

    /// <summary>Notes that hold nothing, tables that do not say what columns they have, frames that do not say what holds them.</summary>
    void Unsaid()
    {
        static string Noted(string body) => $"<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation>{body}</text:note>";
        foreach (var (what, body) in new[] { ("without a body", ""), ("with an empty body", "<text:note-body/>"), ("with an empty paragraph", "<text:note-body><text:p/></text:note-body>") })
            Stand("a note " + what, "aa, bb, two", Text(P("aa" + Noted(body) + " bb" + Note("footnote", "2", P("<text:s/>two"))), "", Para("Footnote", "", "fo:font-size=\"10pt\"")));
        static string Row(params string[] cells) => $"<table:table-row>{string.Concat(cells.Select(c => $"<table:table-cell>{c}</table:table-cell>"))}</table:table-row>";
        Stand("a table that names no column", "aa, cc, dd, zz", Text(P("aa") + $"<table:table table:name=\"t\">{Row(P("cc"), P("bb"))}{Row(P("dd"))}</table:table>" + P("zz")));
        Stand("a table with a row without cells", "aa, cc, dd, zz", Text(P("aa") + $"<table:table table:name=\"t\"><table:table-column/>{Row(P("cc"))}{Row()}{Row(P("dd"))}</table:table>" + P("zz")));

        const string place = "svg:width=\"3cm\" svg:height=\"2cm\" svg:x=\"2cm\" svg:y=\"1cm\"";
        static string Box(string says, string styles = "", string automatic = "") => Text(P("before") + P($"aa <draw:frame {says} {place}><draw:text-box>{P("ff")}</draw:text-box></draw:frame> bb") + P("after"), automatic, styles);
        Stand("a frame that does not say what holds it stands in the line", "before, aa, ff, bb, after", Box(""));
        Stand("whatever its style says of that", "before, aa, ff, bb, after", Box("", Shape("Frame", "text:anchor-type=\"paragraph\"")));
        Stand("a shape that does not say it belongs to its paragraph", "before, aa, ff, bb, after", Text(P("before") + P("aa " + Custom("s", place, P("ff")) + " bb") + P("after"), Shape("s", "draw:stroke=\"none\" draw:fill=\"none\" fo:padding=\"0cm\"")));
        Stand("a frame at a letter that does not say from where counts from its paragraph", "before, aa, ff, bb, after", Box("text:anchor-type=\"char\" draw:style-name=\"F\"", Shape("Frame", ""), Shape("F", "", "Frame")));
    }

    /// <summary>How wide the letters of slides and drawings are, whose sizes LibreOffice counts in dots, and whether they are kerned where nothing says so.</summary>
    void LettersOfSlides()
    {
        const string look = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\"";
        foreach (var kind in new[] { "presentation", "graphics" })
        {
            var sizes = new[] { 7.0, 10, 10.5, 12, 16, 20, 32, 40 };
            Stand($"{kind}: letters of many sizes, at the right edge", string.Join(", ", sizes.Select((_, k) => "x" + k)), Drawing(
                TextBox("s", "svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"26cm\" svg:height=\"19cm\"", string.Concat(sizes.Select((s, k) => P(S($"x{k} {Words("mmmm", (int)(500 / s / 4))}", "T" + k), "R")))),
                Shape("s", look, "standard") + Para("R", "fo:text-align=\"end\"", parent: null) + string.Concat(sizes.Select((s, k) => Span("T" + k, string.Create(System.Globalization.CultureInfo.InvariantCulture, $"fo:font-size=\"{s}pt\"")))), kind: kind));
            var drawn = Drawing(TextBox("s", "svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"26cm\" svg:height=\"2cm\"", P("AVAVAVAV AVAVAVAV end")), Shape("s", look, "standard"), kind: kind);
            Stand($"{kind}: letters are kerned where the file has no common style for shapes", "end", drawn.Replace("style:name=\"standard\"", "style:name=\"other\""));
            Stand($"{kind}: and not where it has one, whatever the shape names", "end", drawn.Replace("style:parent-style-name=\"standard\"", "style:parent-style-name=\"other\""));
            // Small capitals are four fifths as large, digits and signs too, in lines as high as before; so are lines of nothing but raised or lowered letters.
            Stand($"{kind}: small capitals, raised and lowered letters", "AAAA, BB1, CCC, dd, ee, ff, gg, HHH, ii", Drawing(
                TextBox("s", "svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"26cm\" svg:height=\"19cm\"", P(S("aaaa bb1", "Small")) + P(S("X ccc", "Small")) + P(S("dd", "Raised")) + P("ee") + P(S("ff", "Lowered")) + P("gg") + P(S("hhh", "Both")) + P("ii")),
                Shape("s", look, "standard") + Span("Small", "fo:font-variant=\"small-caps\" fo:font-size=\"24pt\"") + Span("Raised", "style:text-position=\"super 58%\" fo:font-size=\"24pt\"")
                + Span("Lowered", "style:text-position=\"sub 66%\" fo:font-size=\"32pt\"") + Span("Both", "fo:font-variant=\"small-caps\" style:text-position=\"super 58%\" fo:font-size=\"24pt\""), kind: kind));
        }
    }
}

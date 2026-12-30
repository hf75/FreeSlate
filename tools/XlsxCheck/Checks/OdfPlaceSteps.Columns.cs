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
        }
    }
}

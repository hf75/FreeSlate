using System.Globalization;
using System.Text.RegularExpressions;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>
/// Boxes of paragraphs in <see cref="OdfPlaceSteps"/>: those of list items, room without lines, those behind breaks, and which are one; the
/// extras of lines beside tables, levels lists do not describe, and what references say.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    const string Lined = "fo:border=\"1pt solid #ff0000\" fo:padding=\"0.5cm\" ";

    /// <summary>The settings a text of the first versions has.</summary>
    const string Former = "UseFormerLineSpacing=true AddParaTableSpacing=false AddParaTableSpacingAtStart=false AddParaSpacingToTableCells=false AddParaLineSpacingToTableCells=false AddExternalLeading=false UseFormerTextWrapping=true";

    static string ListStyle(string name, string level) => $"<text:list-style style:name=\"{name}\">{level}</text:list-style>";

    /// <summary>Boxes around list items and paragraphs with first lines, in the files of today and in those that knew nothing of either.</summary>
    void ListsInBoxes()
    {
        var newer = ListStyle("L", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1.2cm", "-0.6cm", stop: "1.5cm")));
        var inwards = ListStyle("L", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("0.6cm", "0.5cm", stop: "2.5cm")));
        var older = ListStyle("L", Level(1, "text:space-before=\"0.4cm\" text:min-label-width=\"1cm\" text:min-label-distance=\"0.2cm\"", ""));
        var body = P("aa") + Items("L", P("bb " + Tab + "cc " + Words("mm", 40), "Box") + P("dd", "Box"), P("ee", "Box")) + P("ff " + Words("mm", 40), "Box") + P("gg");
        foreach (var ignores in new[] { "false", "true" })
        {
            foreach (var (what, list) in new[] { ("newer", newer), ("newer, first line in", inwards), ("older", older) })
            {
                foreach (var (how, looks) in new[] { ("", Lined), (", with a margin", Lined + "fo:margin-left=\"1cm\""), (", with a margin and a first line", Lined + "fo:margin-left=\"1cm\" fo:text-indent=\"0.7cm\"") })
                    // Without a margin the newer list's labels touch their texts, one word for a reader.
                    Stand($"items of {what} lists in boxes{how}, first lines ignored: {ignores}", what == "newer" && how.Length == 0 ? "aa, cc, dd, ff, gg" : "aa, 1., bb, cc, dd, 2., ee, ff, gg", Text(body, list + Para("Box", looks), settings: "IgnoreFirstLineIndentInNumbering=" + ignores));
            }
            foreach (var indent in new[] { "0.7cm", "-0.7cm" })
                Stand($"a first line of {indent} in a box, first lines ignored: {ignores}", "aa, bb, cc", Text(P("aa") + P("bb " + Words("mm", 40), "Box") + P("cc"), Para("Box", Lined + $"fo:margin-left=\"1cm\" fo:text-indent=\"{indent}\""), settings: "IgnoreFirstLineIndentInNumbering=" + ignores));
        }
    }

    /// <summary>The distances of paragraphs without lines, boxes that begin pages, and boxes that are one with the paragraph above.</summary>
    void BoxedApart()
    {
        static string Of(params string[] sides) => string.Join(' ', sides.Select(s => $"fo:padding-{s}=\"0.5cm\""));
        foreach (var sides in new[] { "top", "left", "bottom", "top left", "top bottom", "left bottom", "top left bottom right" })
            Stand("room without lines: " + sides, "aa, bb, cc, dd", Text(P("aa") + P("bb", "Room") + P("cc", "Room") + P("dd"), Para("Room", Of(sides.Split(' ')))));
        Stand("room above a ground alone", "aa, bb, cc", Text(P("aa") + P("bb", "Room") + P("cc"), Para("Room", "fo:background-color=\"#eeeeee\" " + Of("top"))));
        Stand("room above beside a line at the left", "aa, bb, cc", Text(P("aa") + P("bb", "Room") + P("cc"), Para("Room", "fo:border-left=\"1pt solid #ff0000\" " + Of("top"))));

        const string spaced = "fo:margin-top=\"0.5cm\" fo:margin-bottom=\"0.3cm\" ";
        foreach (var (what, settings) in new[] { ("", ""), (", in files that drop it", "AddParaTableSpacingAtStart=false"), (", also in those", "TabOverSpacing=true") })
            Stand("a box that begins a page keeps its distance" + what, "aa, 2:bb, 2:cc, 2:dd", Text(P("aa", "Box") + P("bb", "Next") + P("cc", "Box") + P("dd"), Para("Box", Lined + spaced) + Para("Next", Lined + spaced + "fo:break-before=\"page\""), settings: settings));
        Stand("a table's distance goes no further than its page", "aa, 2:bb, 2:cc", Text($"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-row><table:table-cell>{P("aa")}</table:table-cell></table:table-row></table:table>" + P("bb", "Next") + P("cc"),
            "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\" fo:margin-bottom=\"1cm\"/></style:style>" + Para("Next", spaced + "fo:break-before=\"page\"")));

        foreach (var (first, second) in new[] { ("true", "true"), ("true", "false"), ("false", "true"), ("false", "false") })
            Stand($"borders joined: {first} above, {second} below", "aa, bb, cc, dd", Text(P("aa") + P("bb", "One") + P("cc", "Two") + P("dd"), Para("One", Lined + $"style:join-border=\"{first}\"") + Para("Two", Lined + $"style:join-border=\"{second}\"")));
    }

    /// <summary>What lines beside tables have above and below them, and how high lines are in a text made for a printer that is not there.</summary>
    void LinesBesideTables()
    {
        static string One(string word, string name) => $"<table:table table:name=\"{name}\" table:style-name=\"T\"><table:table-column/><table:table-row><table:table-cell>{P(word)}</table:table-cell></table:table-row></table:table>";
        const string table = "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"10cm\" table:align=\"left\" table:border-model=\"separating\" fo:margin-top=\"0.2cm\" fo:margin-bottom=\"0.2cm\"/></style:style>";
        foreach (var (when, settings) in new[] { ("today", ""), ("once", Former), ("with the lines of once", "UseFormerLineSpacing=true") })
        {
            foreach (var (what, lines) in new[] { ("a share of 150 %", "fo:line-height=\"150%\""), ("a share and a distance", "fo:line-height=\"150%\" fo:margin-top=\"0.4cm\" fo:margin-bottom=\"0.5cm\""), ("room between the lines", "style:line-spacing=\"0.5cm\"") })
                Stand($"lines beside tables, {when}: {what}", "aa, bb, cc, dd, ee", Text(P("aa", "L") + One("bb", "t") + P("cc", "L") + P("dd", "L") + One("ee", "u") + P("ff"), table + Para("L", lines, "fo:font-size=\"20pt\""), settings: settings));
        }
        var body = string.Concat(new[] { 7, 8, 9, 11, 13, 14 }.Select(s => P($"w{s}{Break}v{s}", "S" + s)));
        var sizes = string.Concat(new[] { 7, 8, 9, 11, 13, 14 }.Select(s => Para("S" + s, "", $"fo:font-size=\"{s}pt\"")));
        const string words = "w7, v7, w8, v8, w9, v9, w11, v11, w13, v13, w14, v14";
        Stand("a text made for a printer has lines as high as others where it is not there", words, Text(body, sizes, settings: "PrinterIndependentLayout=disabled UseOldPrinterMetrics=true PrinterSetup=AAAA"));
        Stand("the same where the text names none", words, Text(body, sizes, settings: "PrinterIndependentLayout=disabled UseOldPrinterMetrics=true"));
    }

    /// <summary>First lines that go below a drawing as wide as the text, in the text, in cells and in frames.</summary>
    void PushedLines()
    {
        const string looks = "fo:margin=\"0cm\" fo:padding=\"0cm\" fo:border=\"none\" ";
        var styles = Shape("low", looks + "fo:margin-bottom=\"0.2cm\" style:wrap=\"none\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"center\" style:horizontal-rel=\"paragraph\"", "Frame")
            + Shape("head", looks + "fo:margin-top=\"0.1cm\" style:wrap=\"none\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph-content\" style:horizontal-pos=\"center\" style:horizontal-rel=\"paragraph\"", "Graphics")
            + Shape("in", looks + "style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", "Frame") + Para("L", "fo:margin-top=\"0.5cm\"");
        static string Held(string width) => $"<draw:frame draw:style-name=\"low\" text:anchor-type=\"paragraph\" svg:y=\"0.5cm\" svg:width=\"{width}\" svg:height=\"1cm\"><draw:text-box>{P("ii")}</draw:text-box></draw:frame>";
        const string dot = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
        const string picture = "<draw:frame draw:style-name=\"head\" text:anchor-type=\"paragraph\" svg:y=\"0.4cm\" svg:width=\"6cm\" svg:height=\"1cm\"><draw:image><office:binary-data>" + dot + "</office:binary-data></draw:image></draw:frame>";
        static string Within(string text) => $"bb <draw:frame draw:style-name=\"in\" text:anchor-type=\"as-char\" svg:width=\"6cm\"><draw:text-box fo:min-height=\"0.5cm\">{text}</draw:text-box></draw:frame> cc";
        foreach (var settings in new[] { "AddVerticalFrameOffsets=true", "AddVerticalFrameOffsets=false" })
        {
            Stand("a line below a frame as wide as the text, " + settings, "aa, ii, cc, dd", Text(P("aa") + P(Held("17cm") + "cc", "L") + P("dd"), styles, Shape("Frame", ""), settings: settings));
            Stand("the same in a cell, " + settings, "aa, ii, cc, dd", Text($"<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell>{P("aa") + P(Held("16cm") + "cc", "L")}</table:table-cell></table:table-row></table:table>" + P("dd"), styles, Shape("Frame", ""), settings: settings));
            Stand("the same in a frame, " + settings, "aa, bb, dd, cc, ee, ff", Text(P("aa") + P(Within(P(Held("6cm").Replace("ii", "dd") + "ee", "L"))) + P("ff"), styles, Shape("Frame", ""), settings: settings));
            Stand("words below a picture in a frame, " + settings, "aa, bb, cc, dd, ee", Text(P("aa") + P(Within(P(picture + "dd", "L"))) + P("ee"), styles, Shape("Frame", "") + Shape("Graphics", ""), settings: settings));
        }
    }

    /// <summary>How wide columns are, and what goes on in one of another width.</summary>
    void ColumnWidths()
    {
        static string Style(string columns, string more = "") => $"<style:style style:name=\"Some\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"{(more.Length > 0 ? "true" : "false")}\"><style:columns {columns}</style:columns></style:section-properties></style:style>";
        static string One(string width, string start = "0cm", string end = "0cm") => $"<style:column style:rel-width=\"{width}*\" fo:start-indent=\"{start}\" fo:end-indent=\"{end}\"/>";
        static string Section(string text) => $"<text:section text:style-name=\"Some\" text:name=\"s\">{text}</text:section>";
        var texts = P("aa " + Words("mm", 4) + " bb") + P("cc " + Words("mm", 4) + " dd") + P("ee " + Words("mm", 4) + " ff");
        Stand("columns with a gap are alike whatever else they say", "aa, bb, cc, dd, ee, ff", Text(Section(texts), Style("fo:column-count=\"3\" fo:column-gap=\"0.6cm\">" + One("30000") + One("20000") + One("15535"))));
        Stand("also where the gap is none", "aa, bb, cc, dd, ee, ff", Text(Section(texts), Style("fo:column-count=\"3\" fo:column-gap=\"0cm\">" + One("30000", end: "0.2cm") + One("20000", "0.1cm", "0.2cm") + One("15535", "0.1cm"))));
        // The line just fits, or lacks a twentieth of a point.
        foreach (var width in new[] { "19916", "19917", "19923", "19924" })
            Stand("a line in a column of the share " + width, "officers, him, yy, bb", Text(Section(P("officers in town was on to him " + Words("xx", 6) + " yy")) + P("bb"), Style("fo:column-count=\"2\">" + One(width) + One((65535 - int.Parse(width, System.Globalization.CultureInfo.InvariantCulture)).ToString(System.Globalization.CultureInfo.InvariantCulture)))));
        // Two lines go on where they break in the wide column, not in the narrow one.
        const string low = "<style:page-layout style:name=\"low\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"12cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\"/></style:page-layout>";
        foreach (var (what, count, room) in new[] { ("goes on whole", 30, 4), ("gives its last lines", 40, 7), ("gives two lines", 40, 5) })
            Stand($"a paragraph of a narrow column {what} in a wide one", "aa, bb, cc", Text(Section(string.Concat(Enumerable.Repeat(P(""), 15 - room)) + P("ii", "Tight") + P("aa " + Words("mmm", count) + " bb", "Kept") + P("cc")), Style("fo:column-count=\"2\">" + One("4000") + One("13000"), "whole") + Para("Kept", "fo:orphans=\"2\" fo:widows=\"2\"") + Para("Tight", "") + low,
                masters: "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"low\"/></office:master-styles>"));
    }

    /// <summary>Levels a list's style does not describe.</summary>
    void LevelsUnsaid()
    {
        static string Deep(string style) => Items(style, P("aa") + Items("", P("bb") + Items("", P("cc"), P("dd"))), P("ee"));
        var newer = Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1.2cm", "-0.6cm", stop: "1.2cm"), ")");
        Stand("levels a list says nothing of have numbers", "1), aa, bb, cc, 2., dd, 2), ee", Text(Deep("L"), ListStyle("L", newer)));
        Stand("also those above the one it describes", "1., aa, 1), bb, cc, dd, 2., ee", Text(Deep("L"), ListStyle("L", newer.Replace("text:level=\"1\"", "text:level=\"2\""))));
        Stand("and all of a list that says nothing", "1., aa, bb, cc, dd, 2., ee", Text(Deep("L"), ListStyle("L", "")));
    }

    /// <summary>The words on the pages of a text, a line each paragraph.</summary>
    string Said(string file)
    {
        var path = Path.Combine(at, "said.fodt");
        System.IO.File.WriteAllText(path, file);
        return string.Concat(Pieces(DocxConverter.ToScenes(path), 1).Select(p => p.Text));
    }

    /// <summary>What references show (measured with LibreOffice 26.8, each case alone).</summary>
    void References()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        // What is wrong with a reference is said in the language of the computer's user.
        var before = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
        try
        {
            Referred();
        }
        finally
        {
            CultureInfo.CurrentCulture = before;
        }
    }

    void Referred()
    {
        static string Refer(string kind, string? format, string name) => $"[<text:{kind} text:ref-name=\"{name}\"{(format == null ? "" : $" text:reference-format=\"{format}\"")}>old</text:{kind}>]";
        static string Marked(string name, string text) => $"<text:reference-mark-start text:name=\"{name}\"/>{text}<text:reference-mark-end text:name=\"{name}\"/>";
        string Shown(string file) => string.Concat(Regex.Matches(Said(file), @"\[[^\]]*\]").Select(m => m.Value));

        string?[] formats = ["text", "page", "direction", "number", "number-no-superior", "number-all-superior", "chapter", "caption", "value", null];
        foreach (var kind in new[] { "reference-ref", "bookmark-ref", "sequence-ref", "note-ref" })
            Is("a reference to what is not there says so: " + kind, string.Concat(formats.Select(_ => "[Error: Reference source not found]")), Shown(Text(string.Concat(formats.Select(f => P(Refer(kind, f, "none")))))));
        Is("references to marks", "[marked][1][below][][][][1][1]", Shown(Text(string.Concat(formats.Where(f => f is not ("chapter" or "value")).Select(f => P(Refer("reference-ref", f, "m")))) + P(Marked("m", "marked")))));
        Is("above, below and in German", "[below][above][unten][oben]", Shown(Text(P(Refer("reference-ref", "direction", "m") + Marked("m", "marked") + Refer("reference-ref", "direction", "m")) + P(S(Refer("reference-ref", "direction", "n") + Marked("n", "marked") + Refer("reference-ref", "direction", "n"), "G")),
            Span("G", "fo:language=\"de\" fo:country=\"DE\""))));

        // Items 1. and 2., in the second a) and b), in that (i) and (ii); then 3.
        const string newer = "text:list-level-position-and-space-mode=\"label-alignment\"";
        static string Kind(string level, string format, string before = "") => level.Replace("style:num-format=\"1\"", $"style:num-format=\"{format}\"{(before.Length > 0 ? $" style:num-prefix=\"{before}\"" : "")}");
        var apart = ListStyle("L", Level(1, newer, Aligned("1cm", "-0.6cm")) + Kind(Level(2, newer, Aligned("2cm", "-0.6cm"), ")"), "a") + Kind(Level(3, newer, Aligned("3cm", "-0.6cm"), ")"), "i", "("));
        static string Numbers(params string[] marks) => P(string.Concat(marks.Select(m => Refer("reference-ref", "number", m) + Refer("reference-ref", "number-no-superior", m) + Refer("reference-ref", "number-all-superior", m))));
        var deep = Items("L", P("x"), P(Marked("m1", "x")) + Items("", P("x"), P(Marked("m2", "x")) + Items("", P("x"), P(Marked("m3", "x")) + Numbers("m3")), Numbers("m3")), Numbers("m2")) + Numbers("m1", "m2", "m3");
        Is("the numbers of items, as far as their reader does not know them", "[(ii)][(ii)][2.b)(ii)]" + "[b)(ii)][(ii)][2.b)(ii)]" + "[2.b)][b)][2.b)]" + "[2][2][2]" + "[2.b)][b)][2.b)]" + "[2.b)(ii)][(ii)][2.b)(ii)]", Shown(Text(deep, apart)));
        var whole = apart.Replace("text:level=\"2\"", "text:level=\"2\" text:display-levels=\"2\"").Replace("text:level=\"3\"", "text:level=\"3\" text:display-levels=\"3\"").Replace("style:num-suffix=\")\"", "style:num-suffix=\".\"").Replace("\"a\"", "\"1\"").Replace("\"i\"", "\"1\"").Replace(" style:num-prefix=\"(\"", "");
        Is("numbers that show those above them", "[2.2.2][2.2.2][2.2.2]" + "[2.2.2][2.2.2][2.2.2]" + "[2.2][2.2][2.2]" + "[2][2][2]" + "[2.2][2.2][2.2]" + "[2.2.2][2.2.2][2.2.2]", Shown(Text(deep, whole)));

        // References to the nearest paragraph of a style.
        static string Style(string format, string name = "Quote me", string more = "") => $"[<loext:style-ref text:reference-format=\"{format}\" text:ref-name=\"{name}\"{more}>old</loext:style-ref>]";
        const string named = "<style:style style:name=\"Quote_20_me\" style:display-name=\"Quote me\" style:family=\"paragraph\"/><style:style style:name=\"Strong\" style:family=\"text\"/>";
        var texts = Style("text") + Style("text", "Strong") + Style("text", "Quote_20_me");
        Is("the nearest paragraph and the nearest letters of a style", "[one two][three][Error: Reference source not found]", Shown(Text(P("one" + Tab + "two", "Quote_20_me") + P("x " + S("three", "Strong")) + P(texts) + P("four", "Quote_20_me"), "", named)));
        const string outline = "<text:outline-style style:name=\"Outline\"><text:outline-level-style text:level=\"1\" style:num-format=\"1\" style:num-prefix=\"Part No. \" style:num-suffix=\": -\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"space\"/></style:list-level-properties></text:outline-level-style></text:outline-style>";
        const string heads = "<style:style style:name=\"Heading_20_1\" style:display-name=\"Heading 1\" style:family=\"paragraph\" style:default-outline-level=\"1\"/>" + outline;
        static string Head(string text) => $"<text:h text:style-name=\"Heading_20_1\" text:outline-level=\"1\">{text}</text:h>";
        const string bare = " loext:reference-hide-non-numerical=\"true\"", last = " loext:reference-from-bottom=\"true\"";
        Is("numbers of headings with and without their words", "[Part No. 1: -][.1:-]", Shown(Text(Head("one") + P(Style("number", "Heading 1") + Style("number", "Heading 1", bare)), "", heads)));
        var top = $"<style:header>{P(Style("text", "Heading 1") + Style("text", "Heading 1", last))}</style:header>";
        Is("headers show the first and the last heading of their page", "[one][one]" + "[one][three]" + "[three][three]", Shown(Text(P("x") + P("x", "Next") + Head("one") + Head("two") + Head("three") + P("x", "Next"), Para("Next", "fo:break-before=\"page\""), heads, top, areas: Areas)));
    }
}

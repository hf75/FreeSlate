using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// Where pages and columns begin in <see cref="OdfPlaceSteps"/>, and what stands above what they begin with; how high rows are and the empty line behind a last
/// break; the letters of labels; words of cells on slides, turned drawings in a line, and frames that belong to a page.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    const string Dot = "<draw:image><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==</office:binary-data></draw:image>";

    /// <summary>What of the distance above a paragraph counts where it begins a page, by how it does so and by what the file says of such distances.</summary>
    void TopsOfPages()
    {
        static string Section(string text) => $"<text:section text:name=\"s\">{text}</text:section>";
        var looks = Para("Above", "fo:margin-bottom=\"8pt\"") + Para("Ending", "fo:margin-bottom=\"8pt\" fo:break-after=\"page\"") + Para("Own", "fo:margin-top=\"20pt\" fo:break-before=\"page\"") + Para("Apart", "fo:margin-top=\"20pt\"")
            + Para("Styled", "fo:margin-top=\"20pt\"", more: "style:master-page-name=\"Standard\"");
        foreach (var (where, settings) in new[]
        {
            ("", ""), (" in a text of Word 2013", "TabOverSpacing=true"), (" in an older text of Word", "TabOverSpacing=true TabOverMargin=true"),
            (" in a text of Word 2013 where the wider distance counts", "TabOverSpacing=true AddParaTableSpacing=false"), (" in an older text of Word where the wider distance counts", "TabOverSpacing=true TabOverMargin=true AddParaTableSpacing=false"),
            (" where nothing counts at the top", "AddParaTableSpacingAtStart=false"),
        })
        {
            Stand("a paragraph that begins a page" + where, "2:bb", Text(P("aa", "Above") + P("bb", "Own"), looks, settings: settings));
            Stand("a paragraph behind one that ends a page" + where, "2:bb", Text(P("aa", "Ending") + P("bb", "Apart"), looks, settings: settings));
            Stand("a paragraph that names its page's style" + where, "2:bb", Text(P("aa", "Above") + P("bb", "Styled"), looks, settings: settings));
            Stand("a section that begins a page" + where, "2:bb, 2:cc", Text(P("aa", "Above") + Section(P("bb", "Own")) + P("cc"), looks, settings: settings));
            Stand("a paragraph in a section that begins a page" + where, "2:bb, 2:cc", Text(Section(P("aa", "Above") + P("bb", "Own")) + P("cc"), looks, settings: settings));
        }
    }

    /// <summary>Numbers that pages begin with, zero among them, and how numbers go on that count with signs of their own.</summary>
    void NumbersOfPages()
    {
        const string shown = " <text:page-number text:select-page=\"current\">9</text:page-number>";
        foreach (var from in new[] { "0", "7", "auto" })
            Stand($"a paragraph whose page has the number {from}", $"aa, 1, 2:bb, 2:{(from == "auto" ? "2" : from)}", Text(P("aa" + shown) + P("bb" + shown, "From"), Para("From", $"style:page-number=\"{from}\"", more: "style:master-page-name=\"Standard\"")));
        Stand("a table whose page has the number 0", "aa, 1, 2:cc, 2:bb, 2:2", Text(P("aa" + shown) + $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-row><table:table-cell>{P("cc")}</table:table-cell></table:table-row></table:table>" + P("bb" + shown),
            "<style:style style:name=\"T\" style:family=\"table\" style:master-page-name=\"Standard\"><style:table-properties style:page-number=\"0\"/></style:style>"));
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        var list = ListStyle("L", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("2cm", "-2cm")).Replace("style:num-format=\"1\"", "style:num-format=\"一, 二, 三, ...\""));
        Is("numbers as 一, 二, 三, ... behind the tenth", "十. 十一. 十二.", string.Join(' ', Regex.Matches(Said(Text(Items("L", [.. Enumerable.Range(1, 12).Select(i => P("a" + i))]), list)), "[一二三四五六七八九十]+\\.").Skip(9).Select(m => m.Value)));

        // The data of a picture in a flat file whose last signs, which only fill them up, are missing.
        string Drawn(string picture)
        {
            var path = Path.Combine(at, "bare.fodt");
            System.IO.File.WriteAllText(path, Text(P($"aa<draw:frame draw:style-name=\"In\" text:anchor-type=\"as-char\" svg:width=\"3cm\" svg:height=\"2cm\">{picture}</draw:frame>"), Shape("In", Bare, "Graphics")), new UTF8Encoding(false));
            return string.Join(' ', DocxConverter.ToScenes(path)[0].Items.SelectMany(All).Select(i => i.GetType().Name));
        }
        static IEnumerable<SceneItem> All(SceneItem item) => item is IHoldsItems holder ? holder.Items.SelectMany(All) : [item];
        Is("a picture whose data lack their last signs", Drawn(Dot), Drawn(Dot.Replace("==", "")));
        Is("and one whose data are none", true, Drawn(Dot) != Drawn(Dot.Replace("==", "").Replace("iVBOR", "")));
    }

    /// <summary>Elements among letters whose names no program knows: their words belong to the text.</summary>
    void NamesOfOthers()
    {
        var said = P("aa <x:one>bb</x:one> cc") + P("dd <text:span><x:one>ee <x:two>ff</x:two></x:one> gg</text:span> hh") + P("ii <x:one>jj<text:tab/>kk</x:one> ll <x:one office:process-content=\"false\">mm</x:one>");
        static string Named(string file) => file.Replace("<office:document ", "<office:document xmlns:x=\"urn:example:x\" ");
        const string words = "aa, bb, cc, dd, ee, ff, gg, hh, ii, jj, kk, ll, mm";
        Stand("words in elements of other names", words, Named(Text(said)));
        Stand("words of slides in elements of other names", words, Named(Drawing($"<draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"15cm\" svg:height=\"5cm\"><draw:text-box>{said}</draw:text-box></draw:frame>")));
        // The name of a font may say which of its features are wanted.
        var wide = Span("W", "fo:font-family=\"'Courier New:liga=0&amp;kern'\"") + Shape("s", "", "standard");
        Stand("letters of a font that is named with its features", "aa, iiii, bb", Text(P("aa " + S("iiii", "W") + " bb"), wide));
        Stand("letters of slides of a font that is named with its features", "aa, iiii, bb", Drawing(TextBox("s", "svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"15cm\" svg:height=\"5cm\"", P("aa " + S("iiii", "W") + " bb")), wide));
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        // A letter more beside such an element leaves it where it is.
        var (from, to) = (Path.Combine(at, "others.fodt"), Path.Combine(at, "others-changed.fodt"));
        System.IO.File.WriteAllText(from, Named(Text(said)), new UTF8Encoding(false));
        using (var document = WordDocument.Open(from))
        {
            document.Insert(document.Beginning!.Value, 4, "x");
            document.Save(to);
        }
        Is("words beside an element of another name changed", true, System.IO.File.ReadAllText(to).Contains("<x:one>bxb</x:one> cc", StringComparison.Ordinal));
    }

    /// <summary>Breaks of pages and columns about parts of the text with columns of their own.</summary>
    void BreaksOfSections()
    {
        static string Columns(string name, int count) => $"<style:style style:name=\"{name}\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"false\"><style:columns fo:column-count=\"{count}\" fo:column-gap=\"0.5cm\"/></style:section-properties></style:style>";
        static string Section(string style, params string[] text) => $"<text:section text:style-name=\"{style}\" text:name=\"{style}{text.Length}\">{string.Concat(text)}</text:section>";
        var looks = Para("Page", "fo:break-before=\"page\"") + Para("Column", "fo:break-before=\"column\"") + Columns("One", 1) + Columns("Two", 2);
        foreach (var (what, style) in new[] { ("without columns", "One"), ("with columns", "Two") })
        {
            Stand("a page that begins behind a section " + what, "aa, bb, cc, dd, 2:ee, 2:ff", Text(P("aa") + Section(style, P("bb"), P("cc"), P("dd")) + P("ee", "Page") + P("ff"), looks));
            Stand("a page that begins with a section behind one " + what, "aa, bb, cc, dd, 2:ee, 2:ff, 2:gg", Text(P("aa") + Section(style, P("bb"), P("cc"), P("dd")) + Section("Two", P("ee", "Page"), P("ff")) + P("gg"), looks));
            Stand("breaks of columns within a section " + what, "aa, bb, cc, dd, ee", Text(P("aa") + Section(style, P("bb", "Column"), P("cc", "Column"), P("dd")) + P("ee"), looks));
            Stand("a break of columns behind a section " + what, "aa, bb, cc, dd, ee", Text(P("aa") + Section(style, P("bb"), P("cc")) + P("dd", "Column") + P("ee"), looks));
        }
        Stand("a page that begins within a section with columns", "aa, bb, cc, dd, 2:ee, 2:ff, 2:gg, 2:hh", Text(P("aa") + Section("Two", P("bb"), P("cc"), P("dd"), P("ee", "Page"), P("ff"), P("gg")) + P("hh"), looks));
        Stand("a break of columns in a text without any", "aa, bb, cc", Text(P("aa") + P("bb", "Column") + P("cc"), looks));
    }

    /// <summary>How high rows are that say it: with their lines and what their cells keep from the text, or without.</summary>
    void HeightsOfRows()
    {
        foreach (var (counted, settings) in new[] { ("", "MinRowHeightInclBorder=false"), (" where that counts too", "MinRowHeightInclBorder=true") })
        {
            foreach (var model in new[] { "collapsing", "separating" })
            {
                foreach (var kind in new[] { "min-row-height", "row-height" })
                {
                    foreach (var line in new[] { "fo:border=\"6pt solid #000000\"", "fo:border-left=\"none\" fo:border-right=\"none\" fo:border-top=\"none\" fo:border-bottom=\"6pt solid #000000\"" })
                    {
                        Stand($"rows with a {kind}, {(line.StartsWith("fo:border=", StringComparison.Ordinal) ? "lines all round" : "lines below")}, {model}{counted}", "aa, bb, cc, dd",
                            Text(P("aa") + $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/>{Row("bb")}{Row("cc")}</table:table>" + P("dd"),
                                $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"10cm\" table:align=\"left\" table:border-model=\"{model}\"/></style:style><style:style style:name=\"R\" style:family=\"table-row\">"
                                + $"<style:table-row-properties style:{kind}=\"40pt\"/></style:style><style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding-left=\"0pt\" fo:padding-right=\"0pt\" fo:padding-top=\"5pt\" fo:padding-bottom=\"3pt\" {line}/></style:style>",
                                settings: settings));
                    }
                }
            }
        }

        static string Row(string text) => $"<table:table-row table:style-name=\"R\"><table:table-cell table:style-name=\"C\">{P(text)}</table:table-cell></table:table-row>";
    }

    /// <summary>Whose letters say how high the empty line behind a paragraph's last break is.</summary>
    void LastLines()
    {
        var looks = Para("Small", "", "fo:font-size=\"8pt\"") + Span("Big", "fo:font-size=\"20pt\"") + Span("Mark", "fo:font-size=\"14pt\"");
        foreach (var (what, settings) in new[] { ("", ""), (" goes by the letters before it", "ApplyTextAttrToEmptyLineAtEndOfParagraph=true"), (" goes by the paragraph's end", "ApplyParagraphMarkFormatToEmptyLineAtEndOfParagraph=true ApplyTextAttrToEmptyLineAtEndOfParagraph=false") })
        {
            foreach (var (marked, mark) in new[] { ("", ""), (", the end with a style of its own", " loext:marker-style-name=\"Mark\"") })
            {
                foreach (var (holding, text) in new[] { ("all in one span", S("bb" + Break, "Big")), ("the break in a span", "bb " + S("dd" + Break, "Big")), ("two breaks behind a span", S("bb", "Big") + Break + Break) })
                    Stand($"the line behind a last break{what}: {holding}{marked}", "aa, bb, cc", Text(P("aa") + P(text, "Small").Replace("<text:p ", $"<text:p{mark} ") + P("cc"), looks, settings: settings));
            }
        }
    }

    /// <summary>Whose letters the labels of lists have: those the level names a common style for, not those it says within itself or an automatic one has.</summary>
    void LettersOfLabels()
    {
        const string big = "fo:font-size=\"30pt\"";
        foreach (var marks in new[] { false, true })
        {
            foreach (var (what, named, within, automatic) in new[]
            {
                ("the level says letters", "", $"<style:text-properties {big}/>", ""), ("the level names a common style", " text:style-name=\"Common\"", "", ""), ("the level names an automatic style", " text:style-name=\"Auto\"", "", Span("Auto", big)),
                ("nothing is said", "", "", ""),
            })
            {
                var level = Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("2cm", "-1cm", stop: "2cm"));
                level = level.Replace("text:level=\"1\"", "text:level=\"1\"" + named).Replace("</style:list-level-properties>", "</style:list-level-properties>" + within);
                Stand($"a label's letters where {what}{(marks ? ", with the looks of the paragraph's end" : "")}", "aa, 1., bb, cc",
                    Text(P("aa") + Items("L", P(S("bb", "Word"), "Standard").Replace("<text:p ", "<text:p loext:marker-style-name=\"Mark\" ")) + P("cc"), ListStyle("L", level) + Span("Word", "fo:font-size=\"14pt\"") + Span("Mark", "fo:font-size=\"20pt\"") + automatic,
                        Span("Common", big), settings: "ApplyParagraphMarkFormatToNumbering=" + (marks ? "true" : "false")));
            }
        }
    }

    /// <summary>Words of cells on slides: what turns them, where they stand then, and what keeps them from the cell's edges.</summary>
    void WordsOfCells()
    {
        var (shapes, looks, words, k) = ("", "", new List<string>(), 0);
        void Cell(string cell = "", string graphic = "", string lines = "", string paragraph = "")
        {
            var (x, y, one, two) = (1 + k % 3 * 7, 1 + k / 3 * 4, $"a{k}", $"b{k}");
            looks += Para("P" + k, paragraph, "fo:font-size=\"12pt\"", null) + $"<style:style style:name=\"C{k}\" style:family=\"table-cell\"><style:table-cell-properties {cell}/><loext:graphic-properties {graphic}/><style:paragraph-properties {lines}/></style:style>";
            shapes += $"<draw:frame svg:x=\"{x}cm\" svg:y=\"{y}cm\" svg:width=\"5cm\" svg:height=\"3cm\"><table:table><table:table-column table:style-name=\"co\"/><table:table-row table:style-name=\"ro\"><table:table-cell table:style-name=\"C{k}\">"
                + $"{P(one, "P" + k)}{P(two, "P" + k)}</table:table-cell></table:table-row></table:table></draw:frame>";
            words.AddRange([one, two]);
            k++;
        }
        void Now(string what)
        {
            Stand(what, string.Join(", ", words), Drawing(shapes, looks + "<style:style style:name=\"co\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"5cm\"/></style:style><style:style style:name=\"ro\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"3cm\"/></style:style>"));
            (shapes, looks, k) = ("", "", 0);
            words.Clear();
        }
        const string room = "fo:padding-top=\"0.2cm\" fo:padding-left=\"0.3cm\" fo:padding-right=\"0.1cm\" fo:padding-bottom=\"0.4cm\"";
        Cell(room);
        Cell("fo:padding=\"0.5cm\"", room);
        Cell("fo:padding-left=\"1cm\"");
        Cell("style:vertical-align=\"bottom\"");
        Cell("style:vertical-align=\"bottom\"", "draw:textarea-vertical-align=\"top\"");
        Cell(lines: "style:font-independent-line-spacing=\"true\"");
        Cell(paragraph: "style:font-independent-line-spacing=\"true\"");
        Cell("style:writing-mode=\"tb-rl\"");
        Now("the room and the lines of cells on slides");
        // Beside a cell with an angle LibreOffice shows such words upright: hence a file of its own.
        Cell(lines: "style:writing-mode=\"tb-rl\"");
        Now("words of cells on slides turned by the direction of their paragraphs");
        foreach (var angle in new[] { "90", "270" })
        {
            Cell($"style:rotation-angle=\"{angle}\"", room);
            foreach (var side in new[] { "left", "center", "right" })
                Cell($"style:rotation-angle=\"{angle}\"", $"draw:textarea-vertical-align=\"middle\" draw:textarea-horizontal-align=\"{side}\"");
            foreach (var side in new[] { "center", "end" })
                Cell($"style:rotation-angle=\"{angle}\"", paragraph: $"fo:text-align=\"{side}\"");
        }
        Now("turned words of cells on slides");
    }

    /// <summary>Turned shapes and pictures that stand in a line as large as they are when turned, and frames that belong to a page and say that they count from a paragraph.</summary>
    void TurnedInLines()
    {
        foreach (var angle in new[] { 30, 90, 135 })
        {
            var place = $"text:anchor-type=\"as-char\" svg:width=\"3cm\" svg:height=\"1.2cm\" draw:transform=\"rotate ({(-Math.PI * angle / 180).ToString("0.#####", System.Globalization.CultureInfo.InvariantCulture)}) translate (0cm 0cm)\"";
            const string line = "style:vertical-pos=\"top\" style:vertical-rel=\"baseline\" draw:stroke=\"none\" fo:margin-left=\"0.5cm\" fo:margin-right=\"1cm\" fo:margin-top=\"0.2cm\" fo:margin-bottom=\"0.3cm\"";
            Stand($"a shape turned by {angle} degrees in a line", "aa, bb, cc, dd", Text(P("aa") + P("bb " + Custom("Turned", place, "") + " cc") + P("dd"), Shape("Turned", line)));
            Stand($"a picture turned by {angle} degrees in a line", "aa, bb, cc, dd", Text(P("aa") + P("bb " + $"<draw:frame draw:style-name=\"Turned\" {place}>{Dot}</draw:frame>" + " cc") + P("dd"), Shape("Turned", line, "Graphics")));
        }
        foreach (var (across, down) in new[]
        {
            ("page", "page"), ("page-content", "page-content"), ("paragraph", "page"), ("char", "page"), ("paragraph-content", "page"), ("paragraph-start-margin", "page"), ("paragraph-end-margin", "page"), ("page", "paragraph"), ("page", "paragraph-content"), ("page", "char"),
        })
        {
            foreach (var parent in new[] { "Frame", null })
            {
                Stand($"a frame of a page {across} across and {down} down{(parent == null ? ", drawn" : "")}", "aa, ff", Text(TextBox("On", "text:anchor-type=\"page\" text:anchor-page-number=\"1\" svg:width=\"1.5cm\" svg:height=\"1.5cm\" svg:x=\"0.3cm\" svg:y=\"5cm\"", P("ff")) + P("aa"),
                    Shape("On", $"draw:stroke=\"none\" draw:fill=\"none\" style:wrap=\"run-through\" {Bare} fo:margin=\"0cm\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"{across}\" style:vertical-pos=\"from-top\" style:vertical-rel=\"{down}\"", parent)));
            }
        }
    }
}

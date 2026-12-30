using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

public sealed partial class OdsPageSteps
{
    /// <summary>The filled rectangles of a page, which its lines are made of.</summary>
    static IEnumerable<RectItem> Strokes(List<SceneItem> items) => items.SelectMany(item => item is RectItem stroke ? [stroke] : item is IHoldsItems held ? Strokes(held.Items) : []);

    /// <summary>What lies along an edge: strokes across it from one place to another, and how long the first dashes and the gaps behind them are.</summary>
    static string Along(IEnumerable<RectItem> strokes, double edge, double from, double to, bool upright = false)
    {
        var lines = strokes.Select(s => upright ? (Across: s.X, Thick: s.Width, From: s.Y, Long: s.Height, s.Color) : (Across: s.Y, Thick: s.Height, From: s.X, Long: s.Width, s.Color))
            .Where(s => Math.Abs(s.Across + s.Thick / 2 - edge) < 3 && s.From < to - 1 && s.From + s.Long > from + 1 && s.Thick < 5).OrderBy(s => s.From)
            .GroupBy(s => (Math.Round(s.Across - edge, 1), Math.Round(s.Across + s.Thick - edge, 1), s.Color)).OrderBy(g => g.Key);
        return string.Join(" + ", lines.Select(line =>
        {
            var dashes = line.ToList();
            var lengths = string.Join(' ', dashes.Take(4).SelectMany((d, i) => i + 1 < dashes.Count ? new[] { d.Long, dashes[i + 1].From - d.From - d.Long } : [d.Long]).Select(l => l.ToString("0.0", CultureInfo.InvariantCulture)));
            var color = line.Key.Color.ToHex() is var ink && ink == "#000000" ? "" : " " + ink;
            return string.Create(CultureInfo.InvariantCulture, $"{line.Key.Item1:0.0} to {line.Key.Item2:0.0}{color}{(dashes.Count > 1 ? $" [{lengths}]" : "")}");
        }));
    }

    /// <summary>Lines of cells are as wide as the file says and lie half in one cell and half in the other; the wider one of two neighbors' lines prints.</summary>
    void Lines()
    {
        (string Name, string Line, string Wanted)[] kinds =
        [
            ("a hair", "0.05pt solid #000000", "-0.1 to 0.1"), ("0.74 points", "0.74pt solid #000000", "-0.4 to 0.3"), ("2.5 points", "2.5pt solid #ff0000", "-1.2 to 1.3 #ff0000"), ("dotted", "1.5pt dotted #000000", "-0.8 to 0.7 [0.5 1.0 0.5 1.0 0.5 1.0 0.5 1.0]"), ("dashed", "1.5pt dashed #000000", "-0.8 to 0.7 [7.3 2.5 8.0 2.5 8.0 2.5 8.0 2.5]"),
            ("finely dashed", "0.75pt fine-dashed #000000", "-0.4 to 0.3 [2.6 1.0 3.0 1.0 3.0 1.0 3.0 1.0]"), ("dash and dot", "2.5pt dash-dot #000000", "-1.2 to 1.3 [6.7 2.5 2.5 2.5 8.0 2.5 2.5 2.5]"), ("dash, dot and dot", "0.75pt dash-dot-dot #000000", "-0.4 to 0.3 [7.6 2.5 2.5 2.5 2.5 2.5 8.0 2.5]"), ("double", "3pt double #000000", "-1.5 to -0.5 + 0.4 to 1.4"), ("two thin ones", "3pt double-thin #000000", "-1.5 to -1.0 + 1.0 to 1.5"),
            ("double as said", "3pt double #000000\" s:border-line-width-bottom=\"0.5pt 1pt 1.5pt", "-1.5 to -1.0 + -0.1 to 1.4"),
        ];
        var styles = Column("c", "3cm") + Height("r", "0.8cm") + string.Concat(kinds.Select((k, i) => Look($"L{i}", $"f:border-bottom=\"{k.Line}\"")));
        var file = Flat(Table(string.Concat(kinds.Select((k, i) => Row("r", Text(k.Name, $"L{i}"), Text("beside")) + Row("r", Text("below")))), Default(2, "c")), styles);
        using (var book = Opened(file))
        {
            var strokes = Strokes(book.Pages()[0].Items).ToList();
            foreach (var ((name, _, wanted), i) in kinds.Select((k, i) => (k, i)))
                Is("line under a cell: " + name, wanted, Along(strokes, 56.69 + (2 * i + 1) * 22.68, 56.69, 56.69 + 85));
            // On the screen, and in Excel's files, lines are Excel's.
            Is("the same line for this engine's users", "Medium", book.Sheets[0].Style(4, 0).Border.Bottom.Style.ToString());
        }
        (string Left, string Right, string Wanted)[] pairs =
        [
            ("0.75pt solid #ff0000", "2pt solid #0000ff", "-1.0 to 1.1 #0000ff"), ("2pt solid #ff0000", "0.75pt solid #0000ff", "-1.0 to 1.1 #ff0000"), ("1pt solid #ff0000", "1pt solid #0000ff", "-0.5 to 0.5 #0000ff"), ("1.5pt double #ff0000", "1.5pt solid #0000ff", "-0.7 to -0.3 #ff0000 + 0.2 to 0.7 #ff0000"), ("1pt solid #ff0000", "none", "-0.5 to 0.5 #ff0000"), ("none", "1pt solid #0000ff", "-0.5 to 0.5 #0000ff"),
            ("1pt dashed #ff0000", "1pt solid #0000ff", "-0.5 to 0.5 #0000ff"),
        ];
        file = Flat(Table(string.Concat(pairs.Select((_, i) => Row("r", Text("a", $"A{i}"), Text("b", $"B{i}")) + Row("r", Text("-")))), Default(2, "c")),
            Column("c", "3cm") + Height("r", "0.8cm") + string.Concat(pairs.Select((p, i) => Look($"A{i}", $"f:border-right=\"{p.Left}\"") + Look($"B{i}", $"f:border-left=\"{p.Right}\""))));
        using (var book = Opened(file))
        {
            var strokes = Strokes(book.Pages()[0].Items).ToList();
            foreach (var ((left, right, wanted), i) in pairs.Select((p, i) => (p, i)))
                Is($"line between {left} and {right}", wanted, Along(strokes, 56.69 + 85.04, 56.69 + 2 * i * 22.68, 56.69 + (2 * i + 1) * 22.68, upright: true));
        }
    }

    /// <summary>White space in cells stands as it is written in files of other programs; Excel reads its own as the standard says.</summary>
    void Blanks()
    {
        const string cells = "<t:table-cell o:value-type=\"string\"><x:p>a   b</x:p></t:table-cell><t:table-cell o:value-type=\"string\"><x:p>  c d </x:p><x:p>e\n  f</x:p></t:table-cell>"
            + "<t:table-cell o:value-type=\"string\"><x:p>g<x:s x:c=\"2\"/>h<x:tab/>i</x:p></t:table-cell><t:table-cell o:value-type=\"string\"><o:annotation><x:p>j   k</x:p></o:annotation><x:p>l</x:p></t:table-cell>";
        foreach (var (generator, wanted) in new[] { ("Other/1.0", "a   b|  c d \ne\n  f|g  h\ti|j k"), ("MicrosoftOffice/16.0 MicrosoftExcel", "a b|c d\ne f|g  h\ti|j k") })
        {
            using var book = Opened(Flat(Table($"<t:table-row>{cells}</t:table-row>", Default(4)), generator: generator));
            Is("white space in a file by " + generator, wanted, string.Join('|', Enumerable.Range(0, 3).Select(c => book.Sheets[0][0, c].ToString()).Append(book.Sheets[0].Note(0, 3)?.Text)));
        }
    }

    /// <summary>Shapes stand where the file says, exactly, whether they go with cells or not; controls look as LibreOffice prints them until they are changed.</summary>
    void Drawings()
    {
        var sizes = Column("c", "2.258cm") + Height("r", "0.47cm") + Height("flat", "0.2cm")
            + "<s:style s:name=\"g\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"none\" d:fill=\"none\" f:padding=\"0cm\" d:textarea-vertical-align=\"top\" d:textarea-horizontal-align=\"left\" d:auto-grow-height=\"false\"/><s:text-properties f:font-size=\"8pt\"/></s:style>"
            + "<s:style s:name=\"gb\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"none\" d:fill=\"none\" f:padding=\"0cm\" d:textarea-vertical-align=\"bottom\" d:textarea-horizontal-align=\"left\" d:auto-grow-height=\"false\"/><s:text-properties f:font-size=\"8pt\"/></s:style>";
        static string Box(string name, double x, double y, double w, double h, string more = "", string style = "g") =>
            string.Create(CultureInfo.InvariantCulture, $"<d:rect d:style-name=\"{style}\" v:x=\"{x}cm\" v:y=\"{y}cm\" v:width=\"{w}cm\" v:height=\"{h}cm\" {more}><x:p>{name}</x:p></d:rect>");
        // One that goes with no cell, one that begins in a cell and has the size it says, two that reach from cell to cell, one of them over rows that are hidden.
        const string hidden = "<t:table-row t:style-name=\"r\" t:visibility=\"collapse\" t:number-rows-repeated=\"3\"><t:table-cell/></t:table-row>";
        var rows = Row("r", Text("one")) + Row("flat", Text("")) + Row("r", $"<t:table-cell>{Box("in a cell", 0.3, 0.1, 3, 1.5) + Box("its foot", 0.3, 0.1, 3, 1.5, style: "gb")}</t:table-cell>") + Row("r", Text("four"))
            + Row("r", "<t:table-cell/>", $"<t:table-cell>{Box("to a cell", 0.1, 0.1, 4, 3, "t:end-cell-address=\"S.D11\" t:end-x=\"0.5cm\" t:end-y=\"0.2cm\"") + Box("its end", 0.1, 0.1, 4, 3, "t:end-cell-address=\"S.D11\" t:end-x=\"0.5cm\" t:end-y=\"0.2cm\"", "gb")}</t:table-cell>")
            + Row("r", Text("six")) + hidden + Row("r", Text("ten")) + Row("r", Text("eleven")) + Row("r", Text("twelve"));
        Prints("shapes on paper", Flat(Table($"<t:shapes>{Box("free", 9.37, 1.13, 3, 1) + Box("lower", 9.37, 7.77, 3, 1, style: "gb")}</t:shapes>" + Default(8, "c") + rows, ""), sizes), "one@57.7 66.9;in@65.2 89.2;a@77.5 89.2;cell@85.8 89.2;four@57.7 99.1;free@322.3 99.4;to@123.5 115.8;a@135.8 115.8;cell@144.1 115.8;its@65.2 118.4;foot@79.5 118.4;six@57.7 125.7;ten@57.7 139.0;its@123.5 145.2;end@137.8 145.2;eleven@57.7 152.3;twelve@57.7 165.6;lower@322.3 302.7");
        Prints("shapes on paper at 60 percent", Flat(Table($"<t:shapes>{Box("free", 9.37, 1.13, 3, 1) + Box("lower", 9.37, 7.77, 3, 1, style: "gb")}</t:shapes>" + Default(8, "c") + rows, ""), sizes, "s:scale-to=\"60%\""), "one@57.3 62.8;in@61.8 76.2;a@69.2 76.2;cell@74.1 76.2;four@57.3 82.1;free@216.1 82.3;to@96.8 92.1;a@104.2 92.1;cell@109.1 92.1;its@61.8 93.7;foot@70.4 93.7;six@57.3 98.1;ten@57.3 106.0;its@96.8 109.8;end@105.4 109.8;eleven@57.3 114.0;twelve@57.3 122.0;lower@216.1 204.3");
        // What lies beneath the cells comes first, whatever its place among the others.
        using (var book = Opened(Flat(Table($"<t:shapes>{Box("over", 1, 1, 3, 1, "d:z-index=\"0\"") + Box("under", 1, 1, 3, 1, "d:z-index=\"1\" t:table-background=\"true\"")}</t:shapes>" + Default(8, "c") + Row("r", Text("a")), ""), sizes)))
            Is("a shape in the background", "a under over", string.Join(' ', Texts(book.Pages()[0].Items).Select(t => t.Text)));
        // Lines and groups are as large as the file says less what of them lies over hidden rows, wherever it says they end; so they are written, too.
        const string ends = "t:end-cell-address=\"S.D11\" t:end-x=\"0.5cm\" t:end-y=\"0.2cm\"";
        using (var book = Opened(Flat(Table(Default(8, "c") + Row("r", Text("one")) + Row("r", $"<t:table-cell><d:line d:style-name=\"g\" v:x1=\"0.1cm\" v:y1=\"0.1cm\" v:x2=\"2.1cm\" v:y2=\"3.1cm\" {ends}/><d:g {ends}>{Box("", 0.1, 0.1, 1, 1) + Box("", 1.1, 2.1, 1, 1)}</d:g></t:table-cell>")
            + Row("r", Text("three")) + hidden + string.Concat(Enumerable.Repeat(Row("r", Text("more")), 8)), ""), sizes)))
        {
            static string Sizes(Worksheet sheet) => string.Join("; ", sheet.Drawings.Select(d => string.Create(CultureInfo.InvariantCulture, $"{d.Width:0} x {d.Height:0}")));
            Is("lines and groups over hidden rows", "57 x 45; 57 x 45", Sizes(book.Sheets[0]));
            using (var other = Opened(book.ToArray(WorkbookFormat.OpenXml)))
            using (var again = Opened(other.ToArray(WorkbookFormat.OpenDocument)))
                Is("the same written anew", Sizes(book.Sheets[0]), Sizes(again.Sheets[0]));
            book.CopySheet(book.Sheets[0], null, null);
            using (var again = Opened(book.ToArray(WorkbookFormat.OpenDocument)))
                Is("the same in a copy of the sheet", Sizes(book.Sheets[0]), Sizes(again.Sheets[1]));
        }

        static string Control(string kind, string name, string more, string inner = "") => $"<form:{kind} form:name=\"{name}\" xml:id=\"{name}\" form:id=\"{name}\" {more}>{inner}</form:{kind}>";
        static string At(string name, double x, double y, double w = 4, double h = 0.8) => string.Create(CultureInfo.InvariantCulture, $"<d:control d:control=\"{name}\" v:x=\"{x}cm\" v:y=\"{y}cm\" v:width=\"{w}cm\" v:height=\"{h}cm\"/>");
        var controls = Control("text", "t1", "form:current-value=\"typed\" form:value=\"\"") + Control("checkbox", "b1", "form:label=\"linked\" form:linked-cell=\"S.F1\"") + Control("checkbox", "b2", "form:label=\"not linked\" form:current-state=\"checked\"")
            + Control("listbox", "l1", "form:size=\"4\" form:linked-cell=\"S.F2\"", "<form:option form:label=\"first\"/><form:option form:label=\"second\" form:selected=\"true\"/><form:option form:label=\"third\"/>")
            + Control("fixed-text", "f1", "form:label=\"a label\" form:control-implementation=\"ooo:com.sun.star.form.component.FixedText\"") + Control("button", "p1", "form:label=\"Press\"") + Control("combobox", "c1", "form:current-value=\"chosen\" form:dropdown=\"true\"");
        var file = Flat(Table($"<o:forms><form:form form:name=\"F\">{controls}</form:form></o:forms><t:shapes>{At("t1", 1, 2) + At("b1", 1, 3) + At("b2", 1, 4) + At("l1", 6, 2, 4, 2) + At("f1", 1, 5) + At("p1", 6, 5) + At("c1", 1, 6)}</t:shapes>" + Default(8, "c")
            + Row("r", Text("a"), "<t:table-cell t:number-columns-repeated=\"4\"/>", "<t:table-cell o:value-type=\"boolean\" o:boolean-value=\"true\"/>") + Row("r", "<t:table-cell t:number-columns-repeated=\"5\"/>", Text("third")), ""), sizes);
        Prints("controls on paper", file, "a@57.7 66.9;WAHR@409.0 66.9;third@377.6 80.2;first@228.9 122.0;typed@87.1 128.1;second@228.9 132.6;third@228.9 143.2;linked@96.5 149.3;not@96.5 177.7;linked@110.6 177.7;a@85.0 207.0;label@91.3 207.0;Press@274.3 213.0;chosen@87.1 241.4");
        using (var book = Opened(file))
        {
            // One that is changed is Excel's from then on; saved in between it is still the file's.
            var before = Said(book);
            using (var again = Opened(book.ToArray(WorkbookFormat.OpenDocument)))
                Is("controls saved again", before, Said(again));
            Is("the state of a linked check box", ControlState.On, book.Sheets[0].Controls.First(c => c.Text == "linked").State);
        }
        // Controls that begin in rows or columns that are hidden are not seen, those that reach over them are.
        var unseen = Flat(Table($"<o:forms><form:form form:name=\"F\">{string.Concat(new[] { "here", "gone", "past", "over" }.Select(n => Control("checkbox", n, $"form:label=\"{n}\"")))}</form:form></o:forms>" + Default(1, "c") + Default(1, "c").Replace("<t:table-column", "<t:table-column t:visibility=\"collapse\"") + Default(4, "c")
            + Row("r", Text("a"), $"<t:table-cell>{At("past", 0.1, 0.1)}</t:table-cell>", $"<t:table-cell>{At("here", 0.1, 0.1)}</t:table-cell>") + Row("r", Text("b"), "<t:table-cell/>", $"<t:table-cell>{At("gone", 0.1, 0.1)}</t:table-cell>").Replace("<t:table-row", "<t:table-row t:visibility=\"collapse\"")
            + Row("r", Text("c"), "<t:table-cell/>", "<t:table-cell/>", "<t:table-cell/>", $"<t:table-cell>{At("over", 0.1, 0.1, h: 2)}</t:table-cell>") + hidden + Row("r", Text("d")) + Row("r", Text("e")) + Row("r", Text("f")), ""), sizes);
        using (var book = Opened(unseen))
        {
            Is("controls in hidden rows and columns", "here over", string.Join(' ', Texts(book.Pages()[0].Items).Select(t => t.Text).Where(t => t.Length == 4)));
            Is("the same as this engine's users see them", "gone past", string.Join(' ', book.Sheets[0].Drawings.Where(d => d.Hidden).Select(d => d.Name).Order()));
        }
        // What nobody sees takes its place all the same: as many pages as if it were seen, also with nothing else on the sheet.
        const string gone = "<t:table-row t:visibility=\"collapse\"";
        static string High(string more = "") => $"<t:table-cell><d:rect d:style-name=\"none\" v:x=\"0.2cm\" v:y=\"0cm\" v:width=\"3cm\" v:height=\"33cm\"{more}/></t:table-cell>";
        foreach (var (what, content) in new[]
        {
            ("one that is seen", Row("r", Text("a")) + Row("r", High())),
            ("one that is hidden", Row("r", Text("a")) + Row("r", High(" xmlns:drawooo=\"http://openoffice.org/2010/draw\" drawooo:display=\"none\""))),
            ("one in a hidden row", Row("r", Text("a")) + Row("r", High()).Replace("<t:table-row", gone)),
            ("one in a hidden row and nothing else", Row("r", "<t:table-cell/>") + Row("r", High()).Replace("<t:table-row", gone)),
        })
        {
            using var book = Opened(Flat(Table(content), sizes));
            Is("pages with " + what, 2, book.Pages().Count);
        }
        // A named range with merged cells in it stays a range: tables have none.
        using (var book = Opened(Flat(Table(Row("r", Text("a"), Text("b")) + Row("r", "<t:table-cell t:number-columns-spanned=\"2\" t:number-rows-spanned=\"1\" o:value-type=\"string\"><x:p>c</x:p></t:table-cell>", "<t:covered-table-cell/>") + Row("r", Text("d"), Text("e")), Default(2, "c"))
            + "<t:database-ranges><t:database-range t:name=\"R\" t:target-range-address=\"S.A1:S.B3\"/></t:database-ranges>", sizes)))
            Is("merged cells in a named range", "1 0", $"{book.Sheets[0].MergedRanges.Count} {book.Tables.Count}");
    }

    /// <summary>
    /// Letters of no color of their own print white on a dark ground where LibreOffice lays a cell's text out piece by piece, black in all
    /// other cells; words of links are dark blue, but where their own span says a color.
    /// </summary>
    void LetterColors()
    {
        static string Cell(string look, string paragraphs) => $"<t:table-cell t:style-name=\"{look}\" o:value-type=\"string\">{paragraphs}</t:table-cell>";
        static string Letters(string name, string looks) => $"<s:style s:name=\"{name}\" s:family=\"text\"><s:text-properties {looks}/></s:style>";
        const string dark = "f:background-color=\"#000080\"", link = "<x:a xmlns:xlink=\"http://www.w3.org/1999/xlink\" xlink:type=\"simple\" xlink:href=\"https://example.org/\">";
        (string What, string Cell, string Paragraph, string Text, string Content, string Wanted)[] cells =
        [
            ("one look", dark, "", "", "<x:p>aa bb</x:p>", "aa:#000000 bb:#000000"), ("two looks", dark, "", "", "<x:p>aa <x:span x:style-name=\"B\">bb</x:span></x:p>", "aa:#ffffff bb:#ffffff"),
            ("two looks on a light ground", "f:background-color=\"#ffff99\"", "", "", "<x:p>aa <x:span x:style-name=\"B\">bb</x:span></x:p>", "aa:#000000 bb:#000000"),
            ("two looks and a color", dark, "", "f:color=\"#000000\"", "<x:p>aa <x:span x:style-name=\"B\">bb</x:span></x:p>", "aa:#000000 bb:#000000"),
            ("two paragraphs", dark, "", "", "<x:p>aa</x:p><x:p>bb</x:p>", "aa:#ffffff bb:#ffffff"), ("two lines", dark + " f:wrap-option=\"wrap\"", "", "", "<x:p>aaaaaaaa bbbbbbbb</x:p>", "aaaaaaaa:#ffffff bbbbbbbb:#ffffff"),
            ("one line that could wrap", dark + " f:wrap-option=\"wrap\"", "", "", "<x:p>aa bb</x:p>", "aa:#000000 bb:#000000"), ("letters of two scripts", dark, "", "", "<x:p>aa \u65e5\u672c</x:p>", "aa:#ffffff \u65e5\u672c:#ffffff"),
            ("letters of one script", dark, "", "", "<x:p>\u65e5\u672c</x:p>", "\u65e5\u672c:#000000"), ("a slant", dark + " s:rotation-angle=\"45\"", "", "", "<x:p>aa</x:p>", "aa:#ffffff"), ("a quarter turn", dark + " s:rotation-angle=\"90\"", "", "", "<x:p>aa</x:p>", "aa:#000000"),
            ("distributed", dark, "f:text-align=\"justify\" css3t:text-justify=\"distribute\" xmlns:css3t=\"http://www.w3.org/TR/css3-text/\"", "", "<x:p>aa bb</x:p>", "aa:#ffffff bb:#ffffff"),
            ("a link", dark, "", "f:color=\"#c00000\"", $"<x:p>{link}aa</x:a></x:p>", "aa:#000080"), ("a link in a text", dark, "", "", $"<x:p>aa {link}bb</x:a></x:p>", "aa:#ffffff bb:#000080"),
            ("a bold link", dark, "", "", $"<x:p><x:span x:style-name=\"B\">{link}aa</x:a></x:span></x:p>", "aa:#000080"), ("a colored link", dark, "", "", $"<x:p><x:span x:style-name=\"C\">{link}aa</x:a></x:span></x:p>", "aa:#ff8000"),
            ("no style at all", dark, "", "", "<x:p>aa <x:span x:style-name=\"\">bb</x:span></x:p>", "aa:#000000 bb:#000000"),
        ];
        var file = Flat(Table(string.Concat(cells.Select((c, i) => Row("r", Cell("L" + i, c.Content)))), Default(1, "c")), Column("c", "2.5cm") + Height("r", "1.2cm") + Letters("B", "f:font-weight=\"bold\"") + Letters("C", "f:color=\"#ff8000\"")
            + string.Concat(cells.Select((c, i) => Look("L" + i, c.Cell + " s:text-align-source=\"fix\"", c.Paragraph, c.Text))));
        static IEnumerable<TextItem> Written(IEnumerable<SceneItem> items) => items.SelectMany(item => item is TextItem text ? [text] : item is IHoldsItems held ? Written(held.Items) : Enumerable.Empty<TextItem>());
        using var book = Opened(file);
        // One cell after the other, whatever pieces its text comes in: every letter with its color.
        var written = new Queue<(char Letter, string Color)>(book.Pages().SelectMany(p => Written(p.Items)).SelectMany(t => t.Text.Where(c => !char.IsWhiteSpace(c)).Select(c => (c, t.Color.ToHex()))));
        foreach (var (what, _, _, _, _, wanted) in cells)
            Is("the color of letters in a cell: " + what, wanted, string.Join(' ', wanted.Split(' ').Select(w => w[..w.IndexOf(':')]).Select(word =>
            {
                var letters = Enumerable.Range(0, Math.Min(word.Length, written.Count)).Select(_ => written.Dequeue()).ToList();
                return string.Concat(letters.Select(l => l.Letter)) + ":" + string.Join('/', letters.Select(l => l.Color).Distinct());
            })));
    }

    /// <summary>Axes of charts are divided and named as LibreOffice has them.</summary>
    void Axes()
    {
        const string letters = "<s:text-properties f:font-size=\"10pt\" f:font-family=\"'Liberation Sans'\"/>", drawn = "<s:graphic-properties d:stroke=\"solid\" v:stroke-color=\"#808080\" d:fill=\"none\"/>";
        const string plain = "x:line-break=\"false\"";
        // A chart of 12 by 8 cm whose plot area is placed by hand (in cm), with its own names and values.
        static string Chart(int at, string kind, string region, string[] names, double[] values, string x = plain, string y = plain, string plot = "")
        {
            static string Style(string name, string words) => $"<s:style s:name=\"{name}\" s:family=\"chart\"><s:chart-properties {words}/>{drawn}{letters}</s:style>";
            const string marks = "c:display-label=\"true\" c:tick-marks-major-inner=\"false\" c:tick-marks-major-outer=\"true\" ";
            var place = region.Split(' ');
            var points = kind == "scatter";
            var data = string.Concat(values.Select((v, i) => string.Create(CultureInfo.InvariantCulture, $"<t:table-row>{Text(i < names.Length ? names[i] : $"n{i}")}{(points ? Value(double.Parse(names[i], CultureInfo.InvariantCulture)) : "")}{Value(v)}</t:table-row>")));
            var last = values.Length + 1;
            var categories = points ? "" : $"<c:categories t:cell-range-address=\"local-table.A2:local-table.A{last}\"/>";
            var series = $"<c:series c:style-name=\"se\" c:class=\"chart:{(kind == "hbar" ? "bar" : kind)}\" c:values-cell-range-address=\"local-table.{(points ? "C" : "B")}2:local-table.{(points ? "C" : "B")}{last}\">{(points ? $"<c:domain t:cell-range-address=\"local-table.B2:local-table.B{last}\"/>" : "")}<c:data-point c:repeated=\"{values.Length}\"/></c:series>";
            return string.Create(CultureInfo.InvariantCulture, $"<d:frame v:x=\"0cm\" v:y=\"{at * 8.5}cm\" v:width=\"12cm\" v:height=\"8cm\"><d:object>") + $"<o:document {Names} o:version=\"1.3\" o:mimetype=\"application/vnd.oasis.opendocument.chart\"><o:automatic-styles>"
                + Style("ch", "") + Style("pl", (kind == "hbar" ? "c:vertical=\"true\" " : "") + plot) + Style("ax", marks + x) + Style("ay", marks + y) + Style("se", "")
                + $"</o:automatic-styles><o:body><o:chart><c:chart v:width=\"12cm\" v:height=\"8cm\" xlink:href=\".\" xlink:type=\"simple\" c:class=\"chart:{(kind == "hbar" ? "bar" : kind)}\" c:style-name=\"ch\">"
                + $"<c:plot-area c:style-name=\"pl\" c:data-source-has-labels=\"both\" v:x=\"0.5cm\" v:y=\"0.5cm\" v:width=\"11cm\" v:height=\"7cm\"><chartooo:coordinate-region v:x=\"{place[0]}cm\" v:y=\"{place[1]}cm\" v:width=\"{place[2]}cm\" v:height=\"{place[3]}cm\"/>"
                + $"<c:axis c:dimension=\"x\" c:name=\"primary-x\" c:style-name=\"ax\">{categories}</c:axis><c:axis c:dimension=\"y\" c:name=\"primary-y\" c:style-name=\"ay\"/>{series}</c:plot-area>"
                + $"<t:table t:name=\"local-table\"><t:table-header-columns><t:table-column/></t:table-header-columns><t:table-columns><t:table-column t:number-columns-repeated=\"{(points ? 2 : 1)}\"/></t:table-columns><t:table-header-rows><t:table-row><t:table-cell/>{(points ? Text("X") : "")}{Text("S")}</t:table-row></t:table-header-rows><t:table-rows>{data}</t:table-rows></t:table>"
                + "</c:chart></o:chart></o:body></o:document></d:object></d:frame>";
        }
        byte[] Sheet(params string[] charts) => Flat(Table($"<t:shapes>{string.Concat(charts)}</t:shapes><t:table-column/>" + Row(null, Text("a")), ""), "", size: string.Create(CultureInfo.InvariantCulture, $"f:page-width=\"17cm\" f:page-height=\"{charts.Length * 8.5 + 5}cm\""));
        static string[] Several(int count, string name) => [.. Enumerable.Range(0, count).Select(i => name + (char)('A' + i))];
        static double[] Rising(int count) => [.. Enumerable.Range(0, count).Select(i => (double)(i % 5 + 1))];

        Labelled("names below columns", Sheet(Chart(0, "bar", "2 0.5 9 5", Several(5, "name "), Rising(5)), Chart(1, "bar", "2 0.5 9 5", Several(8, "a long name "), Rising(8), "x:line-break=\"true\""),
            Chart(2, "bar", "2 0.5 9 5", Several(12, "Name"), Rising(12), plain + " loext:try-staggering-first=\"true\""), Chart(3, "bar", "2 0.5 9 5", Several(6, "name "), Rising(6), plain + " c:label-arrangement=\"stagger-even\""),
            Chart(4, "bar", "2 0.5 9 5", Several(16, "Name"), Rising(16)), Chart(5, "bar", "2 0.5 9 5", Several(12, "Name"), Rising(12), plain + " c:text-overlap=\"true\""), Chart(6, "bar", "2 0.5 9 4", Several(5, "turned "), Rising(5), plain + " s:rotation-angle=\"90\"")), "name A@122.1 228.7;name B@173.1 228.7;name C@223.9 228.7;name D@274.9 228.7;name E@326.2 228.7;0@100.9 216.0;1@100.9 192.4;2@100.9 168.7;3@100.9 145.1;4@100.9 121.5;5@100.9 97.9;6@100.9 74.2;a long@116.0 469.6;name@117.1 480.9;A@126.1 492.1;a long@147.9 469.6;name@149.0 480.9;B@158.0 492.1;a long@179.8 469.6;name@180.9 480.9;C@189.6 492.1;a long@211.7 469.6;name@212.8 480.9;D@221.5 492.1;a long@243.6 469.6;name@244.7 480.9;E@253.6 492.1;a long@275.5 469.6;name@276.6 480.9;F@285.8 492.1;a long@307.4 469.6;name@308.5 480.9;G@316.9 492.1;a long@339.3 469.6;name@340.4 480.9;H@349.0 492.1;0@100.9 456.9;1@100.9 433.3;2@100.9 409.7;3@100.9 386.0;4@100.9 362.4;5@100.9 338.8;6@100.9 315.2;NameA@107.8 721.8;NameB@129.0 710.6;NameC@150.0 721.8;NameD@171.3 710.6;NameE@192.8 721.8;NameF@214.3 710.6;NameG@234.8 721.8;NameH@256.3 710.6;NameI@279.7 721.8;NameJ@299.9 710.6;NameK@320.4 721.8;NameL@342.2 710.6;0@100.9 697.8;1@100.9 674.2;2@100.9 650.6;3@100.9 627.0;4@100.9 603.4;5@100.9 579.7;6@100.9 556.1;name A@117.8 962.8;name B@160.4 951.5;name C@202.6 962.8;name D@245.1 951.5;name E@287.9 962.8;name F@330.7 951.5;0@100.9 938.8;1@100.9 915.2;2@100.9 891.5;3@100.9 867.9;4@100.9 844.3;5@100.9 820.7;6@100.9 797.1;NameA@199.9 1118.2;NameC@222.0 1096.0;NameE@245.0 1073.1;NameG@266.8 1051.3;NameI@292.8 1025.3;NameK@312.6 1005.4;NameM@334.0 984.0;NameO@357.0 961.1;0@100.9 1179.7;1@100.9 1156.1;2@100.9 1132.5;3@100.9 1108.9;4@100.9 1085.2;5@100.9 1061.6;6@100.9 1038.0;NameA@107.8 1433.4;NameB@129.0 1433.4;NameC@150.0 1433.4;NameD@171.3 1433.4;NameE@192.8 1433.4;NameF@214.3 1433.4;NameG@234.8 1433.4;NameH@256.3 1433.4;NameI@279.7 1433.4;NameJ@299.9 1433.4;NameK@320.4 1433.4;NameL@342.2 1433.4;0@100.9 1420.7;1@100.9 1397.1;2@100.9 1373.4;3@100.9 1349.8;4@100.9 1326.2;5@100.9 1302.6;6@100.9 1278.9;turned A@194.7 1457.0;turned B@194.7 1406.0;turned C@194.7 1355.5;turned D@194.7 1304.5;turned E@194.7 1252.9;0@100.9 1633.3;1@100.9 1614.4;2@100.9 1595.5;3@100.9 1576.6;4@100.9 1557.7;5@100.9 1538.8;6@100.9 1519.9");
        Labelled("long names", Sheet(Chart(0, "hbar", "4 0.5 7 6", ["short", "a name that is much longer than its room", "another"], Rising(3)), Chart(1, "hbar", "4 0.5 7 6", ["short", "a name that is much longer than its room", "another"], Rising(3), "x:line-break=\"true\""),
            Chart(2, "bar", "2 0.5 9 5", ["short", "a name that is much longer than its room", "another"], Rising(3), plain + " s:rotation-angle=\"90\""), Chart(3, "bar", "2 0.5 9 4", ["short", "a name that is much longer than its room", "another"], Rising(3), "x:line-break=\"true\" s:rotation-angle=\"90\"")), "short@141.3 216.0;a name that is much lo...@56.8 159.3;another@129.9 102.6;0@167.4 257.0;0,5@191.6 257.0;1@224.1 257.0;1,5@248.3 257.0;2@280.8 257.0;2,5@305.0 257.0;3@337.4 257.0;3,5@361.7 257.0;short@141.3 456.9;a name that is much@75.2 394.6;longer than its room@76.0 405.8;another@129.9 343.5;0@167.4 498.0;0,5@191.6 498.0;1@224.1 498.0;1,5@248.3 498.0;2@280.8 498.0;2,5@305.0 498.0;3@337.4 498.0;3,5@361.7 498.0;short@223.0 461.0;a name that i...@223.0 418.8;another@223.0 302.3;0@100.9 697.4;0,5@92.7 677.2;1@100.9 657.0;1,5@92.7 636.8;2@100.9 616.6;2,5@92.7 596.4;3@100.9 576.2;3,5@92.7 556.1;short@194.7 702.0;a name that is much@189.1 683.1;longer than its room@200.3 682.2;another@194.7 543.3;0@100.9 910.4;0,5@92.7 894.2;1@100.9 878.0;1,5@92.7 861.9;2@100.9 845.7;2,5@92.7 829.5;3@100.9 813.3;3,5@92.7 797.1");
        Labelled("numbers on axes", Sheet(Chart(0, "bar", "2 0.5 9 6", Several(3, "n"), [3, 7, 9]), Chart(1, "bar", "2 0.5 9 6", Several(3, "n"), [95, 97, 103]), Chart(2, "bar", "2 0.5 9 2", Several(3, "n"), [3, 7, 9]), Chart(3, "bar", "2 0.5 9 6", Several(3, "n"), [-4, 12, 30]),
            Chart(4, "bar", "2 0.5 9 6", Several(3, "n"), [10, 50, 90], plain, plain + " c:interval-major=\"20\""), Chart(5, "bar", "2 0.5 9 6", Several(3, "n"), [2, 40, 900], plain, plain + " c:logarithmic=\"true\"")), "nA@149.9 257.0;nB@235.0 257.0;nC@319.8 257.0;0@100.9 244.3;1@100.9 227.3;2@100.9 210.3;3@100.9 193.3;4@100.9 176.3;5@100.9 159.3;6@100.9 142.3;7@100.9 125.3;8@100.9 108.3;9@100.9 91.2;10@95.5 74.2;nA@149.9 498.0;nB@235.0 498.0;nC@319.8 498.0;90@95.5 485.3;92@95.5 461.0;94@95.5 436.7;96@95.5 412.4;98@95.5 388.1;100@90.0 363.8;102@90.0 339.5;104@90.0 315.2;nA@149.9 625.5;nB@235.0 625.5;nC@319.8 625.5;0@100.9 612.8;2@100.9 601.5;4@100.9 590.1;6@100.9 578.8;8@100.9 567.5;10@95.5 556.1;nA@149.9 942.1;nB@235.0 942.1;nC@319.8 942.1;-10@92.2 967.1;-5@97.6 948.2;0@100.9 929.3;5@100.9 910.4;10@95.5 891.5;15@95.5 872.7;20@95.5 853.8;25@95.5 834.9;30@95.5 816.0;35@95.5 797.1;nA@149.9 1220.8;nB@235.0 1220.8;nC@319.8 1220.8;0@100.9 1208.1;20@95.5 1174.1;40@95.5 1140.0;60@95.5 1106.0;80@95.5 1072.0;100@90.0 1038.0;nA@149.9 1461.7;nB@235.0 1461.7;nC@319.8 1461.7;1@100.9 1449.0;10@95.5 1392.3;100@90.0 1335.6;1000@84.6 1278.9");
        Labelled("numbers across", Sheet(Chart(0, "scatter", "2 0.5 9 6", ["1", "4", "8.5"], [3, 7, 9]), Chart(1, "scatter", "2 0.5 5 6", ["1000", "40000", "85000"], [3, 7, 9]), Chart(2, "scatter", "2 0.5 9 6", ["98", "99.5", "101"], [3, 7, 9]),
            Chart(3, "scatter", "2 0.5 9 6", ["7"], [3]), Chart(4, "hbar", "2 0.5 9 6", Several(3, "n"), [1234, 5678, 23456])), "0@110.7 257.0;1@139.0 257.0;2@167.4 257.0;3@195.7 257.0;4@224.1 257.0;5@252.4 257.0;6@280.8 257.0;7@309.1 257.0;8@337.4 257.0;9@365.8 257.0;0@100.9 244.3;1@100.9 227.3;2@100.9 210.3;3@100.9 193.3;4@100.9 176.3;5@100.9 159.3;6@100.9 142.3;7@100.9 125.3;8@100.9 108.3;9@100.9 91.2;10@95.5 74.2;0@233.4 401.9;20000@238.1 397.2;40000@258.2 377.1;60000@278.2 357.1;80000@298.3 337.0;100000@314.5 320.8;0@100.9 485.3;1@100.9 468.2;2@100.9 451.2;3@100.9 434.2;4@100.9 417.2;5@100.9 400.2;6@100.9 383.2;7@100.9 366.2;8@100.9 349.2;9@100.9 332.2;10@95.5 315.2;97,5@103.9 738.9;98@139.9 738.9;98,5@167.7 738.9;99@203.6 738.9;99,5@231.5 738.9;100@264.7 738.9;100,5@292.5 738.9;101@328.5 738.9;101,5@356.3 738.9;0@100.9 726.2;1@100.9 709.2;2@100.9 692.2;3@100.9 675.2;4@100.9 658.2;5@100.9 641.2;6@100.9 624.2;7@100.9 607.1;8@100.9 590.1;9@100.9 573.1;10@95.5 556.1;6@110.7 979.9;7@142.6 979.9;8@174.5 979.9;9@206.3 979.9;10@235.5 979.9;11@267.4 979.9;12@299.3 979.9;13@331.2 979.9;14@363.1 979.9;0@100.9 967.1;0,5@92.7 942.8;1@100.9 918.5;1,5@92.7 894.2;2@100.9 870.0;2,5@92.7 845.7;3@100.9 821.4;3,5@92.7 797.1;nA@94.4 1179.7;nB@94.4 1123.0;nC@93.8 1066.3;0@110.7 1220.8;5000@153.6 1220.8;10000@201.9 1220.8;15000@252.9 1220.8;20000@303.9 1220.8;25000@354.9 1220.8");
        // Their letters are as wide as those of a whole number of the screen's pixels, whatever size they have: 8 points are eleven, 10 are thirteen, 14 are nineteen.
        foreach (var (size, wanted) in new[] { ("8", "Hamburgefonstiv@157.3 215.6;NNNNNNNNNN@160.1 158.9;000000000000@164.6 102.2;0@224.5 255.5;0,5@243.3 255.5;1@269.0 255.5;1,5@287.8 255.5;2@313.6 255.5;2,5@332.4 255.5;3@358.1 255.5;3,5@376.9 255.5"), ("10", "Hamburgefonstiv@146.0 216.0;NNNNNNNNNN@149.3 159.3;000000000000@154.6 102.6;0@224.1 257.0;0,5@242.3 257.0;1@268.6 257.0;1,5@286.8 257.0;2@313.1 257.0;2,5@331.4 257.0;3@357.7 257.0;3,5@375.9 257.0"), ("14", "Hamburgefonstiv@112.0 217.5;NNNNNNNNNN@116.8 160.8;000000000000@124.6 104.1;0@222.8 260.8;0,5@239.1 260.8;1@267.4 260.8;1,5@283.7 260.8;2@311.9 260.8;2,5@328.2 260.8;3@356.4 260.8;3,5@372.8 260.8") })
            Labelled($"names of {size} points", Changed(Sheet(Chart(0, "hbar", "6 0.5 5.5 6", ["Hamburgefonstiv", "NNNNNNNNNN", "000000000000"], Rising(3))), ("fo:font-size=\"10pt\" fo:font-family", $"fo:font-size=\"{size}pt\" fo:font-family")), wanted);
        // How the names stand goes with the chart into other files.
        using (var book = Opened(Sheet(Chart(0, "bar", "2 0.5 9 5", Several(12, "Name"), Rising(12), plain + " loext:try-staggering-first=\"true\""), Chart(1, "bar", "2 0.5 9 5", Several(8, "a long name "), Rising(8), "x:line-break=\"true\""), Chart(2, "bar", "2 0.5 9 5", Several(20, "Name"), Rising(20)))))
        {
            static string Words(Workbook book) => string.Join(' ', Charts(book.Pages()[0].Items).SelectMany(c => Labels(c, 0, 0)).Select(t => t.Text));
            foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.OpenDocument })
                using (var again = Opened(book.ToArray(format)))
                    Is($"names of axes saved as {format}", Words(book), Words(again));
        }
        // LibreOffice divides the axes of a chart whose plot area it places itself before all of their labels have their room; the last number tells by the room it has how it stands.
        foreach (var (name, kind, region, names, times, byHand, byItself) in new[]
        {
            ("columns", "bar", "1 0.36 10.7 2.3", Several(3, "n"), 1, "0 5 10 15", "0 4 8 12"),
            ("columns over turned names", "bar", "1.2 0.36 10.6 1.1", Several(12, "Category "), 1, "0 10 20", "0 6 12"),
            ("columns whose last number has no room", "bar", "1 0.16 10.7 1.3", Several(3, "n"), 1, "0 5 10 15", "0 10"),
            ("bars", "hbar", "7.13 0.5 4.49 5", Several(3, "n"), 1000, "0 5000 10000 15000", "0 2000 4000 6000 8000 10000 12000"),
        })
        {
            static string Numbers(Workbook book) => string.Join(' ', Charts(book.Pages()[0].Items).SelectMany(c => Labels(c, 0, 0)).Select(t => t.Text).Where(t => char.IsDigit(t[0])));
            byte[] Placed(string plot) => Sheet(Chart(0, kind, region, names, [.. names.Select((_, i) => (i % 3) switch { 0 => 3, 1 => 7, _ => 9.65 } * times)], plot: plot));
            using (var book = Opened(Placed("")))
                Is($"{name} in a plot area placed by hand", byHand, Numbers(book));
            using (var book = Opened(Placed("c:auto-position=\"true\" c:auto-size=\"true\"")))
            {
                Is($"{name} in one placed by the chart itself", byItself, Numbers(book));
                foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.OpenDocument })
                    using (var again = Opened(book.ToArray(format)))
                        Is($"{name} saved as {format}", byItself, Numbers(again));
            }
        }
        // Steps have a half, or as many parts as the file says: how many marks there are of each length, that of the axis of names first.
        static string Marks(Workbook book) => string.Join(' ', Charts(book.Pages()[0].Items).SelectMany(chart => Regex.Matches(chart, "M([0-9.-]+) ([0-9.-]+)L([0-9.-]+) ([0-9.-]+)\""))
            .Select(line => Enumerable.Range(1, 4).Select(n => double.Parse(line.Groups[n].Value, CultureInfo.InvariantCulture)).ToArray()).Where(n => Math.Abs(n[1] - n[3]) < 0.01 && Math.Abs(n[2] - n[0]) < 10)
            .GroupBy(n => Math.Round(Math.Abs(n[2] - n[0]) * 0.75, 1)).OrderByDescending(g => g.Key).Select(g => FormattableString.Invariant($"{g.Count()} of {g.Key:0.0}")));
        foreach (var (parts, wanted) in new[] { ("", "11 of 4.3 21 of 3.2"), (" c:interval-minor-divisor=\"5\"", "11 of 4.3 51 of 3.2") })
            using (var book = Opened(Sheet(Chart(0, "bar", "2 0.5 9 6", Several(3, "n"), [3, 7, 9], plain, plain + " c:tick-marks-minor-outer=\"true\"" + parts))))
                foreach (var one in new[] { book, Opened(book.ToArray(WorkbookFormat.OpenDocument)) })
                    Is($"marks between those of numbers{parts}", wanted, Marks(one));
    }

    /// <summary>The markup of the charts on a page.</summary>
    static IEnumerable<string> Charts(List<SceneItem> items) => items.SelectMany(item => item is MarkupItem markup ? markup.Html.Contains("<text", StringComparison.Ordinal) ? [markup.Html] : [] : item is IHoldsItems held ? Charts(held.Items) : []);

    /// <summary>The texts of a chart whose corner is at a place on the page, with the places of their first letters.</summary>
    static IEnumerable<(string Text, double X, double Y)> Labels(string markup, double left, double top)
    {
        static Matrix Transform(string? said)
        {
            var whole = Matrix.Identity;
            foreach (Match part in Regex.Matches(said ?? "", @"(\w+)\(([^)]*)\)"))
            {
                var n = part.Groups[2].Value.Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray();
                whole = (part.Groups[1].Value switch
                {
                    "translate" => Matrix.Translate(n[0], n.Length > 1 ? n[1] : 0),
                    "rotate" => Matrix.Rotate(n[0]),
                    "scale" => Matrix.Scale(n[0], n.Length > 1 ? n[1] : n[0]),
                    "matrix" => new Matrix(n[0], n[1], n[2], n[3], n[4], n[5]),
                    var other => throw new InvalidDataException(other),
                }).Then(whole);
            }
            return whole;
        }
        IEnumerable<(string, double, double)> Walk(XElement element, Matrix around)
        {
            var inner = Transform((string?)element.Attribute("transform")).Then(around);
            if (element.Name.LocalName != "text")
                return element.Elements().SelectMany(e => Walk(e, inner));
            double First(string name) => double.Parse((element.Attribute(name) ?? element.Descendants().Attributes(name).First()).Value.Split(' ')[0], CultureInfo.InvariantCulture);
            var (x, y) = inner.Map((First("x"), First("y")));
            return [(element.Value, left + x * 0.75, top + y * 0.75)];
        }
        return Walk(XElement.Parse($"<svg xmlns:xlink=\"http://www.w3.org/1999/xlink\">{markup}</svg>"), Matrix.Identity);
    }

    /// <summary>Holds the labels of charts, one below the other on a page, against those LibreOffice prints (see <see cref="Prints"/>).</summary>
    void Labelled(string what, byte[] file, string wanted)
    {
        if (Asked(what, file, wanted))
            return;
        using var book = Opened(file);
        Placed(what, [[.. Charts(book.Pages()[0].Items).SelectMany((c, i) => Labels(c, 56.69, 56.69 + i * 240.94))]], wanted);
    }
}

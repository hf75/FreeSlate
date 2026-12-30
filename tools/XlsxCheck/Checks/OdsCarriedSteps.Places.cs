using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

// How far what a file says of rows, columns, joined cells and drawings reaches, and files whose formulas come without values.
public sealed partial class OdsCarriedSteps
{
    const string Red = "fo:background-color=\"#ff0000\"";

    static string Columns(int count, string style) => $"<table:table-column table:number-columns-repeated=\"{count}\" table:default-cell-style-name=\"{style}\"/>";

    static string Rest(int count, string? look = null, string more = "") => $"<table:table-cell table:number-columns-repeated=\"{count}\"{(look == null ? "" : $" table:style-name=\"{look}\"")}{more}/>";

    /// <summary>Which cells are filled: X for one that is.</summary>
    static string Filled(Workbook book, params string[] cells) => string.Concat(cells.Select(c => CellRef.Parse(c)).Select(c => book.Sheets[0].Style(c.Row, c.Column).Fill.Pattern == FillPattern.Solid ? 'X' : '-'));

    /// <summary>The styles of rows and columns hold for the table's cells and not beyond it.</summary>
    void Reach()
    {
        var red = Style("red", "", cell: Red);
        // The columns' style is that of the rows the table has.
        var file = Book(Row(Number(1), Rest(1)) + Row(Rest(2)), red, columns: Columns(2, "red"));
        using (var book = Workbook.Open(file))
        {
            Is("a style of columns", "XXXX-----", Filled(book, "A1", "B1", "A2", "B2", "C1", "A3", "B3", "A900", "C3"));
            book.Sheets[0]["A5"] = 5;
            book.Sheets[0].InsertRows(1, 1);
            var saved = Saved(book);
            using var again = Workbook.Open(saved);
            Is("rows that come in", "XXX---XX---- 5", Filled(again, "A1", "B1", "A2", "A4", "A5", "B4", "A3", "B3", "C3", "A6", "B6", "A7") + " " + again.Sheets[0].Text(5, 0));
            Is("the columns still say it", "red", string.Join(' ', Part(saved, "content.xml").Descendants().Where(e => e.Name.LocalName == "table-column").Select(e => Of(e, "default-cell-style-name"))));
            again.Sheets[0].SetValue(70_000, 0, 7d);
            using var far = Workbook.Open(Saved(again));
            Is("a row far below", "XX---", Filled(far, "A1", "B1", "A6", "A70001", "A90000"));
        }
        using (var book = Workbook.Open(Book(Row(Number(1), Rest(1)) + $"<table:table-row table:number-rows-repeated=\"1048575\">{Rest(2)}</table:table-row>", red, columns: Columns(2, "red"))))
            Is("a style of columns down to the end", "XXXX-", Filled(book, "A1", "B2", "A900", "B1048576", "C1"));
        // The last cells of a row are the whole row's look only where the table is as wide as sheets once were.
        foreach (var (width, wanted) in new[] { (5, "-XX--"), (255, "-XXX-"), (256, "-XXXX") })
        {
            using var book = Workbook.Open(Book(Row(Number(1), Rest(width - 1, "red")), red, columns: Columns(width, "Default")));
            Is($"the last of {width} cells", wanted, Filled(book, "A1", "B1", "E1", "IA1", "ZZ1"));
        }
        // Cells of the plain style in columns of another one.
        using (var book = Workbook.Open(Book(Row(Number(1), Rest(2, "Default")) + Row(Rest(3)), red, columns: Columns(3, "red"))))
            Is("plain cells", "X--XXX", Filled(book, "A1", "B1", "C1", "A2", "B2", "C2"));
        using (var book = Workbook.Open(Book($"<table:table-row table:number-rows-repeated=\"1048576\">{Number(1)}{Rest(299, "Default")}</table:table-row>".Replace("1048576", "3", StringComparison.Ordinal)
            + $"<table:table-row table:number-rows-repeated=\"1048573\">{Rest(300)}</table:table-row>", red, columns: Columns(300, "red"))))
            Is("plain cells to the end of a row", "X--XX", Filled(book, "A1", "B1", "KN3", "A4", "KN4"));
        // Joined cells without anything in them look as their style says.
        var joined = Row("<table:table-cell table:style-name=\"bold\" table:number-columns-spanned=\"2\" table:number-rows-spanned=\"1\"/><table:covered-table-cell/>", Number(1));
        foreach (var (generator, wanted) in new[] { ("LibreOffice/26.8", "bold"), ("MicrosoftOffice/16.0 MicrosoftExcel", "plain") })
        {
            using var book = Workbook.Open(Book(joined, Style("bold", "fo:font-weight=\"bold\""), generator: generator, columns: Columns(3, "Default")));
            Is("joined cells without anything, " + generator[..5], wanted, book.Sheets[0].Style(0, 0).Font.Bold ? "bold" : "plain");
        }
    }

    /// <summary>A named range over joined cells is no table, and what cells are held to is not passed on to cells beside them.</summary>
    void Joined()
    {
        var file = Book(Row("<table:table-cell table:number-columns-spanned=\"3\" table:number-rows-spanned=\"1\"/><table:covered-table-cell table:number-columns-repeated=\"2\"/>") + Row(Number(1), Number(2), Number(3)),
            after: "<table:database-ranges><table:database-range table:name=\"Goods\" table:target-range-address=\"S.A1:S.B2\" table:contains-header=\"false\"/></table:database-ranges>", columns: Columns(3, "Default"));
        using (var book = Workbook.Open(file))
        {
            Is("a range over joined cells", "A1:C1 0", $"{string.Join(' ', book.Sheets[0].MergedRanges)} {book.Tables.Count}");
            book.Sheets[0].InsertRows(0, 1);
            Is("the range moves", "S.A2:S.B3", Of(Part(Saved(book), "content.xml").Descendants().First(e => e.Name.LocalName == "database-range"), "target-range-address")?.Replace("$", "", StringComparison.Ordinal));
        }
        using (var book = Workbook.Open(Book(Row(Number(1, "red"), Rest(1, "red", " table:content-validation-name=\"v\"")), Style("red", "", cell: Red),
            before: "<table:content-validations><table:content-validation table:name=\"v\" table:condition=\"of:cell-content-is-whole-number() and cell-content()&gt;2\" table:base-cell-address=\"S.B1\"/></table:content-validations>",
            columns: Columns(2, "Default"))))
        {
            book.Sheets[0].Format("C1:E1", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) });
            using var again = Workbook.Open(Saved(book));
            Is("cells beside one that is held to something", "-XXXX- True False True", Filled(again, "G1", "B1", "C1", "D1", "E1", "F1") + $" {again.Sheets[0].Accepts(0, 0, "1")} {again.Sheets[0].Accepts(0, 1, "1")} {again.Sheets[0].Accepts(0, 2, "1")}");
        }
    }

    /// <summary>Conditional formats the engine does not know stay beside those that are changed, and a rule goes on not to stop the next.</summary>
    void Beside()
    {
        static string Format(string range, string value, string style = "Mark") => $"<calcext:conditional-format calcext:target-range-address=\"{range}\"><calcext:condition calcext:apply-style-name=\"{style}\" calcext:value=\"{value}\" calcext:base-cell-address=\"{range.Split(':')[0]}\"/></calcext:conditional-format>";
        var table = Book(Row(Number(1), Number(2), Number(3)), common: "<style:style style:name=\"Mark\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:text-properties fo:font-weight=\"bold\"/></style:style><style:style style:name=\"Nothing\" style:family=\"table-cell\" style:parent-style-name=\"Default\"/>", columns: Columns(3, "Default"));
        var file = Changed(table, "content.xml", ("</table:table>", $"<calcext:conditional-formats>{Format("S.A1:S.A1", "&gt;2")}{Format("S.B1:S.B1", "as-tomorrow(3)")}{Format("S.C1:S.C1", "above-average(")}</calcext:conditional-formats></table:table>"));
        static string Rules(byte[] file) => string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "condition").Select(e => $"{Of(e.Parent, "target-range-address")!.Replace("S.", "", StringComparison.Ordinal)}{Of(e, "value")}"));
        using (var book = Workbook.Open(file))
        {
            Is("a rule as LibreOffice 4 wrote it", "Cell Average", string.Join(' ', book.Sheets[0].ConditionalRules.Select(r => r.Rule.Kind)));
            book.Sheets[0].InsertRows(0, 1);
            book.Sheets[0].AddConditionalFormat("A2:A2", ConditionalRule.Cell(ComparisonOperator.LessThan, 1) with { Look = new FormatChange { Italic = true } });
            var saved = Saved(book);
            Is("a rule the engine does not know", "A2:A2>2 A2:A2<1 B2:B2as-tomorrow(3) C2:C2above-average(", Rules(saved));
            using var again = Workbook.Open(saved);
            Is("a rule does not stop the next", "False False False", string.Join(' ', again.Sheets[0].ConditionalRules.Select(r => r.Rule.StopIfTrue)));
        }
        // Rules for the same cells in several groups, which the workbook has as one; a rule whose style says nothing.
        static string Read(Workbook book) => string.Join(' ', book.Sheets[0].ConditionalRules.OrderBy(r => r.Ranges[0].Column).Select(r => $"{r.Rule.First}{(r.Rule.StopIfTrue ? "!" : "")}"));
        file = Changed(table, "content.xml", ("</table:table>", $"<calcext:conditional-formats>{Format("S.A1:S.B1", "&gt;2")}{Format("S.C1:S.C1", "=7", "Nothing")}{Format("S.A1:S.B1", "&lt;1", "Nothing")}</calcext:conditional-formats></table:table>"));
        using (var book = Workbook.Open(file))
        {
            var was = Read(book);
            book.Sheets[0].InsertRows(0, 1);
            var saved = Saved(book);
            Is("rules for the same cells in several groups", "A2:B2>2 C2:C2=7 A2:B2<1", Rules(saved));
            using (var again = Workbook.Open(saved))
                Is("are read as they were", was, Read(again));
            book.Sheets[0].AddConditionalFormat("A2:B2", ConditionalRule.Cell(ComparisonOperator.Equal, 5) with { Look = new FormatChange { Italic = true } });
            book.Sheets[0].AddConditionalFormat("C2:C2", ConditionalRule.Cell(ComparisonOperator.Equal, 6) with { Look = new FormatChange { Italic = true } });
            var (now, more) = (Read(book), Saved(book));
            Is("with one more they are one group", 2, Part(more, "content.xml").Descendants().Count(e => e.Name.LocalName == "conditional-format"));
            using (var again = Workbook.Open(more))
                Is("and are read as the workbook has them", now, Read(again));
        }
    }

    /// <summary>Files whose formulas give no values or say 0 of all.</summary>
    void Uncounted()
    {
        static string Told(byte[] file) => string.Join(' ', Part(file, "content.xml").Descendants().Where(e => Of(e, "formula") != null).Select(e => $"{Of(e, "style-name")}:{Of(e, "value") ?? "-"}"));
        var look = Style("mine", "fo:font-weight=\"bold\"");
        using (var book = Workbook.Open(Book(Row(Number(4), Number(0, "mine", "=[.A1]*2"), Number(0, "mine", "=[.B1]+1"), Number(0, "mine", "=[.B1]*[.C1]")), look, columns: Columns(4, "Default"))))
        {
            Is("formulas that all say 0", "8 9 72", string.Join(' ', Enumerable.Range(1, 3).Select(c => book.Sheets[0].Text(0, c))));
            book.Sheets[0]["A1"] = 5;
            book.Recalculate();
            Is("their values in the file changed in place", "mine:10 mine:11 mine:110", Told(Saved(book)));
        }
        using (var book = Workbook.Open(Book(Row(Number(4), Number(7), Number(8, "mine", "=[.A1]*2"), "<table:table-cell table:style-name=\"mine\" table:formula=\"of:=[.C1]+1\"/>"), look, columns: Columns(4, "Default"))))
        {
            Is("a formula without a value", "9", book.Sheets[0].Text(0, 3));
            book.Sheets[0].DeleteColumns(1, 1);
            Is("another column gone", "mine:8 mine:-", Told(Saved(book)));
        }
    }

    /// <summary>LibreOffice prints as far as the corners of a turned drawing reach, not only the cells of its frame.</summary>
    void Corners()
    {
        const string cells = "<style:style style:name=\"w\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"20mm\"/></style:style><style:style style:name=\"r\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"10mm\" style:use-optimal-row-height=\"false\"/></style:style>";
        // Four columns and eight rows to a page.
        const string pages = "<office:automatic-styles><style:page-layout style:name=\"L\"><style:page-layout-properties fo:page-width=\"101mm\" fo:page-height=\"101mm\" fo:margin-left=\"10mm\" fo:margin-right=\"10mm\" fo:margin-top=\"10mm\" fo:margin-bottom=\"10mm\"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"L\"/></office:master-styles>";
        static byte[] Drawn(double x, double y, double width, double height, double degrees)
        {
            var (sin, cos) = Math.SinCos(degrees * Math.PI / 180);
            var shape = FormattableString.Invariant($"<draw:custom-shape svg:width=\"{width}mm\" svg:height=\"{height}mm\" draw:transform=\"rotate ({-degrees * Math.PI / 180:0.######}) translate ({x - width / 2 * cos + height / 2 * sin:0.###}mm {y - width / 2 * sin - height / 2 * cos:0.###}mm)\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 100 0 100 100 0 100 Z N\"/></draw:custom-shape>");
            return Book("<table:table-row table:style-name=\"r\" table:number-rows-repeated=\"30\"><table:table-cell table:number-columns-repeated=\"20\"/></table:table-row>", cells, pages: pages,
                columns: $"<table:shapes>{shape}</table:shapes><table:table-column table:style-name=\"w\" table:number-columns-repeated=\"20\"/>");
        }
        foreach (var (name, file, wanted) in new[]
        {
            ("a drawing in the middle of a page", Drawn(40, 65, 60, 10, 0), 1),
            ("turned so that a corner lies on the next", Drawn(40, 65, 60, 10, 30), 2),
            ("the other way", Drawn(40, 65, 60, 10, -30), 2),
            ("turned by more than an eighth", Drawn(40, 58, 60, 10, 60), 2),
            ("with a corner on the page beside it", Drawn(70, 40, 30, 10, 60), 2),
            ("standing upright", Drawn(40, 48, 60, 10, 90), 1),
        })
        {
            using var book = Workbook.Open(file);
            Is("pages of " + name, wanted, book.Pages().Count);
        }
    }

    /// <summary>Drawings end within their last cell also where that became smaller: LibreOffice takes a place beyond it at its word.</summary>
    void Ends()
    {
        var shape = "<draw:custom-shape draw:name=\"One\" svg:x=\"10pt\" svg:y=\"10pt\" svg:width=\"30pt\" svg:height=\"60pt\" table:end-cell-address=\"S.A3\" table:end-x=\"40pt\" table:end-y=\"30pt\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 100 0 100 100 0 100 Z N\"/></draw:custom-shape>";
        var row = "<style:style style:name=\"r\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"20pt\" style:use-optimal-row-height=\"false\"/></style:style><style:style style:name=\"s\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"40pt\" style:use-optimal-row-height=\"false\"/></style:style>";
        static string One(string style, string cells) => $"<table:table-row table:style-name=\"{style}\">{cells}</table:table-row>";
        var file = Book(One("r", Cell("a", null, shape)) + One("r", Number(2)) + One("s", Number(3)) + One("r", Number(4)), row, columns: Columns(1, "Default"));
        static string Told(byte[] file) => string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "custom-shape").Select(e => $"{Of(e, "end-cell-address")} {Of(e, "end-y")}"));
        static double Pt(string told) => double.Parse(told[(told.LastIndexOf(' ') + 1)..^2], CultureInfo.InvariantCulture);
        using (var book = Workbook.Open(file))
        {
            book.Sheets[0].SetRowHeight(2, 2, 15);
            // The rows above it are half a point lower on the screen.
            Is("a row made smaller below a drawing's end", "S.A3 True", Told(Saved(book)) is var ends && Pt(ends) is >= 14 and <= 15 ? ends[..4] + " True" : ends);
            using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
            Is("in a file of our own", "S.A3 15pt", Told(again.ToOds()));
        }
        // Columns of 30 millimeters, which are no whole pixels; a shape that is mirrored, one that is turned, and a line of dimension.
        const string Wide = "<style:style style:name=\"w\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"30mm\"/></style:style>";
        static string Geometry(string more) => $"<draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"rectangle\"{more} draw:enhanced-path=\"M 0 0 L 100 0 100 100 0 100 Z N\"/>";
        foreach (var (name, drawn, end, gone) in new[]
        {
            ("a mirrored shape", $"<draw:custom-shape draw:name=\"One\" svg:x=\"5mm\" svg:y=\"5mm\" svg:width=\"85mm\" svg:height=\"4mm\" table:end-cell-address=\"S.D1\" table:end-x=\"30mm\" table:end-y=\"9mm\">{Geometry(" draw:mirror-vertical=\"true\"")}</draw:custom-shape>", "D", "custom-shape 90 9 55"),
            ("a turned shape", $"<draw:custom-shape draw:name=\"One\" svg:width=\"50mm\" svg:height=\"4mm\" draw:transform=\"rotate (-0.5) translate (10mm 5mm)\" table:end-cell-address=\"S.C1\" table:end-x=\"30mm\" table:end-y=\"9mm\">{Geometry("")}</draw:custom-shape>", "C", "custom-shape 62 1 24"),
            ("a line of dimension", "<draw:measure draw:name=\"One\" svg:x1=\"5mm\" svg:y1=\"5mm\" svg:x2=\"80mm\" svg:y2=\"5mm\" table:end-cell-address=\"S.D1\" table:end-x=\"20mm\" table:end-y=\"5mm\"/>", "D", "measure 80 5 5 50"),
        })
        {
            static string Placed(byte[] file) => Part(file, "content.xml").Descendants().First(e => Of(e, "end-cell-address") != null) is var shape
                ? $"{shape.Name.LocalName} {Of(shape.Parent!.Name.LocalName == "table-cell" ? shape : shape.Parent, "end-cell-address")} {Of(shape, "end-x")} {Of(shape, "end-y")} {Of(shape, "width") ?? Of(shape, "x1") + " " + Of(shape, "x2")}" : "";
            var held = Book(One("s", Rest(1) + Cell("a", null, drawn) + Rest(8)), row + Wide, columns: "<table:table-column table:style-name=\"w\" table:number-columns-repeated=\"10\"/>");
            using var before = Workbook.Open(held);
            before.Sheets[0].InsertColumns(0, 2);
            Is(name + " moved with its cell", Placed(held).Replace("S." + end, "S." + (char)(end[0] + 2), StringComparison.Ordinal), Placed(Saved(before)));
            using var after = Workbook.Open(held);
            after.Sheets[0].DeleteColumns(2, 1);
            // Where a column begins on the screen lies up to an eighth of a millimeter beside its place in the file: how far from the sheet's edge it ends, in whole ones.
            var ends = Placed(Saved(after)).Replace("mm", "", StringComparison.Ordinal).Split(' ');
            Is(name + " whose column is gone", gone, ends[0] + " " + string.Join(' ', ends[2..].Select((e, i) => Math.Round(double.Parse(e, CultureInfo.InvariantCulture) + (i == 0 ? (ends[1][2] - 'A') * 30 : 0)))));
        }
        // An end in another cell than the size leads to, which LibreOffice goes by: it goes along with its cells.
        using (var book = Workbook.Open(Changed(file, "content.xml", ("svg:height=\"60pt\"", "svg:height=\"85pt\""))))
        {
            foreach (var (edit, end) in new (Action<Worksheet>, string)[] { (s => s.InsertRows(0, 1), "S.A4 30pt"), (s => s.DeleteRows(2, 1), "S.A3 30pt"), (s => s.SetRowHeight(1, 1, 33), "S.A3 30pt") })
            {
                edit(book.Sheets[0]);
                Is("the cell a drawing ends in that the file says another size of", end, Told(Saved(book)));
            }
        }
        // What the file mirrors is turned in the workbook, and ends elsewhere there: across the columns it stays as the file says it.
        var mirrored = Book(One("s", Cell("a", null, $"<draw:custom-shape draw:name=\"One\" svg:x=\"5mm\" svg:y=\"5mm\" svg:width=\"40mm\" svg:height=\"20mm\" table:end-cell-address=\"S.B2\" table:end-x=\"14.99mm\" table:end-y=\"10.89mm\">{Geometry(" draw:mirror-vertical=\"true\"")}</draw:custom-shape>") + Rest(1))
            + string.Concat(Enumerable.Repeat(One("s", Rest(2)), 4)), row + Wide, columns: "<table:table-column table:style-name=\"w\" table:number-columns-repeated=\"2\"/>");
        using (var book = Workbook.Open(mirrored))
        {
            book.Sheets[0].SetRowHeight(0, 0, 20);
            Is("a mirrored shape above whose end a row is lower", "S.B2 14.99mm", string.Join(' ', Part(Saved(book), "content.xml").Descendants().Where(e => e.Name.LocalName == "custom-shape").Select(e => $"{Of(e, "end-cell-address")} {Of(e, "end-x")}")));
        }
        // An end that is said a little beside the size: where only a column changes, it stays so in the other direction.
        var beside = Changed(file, "content.xml", ("svg:width=\"30pt\"", "svg:width=\"230pt\""), ("table:end-cell-address=\"S.A3\" table:end-x=\"40pt\" table:end-y=\"30pt\"", "table:end-cell-address=\"S.D3\" table:end-x=\"48.4pt\" table:end-y=\"31.5pt\""));
        using var wider = Workbook.Open(beside);
        wider.Sheets[0].SetColumnWidth(0, 0, 30);
        Is("a column made wider beneath a drawing", "S.D3 31.5pt", Told(Saved(wider)));
        using var higher = Workbook.Open(beside);
        higher.Sheets[0].SetRowHeight(0, 0, 33);
        Is("a row made higher beneath it", "S.D3 48.4pt", string.Join(' ', Part(Saved(higher), "content.xml").Descendants().Where(e => e.Name.LocalName == "custom-shape").Select(e => $"{Of(e, "end-cell-address")} {Of(e, "end-x")}")));
    }

    /// <summary>
    /// LibreOffice hides with a row or a column whatever begins in it: a drawing that reaches out of hidden cells begins in the next one that is shown, and one of its own files is not seen.
    /// </summary>
    void Concealed()
    {
        // The cell each drawing stands in, and whether the file says that it is not to be seen.
        static string Told(byte[] file)
        {
            var (row, said) = (0, new List<string>());
            foreach (var line in Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "table-row"))
            {
                var column = 0;
                foreach (var cell in line.Elements())
                {
                    said.AddRange(cell.Elements().Where(e => e.Name.LocalName == "custom-shape").Select(e => $"{Of(e, "name")} {new CellRef(row, column)}{(Of(e, "display") is { } shown ? " " + shown : "")}"));
                    column += int.Parse(Of(cell, "number-columns-repeated") ?? "1", CultureInfo.InvariantCulture);
                }
                row += int.Parse(Of(line, "number-rows-repeated") ?? "1", CultureInfo.InvariantCulture);
            }
            return string.Join(", ", said);
        }
        static string Lies(Workbook book) => string.Join(", ", book.Sheets[0].Drawings.Select(d => FormattableString.Invariant($"{d.Name} {d.Left:0.#} {d.Top:0.#} {d.Width:0.#} {d.Height:0.#}{(d.Hidden ? " hidden" : "")}")));
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            void Add(string name, double left, double top, double width, double height, DrawingPlacement placement)
            {
                var shape = sheet.AddShape("rect", left, top, width, height);
                (shape.Name, shape.Placement) = (name, placement);
            }
            Add("Rows", 48, 30, 48, 90, DrawingPlacement.MoveAndSize);
            Add("Within", 144, 30, 48, 30, DrawingPlacement.MoveAndSize);
            Add("Columns", 240, 90, 144, 30, DrawingPlacement.MoveAndSize);
            Add("Moves", 480, 30, 48, 45, DrawingPlacement.Move);
            Add("Over", 576, 15, 48, 90, DrawingPlacement.MoveAndSize);
            // The outline of a turned one reaches far to the left of its box.
            Add("Turned", 240, 150, 60, 144, DrawingPlacement.MoveAndSize);
            sheet.Drawings[^1].Rotation = 30;
            Is("drawings where nothing is hidden", "Over M2, Rows B3, Within D3, Moves K3, Columns F7, Turned F11", Told(book.ToOds()));
            sheet.HideRows(2, 3);
            sheet.HideColumns(5, 5);
            var file = book.ToOds();
            Is("drawings that begin in hidden cells", "Over M2, Within D3, Rows B5, Moves K5, Columns G7, Turned E11", Told(file));
            using var again = Workbook.Open(file);
            Is("they lie where they did", Lies(book), Lies(again));
        }
        const string Low = "<style:style style:name=\"r\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"20pt\" style:use-optimal-row-height=\"false\"/></style:style>"
            + "<style:style style:name=\"w\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"20mm\"/></style:style>";
        static string Shape(string place) => $"<draw:custom-shape draw:name=\"One\" {place}><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 100 0 100 100 0 100 Z N\"/></draw:custom-shape>";
        static byte[] File(string generator, int hidden, params string[] cells) => Book(string.Concat(cells.Select((c, i) => $"<table:table-row table:style-name=\"r\"{(i == hidden ? " table:visibility=\"collapse\"" : "")}>{c}{Rest(1)}</table:table-row>")), Low,
            generator: generator, columns: "<table:table-column table:style-name=\"w\"/><table:table-column table:style-name=\"w\" table:visibility=\"collapse\"/><table:table-column table:style-name=\"w\" table:number-columns-repeated=\"3\"/>");
        const string Ends = "svg:x=\"5pt\" svg:y=\"5pt\" svg:width=\"30pt\" svg:height=\"45pt\" table:end-cell-address=\"S.A4\" table:end-x=\"35pt\" table:end-y=\"10pt\"", Libre = "LibreOffice/26.8";
        foreach (var (name, generator, hidden, place, wanted) in new[]
        {
            ("in a hidden row", Libre, 1, Ends, true), ("in a row that is shown", Libre, 2, Ends, false), ("in a hidden row of Excel's file", "MicrosoftOffice/16.0 MicrosoftExcel", 1, Ends, false),
            ("at the end of the row before", Libre, 2, "svg:x=\"5pt\" svg:y=\"20pt\" svg:width=\"30pt\" svg:height=\"30pt\"", true), ("a little above it", Libre, 2, "svg:x=\"5pt\" svg:y=\"19.9pt\" svg:width=\"30pt\" svg:height=\"30pt\"", false),
            ("so far down that a hidden row is there", Libre, 3, "svg:x=\"5pt\" svg:y=\"50pt\" svg:width=\"30pt\" svg:height=\"30pt\"", true), ("beside a hidden column", Libre, -1, "svg:x=\"19.9mm\" svg:y=\"5pt\" svg:width=\"30pt\" svg:height=\"30pt\"", false),
            ("at a hidden column", Libre, -1, "svg:x=\"20mm\" svg:y=\"5pt\" svg:width=\"30pt\" svg:height=\"30pt\"", true),
            // A turn against the clock by 30 degrees lifts the other end by 15 points.
            ("turned whose outline begins above the hidden row", Libre, 1, "svg:width=\"30pt\" svg:height=\"10pt\" draw:transform=\"rotate (0.5235987755982988) translate (5pt 5pt)\"", false),
            ("turned whose outline begins in it", Libre, 1, "svg:width=\"30pt\" svg:height=\"10pt\" draw:transform=\"rotate (0.5235987755982988) translate (5pt 18pt)\"", true),
        })
        {
            using var book = Workbook.Open(File(generator, hidden, Cell("a"), Cell("b", more: Shape(place)), Cell("c"), Cell("d"), Cell("e")));
            Is("a drawing " + name, wanted, book.Sheets[0].Drawings.Single().Hidden);
        }
        // How far away it lies is said as if the row were shown: 10 of the 20 points of the one above it.
        using (var book = Workbook.Open(File(Libre, 2, Cell("a"), Cell("b"), Cell("c"), Cell("d", more: Shape("svg:x=\"5pt\" svg:y=\"-30pt\" svg:width=\"30pt\" svg:height=\"30pt\"")), Cell("e"))))
            Is("a drawing that lies above its cell beyond a hidden row", "One 5 29 30 30", Lies(book));
        using (var book = Workbook.Open(File(Libre, 1, Cell("a"), Cell("b", more: Shape(Ends)), Cell("c"), Cell("d"), Cell("e"))))
        {
            book.Sheets[0]["A1"] = "x";
            Is("a file with a drawing in a hidden row", "One A2", Told(Saved(book)));
            book.Sheets[0].Drawings[0].Top = 45;
            Is("that is moved out of it", "One A4 none", Told(Saved(book)));
            book.Sheets[0].Drawings[0].Top = 24.5;
            book.Sheets[0].Drawings[0].Hidden = false;
            Is("that is to be seen", "One A3", Told(Saved(book)));
        }
        using (var book = Workbook.Open(File(Libre, -1, Cell("a"), Cell("b", more: Shape(Ends)), Cell("c"), Cell("d"), Cell("e"))))
        {
            book.Sheets[0].HideRows(1, 1);
            var saved = Saved(book);
            using var again = Workbook.Open(saved);
            Is("a row hidden in which a drawing begins", $"One A3 / {Lies(book)}", $"{Told(saved)} / {Lies(again)}");
            book.Sheets[0].HideRows(2, 3);
            Is("all the rows it lies over", "One A2", Told(Saved(book)));
        }
    }

    /// <summary>Names the workbook does not list move with their cells, those Excel has of its own are said once, and formulas name sheets as they did.</summary>
    void Called()
    {
        const string Names = "<table:named-expressions><table:named-range table:name=\"_xlnm.Print_Area\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$A$1:.$C$4\"/>"
            + "<table:named-range table:name=\"_xlnm._FilterDatabase\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$A$3:.$C$4\"/></table:named-expressions>";
        var rows = Row(Number(1), Number(1, null, "=[S.A1]+[$S.A3]+1"), Number(1, null, "=SUM([Two.A3:.A4])")) + Row(Rest(3)) + Row(Number(3), Number(3, null, "=[S.A3]+[Two.$B$3]"), Rest(1)) + Row(Number(4), Rest(2));
        using var book = Workbook.Open(Book(rows, after: "<table:table table:name=\"Two\"><table:table-column table:number-columns-repeated=\"3\"/>" + Row(Number(1), Rest(2)) + "</table:table>" + Names, columns: Columns(3, "Default")));
        foreach (var sheet in book.Sheets.Take(2))
            sheet.InsertRows(1, 1);
        var content = Part(Saved(book), "content.xml");
        Is("names", "_xlnm.Print_Area $S.$A$1:$S.$C$5, _xlnm._FilterDatabase $S.$A$4:.$C$5",
            string.Join(", ", content.Descendants().Where(e => e.Name.LocalName == "named-range").Select(e => $"{Of(e, "name")} {Of(e, "cell-range-address")}")));
        Is("sheets in formulas", "[S.A1]+[$S.A4]+1|SUM([Two.A4:.A5])|[S.A4]+[Two.$B$4]", string.Join('|', content.Descendants().Select(e => Of(e, "formula")).OfType<string>().Select(f => f[(f.IndexOf('=') + 1)..])));
    }

    /// <summary>Cells that others are joined over hold what they held: formulas, notes and links.</summary>
    void Beneath()
    {
        var file = Book(Row(Number(12).Replace("<table:table-cell", "<table:table-cell table:number-columns-spanned=\"3\" table:number-rows-spanned=\"1\"", StringComparison.Ordinal),
            "<table:covered-table-cell table:formula=\"of:=6-[.A2]\" office:value-type=\"float\" office:value=\"4\"><office:annotation><text:p>Below</text:p></office:annotation><text:p>4</text:p></table:covered-table-cell>",
            "<table:covered-table-cell office:value-type=\"string\"><text:p><text:a xmlns:xlink=\"http://www.w3.org/1999/xlink\" xlink:href=\"http://example.org/\" xlink:type=\"simple\">Link</text:a></text:p></table:covered-table-cell>")
            + Row(Number(2), Number(40, null, "=[.B1]*10"), Rest(1)), columns: Columns(3, "Default"));
        static string Told(Workbook book) => $"{string.Join(' ', book.Sheets[0].MergedRanges)} {book.Sheets[0].Formula(0, 1)} {book.Sheets[0].Text(0, 1)} {book.Sheets[0].Text(1, 1)} {book.Sheets[0].Note(0, 1)?.Text.Trim('\n')} {book.Sheets[0].Text(0, 2)} {book.Sheets[0].Hyperlinks.Count}";
        using var book = Workbook.Open(file);
        Is("cells beneath a joined one", "A1:C1 =6-A2 4 40 Below Link 1", Told(book));
        book.Sheets[0]["A2"] = 5;
        book.Recalculate();
        using var workbook = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
        foreach (var (name, saved) in new[] { ("changed in place", Saved(book)), ("written anew", workbook.ToOds()) })
        {
            using var again = Workbook.Open(saved);
            Is("cells beneath a joined one, " + name, "A1:C1 =6-A2 1 10 Below Link 1", Told(again));
            again.Sheets[0].Unmerge("A1:C1");
            using var apart = Workbook.Open(Saved(again));
            Is("and taken apart, " + name, " =6-A2 1 10 Below Link 1", Told(apart));
        }
    }

    /// <summary>A range of data whose first row holds no headings is a name for some cells: their texts and numbers stay as they are.</summary>
    void Headless()
    {
        const string Filter = "<table:filter><table:filter-condition table:field-number=\"0\" table:value=\"2\" table:operator=\">\"/></table:filter>";
        static string Range(string name, string cells, string more = "", string within = "") => $"<table:database-range table:name=\"{name}\" table:target-range-address=\"S.{cells.Replace(":", ":S.", StringComparison.Ordinal)}\"{more}>{within}</table:database-range>";
        static string Told(Workbook book) => $"{string.Join(' ', book.Tables.Select(t => $"{t.Name}={t.Range}"))} | {string.Join(' ', book.Names.Where(n => !n.Hidden && !n.IsBuiltIn).Select(n => n.Name + n.Formula))} | {book.Sheets[0].AutoFilterRange}";
        static string Ranges(byte[] file) => string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName is "database-range" or "named-range")
            .Select(e => $"{(e.Name.LocalName == "named-range" ? "name " : "")}{Of(e, "name")}={(Of(e, "target-range-address") ?? Of(e, "cell-range-address"))!.Replace("S.", "", StringComparison.Ordinal).Replace("$", "", StringComparison.Ordinal)}{(e.HasElements ? "+filter" : "")}"));
        var file = Book(Row(Number(1), Cell("b"), Cell("One"), Cell("Two")) + Row(Number(2), Cell("c"), Number(5), Number(6)) + Row(Number(3), Rest(1), Number(7), Number(8)),
            after: "<table:database-ranges>" + Range("Bare", "A1:B3", " table:display-filter-buttons=\"true\"", Filter) + Range("Goods", "C1:D3") + "</table:database-ranges>", columns: Columns(4, "Default"));
        using var book = Workbook.Open(file);
        Is("a range without headings", "Goods=C1:D3 | Bare=S!$A$1:$B$3 | A1:B3", Told(book));
        Is("its cells", "1 b One Two", string.Join(' ', Enumerable.Range(0, 4).Select(c => book.Sheets[0].Text(0, c))) + (book.Sheets[0]["A1"].IsText ? " as text" : ""));
        book.Sheets[0].InsertRows(0, 1);
        var saved = Saved(book);
        Is("it moves with its cells", "Bare=A2:B4+filter Goods=C2:D4", Ranges(saved));
        using var again = Workbook.Open(saved);
        Is("and is read again", "Goods=C2:D4 | Bare=S!$A$2:$B$4 | A2:B4", Told(again));
        again.Names["Bare"]!.Hidden = false;
        again.Names.Remove("Bare");
        Is("without the name the filter stays", "Goods=C2:D4 -=A2:B4+filter", Ranges(Saved(again)).Replace(" =", " -=", StringComparison.Ordinal));
        using var workbook = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
        Is("in a workbook it is a name", "Goods=C2:D4 | Bare=S!$A$2:$B$4 | A2:B4", Told(workbook));
        Is("and in a file of our own", "name Bare=A2:B4 Goods=C2:D4 =A2:B4+filter", Ranges(workbook.ToOds()));
    }

    /// <summary>What is changed of files that say little stays little, and nothing is taken for changed that is not.</summary>
    void Little()
    {
        // A file that knows no styles at all.
        using (var book = Workbook.Open(Book(Row(Cell("test")), columns: "")))
        {
            book.Sheets[0].SetColumnWidth(0, 0, 25);
            var content = Part(Saved(book), "content.xml");
            Is("a column made wider in a file without styles", "table-column", string.Join(' ', content.Descendants().Where(e => e.Name.LocalName == "style").Select(e => Of(e, "family"))));
        }
        // The columns' style reaches as far as the table: what is given to a whole column is not added to it.
        var lined = Style("lined", "", cell: "fo:border=\"0.06pt solid #000000\"");
        using (var book = Workbook.Open(Book(Row(Number(1), Number(2)), lined, columns: Columns(2, "lined"))))
        {
            book.Sheets[0].Format("B1:B1048576", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) });
            using var again = Workbook.Open(Saved(book));
            static string Looks(Worksheet sheet, string cell) => CellRef.Parse(cell) is var at && sheet.Style(at.Row, at.Column) is var style ? $"{(style.Fill.Pattern == FillPattern.Solid ? "red" : "plain")}{(style.Border.Left.Style != BorderStyle.None ? "+lines" : "")}" : "";
            Is("a column filled to the sheet's end", "plain+lines red+lines plain red plain", string.Join(' ', new[] { "A1", "B1", "A2", "B2", "C2" }.Select(c => Looks(again.Sheets[0], c))));
        }
        // An array formula whose first cell the file gives no value of.
        var array = Row(Cell("a"), "<table:table-cell table:number-matrix-columns-spanned=\"1\" table:number-matrix-rows-spanned=\"2\" table:formula=\"of:=T([.A1:.A2])\"><text:p/></table:table-cell>", Number(1))
            + Row(Number(2), "<table:table-cell office:value-type=\"string\" office:string-value=\"\" calcext:value-type=\"error\"><text:p>#DIV/0!</text:p></table:table-cell>", "<table:table-cell foo:bar=\"kept\" xmlns:foo=\"urn:foo\"/>");
        using (var book = Workbook.Open(Book(array, columns: Columns(3, "Default"))))
        {
            book.Sheets[0]["C1"] = 7;
            Is("an array nobody has calculated", "kept", Part(Saved(book), "content.xml").Descendants().Select(e => Of(e, "bar")).FirstOrDefault(b => b != null));
        }
        // A range one end of which is gone, the other given by a function.
        using (var book = Workbook.Open(Book(Row(Number(1), Number(2), Number(3, null, "=SUM([.A1]:INDIRECT(&quot;B1&quot;))")), columns: Columns(3, "Default"))))
        {
            book.Sheets[0].DeleteColumns(0, 1);
            Is("a range that has lost an end", "=SUM(#REF!:INDIRECT(\"B1\"))", book.Sheets[0].Formula(0, 1));
            using var again = Workbook.Open(Saved(book));
            using var workbook = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
            workbook.Recalculate();
            Is("it is read again", "=SUM(#REF!:INDIRECT(\"B1\")) =SUM(#REF!:INDIRECT(\"B1\")) #REF!", $"{again.Sheets[0].Formula(0, 1)} {workbook.Sheets[0].Formula(0, 1)} {workbook.Sheets[0].Text(0, 1)}");
        }
        // Dates with an offset are told as the time they are, not as that of this computer.
        using (var book = Workbook.Open(Book(Row(Number(1)), meta: "<meta:creation-date>2014-02-03T04:05:06</meta:creation-date>")))
        {
            var file = book.ToArray(WorkbookFormat.OpenXml);
            var created = Part(file, "docProps/core.xml").Descendants().First(e => e.Name.LocalName == "created").Value;
            using var other = Workbook.Open(Changed(file, "docProps/core.xml", (created + "</dcterms:created>", "2015-03-09T12:37:09-07:00</dcterms:created>")));
            Is("a date with an offset", "2015-03-09T19:37:09", string.Join(' ', Part(other.ToOds(), "meta.xml").Descendants().Where(e => e.Name.LocalName == "creation-date").Select(e => e.Value.TrimEnd('Z'))));
        }
    }

    /// <summary>A drawing whose own cell is gone in the file, though in the workbook it hangs on another; and a conditional format of the sheet it stands in, whichever its range names.</summary>
    void Elsewhere()
    {
        const string Tall = "<style:style style:name=\"r\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"20pt\" style:use-optimal-row-height=\"false\"/></style:style>";
        static string One(string cells) => $"<table:table-row table:style-name=\"r\">{cells}</table:table-row>";
        // It begins two and a half rows below the cell it stands in.
        var shape = "<draw:custom-shape draw:name=\"One\" svg:x=\"10pt\" svg:y=\"50pt\" svg:width=\"30pt\" svg:height=\"20pt\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 100 0 100 100 0 100 Z N\"/></draw:custom-shape>";
        using (var book = Workbook.Open(Book(One(Cell("a", null, shape)) + One(Number(2)) + One(Number(3)) + One(Number(4)), Tall, columns: Columns(1, "Default"))))
        {
            book.Sheets[0].DeleteRows(0, 1);
            using var again = Workbook.Open(Saved(book));
            Is("a drawing whose cell is gone", "1 One", $"{again.Sheets[0].Drawings.Count} {again.Sheets[0].Drawings.FirstOrDefault()?.Name}");
        }
        static string Format(string range) => $"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address=\"{range}\"><calcext:condition calcext:apply-style-name=\"Mark\" calcext:value=\"&gt;2\" calcext:base-cell-address=\"{range.Split(':')[0]}\"/></calcext:conditional-format></calcext:conditional-formats>";
        var file = Changed(Book(Row(Number(1)) + Row(Number(5)), common: "<style:style style:name=\"Mark\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:text-properties fo:font-weight=\"bold\"/></style:style>",
            after: "<table:table table:name=\"Two\"><table:table-column/>" + Row(Number(1)) + "</table:table>", columns: Columns(1, "Default")), "content.xml", ("</table:table><table:table table:name=\"Two\">", Format("Two.A2:Two.A2") + "</table:table><table:table table:name=\"Two\">"));
        using (var book = Workbook.Open(file))
        {
            Is("a rule that names another sheet", "1 0", $"{book.Sheets[0].ConditionalRules.Count} {book.Sheets[1].ConditionalRules.Count}");
            book.Sheets[0].InsertRows(0, 1);
            Is("moves with the sheet it stands in", "A3:A3", Of(Part(Saved(book), "content.xml").Descendants().First(e => e.Name.LocalName == "conditional-format"), "target-range-address")?.Replace("Two.", "", StringComparison.Ordinal).Replace("S.", "", StringComparison.Ordinal));
        }
    }

    /// <summary>The colors of shapes whose file says none are those that were usual in the program that wrote it, where that has a default style of drawings.</summary>
    void Usual()
    {
        const string Shape = "<table:shapes><draw:rect draw:name=\"One\" draw:style-name=\"g\" svg:x=\"10pt\" svg:y=\"50pt\" svg:width=\"30pt\" svg:height=\"20pt\"/></table:shapes>";
        const string Look = "<style:style style:name=\"g\" style:family=\"graphic\"><style:graphic-properties draw:textarea-vertical-align=\"middle\"/></style:style>";
        const string Default = "<style:default-style style:family=\"graphic\"><style:graphic-properties draw:shadow-offset-x=\"0.3cm\"/></style:default-style>";
        static string Colors(byte[] file)
        {
            using var book = Workbook.Open(file);
            var shape = Part(book.ToArray(WorkbookFormat.OpenXml), "xl/drawings/drawing1.xml").Descendants().First(e => e.Name.LocalName == "sp");
            return string.Join(' ', shape.Elements().First(e => e.Name.LocalName == "spPr").Descendants().Where(e => e.Name.LocalName == "srgbClr").Select(e => Of(e, "val")!.ToUpperInvariant()));
        }
        foreach (var (generator, wanted) in new[]
        {
            ("LibreOffice/26.8.0.1$Windows", "729FCF 3465A4"), ("LibreOffice/4.2.0.4$Windows", "729FCF 3465A4"), ("LibreOffice/4.1.0.1$Windows LibreOffice_project/1b3956717a60d6ac35b133d7b0a0f5eb55e9155", "99CCFF 000000"), ("LibreOffice/3.3$Unix LibreOffice_project/330m19$Build-8", "99CCFF 000000"), ("LibreOffice/4.1.0.1$Windows", "729FCF 3465A4"),
            ("OpenOffice.org/3.2$Win32 OpenOffice.org_project/320m12$Build-9483", "99CCFF 000000"), ("StarOffice/8$Win32 OpenOffice.org_project/680m93$Build-8897", "99CCFF 000000"), ("OpenOffice/4.1.7$Win32 OpenOffice.org_project/417m1$Build-9800", "CFE7F5 808080"), ("Something/1.0", "729FCF 3465A4"),
        })
        {
            Is($"colors that {generator} leaves out", wanted, Colors(Book(Row(Number(1)), Look, Default, generator: generator, columns: Shape + Columns(1, "Default"))));
            Is($"colors where {generator} has no default style", "729FCF 3465A4", Colors(Book(Row(Number(1)), Look, generator: generator, columns: Shape + Columns(1, "Default"))));
        }
    }

    /// <summary>
    /// The room of headers and footers. LibreOffice makes the lowest as high as a line and begins the cells below it, so one without words that has less room is
    /// not said; where it would stand is said in the engine's own word.
    /// </summary>
    void Banded()
    {
        static string Said(byte[] file)
        {
            var styles = Part(file, "styles.xml").Descendants().ToList();
            var page = styles.First(e => e.Name.LocalName == "page-layout-properties");
            string Band(string side, string name) => $"{Of(page, "margin-" + side)} {styles.First(e => e.Name.LocalName == name + "-style").Descendants().Select(e => Of(e, "min-height")).FirstOrDefault() ?? "-"} "
                + $"{Of(page, name) ?? "-"} {Of(styles.First(e => e.Name.LocalName == name), "display") ?? "shown"} {styles.Count(e => e.Name.LocalName.StartsWith(name + "-", StringComparison.Ordinal) && !e.Name.LocalName.EndsWith("-style", StringComparison.Ordinal) && e.Name.LocalName != "header-footer-properties")}";
            return $"{Band("top", "header")}, {Band("bottom", "footer")}";
        }
        foreach (var (what, words, margins, wanted) in new[]
        {
            ("the usual room for a header and a footer", "", new PageMargins(0.7, 0.7, 0.75, 0.75, 0.3, 0.3), "0.3in 0.45in - shown 2, 0.3in 0.45in - shown 2"),
            ("no room for a header", "", new PageMargins(1, 1, 1, 1, 1, 0.5), "1in - 1in false 0, 0.5in 0.5in - shown 2"),
            ("less than a line for both", "", new PageMargins(1, 1, 1, 1, 0.9, 0.95), "1in - 0.9in false 0, 1in - 0.95in false 0"),
            ("less than a line for words", "Head", new PageMargins(1, 1, 1, 1, 0.9, 0.95), "0.9in 0.1in - shown 2, 1in - 0.95in false 0"),
            ("a header that would stand below the first cell", "", new PageMargins(1, 1, 1, 1, 1.2, 0.3), "1in - 1.2in false 0, 0.3in 0.7in - shown 2"),
        })
        {
            using var book = Workbook.Create("S");
            var sheet = book.Sheets[0];
            sheet["A1"] = 1;
            sheet.PageSetup = sheet.PageSetup with { Margins = margins, Header = new PageText(Center: words) };
            var file = book.ToOds();
            Is(what, wanted, Said(file));
            using var again = Workbook.Open(file);
            static string Shown(PageMargins m) => string.Create(CultureInfo.InvariantCulture, $"{m.Left:0.##} {m.Right:0.##} {m.Top:0.##} {m.Bottom:0.##} {m.Header:0.##} {m.Footer:0.##}");
            Is(what + ", read again", Shown(margins) + words, Shown(again.Sheets[0].PageSetup.Margins) + again.Sheets[0].PageSetup.Header?.Center);
        }
    }

    /// <summary>What a sheet says of its paper: a workbook leaves out the number of Letter, an OpenDocument file the size of the paper there is.</summary>
    void Papers()
    {
        static string Paper(byte[] file) => string.Join(' ', Part(file, "styles.xml").Descendants().Where(e => e.Name.LocalName == "page-layout-properties").Select(e => $"{Of(e, "page-width") ?? "-"}x{Of(e, "page-height") ?? "-"}").Distinct());
        static string Told(byte[] file) => Part(file, "xl/worksheets/sheet1.xml").Descendants().FirstOrDefault(e => e.Name.LocalName == "pageSetup") is { } setup ? Of(setup, "paperSize") ?? "left out" : "none";
        using (var book = Workbook.Create("S"))
        {
            book.Sheets[0]["A1"] = 1;
            var file = book.ToArray(WorkbookFormat.OpenXml);
            Is("a workbook that says nothing of its pages", "none -x-", $"{Told(file)} {Paper(book.ToOds())}");
            var letter = Changed(file, "xl/worksheets/sheet1.xml", ("</worksheet>", "<pageSetup orientation=\"portrait\"/></worksheet>"));
            using var american = Workbook.Open(letter);
            Is("one that leaves out the paper", "215.9mmx279.4mm", Paper(american.ToOds()));
            american.Sheets[0].PageSetup = american.Sheets[0].PageSetup with { Header = new PageText(Center: "Head") };
            Is("its paper after another change", "left out 215.9mmx279.4mm", $"{Told(american.ToArray(WorkbookFormat.OpenXml))} {Paper(american.ToOds())}");
            american.Sheets[0].PageSetup = american.Sheets[0].PageSetup with { Footer = new PageText(Center: "&P of &N") };
            using var counted = Workbook.Open(american.ToOds());
            Is("the count of its pages, a number as the standard wants it", "1 &P of &N", $"{Part(american.ToOds(), "styles.xml").Descendants().First(e => e.Name.LocalName == "page-count").Value} {counted.Sheets[0].PageSetup.Footer?.Center}");
        }
        using (var book = Workbook.Open(Book(Row(Number(1, "bold")), Style("bold", "fo:font-weight=\"bold\""), columns: Columns(1, "Default"))))
        {
            // No paper is said in the same way as by leaving out the element, which may be there for the notes.
            Is("a file that says nothing of its pages", true, Told(book.ToArray(WorkbookFormat.OpenXml)) is "none" or "0");
            book.Sheets[0].PageSetup = book.Sheets[0].PageSetup with { Header = new PageText(Center: "Head"), GridLines = true };
            var saved = Saved(book);
            Is("it does not say its paper with a header", "0 -x-", $"{Told(book.ToArray(WorkbookFormat.OpenXml))} {Paper(saved)}");
            using var again = Workbook.Open(saved);
            again.Sheets[0].PageSetup = again.Sheets[0].PageSetup with { Scale = 50 };
            Is("nor after another change", "0 -x-", $"{Told(again.ToArray(WorkbookFormat.OpenXml))} {Paper(Saved(again))}");
        }
        // A font that is declared nowhere.
        var plain = Style("a", "style:font-name=\"Nowhere\"") + Style("b", "style:font-name=\"Nowhere\" fo:font-family=\"'Liberation Mono'\"");
        using (var book = Workbook.Open(Book(Row(Number(1, "a"), Number(2, "b"), Number(3)), plain, columns: Columns(3, "Default"))))
        {
            Is("fonts that are declared nowhere", "True Liberation Mono", $"{book.Sheets[0].Style(0, 0).Font.Name == book.Sheets[0].Style(0, 2).Font.Name} {book.Sheets[0].Style(0, 1).Font.Name}");
            book.Sheets[0].Format("C1", new FormatChange { FontName = "Nowhere" });
            var content = Part(Saved(book), "content.xml");
            Is("their names go on to mean nothing", "Nowhere1=Nowhere Nowhere1", string.Join(' ', content.Descendants().Where(e => e.Name.LocalName == "font-face" && Of(e, "name")!.StartsWith("Nowhere", StringComparison.Ordinal)).Select(e => $"{Of(e, "name")}={Of(e, "font-family")}"))
                + " " + string.Join(' ', content.Descendants().Where(e => e.Name.LocalName == "text-properties" && Of(e.Parent, "name") is not ("a" or "b") && Of(e, "font-name") != null).Select(e => Of(e, "font-name")).Distinct()));
        }
    }
}

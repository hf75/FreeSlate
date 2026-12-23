using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Entities, links and numbers with formats or fields of their own: made by a program, kept in the file, read by formulas,
/// carried along by what is done to their cells; as measured with Excel.
/// </summary>
sealed partial class RichValueSteps : SmallSteps
{
    public override string Name => "rich";

    static readonly RichValue ada = RichValue.Entity("Ada", ("Name", "Ada"), ("Age", 61));

    static readonly RichValue berlin = RichValue.Entity("Berlin",
        [
            new RichField("Name", "Berlin"), new RichField("Population", 3_600_000) { NumberFormat = "#,##0" }, new RichField("Mayor", ada),
            new RichField("List", RichValue.Array(new CellValue[,] { { "one", 2 }, { true, ada } })), new RichField("Hidden", 5) { InFormulas = false },
            new RichField("Unlisted", 6) { InLists = false }, new RichField("Off the card", 7) { OnCard = false }, new RichField("Rate", 0.125) { NumberFormat = "0.0%" }, new RichField("Fault", CellError.NotAvailable),
        ], "City");

    static readonly RichValue paris = RichValue.Entity("Paris", ("Name", "Paris"), ("Population", 2_100_000));

    static string Of(Worksheet sheet, string cell) => sheet.RichValue(cell) is { } rich ? $"{rich.Kind} {sheet.Text(cell)}" : sheet[cell].IsEmpty ? "-" : sheet[cell].ToString();

    static string All(Worksheet sheet, params string[] cells) => string.Join("|", cells.Select(c => Of(sheet, c)));

    public override void Run(string folder)
    {
        Made(Path.Combine(folder, "Rich.xlsx"));
        Calculated();
        Edited();
        Shown();
        Suggested();
        Fitted();
        Commanded();
        Noted();
    }

    void Made(string file)
    {
        CellValue[] values = [berlin, RichValue.Formatted(12.5, "0.000"), RichValue.Annotated(42, ("Source", "measured")), RichValue.Annotated("word", ("Source", "typed")), RichValue.Annotated(true, ("Source", "said")),
            RichValue.Link("https://example.com/page", "A page"), RichValue.Entity("", ("Name", "nobody")), paris];
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        for (var i = 0; i < values.Length; i++)
            sheet[i, 0] = values[i];
        Is("texts shown", "Berlin|12.500|42|word|TRUE|A page|Record|Paris", string.Join('|', values.Select((_, i) => sheet.Text(i, 0))));
        Is("what stands for them", "#VALUE!|12.5|42|word|TRUE|#VALUE!|#VALUE!|#VALUE!", string.Join('|', values.Select((_, i) => sheet.RichValue(i, 0)!.Basic)));
        book.Save(file);
        using var again = Workbook.Open(file);
        var second = again.Sheets[0];
        for (var i = 0; i < values.Length; i++)
        {
            Is($"the value {i + 1} read again", true, second.RichValue(i, 0)?.Equals(values[i].Rich));
            Is($"its text {i + 1}", sheet.Text(i, 0), second.Text(i, 0));
        }
        var read = second.RichValue("A1")!;
        Is("its fields in their order", "Name Population Mayor List Hidden Unlisted Off the card Rate Fault", string.Join(' ', read.Fields.Select(f => f.Name)));
        Is("which formulas do not read", "Hidden", string.Join(' ', read.Fields.Where(f => !f.InFormulas).Select(f => f.Name)));
        Is("which lists do not offer", "Unlisted", string.Join(' ', read.Fields.Where(f => !f.InLists).Select(f => f.Name)));
        Is("which the card does not show", "Off the card", string.Join(' ', read.Fields.Where(f => !f.OnCard).Select(f => f.Name)));
        Is("their formats", "#,##0 0.0%", string.Join(' ', read.Fields.Select(f => f.NumberFormat).OfType<string>()));
        Is("its icon", "City", read.Icon);
        Is("a field in either case", 3_600_000.0, read.Field("population").Number);
        Is("a field within a field", 61.0, read.Field("Mayor").Rich!.Field("Age").Number);
        Is("a field that is not there", CellError.Field, read.Field("Nothing").Error);
        Is("several values", "2x2 one 2 TRUE Ada", read.Field("List").Rich is { } list ? $"{list.Rows}x{list.Columns} {list[0, 0]} {list[0, 1]} {list[1, 0]} {list[1, 1].Rich!.Text}" : null);
        Refused<ArgumentException>("two fields of one name", () => RichValue.Entity("x", ("Name", 1), ("name", 2)));
        Refused<ArgumentException>("a name of 256 characters", () => RichValue.Entity("x", (new string('a', 256), 1)));
        Refused<ArgumentException>("a name Excel uses itself", () => RichValue.Entity("x", ("_Icon", 1)));
        Refused<FormatException>("a format that is none", () => RichValue.Formatted(1, "[$x"));
        Refused<ArgumentException>("fields for an error", () => RichValue.Annotated(CellError.NotAvailable, ("Source", 1)));
        Refused<ArgumentException>("values deeper than Excel's", () =>
        {
            var deep = paris;
            for (var i = 0; i < 200; i++)
                deep = RichValue.Entity("deeper", ("Inner", deep));
        });
    }

    void Calculated()
    {
        using var book = Workbook.Create("Sheet1", "Data");
        var sheet = book.Sheets[0];
        sheet["A1"] = berlin;
        sheet["A2"] = paris;
        sheet.Enter("C1", "=A1.Population*2");
        sheet.Enter("C2", "=A1.[Mayor].Age");
        sheet.Enter("C3", "=A1:A2.Name");
        sheet.Enter("D3", "=A1");
        sheet.Enter("C6", "=A1.List");
        sheet.Enter("F1", "=A2.Mayor");
        sheet.Enter("F2", "=FIELDVALUE(A2,\"Name\")");
        sheet.Enter("F3", "=A1.Hidden");
        sheet.Enter("F4", "=A1.Off");
        book.Calculate();
        Is("fields", "7200000|61|Berlin|Paris", All(sheet, "C1", "C2", "C3", "C4"));
        Is("the formats they bring", "#,##0|General|0.0%", sheet.Style(0, 2).NumberFormatCode + "|" + sheet.Style(1, 2).NumberFormatCode + "|" + Format("=A1.Rate"));
        Is("passed on", "Entity Berlin", Of(sheet, "D3"));
        Is("several values spill", "one|2|TRUE|Entity Ada", All(sheet, "C6", "D6", "C7", "D7"));
        Is("a field that is not there says which", "Mayor", sheet.RichValue("F1")?.MissingField);
        Is("others", "Paris|#FIELD!|#FIELD!", string.Join('|', new[] { "F2", "F3", "F4" }.Select(c => sheet.Text(c))));
        Is("as they were typed", "=A1.[Mayor].Age|=_FV(_FV(A1,\"Mayor\",TRUE),\"Age\")", sheet.FormulaLocal(1, 2) + "|" + sheet.Formula(1, 2));
        sheet["A1"] = paris;
        book.Recalculate();
        Is("another entity", "4200000|#FIELD!|Paris|Entity Paris|#FIELD!", string.Join('|', new[] { "C1", "C2", "C3" }.Select(c => sheet.Text(c).Replace(",", ""))) + "|" + Of(sheet, "D3") + "|" + sheet.Text("C6"));
        sheet.InsertRows(0);
        Is("the formula follows its cell", "=A2.Population*2", sheet.FormulaLocal(1, 2));
        book.RenameSheet(book.Sheets[1], "The data");
        book.Sheets[1]["B2"] = berlin;
        sheet.Enter("H1", "='The data'!B2.Mayor.Name");
        book.Calculate();
        Is("from another sheet", "Ada", sheet.Text("H1"));

        string Format(string formula)
        {
            sheet.Enter("H9", formula);
            var code = sheet.Style(8, 7).NumberFormatCode;
            sheet.ClearCells("H9");
            return code;
        }
    }

    void Edited()
    {
        using var book = Workbook.Create("Sheet1", "Sheet2");
        var sheet = book.Sheets[0];
        sheet["A1"] = berlin;
        sheet["A2"] = paris;
        sheet["A3"] = RichValue.Formatted(0.25, "0.0%");
        sheet.CopyCells("A1:A3", "C1");
        sheet.MoveCells("C2", "D5");
        sheet.Fill("A1:A2", "A1:A6");
        Is("copied, moved and filled", "Entity Berlin|-|FormattedNumber 25.0%|Entity Paris|Entity Berlin|Entity Paris|Entity Berlin|Entity Paris", All(sheet, "C1", "C2", "C3", "D5", "A3", "A4", "A5", "A6"));
        sheet.CopyCells("A1:A2", book.Sheets[1], "B2");
        sheet.InsertRows(1, 2);
        Is("on another sheet, and rows inserted", "Entity Berlin|Entity Paris|Entity Berlin|-|Entity Paris", All(book.Sheets[1], "B2", "B3") + "|" + All(sheet, "A1", "A2", "A4"));
        sheet.ClearCells("A1", CellClear.Formats);
        sheet.ClearCells("A4", CellClear.Contents);
        Is("formats and contents cleared", "Entity Berlin|-", All(sheet, "A1", "A4"));
        sheet.Format("A1", new FormatChange { NumberFormat = "0.00" });
        Is("a format of the cell does nothing to a text", "Berlin", sheet.Text("A1"));
        sheet["B1"] = RichValue.Formatted(0.25, "0.0%");
        sheet.Format("B1", new FormatChange { NumberFormat = "0.000" });
        Is("but goes before the number's own", "0.250", sheet.Text("B1"));
        book.History.Begin("Entity");
        sheet["A1"] = paris;
        book.History.Begin("Text");
        sheet.DataTypeToText("A1:A5");
        Is("made a text", "Paris", Of(sheet, "A1"));
        book.History.Undo();
        Is("undone", "Entity Paris", Of(sheet, "A1"));
        book.History.Undo();
        Is("undone twice", "Entity Berlin", Of(sheet, "A1"));
        book.History.Redo();
        Is("done again", "Entity Paris", Of(sheet, "A1"));
        Refused<InvalidOperationException>("texts of a range without entities", () => sheet.DataTypeToText("F1:F9"));
        sheet.Protect();
        Refused<InvalidOperationException>("texts on a protected sheet", () => sheet.DataTypeToText("A1"));
        var copy = book.CopySheet(sheet);
        Is("on the copy of a sheet", "Entity Paris", Of(copy, "A1"));
    }

    void Shown()
    {
        using var book = Workbook.Create("Sheet1");
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        CellValue[] values = [berlin, paris, RichValue.Formatted(12.5, "0.000"), RichValue.Link("https://example.com/page", "A page"), RichValue.Annotated(42, ("Source", "measured")), "Berlin", RichValue.FromPicture(Make.DrawingsExcel.Picture(40, 20, 96), "A picture"), RichValue.FromPicture(Make.DrawingsExcel.Picture(20, 40, 96))];
        for (var i = 0; i < values.Length; i++)
            sheet[i, 0] = values[i];
        // Excel's own file of such cells: the texts shown, pictures by their alternative text or the word for them.
        Is("as CSV", "Berlin\r\nParis\r\n12,500\r\nA page\r\n42\r\nBerlin\r\nA picture\r\nBild\r\n", Encoding.UTF8.GetString(sheet.ToCsv(new CsvOptions { Culture = Culture.DeDE })));
        Is("found by a field's value", "A1", string.Join(' ', sheet.FindAll("Ada")));
        Is("found by a field's name", "A1 A2", string.Join(' ', sheet.FindAll("Population")));
        Is("found by the text shown", "A1 A6", string.Join(' ', sheet.FindAll("Berlin")));
        Is("not as a whole", "A6", string.Join(' ', sheet.FindAll("Berlin", new FindOptions { WholeCell = true })));
        sheet.Replace("Berlin", "Bonn");
        Is("replaced in the text alone", "Entity Berlin|Bonn", All(sheet, "A1", "A6"));

        // The icon under the mouse: at the left of the cell, for its texts of 11 points 15 pixels wide.
        sheet.SetFormula("B1", "=A1");
        book.Calculate();
        string Icons(SheetWindow window, string cell)
        {
            var bounds = window.Bounds(RangeRef.Parse(cell))!.Value;
            return string.Concat(new[] { 0.5, 3.5, 17.5, 30.5 }.Select(x => window.HitTest(bounds.X + x, bounds.Y + 10) is { Part: WindowPart.DataTypeIcon } hit && hit.Cell == CellRef.Parse(cell) ? "i" : "."));
        }
        var window = new SheetWindow(sheet, 600, 300) { ShowSelection = false };
        Is("the icons of entities under the mouse", ".ii. .ii. ....", string.Join(' ', Icons(window, "A1"), Icons(window, "B1"), Icons(window, "A4")));
        sheet.View = sheet.View with { Formulas = true };
        Is("a formula that is shown has none", ".ii. ....", string.Join(' ', Icons(window, "A1"), Icons(window, "B1")));
        sheet.View = sheet.View with { Formulas = false, DataTypeIcons = false };
        Is("nor do sheets that show none", ".... ....", string.Join(' ', Icons(window, "A1"), Icons(window, "B1")));
    }

    void Suggested()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = berlin;
        sheet["A2"] = paris;
        string Offered(string text) => string.Join(' ', sheet.Draft("C1", text).Suggest(text.Length).Where(s => s.Kind == SuggestionKind.Field).Select(s => s.Text));
        Is("the fields of a cell", "Name Population Mayor List Off the card Rate Fault", Offered("=A1."));
        Is("those that begin so", "Population", Offered("=A1.po"));
        Is("of what a field holds", "Name Age", Offered("=A1.Mayor."));
        Is("of several cells, each once", "Name Population Mayor List Off the card Rate Fault", Offered("=SUM(A1:A2."));
        Is("of a cell without any", "", Offered("=B1."));
        var draft = sheet.Draft("C1", "=A1.off");
        Is("a name with blanks in brackets", "=A1.[Off the card]", draft.Complete(7, draft.Suggest(7).First(s => s.Kind == SuggestionKind.Field), out _).Text);
        Is("an entry is completed to an entity's text", "Berlin|", sheet.CompleteEntry(2, 0, "be") + "|" + sheet.CompleteEntry(2, 0, "x"));
    }

    /// <summary>
    /// The heights Excel gives rows whose cells wrap a text, for columns of 8 to 30 characters, and what the icon of an entity
    /// takes: a wrapped entity breaks where the same text does in a column narrower by the height of the font and a pixel
    /// (measured with fonts of 8 to 28 points, a pixel after the other).
    /// </summary>
    void Fitted()
    {
        const string text = "Wolfgang Amadeus Mozart from Salzburg";
        int[] widths = [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22, 24, 26, 28, 30];
        Is("the heights of a wrapped text", "120 90 75 75 60 60 60 60 45 45 45 45 30 30 30 30 30 30", Heights(text, 11, widths.Select(w => 7 * w)));
        foreach (var (size, icon) in new[] { (11.0, 16), (8.0, 12), (14.0, 20), (20.0, 28) })
        {
            var pixels = widths.Select(w => 4 * w + 5 * (int)size).ToList();
            Is($"the heights of an entity in {size} points", Heights(text, size, pixels), Heights(RichValue.Entity(text, ("Name", "x")), size, pixels.Select(p => p + icon)));
        }
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = RichValue.Entity(text, ("Name", "x"));
        sheet["B1"] = text;
        sheet.AutoFitColumns("A:B");
        // 210 points with the icon, 198 without: 16 pixels, those of the font's size and one.
        Is("the width of the icon", 16, (int)Math.Round((sheet.ColumnWidth(0) - sheet.ColumnWidth(1)) * 7));
        sheet.View = sheet.View with { DataTypeIcons = false };
        sheet.AutoFitColumns("A:B");
        Is("no icon", sheet.ColumnWidth(1), sheet.ColumnWidth(0));

        static string Heights(CellValue value, double size, IEnumerable<int> pixels)
        {
            using var book = Workbook.Create("Sheet1");
            var sheet = book.Sheets[0];
            var count = 0;
            foreach (var width in pixels)
            {
                sheet.SetColumnWidth(count, count, (width - 5) / 7.0);
                sheet[count, count] = value;
                count++;
            }
            sheet.Format(new RangeRef(0, 0, count - 1, count - 1), new FormatChange { WrapText = true, FontSize = size });
            sheet.AutoFitRows(0, count - 1);
            return string.Join(' ', Enumerable.Range(0, count).Select(r => sheet.RowHeight(r).ToString(CultureInfo.InvariantCulture)));
        }
    }
}

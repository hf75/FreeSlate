using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Make;

namespace XlsxCheck.Checks;

// What the commands for lists, charts, pivot tables and other programs make of entities, links, pictures and check boxes.
sealed partial class RichValueSteps
{
    static readonly byte[] flag = DrawingsExcel.Picture(120, 40, 96);

    static RichValue City(string name, double size) => RichValue.Entity(name, ("Name", name), ("Population", size));

    void Commanded()
    {
        Listed();
        Sliced();
        Validated();
        Headed();
        Charted();
        Pivoted();
        Told();
    }

    void Listed()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        CellValue[] values = ["What", CellError.Value, CellError.NotAvailable, City("Berlin", 1), CellValue.Empty, CellValue.Empty, CellError.DivisionByZero, CellError.Value, City("Berlin", 1), CellError.NotAvailable,
            RichValue.FromPicture(flag, "A flag"), CellValue.Empty];
        for (var i = 0; i < values.Length; i++)
        {
            sheet[i, 0] = values[i];
            sheet[i, 1] = i;
        }
        sheet.SetFormula("A5", "=_FV(A4,\"Nothing\")");
        sheet.SetFormula("A6", "=_xlfn._xlws.FILTER(B2:B4,B2:B4>99)");
        sheet.SetFormula("A12", "=_FV(A4,\"Other\")");
        book.Calculate();
        string Hidden() => string.Join(' ', Enumerable.Range(1, 11).Where(sheet.IsRowHidden).Select(r => r + 1));
        var list = RangeRef.Parse("A1:A12");
        sheet.AdvancedFilter(list, null, unique: true);
        Is("entities, pictures and newer errors are #VALUE! where rows alike are left out", "4 5 6 8 9 10 11 12", Hidden());
        sheet.ShowAllData();
        sheet["D1"] = "What";
        foreach (var (criterion, wanted) in new (CellValue, string)[]
        {
            (CellError.Value, "3 4 5 6 7 9 10 11 12"), (CellError.NotAvailable, "2 4 5 6 7 8 9 11 12"), (City("Berlin", 1), "3 4 5 6 7 9 10 11 12"), (RichValue.FromPicture(flag, "A flag"), "3 4 5 6 7 9 10 11 12"),
            ("#VALUE!", "3 4 5 6 7 9 10 11 12"), ("=#N/A", "2 4 5 6 7 8 9 11 12"), ("Berlin", "2 3 4 5 6 7 8 9 10 11 12"),
        })
        {
            sheet["D2"] = criterion;
            sheet.AdvancedFilter(list, RangeRef.Parse("D1:D2"));
            Is($"the criterion {criterion}", wanted, Hidden());
            sheet.ShowAllData();
        }

        using var totals = Workbook.Create("Sheet1");
        sheet = totals.Sheets[0];
        values = ["What", City("Berlin", 1), City("Berlin", 2), "Berlin", RichValue.FromPicture(flag, "A flag"), RichValue.FromPicture(flag, ""), RichValue.Formatted(12.5, "0.000"), RichValue.Formatted(12.5, "0.0%"), 12.5, RichValue.Link("https://example.com/page", "A page"), true];
        for (var i = 0; i < values.Length; i++)
        {
            sheet[i, 0] = values[i];
            sheet[i, 1] = i;
        }
        sheet.AddCheckBoxes("A11");
        var range = sheet.Subtotal(RangeRef.Parse("A1:B11"), 0, PivotFunction.Sum, [1]);
        Is("groups of subtotals", "Berlin Total 6|A flag Total 4|Picture Total 5|12.5 Total 21|A page Total 9|TRUE Total 10|Grand Total 55",
            string.Join('|', Enumerable.Range(0, range.Rows).Where(r => sheet.HasFormula(r, 1)).Select(r => $"{sheet.Text(r, 0)} {totals.Evaluate(sheet.Formula(r, 1)!)}")));
    }

    // A slicer has the items the filter of the column knows, those that stand for a rich value among the texts (Excel's order, asked).
    void Sliced()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        CellValue[] values = ["What", City("Berlin", 1), City("Paris", 1), City("Berlin", 2), "Berlin", RichValue.FromPicture(flag, "A flag"), RichValue.FromPicture(flag, ""), RichValue.Link("https://example.com/page", "A page"),
            RichValue.Formatted(12.5, "0.000"), 12.5, RichValue.Annotated(42, ("Source", "typed")), 42, true, CellError.Value, CellError.NotAvailable, CellValue.Empty, CellValue.Empty, "berlin", City("Zug", 1)];
        for (var i = 0; i < values.Length; i++)
            sheet[i, 0] = values[i];
        sheet.AddCheckBoxes("A13");
        sheet.SetFormula("A16", "=_FV(A2,\"Nothing\")");
        book.Calculate();
        var cache = sheet.AddSlicer(sheet.AddTable("A1:A19"), "What", 200, 10).Cache;
        Is("a slicer's items", "12.5|#FIELD!|12.500|42|A flag|A page|Berlin|Paris|Picture|Zug|TRUE|#VALUE!|#N/A|(blank)", string.Join('|', cache.Items.Select(i => i.Caption)));
        foreach (var (chosen, wanted) in new[] { ("Berlin", "2 4 5 18"), ("A flag", "6"), ("Picture", "7"), ("12.500", "9"), ("12.5", "10"), ("42", "11 12"), ("#FIELD!", "16"), ("#VALUE!", "14") })
        {
            cache.Choose(chosen);
            Is($"the rows of {chosen}", wanted, string.Join(' ', Enumerable.Range(1, 18).Where(r => !sheet.IsRowHidden(r)).Select(r => r + 1)));
        }
    }

    void Validated()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        CellValue[] values = [RichValue.FromPicture(flag, "A flag"), RichValue.Link("https://example.com/page", "A page"), RichValue.Formatted(12.5, "0.000"), City("Berlin", 1), CellError.NotAvailable];
        for (var i = 0; i < values.Length; i++)
            sheet[i, 0] = values[i];
        sheet.SetValidation("C1", DataValidation.ListFrom("=$A$1:$A$5"));
        sheet.SetValidation("D1", new DataValidation { Kind = ValidationKind.List, First = "\"A flag,A page,Berlin,#N/A\"" });
        string Allowed(int column, params CellValue[] tried) => string.Join(' ', tried.Select(v => sheet.Accepts(0, column, v)));
        Is("a list of cells has what they hold", "True True True True True False", Allowed(2, values[0], values[1], values[2], 12.5, City("Berlin", 1), CellError.NotAvailable));
        Is("not what is called alike", "False False False False", Allowed(2, "A flag", "Berlin", City("Berlin", 2), RichValue.FromPicture(DrawingsExcel.Picture(40, 120, 96), "A flag")));
        Is("a list of texts has what is called so", "True True True True True False", Allowed(3, values[0], values[1], City("Berlin", 1), City("Berlin", 2), CellError.NotAvailable, City("Oslo", 1)));
        Is("a list that drops down", "A flag|A page|12.500|Berlin|#N/A", string.Join('|', sheet.Choices("C1")!.Select(c => c.Text)));
    }

    void Headed()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = City("Berlin", 1);
        sheet.InsertPictureInCell("B1", flag, "A flag");
        sheet["C1"] = RichValue.Formatted(12.5, "0.000");
        sheet["D1"] = City("Berlin", 2);
        sheet["E1"] = true;
        sheet.AddCheckBoxes("E1");
        sheet["A2"] = 1;
        var table = sheet.AddTable("A1:E2");
        Is("columns of a table by what their headers show", "Berlin|Column1|12.500|Berlin2|Column2", string.Join('|', table.Columns.Select(c => c.Name)));
        Is("and these are texts", "Berlin|Column1|12.500|Berlin2|Column2", All(sheet, "A1", "B1", "C1", "D1", "E1"));
        sheet["G1"] = City("Paris", 1);
        sheet["H1"] = RichValue.Formatted(3, "0.0");
        sheet.CopyCells(RangeRef.Parse("G1:H1"), CellRef.Parse("A1"));
        Is("an entity copied onto a header", "Paris|3.0", All(sheet, "A1", "B1"));
    }

    void Charted()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        CellValue[] values = [City("Berlin", 1), RichValue.FromPicture(flag, "A flag"), RichValue.Link("https://example.com/page", "A page"), RichValue.Formatted(12.5, "0.000"), RichValue.Annotated(42, ("Source", "typed")), true, false, "text", CellError.NotAvailable, CellValue.Empty];
        for (var i = 0; i < values.Length; i++)
            sheet[i, 0] = values[i];
        sheet.AddCheckBoxes("A6");
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        XElement Reference(string kind, string of, string cells) => new(c + of, new XElement(c + kind, new XElement(c + "f", cells)));
        var chart = new XDocument(new XElement(c + "chartSpace", new XElement(c + "ser", Reference("strRef", "tx", "Sheet1!$A$1:$A$3"), Reference("strRef", "cat", "Sheet1!$A$1:$A$10"), Reference("numRef", "val", "Sheet1!$A$1:$A$10"))));
        ChartValues.Fill(chart, sheet);
        string Points(string of) => string.Join('|', chart.Descendants(c + of).Descendants(c + "pt").Select(p => $"{(string?)p.Attribute("idx")} {(string?)p.Element(c + "v")}"));
        Is("a series named by an entity, a picture and a link", "0 Berlin A flag A page", Points("tx"));
        Is("categories", "0 Berlin|1 A flag|2 A page|3 12.5|4 42|5 TRUE|6 FALSE|7 text|8 #N/A", Points("cat"));
        Is("values", "0 0|1 0|2 0|3 12.5|4 42|5 1|6 0|7 0", Points("val"));

        for (var i = 0; i < 4; i++)
        {
            sheet[i, 3] = i == 1 ? RichValue.FromPicture(flag, "A flag") : City("City " + i, i);
            sheet[i, 4] = i + 3;
        }
        Is("entities and pictures name the points of a chart", "Sheet1!$D$1:$D$4", sheet.AddChart(ChartKind.Column, "D1:E4", "G1:L12").Series[0].Categories);
    }

    void Pivoted()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = City("What", 1);
        sheet["B1"] = "Size";
        CellValue[] values = [City("Berlin", 1), City("Paris", 1), City("Berlin", 1), RichValue.FromPicture(flag, "A flag"), RichValue.Link("https://example.com/page", "A page"), CellValue.Empty, RichValue.Formatted(12.5, "0.000")];
        for (var i = 0; i < values.Length; i++)
        {
            sheet[i + 1, 0] = values[i];
            sheet[i + 1, 1] = i + 1;
        }
        sheet.SetFormula("A7", "=_FV(A2,\"Nothing\")");
        book.Calculate();
        var table = sheet.AddPivotTable("D1", "A1:B8");
        table.AddRowField("What");
        table.AddDataField("Size");
        string Labels(Worksheet of) => string.Join('|', Enumerable.Range(1, 7).Select(r => $"{of.Text(r, 3)} {of.Text(r, 4)}"));
        Is("a pivot table over entities, a picture and a link", "12.5 7|A flag 4|A page 5|Berlin 4|Paris 2|#VALUE! 6|Grand Total 28", Labels(sheet));
        // Excel opens no file whose cache holds the word for one of the newer errors.
        using var again = Workbook.Open(book.ToArray());
        Is("its cache holds no newer error", false, again.Package.PartNames.Where(p => p.Contains("/pivotCache/", StringComparison.Ordinal)).Any(p => System.Text.Encoding.UTF8.GetString(again.Package.ReadBytes(p)).Contains("#FIELD!", StringComparison.Ordinal)));
        again.Sheets[0].PivotTables[0].Cache.Refresh();
        Is("refreshed after it was read", Labels(sheet), Labels(again.Sheets[0]));
    }

    void Told()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = City("Berlin", 1);
        sheet.InsertPictureInCell("B1", flag, "A flag");
        sheet["C1"] = RichValue.Formatted(12.5, "0.000");
        sheet.AddCheckBoxes("D1");
        sheet.SetFormula("E1", "=_FV(A1,\"Nothing\")");
        book.Calculate();
        Is("as text for other programs", "Berlin\tA flag\t12.500\tFALSE\t#FIELD!\r\n", sheet.CopyText("A1:E1"));
        var html = sheet.CopyHtml("A1:E1");
        Is("the picture in HTML", true, html.Contains("<img src=\"data:image/png;base64,", StringComparison.Ordinal) && html.Contains(" alt=\"A flag\"", StringComparison.Ordinal));
        Is("an entity stands there as a text does, a check box as its value", "Berlin|FALSE", string.Join('|', new[] { ">Berlin</td>", ">FALSE</td>" }.Where(t => html.Contains(t, StringComparison.Ordinal)).Select(t => t[1..^5])));
        Is("the cells in the middle there", 2, html.Split("text-align:center").Length - 1);
        using var open = Workbook.OpenOds(book.ToOds());
        Is("in OpenDocument", "#VALUE!|#VALUE!|12.5|FALSE|#VALUE!", All(open.Sheets[0], "A1", "B1", "C1", "D1", "E1"));
        Is("the dot notation there", "=A1.Nothing", open.Sheets[0].EntryText("E1"));
        // Files of Excel 97 to 2003 have none of them; a number with a format of its own stays a number.
        var lost = book.CompatibilityIssues().Where(i => i.Problem == CompatibilityProblem.LaterValues).SelectMany(i => i.Cells);
        Is("what .xls files cannot hold", "A1:C1 E1", string.Join(' ', lost));
        using var older = Workbook.Open(book.ToArray(WorkbookFormat.Excel97));
        Is("in an .xls file", "#VALUE!|#VALUE!|12.5|FALSE", All(older.Sheets[0], "A1", "B1", "C1", "D1"));
    }
}

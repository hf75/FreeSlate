using System.Diagnostics;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Cube;

/// <summary>What `small` checks of cube functions, MDX and pivot tables over the data model without Excel.</summary>
sealed class CubeSteps : SmallSteps
{
    public override string Name => "cube";

    const string V = "\"ThisWorkbookDataModel\"";

    public override void Run(string folder)
    {
        Formats();
        Handed();
        Followed();
        Outside();
        Damaged();
        Many();
    }

    /// <summary>What cells show for the numbers files give the formats of cubes, as a German Excel shows 1234.5678, 45235.586909722224 and -0.05.</summary>
    void Formats()
    {
        string[] shown =
        [
            "1234,5678|45235,58691|-0,05", "1235|45236|0", "1234,57|45235,59|-0,05", "1.235|45.236|0", "1.234,57|45.235,59|-0,05", "1.235|45.236|-0", "1.235|45.236|-0",
            "1.234,57|45.235,59|-0,05", "1.234,57|45.235,59|-0,05", "1.235 €|45.236 €|-0 €", "1.235 €|45.236 €|-0 €", "1.234,57 €|45.235,59 €|-0,05 €", "1.234,57 €|45.235,59 €|-0,05 €",
            "123457%|4523559%|-5%", "123456,78%||-5,00%", "1,23E+03|4,52E+04|-5,00E-02", "1,2E+3|45,2E+3|-50,0E-3", "1234 4/7|45235 3/5|-0    ", "1234 46/81|45235 27/46|-  1/20",
            "18.05.1903|05.11.2023|", "18. Mai 03|05. Nov 23|", "18. Mai|05. Nov|", "Mai 03|Nov 23|", "1:37 PM|2:05 PM|", "1:37:38 PM|2:05:09 PM|", "13:37|14:05|", "13:37:38|14:05:09|",
            "||", "37:38|05:09|", "37:37,9|05:09,0|", "1234,5678|45235,58691|-0,05", "29629:37:38||",
        ];
        double[] values = [1234.5678, 45235.586909722224, -0.05];
        var culture = Culture.Get("de-DE");
        for (var id = 0; id < shown.Length; id++)
        {
            var wanted = shown[id].Split('|');
            for (var v = 0; v < values.Length; v++)
            {
                // Those too wide for the column Excel was asked with say nothing.
                if (wanted[v].Length > 0)
                    Is($"format {id} of {values[v]}", wanted[v], (new CubeFormat(null, id).Shown(culture) ?? NumberFormat.General).Format(values[v], culture).Text);
            }
        }
        Is("no format beyond the list", null, new CubeFormat(null, 36).Shown(culture));
    }

    /// <summary>A small shop, made with the interface: two colors, three products, four sales.</summary>
    static Workbook Shop()
    {
        var book = Workbook.Create("Report", "Data");
        var data = book.Sheets[1];
        object[][] rows = [["Product", "Color", "Amount"], ["Hammer", "Red", 12.5], ["Saw", "Blue", 20], ["Hammer", "Red", 7.5], ["Ball", "Red", 5]];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < 3; c++)
                data[r, c] = rows[r][c] is string text ? text : Convert.ToDouble(rows[r][c]);
        }
        var table = book.Model.AddTable(data.AddTable("A1:C5", "Sales"));
        table.AddMeasure("Total", "SUM(Sales[Amount])").Format = "#,0.00";
        return book;
    }

    /// <summary>What stands behind a value goes with it: into copies, files and back by undo.</summary>
    void Handed()
    {
        using var book = Shop();
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", $"CUBEMEMBER({V},\"[Sales].[Color].&[Red]\")");
        sheet.SetFormula("B1", $"CUBEVALUE({V},A1,\"[Measures].[Total]\")");
        sheet.SetFormula("C1", $"CUBESET({V},\"[Sales].[Product].[Product].Members\",\"Products\")");
        sheet.SetFormula("D1", $"CUBERANKEDMEMBER({V},C1,2)");
        sheet.SetFormula("E1", $"CUBESETCOUNT(C1)");
        book.Calculate();
        Is("a member's caption", "Red", sheet.Text("A1"));
        Is("a value in the measure's format", "25.00", sheet.Text("B1"));
        Is("the cell's format stays", "General", sheet.Style("B1").NumberFormatCode);
        Is("the second of a set", "Hammer", sheet.Text("D1"));
        Is("a set's count", 3.0, sheet["E1"].Number);

        // Pasted values stand for what the copied ones do (as the file's list of kinds of metadata says: pasteValues="1").
        sheet.CopyCells("A1:D1", "A5", new PasteOptions { Kind = PasteKind.Values });
        sheet.SetFormula("B6", $"CUBEVALUE({V},A5,\"[Measures].[Total]\")");
        sheet.SetFormula("D6", $"CUBESETCOUNT(C5)");
        book.Calculate();
        Is("a pasted value has no formula", null, sheet.Formula("A5"));
        Is("a pasted member is one", 25.0, sheet["B6"].Number);
        Is("a pasted set is one", 3.0, sheet["D6"].Number);
        Is("a pasted value has the measure's format", "25.00", sheet.Text("B5"));

        // Undone and done again.
        book.History.Begin("typing");
        sheet["A5"] = "Reddish";
        book.Recalculate();
        Is("another text is no member", CellError.NotAvailable, sheet["B6"].Error);
        sheet["A5"] = "Red";
        book.Recalculate();
        Is("a name alone is one where only one member has it", 25.0, sheet["B6"].Number);
        book.History.Begin("clearing");
        sheet.ClearCells("A5");
        book.Recalculate();
        Is("nothing is no member", CellError.NotAvailable, sheet["B6"].Error);
        book.History.Undo();
        book.History.Undo();
        book.Recalculate();
        Is("undone it is the member again", "[Sales].[Color].&[Red]", sheet.Cells.Find(4, 0).Cube?.Names[0]);
        Is("with its value", 25.0, sheet["B6"].Number);

        // Rows put in move them, sheets copied take them along.
        sheet.InsertCells("1:1");
        sheet.SetFormula("B8", $"CUBEVALUE({V},A6,\"[Measures].[Total]\")");
        var copy = book.CopySheet(sheet, after: sheet);
        copy.SetFormula("B9", $"CUBEVALUE({V},A6,\"[Measures].[Total]\")");
        book.Calculate();
        Is("a member moved", 25.0, sheet["B8"].Number);
        Is("a member on a copied sheet", 25.0, copy["B9"].Number);
        Is("a value on a copied sheet", "25.00", copy.Text("B6"));

        using var again = Workbook.Open(book.ToArray());
        Is("the file waits for nothing", false, again.NeedsCalculation);
        Is("a value of the file", "25.00", again.Sheets[0].Text("B2"));
        again.Sheets[0].SetFormula("B9", $"CUBEVALUE({V},A6,\"[Measures].[Total]\")");
        again.Calculate();
        Is("a member of the file", 25.0, again.Sheets[0]["B9"].Number);
        // Entries are shared by cells that stand for the same.
        var metadata = XDocument.Parse(Encoding.UTF8.GetString(again.Package.ReadBytes("/xl/metadata.xml")));
        Is("each thing once in the file", 5, metadata.Descendants().Count(e => e.Name.LocalName == "mdx"));
        Is("each text once in the file", true, metadata.Descendants().Where(e => e.Name.LocalName == "s" && e.Parent!.Name.LocalName == "metadataStrings").Select(e => (string?)e.Attribute("v")).ToList() is var texts && texts.Distinct().Count() == texts.Count);
    }

    /// <summary>Formulas follow the model without a word: another measure, other rows, a step undone.</summary>
    void Followed()
    {
        using var book = Shop();
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", $"CUBEVALUE({V},\"[Measures].[Total]\")");
        sheet.SetFormula("A2", "A1*2");
        sheet.SetFormula("A3", "1+1");
        book.Recalculate();
        Is("the value", 45.0, sheet["A1"].Number);
        Is("nothing waits", false, book.NeedsCalculation);
        book.History.Begin("another measure");
        Is("nothing changed", false, book.NeedsCalculation);
        book.Model.Measure("Total")!.Formula = "SUM(Sales[Amount])*10";
        Is("a changed measure makes it wait", true, book.NeedsCalculation);
        book.Recalculate();
        Is("the value of the changed measure", 450.0, sheet["A1"].Number);
        Is("what reads it", 900.0, sheet["A2"].Number);
        Is("nothing waits after it", false, book.NeedsCalculation);
        book.History.Undo();
        Is("the undone step makes it wait", true, book.NeedsCalculation);
        book.Recalculate();
        Is("the measure undone", 45.0, sheet["A1"].Number);
        book.History.Redo();
        book.Recalculate();
        Is("the measure done again", 450.0, sheet["A1"].Number);
        var gone = book.Model.Measure("Total")!;
        gone.Table.Remove(gone);
        book.Recalculate();
        Is("a measure that is gone", CellError.NotAvailable, sheet["A1"].Error);
        using var opened = Workbook.Open(book.ToArray());
        Is("the opened file waits for nothing", false, opened.NeedsCalculation);
        opened.Recalculate();
        Is("the opened file", CellError.NotAvailable, opened.Sheets[0]["A1"].Error);
        opened.Model["Sales"]!.AddMeasure("Total", "SUM(Sales[Amount])*10");
        opened.Recalculate();
        Is("the measure back in the opened file", 450.0, opened.Sheets[0]["A1"].Number);
    }

    /// <summary>A cube elsewhere, for which this program answers from a model it has.</summary>
    sealed class Elsewhere(DataModel model) : ICubeProvider
    {
        public bool Ready = true, Down;
        public readonly List<string> Asked = [];

        public MdxResult? Evaluate(CubeConnection connection, string query)
        {
            Asked.Add(query);
            return Down ? throw new TimeoutException("no answer") : Ready ? model.EvaluateMdx(query.Replace($"[{connection.Cube}]", "[Model]")) : null;
        }
    }

    void Outside()
    {
        using var shop = Shop();
        using var book = Workbook.Create("Report");
        var part = Encoding.UTF8.GetBytes("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" keepAlive="1" name="shop" type="5" refreshedVersion="8" background="1"><dbPr connection="Provider=MSOLAP.8;Data Source=server" command="Shop 1" commandType="1"/><olapPr sendLocale="1" rowDrillCount="1000"/></connection></connections>
            """);
        SheetParts.Add(book.Package, "/xl/workbook.xml", "/xl/connections.xml", part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml");
        var sheet = book.Sheets[0];
        sheet["A9"] = "kept";
        sheet.SetFormula("A1", "CUBEMEMBER(\"shop\",\"[Sales].[Color].&[Red]\")");
        sheet.SetFormula("B1", "CUBEVALUE(\"SHOP\",A1,\"[Measures].[Total]\")");
        sheet.SetFormula("C1", "CUBEVALUE(\"none\",\"[Measures].[Total]\")");
        book.Calculate();
        Is("nobody answers", ValueKind.Empty, sheet["B1"].Kind);
        var provider = new Elsewhere(shop.Model) { Ready = false };
        book.CubeProvider = provider;
        book.Calculate();
        Is("no answer yet", CellError.GettingData, sheet["B1"].Error);
        Is("a name that is no connection", CellError.NotAvailable, sheet["C1"].Error);
        provider.Ready = true;
        book.Calculate();
        Is("the member", "Red", sheet.Text("A1"));
        Is("the value", "25.00", sheet.Text("B1"));
        Is("the cube's name in the query", true, provider.Asked.Any(q => q.Contains("FROM [Shop 1]")));
        var asked = provider.Asked.Count;
        book.Calculate();
        Is("asked once", asked, provider.Asked.Count);
        shop.Model.Measure("Total")!.Formula = "1";
        book.Calculate();
        Is("nobody said that the cube changed", 25.0, sheet["B1"].Number);
        book.RefreshCubes();
        book.Calculate();
        Is("asked again", 1.0, sheet["B1"].Number);
        provider.Down = true;
        book.RefreshCubes();
        book.Calculate();
        Is("a server that does not answer", CellError.Name, sheet["B1"].Error);
        provider.Down = false;
        book.RefreshCubes();
        book.Calculate();
        // Without the provider the values of the file stay.
        using var again = Workbook.Open(book.ToArray());
        again.Recalculate();
        Is("kept without a provider", 1.0, again.Sheets[0]["B1"].Number);
        Is("the member kept", "Red", again.Sheets[0].Text("A1"));
    }

    /// <summary>What a file says of cubes is read as far as it makes sense.</summary>
    void Damaged()
    {
        using var book = Shop();
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", $"CUBEMEMBER({V},\"[Sales].[Color].&[Red]\")");
        sheet.SetFormula("B1", $"CUBEVALUE({V},A1,\"[Measures].[Total]\")");
        book.Calculate();
        var saved = book.ToArray();
        foreach (var (what, old, made) in ((string, string, string)[])[
            ("a text that is not there", "x=\"", "x=\"9"), ("no kind", " f=\"", " g=\""), ("another word", " c=\"1\"", " ns=\"1\""), ("a record that is not there", "rc t=\"1\" v=\"", "rc t=\"1\" v=\"77"),
            ("a kind that is not there", "rc t=\"1\"", "rc t=\"5\""), ("negative places", "n=\"0\"", "n=\"-1\""), ("large places", "si=\"", "si=\"99999999999"),
            ("no markup", "</t>", "</ms>")])
        {
            using var package = FreeSlate.Opc.OpcPackage.Open(saved);
            var text = Encoding.UTF8.GetString(package.ReadBytes("/xl/metadata.xml"));
            Is(what + ": there is something to damage", true, text.Contains(old));
            package.Replace("/xl/metadata.xml", Encoding.UTF8.GetBytes(text.Replace(old, made)));
            using var stream = new MemoryStream();
            package.Save(stream);
            using var opened = Workbook.Open(stream.ToArray());
            Is(what + ": the values stay", "Red 25", $"{opened.Sheets[0]["A1"].Text} {opened.Sheets[0]["B1"].Number}");
            opened.Recalculate();
            Is(what + ": calculated", "25.00", opened.Sheets[0].Text("B1"));
            using var again = Workbook.Open(opened.ToArray());
            Is(what + ": saved", "Red 25.00", $"{again.Sheets[0].Text("A1")} {again.Sheets[0].Text("B1")}");
        }
    }

    /// <summary>A report of many cells asks for all its values together.</summary>
    void Many()
    {
        using var book = Shop();
        var sheet = book.Sheets[0];
        const int rows = 2000;
        for (var r = 1; r <= rows; r++)
        {
            sheet[$"A{r}"] = r;
            sheet.SetFormula($"B{r}", $"CUBEVALUE({V},\"[Measures].[Total]\",\"[Sales].[Product].&[\"&CHOOSE(MOD(A{r},3)+1,\"Hammer\",\"Saw\",\"Ball\")&\"]\")+A{r}");
        }
        var clock = Stopwatch.StartNew();
        book.Calculate();
        Is("the first", 21.0, sheet["B1"].Number);
        Is("the last", rows + 5.0, sheet[$"B{rows}"].Number);
        Is("in no time", true, clock.Elapsed.TotalSeconds < 5);
    }
}

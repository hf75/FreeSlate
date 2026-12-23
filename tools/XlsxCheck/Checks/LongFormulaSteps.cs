using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Formulas of thousands of operators: each stands deep in the left of the next, where code that calls itself for every
/// one runs out of its stack and ends the program. A formula longer than Excel holds one keeps its value from the file.
/// </summary>
sealed class LongFormulaSteps : SmallSteps
{
    public override string Name => "longformulas";

    static string Long(string part, string between, int times) => string.Join(between, Enumerable.Repeat(part, times));

    public override void Run(string folder)
    {
        const int Many = 16000;
        var path = Path.Combine(folder, "long.xlsx");
        (string Cell, string Formula, string Value)[] formulas =
        [
            ("C1", Long("A1", "+", Many), "16000"),
            ("C2", Long("A1", "-", Many), "-15998"),
            ("C3", $"SUM(({Long("A2", ",", 5000)}))", "10000"),
            ("C4", $"SUM({Long("A1:A3", " ", 5000)})", "6"),
            ("C5", $"LEN({Long("A1", "&amp;", Many)})", "16000"),
            ("C6", $"SUM({Long("A1:A3", "+", Many)})", "96000"),
            ("C7", $"SUBTOTAL(9,C1:C2,{Long("C1", ":", 1000)})", "16002"),
            ("C8", $"DSUM(E1:E4,1,G1:G2)", "5"),
            // More operators and percent signs than are read, and calls of calls: the file's value stays.
            ("C9", Long("A1", "+", 100000), "7"),
            ("C10", "1" + new string('%', 100000), "7"),
            ("C11", "A1" + Long("(1)", "", 100000), "7"),
        ];
        using (var made = Workbook.Create("Data"))
        {
            var sheet = made.Sheets[0];
            foreach (var (cell, value) in new[] { ("A1", 1), ("A2", 2), ("A3", 3), ("E2", 1), ("E3", 2), ("E4", 3) })
                sheet[cell] = value;
            sheet["E1"] = "Count";
            foreach (var (cell, _, _) in formulas)
            {
                if (cell == "C6")
                    sheet.SetArrayFormula(cell, "=6+7000");
                else
                    sheet.SetFormula(cell, "=" + cell[1..] + "+7000");
            }
            sheet.SetFormula("G2", "=E2+7777>7778");
            sheet.SetValidation("I1", DataValidation.Custom("=A1+7777=7778"));
            made.Recalculate();
            made.Save(path);
        }
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();
            foreach (var (cell, formula, _) in formulas)
                xml = xml.Replace($">{cell[1..]}+7000</f>", $">{formula}</f>").Replace($"<v>{int.Parse(cell[1..]) + 7000}</v>", "<v>7</v>");
            xml = xml.Replace("E2+7777&gt;7778", $"{Long("E2", "+", Many)}&gt;{Many}").Replace("A1+7777=7778", $"{Long("A1", "+", Many)}={Many}");
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(xml);
        }
        using var book = Workbook.Open(path);
        var data = book.Sheets[0];
        book.Recalculate();
        foreach (var (cell, _, value) in formulas)
            Is(cell, value, data[cell].ToString());
        Is("accepted", true, data.Accepts(0, 8, 1));
        Is("checked", ErrorCheck.None, data.ErrorChecks("C1"));
        Is("by numbers", "=RC[-2]+".Length + 7 * (Many - 1) - 1, data.Formula("C1", ReferenceStyle.R1C1)!.Length);
        Is("in German", "=A1+".Length + 3 * (Many - 1) - 1, data.FormulaLocal("C1", culture: Culture.Get("de-DE"))!.Length);
        var steps = data.EvaluateSteps("C1");
        Is("the first step", ("A1", 1), (steps.Part, steps.Start));
        steps.Evaluate();
        steps.Evaluate();
        Is("the third", ("1+1", 1), (steps.Part, steps.Start));
        data.InsertRows(0, 1);
        book.Recalculate();
        Is("moved", "16000", data["C2"].ToString());
        // In an array formula the at sign stays with the first part (see Evaluator.Single): three times 1, and 3,000 times 1, 2 and 3.
        data.SetArrayFormula("K2:K3", "=SUM(@(A2:A4+" + Long("A2:A4", "+", 3000) + "))");
        book.Recalculate();
        Is("an array formula", "18003", data["K2"].ToString());
    }
}

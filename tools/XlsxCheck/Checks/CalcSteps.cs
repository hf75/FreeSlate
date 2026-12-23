using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>What waits to be calculated and what a calculation of a part reaches, where no saved file tells it (measured with Excel 16).</summary>
public sealed class CalcSteps : SmallSteps
{
    public override string Name => "calculation";

    public override void Run(string folder)
    {
        Waiting();
        Followed();
        Parts();
        Displayed();
        Modes(folder);
    }

    static (Workbook, Worksheet, Worksheet) Book()
    {
        var book = Workbook.Create("One", "Two");
        var (one, two) = (book.Sheets[0], book.Sheets[1]);
        one["A1"] = 1;
        one["C1"] = 5;
        one["D1"] = 4;
        one["D2"] = 4;
        one.SetFormula("B1", "A1+1");
        one.SetFormula("E1", "SUBTOTAL(109,D1:D3)");
        two.SetFormula("A1", "One!B1*2");
        return (book, one, two);
    }

    void Waiting()
    {
        var (book, one, _) = Book();
        Is("a new workbook's formulas wait", true, book.NeedsCalculation);
        book.Calculate();
        Is("nothing waits after a calculation", false, book.NeedsCalculation);
        one["A1"] = 2;
        Is("a cell a formula reads changed", true, book.NeedsCalculation);
        book.Calculate();
        Is("nothing waits again", false, book.NeedsCalculation);
        using var plain = Workbook.Create("One");
        plain.Sheets[0]["A1"] = 5;
        Is("a workbook without formulas never waits", false, plain.NeedsCalculation);
        using var kept = Workbook.Open(book.ToArray());
        Is("the file of a calculated workbook does not wait", false, kept.NeedsCalculation);
        kept.CalculatesOnOpening = true;
        using var asks = Workbook.Open(kept.ToArray());
        Is("a file that asks to be calculated waits", true, asks.NeedsCalculation);
        asks.Calculate();
        Is("until it is", false, asks.NeedsCalculation);
        book.Dispose();
    }

    /// <summary>What Excel's Application.CalculationState said after each of these changes of a workbook calculated by hand.</summary>
    void Followed()
    {
        var (book, one, two) = Book();
        book.CalculationMode = CalculationMode.Manual;
        book.Recalculate();
        void After(string what, bool waits, Action change)
        {
            change();
            Is(what, waits, book.NeedsCalculation);
            book.Recalculate();
            Is(what + ", calculated", false, book.NeedsCalculation);
        }
        After("nothing", false, () => { });
        After("a precedent", true, () => one["A1"] = 2);
        After("a cell nothing reads", false, () => one["C1"] = 6);
        After("a format", false, () => one.Format("A1", new FreeSlate.Xlsx.Styles.FormatChange { NumberFormat = "0.00" }));
        After("a column's width", false, () => one.SetColumnWidth("A:A", 20));
        After("a hidden row", true, () => one.HideRows(1, 1));
        After("a row shown", true, () => one.ShowRows(1, 1));
        After("a row put in above", true, () => one.InsertCells("1:1"));
        After("a row taken out", true, () => one.DeleteCells("1:1"));
        After("a formula put in", true, () => one.SetFormula("F1", "C1+1"));
        After("a formula marked", true, () => one.MarkForCalculation("B1"));
        After("a constant marked that formulas read", true, () => one.MarkForCalculation("A1"));
        After("days from 1904", true, () => book.Date1904 = true);
        After("precision as displayed", true, () => book.PrecisionAsDisplayed = true);
        // The other sheet reads the first.
        one["A1"] = 7;
        one.Calculate();
        Is("the sheet calculated", 8.0, one["B1"].Number);
        Is("the other waits", true, book.NeedsCalculation);
        two.Calculate();
        Is("the other calculated", 16.0, two["A1"].Number);
        Is("nothing waits", false, book.NeedsCalculation);
        book.Dispose();
    }

    void Parts()
    {
        var (book, one, two) = Book();
        two.SetFormula("B1", "A1+1");
        book.Recalculate();
        one["A1"] = 10;
        // The second sheet first: it reads what the first held, and waits on.
        two.Calculate();
        Is("the other sheet's cells are read as they stand", 4.0, two["A1"].Number);
        Is("and wait on", true, book.NeedsCalculation);
        one.Calculate();
        Is("the first sheet", 11.0, one["B1"].Number);
        two.Calculate("B1");
        Is("a cell alone reads the waiting one beside it as it stands", 5.0, two["B1"].Number);
        two.Calculate("A1:B1");
        Is("both together", 23.0, two["B1"].Number);
        Is("nothing is left", false, book.NeedsCalculation);
        book.Recalculate();
        Is("the whole gives the same", 23.0, two["B1"].Number);
        // Arrays, a formula that leads back to itself, a data table.
        one.SetDynamicFormula("G1", "SEQUENCE(A1/5)");
        one.SetFormula("H1", "SUM(G1:G9)");
        one.Calculate("G1:H1");
        Is("an array and what reads it", 3.0, one["H1"].Number);
        one["A1"] = 20;
        one.Calculate("G2");
        Is("a cell an array fills calculates the array", 4.0, one["G4"].Number);
        one.SetFormula("I1", "I1+1");
        one.Calculate("I1");
        Is("a formula that leads back to itself", 0.0, one["I1"].Number);
        book.Dispose();
    }

    void Displayed()
    {
        using var book = Workbook.Create("One");
        var sheet = book.Sheets[0];
        sheet["A1"] = 1.26;
        sheet.Format("A1", new FreeSlate.Xlsx.Styles.FormatChange { NumberFormat = "0.0" });
        sheet.SetFormula("B1", "A1*2");
        book.Calculate();
        book.History.Begin("Precision");
        book.PrecisionAsDisplayed = true;
        Is("a constant is what it shows", 1.3, sheet["A1"].Number);
        book.History.Undo();
        Is("undone, it is what was typed", (false, 1.26), (book.PrecisionAsDisplayed, sheet["A1"].Number));
        book.History.Redo();
        Is("done again", (true, 1.3), (book.PrecisionAsDisplayed, sheet["A1"].Number));
        book.Recalculate();
        Is("and a formula reads that", 2.6, sheet["B1"].Number);
        using var opened = Workbook.Open(book.ToArray());
        Is("the file says so", true, opened.PrecisionAsDisplayed);
        opened.PrecisionAsDisplayed = false;
        opened.Calculate();
        Is("nothing comes back", 1.3, opened.Sheets[0]["A1"].Number);
    }

    void Modes(string folder)
    {
        var (book, one, _) = Book();
        book.Calculate();
        book.CalculationMode = CalculationMode.Manual;
        book.CalculatesBeforeSaving = false;
        var path = Path.Combine(folder, "manual.xlsx");
        book.Save(path);
        using (var calm = Workbook.Open(path))
        {
            Is("the mode is kept", CalculationMode.Manual, calm.CalculationMode);
            Is("nothing waits in it", false, calm.NeedsCalculation);
            Is("nor is it calculated before saving", false, calm.CalculatesBeforeSaving);
        }
        one["A1"] = 3;
        book.Save(path);
        using var waits = Workbook.Open(path);
        Is("a file saved with waiting formulas says so", true, waits.NeedsCalculation);
        waits.Recalculate();
        waits.Save(path);
        using var done = Workbook.Open(path);
        Is("once calculated it does not", false, done.NeedsCalculation);
        book.Dispose();
    }
}

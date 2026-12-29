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
        TablesAlone();
        TablesWaiting();
        TablesFollowed();
        Displayed();
        Circles();
        Money();
        Alone();
        TooFew();
        Deep();
        Modes(folder);
    }

    /// <summary>
    /// Formulas each of which waits for the one above, asked for by one that stands in no cell on a thread with little room: what
    /// waits too deep is calculated piece by piece, and giving up takes no more room than waiting did.
    /// </summary>
    void Deep()
    {
        const int Rows = 3000;
        foreach (var formula in new[] { "A{0}+1", "MAX(A{0})+1", "IF(TRUE,SUM(A{0},1),0)" })
        {
            var last = 0.0;
            var thread = new Thread(() =>
            {
                using var book = Workbook.Create("One");
                var sheet = book.Sheets[0];
                book.CalculationMode = CalculationMode.Manual;
                sheet["A1"] = 1;
                for (var row = 2; row <= Rows; row++)
                    sheet.SetFormula($"A{row}", string.Format(System.Globalization.CultureInfo.InvariantCulture, formula, row - 1));
                last = book.Evaluate($"A{Rows}*1", sheet).Number;
            }, 512 * 1024);
            thread.Start();
            thread.Join();
            Is($"{Rows} formulas {formula}", (double)Rows, last);
        }
    }

    /// <summary>
    /// A file may hold calls with fewer or more arguments than a function takes, which nobody could type: each gives an error value,
    /// and none stops the calculation of the others.
    /// </summary>
    void TooFew()
    {
        var book = Workbook.Create("Few");
        var sheet = book.Sheets[0];
        var functions = FreeSlate.Xlsx.Calc.Functions.All.OrderBy(f => f.Name, StringComparer.Ordinal).ToList();
        for (var i = 0; i < functions.Count; i++)
        {
            for (var c = 0; c < 4; c++)
                sheet.SetFormula(i, c, $"{functions[i].Name}({string.Join(',', Enumerable.Repeat("1", c < 3 ? Math.Min(c, Math.Max(0, functions[i].Least - 1)) : Math.Min(functions[i].Most + 1, 255)))})");
        }
        book.Recalculate();
        Is("none is without an answer", "", string.Join(' ', Enumerable.Range(0, functions.Count).Where(r => sheet[r, 0].IsEmpty).Select(r => functions[r].Name)));
    }

    /// <summary>
    /// Functions and tables named without parentheses or brackets, and the names of LET without the prefixes of files, as a program
    /// writes them: in cells, for names, evaluated, and in the files saved (what Excel's macros make of them is in questions/vba/vbaexcel3/19).
    /// </summary>
    void Alone()
    {
        var book = Workbook.Create("One");
        var one = book.Sheets[0];
        (one["A1"], one["B1"]) = ("k", "v");
        for (var i = 0; i < 4; i++)
            (one[$"A{i + 2}"], one[$"B{i + 2}"]) = ("x" + i, (double)(1 << i));
        one.AddTable("A1:B5", "Sales");
        book.Names.Set("whole", "Sales");
        book.Names.Set("grouped", "GROUPBY(Sales[k],Sales[v],SUM,,0)");
        book.Names.Set("applied", "LAMBDA(f,f(Sales[v]))");
        book.Names.Set("Rate", "5");
        (string Formula, string Stored, double Value)[] formulas =
        [
            ("SUM(Sales)", "=SUM(Sales[])", 15), ("ROWS(whole)", "=ROWS(whole)", 4), ("SUM(grouped)", "=SUM(grouped)", 15),
            ("LET(a,2,a*3)", "=_xlfn.LET(_xlpm.a,2,_xlpm.a*3)", 6), ("_xlfn.LET(x,1,x+1)", "=_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", 2),
            ("REDUCE(0,Sales[v],SUM)", "=_xlfn.REDUCE(0,Sales[v],_xleta.SUM)", 15), ("applied(MAX)", "=applied(_xleta.MAX)", 8),
            ("ROWS(GROUPBY(Sales[k],Sales[v],HSTACK(SUM,MAX)))", "=ROWS(_xlfn.GROUPBY(Sales[k],Sales[v],_xlfn.HSTACK(_xleta.SUM,_xleta.MAX)))", 6),
            ("LET(f,SUM,f(1,2))", "=_xlfn.LET(_xlpm.f,_xleta.SUM,_xlpm.f(1,2))", 3),
            ("LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(5)", "=_xlfn.LAMBDA(_xlpm.a,_xlop.b,IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a,_xlpm.a+_xlpm.b))(5)", 5),
            // A name is one of the workbook's although a function is called so, defined before the formula or after it.
            ("LET(x,Rate*2,x+Price)", "=_xlfn.LET(_xlpm.x,Rate*2,_xlpm.x+Price)", 17), ("SUM(Year)", "=SUM(Year)", 2026),
        ];
        for (var i = 0; i < formulas.Length; i++)
            one.SetFormula(i, 3, formulas[i].Formula);
        book.Names.Set("Price", "7");
        book.Names.Set("Year", "2026");
        book.Recalculate();
        for (var i = 0; i < formulas.Length; i++)
        {
            var (formula, stored, value) = formulas[i];
            Is(formula + " as the file has it", stored, one.Formula(i, 3));
            Is(formula, value, one[i, 3].Number);
            Is(formula + " evaluated", value, book.Evaluate(formula, one).Number);
            // What the file has can be given again and stays as it is.
            one.SetFormula(i, 4, stored[1..]);
            Is(formula + " given as the file has it", stored, one.Formula(i, 4));
        }
        Is("a function evaluated", 128.0, book.Evaluate("TYPE(SUM)", one).Number);
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.OpenDocument })
        {
            using var again = Workbook.Open(book.ToArray(format));
            again.CalculatesOnOpening = true;
            again.Calculate();
            for (var i = 0; i < formulas.Length; i++)
                Is($"{formulas[i].Formula} saved as {format}", formulas[i].Value, again.Sheets[0][i, 3].Number);
        }
        // Another program's .ods has the names of a LET without the prefixes.
        Is("a formula of an .ods", "_xlfn.LET(_xlpm.a,2,_xlpm.a*3)", FreeSlate.Xlsx.Ods.OdsFormulas.Read("of:=COM.MICROSOFT.LET(a;2;a*3)"));
        book.Dispose();
    }

    /// <summary>Formulas that lead back to themselves keep what they hold, in a saved file too, until the circle is broken; questions/core/40 and 41 hold the rest.</summary>
    void Circles()
    {
        var book = Workbook.Create("One");
        var one = book.Sheets[0];
        string Shown() => string.Join(" ", new[] { one["A1"], one["B1"], one["C1"], one["D1"] });
        one["A1"] = 5;
        one.SetFormula("B1", "A1+1");
        one.SetFormula("C1", "B1+1");
        one.SetFormula("D1", "C1*10");
        book.Recalculate();
        one.SetFormula("A1", "C1+1");
        book.Recalculate();
        Is("the formula that closes a circle is 0, the others keep their values", "0 6 7 70", Shown());
        book.Calculate();
        Is("also when everything is calculated", "0 6 7 70", Shown());
        using var saved = Workbook.Open(book.ToArray());
        (book, one) = (saved, saved.Sheets[0]);
        book.Calculate();
        Is("and in the file saved", "0 6 7 70", Shown());
        one["A1"] = 1;
        book.Recalculate();
        Is("the circle broken", "1 2 3 30", Shown());
    }

    /// <summary>Texts that read as amounts of money in American notation: the dollar in front, the euro before or after (as Excel took them from a macro, whose notation is that).</summary>
    void Money()
    {
        using var book = Workbook.Create("One");
        book.Culture = Culture.EnUS;
        foreach (var (text, number) in ((string, double?)[])[("$5", 5), ("5$", null), ("€100", 100), ("100€", 100), (" €100 ", 100), ("100  €", 100), ("€-5", -5), ("- € 5", -5), ("(5 €)", -5), ("€(5)", -5),
                     ("€1,234.56", 1234.56), ("1.234,56€", null), ("1 1/2 €", 1.5), ("1E3€", 1000), ("5%€", null), ("€€5", null), ("€5€", null), ("$5€", null), ("£5", null), ("¥5", null), ("€", null), ("€5:30", null), ("€1/2", null)])
        {
            var value = book.Evaluate($"VALUE(\"{text}\")", book.Sheets[0]);
            Is($"the amount {text}", number, value.IsNumber ? value.Number : null);
        }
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

    /// <summary>The data tables of a sheet that is calculated alone, with the numbers Excel had after each step.</summary>
    void TablesAlone()
    {
        var book = Workbook.Create("One", "Two");
        var (one, two) = (book.Sheets[0], book.Sheets[1]);
        string Shown() => string.Join(" ", new[] { one["E1"], one["E2"], one["E3"], one["F1"], two["A1"], two["B1"], two["C1"] }.Select(v => v.Number)) + (book.NeedsCalculation ? " waits" : "");
        one["A1"] = 1;
        one["D2"] = 1;
        one["D3"] = 2;
        two.SetFormula("A1", "One!A1*10");
        one.SetFormula("E1", "Two!A1");
        one.SetDataTable("D1:E3", null, "A1");
        one.SetFormula("F1", "E3+1");
        two.SetFormula("B1", "One!E3+1");
        two.SetFormula("C1", "One!F1+1");
        book.Recalculate();
        Is("a table whose formula goes through another sheet", "10 10 20 21 10 21 22", Shown());
        book.CalculationMode = CalculationMode.AutomaticExceptTables;
        book.Recalculate();
        one["D3"] = 3;
        book.Recalculate();
        Is("it stays as it is and waits", "10 10 20 21 10 21 22 waits", Shown());
        one.Calculate();
        Is("alone, its sheet reads the other as it stands", "10 10 10 11 10 21 22 waits", Shown());
        two.Calculate();
        Is("the other sheet, and the table waits still", "10 10 10 11 10 11 12 waits", Shown());
        book.Calculate();
        Is("all of it", "10 10 30 31 10 31 32", Shown());
        book.CalculationMode = CalculationMode.Manual;
        book.Recalculate();
        one["A1"] = 2;
        one["D3"] = 4;
        Is("by hand", "10 10 30 31 10 31 32 waits", Shown());
        one.Calculate();
        Is("the first sheet", "10 10 10 11 10 31 32 waits", Shown());
        two.Calculate();
        Is("the second", "10 10 10 11 20 11 12 waits", Shown());
        one.Calculate();
        Is("the first again", "20 20 20 21 20 11 12 waits", Shown());
        two.Calculate();
        Is("the second again", "20 20 20 21 20 21 22 waits", Shown());
        book.Calculate();
        Is("all by hand", "20 10 40 41 20 41 42", Shown());
        book.Dispose();

        // A table on each of two sheets, the first reads the second's.
        book = Workbook.Create("One", "Two");
        (one, two) = (book.Sheets[0], book.Sheets[1]);
        foreach (var sheet in book.Sheets)
        {
            sheet["A1"] = 1;
            sheet["D2"] = 1;
            sheet["D3"] = 2;
        }
        one.SetFormula("E1", "A1*10+Two!E3");
        two.SetFormula("E1", "A1*100");
        two.SetDataTable("D1:E3", null, "A1");
        one.SetDataTable("D1:E3", null, "A1");
        one.SetFormula("F1", "SUM(E2:E3)");
        two.SetFormula("F1", "0");
        two.SetFormula("A2", "E2");
        book.CalculationMode = CalculationMode.AutomaticExceptTables;
        book.Calculate();
        string Both() => string.Join(" ", new[] { one["E1"], one["E2"], one["E3"], one["F1"], two["E2"], two["E3"] }.Select(v => v.Number)) + (book.NeedsCalculation ? " waits" : "");
        Is("two tables", "210 210 220 430 100 200", Both());
        one["D3"] = 3;
        two["D3"] = 3;
        book.Recalculate();
        one.Calculate();
        Is("the first alone", "210 210 230 440 100 200 waits", Both());
        two.Calculate();
        Is("the second, which the first reads", "210 210 230 440 100 300 waits", Both());
        one.Calculate();
        Is("nothing is left", "310 310 330 640 100 300", Both());
        book.Dispose();

        // Two on one sheet, the left one reads the right one.
        book = Workbook.Create("One");
        one = book.Sheets[0];
        foreach (var (cell, value) in new[] { ("A1", 1.0), ("A2", 1), ("D2", 1), ("D3", 2), ("I2", 1), ("I3", 2) })
            one[cell] = value;
        one.SetFormula("E1", "A1*10+J3");
        one.SetFormula("J1", "A2*100");
        one.SetDataTable("D1:E3", null, "A1");
        one.SetDataTable("I1:J3", null, "A2");
        book.CalculationMode = CalculationMode.AutomaticExceptTables;
        book.Calculate();
        string Side() => string.Join(" ", new[] { one["E1"], one["E2"], one["E3"], one["J2"], one["J3"] }.Select(v => v.Number)) + (book.NeedsCalculation ? " waits" : "");
        Is("side by side", "210 210 220 100 200", Side());
        one["I3"] = 3;
        book.Recalculate();
        one.Calculate();
        Is("one reads the other as it stood", "310 210 220 100 300 waits", Side());
        one.Calculate();
        Is("and once more", "310 310 320 100 300", Side());
        book.Dispose();
        // The lower one reads the upper one: no other.
        book = Workbook.Create("One");
        one = book.Sheets[0];
        foreach (var (cell, value) in new[] { ("A1", 1.0), ("A2", 1), ("D2", 1), ("D3", 2), ("D12", 1), ("D13", 2) })
            one[cell] = value;
        one.SetFormula("E1", "A1*10");
        one.SetFormula("E11", "A2*100+E3");
        one.SetDataTable("D11:E13", null, "A2");
        one.SetDataTable("D1:E3", null, "A1");
        book.CalculationMode = CalculationMode.AutomaticExceptTables;
        book.Calculate();
        one["D3"] = 3;
        one.Calculate();
        Is("one above the other", ((10.0, 30.0), (130.0, 120.0, 220.0), true), ((one["E2"].Number, one["E3"].Number), (one["E11"].Number, one["E12"].Number, one["E13"].Number), book.NeedsCalculation));
        book.Dispose();
    }

    /// <summary>What data tables wait for, as Excel's CalculationState says it.</summary>
    void TablesWaiting()
    {
        var book = Workbook.Create("One", "Two");
        var (one, two) = (book.Sheets[0], book.Sheets[1]);
        one["A1"] = 1;
        one["D2"] = 1;
        one["D3"] = 2;
        two["A1"] = 10;
        two.SetFormula("A2", "A1+1");
        one.SetFormula("E1", "A1*Two!A1+Two!A2");
        one.SetDataTable("D1:E3", null, "A1");
        one.SetFormula("F1", "E3+1");
        one["H1"] = 5;
        one.SetFormula("H2", "H1+1");
        void After(string what, bool waits, bool sheet, Action change)
        {
            change();
            Is(what, waits, book.NeedsCalculation);
            if (sheet)
            {
                one.Calculate();
                Is(what + ", the sheet calculated", false, book.NeedsCalculation);
            }
            var (table, reader) = (one["E3"].Number, one["F1"].Number);
            book.Calculate();
            Is(what + ", all calculated", false, book.NeedsCalculation);
            if (sheet)
                Is(what + ", with the same results", (table, reader), (one["E3"].Number, one["F1"].Number));
        }
        foreach (var mode in new[] { CalculationMode.Manual, CalculationMode.AutomaticExceptTables })
        {
            book.CalculationMode = mode;
            book.Recalculate();
            book.Calculate();
            After($"{mode}: a cell beside", false, true, () => one["H3"] = 1);
            After($"{mode}: a value at the head", true, true, () => one["D3"] = one["D3"].Number + 1);
            After($"{mode}: the input cell", true, true, () => one["A1"] = one["A1"].Number + 1);
            After($"{mode}: the first cell", false, true, () => one["D1"] = 2);
            After($"{mode}: a format", false, true, () => one.Format("D3", new FreeSlate.Xlsx.Styles.FormatChange { NumberFormat = "0.00" }));
            After($"{mode}: another sheet's number", true, false, () => two["A1"] = two["A1"].Number + 1);
            After($"{mode}: a range alone leaves the table", true, false, () =>
            {
                one["D3"] = one["D3"].Number + 1;
                one.Calculate("A1:J9");
            });
            // The table moves with its cells.
            After($"{mode}: rows put in above", true, false, () => one.InsertCells("1:1"));
            After($"{mode}: a value at the head of the moved one", true, true, () => one["D4"] = one["D4"].Number + 1);
            After($"{mode}: rows taken out", true, false, () => one.DeleteCells("1:1"));
        }
        // Calculated after every change, a table is calculated where that reaches it.
        book.CalculationMode = CalculationMode.Automatic;
        book.Recalculate();
        one["H1"] = 6;
        book.Recalculate();
        Is("a cell beside", (7.0, false), (one["H2"].Number, book.NeedsCalculation));
        one["D3"] = 100;
        book.Recalculate();
        Is("the head", (100 * two["A1"].Number + two["A2"].Number, false), (one["E3"].Number, book.NeedsCalculation));
        Is("what reads the table", one["E3"].Number + 1, one["F1"].Number);
        two["A1"] = 3;
        book.Recalculate();
        Is("another sheet", (304.0, 305.0), (one["E3"].Number, one["F1"].Number));
        one.MoveCells("D1:F3", "K1");
        book.Recalculate();
        one["K3"] = 5;
        book.Recalculate();
        Is("the table at another place", (19.0, 20.0), (one["L3"].Number, one["M1"].Number));
        book.Dispose();
    }

    /// <summary>Data tables among other formulas, whatever changes: what is calculated for it gives what calculating everything gives.</summary>
    void TablesFollowed()
    {
        using var book = Workbook.Create("One", "Two");
        var (one, two) = (book.Sheets[0], book.Sheets[1]);
        for (var r = 0; r < 4; r++)
        {
            one[r, 0] = r + 1;
            two[r, 0] = 10 * r + 1;
            one[r + 1, 3] = r + 2;
            one[r + 11, 3] = r + 5;
            one[10, r + 4] = r + 7;
        }
        two.SetFormula("B1", "One!A1*2+A2");
        two.SetFormula("B2", "SUM(One!E2:E5)");
        one.SetFormula("E1", "A1*A2+Two!B1");
        one.SetFormula("F1", "IF(A1>3,E12,OFFSET(A3,1,0))");
        one.SetDataTable("D1:F5", null, "A1");
        one.SetFormula("D11", "A1*100+A3");
        one.SetDataTable("D11:H15", "A1", "A3");
        one.SetFormula("I1", "MAX(E2:F5)+A4");
        one.SetFormula("I2", "Two!A3+1");
        book.Recalculate();
        var places = new List<(Worksheet, int, int)>();
        for (var r = 0; r < 4; r++)
            places.AddRange([(one, r, 0), (two, r, 0), (one, r + 1, 3), (one, r + 11, 3), (one, 10, r + 4), (one, r, 9), (two, r, 5)]);
        var chance = new Random(7);
        string? wrong = null;
        for (var i = 0; i < 300 && wrong == null; i++)
        {
            for (var n = chance.Next(3); n >= 0; n--)
            {
                var (sheet, row, column) = places[chance.Next(places.Count)];
                sheet[row, column] = chance.Next(8);
            }
            if (chance.Next(4) == 0)
                (chance.Next(2) == 0 ? one : two).Calculate();
            book.Recalculate();
            if (book.NeedsCalculation || RecalcCheck.Differs(book) is not null)
                wrong = $"change {i}";
        }
        Is("whatever changes", null, wrong);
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

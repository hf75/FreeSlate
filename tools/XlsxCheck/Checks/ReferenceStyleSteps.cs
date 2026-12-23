using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// A workbook that names cells by numbers (R1C1, in German Z1S1): what its formulas, names and functions show, what is
/// typed into it, and that the file and the steps back keep it. What Excel shows in that mode was asked on 2026-12-23
/// of a workbook opened alone with calcPr refMode="R1C1", for Excel takes the mode of the first one it opens.
/// </summary>
sealed class ReferenceStyleSteps : SmallSteps
{
    public override string Name => "r1c1";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Data", "Two");
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        sheet["A1"] = 3;
        sheet["B1"] = 4;
        sheet.SetFormula("C1", "=A1+B1");
        sheet.SetFormula("D1", "=FORMULATEXT(C1)");
        sheet.SetFormula("E1", "=CELL(\"address\",C1)");
        sheet.SetFormula("F1", "=INFO(\"origin\")");
        sheet.SetFormula("G1", "=ADDRESS(1,3)");
        sheet.SetFormula("H1", "=INDIRECT(\"C1\")");
        book.Calculate();
        Is("a workbook names cells by letters", ReferenceStyle.A1, book.ReferenceStyle);
        Is("FORMULATEXT by letters", "=A1+B1", sheet["D1"].Text);
        book.History.Begin("the way to name cells");
        book.ReferenceStyle = ReferenceStyle.R1C1;
        book.Recalculate();
        Is("a formula shown", "=ZS(-2)+ZS(-1)", sheet.FormulaLocal("C1"));
        Is("a formula shown for another way", "=A1+B1", sheet.FormulaLocal("C1", ReferenceStyle.A1));
        Is("the file's formula", "=A1+B1", sheet.Formula("C1"));
        Is("the file's formula by numbers", "=RC[-2]+RC[-1]", sheet.Formula("C1", ReferenceStyle.R1C1));
        Is("FORMULATEXT", "=ZS(-2)+ZS(-1)", sheet["D1"].Text);
        Is("CELL(\"address\")", "Z1S3", sheet["E1"].Text);
        Is("INFO(\"origin\")", "$A:Z1S1", sheet["F1"].Text);
        Is("ADDRESS stays", "$C$1", sheet["G1"].Text);
        Is("INDIRECT stays", 7d, sheet["H1"].Number);

        // Typing.
        sheet.Enter("C2", "=SUMME(Z1S1:Z1S2;Z(-1)S)");
        Is("a formula typed", "=SUM($A$1:$B$1,C1)", sheet.Formula("C2"));
        book.Calculate();
        Is("its value", 14d, sheet["C2"].Number);
        Refused<FormatException>("a formula by letters", () => sheet.Enter("C3", "=$A$1"));
        sheet.Enter("C3", "=A1");
        Is("a cell by letters is a name", "=_xlnm.A1", sheet.Formula("C3"));
        Is("and shown so", "=A1", sheet.FormulaLocal("C3"));
        Is("between apostrophes by letters", "='A1'", sheet.FormulaLocal("C3", ReferenceStyle.A1));
        sheet["C3"] = CellValue.Empty;

        // A formula while it is typed.
        var draft = sheet.Draft("C5", "=SUMME(Z(-4)S(-2):Z1S(-1);Two!ZS;S1:S2;Z1)*Rate+");
        Is("its cells", "Data!A1:B1 Two!C5 Data!A:B Data!1:1",
            string.Join(' ', draft.Tokens.Where(t => t.Kind == FormulaTokenKind.Reference).Select(t => t.Range!.Value.Sheet.Name + "!" + t.Range.Value.Range)));
        Is("a name", "Rate", string.Join(' ', draft.Tokens.Where(t => t.Kind == FormulaTokenKind.Name).Select(t => draft.Text.Substring(t.Start, t.Length))));
        var ways = new List<string>();
        var turned = sheet.Draft("C5", "=Z(-4)S(-2):Z(-4)S");
        for (var i = 0; i < 4; i++)
            ways.Add((turned = turned.CycleAbsolute(4, out _)).Text);
        Is("F4", "=Z1S1:Z1S3 =Z1S(-2):Z1S =Z(-4)S1:Z(-4)S3 =Z(-4)S(-2):Z(-4)S", string.Join(' ', ways));
        Is("F4 for columns", "=Two!S1:S2", sheet.Draft("C5", "=Two!S(-2):S(-1)").CycleAbsolute(8, out var caret).Text);
        Is("the caret behind", 10, caret);
        Is("a click on cells", "=Z(-4)S(-2):Z(-3)S", sheet.Draft("C5", "=").Point(1, new SheetRange(sheet, RangeRef.Parse("A1:C2")), out _).Text);
        Is("a click on another sheet", "=1+Two!Z(3)S(1)", sheet.Draft("C5", "=1+").Point(3, new SheetRange(book.Sheets[1], RangeRef.Parse("D8")), out _).Text);
        Is("a click in place of the cell before", "=Z(1)S", sheet.Draft("C5", "=Z(-4)S(-2)").Point(11, new SheetRange(sheet, RangeRef.Parse("C6")), out _).Text);

        // Names, conditions and validations, whose formulas are written for one cell and shown from another.
        var left = book.Names.SetLocal("Links", "=ZS(-1)", sheet, CellRef.Parse("D30"));
        Is("a name's formula for the file", "Data!XFD1", left.Text);
        Is("shown from another cell", "=Data!ZS(-1)", left.RefersToLocal(CellRef.Parse("F40")));
        Is("by letters", "=Data!E40", left.RefersToLocal(CellRef.Parse("F40"), ReferenceStyle.A1));
        Is("in English by numbers", "=Data!RC[-1]", left.RefersTo(CellRef.Parse("F40"), ReferenceStyle.R1C1));
        foreach (var name in (string[])["R1", "C", "RC", "Z1", "zs", "R1C1x", "A1"])
            Refused<ArgumentException>("the name " + name, () => book.Names.Set(name, "=1"));
        book.Names.Set("RCx", "=1");
        Is("a condition as the file has it", "A1>B1", sheet.FormulaFromLocal("ZS>ZS(1)", CellRef.Parse("A1")));
        Is("and as it is shown", "ZS>ZS(1)", sheet.FormulaToLocal("A1>B1", CellRef.Parse("C9"), CellRef.Parse("A1")));
        Is("a validation typed from another cell", "=A1>B1", sheet.FormulaFromLocal("=ZS>ZS(1)", CellRef.Parse("C9"), CellRef.Parse("A1")));

        // Steps back, and the file.
        Is("undone", true, book.History.Undo());
        Is("by letters again", ReferenceStyle.A1, book.ReferenceStyle);
        Is("redone", true, book.History.Redo());
        Is("by numbers again", ReferenceStyle.R1C1, book.ReferenceStyle);
        var path = Path.Combine(folder, "numbers.xlsx");
        book.Save(path);
        using var again = Workbook.Open(path);
        Is("opened again", ReferenceStyle.R1C1, again.ReferenceStyle);
        Is("with formulas by letters in the file", "=A1+B1", again.Sheets[0].Formula("C1"));
        again.ReferenceStyle = ReferenceStyle.A1;
        again.Save(path);
        using var third = Workbook.Open(path);
        Is("set back", ReferenceStyle.A1, third.ReferenceStyle);

        // Rectangles by numbers, as a user goes to them.
        Is("an address read", true, RangeRef.TryParse("Z(1)S:Z5S4", ReferenceStyle.R1C1, out var range, CellRef.Parse("B2"), Culture.DeDE));
        Is("its cells", "B3:D5", range.ToString());
        Is("an address of A1", false, RangeRef.TryParse("B3:D5", ReferenceStyle.R1C1, out _));
        Is("an address with its sheet", "Two!R3C2", book.Sheets[1].Address(RangeRef.Parse("B3"), style: ReferenceStyle.R1C1, external: true)[^8..]);
        Is("a formula converted", "=SUM(R1C1,RC[-1])", sheet.ConvertFormula("=SUM($A$1,B1)", ReferenceStyle.A1, ReferenceStyle.R1C1, CellRef.Parse("C1")));
    }
}
